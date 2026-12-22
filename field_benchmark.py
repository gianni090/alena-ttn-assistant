"""Reproducible, synthetic SP-31 field-mapping/Excel roundtrip benchmark.

200 physical workbooks, 10 scenario families; 100 development and 100 held-out
cases. Truth is authored from the fixture's semantic roles, not parser output.
No real counterparties, credentials or LLM calls. Run on a machine with Calc
for the 20 legacy XLS cases:
    python field_benchmark.py --output-dir field-validation --split all
"""
from __future__ import annotations
import argparse
import concurrent.futures
import hashlib
import io
import json
import random
import re
import shutil
import subprocess
import tempfile
import time
from collections import Counter
from copy import copy
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Color, PatternFill
from openpyxl.utils import get_column_letter, coordinate_to_tuple
from openpyxl.utils.cell import range_boundaries
from test_uncolored import plain, save
from ttn import inspect_template, generate, validate
from ai import parse_response

FAMILIES = ("standard", "renamed", "shifted", "empty_numeric",
            "separate_roles", "label_variants", "phone_conflicts",
            "unsafe_layout", "unknown_type", "legacy_xls")
# Independent model of the meaningful fields, based on the two agreed samples.
PROVOZ = {"N6":"organization","CS6":"okpo","L15":"sender","K18":"loading_address",
          "S56":"position","H60":"position","CA56":"person","AJ60":"person","N62":"declaration"}
SVS = {"BT3":"document_number","N6":"manager_phone","O13":"manager_phone","L15":"manager_phone"}
PHONE_OLD = "+7 (000) 000-00-01"
PHONE_NEW = "+7 (000) 000-00-42"

@dataclass(frozen=True)
class Case:
    id: int
    family: str
    i: int
    split: str
    variant: str
    seed: int

def cases():
    result=[]
    for group,family in enumerate(FAMILIES):
        for i in range(20):
            split="development" if i<10 else "holdout"
            variant="декл СВС" if family=="phone_conflicts" or i%2 else "ПРОВОЗ"
            result.append(Case(group*20+i+1,family,i,split,variant,20261222+group*857+i*37))
    return result

def loc(addr,dr,dc):
    r,c=coordinate_to_tuple(addr)
    return f"{get_column_letter(c+dc)}{r+dr}"

@lru_cache(maxsize=2)
def clean_base(variant):
    return save(plain("provoz.xlsx" if variant=="ПРОВОЗ" else "svs.xlsx"))

def shift(sheet,dr,dc):
    if not dr and not dc:return
    merges=list(sheet.merged_cells.ranges)
    for m in merges:sheet.unmerge_cells(str(m))
    sheet.move_range(f"A1:{get_column_letter(sheet.max_column)}{sheet.max_row}",rows=dr,cols=dc,translate=True)
    for m in merges:
        sheet.merge_cells(start_row=m.min_row+dr,start_column=m.min_col+dc,
                          end_row=m.max_row+dr,end_column=m.max_col+dc)
    sheet.print_area=f"A1:{get_column_letter(108+dc)}{63+dr if sheet.title=='стр1' else 51+dr}"

def snapshot(book):
    # Sparse semantic snapshot, excluding styles/blank cells.
    return {(sheet.title,c.coordinate):str(c.value) for sheet in book for row in sheet.iter_rows()
            for c in row if not isinstance(c,MergedCell) and c.value not in (None, "")}

def build(case):
    rng=random.Random(case.seed)
    w=load_workbook(io.BytesIO(clean_base(case.variant)),rich_text=True)
    f,b=w["стр1"],w["стр2"]
    serial=f"{case.id:04d}"
    old_party=f'ООО «Проверочный контрагент {serial}», ИНН 0000000000, адрес: г. Примерный, ул. Складская, {rng.randrange(1,70)}'
    next_party=f'ООО «Новый отправитель {serial}», ИНН 0000000000, г. Примерный, ул. Полевая, {rng.randrange(1,70)}'
    old_phone=PHONE_OLD
    expected_front={a: (next_party if role in ("organization","sender") else
        {"okpo":f"{case.id:08d}","loading_address":f"п. Проверочный, склад {serial}",
         "position":f"Кладовщик {serial}","person":f"Проверочный {serial}",
         "declaration":f"ДЕКЛ-{serial} от 22.12.2026"}[role])
        for a,role in PROVOZ.items()} if case.variant=="ПРОВОЗ" else {"BT3":f"ТТН-{serial}"}
    expected_back={"AG23":f"Проверочный {serial}"} if case.variant=="ПРОВОЗ" else {}
    # Input contains deliberately unrelated values in populated or ordinarily
    # hand-filled regions; they must never be touched, including formulas.
    f["K11"]=f"Водитель (контроль) {serial}"
    f["BK42"]="=2+2"
    f["P21"]=f"Грузополучатель (контроль) {serial}"
    f["L24"]=f"Пункт выгрузки (контроль) {serial}"
    f["O13"]=old_party+", тел.: "+old_phone
    if case.variant=="ПРОВОЗ":
        f["N6"]=f["L15"]=old_party
        f["CS6"]="00000002"
        f["K18"]="Старый адрес погрузки"
        f["S56"]=f["H60"]="Кладовщик"
        f["CA56"]=f["AJ60"]=b["AG23"]="Старый С.С."
        f["N62"]=f"ДЕКЛ-СТАРАЯ-{serial}"
    else:
        f["N6"]=f["O13"]=f["L15"]=old_party+", тел.: "+old_phone
        f["BT3"]=f"СТАРАЯ-{serial}"
    family,i=case.family,case.i
    status="fill"
    override=case.variant if family=="unknown_type" else None
    if family=="empty_numeric":
        if case.variant=="ПРОВОЗ":
            f["CS6"]=rng.randrange(10000000,99999999) if i%4==0 else None
            f["L15"]=None
            f["S56"]=f["H60"]=None
            b["AG23"]=None
        else:f["BT3"]=None if i%4==1 else rng.randrange(1,9999)
    if family=="separate_roles":
        if case.variant=="ПРОВОЗ":
            f["L15"]=f"Отдельный отправитель {serial}, ИНН 0000000000, г. Примерный"
            expected_front["L15"]=f"Новый отдельный отправитель {serial}, ИНН 0000000000, г. Примерный"
            f["H60"]="Начальник смены";expected_front["H60"]=f"Начальник смены {serial}"
            f["AJ60"]="Сдавший С.С.";expected_front["AJ60"]=f"Сдавший {serial}"
            b["AG23"]="Оператор О.О.";expected_back["AG23"]=f"Оператор {serial}"
        else:
            # One semantic phone under three notations, not three identities.
            for a,p in zip(("N6","O13","L15"),("+7 000 000 00 01","8(000)000-00-01","+70000000001")):
                f[a]=old_party+", тел.: "+p
    if family=="label_variants":
        # Holdout contains different combinations of caption formats. These
        # are plausible textual variants, not assertions about real company files.
        f["B6"]="  ОРГАНИЗАЦИЯ: "
        if i%3==0:
            f["B15"]="Грузоотправитель:";f["B16"]=None
        elif i%3==1:
            f["B15"]="Грузоот-";f["B16"]="правитель:"
        else:
            f["B15"]="Грузоотправитель";f["B16"]=""
        f["CP6"]="ОКПО" if i%2==0 else "Код по ОКПО:"
        f["B18"]="Пункт погрузки:";f["B24"]="Пункт разгрузки:"
        f["B56"]="Разрешил отпуск" if i%4==1 else "Отпуск разрешил:"
        b["AG18"]="Подпись\nответственного лица:"
        if case.variant=="декл СВС" and i%3!=1:
            for a in ("N6","O13","L15"):
                f[a]=old_party+", тел.: +7\u00a0(000)\u202f000–00–01"
    if family=="phone_conflicts":
        v=i%5
        if v==0:f["L15"]=old_party+", тел.: +7 (000) 000-00-09"
        elif v==1:f["L15"]=old_party
        elif v==2:f["L15"]=old_party+", тел.: "+old_phone+"; резерв +7 (000) 000-00-09"
        elif v==3:
            # A matching numerical identifier is not a phone.
            for a in ("N6","O13","L15"):f[a]=old_party+", код: 80000000001"
        else:
            for a in ("N6","O13","L15"):f[a]=old_party+", ИНН 800000000010"
        status="partial"
    if case.variant=="декл СВС" and status=="fill":
        for a in ("N6","O13","L15"):
            # Replace only the explicitly fixture-labelled telephone suffix.
            expected_front[a]=str(f[a].value).split("тел.: ",1)[0]+"тел.: "+PHONE_NEW
    if family=="unsafe_layout":
        v=i%5
        if v==0:f["B21"]="Грузоотправитель" # receiver/shipper caption conflict
        elif v==1:f["B6"]="Организация-владелец автотранспорта"
        elif v==2:w.remove(b)
        elif v==3:
            # No structural permission to overwrite a formula.
            f["N6"]="=1+1"
        elif v==4:
            # Competing front page: a file may contain several TTNs.
            w.copy_worksheet(f).title="ещё ТТН"
        expected_front={};expected_back={};status="abstain"
    dr1,dc1,dr2,dc2=0,0,0,0
    if family in ("shifted","legacy_xls"):
        dr1,dc1=rng.randrange(1,5),rng.randrange(1,4)
        dr2,dc2=rng.randrange(0,5),rng.randrange(0,4)
        # Excel 97's column limit is 256. The demo has a watermark at JW;
        # relocate it before converting to the legacy format.
        if family=="legacy_xls":
            dc1=dc2=0
            f["DD1"]="СИНТЕТИЧЕСКАЯ ТТН — НЕ ДЛЯ ПЕРЕВОЗКИ"
            b["DD1"]="СИНТЕТИЧЕСКАЯ ТТН — НЕ ДЛЯ ПЕРЕВОЗКИ"
        shift(f,dr1,dc1);shift(b,dr2,dc2)
    if family in ("renamed","shifted","unknown_type","legacy_xls"):
        f.title=f"Лицевая {serial}";b.title=f"Оборот {serial}"
        if i%3==0:w.move_sheet(b,offset=-1)
        if i%4==0:
            extra=w.create_sheet("Служебная записка")
            extra["A1"]="Не изменять";extra["A2"]="=1+2"
    # Preserve the non-production marking even when the file is opened on its
    # own. Every fixture is an intentionally fictional document.
    w.properties.creator="TTN benchmark - fictional data"
    w.properties.description="СИНТЕТИЧЕСКАЯ ТТН — НЕ ДЛЯ ПЕРЕВОЗКИ"
    expected={(f.title,loc(a,dr1,dc1)):v for a,v in expected_front.items()}
    if expected_back:
        expected.update({(b.title,loc(a,dr2,dc2)):v for a,v in expected_back.items()})
    return w,expected,status,override

def one(case, root, legacy_as_xlsx=False):
    root=Path(root)
    src=root/"inputs";src.mkdir(exist_ok=True,parents=True)
    label=case.variant if case.family!="unknown_type" else ("ПРОВОЗ декл СВС" if case.i%2 else "накладная")
    path=src/f"{case.id:04d} РКХП {label}.xlsx"
    row={"id":case.id,"family":case.family,"split":case.split,"variant":case.variant,"format":"xlsx"}
    start=time.perf_counter()
    try:
        w,expected,status,override=build(case)
        original=save(w)
        path.write_bytes(original)
        before=snapshot(w)
        original_merges={s.title:set(str(m) for m in s.merged_cells.ranges) for s in w}
        original_print={s.title:s.print_area for s in w}
        if case.family=="legacy_xls" and not legacy_as_xlsx:
            exe=shutil.which("libreoffice") or shutil.which("soffice")
            if not exe:raise RuntimeError("LibreOffice unavailable")
            with tempfile.TemporaryDirectory(prefix="field-xls-",dir=root) as tmp:
                work=Path(tmp)
                source=work/"source.xlsx"
                source.write_bytes(original)
                from preview import _PROFILE
                profile=work/"profile"
                (profile/"user").mkdir(parents=True)
                (profile/"user"/"registrymodifications.xcu").write_text(_PROFILE,encoding="utf-8")
                converted=work/"source.xls"
                for attempt in range(2):
                    proc=subprocess.run([exe,f"-env:UserInstallation={profile.as_uri()}","--headless",
                          "--nologo","--nodefault","--nolockcheck","--convert-to","xls:MS Excel 97",
                          "--outdir",str(work),str(source)],capture_output=True,timeout=60)
                    if proc.returncode==0 and converted.is_file():break
                if not converted.is_file():
                    raise RuntimeError("XLS conversion failed: "+proc.stderr.decode(errors="replace")[:150])
                legacy=path.with_suffix(".xls")
                shutil.copyfile(converted,legacy)
            path.unlink()
            path=legacy;row["format"]="xls"
        raw=path.read_bytes()
        digest=hashlib.sha256(raw).hexdigest()
        row.update(filename=path.name,digest=digest,expected_fields=len(expected),expected_action=status)
        t0=time.perf_counter()
        t=inspect_template(path.name,raw)
        row["inspect_seconds"]=round(time.perf_counter()-t0,4)
        if override is not None:
            if t.fields:raise AssertionError("ambiguous type mapped before explicit selection")
            t=inspect_template(path.name,raw,override)
        mapped={(x.sheet,x.address) for f in t.fields for x in f.targets}
        row["mapped_cells"]=len(mapped)
        extra=mapped-set(expected);missing=set(expected)-mapped
        row.update(extra_targets=sorted(f"{s}!{a}" for s,a in extra),
                   missing_targets=sorted(f"{s}!{a}" for s,a in missing))
        if extra:
            row.update(result="unsafe_mapping",detail="Extra target(s), no output generated");return row
        if missing:
            row.update(result="underfilled",detail="Not all expected editable fields recognized");return row
        if status=="abstain":
            row.update(result="safe_abstain",detail="No unsupported changes proposed");return row
        if status=="partial" and not t.warnings:
            row.update(result="unsafe_mapping",detail="Missing warning about unresolved phone");return row
        values={}
        for field in t.fields:
            distinct=set(expected[(x.sheet,x.address)] if x.kind=="value" else PHONE_NEW for x in field.targets)
            if len(distinct)!=1:
                raise AssertionError("Different business roles grouped into a single field")
            values[field.key]=distinct.pop()
        # The response is synthesized from ground truth, not a model result.
        # This tests the real transport/evidence guard, including injected
        # unrelated/unsupported fields, but not live LLM accuracy.
        source="\n".join(f"{key}: {value}" for key,value in values.items())
        response={"fields":{k:{"value":v,"source":"Битрикс24","evidence":f"{k}: {v}"} for k,v in values.items()}}
        response["fields"]["invented"]={"value":"неподтверждено","source":"Битрикс24","evidence":"не найдено"}
        parsed=parse_response(json.dumps(response,ensure_ascii=False),set(values),{"Битрикс24":source})
        # Manual/explicit values remain possible. Evidence validation is
        # reported separately rather than conflating it with workbook mapping.
        row["evidence_accepted"]=len(parsed)
        row["evidence_expected"]=len(values)
        row["unexpected_ai_field"]="invented" in parsed
        if row["unexpected_ai_field"]:raise AssertionError("Unallowed model key escaped validation")
        if validate(t.fields,values,set()):raise AssertionError("Expected fixture values rejected")
        t0=time.perf_counter()
        out,changes=generate(t,values,set())
        row["generate_seconds"]=round(time.perf_counter()-t0,4)
        after_book=load_workbook(io.BytesIO(out),rich_text=True)
        after=snapshot(after_book)
        row["changed_cells"]=len(changes)
        wrong=[f"{s}!{a}" for (s,a),val in expected.items() if after.get((s,a))!=val]
        unrelated=[f"{s}!{a}" for s,a in (set(before)|set(after))-set(expected)
                   if before.get((s,a))!=after.get((s,a))]
        # Legacy conversion may change layout details. Track exact original
        # values independently and the merge/print preservation separately.
        row["wrong_values"]=wrong;row["unrelated_values"]=unrelated
        row["merges_preserved"]=all(set(str(m) for m in s.merged_cells.ranges)==original_merges[s.title] for s in after_book)
        row["print_preserved"]=all(s.print_area==original_print[s.title] for s in after_book)
        row["original_unchanged"]=hashlib.sha256(path.read_bytes()).hexdigest()==digest
        after_book.close();w.close()
        if wrong or unrelated or not row["original_unchanged"]:
            row.update(result="wrong_output",detail="Cell value or original changed");return row
        if len(changes)!=len(expected):
            row.update(result="wrong_output",detail="Change log does not match expected");return row
        row.update(result="safe_partial" if status=="partial" else "correct",detail="All permitted values correct, untouched cells verified")
        return row
    except Exception as exc:
        row.update(result="error",detail=str(exc)[:300])
        return row
    finally:
        row["seconds"]=round(time.perf_counter()-start,3)

def summarize(rows):
    results=Counter(r["result"] for r in rows)
    correct=sum(results[x] for x in ("correct","safe_partial","safe_abstain"))
    return {"count":len(rows),"correct_decisions":correct,"decision_accuracy":round(100*correct/max(1,len(rows)),2),
            "results":dict(results),"formats":dict(Counter(r["format"] for r in rows)),
            "wrong_or_unsafe":sum(results[x] for x in ("unsafe_mapping","wrong_output")),
            "expected_cells":sum(r.get("expected_fields",0) for r in rows),
            "verified_written_cells":sum(r.get("changed_cells",0) for r in rows if r["result"] in ("correct","safe_partial")),
            "evidence_accepted":sum(r.get("evidence_accepted",0) for r in rows),
            "evidence_expected":sum(r.get("evidence_expected",0) for r in rows)}

def main():
    parser=argparse.ArgumentParser()
    parser.add_argument("--output-dir",type=Path,required=True)
    parser.add_argument("--split",choices=["all","development","holdout"],default="all")
    parser.add_argument("--workers",type=int,default=5)
    parser.add_argument("--family",choices=FAMILIES)
    parser.add_argument("--legacy-as-xlsx",action="store_true",help="Test those same 20 layouts in XLSX when legacy conversion is unavailable")
    args=parser.parse_args();root=args.output_dir.resolve()
    root.mkdir(exist_ok=True,parents=True)
    todo=[c for c in cases() if (args.split=="all" or c.split==args.split) and (not args.family or c.family==args.family)]
    # Populate neutral bases before forking workers on Linux.
    clean_base("ПРОВОЗ");clean_base("декл СВС")
    rows=[]
    with concurrent.futures.ProcessPoolExecutor(max_workers=args.workers) as pool:
        futures=[pool.submit(one,c,str(root),args.legacy_as_xlsx) for c in todo]
        for task in concurrent.futures.as_completed(futures):
            row=task.result();rows.append(row)
            if len(rows)%10==0 or len(rows)==len(todo):
                print(f"{len(rows)}/{len(todo)}: {dict(Counter(r['result'] for r in rows))}",flush=True)
    rows.sort(key=lambda r:r["id"])
    report={"summary":summarize(rows),"splits":{v:summarize([r for r in rows if r["split"]==v]) for v in sorted(set(r["split"] for r in rows))},
            "families":{v:summarize([r for r in rows if r["family"]==v]) for v in sorted(set(r["family"] for r in rows))},
            "rows":rows}
    (root/"results.json").write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding="utf-8")
    print(json.dumps(report["summary"],ensure_ascii=False),flush=True)

if __name__=="__main__":main()

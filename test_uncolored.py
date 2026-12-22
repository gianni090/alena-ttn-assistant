"""Regression tests for real-world templates without yellow or red markings."""
import io
import unittest
from pathlib import Path
from copy import copy
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.cell.rich_text import CellRichText
from openpyxl.styles import Color, PatternFill
from openpyxl.utils import get_column_letter
from ttn import inspect_template, generate, manual_candidates, add_manual_fields, validate

BASE = Path(__file__).parent / "demo_forms"

def save(book):
    out = io.BytesIO()
    book.save(out)
    return out.getvalue()

def plain(file):
    book = load_workbook(BASE / file,rich_text=True)
    for sheet in book:
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell,MergedCell):
                    continue
                cell.fill = PatternFill()
                font = copy(cell.font)
                font.color = Color(rgb="000000")
                cell.font = font
                if isinstance(cell.value,CellRichText):
                    cell.value = str(cell.value)
    return book


class UncoloredTest(unittest.TestCase):
    def assert_unchanged(self, before, after, targets):
        for sheet in before:
            updated=after[sheet.title]
            self.assertEqual(str(sheet.merged_cells),str(updated.merged_cells))
            self.assertEqual(sheet.print_area,updated.print_area)
            for row in sheet.iter_rows():
                for cell in row:
                    if (sheet.title,cell.coordinate) not in targets:
                        self.assertEqual(str(cell.value),str(updated[cell.coordinate].value),
                                         msg=sheet.title+"!"+cell.coordinate)

    def test_provoz_plain_roundtrip(self):
        book=plain("provoz.xlsx")
        # Actual templates may contain a previous carrier's printed fields.
        # Neither the driver nor the receiver may be changed by this process.
        book["стр1"]["K11"]="ВОДИТЕЛЬ — НЕ МЕНЯТЬ"
        book["стр1"]["BK42"]="=2+2"
        raw=save(book)
        t=inspect_template("РКХП ПРОВОЗ.xlsx",raw)
        self.assertTrue(t.layout_recognized)
        self.assertEqual(t.detection,"structure")
        self.assertEqual({f.key for f in t.fields},
                         {"organization","okpo","loading_address","position","person","declaration"})
        values={"organization":"ООО «Новый отправитель», ИНН 0000000000",
                "okpo":"00123456","loading_address":"Новый пункт погрузки",
                "position":"Заведующий складом","person":"Иванов И.И.",
                "declaration":"ДЕКЛ-001 от 22.12.2026"}
        result, changes=generate(t,values,set())
        updated=load_workbook(io.BytesIO(result))
        self.assertEqual(len(changes),10)
        self.assertEqual(updated["стр1"]["N6"].value,values["organization"])
        self.assertEqual(updated["стр1"]["CS6"].value,"00123456")
        self.assertEqual(updated["стр2"]["AG23"].value,values["person"])
        self.assert_unchanged(book,updated,{(x.sheet,x.address) for f in t.fields for x in f.targets})

    def test_plain_svs_replaces_only_three_phones_and_number(self):
        book=plain("svs.xlsx"); raw=save(book)
        t=inspect_template("РКХП декл СВС.xlsx",raw)
        self.assertEqual(t.detection,"structure")
        self.assertEqual([f.key for f in t.fields],["document_number","manager_phone"])
        result,changes=generate(t,{"document_number":"ТТН-123","manager_phone":"+7 (000) 000-00-05"},set())
        after=load_workbook(io.BytesIO(result))
        self.assertEqual(len(changes),4)
        self.assertEqual(after["стр1"]["BT3"].value,"ТТН-123")
        for a in ("N6","O13","L15"):
            self.assertEqual(after["стр1"][a].value,book["стр1"][a].value.replace("+7 (000) 000-00-01","+7 (000) 000-00-05"))
        self.assert_unchanged(book,after,{(x.sheet,x.address) for f in t.fields for x in f.targets})

    def test_different_phones_never_grouped(self):
        book=plain("svs.xlsx")
        book["стр1"]["L15"]=book["стр1"]["L15"].value.replace("+7 (000) 000-00-01","+7 (000) 000-00-09")
        t=inspect_template("декл СВС.xlsx",save(book))
        self.assertEqual([f.key for f in t.fields],["document_number"])
        self.assertTrue(any("Телефоны не будут" in w for w in t.warnings))
        options=manual_candidates(t)
        picked=[x for x in options if x.sheet=="стр1" and x.address in ("N6","O13")]
        self.assertEqual(len(picked),2)
        t=add_manual_fields(t,[("manager_phone",x) for x in picked])
        self.assertEqual(len(t.fields[-1].targets),2)
        result,_=generate(t,{"document_number":"ТТН-9","manager_phone_manual":"+7 (000) 000-00-05"},set())
        updated=load_workbook(io.BytesIO(result))
        self.assertEqual(updated["стр1"]["L15"].value,book["стр1"]["L15"].value)

    def test_renamed_and_shifted_layout(self):
        old=plain("provoz.xlsx")
        w=Workbook(); w.remove(w.active)
        for i,s in enumerate(old):
            d=w.create_sheet("Лицевая" if i==0 else "Оборотная")
            for row in s.iter_rows():
                for cell in row:
                    if not isinstance(cell,MergedCell) and cell.value is not None:
                        d.cell(cell.row+2,cell.column+1,cell.value)
            for m in s.merged_cells.ranges:
                d.merge_cells(start_row=m.min_row+2,start_column=m.min_col+1,
                              end_row=m.max_row+2,end_column=m.max_col+1)
        raw=save(w)
        unknown=inspect_template("Накладная.xlsx",raw)
        self.assertTrue(unknown.layout_recognized)
        self.assertFalse(unknown.fields)
        t=inspect_template("Накладная.xlsx",raw,"ПРОВОЗ")
        self.assertEqual(t.detection,"structure")
        targets={(x.sheet,x.address) for f in t.fields for x in f.targets}
        self.assertIn(("Лицевая","O8"),targets)
        self.assertIn(("Оборотная","AH25"),targets)
        self.assertEqual(len(targets),10)

    def test_unknown_does_not_use_known_addresses_by_accident(self):
        book=Workbook(); sheet=book.active; sheet.title="стр1"
        sheet["N6"]="Получатель, не грузоотправитель"
        sheet["N62"]="=1+1"
        sheet["K18"]="Старый адрес"
        sheet.merge_cells("K18:BT18")
        t=inspect_template("ПРОВОЗ.xlsx",save(book))
        self.assertFalse(t.fields)
        picked=next(x for x in manual_candidates(t) if x.address=="K18")
        self.assertFalse(any(x.address=="N62" for x in manual_candidates(t)))
        t=add_manual_fields(t,[("loading_address",picked)])
        result,_=generate(t,{"loading_address_manual":"Подтверждённый новый адрес"},set())
        after=load_workbook(io.BytesIO(result))
        self.assertEqual(after["стр1"]["K18"].value,"Подтверждённый новый адрес")
        self.assertEqual(after["стр1"]["N62"].value,"=1+1")
        self.assertEqual(after["стр1"]["N6"].value,sheet["N6"].value)

    def test_block_formula_and_document_number_blank(self):
        book=plain("svs.xlsx")
        book["стр1"]["BT3"]=None
        t=inspect_template("декл СВС.xlsx",save(book))
        self.assertFalse(validate(t.fields,{},set(f.key for f in t.fields)))
        book["стр1"]["BT3"]="=1+1"
        t=inspect_template("декл СВС.xlsx",save(book))
        self.assertFalse(any(x.address=="BT3" for f in t.fields for x in f.targets))

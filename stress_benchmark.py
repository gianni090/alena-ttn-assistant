"""3,000 deterministic synthetic stress queries, independent of ranker outputs.

Twelve categories x 250 rows. Ground truth comes from corpus recipes and
explicit case construction, never the NLP's tokens, scores or results.
Entire destination families are held out from rule tuning. This is still
synthetic, with related examples; not a statistically independent real sample.
"""
from __future__ import annotations
from dataclasses import dataclass
from time import perf_counter
from random import Random
from collections import Counter
import hashlib, json, re
from math import ceil
from statistics import median
from large_catalog import large_groups, large_entries, root_folder
from catalog import SearchIndex, search, auto_choice
from demo_catalog import SELLERS, _seller_index

SEED=20261222
P='ПРОВОЗ'
D='декл СВС'
# Family selection fixed before observing results. All their branches are in
# validation. Distinct linguistic patterns are reserved for these rows.
HOLDOUT_FAMILIES=('АО Астон','АЗТ','Агроэко','Агро Зерно Юг','Абсолют ООО',
                   'Амилко','ДонАгро','Вектор Зерно','ВолгаЗерно','АгроПорт',
                   'Нива Юга','Полевой Альянс','Мельничный союз','Элеватор Поле',
                   'База Озёрная','НУФ Миллерово','Агрофуд Терминал')

@dataclass(frozen=True)
class Case:
    id:str
    query:str
    folder:str
    variant:str
    category:str
    split:str
    supplier:str=''
    anchor:str=''

def split_for(folder):
    return 'Контроль' if any(folder==f or folder.startswith(f+' (') or folder.startswith(f+'-') for f in HOLDOUT_FAMILIES) else 'Разработка'

def _variant(variant, holdout):
    return ('провоза' if holdout else 'провоз') if variant==P else ('декларацию СВС' if holdout else 'декларация СВС')

def _typo(value,rng):
    # A single random editorial error, without querying the search vocabulary.
    words=list(re.finditer(r'[А-Яа-яЁё]{5,}',value))
    if not words:
        return value+'ъ'
    word=rng.choice(words)
    s=word.group()
    choices=[i for i in range(1,len(s)-1) if s[i]!=s[i+1]]
    i=rng.choice(choices) if choices else 1
    edit=rng.randrange(3)
    v=(s[:i]+s[i+1:] if edit==0 else
       s[:i]+s[i+1]+s[i]+s[i+2:] if edit==1 else
       s[:i]+s[i]+s[i:])
    return value[:word.start()]+v+value[word.end():]

def build_cases():
    groups=large_groups()
    folders=list(groups)
    rng=Random(SEED)
    cases=[]
    for i,folder in enumerate(folders):
        split=split_for(folder)
        hold=split=='Контроль'
        form=P if i%2==0 or folder=='Деметра Трейдинг' else D
        alt=D if form==P and folder!='Деметра Трейдинг' else P
        label=folder
        other=folders[(i+57)%len(folders)]
        alt_type=_variant(alt,hold)
        typ=_variant(form,hold)
        # Explicit source file supplier, taken from an existing nonarchive
        # recipe; no guessing a surname from search results.
        e=rng.choice([e for e in groups[folder] if e.variant==form and not e.archived])
        seller=SELLERS[_seller_index(e.route,e.serial)][0]
        short=' '.join(seller.split()[1:]).split(' ')[0]
        typo=_typo(label,rng)
        # Labels below deliberately distinguish new sender from explicit
        # requested older file. Contradictions and absent routes never auto.
        missing_type=(f'{label}, нужна накладная' if hold else f'ТТН {label}')
        if folder=='Деметра Трейдинг':
            # Only one type there, so missing-type query is not ambiguous.
            missing_type='Деметра Трейдинг декл СВС'
        templates=[
            ('Точное название',f'{label} {form}',folder,form,''),
            ('Перестановка и пунктуация',f'{alt_type} / «{label.upper() }»',folder,alt,''),
            ('Разговорная речь',f'Лен, пожалуйста, на «{label}» сделай {typ}, заберу после обеда' if hold else f'Алён, нужна {typ} на {label}, скинь сегодня',folder,form,''),
            ('Одна опечатка',f'{typ} — {typo}' if hold else f'{typo} {form}',folder,form,''),
            ('Явное старое хозяйство',f'Бланк {form} для {label}, {seller}' if hold else f'{label} {short} {form}',folder,form,short),
            ('Новое хозяйство',f'{typ} на {label}; грузоотправитель: ООО «Северное Полюшко»' if hold else f'Сделай {form} на {label} от ООО Вымышленное Хозяйство',folder,form,''),
            ('Явное исправление маршрута',f'Вместо {other} — на {label}, {form}' if hold else f'Не на {other}, а на {label}, {form}',folder,form,''),
            ('Не указан тип',missing_type,'','',''),
            ('Два разных типа',f'{label}: провоз или декл СВС' if hold else f'{label} ПРОВОЗ декл СВС','','',''),
            ('Два направления',f'{label} либо {other}, {form}' if hold else f'{label} или {other}, {form}','','',''),
            ('Несуществующий филиал',f'{label}, филиал в Петропавловске-Камчатском, {form}' if hold else f'{label} филиал Якутск {form}','','',''),
            ('Отсутствующий старый файл',f'Найди старый шаблон {label} {form} Неназванцев' if hold else f'{label} {form} файл Захолустьев','','',''),
        ]
        for j,(category,query,expected,variant,supplier) in enumerate(templates):
            cases.append(Case(f'{i+1:03d}-{j+1:02d}',query,expected,variant,category,split,supplier,folder))
    assert len(cases)==3000
    assert len({c.query.strip().casefold() for c in cases})==3000
    assert all(c.folder in groups and any(e.variant==c.variant and not e.archived and (not c.supplier or c.supplier.casefold() in e.name.casefold()) for e in groups[c.folder]) for c in cases if c.folder)
    return tuple(cases)

def dataset_id(cases):
    return hashlib.sha256(json.dumps([c.__dict__ for c in cases],sort_keys=True,ensure_ascii=False).encode()).hexdigest()[:16]

def run_stress_benchmark(*,split=None,index=None,progress=None):
    cases=build_cases()
    selected=[c for c in cases if split is None or c.split==split]
    entries=large_entries()
    t=perf_counter()
    ix=index if index is not None else SearchIndex(entries)
    build_ms=(perf_counter()-t)*1000
    rows=[]
    for i,c in enumerate(selected,1):
        t=perf_counter()
        hits=search(entries,c.query,index=ix)
        choice,reason=auto_choice(hits,c.query)
        ms=(perf_counter()-t)*1000
        def relevant(h):
            return bool(h and c.folder and root_folder(h.entry)==c.folder and h.variant==c.variant and
                        not h.entry.archived and (not c.supplier or c.supplier.casefold() in h.entry.name.casefold()))
        good=relevant(choice) if c.folder else choice is None
        rows.append({'ID':c.id,'Выборка':c.split,'Сценарий':c.category,'Запрос':c.query,
                     'Ожидалось':f'{c.folder} · {c.variant} {c.supplier}'.strip() if c.folder else 'Не выбирать автоматически',
                     'Автовыбор':choice.entry.path if choice else '', 'Верно':good,
                     'Однозначный':bool(c.folder),'Top-1':relevant(hits[0]) if hits else False,
                     'Top-5':any(relevant(h) for h in hits[:5]),'Уточнение':not bool(choice),
                     'Причина':reason, 'мс':round(ms,2)})
        if progress and (i%100==0 or i==len(selected)):
            progress(i,len(selected))
    return rows,round(build_ms,2),dataset_id(cases)

def metrics(rows):
    if not rows:
        return dict(total=0)
    pos=[r for r in rows if r['Однозначный']]
    neg=[r for r in rows if not r['Однозначный']]
    auto=[r for r in rows if r['Автовыбор']]
    times=sorted(r['мс'] for r in rows)
    return dict(total=len(rows),correct=sum(r['Верно'] for r in rows),
                positive=len(pos),positive_correct=sum(r['Верно'] for r in pos),
                negative=len(neg),safe=sum(r['Верно'] for r in neg),
                auto=len(auto),unsafe=sum(not r['Верно'] for r in auto),
                positive_abstain=sum(r['Уточнение'] for r in pos),
                top1=sum(r['Top-1'] for r in pos),top5=sum(r['Top-5'] for r in pos),
                p50_ms=round(median(times),2),p95_ms=times[ceil(.95*len(times))-1])

def summary(rows,key):
    return [{key:v,**metrics([r for r in rows if r[key]==v])} for v in dict.fromkeys(r[key] for r in rows)]

if __name__=='__main__':
    import argparse
    parser=argparse.ArgumentParser()
    parser.add_argument('--split',choices=['Разработка','Контроль'])
    parser.add_argument('--output')
    args=parser.parse_args()
    rows,build,dataset=run_stress_benchmark(split=args.split)
    print(dataset,'index ms',build)
    print(metrics(rows))
    for r in summary(rows,'Сценарий'):
        print(r)
    if args.output:
        with open(args.output,'w',encoding='utf-8') as f:
            json.dump({'dataset':dataset,'build_ms':build,'rows':rows},f,ensure_ascii=False,indent=2)

"""Simulated working folder: realistic file names; fictional parties and values.

The corpus labels (route/variant) are evaluation truth, NOT inputs to path search.
All Excel files retain a prominent non-production watermark and metadata marker.
"""
from __future__ import annotations
import io
import zipfile
from functools import lru_cache
from pathlib import Path
from xml.sax.saxutils import escape
from catalog import Entry, SIMULATION_ARCHIVE_COMMENT, SIMULATION_CREATOR

ROOT = 'Общие ТТН'
FORM_FILES = {'ПРОВОЗ': 'provoz.xlsx', 'декл СВС': 'svs.xlsx'}
# Generic fictional combinations, based on the naming conventions of the
# supplied examples. No actual partner data or identifiers are reproduced.
SELLERS = (
    ('ООО Рассвет', 'ООО «Рассвет»'),
    ('КФХ Ветров И.Н.', 'КФХ Ветров И.Н.'),
    ('ООО Южная Нива', 'ООО «Южная Нива»'),
    ('ИП Лапин С.В.', 'ИП Лапин С.В.'),
    ('ООО Зерновой союз', 'ООО «Зерновой союз»'),
    ('КФХ Рябов А.С.', 'КФХ Рябов А.С.'),
    ('ООО Донское поле', 'ООО «Донское поле»'),
    ('ИП Сомов П.В.', 'ИП Сомов П.В.'),
    ('ООО Луговое', 'ООО «Луговое»'),
    ('КФХ Ковалёв Д.А.', 'КФХ Ковалёв Д.А.'),
    ('ООО Озёрная Нива', 'ООО «Озёрная Нива»'),
    ('КФХ Белов М.И.', 'КФХ Белов М.И.'),
    ('ООО Хлебное поле', 'ООО «Хлебное поле»'),
    ('КФХ Громов В.К.', 'КФХ Громов В.К.'),
    ('ООО Исток', 'ООО «Исток»'),
    ('ИП Панов Д.С.', 'ИП Панов Д.С.'),
    ('ООО Степная долина', 'ООО «Степная долина»'),
    ('КФХ Лесков Н.А.', 'КФХ Лесков Н.А.'),
    ('ООО Полюс Зерно', 'ООО «Полюс Зерно»'),
    ('ИП Миронов С.Р.', 'ИП Миронов С.Р.'),
)

# Two known folder names and their confirmed route relationship; the other
# destinations are hypothetical. Leaves deliberately mix naming conventions.
# (folder, route, number, directory organisation, abbreviation)
GROUPS = (
    ('Деметра Трейдинг', 'РКХП', 12, 'mixed', 'РКХП'),
    ('НУФ Миллерово', 'НУФ Миллерово', 24, 'mixed', 'НУФ'),
    ('Порт Север', 'Порт Север', 24, 'type', 'Север'),
    ('Элеватор Юг', 'Элеватор Юг', 24, 'year_type', 'Элеватор Юг'),
    ('Зерновой склад', 'Зерновой склад', 20, 'mixed', 'Зерносклад'),
    ('Терминал Запад', 'Терминал Запад', 20, 'type', 'Запад'),
    ('Терминал Восток', 'Терминал Восток', 20, 'year_type', 'Восток'),
    ('База Озёрная', 'База Озёрная', 20, 'type', 'Озёрная'),
    ('Пункт Степной', 'Пункт Степной', 20, 'mixed', 'Степной'),
    ('Элеватор Поле', 'Элеватор Поле', 20, 'type', 'Элеватор Поле'),
    ('Архив/Старые формы', 'Архив', 20, 'type', 'СП-31'),
)


def _seller_index(route: str, serial: int) -> int:
    # Paired declaration variants for the same supplier; Demetra has just
    # ПРОВОЗ, with two older copies of the first supplier names.
    if route == 'РКХП':
        return (serial-1) % 10
    return (serial-1)//2 % len(SELLERS)


def _filename(route: str, prefix: str, variant: str, n: int) -> str:
    name = SELLERS[_seller_index(route,n)][0]
    form = 'ПРОВОЗ' if variant=='ПРОВОЗ' else '(декл СВС)'
    if route=='РКХП':
        # The user confirmed that these 12 files share the same route.
        # Avoid artificial sequence labels; "(2)" resembles normal copied files.
        lead='Деметра' if n in (3,6,9,12) else 'РКХП'
        copy=' (2)' if n>10 else ''
        return f'{lead} {name} {form}{copy}.xlsx'
    if route=='НУФ Миллерово':
        lead='Миллерово' if n in (9,10,19,20) else 'НУФ'
        if n in (5,6,17,18):
            return f'{name} {lead} {form}.xlsx'
        return f'{lead} {name} {form}.xlsx'
    # Natural variation in abbreviations, word order, dates and copy notation.
    # Always keep a legible form type, so the existing spreadsheet editor can
    # identify the form without inventing fields.
    style=(n-1)//2 % 4
    if style==0:
        return f'{prefix} {name} {form}.xlsx'
    if style==1:
        return f'{name} - {prefix} {form}.xlsx'
    if style==2:
        return f'{name} {form} 18.12.2026.xlsx'
    return f'ТТН {prefix} {name} {form} (2).xlsx'


def demo_entries() -> list[Entry]:
    entries=[]
    for folder,route,count,layout,prefix in GROUPS:
        for n in range(1,count+1):
            variant='ПРОВОЗ' if route=='РКХП' or n%2 else 'декл СВС'
            sub = '' if layout=='mixed' else f'/{variant}' if layout=='type' else f'/2026/{variant}'
            name=_filename(route,prefix,variant,n)
            entries.append(Entry(f'{ROOT}/{folder}{sub}/{name}',None,route,variant,n))
    return entries


@lru_cache(maxsize=2)
def _form(variant: str) -> bytes:
    return (Path(__file__).resolve().parent / 'demo_forms' / FORM_FILES[variant]).read_bytes()


def demo_workbook(e: Entry) -> bytes:
    """Populate existing sanitized forms; preserve native Excel layout/rich text.

    The names, addresses, identifiers and timestamps are fictional. Use dummy
    INNs/phones intentionally, not plausible actual identifiers.
    """
    seller=SELLERS[_seller_index(e.route,e.serial)][1]
    substitutions = (
        ('УЧЕБНЫЙ ОБРАЗЕЦ — форма № СП-31', 'СИМУЛЯЦИЯ — НЕ ДЛЯ ПЕРЕВОЗКИ'),
        ('УЧЕБНЫЙ ОБРАЗЕЦ — оборотная сторона СП-31','СИМУЛЯЦИЯ — НЕ ДЛЯ ПЕРЕВОЗКИ'),
        ('ООО «Учебный поставщик __DEMO_SERIAL__»',seller),
        ('ООО «Учебный заказчик»','ООО «Донские поставки»'),
        ('г. Учебный','Ростовская обл., п. Луговой'),
        ('Учебный получатель: ',''),
        ('Учебный пункт ',''),
        ('Учебнов У.У.','Волков И.П.'),
        ('УЧЕБНАЯ-ДЕКЛ-','Д-2026-'),
        ('УЧЕБНЫЙ-','СП-31-'),
        ('__DEMO_ROUTE__',e.route),
        ('__DEMO_SERIAL__',f'{e.serial:02d}'),
    )
    out=io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(_form(e.variant))) as source, zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as result:
        for part in source.infolist():
            data=source.read(part)
            if part.filename=='xl/sharedStrings.xml':
                for old,new in substitutions:
                    data=data.replace(old.encode('utf-8'),escape(new).encode('utf-8'))
            elif part.filename=='docProps/core.xml':
                # Survives ordinary saves and the application-generated copy.
                data=data.replace('Учебный каталог ТТН'.encode('utf-8'),SIMULATION_CREATOR)
            result.writestr(part,data)
    return out.getvalue()


def demo_zip(entries: list[Entry] | tuple[Entry, ...] | None = None) -> bytes:
    out=io.BytesIO()
    with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
        z.comment=SIMULATION_ARCHIVE_COMMENT
        for e in demo_entries() if entries is None else entries:
            z.writestr(e.path,demo_workbook(e))
    return out.getvalue()

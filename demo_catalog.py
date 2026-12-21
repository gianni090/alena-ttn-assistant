"""Clearly marked, fictitious training corpus; no uploaded company files."""
from __future__ import annotations
import io
import zipfile
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font
from catalog import Entry

ROOT = 'Общие ТТН — УЧЕБНАЯ ПАПКА'


def demo_entries() -> list[Entry]:
    entries = []
    # Named destinations correspond to the confirmed search workflow only.
    # All workbook values and example companies/signers are fictional.
    groups = [
        ('Деметра Трейдинг', 'РКХП', 12),
        ('НУФ Миллерово', 'НУФ Миллерово', 24),
        ('Учебный порт Север', 'Учебный порт Север', 24),
        ('Учебный элеватор Юг', 'Учебный элеватор Юг', 24),
        ('Учебный зерновой склад', 'Учебный зерновой склад', 20),
        ('Учебный терминал Запад', 'Учебный терминал Запад', 20),
        ('Учебный терминал Восток', 'Учебный терминал Восток', 20),
        ('Учебная база Озёрная', 'Учебная база Озёрная', 20),
        ('Учебный пункт Степной', 'Учебный пункт Степной', 20),
        ('Учебный элеватор Поле', 'Учебный элеватор Поле', 20),
        ('Архив/Старые формы', 'Учебный архив', 20),
    ]
    for folder, route, count in groups:
        for n in range(1, count+1):
            variant = 'ПРОВОЗ' if folder=='Деметра Трейдинг' or n%2 else 'декл СВС'
            sub = '' if folder=='Деметра Трейдинг' else ('/2026/ПРОВОЗ' if variant=='ПРОВОЗ' else '/2026/декл СВС')
            name = f'ТТН шаблон {n:02d} {variant} УЧЕБНЫЙ.xlsx'
            entries.append(Entry(f'{ROOT}/{folder}{sub}/{name}',None,route,variant,n))
    return entries


def demo_workbook(e: Entry) -> bytes:
    """Small synthetic form with marked cells at the known test coordinates."""
    b = Workbook(); a = b.active; a.title = 'стр1'; s2 = b.create_sheet('стр2')
    yellow = PatternFill('solid',fgColor='FFFF00')
    a['A1'] = 'УЧЕБНЫЙ МАКЕТ. НЕ ЯВЛЯЕТСЯ РАБОЧЕЙ ТТН.'
    a['A2'] = f'Назначение: {e.route}. Тип: {e.variant}. Шаблон {e.serial:02d}'
    a['B21'] = 'Грузополучатель'; a['P21'] = f'Учебный получатель: {e.route}'
    a['B24'] = 'Разгрузка'; a['L24'] = f'Учебный маршрут: {e.route}'
    a['B30'] = 'Водитель (заполняет сам)'; a['N30'] = None
    a['B34'] = 'Контроль формулы'; a['N34'] = '=1+1'
    s2['A1'] = 'УЧЕБНЫЙ МАКЕТ. НЕ ДЛЯ ПЕЧАТИ И ПЕРЕВОЗКИ.'
    if e.variant == 'ПРОВОЗ':
        org = f'ООО «УЧЕБНЫЙ ПОСТАВЩИК {e.serial:02d}», ИНН 0000000000, учебный адрес'
        for addr,val in [('N6',org),('L15',org),('CS6','00000001'),('K18','Учебный пункт погрузки'),('S56','Учебная должность'),('H60','Учебная должность'),('CA56','Тестов Т.Т.'),('AJ60','Тестов Т.Т.'),('N62','УЧЕБНАЯ-ДЕКЛ')]:
            a[addr]=val; a[addr].fill=yellow
        s2['AG23']='Тестов Т.Т.'; s2['AG23'].fill=yellow
    else:
        org='ООО «УЧЕБНЫЙ ПОСТАВЩИК», ИНН 0000000000, учебный адрес, тел.: +7 (000) 000-00-01'
        for addr in ('N6','O13','L15'):
            a[addr]=org; a[addr].font=Font(color='FF0000')
        a['BT3']=f'УЧЕБНЫЙ-{e.serial:02d}'; a['BT3'].fill=yellow
    out=io.BytesIO(); b.save(out); return out.getvalue()


def demo_zip() -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
        for e in demo_entries():
            z.writestr(e.path,demo_workbook(e))
    return out.getvalue()

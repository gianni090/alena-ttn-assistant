"""Large reproducible workload based on the directory naming style in the
user's screenshots. It contains 250 destination folders, 40 recipes per folder.
Only the screenshot labels that can be read are transcribed, with truncated
addresses omitted. All file contents, counts per folder, and additional branch
combinations are simulated; no claim that these are actual counterparties.
"""
from __future__ import annotations
from functools import lru_cache
from pathlib import PurePosixPath
from catalog import Entry
from demo_catalog import ROOT, SELLERS, _seller_index, demo_zip

DESTINATIONS = (
    # Existing verified workflow; known route mapping only where confirmed.
    ('Деметра Трейдинг','РКХП','РКХП'),
    ('НУФ Миллерово','НУФ Миллерово','НУФ'),
    # Readable screenshot labels; do not reconstruct clipped street addresses.
    ('Абсолют ООО (Тульская обл.)','Абсолют ООО (Тульская обл.)','Абсолют'),
    ('АВИС (ЛНР, Перевальский м.о.)','АВИС (ЛНР, Перевальский м.о.)','АВИС'),
    ('Агро Зерно Юг (АМТ)','Агро Зерно Юг (АМТ)','АМТ'),
    ('Агро Зерно Юг (Грейн Логистик)','Агро Зерно Юг (Грейн Логистик)','Грейн Логистик'),
    ('Агро Зерно Юг (ИП Попов В.Н.)','Агро Зерно Юг (ИП Попов В.Н.)','Агро Зерно Юг'),
    ('АгроАльянс (Ростов)','АгроАльянс (Ростов)','АгроАльянс'),
    ('АгроТема (Азов)','АгроТема (Азов)','АгроТема'),
    ('Агрофуд Терминал (Астрахань)','Агрофуд Терминал (Астрахань)','Агрофуд'),
    ('Агроэко (Экомикс-Каширское)','Агроэко (Экомикс-Каширское)','Агроэко'),
    ('Агроэко (Экомикс-Гаврильск)','Агроэко (Экомикс-Гаврильск)','Агроэко'),
    ('Агроэко-Восток (Экомикс-Таловая)','Агроэко-Восток (Экомикс-Таловая)','Агроэко-Восток'),
    ('АЗТ (НЗТ, Новороссийск)','АЗТ (НЗТ, Новороссийск)','НЗТ'),
    ('АЗТ (Азов)','АЗТ (Азов)','АЗТ'),
    ('АКВИЛОН (Благо) Верхняя Хава','АКВИЛОН (Благо) Верхняя Хава','АКВИЛОН'),
    ('Аксайская птицефабрика ООО','Аксайская птицефабрика ООО','Аксайская птицефабрика'),
    ('Альтера (Новочеркасск)','Альтера (Новочеркасск)','Альтера'),
    ('Амвросиевская птицефабрика','Амвросиевская птицефабрика','Амвросиевская птицефабрика'),
    ('Амилко','Амилко','Амилко'),
    ('АО Астон (Волгодонск)','АО Астон (Волгодонск)','Астон'),
    ('АО Астон (Глубокий)','АО Астон (Глубокий)','Астон'),
    ('АО Астон (Зимхлебопродукт)','АО Астон (Зимхлебопродукт)','Астон'),
    ('АО Астон (Кагальницкий эл-р)','АО Астон (Кагальницкий эл-р)','Астон'),
    # Retain useful comparison routes from the previous simulation.
    ('Порт Север','Порт Север','Север'),
    ('Элеватор Юг','Элеватор Юг','Элеватор Юг'),
    ('Зерновой склад','Зерновой склад','Зерносклад'),
    ('Терминал Запад','Терминал Запад','Запад'),
    ('Терминал Восток','Терминал Восток','Восток'),
    ('База Озёрная','База Озёрная','Озёрная'),
    ('Пункт Степной','Пункт Степной','Степной'),
    ('Элеватор Поле','Элеватор Поле','Элеватор Поле'),
)
BRANDS=(
    'АгроРесурс','ЗерноЭкспорт','ДонАгро','АгроПоставка','Южный урожай',
    'Грин Агро','Вектор Зерно','Родник Агро','ВолгаЗерно','АгроГарант',
    'Степь Логистика','Зерновая линия','АгроПорт','ХлебТрейд','Союз Элеваторов',
    'Колос Агро','Нива Юга','Зерновой путь','АгроМаяк','СельхозТранс',
    'Полевой Альянс','Мельничный союз'
)
PLACES=('Ростов-на-Дону','Азов','Таганрог','Батайск','Новочеркасск','Зимовники','Морозовск','Миллерово','Сальск','Волгодонск')
N_FOLDERS=250
FILES_PER_FOLDER=40
N_FILES=N_FOLDERS*FILES_PER_FOLDER


def root_folder(entry: Entry) -> str:
    """Top-level destination, irrespective of optional form/archive subfolders."""
    return PurePosixPath(entry.path).parts[1]


def _large_filename(route: str, prefix: str, variant: str, n: int, group_no: int) -> str:
    name=SELLERS[_seller_index(route,n)][0]
    form='ПРОВОЗ' if variant=='ПРОВОЗ' else '(декл СВС)'
    if route=='РКХП':
        lead='Деметра' if n%3==0 else 'РКХП'
        copy=f' ({(n-1)//10+1})' if n>10 else ''
        return f'{lead} {name} {form}{copy}.xlsx'
    style=((n-1)//2+group_no)%5
    if style==0:
        return f'{prefix} {name} {form}.xlsx'
    if style==1:
        return f'{name} - {prefix} {form}.xlsx'
    if style==2:
        return f'{name} {form} 18.12.2026.xlsx'
    if style==3:
        return f'ТТН {prefix} {name} {form} (2).xlsx'
    return f'{prefix} {form} {name}.xlsx'


@lru_cache(maxsize=1)
def large_entries() -> tuple[Entry,...]:
    folders=list(DESTINATIONS)
    for brand in BRANDS:
        for place in PLACES:
            if len(folders)>=N_FOLDERS:
                break
            label=f'{brand} ({place})'
            folders.append((label,label,brand))
    if len(folders)!=N_FOLDERS:
        raise AssertionError('Incorrect workload folder count')
    entries=[]
    for group_no,(folder,route,prefix) in enumerate(folders):
        for n in range(1,FILES_PER_FOLDER+1):
            variant='ПРОВОЗ' if route=='РКХП' or n%2 else 'декл СВС'
            # Avoid making every directory look identical. In some folders
            # old forms coexist with active ones in a real archive subfolder.
            old=group_no>=2 and group_no%7==0 and n>36
            if old:
                sub='/Архив/2025'
            elif group_no>=2 and group_no%5==0:
                sub=f'/{variant}'
            else:
                sub=''
            path=f'{ROOT}/{folder}{sub}/{_large_filename(route,prefix,variant,n,group_no)}'
            entries.append(Entry(path,None,route,variant,n))
    if len({e.path.casefold() for e in entries})!=N_FILES:
        raise AssertionError('Duplicate path in large simulation')
    return tuple(entries)


def large_groups() -> dict[str,list[Entry]]:
    groups={}
    for e in large_entries():
        groups.setdefault(root_folder(e),[]).append(e)
    return groups


def large_part_zip(part: int, folders_per_part: int=25) -> bytes:
    """Materialize 1,000 real XLSX per part, preserving relative paths."""
    groups=list(large_groups().values())
    n_parts=(len(groups)+folders_per_part-1)//folders_per_part
    if not 1<=part<=n_parts:
        raise ValueError('Укажите существующую часть каталога.')
    selected=[e for group in groups[(part-1)*folders_per_part:part*folders_per_part] for e in group]
    return demo_zip(selected)

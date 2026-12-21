"""Reproducible, hand-labelled synthetic evaluation; NOT production accuracy."""
from dataclasses import dataclass
from time import perf_counter

from catalog import SearchIndex, search, auto_choice
from demo_catalog import demo_entries

@dataclass(frozen=True)
class Case:
    query: str
    route: str = ''
    variant: str = ''
    category: str = ''

# Labels are based on the simulated folder structure, not the algorithm's output.
# A blank route means that choosing automatically would be incorrect.
CASES = (
    Case('Сделай ТТН на РКХП','РКХП','ПРОВОЗ','Обычная речь'),
    Case('Алён, нужна накладная на РКХП от ООО «Степной»','РКХП','ПРОВОЗ','Новый отправитель'),
    Case('Подготовь мне бланк на Деметру','РКХП','ПРОВОЗ','Склонение'),
    Case('Деметра Трейдинг','РКХП','ПРОВОЗ','Название'),
    Case('Добрый день, можешь оформить ТТН на Диметру?','РКХП','ПРОВОЗ','Речь / опечатка'),
    Case('Р К Х П','РКХП','ПРОВОЗ','Аббревиатура'),
    Case('р-х-к-п','РКХП','ПРОВОЗ','Аббревиатура'),
    Case('рхкп','РКХП','ПРОВОЗ','Опечатка'),
    Case('rkhp','РКХП','ПРОВОЗ','Латиница'),
    Case('hr[g','РКХП','ПРОВОЗ','Раскладка'),
    Case('Срочно сделай на диаметр ТТН','РКХП','ПРОВОЗ','Расшифровка'),
    Case('На ркхп провзо','РКХП','ПРОВОЗ','Опечатка типа'),
    Case('РКХП, грузоотправитель: ООО Лесное','РКХП','ПРОВОЗ','Реквизиты'),
    Case('РКХП от КФХ Луч, провоз','РКХП','ПРОВОЗ','Реквизиты'),
    Case('РКХП от Степного','РКХП','ПРОВОЗ','Новый отправитель'),
    Case('РКХП ПРОВОЗ шаблон 02','РКХП','ПРОВОЗ','Номер'),
    Case('НУФ Миллерово ПРОВОЗ','НУФ Миллерово','ПРОВОЗ','Название и тип'),
    Case('Алён, оформи ТТН на НУФ Миллерово декл СВС','НУФ Миллерово','декл СВС','Обычная речь'),
    Case('На Миллерово декларация СВС','НУФ Миллерово','декл СВС','Синоним типа'),
    Case('Н У Ф ПРОВОЗ','НУФ Миллерово','ПРОВОЗ','Аббревиатура'),
    Case('НУФ Милерово деклсвс','НУФ Миллерово','декл СВС','Опечатка / слитно'),
    Case('утиные фермы провоз','НУФ Миллерово','ПРОВОЗ','Название'),
    Case('На утиных фермах декл С В С','НУФ Миллерово','декл СВС','Склонение'),
    Case('NUF SVS декларация','НУФ Миллерово','декл СВС','Латиница'),
    Case('Оформи на Миллеровского ПРОВОЗ','НУФ Миллерово','ПРОВОЗ','Склонение'),
    Case('Учебный порт Север провоз','Учебный порт Север','ПРОВОЗ','Другой маршрут'),
    Case('порт Север декл СВС','Учебный порт Север','декл СВС','Другой маршрут'),
    Case('Срочно порт Севре провоз','Учебный порт Север','ПРОВОЗ','Опечатка'),
    Case('порт Севера декл СВС','Учебный порт Север','декл СВС','Склонение'),
    Case('элеватор Юг провоз','Учебный элеватор Юг','ПРОВОЗ','Другой маршрут'),
    Case('Зерновой склад декл СВС','Учебный зерновой склад','декл СВС','Другой маршрут'),
    Case('терминал Запад ПРОВОЗ','Учебный терминал Запад','ПРОВОЗ','Другой маршрут'),
    Case('терминал Запод декл СВС','Учебный терминал Запад','декл СВС','Опечатка'),
    Case('терминал Восток провоз','Учебный терминал Восток','ПРОВОЗ','Другой маршрут'),
    Case('терминал Восотк декл СВС','Учебный терминал Восток','декл СВС','Опечатка'),
    Case('база Озерная провоз','Учебная база Озёрная','ПРОВОЗ','Ё/Е'),
    Case('база Озёрную декл СВС','Учебная база Озёрная','декл СВС','Склонение'),
    Case('пункт Степной провоз','Учебный пункт Степной','ПРОВОЗ','Другой маршрут'),
    Case('элеватор Поле декл СВС','Учебный элеватор Поле','декл СВС','Другой маршрут'),
    Case('НУФ Миллерово','',category='Тип не указан'),
    Case('терминал Восток','',category='Тип не указан'),
    Case('Учебный элеватор','',category='Неоднозначный маршрут'),
    Case('РКХП декл СВС','',category='Несуществующий тип'),
    Case('РКХП НУФ','',category='Противоречие'),
    Case('НУФ ПРОВОЗ декл СВС','',category='Противоречие'),
    Case('РКХП или Миллерово','',category='Альтернатива'),
    Case('РКХП не провоз','',category='Отрицание'),
    Case('НУФ без декларации','',category='Отрицание'),
    Case('Неизвестный порт Альфа провоз','',category='Нет маршрута'),
    Case('РКХП другая неизвестная организация','',category='Лишнее условие'),
    Case('ПРОВОЗ','',category='Нет маршрута'),
    Case('Сделай ТТН','',category='Нет маршрута'),
    Case('Архив','',category='Старые формы'),
    Case('НУФ неизвестная фамилия декл СВС','',category='Нет точного файла'),
    Case('РКХП от ООО Степной на НУФ','',category='Противоречие после отправителя'),
    Case('ТТН НУФ Миллерово не декл СВС','',category='Отрицание'),
    Case('терминал Запад Восток провоз','',category='Два маршрута'),
    Case('РКХП шаблон 99','',category='Несуществующий номер'),
    Case('Порт Северион провоз','',category='Нет маршрута'),
    Case('НУФ или РКХП','',category='Альтернатива'),
)

def run_search_benchmark(search_fn=search, auto_fn=auto_choice, *, use_index=True):
    entries=demo_entries()
    index=SearchIndex(entries) if use_index else None
    rows=[]
    for c in CASES:
        started=perf_counter()
        hits=search_fn(entries,c.query,**({'index':index} if use_index else {}))
        choice,_=auto_fn(hits,c.query)
        elapsed=(perf_counter()-started)*1000
        def relevant(h):
            return bool(h and c.route and h.entry.route==c.route and h.entry.variant==c.variant)
        good=relevant(choice) if c.route else choice is None
        rows.append({
            'Запрос':c.query, 'Сценарий':c.category,
            'Ожидалось':f'{c.route} · {c.variant}' if c.route else 'Не выбирать автоматически',
            'Подобрано':f'{choice.entry.route} · {choice.entry.variant}' if choice else 'Уточнение',
            'Верно':good, 'Однозначный':bool(c.route), 'Автовыбор':choice is not None,
            'Top-1':relevant(hits[0]) if hits else False, 'Top-5':any(relevant(h) for h in hits[:5]),
            'мс':round(elapsed,2)})
    return rows

def metrics(rows):
    positive=[r for r in rows if r['Однозначный']]
    negative=[r for r in rows if not r['Однозначный']]
    automatic=[r for r in rows if r['Автовыбор']]
    return {
        'total':len(rows), 'correct':sum(r['Верно'] for r in rows),
        'positive':len(positive), 'positive_correct':sum(r['Верно'] for r in positive),
        'safe':sum(r['Верно'] for r in negative), 'negative':len(negative),
        'auto_correct':sum(r['Верно'] for r in automatic), 'auto':len(automatic),
        'top1':sum(r['Top-1'] for r in positive), 'top5':sum(r['Top-5'] for r in positive),
    }

if __name__=='__main__':
    rows=run_search_benchmark()
    print(metrics(rows))
    for r in rows:
        if not r['Верно']:
            print('FAIL',r['Запрос'],'=>',r['Подобрано'],'|',r['Ожидалось'])

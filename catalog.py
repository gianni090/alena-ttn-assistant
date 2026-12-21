"""Session-local catalog. Paths are labels, never filesystem destinations."""
from __future__ import annotations

from dataclasses import dataclass, field
from functools import cached_property
import hashlib
import io
import json
from pathlib import PurePosixPath
import re
import zipfile

import xlrd
from openpyxl import load_workbook

CATALOG_API_VERSION = "0.13.1"

MAX_FILES = 10_000
MAX_FILE_BYTES = 16 * 1024 * 1024
MAX_TOTAL_BYTES = 128 * 1024 * 1024
MAX_ZIP_EXPANDED_BYTES = 1024 * 1024 * 1024
MAX_ZIP_MEMBERS = 100_000
MAX_MANIFEST_FILES = 25_000
MAX_MANIFEST_BYTES = 16 * 1024 * 1024
EXTENSIONS = {'.xls', '.xlsx'}
SIMULATION_ARCHIVE_COMMENT = b'alena-ttn:simulated-catalog:v2'
SIMULATION_CREATOR = b'ALENA_TTN_SIMULATION'
SIMULATION_WATERMARK = 'СИМУЛЯЦИЯ — НЕ ДЛЯ ПЕРЕВОЗКИ'

# Conversational filler, not business identifiers. Keep destination, subtype,
# names, numeric template numbers and other potentially meaningful constraints.
STOP = set("""а и на по в во от до из за с со для о об к ко у мне нам тебя ты вы это этот эти ту тут там вот
пожалуйста пж лен ален алена аленка привет доброго утра доброе добрый день вечер утро подскажи скажи сделай сделайте нужна нужны
нужно ттн ттнки ттнку ттнок ттнка накладную накладная накладной товарно транспортная товарная транспортную
файл файлы бланк бланки шаблон шаблоны сейчас делаешь делаете если да то скинь отправь
номер машину машины машина едет поедет будет подготовь приготовь оформи оформите найди найти подбери
подобрать давай давайте сможешь можешь можете надо пожалуйста срочно сегодня завтра утром вечером
рейс рейса сделаем сделать оформить подготовить подобрать выдать выпиши выписать забери скиньте
эксель excel xls xlsx документ документы мне бы нам бы еще опять один одну такую такой именно
получатель грузополучатель направление маршрут тип вариант форму форма формы получателя грузополучателя
ооо оао пао ао зао ип кфх г город ст станица пос поселок
""".split())

# Explicit spellings/inflections of established route names, not an unrestricted
# mapping of all similar business names.
_ALIASES = {
    **dict.fromkeys(("деметры","деметру","деметрой","деметре","диметра","диметру","диметре","диметры"), "деметра"),
    **dict.fromkeys(("трейдинга","трейдингу","трейдинге","трейдингом","трейдінг","трейденг"), "трейдинг"),
    **dict.fromkeys(("миллерова","миллерове","миллерову","миллеровский","миллеровского","милерово","миллерово"), "миллерово"),
    **dict.fromkeys(("рхкп","ркхп","rkhp","rkhп","pkxp","рkхp","hr[g"), "ркхп"),
    **dict.fromkeys(("nuf","yea"), "нуф"),
    **dict.fromkeys(("свс","svs","cdc"), "свс"),
    **dict.fromkeys(("провоза","провозу","провозе","провозом","провос","провзо","provoz"), "провоз"),
    **dict.fromkeys(("декла","декл","деклсвс","decl"), "декл"),
    **dict.fromkeys(("утиных","утиные","утиным","утиными"), "утиные"),
    **dict.fromkeys(("ферме","фермах","ферм","фермы"), "фермы"),
}


def norm(value: str) -> str:
    return ' '.join(re.findall(r'[а-яa-z0-9]+', value.casefold().replace('ё','е')))


def tokens(value: str) -> list[str]:
    value = value.casefold().replace('ё','е')
    # Spoken abbreviations separated by spaces or hyphens; wrong keyboard
    # layout for the exact known abbreviation РКХП contains a literal "[".
    value = re.sub(r'(?<![а-яa-z0-9])hr\[g(?![а-яa-z0-9])', 'ркхп', value)
    value = re.sub(r'(?<![а-яa-z0-9])р[\s.-]+(?:к[\s.-]+х|х[\s.-]+к)[\s.-]+п(?![а-яa-z0-9])', 'ркхп', value)
    value = re.sub(r'(?<![а-яa-z0-9])н[\s.-]+у[\s.-]+ф(?![а-яa-z0-9])', 'нуф', value)
    value = re.sub(r'(?<![а-яa-z0-9])с[\s.-]+в[\s.-]+с(?![а-яa-z0-9])', 'свс', value)
    value = re.sub(r'(?<![а-яa-z0-9])деклсвс(?![а-яa-z0-9])', 'декл свс', value)
    value = re.sub(r'(?<![а-яa-z0-9])эл[\s.-]+р(?![а-яa-z0-9])','элеватор',value)
    result = []
    for t in norm(value).split():
        if t.startswith('деклар'):
            t = 'декл'
        else:
            t = _ALIASES.get(t, t)
        if t.isdigit() and len(t) <= 4:
            t = str(int(t))
        result.append(t)
    return result


def path_label(name: str) -> str:
    value = name.replace('\\', '/').strip('/')
    parts = value.split('/')
    if not value or name.startswith(('/', '\\')) or re.match(r'^[A-Za-z]:',value) or any(p in ('','..','.') for p in parts):
        raise ValueError('Некорректный относительный путь в каталоге.')
    return '/'.join(parts)


def supported(path: str) -> bool:
    p = PurePosixPath(path)
    return p.suffix.lower() in EXTENSIONS and not any(part.startswith(('~$', '.')) or part == '__MACOSX' for part in p.parts)


def is_simulated_workbook(data: bytes) -> bool:
    """Identify a generated sample after renaming, unpacking or saving.
    Bounded OOXML metadata reads only; no macros/links or workbook evaluation.
    Legacy samples used the previous visual label.
    """
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as book:
            for name in ('docProps/core.xml','xl/sharedStrings.xml','xl/worksheets/sheet1.xml','xl/worksheets/sheet2.xml'):
                try:
                    info=book.getinfo(name)
                except KeyError:
                    continue
                if info.file_size>512*1024:
                    continue
                raw=book.read(info)
                if (SIMULATION_CREATOR in raw or SIMULATION_WATERMARK.encode('utf-8') in raw
                    or 'УЧЕБНЫЙ ОБРАЗЕЦ'.encode('utf-8') in raw
                    or 'Учебный каталог ТТН'.encode('utf-8') in raw):
                    return True
    except (OSError,ValueError,RuntimeError,zipfile.BadZipFile,NotImplementedError):
        pass
    return False


class ArchiveSource:
    """One ZIP per session. Read only the chosen workbook, not all Excel bytes."""
    def __init__(self, data: bytes):
        self.digest = hashlib.sha256(data).hexdigest()
        self.zip = zipfile.ZipFile(io.BytesIO(data))
        self.simulation_marked = self.zip.comment == SIMULATION_ARCHIVE_COMMENT

    def read(self, member: str) -> bytes:
        with self.zip.open(member) as f:
            data = f.read(MAX_FILE_BYTES + 1)
        if not data or len(data) > MAX_FILE_BYTES:
            raise ValueError("Excel пуст или превышает 16 МБ.")
        return data


@dataclass(frozen=True)
class Entry:
    path: str
    data: bytes | None = None
    # Synthetic demo recipe, never a production document.
    route: str = ''
    variant: str = ''
    serial: int = 0
    archive: ArchiveSource | None = field(default=None, repr=False, compare=False)
    member: str = ''
    manifest_size: int | None = None

    @property
    def demo_recipe(self) -> bool:
        return self.data is None and self.archive is None and self.manifest_size is None

    @cached_property
    def simulation_marked(self) -> bool:
        # Keep the ZIP path-only and lazy. If the archive marker was lost,
        # the caller verifies the workbook metadata when opening a candidate.
        if self.demo_recipe:
            return True
        if self.archive is not None and self.archive.simulation_marked:
            return True
        if 'учебная папка' in self.path.casefold() or 'учебный' in self.name.casefold():
            return True
        if self.data is not None and self.name.lower().endswith('.xlsx'):
            return is_simulated_workbook(self.data)
        return False

    def read_data(self) -> bytes:
        if self.data is not None:
            return self.data
        if self.archive is not None:
            return self.archive.read(self.member)
        if self.manifest_size is not None:
            raise ValueError("Это запись каталога. Загрузите выбранный Excel отдельно.")
        raise ValueError("Для учебной записи используйте генератор бланка.")

    @property
    def name(self) -> str:
        return PurePosixPath(self.path).name

    @property
    def folder(self) -> str:
        return str(PurePosixPath(self.path).parent)

    @cached_property
    def archived(self) -> bool:
        # Do not mistake real place names (Старый Оскол, Староминская)
        # for an archive. Only explicit archive/old-form markers.
        for segment in PurePosixPath(self.path).parts:
            words=set(tokens(segment))
            if any(t.startswith(('архив','устарев')) or t in {'old','archive'} for t in words):
                return True
            if norm(segment) in {'старые','старый','старое','старая'} or (
                words & {'старые','старый','старое','старая','старых'} and
                words & {'формы','форма','шаблон','шаблоны','бланки','бланк','ттн'}
            ):
                return True
        return False

    @cached_property
    def id(self) -> str:
        h = hashlib.sha256(self.path.encode('utf-8'))
        if self.data is not None:
            h.update(self.data)
        elif self.archive is not None:
            h.update(self.archive.digest.encode())
            h.update(self.member.encode('utf-8'))
        elif self.manifest_size is not None:
            h.update(f'manifest:{self.manifest_size}'.encode())
        else:
            h.update(f'{self.route}:{self.variant}:{self.serial}'.encode())
        return h.hexdigest()[:20]


def from_manifest(raw: bytes) -> list[Entry]:
    """Read metadata only; never resolve paths on the cloud host."""
    if not raw or len(raw)>MAX_MANIFEST_BYTES:
        raise ValueError("JSON каталога пуст или больше 16 МБ.")
    try:
        payload=json.loads(raw)
    except (ValueError,UnicodeError) as exc:
        raise ValueError("Некорректный JSON каталога.") from exc
    if not isinstance(payload,dict) or payload.get('schema')!='alena-ttn-catalog-v1' or not isinstance(payload.get('files'),list):
        raise ValueError("Выберите JSON, созданный помощником сетевой папки.")
    files=payload['files']
    if not files or len(files)>MAX_MANIFEST_FILES:
        raise ValueError("Каталог должен содержать от 1 до 25 000 файлов.")
    seen=set()
    entries=[]
    for f in files:
        if not isinstance(f,dict) or not isinstance(f.get('path'),str) or type(f.get('size')) is not int:
            raise ValueError("Некорректная запись каталога.")
        name=f['path']
        if len(name)>1024 or any(ord(c)<32 for c in name):
            raise ValueError("Недопустимый путь каталога.")
        path=path_label(name)
        if len(PurePosixPath(path).parts)<2 or not supported(path) or not 0<f['size']<=MAX_FILE_BYTES:
            raise ValueError("Некорректный путь или размер Excel в каталоге.")
        if path.casefold() in seen:
            raise ValueError("В каталоге повторяются пути Excel.")
        seen.add(path.casefold())
        entries.append(Entry(path,manifest_size=f['size']))
    return entries


def verify_manifest_upload(entry: Entry, name: str, data: bytes) -> None:
    if entry.manifest_size is None or name!=entry.name or len(data)!=entry.manifest_size:
        raise ValueError("Имя или размер Excel не совпадает с каталогом. Выберите точный файл либо обновите JSON.")
    # A name and size match is not proof of same path; user also confirms it.
    if not data or len(data)>MAX_FILE_BYTES:
        raise ValueError("Excel пуст или слишком большой.")


def collect(items) -> tuple[list[Entry], list[str]]:
    entries, warnings = [], []
    seen: set[str] = set()
    total = 0
    for name, data in items:
        path = path_label(name)
        if not supported(path):
            continue
        if path.casefold() in seen:
            warnings.append(f'Повторяющийся путь пропущен: {path}')
            continue
        if len(data) > MAX_FILE_BYTES or not data:
            warnings.append(f'Пустой или слишком большой файл пропущен: {path}')
            continue
        total += len(data)
        if len(entries) >= MAX_FILES or total > MAX_TOTAL_BYTES:
            raise ValueError('Каталог превышает 10 000 Excel-файлов или 128 МБ загруженных файлов. Попробуйте ZIP или разделите каталог.')
        seen.add(path.casefold())
        entries.append(Entry(path, data))
    return entries, warnings


def from_zip(data: bytes) -> tuple[list[Entry], list[str]]:
    if len(data) > MAX_TOTAL_BYTES:
        raise ValueError('ZIP превышает 128 МБ.')
    source = ArchiveSource(data)
    entries, warnings = [], []
    total = 0
    seen = set()
    try:
        infos = source.zip.infolist()
        if len(infos) > MAX_ZIP_MEMBERS:
            raise ValueError('Слишком много объектов в ZIP. Разделите архив.')
        for f in infos:
            if f.is_dir():
                continue
            name = path_label(f.filename)
            if not supported(name):
                continue
            if f.flag_bits & 1:
                raise ValueError('Зашифрованные ZIP не поддерживаются.')
            if f.file_size > MAX_FILE_BYTES:
                raise ValueError('В ZIP есть Excel размером более 16 МБ.')
            if name.casefold() in seen:
                raise ValueError(f'В ZIP повторяется путь: {name}. Удалите дубликат из архива.')
            if not f.file_size:
                warnings.append(f'Пустой файл пропущен: {name}')
                continue
            total += f.file_size
            if len(entries) >= MAX_FILES or total > MAX_ZIP_EXPANDED_BYTES:
                raise ValueError('ZIP содержит более 10 000 Excel или 1 ГБ распакованных данных. Разделите архив.')
            seen.add(name.casefold())
            entries.append(Entry(name, archive=source, member=f.filename))
        return entries, warnings
    except Exception:
        source.zip.close()
        raise


def content_text(entry: Entry, data: bytes | None = None) -> str:
    """Optional bounded content index. No formulas, macros or links executed."""
    if entry.demo_recipe and data is None:
        return entry.route + ' ' + entry.variant
    blob = entry.read_data() if data is None else data
    parts = []
    if entry.name.lower().endswith('.xls'):
        book = xlrd.open_workbook(file_contents=blob, on_demand=True)
        try:
            for sheet in book.sheets()[:5]:
                for r in range(min(sheet.nrows, 220)):
                    parts.extend(str(v)[:450] for v in sheet.row_values(r, 0, min(sheet.ncols, 300)) if isinstance(v,str) and v.strip())
                    if len(parts) >= 900:
                        break
                if len(parts) >= 900:
                    break
        finally:
            book.release_resources()
    else:
        book = load_workbook(io.BytesIO(blob), read_only=True, data_only=True, keep_links=False)
        try:
            for sheet in book.worksheets[:5]:
                for row in sheet.iter_rows(min_row=1, max_row=min(sheet.max_row or 1,220), min_col=1, max_col=min(sheet.max_column or 1,300), values_only=True):
                    parts.extend(v[:450] for v in row if isinstance(v,str) and v.strip())
                    if len(parts) >= 900:
                        break
                if len(parts) >= 900:
                    break
        finally:
            book.close()
    return ' '.join(p for p in parts if SIMULATION_WATERMARK not in p and 'УЧЕБНЫЙ ОБРАЗЕЦ' not in p)[:60_000]


RKHP_WORDS = {'ркхп','деметра'}
NUF_WORDS = {'нуф','миллерово'}
TYPE_WORDS = {'провоз','декл','свс'}
GENERIC = {'учебный','учебная','учебное','пример','образец','общие','общая','сп','31','порт','терминал','элеватор','склад','база','пункт'}


def _route(words: set[str]) -> str:
    rk = bool(words & RKHP_WORDS)
    # Миллерово is a city, not a unique counterparty. Other branches in the
    # same city must remain discoverable and must not be classified as НУФ.
    nu = 'нуф' in words or {'утиные','фермы'} <= words
    return 'conflict' if rk and nu else 'rkhp' if rk else 'nuf' if nu else ''


def _variant(words: set[str]) -> str:
    prov, svs = 'провоз' in words, {'декл','свс'} <= words
    return 'conflict' if prov and svs else 'ПРОВОЗ' if prov else 'декл СВС' if svs else ''


def route_query(query: str) -> str:
    """Separate explicitly marked new consignor data from route selection.

    RKHP keeps the confirmed workflow. For other destinations require an
    explicit form type and a meaningful route before a labelled sender or
    "от ООО/ИП/КФХ". Preserve conflicting constraints; never infer equivalence
    of real workbooks merely because the sender was omitted.
    """
    if re.search(r'\b(?:не|без|или|либо|кроме)\b', query, re.I):
        return query
    clause = re.search(r'\b(?:грузоотправитель|поставщик|пункт погрузки|дата отгрузки)\s*[:—-]|\bот\s+(?=[а-яa-z])', query, re.I)
    if not clause:
        return query
    head = query[:clause.start()].strip(' ,;:-')
    tail = query[clause.start():]
    head_words=set(tokens(head))
    known_rkhp = _route(head_words)=='rkhp'
    marked_sender=bool(re.match(r'(?i)(?:грузоотправитель|поставщик)\s*[:—-]|от\s+(?:ооо|ип|кфх|ао|пао|зао)\b',tail))
    route_words=head_words-STOP-TYPE_WORDS-GENERIC
    explicit_old=bool(re.search(r'\b(?:старый|старого|исходный|исходного|предыдущий|прежний)\s+(?:файл|бланк|шаблон)',head,re.I))
    if not known_rkhp and not (marked_sender and _variant(head_words) in ('ПРОВОЗ','декл СВС') and route_words and not explicit_old):
        return query
    tail_words=set(tokens(tail))
    for term in sorted((RKHP_WORDS | {'нуф'} | TYPE_WORDS | {'утиные','фермы'}) & tail_words - head_words):
        head += ' ' + term
    # Explicit second destinations must not vanish. A vague "от" elsewhere
    # (old file, date, supplier before route) is not stripped by this rule.
    other = re.search(r'\b(?:на|в)\s+([^,;.]*)', tail, re.I)
    if other and _route(set(tokens(other.group(1)))) != 'rkhp':
        head += ' '+other.group(1)
    return head


def correction_query(query: str) -> str:
    """Accept only explicit replacements with a complete new route and type.
    Negations, alternatives, mixed clauses and uncertain replacements still
    need confirmation. Do not turn a bare negative into a positive query.
    """
    # Whole-message patterns deliberately have clear old/new delimiters.
    patterns=(r'^\s*(?:(?:ален[аё]?[а]?|лен)[, ]+)?не\s+(?:на|в)\s+(.+?),\s*а\s+(?:на|в)\s+(.+?)\s*[.!]?\s*$',
              r'^\s*вместо\s+(.+?)\s+[—–-]\s+(?:на|в)\s+(.+?)\s*[.!]?\s*$')
    if re.search(r'\b(?:или|либо|кроме|без)\b',query,re.I):
        return query
    for pattern in patterns:
        m=re.fullmatch(pattern,query,re.I|re.S)
        if not m:
            continue
        old,new=m.groups()
        if re.search(r'\b(?:не|вместо|а)\b',old+' '+new,re.I):
            return query
        if _variant(set(tokens(new))) in ('ПРОВОЗ','декл СВС') and set(tokens(new))-STOP-TYPE_WORDS-GENERIC:
            return new
    return query


@dataclass(frozen=True)
class Intent:
    terms: tuple[str, ...]
    route: str
    variant: str
    error: str = ''


def interpret(query: str) -> Intent:
    # A routine reminder is not a negative route constraint.
    clean = re.sub(r'\bне\s+(?:забудь|забудьте|забывай|забывайте)\b', '', correction_query(query), flags=re.I)
    filtered = route_query(clean)
    # "на диаметр" is a speech transcription of Деметра in this TTN workflow,
    # only in this explicit destination context, not a global word synonym.
    filtered = re.sub(r'\bна\s+диаметр(?:у)?\b', 'на деметра', filtered, flags=re.I)
    words = tuple(dict.fromkeys(t for t in tokens(filtered) if t not in STOP and (len(t)>=2 or t.isdigit())))
    q = set(words)
    route, variant = _route(q), _variant(q)
    if route == 'conflict' or variant == 'conflict' or ('провоз' in q and 'декл' in q):
        return Intent(words,route,variant,'Указаны разные направления или типы ТТН. Уточните один вариант.')
    # We cannot infer a positive destination or declaration from negation.
    if re.search(r'\b(?:не|без|или|либо|кроме)\b', clean, re.I):
        return Intent(words,route,variant,'Уточните один нужный маршрут и тип без отрицания или альтернатив.')
    if len(words)>32:
        return Intent(words,route,variant,'Слишком много условий. Уточните получателя и тип ТТН.')
    return Intent(words,route,variant)


def _forms(word: str) -> set[str]:
    """Limited Russian case endings; a match is approximate, never an identity."""
    result = {word}
    if not re.fullmatch('[а-я]{5,}',word):
        return result
    for ending in ('ыми','ими','ого','ему','ому','ыми','ая','яя','ую','юю','ые','ие','ых','их','ое','ее','ой','ый','ий','ом','ем','ам','ям','ами','ями','а','я','у','ю','е','ы','и','о'):
        if word.endswith(ending) and len(word)-len(ending)>=4:
            result.add(word[:-len(ending)])
    return result


def _one_edit(a: str, b: str) -> bool:
    """One insertion/deletion/substitution or adjacent transposition."""
    if a==b or abs(len(a)-len(b))>1:
        return False
    if len(a)==len(b):
        bad=[i for i,(x,y) in enumerate(zip(a,b)) if x!=y]
        return len(bad)==1 or (len(bad)==2 and bad[1]==bad[0]+1 and a[bad[0]]==b[bad[1]] and a[bad[1]]==b[bad[0]])
    if len(a)>len(b):
        a,b=b,a
    i=next((i for i,(x,y) in enumerate(zip(a,b)) if x!=y),len(a))
    return a[i:]==b[i+1:]


@dataclass(frozen=True)
class Hit:
    entry: Entry
    matched: tuple[str, ...]
    missing: tuple[str, ...]
    score: int
    route_rule: bool = False
    approximate: tuple[str, ...] = ()
    content_only: tuple[str, ...] = ()
    variant: str = ''
    route: str = ''
    direct_rkhp: bool = False
    unsafe: bool = False
    ambiguous_correction: bool = False
    phrases: int = 0
    correction_notes: tuple[str, ...] = ()

    @property
    def quality(self) -> str:
        if self.missing:
            return 'Частичное'
        if self.content_only:
            return 'По содержимому'
        if self.approximate:
            return 'С учётом опечатки/склонения'
        return 'Полное'


@dataclass(frozen=True)
class Record:
    entry: Entry
    name: set[str]
    path: set[str]
    content: set[str]
    route: str
    variant: str
    direct: bool
    route_from_content: bool
    variant_from_content: bool
    pairs: set[tuple[str,str]]


class SearchIndex:
    """Per-session only. Build path vocabulary once, without opening workbooks.
    Content, if explicitly indexed, is lower-trust evidence than filenames/paths.
    """
    def __init__(self, entries: list[Entry], contents: dict[str,str] | None = None):
        self.records=[]
        self.postings={}
        self.route_rows={}
        self.variant_rows={}
        vocab=set()
        for e in entries:
            name=set(tokens(e.name))
            path=set(tokens(e.path))
            body=set(tokens((contents or {}).get(e.id,'')))
            r=_route(path)
            v=_variant(path)
            cr,cv=_route(body),_variant(body)
            pairs=set()
            for segment in PurePosixPath(e.path).parts:
                segment_tokens=[t for t in tokens(segment) if t not in STOP]
                pairs.update(zip(segment_tokens,segment_tokens[1:]))
            row=len(self.records)
            self.records.append(Record(e,name,path,body,r or cr,v or cv,'ркхп' in tokens(e.folder),not r and bool(cr),not v and bool(cv),pairs))
            for word in path | body:
                self.postings.setdefault(word,set()).add(row)
            self.route_rows.setdefault(r or cr,set()).add(row)
            self.variant_rows.setdefault(v or cv,set()).add(row)
            if not e.archived:
                vocab.update(path)
        # Compare an unknown word once against the filename/path vocabulary,
        # not against every workbook or every cell.
        self.vocab=vocab
        self.by_length={}
        self.by_stem={}
        for w in vocab - STOP - TYPE_WORDS - GENERIC - RKHP_WORDS - NUF_WORDS:
            if len(w)>=4 and not w.isdigit():
                self.by_length.setdefault(len(w),set()).add(w)
                for f in _forms(w):
                    self.by_stem.setdefault(f,set()).add(w)

    def corrections(self, term: str) -> set[str]:
        if term in self.vocab or term in TYPE_WORDS | RKHP_WORDS | NUF_WORDS or term.isdigit() or len(term)<4:
            return set()
        forms=set().union(*(self.by_stem.get(f,set()) for f in _forms(term)))
        if forms:
            return forms
        # Permit a deletion/insertion in a short identifier when the other
        # spelling has at least five letters. Auto-choice still needs anchors.
        return {w for k in (len(term)-1,len(term),len(term)+1) for w in self.by_length.get(k,()) if len(w)>=4 and max(len(term),len(w))>=5 and _one_edit(term,w)}


    def candidates(self,intent: Intent,corrections: dict[str,set[str]]):
        """Use inverted token postings rather than scan the entire corpus.
        Retain every record that could satisfy the existing ranker's rules.
        Unknown identifiers cannot turn a type-only match into a valid partial.
        """
        terms=set(intent.terms)
        informative=terms-TYPE_WORDS-GENERIC
        selected=set()
        for term in informative or terms:
            if ((intent.route=='rkhp' and term in RKHP_WORDS|{'трейдинг'})
                or (intent.route=='nuf' and term in NUF_WORDS|{'утиные','фермы'})):
                selected.update(self.route_rows.get(intent.route,()))
            elif intent.variant and term in TYPE_WORDS:
                selected.update(self.variant_rows.get(intent.variant,()))
            else:
                selected.update(self.postings.get(term,()))
                for corrected in corrections[term]:
                    selected.update(self.postings.get(corrected,()))
        if intent.route:
            selected.intersection_update(self.route_rows.get(intent.route,()))
        if intent.variant:
            selected.intersection_update(self.variant_rows.get(intent.variant,()))
        return (self.records[i] for i in sorted(selected))


def _variant_label(entry: Entry) -> str:
    return _variant(set(tokens(entry.path+' '+entry.variant)))


def auto_choice(hits: list[Hit], query: str, *, contents: dict[str, str] | None = None) -> tuple[Hit | None, str]:
    """Suggest alternatives freely, but auto-apply only a safe complete match."""
    intent=interpret(query)
    if intent.error:
        return None,intent.error
    if not hits or not query.strip():
        return None,''
    meaningful=set(intent.terms)-TYPE_WORDS-GENERIC
    if not meaningful or all(t.isdigit() for t in meaningful):
        return None,'Укажите получателя или маршрут, не только номер/тип ТТН.'
    complete=[h for h in hits if not h.missing and not h.entry.archived and not h.unsafe and not h.content_only]
    if not complete:
        return None,'Нет полного совпадения по названию и пути. Проверьте предложенные варианты или уточните запрос.'
    # Prefer literal/confirmed aliases to inferred spelling corrections.
    exact=[h for h in complete if not h.approximate]
    pool=exact or complete
    if not exact:
        # A lone similar company name is not proof of identity.
        anchors=meaningful-set(pool[0].approximate)
        # Exact facility category plus explicit variant is independent evidence
        # only when all candidates share the very same folder and form type.
        category_anchor = bool(intent.variant and set(intent.terms) & {'порт','терминал','элеватор','склад','база','пункт'} and len({(h.entry.folder,h.variant) for h in pool})==1)
        if len(pool[0].approximate)!=1 or not (anchors or category_anchor) or any(h.ambiguous_correction for h in pool):
            return None,'Похожие написания найдены. Подтвердите нужное название организации или маршрута.'
    if intent.route=='rkhp':
        direct=[h for h in pool if h.direct_rkhp]
        pool=direct or pool
    # A specific contiguous identity ("контрагент 55", for example) outranks
    # scattered words that happen to match a different folder and file number.
    phrase_max=max(h.phrases for h in pool)
    if phrase_max:
        pool=[h for h in pool if h.phrases==phrase_max]
    if len(pool)==1:
        if pool[0].approximate:
            return pool[0],'Однозначное совпадение с учётом написания: '+', '.join(pool[0].correction_notes or pool[0].approximate)+'.'
        return pool[0],'Единственное полное совпадение по названию или пути.'
    if intent.route=='rkhp':
        folders={h.entry.folder.casefold() for h in pool}
        types={h.variant for h in pool}
        known_folder=all(h.direct_rkhp or norm(PurePosixPath(h.entry.folder).name)=='деметра трейдинг' for h in pool)
        if len(folders)==1 and len(types)==1 and bool(next(iter(types))) and known_folder and all(h.route_rule for h in pool):
            return pool[0],'Правило Алёны: любой подходящий бланк одной папки РКХП и одного типа. Выбран первый по порядку.'
    if all(h.entry.demo_recipe for h in pool) and len({(h.entry.folder,h.entry.variant) for h in pool})==1:
        return pool[0],'В симуляции бланки одного маршрута и типа взаимозаменяемы.'
    return None,'Найдено несколько подходящих форм. Проверьте лучший вариант; при различии маршрута или типа нужно уточнение.'


def search(entries: list[Entry], query: str, *, contents: dict[str,str] | None = None, include_archived: bool = False, index: SearchIndex | None = None) -> list[Hit]:
    """Rank complete matches, with known route/type as hard constraints.
    Keep partial results only if no full result; never auto-apply them.
    """
    intent=interpret(query)
    if intent.error or not intent.terms:
        return []
    q=intent.terms
    ix=index if index is not None else SearchIndex(entries,contents)
    corrections={t:ix.corrections(t) for t in q}
    query_pairs={p for p in zip(q,q[1:]) if not set(p)&TYPE_WORDS and not set(p)&{'учебный','учебная','учебное'}}
    hits=[]
    for r in ix.candidates(intent,corrections):
        e=r.entry
        if e.archived and not include_archived:
            continue
        if r.route=='conflict' or r.variant=='conflict':
            continue
        if intent.route and intent.route!=r.route:
            continue
        if intent.variant and intent.variant!=r.variant:
            continue
        if 'декл' in q and 'декл' not in r.path and r.variant!='декл СВС':
            continue
        matched,missing,approx,body=[],[],[],[]
        score=0
        for t in q:
            alias=(intent.route=='rkhp' and t in RKHP_WORDS|{'трейдинг'}) or (intent.route=='nuf' and t in NUF_WORDS|{'утиные','фермы'})
            variant_alias=bool(intent.variant and t in TYPE_WORDS)
            if alias:
                matched.append(t)
                if r.route_from_content:
                    body.append(t); score+=4
                else:
                    score+=18 if t in r.name else 14 if t in r.path else 12
            elif variant_alias:
                matched.append(t)
                if r.variant_from_content:
                    body.append(t); score+=3
                else:
                    score+=12 if t in r.name else 10
            elif t in r.path:
                matched.append(t); score+=16 if t in r.name else 12
            elif corrections[t] & r.path:
                matched.append(t); approx.append(t); score+=6 if corrections[t]&r.name else 5
            elif t in r.content:
                matched.append(t); body.append(t); score+=3
            else:
                missing.append(t)
        informative=set(matched)-TYPE_WORDS-GENERIC
        if not informative and (missing or not matched):
            continue
        if matched:
            hits.append(Hit(e,tuple(matched),tuple(missing),score,intent.route=='rkhp' and r.route=='rkhp',tuple(approx),tuple(body),r.variant,r.route,r.direct,False,any(len(corrections[t])>1 for t in approx),len(query_pairs & r.pairs),tuple(t+' → '+ '/'.join(sorted(corrections[t]&r.path)) for t in approx)))
    complete=[h for h in hits if not h.missing]
    return sorted(complete or hits,key=lambda h:(-len(h.matched),h.entry.archived,len(h.content_only),len(h.approximate),not (intent.route=='rkhp' and h.direct_rkhp),-h.phrases,-h.score,h.entry.path.casefold()))

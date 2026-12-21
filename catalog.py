"""Session-local catalog. Paths are labels, never filesystem destinations."""
from __future__ import annotations

from dataclasses import dataclass, field
from functools import cached_property
import hashlib
import io
from pathlib import PurePosixPath
import re
import zipfile

import xlrd
from openpyxl import load_workbook

MAX_FILES = 10_000
MAX_FILE_BYTES = 16 * 1024 * 1024
MAX_TOTAL_BYTES = 128 * 1024 * 1024
MAX_ZIP_EXPANDED_BYTES = 1024 * 1024 * 1024
MAX_ZIP_MEMBERS = 100_000
EXTENSIONS = {'.xls', '.xlsx'}
STOP = set('а и на по в во от до из за с со для о об к ко у мне нам тебя ты вы это этот эти ту тут там вот пожалуйста пж лен ален алена алёна привет подскажи скажи сделай сделайте нужна нужны нужно ттн ттнки ттнку ттнок накладную накладная файл файлы бланк шаблон сейчас делаешь делаете если да то нет или скинь отправь пожалуйста номер машину машины машина едет поедет'.split())


def norm(value: str) -> str:
    return ' '.join(re.findall(r'[а-яa-z0-9]+', value.casefold().replace('ё','е')))


def tokens(value: str) -> list[str]:
    result = []
    for t in norm(value).split():
        if t.startswith('деклар'):
            t = 'декл'
        if t.startswith('диметр'):
            t = 'деметра'
        if t.startswith('провоз'):
            t = 'провоз'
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


class ArchiveSource:
    """One ZIP per session. Read only the chosen workbook, not all Excel bytes."""
    def __init__(self, data: bytes):
        self.digest = hashlib.sha256(data).hexdigest()
        self.zip = zipfile.ZipFile(io.BytesIO(data))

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

    @property
    def demo_recipe(self) -> bool:
        return self.data is None and self.archive is None

    def read_data(self) -> bytes:
        if self.data is not None:
            return self.data
        if self.archive is not None:
            return self.archive.read(self.member)
        raise ValueError("Для учебной записи используйте генератор бланка.")

    @property
    def name(self) -> str:
        return PurePosixPath(self.path).name

    @property
    def folder(self) -> str:
        return str(PurePosixPath(self.path).parent)

    @property
    def archived(self) -> bool:
        return any(t.startswith(('архив','стар','устарев')) for t in tokens(self.folder))

    @cached_property
    def id(self) -> str:
        h = hashlib.sha256(self.path.encode('utf-8'))
        if self.data is not None:
            h.update(self.data)
        elif self.archive is not None:
            h.update(self.archive.digest.encode())
            h.update(self.member.encode('utf-8'))
        else:
            h.update(f'{self.route}:{self.variant}:{self.serial}'.encode())
        return h.hexdigest()[:20]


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
    return ' '.join(parts)[:60_000]


@dataclass(frozen=True)
class Hit:
    entry: Entry
    matched: tuple[str, ...]
    missing: tuple[str, ...]
    score: int
    route_rule: bool = False


def _word_score(q: str, words: set[str]) -> int:
    if q in words:
        return 4
    if q.isdigit():
        return 0
    if len(q)>=4 and any(len(w)>=4 and (w.startswith(q) or q.startswith(w)) for w in words):
        return 2
    return 0


RKHP_WORDS = {'ркхп','деметра','деметры','деметру'}
NUF_WORDS = {'нуф','миллерово','миллеровский'}


def route_query(query: str) -> str:
    """The new shipper in an explicit RKHP request is a value, not a template identity."""
    clause = re.search(r'\b(?:грузоотправитель|поставщик)\s*[:—-]|\bот\s+(?:ооо|ип|кфх|ао)\b', query, re.I)
    if clause and set(tokens(query[:clause.start()])) & RKHP_WORDS:
        head = query[:clause.start()].strip(' ,;:-')
        all_words = set(tokens(query))
        head_words = set(tokens(head))
        # Never discard a conflicting route/type explicitly present in the rest of the message.
        for term in ('провоз', 'декл', 'свс', 'нуф', 'миллерово', 'миллеровский'):
            if term in all_words and term not in head_words:
                head += ' ' + term
        if re.search(r'\bне\b', query, re.I):
            return query
        return head
    return query


def _variant_label(entry: Entry) -> str:
    words = set(tokens(entry.name + " " + entry.folder + " " + entry.variant))
    prov, svs = 'провоз' in words, {'декл','свс'}.issubset(words)
    if prov and svs:
        return 'противоречие'
    return 'ПРОВОЗ' if prov else 'декл СВС' if svs else ''


def auto_choice(hits: list[Hit], query: str, *, contents: dict[str, str] | None = None) -> tuple[Hit | None, str]:
    """Only choose automatically with a complete unambiguous match or an explicit confirmed equivalence rule."""
    if not hits or not query.strip():
        return None, ''
    if re.search(r'\bне\s+', query, re.I):
        return None, 'В запросе есть отрицание. Уточните нужное направление или тип.'
    q = set(t for t in tokens(route_query(query)) if len(t)>=2 and t not in STOP)
    if not q - {'провоз', 'декл', 'свс'}:
        return None, 'Укажите получателя или маршрут, не только тип ТТН.'
    complete = [h for h in hits if not h.missing and not h.entry.archived]
    # Fuzzy prefixes support discovery, not automatic choice.
    exact = []
    for h in complete:
        words = set(tokens(h.entry.path + ' ' + (contents or {}).get(h.entry.id, h.entry.route+' '+h.entry.variant)))
        if h.route_rule:
            words |= RKHP_WORDS
        if words & NUF_WORDS or {'утиные','фермы'}.issubset(words):
            words |= NUF_WORDS | {'утиные','фермы'}
        if q <= words and _variant_label(h.entry) != 'противоречие':
            exact.append(h)
    if not exact:
        return None, 'Точного совпадения нет. Уточните получателя или тип; чужой файл автоматически не подставляется.'
    if len(exact) == 1 and len(complete) == 1:
        return exact[0], 'Единственное точное совпадение.'
    if q & RKHP_WORDS:
        # Prefer an explicit RKHP folder over the general Demetra alias. Never
        # pick between different active subfolders or different form types.
        direct = [h for h in exact if 'ркхп' in tokens(h.entry.folder)]
        pool = direct or exact
        folders = {h.entry.folder.casefold() for h in pool}
        types = {_variant_label(h.entry) for h in pool}
        known_rkhp_folder = all(
            'ркхп' in tokens(h.entry.folder) or
            norm(PurePosixPath(h.entry.folder).name) == 'деметра трейдинг'
            for h in pool
        )
        if len(folders)==1 and len(types)==1 and known_rkhp_folder and all(h.route_rule for h in pool):
            return pool[0], 'Правило Алёны: любой подходящий бланк из одной папки РКХП с одинаковым типом. Выбран первый по порядку.'
    # Built-in simulated forms are generated from the same base per route/type.
    if all(h.entry.demo_recipe for h in exact) and len({(h.entry.folder, h.entry.variant) for h in exact})==1:
        return exact[0], 'Одинаковые учебные формы одного маршрута и типа.'
    return None, 'Есть разные подходящие шаблоны. Уточните маршрут, тип или выберите один вариант.'


def search(entries: list[Entry], query: str, *, contents: dict[str, str] | None = None, include_archived: bool = False) -> list[Hit]:
    """Search relative path/name, optional content; explicit route and variant are constraints."""
    q = list(dict.fromkeys(t for t in tokens(route_query(query)) if len(t)>=2 and t not in STOP))[:24]
    if not q:
        return []
    # Confirmed business rule: the Demetra folder is the RKHP destination.
    route = bool(set(q) & {'ркхп','деметра','деметры','деметру'})
    nuf = bool(set(q) & {'нуф','миллерово','миллеровский'}) or {'утиные','фермы'}.issubset(q)
    prov = 'провоз' in q
    svs = 'декл' in q and 'свс' in q
    if (route and nuf) or (prov and svs):
        return []  # contradictory destinations/types; ask user to clarify
    hits = []
    for e in entries:
        if e.archived and not include_archived:
            continue
        path_words = set(tokens(e.path))
        name_words = set(tokens(e.name))
        text_words = set(tokens((contents or {}).get(e.id, e.route + ' ' + e.variant)))
        words = path_words | text_words
        is_rkhp = bool(words & {'ркхп','деметра','деметры','деметру'})
        is_nuf = bool(words & {'нуф','миллерово','миллеровский'}) or {'утиные','фермы'}.issubset(words)
        if route and not is_rkhp:
            continue
        if nuf and not is_nuf:
            continue
        if prov and 'провоз' not in words:
            continue
        if svs and not {'декл','свс'}.issubset(words):
            continue
        matched, missing, score = [], [], 0
        for t in q:
            if route and t in {'ркхп','деметра','деметры','деметру'} and is_rkhp:
                matched.append(t)
                score += 12
                continue
            if nuf and t in {'нуф','миллерово','миллеровский','утиные','фермы'} and is_nuf:
                matched.append(t)
                score += 10
                continue
            name_score = _word_score(t,name_words)
            path_score = _word_score(t,path_words)
            content_score = _word_score(t,text_words)
            v = max(name_score,path_score,content_score)
            if v:
                matched.append(t)
                score += max(name_score*4,path_score*3,content_score*2)
            else:
                missing.append(t)
        if matched:
            hits.append(Hit(e,tuple(matched),tuple(missing),score,route and is_rkhp))
    # If complete matches exist, suppress partial matches instead of listing the whole folder.
    complete = [h for h in hits if not h.missing]
    return sorted(complete or hits,key=lambda h:(-len(h.matched),h.entry.archived,-h.score,h.entry.path.casefold()))

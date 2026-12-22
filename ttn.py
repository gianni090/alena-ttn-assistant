"""Read SP-31 templates and update only confirmed fields; colors are optional."""
from __future__ import annotations

import hashlib
import io
import re
import shutil
import subprocess
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import xlrd
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.utils import get_column_letter, coordinate_to_tuple


@dataclass(frozen=True)
class Target:
    sheet: str
    address: str
    original: str
    kind: str = "value"


@dataclass
class Field:
    key: str
    label: str
    targets: list[Target] = field(default_factory=list)


@dataclass
class Template:
    name: str
    data: bytes
    variant: str
    fields: list[Field]
    searchable: str
    warnings: list[str] = field(default_factory=list)
    detection: str = "marks"
    layout_recognized: bool = False

    @property
    def id(self) -> str:
        return hashlib.sha256(self.data).hexdigest()[:16]


# Semantic roles confirmed in the two original variants. Coordinates are used
# without colors only after matching the SP-31 labels and merged-cell geometry.
KNOWN = {
    ("стр1", "N6"): ("organization", "Организация"),
    ("стр1", "CS6"): ("okpo", "ОКПО"),
    ("стр1", "L15"): ("sender", "Грузоотправитель"),
    ("стр1", "K18"): ("loading_address", "Адрес погрузки"),
    ("стр1", "S56"): ("position", "Должность ответственного лица"),
    ("стр1", "H60"): ("position", "Должность ответственного лица"),
    ("стр1", "CA56"): ("person", "ФИО ответственного лица"),
    ("стр1", "AJ60"): ("person", "ФИО ответственного лица"),
    ("стр2", "AG23"): ("person", "ФИО ответственного лица"),
    ("стр1", "N62"): ("declaration", "Декларация: номер и дата"),
    ("стр1", "BT3"): ("document_number", "Номер ТТН"),
}
PHONE_CELLS = {("стр1", "N6"), ("стр1", "O13"), ("стр1", "L15")}
PHONE = re.compile(r"(?<!\d)(?:\+7|8)(?:[ \t\u00a0\u202f().\-\u2010-\u2014]*\d){10}(?![ \t\u00a0\u202f().\-\u2010-\u2014]*\d)")
_PHONE_LABEL = re.compile(r"(?<!\w)(?:телефон(?:\s+менеджера)?|тел\.?|моб\.?|т\.)\s*[:=№.]?\s*$", re.IGNORECASE)
MAX_BYTES = 16 * 1024 * 1024
FIELD_MAP_RELEASE = '0.16.1'


def _text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _yellow(rgb: Any) -> bool:
    return bool(isinstance(rgb, tuple) and len(rgb) == 3 and
                rgb[0] >= 220 and rgb[1] >= 180 and rgb[2] <= 150)


def _red(rgb: Any) -> bool:
    return bool(isinstance(rgb, tuple) and len(rgb) == 3 and
                rgb[0] >= 200 and rgb[1] < 80 and rgb[2] < 80)


def _rgb(color: Any) -> tuple | None:
    if color is None:
        return None
    if color.type == "rgb" and isinstance(color.rgb, str):
        s = color.rgb[-6:]
        return tuple(int(s[i:i+2], 16) for i in (0, 2, 4))
    if color.type == "indexed":
        from openpyxl.styles.colors import COLOR_INDEX
        try:
            s = COLOR_INDEX[color.indexed][-6:]
            return tuple(int(s[i:i+2], 16) for i in (0, 2, 4))
        except (IndexError, TypeError):
            return None
    return None


def _variant(name: str) -> str:
    n = name.casefold()
    provoz = "провоз" in n
    svs = "свс" in n and "декл" in n
    if provoz and not svs:
        return "ПРОВОЗ"
    if svs and not provoz:
        return "декл СВС"
    return "Другой шаблон"


# Static form captions, not the mutable data. All anchors must agree, even
# if a sheet is renamed or the entire printed form is moved in the workbook.
FRONT_ANCHORS = {
    "BS3": "товарно транспортная накладная",
    "B6": "организация",
    "CP6": "по окпо",
    "B15": "грузоот",
    "B16": "правитель",
    "B18": "погрузки",
    "B21": "грузополучатель",
    "B24": "разгрузки",
    "B56": "отпуск разрешил",
    "B60": "сдал",
    "B62": "приложение",
}
BACK_ANCHORS = {"A18": "дополнительные операции", "AG18": "подпись ответственного лица",
                "A27": "прочие сведения"}
FRONT_RANGES = {
    "N6": (1, 6), "CS6": (1, 2), "L15": (1, 6), "K18": (1, 6),
    "S56": (1, 6), "H60": (1, 6), "CA56": (1, 6),
    "AJ60": (1, 6), "N62": (1, 6), "BT3": (1, 2), "O13": (1, 6),
}
BACK_RANGES = {"AG23": (2, 6)}
MANUAL_ROLES = {
    "organization": "Организация", "sender": "Грузоотправитель",
    "okpo": "ОКПО", "loading_address": "Адрес погрузки",
    "position": "Должность ответственного лица", "person": "ФИО ответственного лица",
    "declaration": "Декларация: номер и дата", "document_number": "Номер ТТН",
    "manager_phone": "Телефон менеджера (заменить только номер)",
}


@dataclass
class _Grid:
    name: str
    values: dict[tuple[int, int], str]
    merges: dict[tuple[int, int], tuple[int, int]]
    blocked: set[tuple[int, int]]
    marked: list[tuple[str, str, bool, bool]]


def _address(rc: tuple[int, int]) -> str:
    r, c = rc
    return f"{get_column_letter(c)}{r}"


def _norm_label(text: str) -> str:
    return " ".join(re.sub(r"[^а-яa-z0-9]+", " ", text.casefold().replace("ё", "е")).split())


def _shift(address: str, offset: tuple[int, int]) -> tuple[int, int]:
    r, c = coordinate_to_tuple(address)
    return r + offset[0], c + offset[1]


def _grid_data(name: str, data: bytes) -> list[_Grid]:
    grids = []
    if name.lower().endswith(".xls"):
        book = xlrd.open_workbook(file_contents=data, formatting_info=True)
        for sheet in book.sheets():
            merges = {(r+1,c+1): (rhi-r,chi-c) for r,rhi,c,chi in sheet.merged_cells}
            blocked = {(r+1,c+1) for rlo,rhi,clo,chi in sheet.merged_cells
                       for r in range(rlo,rhi) for c in range(clo,chi) if (r,c)!=(rlo,clo)}
            values, marked = {}, []
            for r in range(sheet.nrows):
                for c in range(sheet.ncols):
                    rc = (r+1,c+1)
                    if rc in blocked:
                        continue
                    cell = sheet.cell(r,c)
                    value = _text(cell.value)
                    if value:
                        values[rc] = value
                    if cell.ctype == xlrd.XL_CELL_ERROR:
                        blocked.add(rc)
                        continue
                    xf = book.xf_list[cell.xf_index]
                    bg = xf.background
                    yellow = bool(bg.fill_pattern and _yellow(book.colour_map.get(bg.pattern_colour_index)))
                    rich = sheet.rich_text_runlist_map.get((r,c), [])
                    red = _red(book.colour_map.get(book.font_list[xf.font_index].colour_index))
                    red = red or any(_red(book.colour_map.get(book.font_list[fi].colour_index)) for _,fi in rich)
                    if yellow or red:
                        marked.append((_address(rc),value,yellow,red))
            grids.append(_Grid(sheet.name, values, merges, blocked, marked))
    elif name.lower().endswith(".xlsx"):
        book = load_workbook(io.BytesIO(data), rich_text=True)
        for sheet in book.worksheets:
            # Limit malformed spreadsheet dimensions before iterating.
            if sheet.max_row * sheet.max_column > 2_000_000:
                raise ValueError("Слишком большой лист Excel для безопасного анализа ТТН.")
            merges = {(m.min_row,m.min_col): (m.max_row-m.min_row+1,m.max_col-m.min_col+1)
                      for m in sheet.merged_cells.ranges}
            values, blocked, marked = {}, set(), []
            for row in sheet.iter_rows():
                for cell in row:
                    rc = (cell.row,cell.column)
                    if isinstance(cell, MergedCell) or cell.data_type in ("f","e"):
                        blocked.add(rc)
                        continue
                    value = _text(cell.value)
                    if value:
                        values[rc] = value
                    yellow = cell.fill.patternType == "solid" and _yellow(_rgb(cell.fill.fgColor))
                    red = _red(_rgb(cell.font.color))
                    if isinstance(cell.value, CellRichText):
                        red = red or any(_red(_rgb(getattr(getattr(part,"font",None),"color",None)))
                                         for part in cell.value)
                    if yellow or red:
                        marked.append((cell.coordinate,value,yellow,red))
            grids.append(_Grid(sheet.title, values, merges, blocked, marked))
        book.close()
    else:
        raise ValueError("Поддерживаются только .xls и .xlsx.")
    return grids


# Require whole semantic captions, not arbitrary substrings: e.g. "Организация-владелец
# автотранспорта" must never be treated as the shipper organization caption.
_CAPTION_ALIASES = {
    "B6": {"организация"},
    "CP6": {"по окпо", "код по окпо", "окпо", "код окпо"},
    "B18": {"погрузки", "пункт погрузки"},
    "B24": {"разгрузки", "пункт разгрузки"},
    "B56": {"отпуск разрешил", "разрешил отпуск"},
    "A27": {"прочие сведения", "прочие сведения заполняется организацией владельцем автотранспорта"},
    "BS3": {"товарно транспортная накладная", "товарно транспортная накладная зерно"},
}

def _captions_agree(grid: _Grid, anchors: dict, offset: tuple[int, int]) -> bool:
    def label(addr):
        return _norm_label(grid.values.get(_shift(addr, offset), ""))
    for addr, token in anchors.items():
        if anchors is FRONT_ANCHORS and addr in ("B15", "B16"):
            if (label("B15") + label("B16")).replace(" ", "") != "грузоотправитель":
                return False
        elif label(addr) not in _CAPTION_ALIASES.get(addr, {token}):
            return False
    return True


def _layouts(grids: list[_Grid], anchors: dict, ranges: dict):
    # A match is accepted only if all captions and all target regions match
    # geometrically. Never infer a field solely by its old value or its color.
    matches = []
    first, label = next(iter(anchors.items()))
    fr, fc = coordinate_to_tuple(first)
    for grid in grids:
        for (r,c), value in grid.values.items():
            if label not in _norm_label(value):
                continue
            offset = (r-fr,c-fc)
            if not _captions_agree(grid, anchors, offset):
                continue
            if not all(rc not in grid.blocked and grid.merges.get(rc,(0,0))[0] >= h
                       and grid.merges.get(rc,(0,0))[1] >= w
                       for addr,(h,w) in ranges.items() for rc in [_shift(addr,offset)]):
                continue
            matches.append((grid,offset))
    return matches


def inspect_template(name: str, data: bytes, variant_override: str | None = None) -> Template:
    if not data or len(data) > MAX_BYTES:
        raise ValueError("Файл пуст или больше 16 МБ.")
    if variant_override is not None and variant_override not in ("ПРОВОЗ", "декл СВС"):
        raise ValueError("Выберите известный вариант ТТН.")
    variant = variant_override or _variant(name)
    result: dict[str, Field] = {}
    warnings: list[str] = []
    grids = _grid_data(name,data)
    content = [value for grid in grids for value in grid.values.values()]
    fronts = _layouts(grids,FRONT_ANCHORS,FRONT_RANGES)
    backs = _layouts(grids,BACK_ANCHORS,BACK_RANGES)
    recognized = len(fronts)==1 and len(backs)==1 and fronts[0][0] is not backs[0][0]
    detection = "marks"

    def add_target(code: str, label: str, target: Target):
        if code in result and target.kind != "phone" and result[code].targets[0].original != target.original:
            code = f"{code}_{target.sheet}_{target.address}"
            label = f"{label} ({target.sheet}!{target.address})"
        result.setdefault(code, Field(code,label)).targets.append(target)

    def target(layout, addr, kind="value"):
        grid, offset = layout
        rc = _shift(addr,offset)
        return Target(grid.name,_address(rc),grid.values.get(rc,""),kind)

    if recognized and variant in ("ПРОВОЗ", "декл СВС"):
        detection = "structure"
        front, back = fronts[0], backs[0]
        if variant == "ПРОВОЗ":
            for (sheet, addr),(code,label) in KNOWN.items():
                if code == "document_number":
                    continue
                add_target(code,label,target(front if sheet=="стр1" else back,addr))
        else:
            add_target("document_number","Номер ТТН",target(front,"BT3"))
            phones = [target(front,a,"phone") for a in ("N6","O13","L15")]
            matches = [list(PHONE.finditer(t.original)) for t in phones]
            digits = [re.sub(r"\D","",m[0].group())[-10:] for t,m in zip(phones,matches)
                      if len(m)==1 and _PHONE_LABEL.search(t.original[:m[0].start()])]
            # An uncolored number is not necessarily the manager's number.
            # Only the confirmed identical number in these three roles is
            # offered, never other numbers in the workbook.
            if len(digits)==3 and len(set(digits))==1:
                for t in phones:
                    add_target("manager_phone","Телефон менеджера (проверьте принадлежность)",t)
            else:
                warnings.append("В трёх проверенных полях нет одного и того же явно обозначенного телефона. "
                                "Телефоны не будут изменены автоматически; при необходимости укажите их вручную.")
    else:
        # Keep compatibility with explicitly marked demonstration/legacy files.
        # No arbitrary coordinate mapping is applied to an uncolored sheet.
        for grid in grids:
            for address,value,yellow,red in grid.marked:
                key = (grid.name.casefold(),address)
                if yellow and (value.strip() or key in KNOWN):
                    code,label = KNOWN.get(key,(f"cell_{grid.name}_{address}",f"Поле {grid.name}!{address}"))
                    add_target(code,label,Target(grid.name,address,value))
                elif not yellow and red and key in PHONE_CELLS:
                    if len(list(PHONE.finditer(value))) == 1:
                        add_target("manager_phone","Телефон менеджера",Target(grid.name,address,value,"phone"))
                    else:
                        warnings.append(f"Телефон в {grid.name}!{address} требует проверки.")

    if "organization" in result and "sender" in result:
        org, sender = result["organization"], result["sender"]
        if org.targets[0].original == sender.targets[0].original:
            org.label = "Организация и грузоотправитель"
            org.targets.extend(sender.targets)
            del result["sender"]
    if not result:
        detection = "manual"
        warnings.append("Не удалось однозначно определить поля этого бланка по его структуре. "
                        "Цветовая разметка не требуется: можно вручную указать нужные поля.")
    if variant == "Другой шаблон":
        warnings.append("Тип шаблона не определён по названию. Укажите вариант, если он известен.")
    return Template(name,data,variant,list(result.values())," ".join(content).casefold(),
                    warnings,detection,recognized)


def manual_candidates(template: Template) -> list[Target]:
    """Existing populated cells and empty merged anchors; no formulas or labels."""
    choices = []
    labels = set(FRONT_ANCHORS.values()) | set(BACK_ANCHORS.values())
    labels |= {v for variants in _CAPTION_ALIASES.values() for v in variants} | {"грузоотправитель"}
    labels |= {"водитель","марка автомобиля","государственный номерной знак",
               "заказчик","плательщик","должность","подпись","расшифровка подписи"}
    occupied = {(t.sheet,t.address) for f in template.fields for t in f.targets}
    for grid in _grid_data(template.name,template.data):
        # Exclude known driver/vehicle regions of recognizable faces even when
        # a user manually adds extra fields; unknown forms need human review.
        matches = _layouts([grid],FRONT_ANCHORS,FRONT_RANGES)
        restricted = set()
        for _,offset in matches:
            dr,dc = offset
            for r,c in set(grid.values)|set(grid.merges):
                rr,cc=r-dr,c-dc
                if 7 <= rr <= 11 or rr == 28 or 38 <= rr <= 54 or (60<=rr<=61 and cc>=53):
                    restricted.add((r,c))
        for rc in sorted(set(grid.values)|set(grid.merges)):
            text = grid.values.get(rc,"")
            address = _address(rc)
            if rc in grid.blocked or rc in restricted or (grid.name,address) in occupied:
                continue
            if not text and rc not in grid.merges:
                continue
            if _norm_label(text) in labels or text.strip().startswith("("):
                continue
            choices.append(Target(grid.name,address,text))
            if len(choices)>5000:
                raise ValueError("Слишком много ячеек для ручной настройки. Выберите один бланк ТТН.")
    return choices


def add_manual_fields(template: Template, selections: list[tuple[str, Target]]) -> Template:
    """Apply explicitly chosen mapping without overlapping auto or manual targets."""
    from dataclasses import replace
    available = {(t.sheet,t.address): t for t in manual_candidates(template)}
    fields = [Field(f.key,f.label,list(f.targets)) for f in template.fields]
    used = {(t.sheet,t.address) for f in fields for t in f.targets}
    grouped: dict[str, Field] = {}
    for role, picked in selections:
        loc = (picked.sheet,picked.address)
        if role not in MANUAL_ROLES or loc not in available or loc in used:
            raise ValueError("Выберите доступную ячейку один раз.")
        t = available[loc]
        if role=="manager_phone":
            if len(list(PHONE.finditer(t.original)))!=1:
                raise ValueError(f"{t.sheet}!{t.address}: нужен ровно один существующий телефон.")
            t=Target(t.sheet,t.address,t.original,"phone")
        key = f"{role}_manual"
        grouped.setdefault(role, Field(key,MANUAL_ROLES[role]+" (выбранные ячейки)")).targets.append(t)
        used.add(loc)
    fields.extend(grouped.values())
    return replace(template,fields=fields,detection=template.detection if not selections else "manual")


def rank_templates(templates: list[Template], query: str) -> list[tuple[Template, int]]:
    terms = set(re.findall(r"[\w-]{2,}", query.casefold()))
    scored = []
    for template in templates:
        title = template.name.casefold()
        score = sum(5 if t in title else 1 if t in template.searchable else 0 for t in terms)
        scored.append((template, score))
    return sorted(scored, key=lambda x: (-x[1], x[0].name.casefold()))


def format_field_value(key: str, value: str) -> str:
    """Compact multiline party details for the fixed-height SP-31 cells.

    This is formatting only, after extraction/evidence validation. Preserve
    every non-whitespace character in the source value and do not touch
    other fields or cells explicitly kept from the template.
    """
    value = value.strip()
    if key not in ("organization", "sender") and not key.startswith(("organization_", "sender_")):
        return value
    lines = [line.strip() for line in value.splitlines() if line.strip()]
    if not lines:
        return ""
    result = lines[0]
    for line in lines[1:]:
        separator = " " if result.endswith((",", ";", ":")) else ", "
        result += separator + line
    return result


def validate(fields: list[Field], values: dict[str, str], keep: set[str]) -> list[str]:
    errors: list[str] = []
    if not fields:
        errors.append("Нет доступных полей для заполнения.")
    for f in fields:
        value = values.get(f.key, "").strip()
        if f.key in keep:
            # Explicitly keeping a blank field is allowed: some forms are printed
            # before a number or other data arrives. Never invent a value.
            continue
        if not value:
            errors.append(f"{f.label}: введите значение или осознанно подтвердите исходное.")
        elif len(value) > 4000:
            errors.append(f"{f.label}: превышена допустимая длина.")
        elif (f.key == "okpo" or f.key.startswith("okpo_")) and not re.fullmatch(r"\d{8}|\d{10}", value):
            errors.append("ОКПО должен содержать 8 или 10 цифр.")
        elif (f.key == "manager_phone" or f.key.startswith("manager_phone_")) and (len(re.sub(r"\D", "", value)) not in (10, 11)
                                            or re.search(r"[^\d+() .-]", value)):
            errors.append("Телефон менеджера: проверьте формат российского номера.")
    return errors


def _two_sided_sp31(template: Template) -> bool:
    """Match only the verified two-sheet layout, before XLS conversion."""
    if template.variant not in ("ПРОВОЗ", "декл СВС") or not template.name.lower().endswith(".xls"):
        return False
    source = xlrd.open_workbook(file_contents=template.data, formatting_info=True)
    return [(s.name, s.nrows, s.ncols, len(s.merged_cells)) for s in source.sheets()] in (
        [("стр1", 63, 108, 140), ("стр2", 51, 108, 162)],
        [("стр1", 63, 108, 141), ("стр2", 51, 108, 162)],
    )


def _convert_xls(data: bytes) -> bytes:
    executable = shutil.which("libreoffice") or shutil.which("soffice")
    if not executable:
        raise RuntimeError("Для .xls требуется LibreOffice. Сохраните шаблон в Excel как .xlsx и загрузите заново.")
    with tempfile.TemporaryDirectory(prefix="ttn-") as directory:
        root = Path(directory)
        from preview import _PROFILE
        profile = root / "profile" / "user"
        profile.mkdir(parents=True)
        (profile / "registrymodifications.xcu").write_text(_PROFILE, encoding="utf-8")
        source = root / "source.xls"
        source.write_bytes(data)
        try:
            proc = subprocess.run(
                [executable, f"-env:UserInstallation={(root/'profile').as_uri()}",
                 "--headless", "--nologo", "--nodefault", "--nolockcheck",
                 "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(root), str(source)],
                capture_output=True, timeout=60, check=False,
            )
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError("Преобразование .xls заняло слишком много времени.") from exc
        result = root / "source.xlsx"
        if proc.returncode or not result.exists():
            raise RuntimeError("Не удалось преобразовать .xls. Откройте доверенный шаблон в Excel и сохраните его как .xlsx.")
        return result.read_bytes()


def _replace_phone_rich(value, match: re.Match, replacement: str):
    """Keep the original rich-text runs, including the red phone font."""
    if not isinstance(value, CellRichText):
        return str(value)[:match.start()] + replacement + str(value)[match.end():]
    output = []
    offset = 0
    inserted = False
    for block in value:
        text = str(block)
        end = offset + len(text)
        def fragment(s):
            if s:
                output.append(TextBlock(block.font, s) if isinstance(block, TextBlock) else s)
        if end <= match.start() or offset >= match.end():
            fragment(text)
        else:
            fragment(text[:max(0, match.start()-offset)])
            if not inserted:
                fragment(replacement)
                inserted = True
            fragment(text[max(0, match.end()-offset):])
        offset = end
    return CellRichText(output)


def generate(template: Template, values: dict[str, str], keep: set[str]) -> tuple[bytes, list[dict]]:
    errors = validate(template.fields, values, keep)
    if errors:
        raise ValueError("\n".join(errors))
    data = _convert_xls(template.data) if template.name.lower().endswith(".xls") else template.data
    book = load_workbook(io.BytesIO(data), rich_text=True)
    if _two_sided_sp31(template):
        # The XLS converter can otherwise spill a side onto a third page.
        for sheet in book.worksheets:
            sheet.sheet_properties.pageSetUpPr.fitToPage = True
            sheet.page_setup.scale = None
            sheet.page_setup.fitToWidth = 1
            sheet.page_setup.fitToHeight = 1
    changes: list[dict] = []
    for f in template.fields:
        if f.key in keep:
            continue
        value = format_field_value(f.key, values[f.key])
        for target in f.targets:
            cell = book[target.sheet][target.address]
            if isinstance(cell, MergedCell) or cell.data_type == "f":
                raise ValueError(f"{target.sheet}!{target.address}: нельзя заменить объединённую часть или формулу.")
            before = _text(cell.value)
            if before.strip() != target.original.strip():
                raise ValueError(f"{target.sheet}!{target.address}: после преобразования исходное значение изменилось. Нужна проверка шаблона.")
            after = value
            if target.kind == "phone":
                match = PHONE.search(before)
                if not match or len(list(PHONE.finditer(before))) != 1:
                    raise ValueError(f"{target.sheet}!{target.address}: телефон отсутствует или неоднозначен.")
                after = before[:match.start()] + value + before[match.end():]
                cell.value = _replace_phone_rich(cell.value, match, value)
            else:
                cell.value = after
            # Treat user/AI strings as text even if they look like Excel formulas.
            cell.data_type = "s"
            changes.append({"Поле": f.label, "Ячейка": f"{target.sheet}!{target.address}",
                            "Было": before, "Стало": after})
    out = io.BytesIO()
    book.save(out)
    result = out.getvalue()
    checked = load_workbook(io.BytesIO(result), read_only=True, data_only=False)
    for change in changes:
        sheet, address = change["Ячейка"].rsplit("!", 1)
        if _text(checked[sheet][address].value) != change["Стало"]:
            raise RuntimeError(f"Контроль записанного файла не пройден: {change['Ячейка']}.")
    checked.close()
    return result, changes

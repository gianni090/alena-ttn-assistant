"""Read existing SP-31 templates and update only confirmed marked fields."""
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
from openpyxl.utils import get_column_letter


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

    @property
    def id(self) -> str:
        return hashlib.sha256(self.data).hexdigest()[:16]


# Confirmed marks in the two original variants. Never apply a mapping to
# an unmarked cell; other marked cells are handled individually.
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
PHONE = re.compile(r"(?<!\d)(?:\+7|8)[\s(.-]*\d[\d\s().-]{8,22}\d(?!\d)")
MAX_BYTES = 16 * 1024 * 1024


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
    if "провоз" in n:
        return "ПРОВОЗ"
    if "свс" in n and "декл" in n:
        return "декл СВС"
    return "Другой шаблон"


def inspect_template(name: str, data: bytes) -> Template:
    if not data or len(data) > MAX_BYTES:
        raise ValueError("Файл пуст или больше 16 МБ.")
    variant = _variant(name)
    result: dict[str, Field] = {}
    content: list[str] = []
    warnings: list[str] = []

    def add(sheet: str, address: str, value: str, yellow: bool, red_phone: bool):
        key = (sheet.casefold(), address)
        if yellow and (value.strip() or key in KNOWN):
            code, label = KNOWN.get(key, (f"cell_{sheet}_{address}", f"Поле {sheet}!{address}"))
            if code in result and result[code].targets[0].original != value:
                # A repeated mark whose old value differs may have a separate role.
                code = f"{code}_{sheet}_{address}"
                label = f"{label} ({sheet}!{address})"
            result.setdefault(code, Field(code, label)).targets.append(Target(sheet, address, value))
        elif not yellow and red_phone and key in PHONE_CELLS:
            match = PHONE.search(value)
            if match:
                code = "manager_phone"
                result.setdefault(code, Field(code, "Телефон менеджера")).targets.append(
                    Target(sheet, address, value, "phone"))
            else:
                warnings.append(f"Красный телефон в {sheet}!{address} не найден: проверьте реквизиты.")

    if name.lower().endswith(".xls"):
        book = xlrd.open_workbook(file_contents=data, formatting_info=True)
        for sheet in book.sheets():
            for r in range(sheet.nrows):
                for c in range(sheet.ncols):
                    cell = sheet.cell(r, c)
                    xf = book.xf_list[cell.xf_index]
                    bg = xf.background
                    value = _text(cell.value)
                    if cell.ctype not in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        content.append(value)
                    yellow = bool(bg.fill_pattern and _yellow(book.colour_map.get(bg.pattern_colour_index)))
                    rich = sheet.rich_text_runlist_map.get((r,c), [])
                    red = _red(book.colour_map.get(book.font_list[xf.font_index].colour_index))
                    red = red or any(_red(book.colour_map.get(book.font_list[fi].colour_index)) for _,fi in rich)
                    # Merged-region subordinate cells are not separate inputs.
                    if any(rlo <= r < rhi and clo <= c < chi and (r,c)!=(rlo,clo)
                           for rlo,rhi,clo,chi in sheet.merged_cells):
                        continue
                    if yellow or red:
                        add(sheet.name, f"{get_column_letter(c+1)}{r+1}", value, yellow, red)
    elif name.lower().endswith(".xlsx"):
        book = load_workbook(io.BytesIO(data), rich_text=True)
        for sheet in book.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    if isinstance(cell, MergedCell):
                        continue
                    value = _text(cell.value)
                    if value:
                        content.append(value)
                    yellow = cell.fill.patternType == "solid" and _yellow(_rgb(cell.fill.fgColor))
                    red = _red(_rgb(cell.font.color))
                    if isinstance(cell.value, list):
                        red = red or any(_red(_rgb(getattr(getattr(part,"font",None),"color",None)))
                                         for part in cell.value)
                    if yellow or red:
                        if cell.data_type == "f":
                            warnings.append(f"Формула {sheet.title}!{cell.coordinate} выделена цветом, но не изменяется.")
                            continue
                        add(sheet.title, cell.coordinate, value, yellow, red)
    else:
        raise ValueError("Поддерживаются только .xls и .xlsx.")

    # For this specific known layout the organization and shipper may be
    # identical. Group only when the previous values match exactly.
    if "organization" in result and "sender" in result:
        org, sender = result["organization"], result["sender"]
        if org.targets[0].original == sender.targets[0].original:
            org.label = "Организация и грузоотправитель"
            org.targets.extend(sender.targets)
            del result["sender"]
    if not result:
        warnings.append("Жёлтых полей или подтверждённого красного телефона не найдено.")
    if variant == "Другой шаблон":
        warnings.append("Тип шаблона не определён по названию. Убедитесь, что выбран нужный маршрут.")
    return Template(name, data, variant, list(result.values()),
                    " ".join(content).casefold(), warnings)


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
            if any(not t.original.strip() for t in f.targets):
                errors.append(f"{f.label}: исходное поле пусто, заполните его.")
            continue
        if not value:
            errors.append(f"{f.label}: введите значение или осознанно подтвердите исходное.")
        elif len(value) > 4000:
            errors.append(f"{f.label}: превышена допустимая длина.")
        elif f.key == "okpo" and not re.fullmatch(r"\d{8}|\d{10}", value):
            errors.append("ОКПО должен содержать 8 или 10 цифр.")
        elif f.key == "manager_phone" and (len(re.sub(r"\D", "", value)) not in (10, 11)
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
                if not match:
                    raise ValueError(f"{target.sheet}!{target.address}: телефон не найден.")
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

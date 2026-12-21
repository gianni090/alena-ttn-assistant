"""On-demand print preview of one trusted Excel file; no AI or persistence."""
from __future__ import annotations

import json
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
from time import monotonic

MAX_PAGES = 8
MAX_FILE_BYTES = 16 * 1024 * 1024
MAX_PDF_BYTES = 24 * 1024 * 1024
MAX_IMAGE_BYTES = 16 * 1024 * 1024

# Never enable document macros or refresh linked data in the isolated
# LibreOffice profile. Preview is a read-only conversion of a temporary copy.
_PROFILE = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry">
<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>1</value></prop></item>
</oor:items>
"""


def render_preview(name: str, data: bytes) -> list[bytes]:
    """Return bounded PNG pages using the workbook's own print setup."""
    suffix = Path(name).suffix.lower()
    if suffix not in (".xls", ".xlsx") or not data or len(data)>MAX_FILE_BYTES:
        raise ValueError("Для просмотра нужен Excel .xls или .xlsx размером до 16 МБ.")
    soffice = shutil.which("libreoffice") or shutil.which("soffice")
    pdftoppm = shutil.which("pdftoppm")
    if not soffice or not pdftoppm:
        raise RuntimeError("Предпросмотр недоступен на сервере. Скачайте оригинал Excel.")
    with tempfile.TemporaryDirectory(prefix="ttn-preview-") as directory:
        root = Path(directory)
        profile = root / "profile"
        (profile / "user").mkdir(parents=True)
        (profile / "user" / "registrymodifications.xcu").write_text(_PROFILE, encoding="utf-8")
        source = root / f"source{suffix}"
        source.write_bytes(data)
        export_filter = "pdf:calc_pdf_Export:" + json.dumps(
            {"PageRange":{"type":"string","value":f"1-{MAX_PAGES}"}}, separators=(",",":"))
        try:
            # Some fresh LibreOffice profiles exit during first-run setup.
            # Retry a failed conversion once within the same time budget.
            pdf = root / "source.pdf"
            proc = None
            deadline = monotonic()+40
            for attempt in range(2):
                remaining=deadline-monotonic()
                if remaining < 1:
                    break
                pdf.unlink(missing_ok=True)
                proc = subprocess.run(
                    [soffice, f"-env:UserInstallation={profile.as_uri()}", "--headless", "--norestore",
                     "--nodefault", "--nofirststartwizard", "--convert-to", export_filter,
                     "--outdir", str(root), str(source)],
                    capture_output=True, timeout=remaining, check=False,
                )
                if proc.returncode==0 and pdf.is_file() and pdf.stat().st_size:
                    break
            if proc is None or proc.returncode or not pdf.is_file() or not 0 < pdf.stat().st_size <= MAX_PDF_BYTES:
                raise RuntimeError("Не удалось подготовить печатный вид. Скачайте оригинал Excel.")
            proc = subprocess.run(
                [pdftoppm, "-f", "1", "-l", str(MAX_PAGES), "-scale-to", "1600", "-png",
                 str(pdf), str(root/"page")],
                capture_output=True, timeout=20, check=False,
            )
            files = sorted(root.glob("page-*.png"), key=lambda p:int(re.search(r"(\d+)\.png$",p.name).group(1)))
            if proc.returncode or not files or len(files)>MAX_PAGES or sum(x.stat().st_size for x in files)>MAX_IMAGE_BYTES:
                raise RuntimeError("Не удалось показать страницы. Скачайте оригинал Excel.")
            return [x.read_bytes() for x in files]
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError("Предпросмотр занял слишком много времени. Скачайте оригинал Excel.") from exc

"""Turn (almost) any uploaded file into text (or a PNG image) so Claude can use it as slide content.

Standard library first; optional helpers are used when present (pypdfium2 or pypdf or pdftotext for PDF,
python-pptx, Pillow). Legacy formats (.doc .xls .ppt .rtf .odt/.ods/.odp) are converted with LibreOffice
(``soffice --convert-to``), falling back to Microsoft Office COM on Windows.

    kind, payload, meta = extract(path)
    kind == "text"  -> payload is str (document text, tables as tab-separated rows)
    kind == "image" -> payload is PNG bytes
"""

from __future__ import annotations

import contextlib
import csv
import email
import email.policy
import html
import io
import json
import re
import shutil
import tempfile
import zipfile
from html.parser import HTMLParser
from pathlib import Path
from typing import Any, ClassVar
from xml.etree import ElementTree as ET

MAX_ROWS_PER_SHEET = 300
MAX_SHEETS = 10


class ExtractError(Exception):
    """File cannot be used; message is shown to the user."""


# --------------------------------------------------------------------------- format table

TEXT_EXT = {
    ".txt", ".md", ".markdown", ".rst", ".log", ".ini", ".cfg", ".conf", ".toml", ".yaml", ".yml",
    ".py", ".js", ".ts", ".java", ".cs", ".sql", ".sh", ".ps1", ".bat", ".r", ".go", ".rb", ".php",
    ".css", ".tex", ".srt", ".vtt",
}  # fmt: skip
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp", ".tif", ".tiff", ".ico", ".jfif"}
OFFICE_LEGACY = {".doc", ".rtf", ".xls", ".ppt", ".odt", ".ods", ".odp"}

FORMATS: dict[str, str] = {
    "Documents": ".pdf .docx .doc .rtf .odt .txt .md .html .htm .xml .eml .msg*",
    "Spreadsheets / data": ".xlsx .xlsm .xls .ods .csv .tsv .json .jsonl",
    "Presentations": ".pptx .ppt .odp",
    "Images (placed on slides)": ".png .jpg .jpeg .webp .gif .bmp .tif .tiff",
    "Other": "any text-like file (code, logs, yaml, ...); ZIP archives are unpacked",
}


def describe_formats() -> str:
    return " · ".join(f"{k}: {v}" for k, v in FORMATS.items())


# --------------------------------------------------------------------------- helpers


def _looks_text(data: bytes) -> str | None:
    """Decode bytes as text if they look like text; otherwise None."""
    if not data:
        return ""
    if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        try:
            return data.decode("utf-16")
        except UnicodeDecodeError:
            return None
    sample = data[:20000]
    if b"\x00" in sample:
        return None
    for enc in ("utf-8-sig", "cp1252"):
        try:
            text = data.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        return None
    bad = sum(1 for ch in text[:20000] if ord(ch) < 32 and ch not in "\t\r\n\f")
    return text if bad < max(10, len(text[:20000]) // 200) else None


def _table(rows: list[list[Any]], title: str = "") -> str:
    rows = [r for r in rows if any(str(c).strip() for c in r)]
    extra = len(rows) - MAX_ROWS_PER_SHEET
    rows = rows[:MAX_ROWS_PER_SHEET]
    lines = ["\t".join(_cell(c) for c in r).rstrip() for r in rows]
    head = f"[{title}]\n" if title else ""
    tail = f"\n[... {extra} more rows]" if extra > 0 else ""
    return head + "\n".join(lines) + tail


def _cell(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).replace("\t", " ").replace("\n", " ")


# --------------------------------------------------------------------------- formats


def pdf_text(path: Path) -> str:
    text = ""
    try:
        import pypdfium2 as pdfium

        pdf = pdfium.PdfDocument(str(path))
        try:
            pages = []
            for i, page in enumerate(pdf):
                tp = page.get_textpage()
                pages.append(f"[page {i + 1}]\n{tp.get_text_range().strip()}")
                tp.close()
                page.close()
        finally:
            pdf.close()
        text = "\n\n".join(pages)
    except ImportError:
        text = _pdf_text_fallback(path)
    if len(re.sub(r"\[page \d+\]|\s", "", text)) < 20:
        raise ExtractError("the PDF has no text layer (scanned image?). Render its pages as images instead")
    return text


def _pdf_text_fallback(path: Path) -> str:
    try:
        from pypdf import PdfReader

        reader = PdfReader(str(path))
        return "\n\n".join(f"[page {i + 1}]\n{(pg.extract_text() or '').strip()}" for i, pg in enumerate(reader.pages))
    except ImportError:
        pass
    exe = shutil.which("pdftotext")
    if exe:
        import subprocess

        res = subprocess.run([exe, "-layout", str(path), "-"], capture_output=True, timeout=120, check=False)
        pages = res.stdout.decode("utf-8", errors="replace").split("\f")
        return "\n\n".join(f"[page {i + 1}]\n{t.strip()}" for i, t in enumerate(pages) if t.strip())
    raise ExtractError("no PDF text extractor available (install pypdf)")


def docx_text(path: Path) -> str:
    ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("word/document.xml"))
    out: list[str] = []
    body = root.find(f"{ns}body")
    for block in body if body is not None else []:
        tag = block.tag.rsplit("}", 1)[-1]
        if tag == "p":
            out.append("".join(t.text or "" for t in block.iter(f"{ns}t")))
        elif tag == "tbl":
            rows = []
            for tr in block.iter(f"{ns}tr"):
                cells = []
                for tc in tr.iter(f"{ns}tc"):
                    cells.append(" ".join("".join(t.text or "" for t in p.iter(f"{ns}t")) for p in tc.iter(f"{ns}p")))
                rows.append(cells)
            out.append(_table(rows, "table"))
    return re.sub(r"\n{3,}", "\n\n", "\n".join(out)).strip()


def xlsx_text(path: Path) -> str:
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).iter(f"{ns}si"):
                shared.append("".join(t.text or "" for t in si.iter(f"{ns}t")))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        targets = {r.get("Id"): r.get("Target", "") for r in rels}
        parts = []
        for sheet in list(wb.iter(f"{ns}sheet"))[:MAX_SHEETS]:
            target = targets.get(sheet.get(f"{rns}id"), "")
            target = target.lstrip("/")
            target = target if target.startswith("xl/") else f"xl/{target}"
            if target not in names:
                continue
            rows: list[list[Any]] = []
            for row in ET.fromstring(z.read(target)).iter(f"{ns}row"):
                vals: dict[int, Any] = {}
                for c in row.iter(f"{ns}c"):
                    col = _col_index(c.get("r", ""))
                    t = c.get("t")
                    v = c.find(f"{ns}v")
                    if t == "s" and v is not None:
                        val: Any = shared[int(v.text or 0)]
                    elif t == "inlineStr":
                        val = "".join(x.text or "" for x in c.iter(f"{ns}t"))
                    elif v is not None:
                        val = v.text or ""
                        with contextlib.suppress(ValueError):
                            val = float(val)
                    else:
                        continue
                    vals[col if col >= 0 else len(vals)] = val
                if vals:
                    rows.append([vals.get(i, "") for i in range(max(vals) + 1)])
                if len(rows) > MAX_ROWS_PER_SHEET + 1:
                    break
            parts.append(_table(rows, f"sheet: {sheet.get('name')}"))
    return "\n\n".join(parts)


def _col_index(ref: str) -> int:
    letters = re.match(r"[A-Z]+", ref or "")
    if not letters:
        return -1
    n = 0
    for ch in letters.group(0):
        n = n * 26 + ord(ch) - 64
    return n - 1


def pptx_text(path: Path) -> str:
    from pptx import Presentation

    out = []
    for n, slide in enumerate(Presentation(str(path)).slides, 1):
        texts = []
        for s in slide.shapes:
            if s.has_text_frame and s.text_frame.text.strip():
                texts.append(s.text_frame.text)
            elif getattr(s, "has_table", False) and s.has_table:
                texts.append(_table([[c.text for c in r.cells] for r in s.table.rows], "table"))
            elif getattr(s, "has_chart", False) and s.has_chart:
                ch = s.chart
                try:
                    cats = list(ch.plots[0].categories)
                    rows = [["", *cats]] + [[ser.name, *ser.values] for ser in ch.plots[0].series]
                    texts.append(_table(rows, "chart data"))
                except Exception:
                    pass
        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            notes = "\n(notes) " + slide.notes_slide.notes_text_frame.text
        out.append(f"[slide {n}]\n" + "\n".join(texts) + notes)
    return "\n\n".join(out)


def odf_text(path: Path) -> str:
    """OpenDocument text/spreadsheet/presentation (content.xml)."""
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("content.xml"))
    tns = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
    if path.suffix.lower() == ".ods":
        parts = []
        for tbl in root.iter(f"{tns}table"):
            rows = []
            for tr in tbl.iter(f"{tns}table-row"):
                rows.append(["".join(c.itertext()) for c in tr.iter(f"{tns}table-cell")])
            parts.append(_table(rows, f"sheet: {tbl.get(f'{tns}name')}"))
        return "\n\n".join(parts)
    lines = []
    for e in root.iter():
        tag = e.tag.rsplit("}", 1)[-1]
        if tag in ("p", "h"):
            lines.append("".join(e.itertext()))
    return "\n".join(lines).strip()


class _HTMLText(HTMLParser):
    BLOCK: ClassVar[set[str]] = {"p", "div", "br", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6", "table", "section"}

    def __init__(self) -> None:
        super().__init__()
        self.out: list[str] = []
        self.skip = 0

    def handle_starttag(self, tag: str, attrs: Any) -> None:
        if tag in ("script", "style", "noscript"):
            self.skip += 1
        elif tag in ("td", "th"):
            self.out.append("\t")
        elif tag == "li":
            self.out.append("\n- ")
        elif tag in self.BLOCK:
            self.out.append("\n")

    def handle_endtag(self, tag: str) -> None:
        if tag in ("script", "style", "noscript") and self.skip:
            self.skip -= 1
        elif tag in self.BLOCK:
            self.out.append("\n")

    def handle_data(self, data: str) -> None:
        if not self.skip:
            self.out.append(data)


def html_text(data: str) -> str:
    p = _HTMLText()
    p.feed(data)
    text = html.unescape("".join(p.out))
    text = re.sub(r"[ \t\r\f\v]+\n", "\n", re.sub(r"[ \xa0]{2,}", " ", text))
    return re.sub(r"\n{3,}", "\n\n", text).strip()


def eml_text(path: Path) -> str:
    msg = email.message_from_bytes(path.read_bytes(), policy=email.policy.default)
    head = "\n".join(f"{h}: {msg[h]}" for h in ("From", "To", "Date", "Subject") if msg[h])
    body = msg.get_body(preferencelist=("plain", "html"))
    text = body.get_content() if body else ""
    if body and body.get_content_type() == "text/html":
        text = html_text(text)
    return f"{head}\n\n{text}".strip()


def csv_text(text: str, delimiter: str | None = None) -> str:
    if delimiter is None:
        try:
            delimiter = csv.Sniffer().sniff(text[:5000], delimiters=",;\t|").delimiter
        except csv.Error:
            delimiter = ","
    return _table(list(csv.reader(io.StringIO(text), delimiter=delimiter)))


def json_text(text: str) -> str:
    try:
        return json.dumps(json.loads(text), indent=1, ensure_ascii=False)
    except ValueError:
        lines = [ln for ln in text.splitlines() if ln.strip()]  # JSON Lines
        return "\n".join(json.dumps(json.loads(ln), ensure_ascii=False) for ln in lines)


def rtf_text(data: str) -> str:
    """Very small RTF stripper (used when Word is not available)."""
    data = re.sub(r"\\par[d]?\b ?", "\n", data)
    data = re.sub(r"\\'([0-9a-fA-F]{2})", lambda m: bytes.fromhex(m.group(1)).decode("cp1252"), data)
    data = re.sub(r"\{\\\*[^{}]*\}", "", data)
    data = re.sub(r"\\[a-zA-Z]+-?\d* ?", "", data)
    return re.sub(r"[{}]", "", data).strip()


# --------------------------------------------------------------------------- legacy formats

_CONVERT_TO = {".doc": "docx", ".rtf": "docx", ".odt": "docx", ".xls": "xlsx", ".ods": "xlsx", ".ppt": "pptx"}
_CONVERT_TO[".odp"] = "pptx"


def office_convert(path: Path) -> Path:
    """Convert a legacy file to its modern OOXML format (LibreOffice first, then Office COM)."""
    from .preview import find_soffice

    ext = path.suffix.lower()
    target_ext = _CONVERT_TO.get(ext)
    soffice = find_soffice()
    if target_ext and soffice:
        import subprocess

        out_dir = Path(tempfile.mkdtemp(prefix="conv-"))
        profile = Path(tempfile.mkdtemp(prefix="lo-profile-"))
        try:
            subprocess.run(
                [soffice, f"-env:UserInstallation={profile.as_uri()}", "--headless", "--norestore",
                 "--convert-to", target_ext, "--outdir", str(out_dir), str(path)],
                capture_output=True, timeout=180, check=False,
            )  # fmt: skip
        except (OSError, subprocess.TimeoutExpired) as exc:
            raise ExtractError(f"LibreOffice could not convert the {ext} file") from exc
        finally:
            shutil.rmtree(profile, ignore_errors=True)
        produced = list(out_dir.glob(f"*.{target_ext}"))
        if produced:
            return produced[0]
        shutil.rmtree(out_dir, ignore_errors=True)
    return _office_com_convert(path)


def _office_com_convert(path: Path) -> Path:
    """Convert .doc/.rtf -> .docx, .xls -> .xlsx, .ppt -> .pptx with Microsoft Office (Windows)."""
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise ExtractError(f"{path.suffix} needs LibreOffice or Microsoft Office; save it as a modern format") from exc
    ext = path.suffix.lower()
    out_dir = Path(tempfile.mkdtemp(prefix="conv-"))
    src = str(path.resolve())
    pythoncom.CoInitialize()
    try:
        if ext in (".doc", ".rtf", ".odt"):
            out = out_dir / "converted.docx"
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = False
            app.DisplayAlerts = 0
            try:
                doc = app.Documents.Open(src, ReadOnly=True, AddToRecentFiles=False, ConfirmConversions=False)
                doc.SaveAs2(str(out), 16)  # wdFormatDocumentDefault
                doc.Close(0)
            finally:
                app.Quit()
        elif ext in (".xls", ".ods"):
            out = out_dir / "converted.xlsx"
            app = win32com.client.DispatchEx("Excel.Application")
            app.Visible = False
            app.DisplayAlerts = False
            try:
                wb = app.Workbooks.Open(src, ReadOnly=True)
                wb.SaveAs(str(out), 51)  # xlOpenXMLWorkbook
                wb.Close(False)
            finally:
                app.Quit()
        elif ext in (".ppt", ".odp"):
            out = out_dir / "converted.pptx"
            app = win32com.client.DispatchEx("PowerPoint.Application")
            try:
                pres = app.Presentations.Open(src, -1, 0, 0)  # ReadOnly, Untitled=False, WithWindow=False
                pres.SaveAs(str(out), 24)  # ppSaveAsOpenXMLPresentation
                pres.Close()
            finally:
                app.Quit()
        else:
            raise ExtractError(f"no converter for {ext}")
    except ExtractError:
        raise
    except Exception as exc:
        raise ExtractError(f"Office could not open the {ext} file ({type(exc).__name__})") from exc
    finally:
        pythoncom.CoUninitialize()
    if not out.is_file():
        raise ExtractError(f"Office conversion of {ext} produced no file")
    return out


# --------------------------------------------------------------------------- images


def image_png(data: bytes) -> tuple[bytes, int, int]:
    """Any Pillow-readable image -> PNG bytes."""
    from PIL import Image, ImageOps

    try:
        with Image.open(io.BytesIO(data)) as im:
            im.seek(0)
            im = ImageOps.exif_transpose(im)
            im = im.convert("RGBA" if "A" in im.getbands() or "transparency" in im.info else "RGB")
            buf = io.BytesIO()
            im.save(buf, "PNG")
            return buf.getvalue(), im.width, im.height
    except Exception as exc:
        raise ExtractError("the image cannot be read (unsupported or damaged)") from exc


# --------------------------------------------------------------------------- dispatcher


def extract(path: Path, name: str | None = None, _depth: int = 0) -> tuple[str, Any, dict[str, Any]]:
    """Return (kind, payload, meta) for a file. Raises ExtractError with a user-facing message."""
    kind, payload, meta = _extract(path, name, _depth)
    if kind == "text":
        payload = payload.replace("\r\n", "\n").replace("\r", "\n")
        payload = re.sub(r"[ \t]+\n", "\n", payload).strip()
    return kind, payload, meta


def _extract(path: Path, name: str | None = None, _depth: int = 0) -> tuple[str, Any, dict[str, Any]]:
    name = name or path.name
    ext = Path(name).suffix.lower()
    data = path.read_bytes()
    if not data:
        raise ExtractError("the file is empty")
    meta: dict[str, Any] = {"format": ext.lstrip(".") or "unknown"}

    if ext in IMAGE_EXT or (not ext and data[:8] in (b"\x89PNG\r\n\x1a\n",)) or data[:3] == b"\xff\xd8\xff":
        png, w, h = image_png(data)
        return "image", png, {**meta, "width": w, "height": h}
    if ext == ".svg":
        raise ExtractError("SVG is not supported for slides; export it as PNG")
    if ext in (".heic", ".heif"):
        raise ExtractError("HEIC photos are not supported; export them as JPEG or PNG")

    if ext == ".pdf" or data[:5] == b"%PDF-":
        return "text", pdf_text(path), meta
    if ext in (".docx", ".docm", ".dotx"):
        return "text", docx_text(path), meta
    if ext in (".xlsx", ".xlsm", ".xltx"):
        return "text", xlsx_text(path), meta
    if ext in (".pptx", ".pptm", ".potx", ".ppsx"):
        if ext == ".potx":
            raise ExtractError("this is a template; register it with register_template.py instead")
        return "text", pptx_text(path), meta
    if ext in (".odt", ".ods", ".odp"):
        try:
            return "text", odf_text(path), meta
        except (KeyError, ET.ParseError, zipfile.BadZipFile) as exc:
            raise ExtractError("the OpenDocument file is damaged") from exc
    if ext in (".doc", ".xls", ".ppt"):
        converted = office_convert(path)
        try:
            kind, payload, m = extract(converted, "converted" + converted.suffix, _depth + 1)
        finally:
            shutil.rmtree(converted.parent, ignore_errors=True)
        return kind, payload, {**meta, "converted": True, **{k: v for k, v in m.items() if k != "format"}}
    if ext == ".rtf":
        try:
            converted = office_convert(path)
            try:
                return "text", docx_text(converted), {**meta, "converted": True}
            finally:
                shutil.rmtree(converted.parent, ignore_errors=True)
        except ExtractError:
            return "text", rtf_text(data.decode("cp1252", errors="replace")), meta
    if ext == ".eml":
        return "text", eml_text(path), meta
    if ext == ".msg":
        raise ExtractError("Outlook .msg is not supported; save the mail as .eml or PDF")
    if ext == ".zip" and _depth == 0:
        return "text", zip_text(path), meta

    text = _looks_text(data)
    if text is None:
        raise ExtractError(f"unsupported binary file type '{ext or 'unknown'}'")
    if ext in (".html", ".htm", ".xhtml") or re.match(r"\s*(<!doctype html|<html)", text[:200], re.I):
        return "text", html_text(text), meta
    if ext in (".csv", ".tsv", ".tab"):
        return "text", csv_text(text, "\t" if ext != ".csv" else None), meta
    if ext in (".json", ".jsonl", ".ndjson"):
        try:
            return "text", json_text(text), meta
        except ValueError:
            return "text", text, meta
    if ext == ".xml":
        try:
            return "text", "\n".join(t.strip() for t in ET.fromstring(text).itertext() if t.strip()), meta
        except ET.ParseError:
            return "text", text, meta
    return "text", text, meta


def zip_text(path: Path) -> str:
    """Extract text from every supported file inside a ZIP (images inside ZIPs are skipped)."""
    parts = []
    with tempfile.TemporaryDirectory() as tmp, zipfile.ZipFile(path) as z:
        members = [i for i in z.infolist() if not i.is_dir() and not i.filename.startswith(("__MACOSX", "."))][:30]
        for info in members:
            if info.file_size > 25 * 1024 * 1024:
                continue
            target = Path(tmp) / f"m{len(parts)}{Path(info.filename).suffix}"
            target.write_bytes(z.read(info))
            try:
                kind, payload, _ = extract(target, info.filename, _depth=1)
            except ExtractError as exc:
                parts.append(f"[{info.filename}: skipped, {exc}]")
                continue
            if kind == "text":
                parts.append(f"=== {info.filename} ===\n{payload}")
            else:
                parts.append(f"[{info.filename}: image skipped inside ZIP; attach it directly]")
    if not parts:
        raise ExtractError("the ZIP contains no supported files")
    return "\n\n".join(parts)

"""Slide previews for visual QA.

Pipeline: .pptx -> PDF (LibreOffice headless) -> PNG (pdftoppm, else pypdfium2), plus a contact sheet.
On Windows without LibreOffice, Microsoft PowerPoint (COM) is used to export slide PNGs directly.
"""

from __future__ import annotations

import contextlib
import os
import shutil
import signal
import subprocess
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw

PREVIEW_WIDTH = 960
TIMEOUT_S = 180

_CANDIDATES = (
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    "/usr/bin/soffice",
    "/usr/bin/libreoffice",
    "/opt/libreoffice/program/soffice",
)


class PreviewError(Exception):
    """User-facing preview problem."""


def find_soffice(configured: str | None = None) -> str | None:
    """Resolve the LibreOffice executable (env/configured, PATH, then common install paths)."""
    for name in (configured, os.environ.get("SOFFICE"), "soffice", "libreoffice"):
        if not name:
            continue
        if Path(name).is_file():
            return str(Path(name))
        found = shutil.which(name)
        if found:
            return found
    for cand in _CANDIDATES:
        if Path(cand).is_file():
            return cand
    return None


def _kill_tree(proc: subprocess.Popen) -> None:
    try:
        if os.name == "nt":
            subprocess.run(["taskkill", "/PID", str(proc.pid), "/T", "/F"], capture_output=True, check=False)
        else:
            os.killpg(proc.pid, signal.SIGKILL)
    except OSError:
        proc.kill()
    with contextlib.suppress(subprocess.TimeoutExpired):
        proc.wait(timeout=10)


def convert_to_pdf(soffice: str, pptx: Path, target: Path, timeout: int = TIMEOUT_S) -> Path:
    """Convert with an isolated temporary profile; the PDF is moved to ``target`` on success."""
    profile = Path(tempfile.mkdtemp(prefix="lo-profile-"))
    outdir = Path(tempfile.mkdtemp(prefix="lo-out-"))
    try:
        cmd = [
            soffice,
            f"-env:UserInstallation={profile.as_uri()}",
            "--headless",
            "--norestore",
            "--convert-to",
            "pdf",
            "--outdir",
            str(outdir),
            str(pptx),
        ]
        group = (
            {"creationflags": subprocess.CREATE_NEW_PROCESS_GROUP} if os.name == "nt" else {"start_new_session": True}
        )
        try:
            proc = subprocess.Popen(
                cmd,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                env={**os.environ, "HOME": str(profile)},
                **group,
            )
        except OSError as exc:
            raise PreviewError(f"cannot start LibreOffice: {exc}") from exc
        try:
            rc = proc.wait(timeout=timeout)
        except subprocess.TimeoutExpired as exc:
            _kill_tree(proc)
            raise PreviewError("LibreOffice conversion timed out") from exc
        pdf = outdir / (pptx.stem + ".pdf")
        if rc != 0 or not pdf.is_file():
            raise PreviewError("LibreOffice conversion failed")
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(pdf), str(target))
        return target
    finally:
        shutil.rmtree(profile, ignore_errors=True)
        shutil.rmtree(outdir, ignore_errors=True)


def pdf_to_pngs(pdf: Path, outdir: Path, pages: list[int] | None, width: int = PREVIEW_WIDTH) -> list[Path]:
    """Render 1-based ``pages`` (all if None) to ``slide-<n>.png``."""
    outdir.mkdir(parents=True, exist_ok=True)
    exe = shutil.which("pdftoppm")
    if exe:
        tmp = Path(tempfile.mkdtemp(prefix="ppm-"))
        try:
            subprocess.run([exe, "-png", "-scale-to-x", str(width), "-scale-to-y", "-1", str(pdf), str(tmp / "p")],
                           capture_output=True, timeout=TIMEOUT_S, check=True)  # fmt: skip
            produced = sorted(tmp.glob("p-*.png"), key=lambda p: int(p.stem.split("-")[-1]))
            out = []
            for i, src in enumerate(produced, 1):
                if pages and i not in pages:
                    continue
                dst = outdir / f"slide-{i}.png"
                shutil.move(str(src), str(dst))
                out.append(dst)
            return out
        except (subprocess.SubprocessError, OSError):
            pass
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    try:
        import pypdfium2 as pdfium
    except ImportError as exc:
        raise PreviewError("no PDF rasterizer (pdftoppm or pypdfium2) available; PDF kept") from exc
    doc = pdfium.PdfDocument(str(pdf))
    out = []
    try:
        for i in range(len(doc)):
            if pages and i + 1 not in pages:
                continue
            page = doc[i]
            bitmap = page.render(scale=width / page.get_width())
            dst = outdir / f"slide-{i + 1}.png"
            bitmap.to_pil().save(dst, format="PNG")
            bitmap.close()
            page.close()
            out.append(dst)
    finally:
        doc.close()
    return out


def powerpoint_export(pptx: Path, outdir: Path, pages: list[int] | None, width: int = PREVIEW_WIDTH) -> list[Path]:
    """Windows fallback: export slides with Microsoft PowerPoint via COM."""
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise PreviewError("previews need LibreOffice (soffice) or PowerPoint on Windows") from exc
    outdir.mkdir(parents=True, exist_ok=True)
    pythoncom.CoInitialize()
    app = None
    try:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        pres = app.Presentations.Open(str(pptx.resolve()), -1, 0, 0)
        try:
            ratio = pres.PageSetup.SlideHeight / pres.PageSetup.SlideWidth
            out = []
            for i in range(1, pres.Slides.Count + 1):
                if pages and i not in pages:
                    continue
                dst = outdir / f"slide-{i}.png"
                pres.Slides(i).Export(str(dst.resolve()), "PNG", width, int(width * ratio))
                out.append(dst)
            return out
        finally:
            pres.Close()
    except PreviewError:
        raise
    except Exception as exc:
        raise PreviewError(f"PowerPoint export failed: {exc}") from exc
    finally:
        if app is not None:
            with contextlib.suppress(Exception):
                app.Quit()
        pythoncom.CoUninitialize()


def contact_sheet(pngs: list[Path], target: Path, cols: int = 3, thumb_w: int = 480) -> Path:
    """Grid of numbered thumbnails so the whole deck can be reviewed in one image."""
    thumbs = []
    for p in pngs:
        with Image.open(p) as im:
            im = im.convert("RGB")
            h = int(im.height * thumb_w / im.width)
            thumbs.append((p, im.resize((thumb_w, h), Image.Resampling.LANCZOS)))
    if not thumbs:
        raise PreviewError("no slides rendered")
    th = max(t.height for _, t in thumbs)
    pad, label = 12, 22
    cols = min(cols, len(thumbs))
    rows = (len(thumbs) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * (thumb_w + pad) + pad, rows * (th + pad + label) + pad), "#D9D9D9")
    draw = ImageDraw.Draw(sheet)
    for i, (p, t) in enumerate(thumbs):
        r, c = divmod(i, cols)
        x, y = pad + c * (thumb_w + pad), pad + r * (th + pad + label)
        draw.text((x, y + 4), p.stem.replace("slide-", "Slide "), fill="#111111")
        sheet.paste(t, (x, y + label))
    sheet.save(target, format="PNG", optimize=True)
    return target


def render_preview(pptx: Path, outdir: Path, pages: list[int] | None = None, width: int = PREVIEW_WIDTH) -> dict:
    """Render slide PNGs + contact sheet. Returns ``{"slides": [...], "contact_sheet": path, "engine": ...}``."""
    outdir.mkdir(parents=True, exist_ok=True)
    for old in outdir.glob("slide-*.png"):
        old.unlink()
    soffice = find_soffice()
    engine = "libreoffice"
    if soffice:
        pdf = convert_to_pdf(soffice, pptx, outdir / (pptx.stem + ".pdf"))
        pngs = pdf_to_pngs(pdf, outdir, pages, width)
    else:
        engine = "powerpoint"
        pngs = powerpoint_export(pptx, outdir, pages, width)
    sheet = contact_sheet(pngs, outdir / "contact-sheet.png") if pngs else None
    return {"engine": engine, "slides": [str(p) for p in pngs], "contact_sheet": str(sheet) if sheet else None}

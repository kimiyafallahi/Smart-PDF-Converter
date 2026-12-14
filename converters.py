"""
converters.py - the "engine" of Smart PDF Converter.

This module knows NOTHING about windows, buttons or colours. It only answers:
"Given this file and this output folder, make a PDF - or tell me honestly why
you could not."

Keeping the engine separate from the GUI means you can test it on its own
and reuse it later (for example in a command-line tool).

How each format is converted
----------------------------
* DOCX / PPTX / XLSX -> Microsoft Office (Word / PowerPoint / Excel) is
  controlled through "COM automation" using the pywin32 library. If Office is
  not installed, we fall back to the free LibreOffice (command line).
* JPG / JPEG / PNG   -> Pillow (PIL) writes the image into a PDF page.
* TXT                -> ReportLab draws the text onto PDF pages.

Honesty rule: a conversion only counts as successful if the PDF file really
exists on disk and is not empty. Every failure becomes a clear message.
"""

from __future__ import annotations

import codecs
import gc
import os
import re
import shutil
import subprocess
import tempfile
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Dict, Iterator, Optional
from xml.sax.saxutils import escape


# --------------------------------------------------------------------------
# 1. Result and error types
# --------------------------------------------------------------------------

class ConversionError(Exception):
    """A conversion failed and we know why. The message is shown to the user."""


class MissingDependencyError(ConversionError):
    """A required program or library is missing (e.g. Office, Pillow)."""


class BackendUnavailable(Exception):
    """Internal signal: 'this converter cannot run here, try the next one'."""


@dataclass
class ConversionResult:
    """What the GUI receives after each file."""
    source: Path
    success: bool
    message: str
    output: Optional[Path] = None


# --------------------------------------------------------------------------
# 2. Small helpers
# --------------------------------------------------------------------------

def _unique_path(folder: Path, stem: str) -> Path:
    """Return folder/stem.pdf, or 'stem (1).pdf', 'stem (2).pdf'... so that
    we never overwrite an existing file by accident."""
    candidate = folder / f"{stem}.pdf"
    counter = 1
    while candidate.exists():
        candidate = folder / f"{stem} ({counter}).pdf"
        counter += 1
    return candidate


def _verify_output(dst: Path) -> None:
    """Never trust a converter blindly: check that a real PDF was produced."""
    if not dst.exists():
        raise ConversionError("The converter finished but no PDF file was created.")
    if dst.stat().st_size == 0:
        raise ConversionError("The converter created an empty PDF file.")
    with open(dst, "rb") as handle:
        if not handle.read(5).startswith(b"%PDF"):
            raise ConversionError("The output file is not a valid PDF.")


def _validate_source(src: Path) -> None:
    """Check the input file BEFORE trying to convert it."""
    if not src.exists():
        raise ConversionError("The file no longer exists (moved or deleted?).")
    if not src.is_file():
        raise ConversionError("This path is not a file.")
    if src.name.startswith("~$"):
        raise ConversionError(
            "This is a temporary lock file created by Office, not a real document."
        )
    if src.suffix.lower() not in _HANDLERS:
        raise ConversionError(
            f"Unsupported file type '{src.suffix}'. "
            f"Supported: {', '.join(sorted(_HANDLERS))}"
        )
    if src.stat().st_size == 0:
        raise ConversionError("The file is empty (0 bytes).")


def _com_message(exc: Exception) -> str:
    """Extract a readable message from a COM error (they are quite cryptic)."""
    excepinfo = getattr(exc, "excepinfo", None)
    if excepinfo and len(excepinfo) > 2 and excepinfo[2]:
        return str(excepinfo[2]).strip()
    return str(exc)


# --------------------------------------------------------------------------
# 3. Office documents (DOCX, PPTX, XLSX)
# --------------------------------------------------------------------------

@contextmanager
def _com_app(prog_id: str) -> Iterator[object]:
    """Start an Office application in the background, and ALWAYS close it.

    `prog_id` is e.g. "Word.Application". Using `with` guarantees Office is
    quit even if an error happens - otherwise invisible Word/Excel processes
    would pile up in the background.
    """
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise BackendUnavailable("the 'pywin32' library is not installed") from exc

    pythoncom.CoInitialize()  # required when COM is used inside a worker thread
    app = None
    try:
        try:
            # DispatchEx always starts a NEW private instance, so we never
            # interfere with a Word window the user already has open.
            app = win32com.client.DispatchEx(prog_id)
        except Exception as exc:
            raise BackendUnavailable(
                f"{prog_id.split('.')[0]} could not be started "
                "(is Microsoft Office installed?)"
            ) from exc
        yield app
    finally:
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        app = None
        gc.collect()
        pythoncom.CoUninitialize()


def _word_to_pdf(src: Path, dst: Path) -> None:
    with _com_app("Word.Application") as word:
        word.Visible = False
        word.DisplayAlerts = 0
        doc = None
        try:
            # Open(FileName, ConfirmConversions, ReadOnly)
            doc = word.Documents.Open(str(src), False, True)
            doc.SaveAs2(str(dst), 17)  # 17 = wdFormatPDF
        except Exception as exc:
            raise ConversionError(f"Word could not convert this file: {_com_message(exc)}") from exc
        finally:
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass


def _powerpoint_to_pdf(src: Path, dst: Path) -> None:
    with _com_app("PowerPoint.Application") as powerpoint:
        presentation = None
        try:
            # Open(FileName, ReadOnly, Untitled, WithWindow)
            presentation = powerpoint.Presentations.Open(str(src), True, False, False)
            presentation.SaveAs(str(dst), 32)  # 32 = ppSaveAsPDF
        except Exception as exc:
            raise ConversionError(f"PowerPoint could not convert this file: {_com_message(exc)}") from exc
        finally:
            if presentation is not None:
                try:
                    presentation.Close()
                except Exception:
                    pass


def _excel_to_pdf(src: Path, dst: Path) -> None:
    with _com_app("Excel.Application") as excel:
        excel.Visible = False
        excel.DisplayAlerts = False
        workbook = None
        try:
            # Open(FileName, UpdateLinks, ReadOnly)
            workbook = excel.Workbooks.Open(str(src), 0, True)
            workbook.ExportAsFixedFormat(0, str(dst))  # 0 = xlTypePDF
        except Exception as exc:
            raise ConversionError(f"Excel could not convert this file: {_com_message(exc)}") from exc
        finally:
            if workbook is not None:
                try:
                    workbook.Close(False)
                except Exception:
                    pass


def _find_soffice() -> Optional[str]:
    """Look for LibreOffice's command-line program."""
    found = shutil.which("soffice")
    if found:
        return found
    for variable in ("PROGRAMFILES", "PROGRAMFILES(X86)"):
        base = os.environ.get(variable)
        if base:
            candidate = Path(base) / "LibreOffice" / "program" / "soffice.exe"
            if candidate.exists():
                return str(candidate)
    return None


def _libreoffice_to_pdf(src: Path, dst: Path) -> None:
    """Fallback for DOCX/PPTX/XLSX when Microsoft Office is not available."""
    soffice = _find_soffice()
    if not soffice:
        raise BackendUnavailable("LibreOffice was not found")

    # LibreOffice picks the output name itself, so we let it write into a
    # temporary folder and then move the result to the final location.
    with tempfile.TemporaryDirectory() as tmp:
        command = [soffice, "--headless", "--norestore",
                   "--convert-to", "pdf", "--outdir", tmp, str(src)]
        try:
            process = subprocess.run(
                command, capture_output=True, text=True, timeout=300,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except subprocess.TimeoutExpired as exc:
            raise ConversionError("LibreOffice took too long (over 5 minutes).") from exc

        produced = Path(tmp) / f"{src.stem}.pdf"
        if process.returncode != 0 or not produced.exists():
            details = (process.stderr or process.stdout or "no details").strip()
            raise ConversionError(f"LibreOffice could not convert this file: {details}")
        shutil.move(str(produced), str(dst))


_OFFICE_NATIVE: Dict[str, Callable[[Path, Path], None]] = {
    ".docx": _word_to_pdf,
    ".pptx": _powerpoint_to_pdf,
    ".xlsx": _excel_to_pdf,
}


def _office_document_to_pdf(src: Path, dst: Path) -> None:
    """Try Microsoft Office first (best quality), then LibreOffice."""
    reasons = []
    attempts = (
        ("Microsoft Office", _OFFICE_NATIVE[src.suffix.lower()]),
        ("LibreOffice", _libreoffice_to_pdf),
    )
    for name, converter in attempts:
        try:
            converter(src, dst)
            return
        except BackendUnavailable as exc:
            reasons.append(f"{name}: {exc}")
    raise MissingDependencyError(
        "No program is available to convert Office documents. "
        "Install Microsoft Office or the free LibreOffice (libreoffice.org). "
        "Details -> " + " | ".join(reasons)
    )


# --------------------------------------------------------------------------
# 4. Images (JPG, JPEG, PNG)
# --------------------------------------------------------------------------

def _image_to_pdf(src: Path, dst: Path) -> None:
    try:
        from PIL import Image, ImageOps, UnidentifiedImageError
    except ImportError as exc:
        raise MissingDependencyError(
            "The 'Pillow' library is missing. Install it with: pip install Pillow"
        ) from exc

    try:
        with Image.open(src) as opened:
            image = ImageOps.exif_transpose(opened)  # respect phone-photo rotation

            # PDF has no transparency in this mode, so put transparent PNGs on white.
            has_alpha = image.mode in ("RGBA", "LA") or (
                image.mode == "P" and "transparency" in image.info
            )
            if has_alpha:
                rgba = image.convert("RGBA")
                background = Image.new("RGB", rgba.size, (255, 255, 255))
                background.paste(rgba, mask=rgba.split()[3])
                image = background
            else:
                image = image.convert("RGB")

            # Choose a resolution so the page is at most A4 (8.27 x 11.69 inches)
            # while keeping the image's own proportions.
            dpi = max(image.width / 8.27, image.height / 11.69, 1.0)
            image.save(dst, "PDF", resolution=dpi)
    except UnidentifiedImageError as exc:
        raise ConversionError("This file is not a valid or supported image.") from exc
    except OSError as exc:
        raise ConversionError(f"The image could not be read or written: {exc}") from exc


# --------------------------------------------------------------------------
# 5. Text files (TXT)
# --------------------------------------------------------------------------

_font_name: Optional[str] = None
_RTL_PATTERN = re.compile(r"[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]")


def _get_pdf_font() -> str:
    """Register a Windows font with wide Unicode coverage (Arial), once.
    ReportLab's built-in fonts only cover basic Western characters."""
    global _font_name
    if _font_name:
        return _font_name

    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    fonts_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    for file_name in ("arial.ttf", "tahoma.ttf", "segoeui.ttf"):
        font_path = fonts_dir / file_name
        if font_path.exists():
            try:
                pdfmetrics.registerFont(TTFont("BodyFont", str(font_path)))
                _font_name = "BodyFont"
                return _font_name
            except Exception:
                continue
    _font_name = "Helvetica"  # fallback: Western characters only
    return _font_name


def _read_text(src: Path) -> str:
    """Read a text file, guessing the encoding (UTF-8, UTF-16 or ANSI)."""
    raw = src.read_bytes()
    if raw.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        return raw.decode("utf-16")
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        return raw.decode("cp1252", errors="replace")


def _prepare_line(line: str) -> tuple[str, bool]:
    """Return (text, is_right_to_left).

    Persian/Arabic need two extra steps to look right in a PDF: letters must be
    'reshaped' (joined) and the line reordered. This needs the optional
    libraries arabic-reshaper and python-bidi. Without them the text is
    written as-is (and Persian would look disconnected)."""
    if not _RTL_PATTERN.search(line):
        return line, False
    try:
        import arabic_reshaper
        from bidi.algorithm import get_display
    except ImportError:
        return line, False
    return get_display(arabic_reshaper.reshape(line)), True


def _text_to_pdf(src: Path, dst: Path) -> None:
    try:
        from reportlab.lib.enums import TA_RIGHT
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.lib.units import mm
        from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer
    except ImportError as exc:
        raise MissingDependencyError(
            "The 'reportlab' library is missing. Install it with: pip install reportlab"
        ) from exc

    text = _read_text(src)
    font = _get_pdf_font()
    left_style = ParagraphStyle("Left", fontName=font, fontSize=11, leading=15)
    right_style = ParagraphStyle("Right", parent=left_style, alignment=TA_RIGHT)

    story = []
    for line in text.splitlines():
        if not line.strip():
            story.append(Spacer(1, 8))  # blank line -> a little vertical space
            continue
        line = line.replace("\t", "    ")
        line, is_rtl = _prepare_line(line)
        safe = escape(line)  # protect characters such as < > &
        stripped = safe.lstrip(" ")
        safe = "&nbsp;" * (len(safe) - len(stripped)) + stripped  # keep indentation
        story.append(Paragraph(safe, right_style if is_rtl else left_style))

    if not story:
        raise ConversionError("The text file contains no readable text.")

    document = SimpleDocTemplate(
        str(dst), pagesize=A4, title=src.stem,
        leftMargin=20 * mm, rightMargin=20 * mm, topMargin=20 * mm, bottomMargin=20 * mm,
    )
    document.build(story)


# --------------------------------------------------------------------------
# 6. The public API used by the GUI
# --------------------------------------------------------------------------

# One place that maps "file extension" -> "function that converts it".
_HANDLERS: Dict[str, Callable[[Path, Path], None]] = {
    ".docx": _office_document_to_pdf,
    ".pptx": _office_document_to_pdf,
    ".xlsx": _office_document_to_pdf,
    ".jpg": _image_to_pdf,
    ".jpeg": _image_to_pdf,
    ".png": _image_to_pdf,
    ".txt": _text_to_pdf,
}

SUPPORTED_EXTENSIONS = tuple(sorted(_HANDLERS))


def convert_file(source, output_dir) -> ConversionResult:
    """Convert ONE file to PDF. This function never raises: every problem is
    returned as a ConversionResult with success=False and a readable message."""
    src = Path(source)
    destination: Optional[Path] = None
    try:
        _validate_source(src)

        folder = Path(output_dir)
        folder.mkdir(parents=True, exist_ok=True)
        destination = _unique_path(folder, src.stem)

        _HANDLERS[src.suffix.lower()](src, destination)
        _verify_output(destination)
        return ConversionResult(src, True, "Converted successfully.", destination)

    except ConversionError as exc:
        error_message = str(exc)
    except PermissionError:
        error_message = ("Permission denied. The file may be open in another program, "
                         "or the output folder is not writable.")
    except Exception as exc:  # last safety net: never crash the whole batch
        error_message = f"Unexpected error ({type(exc).__name__}): {exc}"

    # Something went wrong: remove any half-written PDF so it is not mistaken for a good one.
    if destination is not None and destination.exists():
        try:
            destination.unlink()
        except OSError:
            pass
    return ConversionResult(src, False, error_message)

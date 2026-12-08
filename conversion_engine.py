"""Offline document conversion engines for SnapGrid.

PDF -> DOCX
===========

Two engines are available:

``layout``
    ``pdf2docx`` reconstructs editable paragraphs, tables, and images. It is
    the best choice for digitally generated, text-based PDFs.

``snapshot``
    Every PDF page is rendered to a JPEG and placed on a Word page with the
    exact same dimensions as the source page. This is the best choice for
    scans, photos, and vector-heavy pages where visual fidelity matters more
    than editability. It does not perform OCR, so the result is a picture of
    each page rather than editable text.

``auto`` (the default) uses the layout engine when most pages contain a
useful amount of text, otherwise it uses snapshots. If layout conversion
fails, snapshots are used as a fallback so the user still gets a usable file.

DOCX -> PDF
===========

Microsoft Word is used on Windows because it gives the best fidelity. If Word
is unavailable, LibreOffice is used instead. LibreOffice is also the engine on
Linux and macOS.
"""

from __future__ import annotations

import io
import logging
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import Callable

import fitz  # PyMuPDF
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

#: Default resolution for page snapshots. 200 DPI is sharp enough for print
#: while keeping the resulting DOCX reasonably small.
DEFAULT_SNAPSHOT_DPI = 200

#: A page needs at least this many characters to count as a "text page" when
#: choosing an engine automatically.
MIN_TEXT_CHARS_PER_TEXT_PAGE = 120

#: Fraction of pages that must contain text before the layout engine is used.
TEXT_PAGE_RATIO = 0.5

JPEG_QUALITY = 88

#: Word cannot create pages larger than 22 inches.
WORD_MAX_PAGE_MM = 22 * 25.4

_WORD_EXPORT_PDF = 17  # wdExportFormatPDF
_WORD_EXPORT_ALL = 0  # wdExportAllDocument
_WORD_EXPORT_DOCUMENT_CONTENT = 0  # wdExportDocumentContent
_WORD_EXPORT_PRINT = 0  # wdExportOptimizeForPrint
_WORD_EXPORT_HEADING_BOOKMARKS = 1  # wdExportCreateHeadingBookmarks


class ConversionError(RuntimeError):
    """Raised when a document cannot be converted."""


def _absolute(path: str) -> str:
    return os.path.abspath(os.path.expanduser(path))


def _require_file(path: str, description: str) -> None:
    if not os.path.exists(path):
        raise ConversionError(f"{description} not found: {path}")
    if not os.path.isfile(path):
        raise ConversionError(f"{description} is not a file: {path}")


def _prepare_output(path: str) -> None:
    if os.path.isdir(path):
        raise ConversionError(f"Output path is a directory: {path}")
    parent = os.path.dirname(path)
    if parent:
        try:
            os.makedirs(parent, exist_ok=True)
        except OSError as exc:
            raise ConversionError(f"Could not create output directory '{parent}': {exc}") from exc


def _temp_path(target: str) -> str:
    parent = os.path.dirname(os.path.abspath(target)) or "."
    suffix = os.path.splitext(target)[1].lower() or ".tmp"
    fd, path = tempfile.mkstemp(prefix=".snapgrid-", suffix=suffix, dir=parent)
    os.close(fd)
    return path


def _replace_output(temp_path: str, target: str) -> None:
    try:
        os.replace(temp_path, target)
    except OSError as exc:
        raise ConversionError(f"Could not write output file '{target}': {exc}") from exc


def _remove_quietly(path: str | None) -> None:
    if not path:
        return
    try:
        if os.path.exists(path):
            os.remove(path)
    except OSError:
        pass


def _open_pdf(path: str) -> fitz.Document:
    try:
        document = fitz.open(path)
    except Exception as exc:  # PyMuPDF raises several exception types
        raise ConversionError(f"Could not open PDF '{path}': {exc}") from exc

    if document.needs_pass:
        document.close()
        raise ConversionError(
            f"PDF is password-protected: {path}. Remove the password and try again."
        )
    if document.page_count == 0:
        document.close()
        raise ConversionError(f"PDF has no pages: {path}")
    return document


def _page_text_lengths(pdf_document: fitz.Document) -> list[int]:
    lengths: list[int] = []
    for page in pdf_document:
        try:
            text = page.get_text("text")
        except Exception as exc:
            raise ConversionError(
                f"Could not read page {page.number + 1} of the PDF: {exc}"
            ) from exc
        lengths.append(len(text.strip()))
    return lengths


def _choose_engine(text_lengths: list[int]) -> tuple[str, int]:
    text_pages = sum(1 for length in text_lengths if length >= MIN_TEXT_CHARS_PER_TEXT_PAGE)
    if not text_lengths:
        return "snapshot", 0
    if text_pages / len(text_lengths) >= TEXT_PAGE_RATIO:
        return "layout", text_pages
    return "snapshot", text_pages


def _normalise_dpi(dpi: int) -> int:
    try:
        value = int(dpi)
    except (TypeError, ValueError) as exc:
        raise ConversionError(f"Invalid DPI value: {dpi!r}") from exc
    return max(72, min(600, value))


def _set_section_geometry(section, width_mm: float, height_mm: float) -> tuple[float, float, bool]:
    """Apply a PDF page size to a Word section.

    Word has a maximum page size of 22 inches, so unusually large PDF pages
    are scaled down proportionally.
    """
    if width_mm < 1 or height_mm < 1:
        raise ConversionError("PDF contains a page with an invalid size.")

    clamped = False
    if width_mm > WORD_MAX_PAGE_MM or height_mm > WORD_MAX_PAGE_MM:
        scale = min(WORD_MAX_PAGE_MM / width_mm, WORD_MAX_PAGE_MM / height_mm)
        width_mm *= scale
        height_mm *= scale
        clamped = True

    section.orientation = WD_ORIENT.LANDSCAPE if width_mm > height_mm else WD_ORIENT.PORTRAIT
    section.page_width = Mm(width_mm)
    section.page_height = Mm(height_mm)
    section.top_margin = Mm(0)
    section.bottom_margin = Mm(0)
    section.left_margin = Mm(0)
    section.right_margin = Mm(0)
    section.header_distance = Mm(0)
    section.footer_distance = Mm(0)
    return width_mm, height_mm, clamped


def _anchor_picture_to_page(paragraph, image_bytes: bytes, width_mm: float, height_mm: float) -> None:
    """Insert a picture that is anchored to the page at (0, 0).

    Inline pictures that fill a whole page can push themselves onto the next
    page because Word reserves space for the paragraph mark. Anchoring the
    picture to the page avoids that and keeps the page count identical to the
    source PDF.
    """
    run = paragraph.add_run()
    run.add_picture(io.BytesIO(image_bytes), width=Mm(width_mm), height=Mm(height_mm))

    inline_elements = run._r.xpath(".//wp:inline")
    if not inline_elements:
        raise ConversionError("Could not place the page image in the Word document.")
    inline = inline_elements[0]

    anchor = OxmlElement("wp:anchor")
    for name, value in (
        ("distT", "0"),
        ("distB", "0"),
        ("distL", "0"),
        ("distR", "0"),
        ("simplePos", "0"),
        ("relativeHeight", "251658240"),
        ("behindDoc", "1"),
        ("locked", "0"),
        ("layoutInCell", "1"),
        ("allowOverlap", "1"),
    ):
        anchor.set(name, value)

    simple_pos = OxmlElement("wp:simplePos")
    simple_pos.set("x", "0")
    simple_pos.set("y", "0")
    anchor.append(simple_pos)

    position_h = OxmlElement("wp:positionH")
    position_h.set("relativeFrom", "page")
    offset_h = OxmlElement("wp:posOffset")
    offset_h.text = "0"
    position_h.append(offset_h)
    anchor.append(position_h)

    position_v = OxmlElement("wp:positionV")
    position_v.set("relativeFrom", "page")
    offset_v = OxmlElement("wp:posOffset")
    offset_v.text = "0"
    position_v.append(offset_v)
    anchor.append(position_v)

    # Schema order: extent, effectExtent, wrapNone, docPr, cNvGraphicFramePr,
    # graphic. Getting this order wrong makes Word reject the file.
    for tag in ("wp:extent", "wp:effectExtent"):
        element = inline.find(qn(tag))
        if element is not None:
            anchor.append(element)
    anchor.append(OxmlElement("wp:wrapNone"))
    for tag in ("wp:docPr", "wp:cNvGraphicFramePr", "a:graphic"):
        element = inline.find(qn(tag))
        if element is not None:
            anchor.append(element)

    inline.getparent().replace(inline, anchor)


def _convert_with_snapshots(pdf_document: fitz.Document, output_docx: str, dpi: int) -> None:
    dpi = _normalise_dpi(dpi)
    zoom = dpi / 72.0
    matrix = fitz.Matrix(zoom, zoom)

    word_document = Document()
    word_document.core_properties.title = os.path.splitext(os.path.basename(pdf_document.name))[0]
    word_document.core_properties.comments = (
        f"PDF pages rendered by SnapGrid at {dpi} DPI. "
        "This file contains page images, not OCR text."
    )

    previous_size: tuple[float, float] | None = None
    warned_about_size = False

    for index, page in enumerate(pdf_document):
        width_mm = page.rect.width * 25.4 / 72.0
        height_mm = page.rect.height * 25.4 / 72.0
        size_key = (round(width_mm, 1), round(height_mm, 1))

        if index == 0:
            section = word_document.sections[0]
        elif size_key != previous_size:
            section = word_document.add_section(WD_SECTION.NEW_PAGE)

        section_width, section_height, clamped = _set_section_geometry(
            section, width_mm, height_mm
        )
        if clamped and not warned_about_size:
            print(
                "Warning: one or more PDF pages are larger than Word's 22-inch limit; "
                "those pages were scaled down proportionally."
            )
            warned_about_size = True

        paragraph = word_document.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph_format = paragraph.paragraph_format
        paragraph_format.space_before = Pt(0)
        paragraph_format.space_after = Pt(0)
        paragraph_format.line_spacing = Pt(1)

        # A section break already starts a new page. When the page size stays
        # the same we are still in the previous section, so request a break.
        if index > 0 and size_key == previous_size:
            paragraph_format.page_break_before = True

        try:
            pixmap = page.get_pixmap(matrix=matrix, alpha=False, colorspace=fitz.csRGB)
            image_bytes = pixmap.tobytes("jpeg", jpg_quality=JPEG_QUALITY)
        except Exception as exc:
            raise ConversionError(
                f"Could not render page {index + 1} of the PDF: {exc}"
            ) from exc

        _anchor_picture_to_page(
            paragraph,
            image_bytes,
            section_width,
            section_height,
        )
        previous_size = size_key

    word_document.save(output_docx)
    print(f"Info: {pdf_document.page_count} page(s) rendered at {dpi} DPI.")


def _convert_with_pdf2docx(input_pdf: str, output_docx: str) -> None:
    # pdf2docx configures the root logger for INFO at import time. Keep the
    # CLI output readable by temporarily raising the level.
    from pdf2docx import Converter

    root_logger = logging.getLogger()
    previous_level = root_logger.level
    root_logger.setLevel(logging.WARNING)
    converter = None
    try:
        converter = Converter(input_pdf)
        # Do not silently produce blank pages: let a page error bubble up so
        # the caller can fall back to the snapshot engine.
        converter.convert(output_docx, ignore_page_error=False)
    finally:
        if converter is not None:
            try:
                converter.close()
            except Exception:
                pass
        root_logger.setLevel(previous_level)


def _validate_docx(path: str) -> None:
    if not os.path.isfile(path) or os.path.getsize(path) == 0:
        raise ConversionError("The generated DOCX file is missing or empty.")
    try:
        document = Document(path)
    except Exception as exc:
        raise ConversionError(f"The generated DOCX file is not valid: {exc}") from exc

    has_text = any(paragraph.text.strip() for paragraph in document.paragraphs)
    body_xml = document.element.body.xml
    if not has_text and not document.tables and "w:drawing" not in body_xml:
        raise ConversionError("The generated DOCX file contains no content.")


def convert_pdf_to_docx(
    self,
    input_pdf: str,
    output_docx: str,
    engine: str = "auto",
    dpi: int = DEFAULT_SNAPSHOT_DPI,
) -> None:
    """Convert a PDF file to DOCX.

    Args:
        self: Kept for backwards compatibility with existing callers.
        input_pdf: Path to the source PDF.
        output_docx: Path to the destination DOCX.
        engine: ``auto``, ``layout``, or ``snapshot``.
        dpi: Resolution for snapshot pages (72-600).
    """
    del self  # The conversion engine does not depend on grid settings.

    if engine not in {"auto", "layout", "snapshot"}:
        raise ConversionError(
            f"Unknown conversion engine: {engine!r}. Use auto, layout, or snapshot."
        )

    input_pdf = _absolute(input_pdf)
    output_docx = _absolute(output_docx)
    _require_file(input_pdf, "Input PDF")
    _prepare_output(output_docx)
    if os.path.normcase(input_pdf) == os.path.normcase(output_docx):
        raise ConversionError("The output path must be different from the input path.")

    pdf_document = _open_pdf(input_pdf)
    temp_output = _temp_path(output_docx)
    try:
        text_lengths = _page_text_lengths(pdf_document)
        if engine == "auto":
            chosen_engine, text_pages = _choose_engine(text_lengths)
        else:
            chosen_engine = engine
            text_pages = sum(
                1 for length in text_lengths if length >= MIN_TEXT_CHARS_PER_TEXT_PAGE
            )

        print(
            f"Info: {pdf_document.page_count} page(s), "
            f"{text_pages} with text; using the {chosen_engine} engine."
        )

        used_engine = chosen_engine
        if chosen_engine == "layout":
            try:
                _convert_with_pdf2docx(input_pdf, temp_output)
                _validate_docx(temp_output)
            except Exception as exc:
                print(
                    "Warning: layout reconstruction failed "
                    f"({exc}); falling back to page snapshots."
                )
                _remove_quietly(temp_output)
                temp_output = _temp_path(output_docx)
                _convert_with_snapshots(pdf_document, temp_output, dpi)
                _validate_docx(temp_output)
                used_engine = "snapshot"
        else:
            _convert_with_snapshots(pdf_document, temp_output, dpi)
            _validate_docx(temp_output)

        _replace_output(temp_output, output_docx)
        temp_output = None
        print(
            f"Success: {pdf_document.page_count} page(s) converted to "
            f"{output_docx} ({used_engine} engine)."
        )
    finally:
        pdf_document.close()
        _remove_quietly(temp_output)


def convert_image_only(self, pdf_path: str, docx_path: str) -> None:
    """Deprecated alias for snapshot conversion.

    Kept for callers of the original API; use
    ``convert_pdf_to_docx(..., engine="snapshot")`` instead.
    """
    convert_pdf_to_docx(self, pdf_path, docx_path, engine="snapshot")


def convert_to_docx(self, pdf_in: str, docx_out: str) -> None:
    """Deprecated alias for layout conversion.

    Kept for callers of the original API; use
    ``convert_pdf_to_docx(..., engine="layout")`` instead.
    """
    convert_pdf_to_docx(self, pdf_in, docx_out, engine="layout")


def _convert_docx_with_word(docx_in: str, pdf_out: str) -> None:
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise ConversionError(
            "Microsoft Word conversion requires pywin32. "
            "Install it with: pip install pywin32"
        ) from exc

    # Work on a temporary copy. Copying a file does not copy the Windows
    # "downloaded from the internet" mark, so Word will not open the document
    # in Protected View.
    work_dir = tempfile.mkdtemp(prefix="snapgrid-word-")
    word_document = os.path.join(work_dir, "input.docx")
    word = None
    document = None
    co_initialized = False
    try:
        shutil.copyfile(docx_in, word_document)
        pythoncom.CoInitialize()
        co_initialized = True

        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        try:
            word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        except Exception:
            pass
        try:
            word.Options.SaveInterval = 0
        except Exception:
            pass

        document = word.Documents.Open(
            FileName=word_document,
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
            Visible=False,
        )
        document.ExportAsFixedFormat(
            OutputFileName=pdf_out,
            ExportFormat=_WORD_EXPORT_PDF,
            OpenAfterExport=False,
            OptimizeFor=_WORD_EXPORT_PRINT,
            Range=_WORD_EXPORT_ALL,
            Item=_WORD_EXPORT_DOCUMENT_CONTENT,
            IncludeDocProps=True,
            KeepIRM=True,
            CreateBookmarks=_WORD_EXPORT_HEADING_BOOKMARKS,
            DocStructureTags=True,
            BitmapMissingFonts=True,
            UseISO19005_1=False,
        )
    except Exception as exc:
        raise ConversionError(
            f"Microsoft Word could not convert '{os.path.basename(docx_in)}': {exc}"
        ) from exc
    finally:
        if document is not None:
            try:
                document.Close(SaveChanges=False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        if co_initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
        shutil.rmtree(work_dir, ignore_errors=True)


def _find_soffice() -> str | None:
    candidates: list[str] = []
    configured = os.environ.get("SNAPGRID_SOFFICE")
    if configured:
        candidates.append(configured)
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            candidates.append(found)
    if sys.platform == "win32":
        for base in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)")):
            if base:
                candidates.append(os.path.join(base, "LibreOffice", "program", "soffice.exe"))
    elif sys.platform == "darwin":
        candidates.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")

    for candidate in candidates:
        if candidate and os.path.isfile(candidate):
            return candidate
    return None


def _convert_docx_with_libreoffice(soffice: str, docx_in: str, pdf_out: str) -> None:
    work_dir = tempfile.mkdtemp(prefix="snapgrid-lo-")
    try:
        profile_dir = os.path.join(work_dir, "profile")
        output_dir = os.path.join(work_dir, "output")
        os.makedirs(profile_dir)
        os.makedirs(output_dir)

        command = [
            soffice,
            "--headless",
            "--norestore",
            "--invisible",
            "--nodefault",
            "--nofirststartwizard",
            "--nolockcheck",
            f"-env:UserInstallation={Path(profile_dir).as_uri()}",
            "--convert-to",
            "pdf:writer_pdf_Export",
            "--outdir",
            output_dir,
            docx_in,
        ]
        try:
            process = subprocess.run(
                command,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=180,
                check=False,
            )
        except subprocess.TimeoutExpired as exc:
            raise ConversionError(
                "LibreOffice timed out while converting the document."
            ) from exc
        except OSError as exc:
            raise ConversionError(f"Could not start LibreOffice: {exc}") from exc

        produced = os.path.join(
            output_dir,
            os.path.splitext(os.path.basename(docx_in))[0] + ".pdf",
        )
        # Some LibreOffice builds detach from the console and return before
        # the file has been flushed; give them a moment to finish.
        for _ in range(40):
            if os.path.isfile(produced):
                break
            time.sleep(0.25)
        if not os.path.isfile(produced):
            # LibreOffice may change the case of the extension.
            candidates = [
                os.path.join(output_dir, name)
                for name in os.listdir(output_dir)
                if name.lower().endswith(".pdf")
            ]
            if len(candidates) == 1:
                produced = candidates[0]
        if not os.path.isfile(produced):
            details = (process.stderr or process.stdout or "").strip()
            if details:
                details = " " + details[-500:]
            raise ConversionError(
                "LibreOffice could not convert the document." + details
            )
        os.replace(produced, pdf_out)
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)


def _validate_pdf(path: str) -> None:
    if not os.path.isfile(path) or os.path.getsize(path) == 0:
        raise ConversionError("The generated PDF file is missing or empty.")
    try:
        document = fitz.open(path)
        try:
            if document.page_count < 1:
                raise ConversionError("The generated PDF file has no pages.")
            _ = document[0].rect
        finally:
            document.close()
    except ConversionError:
        raise
    except Exception as exc:
        raise ConversionError(f"The generated PDF file is not valid: {exc}") from exc


def convert_docx_to_pdf(self, docx_in: str, pdf_out: str) -> None:
    """Convert a DOCX file to PDF using Word (Windows) or LibreOffice."""
    del self  # The conversion engine does not depend on grid settings.

    docx_in = _absolute(docx_in)
    pdf_out = _absolute(pdf_out)
    _require_file(docx_in, "Input DOCX")
    _prepare_output(pdf_out)
    if os.path.normcase(docx_in) == os.path.normcase(pdf_out):
        raise ConversionError("The output path must be different from the input path.")

    # Read the file with python-docx first. This catches corrupt and
    # password-protected documents before Word can show a modal dialog.
    try:
        probe = Document(docx_in)
        del probe
    except Exception as exc:
        raise ConversionError(
            f"Could not read Word document '{docx_in}': {exc}. "
            "If the file is password-protected, remove the password first."
        ) from exc

    temp_output = _temp_path(pdf_out)
    engines: list[tuple[str, Callable[[], None]]] = []
    if sys.platform == "win32":
        engines.append(("Microsoft Word", lambda: _convert_docx_with_word(docx_in, temp_output)))
    soffice = _find_soffice()
    if soffice:
        engines.append(
            ("LibreOffice", lambda: _convert_docx_with_libreoffice(soffice, docx_in, temp_output))
        )

    if not engines:
        _remove_quietly(temp_output)
        raise ConversionError(
            "No PDF conversion engine is available. Install Microsoft Word "
            "(Windows) or LibreOffice, then try again."
        )

    errors: list[str] = []
    try:
        for engine_name, converter in engines:
            print(f"Info: Converting with {engine_name}...")
            try:
                converter()
                _validate_pdf(temp_output)
                _replace_output(temp_output, pdf_out)
                temp_output = None
                print(f"Success: PDF created at {pdf_out} using {engine_name}.")
                return
            except Exception as exc:
                errors.append(f"{engine_name}: {exc}")
                _remove_quietly(temp_output)
                temp_output = _temp_path(pdf_out)

        raise ConversionError("Conversion failed. " + " | ".join(errors))
    finally:
        _remove_quietly(temp_output)

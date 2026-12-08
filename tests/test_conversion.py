import io
import os
import shutil
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from unittest import mock

import fitz
from docx import Document
from PIL import Image

from conversion_engine import (
    ConversionError,
    _choose_engine,
    convert_docx_to_pdf,
    convert_pdf_to_docx,
)
import conversion_engine as engine_module


A4 = (595.276, 841.89)
LETTER_LANDSCAPE = (792.0, 612.0)


def _image_bytes(size=(400, 300), color=(210, 230, 250)):
    image = Image.new("RGB", size, color)
    buffer = io.BytesIO()
    image.save(buffer, "JPEG", quality=90)
    return buffer.getvalue()


def _make_pdf(path, pages):
    """Create a PDF from small page specifications.

    Each page is ``{"size": (width, height), "text": str|None, "image": bool}``.
    """
    document = fitz.open()
    try:
        for spec in pages:
            width, height = spec.get("size", A4)
            page = document.new_page(width=width, height=height)
            if spec.get("image"):
                page.insert_image(page.rect, stream=_image_bytes())
            if spec.get("text"):
                page.insert_textbox(
                    fitz.Rect(72, 72, width - 72, height - 72),
                    spec["text"],
                    fontsize=12,
                )
        document.save(path)
    finally:
        document.close()


class ConversionTestCase(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.mkdtemp(prefix="snapgrid-tests-")

    def tearDown(self):
        shutil.rmtree(self.directory, ignore_errors=True)

    def path(self, name):
        return os.path.join(self.directory, name)

    def test_snapshot_preserves_page_sizes_and_fills_pages(self):
        source = self.path("scanned.pdf")
        output = self.path("scanned.docx")
        _make_pdf(
            source,
            [
                {"size": A4, "image": True},
                {"size": LETTER_LANDSCAPE, "image": True},
            ],
        )

        convert_pdf_to_docx(None, source, output, engine="snapshot", dpi=100)

        document = Document(output)
        self.assertEqual(len(document.sections), 2)
        self.assertEqual(len(document.inline_shapes), 0)

        expected = [
            (A4[0] * 25.4 / 72, A4[1] * 25.4 / 72),
            (LETTER_LANDSCAPE[0] * 25.4 / 72, LETTER_LANDSCAPE[1] * 25.4 / 72),
        ]
        for section, (width_mm, height_mm) in zip(document.sections, expected):
            self.assertAlmostEqual(section.page_width.mm, width_mm, delta=0.6)
            self.assertAlmostEqual(section.page_height.mm, height_mm, delta=0.6)
            self.assertEqual(section.left_margin.mm, 0)
            self.assertEqual(section.top_margin.mm, 0)

        body = document.element.body.xml
        self.assertEqual(body.count("<w:drawing>"), 2)

        with zipfile.ZipFile(output) as archive:
            media = [name for name in archive.namelist() if name.startswith("word/media/")]
        self.assertEqual(len(media), 2)
        self.assertTrue(all(name.lower().endswith((".jpg", ".jpeg")) for name in media))

    def test_snapshot_uses_one_section_for_uniform_pages(self):
        source = self.path("uniform.pdf")
        output = self.path("uniform.docx")
        _make_pdf(source, [{"size": A4, "image": True} for _ in range(3)])

        convert_pdf_to_docx(None, source, output, engine="snapshot", dpi=100)

        document = Document(output)
        self.assertEqual(len(document.sections), 1)
        self.assertEqual(document.element.body.xml.count("<w:drawing>"), 3)

    def test_auto_uses_layout_for_text_pdf(self):
        source = self.path("text.pdf")
        output = self.path("text.docx")
        text = "SnapGrid conversion test. " * 10
        _make_pdf(source, [{"text": text}, {"text": text}])

        convert_pdf_to_docx(None, source, output)

        document = Document(output)
        document_text = "\n".join(paragraph.text for paragraph in document.paragraphs)
        self.assertIn("SnapGrid conversion test", document_text)
        self.assertGreater(len(document.sections), 0)
        self.assertAlmostEqual(
            document.sections[0].page_width.mm, A4[0] * 25.4 / 72, delta=1.0
        )

    def test_auto_uses_snapshots_for_scanned_pdf(self):
        source = self.path("scan.pdf")
        output = self.path("scan.docx")
        _make_pdf(source, [{"image": True}, {"image": True}])

        convert_pdf_to_docx(None, source, output)

        document = Document(output)
        self.assertEqual(document.element.body.xml.count("<w:drawing>"), 2)
        self.assertEqual(
            [paragraph.text.strip() for paragraph in document.paragraphs if paragraph.text.strip()],
            [],
        )

    def test_auto_uses_snapshots_for_mostly_scanned_pdf(self):
        source = self.path("mixed.pdf")
        output = self.path("mixed.docx")
        _make_pdf(
            source,
            [
                {"image": True},
                {"image": True},
                {"image": True},
                {"text": "A short cover page. " * 10},
            ],
        )

        convert_pdf_to_docx(None, source, output)

        document = Document(output)
        self.assertEqual(document.element.body.xml.count("<w:drawing>"), 4)

    def test_layout_failure_falls_back_to_snapshots(self):
        source = self.path("text.pdf")
        output = self.path("fallback.docx")
        _make_pdf(source, [{"text": "Fallback text. " * 20}])

        buffer = io.StringIO()
        with mock.patch.object(
            engine_module, "_convert_with_pdf2docx", side_effect=RuntimeError("boom")
        ), redirect_stdout(buffer):
            convert_pdf_to_docx(None, source, output, engine="layout")

        self.assertTrue(os.path.isfile(output))
        self.assertIn("falling back to page snapshots", buffer.getvalue())
        self.assertEqual(Document(output).element.body.xml.count("<w:drawing>"), 1)

    def test_password_protected_pdf_is_rejected(self):
        source = self.path("encrypted.pdf")
        output = self.path("encrypted.docx")
        document = fitz.open()
        page = document.new_page()
        page.insert_text((72, 72), "secret")
        document.save(
            source,
            encryption=fitz.PDF_ENCRYPT_AES_256,
            user_pw="password",
            owner_pw="owner",
        )
        document.close()

        with self.assertRaises(ConversionError) as context:
            convert_pdf_to_docx(None, source, output)

        self.assertIn("password-protected", str(context.exception))
        self.assertFalse(os.path.exists(output))

    def test_invalid_pdf_is_rejected_without_output(self):
        source = self.path("broken.pdf")
        output = self.path("broken.docx")
        with open(source, "w", encoding="utf-8") as handle:
            handle.write("this is not a PDF")

        with self.assertRaises(ConversionError):
            convert_pdf_to_docx(None, source, output)

        self.assertFalse(os.path.exists(output))

    def test_engine_selection(self):
        self.assertEqual(_choose_engine([1000, 1000]), ("layout", 2))
        self.assertEqual(_choose_engine([0, 0, 1000]), ("snapshot", 1))
        self.assertEqual(_choose_engine([]), ("snapshot", 0))

    def test_docx_to_pdf_falls_back_to_libreoffice(self):
        source = self.path("document.docx")
        output = self.path("document.pdf")
        document = Document()
        document.add_paragraph("Hello from SnapGrid")
        document.save(source)

        def fake_libreoffice(_soffice, _docx_in, pdf_out):
            pdf = fitz.open()
            try:
                pdf.new_page()
                pdf.save(pdf_out)
            finally:
                pdf.close()

        with mock.patch.object(engine_module.sys, "platform", "win32"), mock.patch.object(
            engine_module, "_convert_docx_with_word", side_effect=ConversionError("no word")
        ), mock.patch.object(
            engine_module, "_find_soffice", return_value="fake-soffice"
        ), mock.patch.object(
            engine_module, "_convert_docx_with_libreoffice", side_effect=fake_libreoffice
        ):
            convert_docx_to_pdf(None, source, output)

        self.assertTrue(os.path.isfile(output))
        pdf = fitz.open(output)
        try:
            self.assertEqual(pdf.page_count, 1)
        finally:
            pdf.close()

    def test_docx_to_pdf_requires_an_engine(self):
        source = self.path("document.docx")
        output = self.path("document.pdf")
        Document().save(source)

        with mock.patch.object(engine_module.sys, "platform", "linux"), mock.patch.object(
            engine_module, "_find_soffice", return_value=None
        ):
            with self.assertRaises(ConversionError) as context:
                convert_docx_to_pdf(None, source, output)

        self.assertIn("No PDF conversion engine", str(context.exception))


class OutputNamingTestCase(unittest.TestCase):
    def test_extension_is_replaced_or_added(self):
        import SnapGrid

        self.assertEqual(SnapGrid._coerce_output("out.PDF", ".docx"), "out.docx")
        self.assertEqual(SnapGrid._coerce_output("out", ".pdf"), "out.pdf")
        self.assertEqual(SnapGrid._coerce_output("out.docx", ".docx"), "out.docx")

    def test_default_conversion_output_is_next_to_input(self):
        import SnapGrid

        directory = tempfile.mkdtemp(prefix="snapgrid-tests-")
        try:
            source = os.path.join(directory, "report.final.pdf")
            self.assertEqual(
                SnapGrid._default_conversion_output(source, ".docx"),
                os.path.join(directory, "report.final.docx"),
            )
        finally:
            shutil.rmtree(directory, ignore_errors=True)


@unittest.skipUnless(sys.platform == "win32", "Microsoft Word is Windows-only")
@unittest.skipUnless(
    os.environ.get("SNAPGRID_TEST_WORD") == "1",
    "set SNAPGRID_TEST_WORD=1 to run the Microsoft Word integration test",
)
class WordIntegrationTestCase(unittest.TestCase):
    def test_docx_to_pdf_with_word(self):
        directory = tempfile.mkdtemp(prefix="snapgrid-tests-")
        try:
            source = os.path.join(directory, "word.docx")
            output = os.path.join(directory, "word.pdf")
            document = Document()
            document.add_paragraph("SnapGrid Word integration test")
            document.save(source)

            convert_docx_to_pdf(None, source, output)

            pdf = fitz.open(output)
            try:
                self.assertEqual(pdf.page_count, 1)
            finally:
                pdf.close()
        finally:
            shutil.rmtree(directory, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()

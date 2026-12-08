import argparse
import os
import re
import sys

from PIL import Image
from fpdf import FPDF
from conversion_engine import (
    DEFAULT_SNAPSHOT_DPI,
    ConversionError,
    convert_pdf_to_docx,
    convert_docx_to_pdf,
)
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH


class SnapGrid:
    def __init__(self):
        # Default margins in millimeters (safe for most printers)
        self.margin = 10
        # Standard A4 paper dimensions in millimeters
        self.page_w, self.page_h = 210, 297

    def create_pdf(self, images, output, cols, rows, dim):
        """
        Organizes a list of images into a grid on a PDF with centered placement.
        """
        pdf = FPDF()
        pdf.set_auto_page_break(0)

        # Calculate the available cell size for each grid cell
        cell_w = (self.page_w - (self.margin * (cols + 1))) / cols
        cell_h = (self.page_h - (self.margin * (rows + 1))) / rows

        for i, img_path in enumerate(images):
            # If the current image fills a new page capacity, add a page
            if i % (cols * rows) == 0:
                pdf.add_page()

            idx = i % (cols * rows)

            with Image.open(img_path) as img:
                img_w, img_h = img.size

            max_w = min(dim, cell_w)

            # Calculate scale factor to fit the image inside the cell
            scale = min(max_w / img_w, cell_h / img_h)

            draw_w = img_w * scale
            draw_h = img_h * scale

            # Find the top-left corner of the target cell
            cell_x_start = self.margin + (idx % cols) * (cell_w + self.margin)
            cell_y_start = self.margin + (idx // cols) * (cell_h + self.margin)

            # Calculate offsets to center the image
            offset_x = (cell_w - draw_w) / 2
            offset_y = (cell_h - draw_h) / 2

            pdf.image(img_path, x=cell_x_start + offset_x, y=cell_y_start + offset_y, w=draw_w, h=draw_h)

        pdf.output(output)
        print(f"Success: PDF grid created at {output}")

    def create_word(self, images, output, cols, rows, dim):
        """
        Creates a Word document with images arranged in a grid.
        """
        doc = Document()
        section = doc.sections[0]

        # Set outer margins
        margin_in = self.margin / 25.4
        section.top_margin = section.bottom_margin = Inches(margin_in)
        section.left_margin = section.right_margin = Inches(margin_in)

        # Calculate width and height limits
        internal_gutters_w = (cols - 1) * self.margin
        usable_w_mm = (self.page_w - (self.margin * 2) - internal_gutters_w)
        col_width_in = (usable_w_mm / cols) / 25.4

        internal_gutters_h = (rows - 1) * self.margin
        # Buffer to ensure elements fit within the page
        usable_h_mm = (self.page_h - (self.margin * 2) - internal_gutters_h - 10)
        row_height_in = (usable_h_mm / rows) / 25.4

        table = doc.add_table(rows=0, cols=cols)
        # Remove internal cell padding
        # (Padding cannot be set directly on table object in python-docx)

        for i, img_path in enumerate(images):
            if i % cols == 0:
                row = table.add_row()
                row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
                row.height = Inches(row_height_in)

            cell = row.cells[i % cols]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            paragraph = cell.paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.space_before = 0

            # Apply gutter spacing
            if (i // cols) < (rows - 1):
                paragraph.paragraph_format.space_after = Inches(self.margin / 25.4)
            else:
                paragraph.paragraph_format.space_after = 0

            run = paragraph.add_run()
            max_w_mm = min(dim, col_width_in * 25.4)
            run.add_picture(img_path, width=Inches(max_w_mm / 25.4))

        # Adjust the trailing paragraph to prevent unintended page breaks
        if not doc.paragraphs:
            doc.add_paragraph()

        last_paragraph = doc.paragraphs[-1]
        last_paragraph.paragraph_format.line_spacing = Pt(1)
        last_paragraph.paragraph_format.space_before = Pt(0)
        last_paragraph.paragraph_format.space_after = Pt(0)

        p_run = last_paragraph.add_run()
        p_run.font.size = Pt(1)

        doc.save(output)
        print(f"Success: Word grid created at {output}")


def _parse_grid(parser, value):
    match = re.fullmatch(r"(\d+)\s*[xX]\s*(\d+)", value.strip())
    if not match:
        parser.error("--grid must look like COLSxROWS, for example 2x2")
    cols, rows = (int(part) for part in match.groups())
    if cols < 1 or rows < 1:
        parser.error("--grid values must be at least 1")
    return cols, rows


def _has_extension(path, extension):
    return os.path.splitext(path)[1].lower() == extension


def _coerce_output(path, extension):
    """Give the output path the expected extension."""
    root, current = os.path.splitext(path)
    if current.lower() == extension:
        return path
    if current.lower() in (".pdf", ".docx"):
        return root + extension
    return path + extension


def _default_conversion_output(input_path, extension):
    """Place the converted file next to the input file."""
    folder = os.path.dirname(os.path.abspath(input_path))
    stem = os.path.splitext(os.path.basename(input_path))[0]
    return os.path.join(folder, stem + extension)


def _ensure_output_directory(path):
    parent = os.path.dirname(os.path.abspath(path))
    if parent:
        os.makedirs(parent, exist_ok=True)


def main(argv=None):
    parser = argparse.ArgumentParser(
        description="SnapGrid: image grids and offline PDF/Word conversion"
    )
    parser.add_argument(
        "--mode",
        choices=["pdf", "pdf2docx", "docx2pdf", "word"],
        required=True,
    )
    parser.add_argument(
        "--input",
        nargs="+",
        required=True,
        help="Paths to input files (images for grid modes, one document for conversion modes)",
    )
    parser.add_argument(
        "--output",
        default=None,
        help=(
            "Output path. Grid modes default to output_file.pdf/.docx; "
            "conversion modes default to the input name with the new extension."
        ),
    )
    parser.add_argument("--grid", default="1x1", help="Grid format (e.g., 2x2, 2x3)")
    parser.add_argument("--dim", type=float, default=100.0, help="Max image width in mm")
    parser.add_argument(
        "--dpi",
        type=int,
        default=DEFAULT_SNAPSHOT_DPI,
        help=(
            "Resolution for scanned/image-only PDF pages when converting to DOCX "
            f"(72-600, default {DEFAULT_SNAPSHOT_DPI})"
        ),
    )
    parser.add_argument(
        "--engine",
        choices=["auto", "layout", "snapshot"],
        default="auto",
        help=(
            "PDF to DOCX engine: auto chooses based on text, layout reconstructs "
            "editable text, snapshot preserves each page as an image"
        ),
    )

    args = parser.parse_args(argv)
    tool = SnapGrid()

    try:
        if args.mode in ("pdf", "word"):
            cols, rows = _parse_grid(parser, args.grid)
            if args.dim <= 0:
                parser.error("--dim must be greater than 0")
            for image_path in args.input:
                if not os.path.isfile(image_path):
                    parser.error(f"input image not found: {image_path}")

            if args.mode == "pdf":
                out = _coerce_output(args.output or "output_file", ".pdf")
                _ensure_output_directory(out)
                tool.create_pdf(args.input, out, cols, rows, args.dim)
            else:
                out = _coerce_output(args.output or "output_file", ".docx")
                _ensure_output_directory(out)
                tool.create_word(args.input, out, cols, rows, args.dim)
            return 0

        if len(args.input) != 1:
            parser.error(f"--mode {args.mode} accepts exactly one input file")
        input_path = args.input[0]
        if not os.path.isfile(input_path):
            parser.error(f"input file not found: {input_path}")

        if args.mode == "pdf2docx":
            if not 72 <= args.dpi <= 600:
                parser.error("--dpi must be between 72 and 600")
            if not _has_extension(input_path, ".pdf"):
                parser.error(f"--mode pdf2docx expects a PDF input: {input_path}")
            out = (
                _coerce_output(args.output, ".docx")
                if args.output
                else _default_conversion_output(input_path, ".docx")
            )
            _ensure_output_directory(out)
            convert_pdf_to_docx(
                tool,
                input_path,
                out,
                engine=args.engine,
                dpi=args.dpi,
            )
        else:
            if not _has_extension(input_path, ".docx"):
                parser.error(f"--mode docx2pdf expects a DOCX input: {input_path}")
            out = (
                _coerce_output(args.output, ".pdf")
                if args.output
                else _default_conversion_output(input_path, ".pdf")
            )
            _ensure_output_directory(out)
            convert_docx_to_pdf(tool, input_path, out)
        return 0
    except ConversionError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    except OSError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())

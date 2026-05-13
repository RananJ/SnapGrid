import argparse
from PIL import Image
from fpdf import FPDF
from conversion_engine import convert_pdf_to_docx, convert_to_pdf
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH

class PrintReady:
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
        table.left_padding = table.right_padding = table.top_padding = table.bottom_padding = 0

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


def main():
    parser = argparse.ArgumentParser(description="PrintReady: Image Grid & Document Converter")
    parser.add_argument("--mode", choices=["pdf", "pdf2docx", "docx2pdf", "word"], required=True)
    parser.add_argument("--input", nargs="+", help="Paths to input files (images or documents)")
    parser.add_argument("--output", default="output_file", help="Name of the output file")
    parser.add_argument("--grid", default="1x1", help="Grid format (e.g., 2x2, 2x3)")
    parser.add_argument("--dim", type=float, default=100.0, help="Max image width in mm")
    
    args = parser.parse_args()
    tool = PrintReady()

    if args.mode == "pdf":
        cols, rows = map(int, args.grid.split("x"))
        out = args.output if args.output.endswith(".pdf") else f"{args.output}.pdf"
        tool.create_pdf(args.input, out, cols, rows, args.dim)
    
    elif args.mode == "word":
        cols, rows = map(int, args.grid.split("x"))
        out = args.output if args.output.endswith(".docx") else f"{args.output}.docx"
        tool.create_word(args.input, out, cols, rows, args.dim)
    
    elif args.mode == "pdf2docx":
        out = args.output if args.output.endswith(".docx") else f"{args.output}.docx"
        convert_pdf_to_docx(tool, args.input[0], out)
    
    elif args.mode == "docx2pdf":
        out = args.output if args.output.endswith(".pdf") else f"{args.output}.pdf"
        convert_docx_to_pdf(tool, args.input[0], out)


if __name__ == "__main__":
    main()
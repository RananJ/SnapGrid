import os
import argparse
from PIL import Image
from fpdf import FPDF
from pdf2docx import Converter
from docx2pdf import convert as docx_to_pdf_convert

class PrintReady:
    def __init__(self):
        self.margin = 10  # mm
        self.page_w, self.page_h = 210, 297  # A4 mm

    def create_pdf(self, images, output, cols, rows, dim):
        pdf = FPDF()
        pdf.set_auto_page_break(0)
        
        # Calculate the base "box" size for each image
        cell_w = (self.page_w - (self.margin * (cols + 1))) / cols
        cell_h = (self.page_h - (self.margin * (rows + 1))) / rows

        for i, img_path in enumerate(images):
            if i % (cols * rows) == 0:
                pdf.add_page()
            
            idx = i % (cols * rows)
            
            # 1. Load image to get original pixel dimensions
            with Image.open(img_path) as img:
                img_w, img_h = img.size
            
            # 2. Aspect Ratio & Scaling Math
            # We find the scale for the cell, but also respect your '--dim' cap
            max_w = min(dim, cell_w)
            ratio_w = max_w / img_w
            ratio_h = cell_h / img_h
            
            # Pick the smaller scale factor to ensure it fits perfectly
            scale = min(ratio_w, ratio_h)
            
            draw_w = img_w * scale
            draw_h = img_h * scale

            # 3. Smart Centering Math
            # Calculate the starting (x, y) of the cell
            cell_x_start = self.margin + (idx % cols) * (cell_w + self.margin)
            cell_y_start = self.margin + (idx // cols) * (cell_h + self.margin)
            
            # Calculate the offset to push the image to the center of the cell
            offset_x = (cell_w - draw_w) / 2
            offset_y = (cell_h - draw_h) / 2

            # 4. Draw the image at the centered position
            pdf.image(img_path, x=cell_x_start + offset_x, y=cell_y_start + offset_y, w=draw_w, h=draw_h)
        
        pdf.output(output)
        print(f"Success: {output} created with Smart Centering.")

    def convert_to_docx(self, pdf_in, docx_out):
        cv = Converter(pdf_in)
        cv.convert(docx_out)
        cv.close()

    def convert_to_pdf(self, docx_in, pdf_out):
        docx_to_pdf_convert(docx_in, pdf_out)

# ... (rest of your main() remains the same)

def main():
    parser = argparse.ArgumentParser(description="print_ready: Image Grid & Doc Converter")
    parser.add_argument("--mode", choices=["pdf", "pdf2docx", "docx2pdf"], required=True)
    parser.add_argument("--images", nargs="+", help="Paths to images")
    parser.add_argument("--output", default="output_file", help="Output filename")
    parser.add_argument("--grid", default="1x1", help="Grid format (e.g., 2x2, 2x3)")
    parser.add_argument("--dim", type=float, default=100.0, help="Max image width in mm")
    
    args = parser.parse_args()
    tool = PrintReady()

    if args.mode == "pdf":
        cols, rows = map(int, args.grid.split("x"))
        out = args.output if args.output.endswith(".pdf") else f"{args.output}.pdf"
        tool.create_pdf(args.images, out, cols, rows, args.dim)
    elif args.mode == "pdf2docx":
        out = args.output if args.output.endswith(".docx") else f"{args.output}.docx"
        tool.convert_to_docx(args.images[0], out)
    elif args.mode == "docx2pdf":
        out = args.output if args.output.endswith(".pdf") else f"{args.output}.pdf"
        tool.convert_to_pdf(args.images[0], out)

if __name__ == "__main__":
    main()
import os
import io
import argparse
from PIL import Image
from fpdf import FPDF
from conversion_engine import convert_pdf_to_docx, convert_to_pdf


class PrintReady:
    def __init__(self):
        # Default margins in millimeters (safe for most home printers)
        self.margin = 10  
        # Standard A4 paper dimensions in millimeters
        self.page_w, self.page_h = 210, 297  

    def create_pdf(self, images, output, cols, rows, dim):
        """
        Organizes a list of images into a grid on a PDF with smart centering.
        """
        pdf = FPDF()
        pdf.set_auto_page_break(0)
        
        # Step 1: Calculate the available 'box' size for each grid cell
        # Formula: (Total Page Width - Total Margins) / Number of Columns
        cell_w = (self.page_w - (self.margin * (cols + 1))) / cols
        cell_h = (self.page_h - (self.margin * (rows + 1))) / rows

        for i, img_path in enumerate(images):
            # If the current image fills a new page capacity (cols * rows), add a page
            if i % (cols * rows) == 0:
                pdf.add_page()
            
            # idx is the 'local' index on the current page (resets to 0 every page)
            idx = i % (cols * rows)
            
            # Load image to get original pixel dimensions for aspect ratio math
            with Image.open(img_path) as img:
                img_w, img_h = img.size
            
            # Step 2: Aspect Ratio & Scaling Math
            # We must respect the smaller of: user-defined '--dim' OR the cell width
            max_w = min(dim, cell_w)
            
            # Calculate scale factor to fit the image inside the cell without stretching
            # scale = min(Width_Ratio, Height_Ratio)
            scale = min(max_w / img_w, cell_h / img_h)
            
            # Final drawing dimensions in mm
            draw_w = img_w * scale
            draw_h = img_h * scale

            # Step 3: Coordinate Math (The Grid System)
            # Find the top-left corner of the target cell
            cell_x_start = self.margin + (idx % cols) * (cell_w + self.margin)
            cell_y_start = self.margin + (idx // cols) * (cell_h + self.margin)
            
            # Smart Centering: Calculate offsets if the image is smaller than the cell
            offset_x = (cell_w - draw_w) / 2
            offset_y = (cell_h - draw_h) / 2

            # Draw the image at the centered position within the cell
            pdf.image(img_path, x=cell_x_start + offset_x, y=cell_y_start + offset_y, w=draw_w, h=draw_h)
        
        # Save the final PDF after all images are processed
        pdf.output(output)
        print(f"Success: {output} created with Smart Centering.")



def main():
    parser = argparse.ArgumentParser(description="print_ready: Image Grid & Doc Converter")
    parser.add_argument("--mode", choices=["pdf", "pdf2docx", "docx2pdf"], required=True)
    parser.add_argument("--input", nargs="+", help="Paths to input files (images or PDFs)")
    parser.add_argument("--output", default="output_file", help="Name of the output file")
    parser.add_argument("--grid", default="1x1", help="Grid format (e.g., 2x2, 2x3)")
    parser.add_argument("--dim", type=float, default=100.0, help="Max image width in mm")
    
    args = parser.parse_args()
    tool = PrintReady()

    if args.mode == "pdf":
        cols, rows = map(int, args.grid.split("x"))
        out = args.output if args.output.endswith(".pdf") else f"{args.output}.pdf"
        tool.create_pdf(args.input, out, cols, rows, args.dim)
    
    elif args.mode == "pdf2docx":
        out = args.output if args.output.endswith(".docx") else f"{args.output}.docx"
        # We pass the tool instance as 'self' to the converter functions
        convert_pdf_to_docx(tool, args.input[0], out)
    
    elif args.mode == "docx2pdf":
        out = args.output if args.output.endswith(".pdf") else f"{args.output}.pdf"
        convert_to_pdf(tool, args.input[0], out)

if __name__ == "__main__":
    main()
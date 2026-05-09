import os
import io
import argparse
from PIL import Image
import fitz  # PyMuPDF for high-speed PDF handling
from fpdf import FPDF
from docx import Document
from docx.shared import Inches
from pdf2docx import Converter
from docx2pdf import convert as docx_to_pdf_convert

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

    def convert_pdf_to_docx(self, input_pdf, output_docx):
        """
        The 'Smart Switch': Decides the best conversion engine based on PDF content.
        """
        # Open PDF temporarily to check for text data
        check_doc = fitz.open(input_pdf)
        # If any page has stripped text content, has_text becomes True
        has_text = any(page.get_text().strip() for page in check_doc)
        check_doc.close()

        if has_text:
            # If it's a standard document, use the 'Heavy' reconstruction engine
            print("[INFO] Text detected. Using Method 1 (Heavy Reconstruction).")
            self.convert_to_docx_heavy(input_pdf, output_docx)
        else:
            # If it's your SnapGrid (image-only), use the 'Fast' snapshot engine
            print("[INFO] No text detected. Using Method 2 (High-Speed Extraction).")
            self.convert_fast_image_only(input_pdf, output_docx)

    def convert_fast_image_only(self, pdf_path, docx_path):
        """
        METHOD 2: Screenshots each PDF page and places it in a Word doc.
        Best for image-heavy files; avoids '0 words' errors.
        """
        pdf_doc = fitz.open(pdf_path)
        word_doc = Document()
        
        # Set Word margins to match our PDF tool's defaults (10mm)
        section = word_doc.sections[0]
        margin_in = self.margin / 25.4 # Convert mm to Inches for docx library
        section.top_margin = section.bottom_margin = Inches(margin_in)
        section.left_margin = section.right_margin = Inches(margin_in)

        for page_num in range(len(pdf_doc)):
            page = pdf_doc[page_num]
            # Render page to high-res (300 DPI) image data
            pix = page.get_pixmap(matrix=fitz.Matrix(300/72, 300/72)) 
            img_data = pix.tobytes("png")
            
            # Load into memory and add to the Word document
            img_stream = io.BytesIO(img_data)
            usable_w_in = (self.page_w - (self.margin * 2)) / 25.4
            word_doc.add_picture(img_stream, width=Inches(usable_w_in))
            
            # Add a page break between images (except for the last page)
            if page_num < len(pdf_doc) - 1:
                word_doc.add_page_break()

        word_doc.save(docx_path)
        pdf_doc.close()
        print(f"[SUCCESS] Fast conversion complete: {docx_path}")

    def convert_to_docx_heavy(self, pdf_in, docx_out):
        """
        METHOD 1: Standard layout analysis for text-based PDFs.
        """
        cv = Converter(pdf_in)
        cv.convert(docx_out)
        cv.close()

    def convert_to_pdf(self, docx_in, pdf_out):
        """
        Converts Word documents back into PDFs.
        """
        docx_to_pdf_convert(docx_in, pdf_out)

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
        # We pass the first input file to the converter
        tool.convert_pdf_to_docx(args.input[0], out)
    
    elif args.mode == "docx2pdf":
        out = args.output if args.output.endswith(".pdf") else f"{args.output}.pdf"
        tool.convert_to_pdf(args.input[0], out)

if __name__ == "__main__":
    main()
import io
import fitz  # PyMuPDF for high-speed PDF handling
from docx import Document
from docx.shared import Inches
from pdf2docx import Converter
from docx2pdf import convert as docx_to_pdf_convert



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
        convert_to_docx_heavy(self, input_pdf, output_docx)
    else:
        # If it's your SnapGrid (image-only), use the 'Fast' snapshot engine
        print("[INFO] No text detected. Using Method 2 (High-Speed Extraction).")
        convert_fast_image_only(self, input_pdf, output_docx)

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


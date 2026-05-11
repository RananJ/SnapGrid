import io
import os
import requests
import fitz  # PyMuPDF
from docx import Document
from docx.shared import Inches
from pdf2docx import Converter
from docx2pdf import convert as docx_to_pdf_convert
from dotenv import load_dotenv

# Load API Key
load_dotenv()

def convert_pdf_to_docx(self, input_pdf, output_docx):
    """
    The 'Smart Router': Decides between Local Text, Local Snapshot, or Cloud API.
    """
    check_doc = fitz.open(input_pdf)
    
    # Check for content types
    has_text = any(page.get_text().strip() for page in check_doc)
    has_images = any(len(page.get_images()) > 0 for page in check_doc)
    check_doc.close()

    # ROUTING LOGIC
    if has_text and not has_images:
        print("[ROUTER] Text-only detected. Using Method 1 (Local Reconstruction).")
        convert_to_docx_heavy(self, input_pdf, output_docx)
        
    elif has_images and not has_text:
        print("[ROUTER] Images-only detected. Using Method 2 (High-Speed Snapshot).")
        convert_fast_image_only(self, input_pdf, output_docx)
        
    else:
        # This handles the 'Hybrid' cases where both exist
        print("[ROUTER] Hybrid/Complex layout detected. Triggering DragDropDo API.")
        success = convert_via_dragdropdo(input_pdf, output_docx)
        if not success:
            print("[ROUTER] API failed. Falling back to Method 1 (Local Reconstruction).")
            convert_to_docx_heavy(self, input_pdf, output_docx)

def convert_via_dragdropdo(input_pdf, output_docx):
    """
    METHOD 3: Cloud conversion via DragDropDo.
    """
    api_key = os.getenv("DRAGDROPDO_API_KEY")
    if not api_key:
        print("[ERROR] API Key missing. Please check your .env file.")
        return False

    url = "https://api.dragdropdo.com/v1/convert"
    headers = {"Authorization": f"Bearer {api_key}"}
    
    files = {'file': open(input_pdf, 'rb')}
    data = {'from': 'pdf', 'to': 'docx'}

    try:
        response = requests.post(url, headers=headers, files=files, data=data)
        if response.status_code == 200:
            with open(output_docx, 'wb') as f:
                f.write(response.content)
            print(f"[SUCCESS] API Conversion complete: {output_docx}")
            return True
        else:
            print(f"[ERROR] API failed with status {response.status_code}: {response.text}")
            return False
    except Exception as e:
        print(f"[ERROR] Connection failed: {e}")
        return False

def convert_fast_image_only(self, pdf_path, docx_path):
    """
    METHOD 2: Snapshot engine for image-only grids.
    """
    pdf_doc = fitz.open(pdf_path)
    word_doc = Document()
    
    section = word_doc.sections[0]
    margin_in = self.margin / 25.4 
    section.top_margin = section.bottom_margin = Inches(margin_in)
    section.left_margin = section.right_margin = Inches(margin_in)

    for page_num in range(len(pdf_doc)):
        page = pdf_doc[page_num]
        pix = page.get_pixmap(matrix=fitz.Matrix(300/72, 300/72)) 
        img_data = pix.tobytes("png")
        
        img_stream = io.BytesIO(img_data)
        usable_w_in = (self.page_w - (self.margin * 2)) / 25.4
        word_doc.add_picture(img_stream, width=Inches(usable_w_in))
        
        if page_num < len(pdf_doc) - 1:
            word_doc.add_page_break()

    word_doc.save(docx_path)
    pdf_doc.close()
    print(f"[SUCCESS] Fast conversion complete: {docx_path}")

def convert_to_docx_heavy(self, pdf_in, docx_out):
    cv = Converter(pdf_in)
    cv.convert(docx_out)
    cv.close()

def convert_to_pdf(self, docx_in, pdf_out):
    docx_to_pdf_convert(docx_in, pdf_out)
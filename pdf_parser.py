
import fitz  # PyMuPDF

def extract_text(pdf_path: str) -> str:
    doc = fitz.open(pdf_path)
    text = ""
    for page in doc:
        text += page.get_text("text") + "\n"
    return text

# Alias for compatibility with streamlit_app.py
def parse_pdf(pdf_file) -> str:
    """
    Accepts a file-like object (as uploaded by Streamlit) and returns extracted text.
    """
    # If file-like, save to temp and pass path
    if hasattr(pdf_file, 'read'):
        import tempfile
        with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as tmp:
            tmp.write(pdf_file.read())
            tmp_path = tmp.name
        return extract_text(tmp_path)
    # If already a path
    return extract_text(str(pdf_file))


# --- Added for streamlit_app.py compatibility ---
def extract_from_pdf(pdf_path, extract_images=False, images_outdir=None):
    """
    Stub: Extracts text from each page of a PDF. Returns list of dicts with 'text' and 'page_num'.
    """
    doc = fitz.open(pdf_path)
    pages = []
    for i, page in enumerate(doc):
        pages.append({"text": page.get_text("text"), "page_num": i+1, "images": []})
    return pages

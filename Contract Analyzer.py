import os
import subprocess
import fitz  # PyMuPDF
import docx
import pytesseract
from PIL import Image
from pdf2image import convert_from_path
from langdetect import detect
from sentence_transformers import SentenceTransformer, util
from dateparser.search import search_dates
import re

# Ensure Tesseract is installed
def ensure_tesseract_installed():
    try:
        subprocess.run(["tesseract", "-v"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True)
    except (subprocess.CalledProcessError, FileNotFoundError):
        print("⚠️ Tesseract is not installed. Please install it manually:")
        print("Windows: https://github.com/tesseract-ocr/tesseract")
        print("macOS: brew install tesseract")
        print("Ubuntu: sudo apt install tesseract-ocr")

# Load multilingual embedding model
embedding_model = SentenceTransformer('distiluse-base-multilingual-cased-v1')

# Extract text from different file types
def extract_text_from_file(file_path):
    ext = os.path.splitext(file_path)[1].lower()
    if ext == '.pdf':
        return extract_text_from_pdf(file_path)
    elif ext == '.docx':
        return extract_text_from_docx(file_path)
    elif ext == '.txt':
        with open(file_path, 'r', encoding='utf-8') as f:
            return f.read()
    elif ext in ['.jpg', '.jpeg', '.png']:
        return extract_text_from_image(file_path)
    else:
        print(f"Unsupported file format: {ext}")
        return None

def extract_text_from_pdf(file_path):
    text = ""
    with fitz.open(file_path) as doc:
        for page in doc:
            page_text = page.get_text()
            if page_text.strip():
                text += page_text
            else:
                images = convert_from_path(file_path, first_page=page.number + 1, last_page=page.number + 1)
                for image in images:
                    text += pytesseract.image_to_string(image)
    return text

def extract_text_from_docx(file_path):
    doc = docx.Document(file_path)
    return "\n".join([para.text for para in doc.paragraphs])

def extract_text_from_image(file_path):
    image = Image.open(file_path)
    return pytesseract.image_to_string(image)

# Language detection
def detect_language(text):
    return detect(text)

# Semantic similarity
def check_title_content_match(title, content):
    title_emb = embedding_model.encode(title, convert_to_tensor=True)
    content_emb = embedding_model.encode(content, convert_to_tensor=True)
    similarity = util.pytorch_cos_sim(title_emb, content_emb).item()
    return similarity

# Date extraction
def extract_dates(text):
    explicit = search_dates(text, languages=['en', 'ko'])
    implicit = re.findall(
        r'\b(?:effective\s+as\s+of|effective\s+date\s+is|commences\s+on|valid\s+from|시행일자|유효일자|계약\s*발효일|계약\s*시작일)\b.*?(?:\d{4}[./년-]\s*\d{1,2}[./월-]\s*\d{1,2}[일]?)',
        text
    )
    return {
        "explicit_dates": explicit,
        "implicit_phrases": implicit
    }

# Heuristic to find effective date
def find_effective_date(text):
    patterns = [
        r'(effective\s+date\s+is\s+|shall\s+be\s+effective\s+as\s+of\s+|commences\s+on\s+|valid\s+from\s+)(.*?)(\n|\.|,)',
        r'(시행일자|유효일자|계약\s*발효일|계약\s*시작일)[^\d]*(\d{4}[./년-]\s*\d{1,2}[./월-]\s*\d{1,2}[일]?)'
    ]
    for pattern in patterns:
        matches = re.findall(pattern, text, re.IGNORECASE)
        if matches:
            for match in matches:
                for part in match:
                    date_match = search_dates(part, languages=['en', 'ko'])
                    if date_match:
                        return date_match[0][1]
    return None

# Main analysis function
def analyze_contract_file(file_path, title):
    ensure_tesseract_installed()
    content = extract_text_from_file(file_path)
    if content is None:
        return None

    lang = detect_language(content)
    similarity = check_title_content_match(title, content)
    dates = extract_dates(content)
    effective_date = find_effective_date(content)

    return {
        "language": lang,
        "title_content_similarity": similarity,
        "dates": dates,
        "effective_date": effective_date
    }

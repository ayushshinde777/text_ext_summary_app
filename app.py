import os
from flask import Flask, request, render_template
import pdfplumber
from docx import Document
import pandas as pd
from PIL import Image
import pytesseract
from pptx import Presentation
from transformers import pipeline

pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

app = Flask(__name__)
app.config["UPLOAD_FOLDER"] = "uploads"
os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)

summarizer = pipeline("summarization", model="facebook/bart-large-cnn")

def extract_pdf_text(path):
    text = ""
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            text += page.extract_text() or ""
            text += "\n"
    return text.strip()

def extract_docx_text(path):
    doc = Document(path)
    return "\n".join([p.text for p in doc.paragraphs]).strip()

def extract_excel_text(path):
    df = pd.read_excel(path)
    return df.to_string(index=False)

def extract_image_text(path):
    try:
        image = Image.open(path)
        return pytesseract.image_to_string(image)
    except Exception as e:
        return f"⚠️ OCR failed: {str(e)}"

def extract_ppt_text(path):
    prs = Presentation(path)
    text = ""
    for slide in prs.slides:
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text.strip():
                text += shape.text + "\n"
    return text.strip()

def summarize_text(text):
    if not text or len(text.split()) < 20:  
        return "⚠️ Not enough content to summarize."

    truncated_text = text[:3000]  # avoid model overflow

    try:
        summary = summarizer(
            truncated_text,
            max_length=180,
            min_length=50,
            do_sample=False
        )
        return summary[0]["summary_text"]
    except Exception as e:
        return f"⚠️ Summarization failed: {str(e)}"

@app.route("/", methods=["GET", "POST"])
def home():
    extracted_text, summary_text, file_type = "", "", ""

    if request.method == "POST":
        file = request.files.get("file")

        if file:
            filepath = os.path.join(app.config["UPLOAD_FOLDER"], file.filename)
            file.save(filepath)

            ext = file.filename.lower().split(".")[-1]
            try:
                if ext == "pdf":
                    extracted_text = extract_pdf_text(filepath)
                    file_type = "pdf"
                elif ext == "docx":
                    extracted_text = extract_docx_text(filepath)
                    file_type = "word"
                elif ext in ["xls", "xlsx"]:
                    extracted_text = extract_excel_text(filepath)
                    file_type = "excel"
                elif ext in ["png", "jpg", "jpeg", "bmp", "tiff"]:
                    extracted_text = extract_image_text(filepath)
                    file_type = "image"
                elif ext in ["pptx", "ppt"]:
                    extracted_text = extract_ppt_text(filepath)
                    file_type = "ppt"
                else:
                    extracted_text = "❌ Unsupported file type."
            finally:
                os.remove(filepath)

            if extracted_text and "❌" not in extracted_text:
                summary_text = summarize_text(extracted_text)

    return render_template("home.html",
                           text=extracted_text,
                           summary=summary_text,
                           file_type=file_type)

if __name__ == "__main__":
    app.run(debug=True)

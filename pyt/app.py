import tempfile
from PyPDF2 import PdfReader
from pdf2image import convert_from_bytes
import pytesseract
from pptx import Presentation
from fastapi import FastAPI, UploadFile, File

app = FastAPI()

@app.post("/extract")
async def extract_text(file: UploadFile = File(...)):
    # Save uploaded file temporarily
    temp = tempfile.NamedTemporaryFile(delete=False)
    temp.write(await file.read())
    temp.close()

    text = ""

    # ----- PDF Extraction -----
    if file.filename.lower().endswith(".pdf"):
        try:
            reader = PdfReader(temp.name)
            for page in reader.pages:
                text += page.extract_text() or ""
        except:
            pass

        # OCR if text is almost empty
        if len(text.strip()) < 10:
            try:
                images = convert_from_bytes(open(temp.name, "rb").read())
                for img in images:
                    text += pytesseract.image_to_string(img)
            except:
                text += "\nOCR failed for PDF."

    # ----- PowerPoint Extraction -----
    elif file.filename.lower().endswith((".pptx", ".ppt")):
        try:
            prs = Presentation(temp.name)
            for slide in prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        text += shape.text + "\n"
        except:
            text += "\nFailed to extract text from PowerPoint."

    else:
        text += "\nFile type not supported."

    return {"text": text.strip()}
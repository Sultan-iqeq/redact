import os
import io
import json
import re
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

from docx import Document as DocxDocument
from pptx import Presentation as PptxPresentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
import fitz  # PyMuPDF
from PIL import Image, ImageDraw
import pytesseract

# 🔹 Explicit Tesseract path (adjust if installed elsewhere)
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"

from openai import OpenAI

# ===================== OpenAI config =====================
client = OpenAI(api_key=os.environ.get("OPENAI_API_KEY"))
MODEL_NAME = os.getenv("REDACTOR_MODEL", "gpt-4.1")

POLICY_PROMPT = """
You are a redaction assistant.
Given the FULL text of a document, identify EXACT substrings that must be redacted.
Return ONLY a JSON array of strings (no explanations).

Redact:
- Company names and company addresses
- Reference numbers
- People names
- Sensitive info such as date of birth
- Property locations
- Company values >=100m (£/$/€)

Replace (not redact):
- 'husband' or 'wife' → 'spouse' (handled outside this prompt)

Do NOT redact:
- Company values <100m
- Number of shares if penny/nominal
- Ordinary shares (A/B/C)
- The value of shares involved in the transaction
"""

# ===================== OCR image redaction =====================
def redact_image(img: Image.Image, sensitive_items: set[str]) -> Image.Image:
    """Run OCR, find sensitive items, overwrite only those regions."""
    try:
        data = pytesseract.image_to_data(img, output_type=pytesseract.Output.DICT)
    except Exception as e:
        print(f"[IMG] OCR failed: {e}")
        return img

    draw = ImageDraw.Draw(img)
    for i, word in enumerate(data["text"]):
        if not word.strip():
            continue
        for item in sensitive_items:
            if item.lower() in word.lower():
                x, y, w, h = (
                    data["left"][i],
                    data["top"][i],
                    data["width"][i],
                    data["height"][i],
                )
                draw.rectangle([x, y, x + w, y + h], fill="black")
                print(f"[IMG] Redacted '{word}' at ({x},{y},{w},{h})")
    return img

# ===================== Spouse helpers =====================
SPOUSE_LABEL_RX = re.compile(r"(?im)^\s*(husband|wife|spouse)\s*[:\-–—]\s*([^\r\n]+?)\s*$")
SPOUSE_INLINE_RX = re.compile(
    r"(?i)\b(?:husband|wife|spouse)\s+(?:is|named|=)\s+([A-Z][a-z]+(?:\s+[A-Z][a-z]+){0,3})\b"
)

def extract_spouse_values(full_text: str):
    found = set()
    for m in SPOUSE_LABEL_RX.finditer(full_text):
        val = m.group(2).strip().rstrip(" .;,)") 
        if val:
            found.add(val)
    for m in SPOUSE_INLINE_RX.finditer(full_text):
        val = m.group(1).strip().rstrip(" .;,)") 
        if val:
            found.add(val)
    return found

def replace_spouse_terms_case_aware(text: str) -> str:
    def repl(m):
        word = m.group(0)
        if word.isupper():
            return "SPOUSE"
        if word[0].isupper():
            return "Spouse"
        return "spouse"
    text = re.sub(r"\bhusband\b", repl, text, flags=re.IGNORECASE)
    text = re.sub(r"\bwife\b", repl, text, flags=re.IGNORECASE)
    return text

# ===================== PDF text extraction =====================
def extract_pdf_text_with_tables(pdf_path: Path) -> str:
    doc = fitz.open(str(pdf_path))
    output_lines = []
    for page_num, page in enumerate(doc, start=1):
        words = page.get_text("words")
        if not words:
            continue
        words.sort(key=lambda w: (round(w[1], 1), w[0]))
        current_y = None
        line_words = []
        for w in words:
            y = round(w[1], 1)
            if current_y is None:
                current_y = y
            if abs(y - current_y) > 2:
                output_lines.append("\t".join(line_words))
                line_words = []
                current_y = y
            line_words.append(w[4])
        if line_words:
            output_lines.append("\t".join(line_words))
    return "\n".join(output_lines)

# ===================== JSON extractor =====================
def _extract_json_array(text: str):
    try:
        return json.loads(text)
    except Exception:
        return []

# ===================== LLM call =====================
def get_redaction_list(full_text: str) -> set[str]:
    base_prompt = f"""{POLICY_PROMPT}

Document Text:
{full_text}
"""
    try:
        resp = client.responses.create(
            model=MODEL_NAME,
            input=base_prompt,
            temperature=0,
            max_output_tokens=2048
        )
        raw = resp.output_text or ""
    except Exception as e:
        print(f"❌ LLM request failed: {e}")
        return set()

    items = _extract_json_array(raw)
    return {s.strip() for s in items if isinstance(s, str) and s.strip()}

# ===================== Replacements =====================
def apply_replacements(text: str, sensitive_items):
    out = text
    for item in sorted(sensitive_items, key=len, reverse=True):
        out = out.replace(item, "[REDACTED]")
    out = replace_spouse_terms_case_aware(out)
    return out

# ===================== DOCX =====================
def redact_docx(in_path: Path, out_path: Path, sensitive_items):
    doc = DocxDocument(str(in_path))
    for p in doc.paragraphs:
        for r in p.runs:
            r.text = apply_replacements(r.text, sensitive_items)

    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for r in p.runs:
                        r.text = apply_replacements(r.text, sensitive_items)

    doc.save(str(out_path))
    print(f"✅ DOCX saved: {out_path}")

# ===================== PPTX =====================
def redact_pptx(in_path: Path, out_path: Path, sensitive_items):
    prs = PptxPresentation(str(in_path))
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    img = Image.open(io.BytesIO(shape.image.blob))
                    redacted_img = redact_image(img, sensitive_items)
                    img_bytes = io.BytesIO()
                    redacted_img.save(img_bytes, format="PNG")
                    shape.image.blob = img_bytes.getvalue()
                except Exception as e:
                    print(f"[PPTX] Could not redact image: {e}")
            elif hasattr(shape, "text_frame") and shape.text_frame:
                for p in shape.text_frame.paragraphs:
                    for r in p.runs:
                        r.text = apply_replacements(r.text, sensitive_items)

    prs.save(str(out_path))
    print(f"✅ PPTX saved: {out_path}")

# ===================== PDF =====================
def redact_pdf(in_path: Path, out_path: Path, sensitive_items):
    doc = fitz.open(str(in_path))
    for i, page in enumerate(doc, start=1):
        page_text = page.get_text("text")
        page_changed = False

        # Pass 1: Text redaction
        if page_text.strip():
            for item in sensitive_items:
                matches = page.search_for(item)
                if matches:
                    for rect in matches:
                        page.add_redact_annot(rect, text="[REDACTED]", fill=(0, 0, 0))
                        page_changed = True
            if page_changed:
                page.apply_redactions()
                print(f"[PDF] Page {i}: text redactions applied")

        # Pass 2: OCR for image-based pages
        else:
            pix = page.get_pixmap(dpi=300)
            img = Image.open(io.BytesIO(pix.tobytes("png")))
            try:
                ocr_data = pytesseract.image_to_data(img, output_type=pytesseract.Output.DICT)
                draw = ImageDraw.Draw(img)
                found = 0
                for j, word in enumerate(ocr_data["text"]):
                    if not word.strip():
                        continue
                    for item in sensitive_items:
                        if item.lower() in word.lower():
                            x, y, w, h = (
                                ocr_data["left"][j],
                                ocr_data["top"][j],
                                ocr_data["width"][j],
                                ocr_data["height"][j],
                            )
                            draw.rectangle([x, y, x + w, y + h], fill="black")
                            found += 1
                if found:
                    print(f"[PDF] Page {i}: OCR redacted {found} items")
                    # Replace full page with redacted image
                    rect = page.rect
                    page.clean_contents()
                    img_bytes = io.BytesIO()
                    img.save(img_bytes, format="PNG")
                    page.insert_image(rect, stream=img_bytes.getvalue())
            except Exception as e:
                print(f"[PDF] OCR failed on page {i}: {e}")

    doc.save(str(out_path), deflate=True, garbage=4)
    print(f"✅ PDF saved: {out_path}")

# ===================== Process single file =====================
def process_file(in_path: Path, out_dir: Path):
    out_path = out_dir / (in_path.stem + ".redacted" + in_path.suffix)

    if in_path.suffix.lower() == ".docx":
        doc = DocxDocument(str(in_path))
        full_text = "\n".join([p.text for p in doc.paragraphs] +
                              [cell.text for tbl in doc.tables for row in tbl.rows for cell in row.cells])
    elif in_path.suffix.lower() in (".pptx", ".ppt"):
        prs = PptxPresentation(str(in_path))
        full_text = "\n".join([p.text for slide in prs.slides for shape in slide.shapes
                               if hasattr(shape, "text_frame") and shape.text_frame
                               for p in shape.text_frame.paragraphs])
    elif in_path.suffix.lower() == ".pdf":
        full_text = extract_pdf_text_with_tables(in_path)
    else:
        print(f"⚠️ Skipping unsupported file type: {in_path.suffix}")
        return

    sensitive_items = get_redaction_list(full_text)
    sensitive_items |= extract_spouse_values(full_text)
    print(f"Total items to redact in {in_path.name}: {len(sensitive_items)}")

    if in_path.suffix.lower() == ".docx":
        redact_docx(in_path, out_path, sensitive_items)
    elif in_path.suffix.lower() in (".pptx", ".ppt"):
        redact_pptx(in_path, out_path, sensitive_items)
    elif in_path.suffix.lower() == ".pdf":
        redact_pdf(in_path, out_path, sensitive_items)

# ===================== Driver =====================
def main():
    root = tk.Tk()
    root.withdraw()

    folder_path = filedialog.askdirectory(title="Select folder with documents to redact")
    if not folder_path:
        return

    folder = Path(folder_path)
    out_dir = folder / "redact-out"
    out_dir.mkdir(exist_ok=True)

    files = list(folder.glob("*.docx")) + list(folder.glob("*.pptx")) + list(folder.glob("*.ppt")) + list(folder.glob("*.pdf"))
    if not files:
        messagebox.showinfo("No files", "No supported files found in this folder.")
        return

    for file in files:
        print(f"\n=== Processing: {file.name} ===")
        process_file(file, out_dir)

    messagebox.showinfo("Done", f"Redacted files saved in:\n{out_dir}")

if __name__ == "__main__":
    main()

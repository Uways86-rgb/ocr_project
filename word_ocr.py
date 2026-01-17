import os
from PIL import Image
import pytesseract
from docx import Document

# ===== CONFIG =====
pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
INPUT_FOLDER = r"C:\Treasury\ReadImages"
OUTPUT_DOC = r"C:\Treasury\Balance EOD.docx"

def clean_text(text):
    """Fix broken lines and remove empty lines"""
    lines = text.splitlines()
    return [line.strip() for line in lines if line.strip()]

def load_processed_images(doc):
    """Return a set of already processed filenames based on Word headings"""
    processed = set()
    for para in doc.paragraphs:
        text = para.text.strip()
        if text.startswith("===== ") and text.endswith(" ====="):
            filename = text[6:-6].strip()
            processed.add(filename)
    return processed

def main():
    # Load existing document or create new
    if os.path.exists(OUTPUT_DOC):
        doc = Document(OUTPUT_DOC)
    else:
        doc = Document()

    processed_images = load_processed_images(doc)

    # Append main header for this batch
    doc.add_paragraph("\n===== EXTRACTED TEXTS FROM IMAGES =====\n")

    # Loop through images
    for filename in os.listdir(INPUT_FOLDER):
        if not filename.lower().endswith((".png", ".jpg", ".jpeg")):
            continue

        if filename in processed_images:
            print(f"Skipping already processed image: {filename}")
            continue

        img_path = os.path.join(INPUT_FOLDER, filename)
        img = Image.open(img_path)

        # OCR
        raw_text = pytesseract.image_to_string(
            img, config='--oem 3 --psm 4 -c preserve_interword_spaces=1'
        )

        lines = clean_text(raw_text)
        if not lines:
            continue

        # Add image name as heading
        doc.add_paragraph(f"===== {filename} =====")

        # Add extracted text line by line
        for line in lines:
            doc.add_paragraph(line)

        doc.add_paragraph("")  # blank line after each image
        print(f"Processed image: {filename}")

    # Save Word document
    doc.save(OUTPUT_DOC)
    print("Word document updated successfully:", OUTPUT_DOC)

if __name__ == "__main__":
    main()

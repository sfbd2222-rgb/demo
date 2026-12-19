import re
import unicodedata
import pandas as pd
import pdfplumber

# Optional OCR fallback (install pytesseract + poppler + ben traineddata if needed)
try:
    import pytesseract
    from pdf2image import convert_from_path
    OCR_AVAILABLE = True
except ImportError:
    OCR_AVAILABLE = False

SUSPICIOUS_NAME_PATTERNS = [
    r"ত্রফিয়া",
    r"মুশিদে",
    r"মজিদে",
    r"মজিনো",
    r"চাম্না|চম্না",
    r"ঝনো",
    r"মোছাম্বদ",
    r"আভক্তার|আভকতার|ভখাতুন|খাতভুন|পারভবিন|ফরভীদা|শামভছুন্নাহার",
    r"মোসাঃ",
]

def normalize_bangla_text(text: str) -> str:
    if not text:
        return ""
    text = unicodedata.normalize("NFC", text)
    # Fix split kar-matra sequences
    text = text.replace("\u09c7\u09be", "\u09cb")   # ে + া -> ো
    text = text.replace("\u09c7\u09d7", "\u09cc")   # ে + ৗ -> ৌ
    # Normalize prefixes & spacing
    text = re.sub(r"মোছাঃ|মোসাঃ", "মোছাঃ", text)
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()

def is_suspicious_name(name: str) -> bool:
    if not name or len(name) < 3:
        return True
    if any(re.search(pat, name) for pat in SUSPICIOUS_NAME_PATTERNS):
        return True
    # Consonant + ভ + consonant (often corrupted reph)
    if re.search(r"[\u0995-\u09b9]ভ[\u0995-\u09b9]", name) and "ভানু" not in name:
        return True
    return False

def ocr_page_bangla(pdf_path: str, page_num: int, dpi: int = 300) -> str:
    if not OCR_AVAILABLE:
        return ""
    images = convert_from_path(pdf_path, dpi=dpi, first_page=page_num, last_page=page_num)
    if not images:
        return ""
    ocr_text = pytesseract.image_to_string(images[0], lang="ben", config="--psm 6")
    return normalize_bangla_text(ocr_text)

def extract_voter_list(pdf_path: str, output_xlsx: str):
    rows = []
    flagged_count = 0

    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages, start=1):
            raw_text = normalize_bangla_text(page.extract_text() or "")
            # Parse entries (adapt regex to your exact block layout)
            blocks = re.findall(r"(\d{4})\.\s*নাম:\s*([^\n]+)", raw_text)
            page_has_bad_name = False

            for sl, name in blocks:
                clean_name = normalize_bangla_text(name)
                if is_suspicious_name(clean_name):
                    page_has_bad_name = True
                    flagged_count += 1
                rows.append({
                    "ক্রমিক নং": sl,
                    "নাম": clean_name,
                    "পৃষ্ঠা নং": i,
                    "Needs_Review": is_suspicious_name(clean_name),
                })

            # If a page has many garbled names, optionally re-run OCR for that page
            if page_has_bad_name and OCR_AVAILABLE:
                _ = ocr_page_bangla(pdf_path, i)

    df = pd.DataFrame(rows)
    df.to_excel(output_xlsx, index=False)
    print(f"Saved {len(df)} rows to {output_xlsx} | Flagged names: {flagged_count}")

if __name__ == "__main__":
    extract_voter_list(
        "613068_com_1922_female_without_photo_107_2025-11-24.pdf",
        "voter_list_cleaned.xlsx",
    )

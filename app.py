import gc
import os
import re
import tempfile
from typing import Optional
from fastapi import FastAPI, File, Form, Header, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pdfplumber
from starlette.background import BackgroundTask

app = FastAPI(title="Voter PDF to Excel API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

ACCESS_KEYS = set(
    k.strip() for k in os.getenv("ACCESS_KEYS", "DEMO-KEY-123").split(",") if k.strip()
)

CID_MAP = {
    "(cid:207)": "ে",
    "(cid:206)": "ে",
    "(cid:208)": "ৈ",
    "(cid:209)": "ৈ",
    "(cid:293)": "ন্ম",
    "(cid:215)": "ক্ত",
    "(cid:276)": "ন্ধ",
    "(cid:279)": "ন্ত",
    "(cid:314)": "ব্দ",
    "(cid:384)": "ত্র",
    "(cid:385)": "রু",
    "(cid:383)": "শু",
    "(cid:296)": "ন্ন",
    "(cid:419)": "কু",
    "(cid:290)": "ন্ধ",
    "(cid:344)": "স্ত",
    "(cid:390)": "হু",
    "(cid:295)": "ন্নি",
    "(cid:292)": "ন্দ",
    "(cid:327)": "ম্ব",
    "(cid:387)": "সূ",
    "(cid:324)": "ম্ম",
    "(cid:245)": "জ্জ",
    "(cid:336)": "ল্ল",
    "(cid:332)": "ল্ক",
    "(cid:297)": "ন্স",
    "(cid:140)": "র",
    "(cid:316)": "ব্ব",
    "(cid:253)": "ঞ্জ",
    "(cid:361)": "হৃ",
    "(cid:217)": "ক্ষ",
    "(cid:308)": "প্ন",
    "(cid:322)": "ম্ন",
    "(cid:281)": "ন্ত",
    "(cid:317)": "ব্র",
    "(cid:275)": "দ্ধ",
    "(cid:398)": "্র",
    "(cid:366)": "হ্ণ",
    "(cid:304)": "প্ট",
    "(cid:203)": "ৃ",
}

BN_TO_EN = str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789")
EN_TO_BN = str.maketrans("0123456789", "০১২৩৪৫৬৭৮৯")

HEADERS = [
    "ক্রমিক নং",
    "নাম",
    "ভোটার নং",
    "পিতার নাম",
    "মাতার নাম",
    "পেশা",
    "জন্ম তারিখ",
    "জন্ম সাল",
    "আনুমানিক বয়স (২০২৬)",
    "ঠিকানা",
    "পৃষ্ঠা নং",
]


def clean_text(s: str) -> str:
    if not s:
        return ""
    for k, v in CID_MAP.items():
        s = s.replace(k, v)
    s = re.sub(r"\(cid:\d+\)", "", s)
    # dotted circle (◌) ও অদৃশ্য zero-width চিহ্ন সরানো
    s = re.sub(r"[\u25cc\u200b-\u200d\ufeff]", "", s)
    s = re.sub(r"ে([ক-হড়ঢ়য়ৎ])", r"\1ে", s)
    s = re.sub(r"ি([ক-হড়ঢ়য়ৎ])", r"\1ি", s)
    s = re.sub(r"ৈ([ক-হড়ঢ়য়ৎ])", r"\1ৈ", s)
    # নামের মাঝে/শেষে বিচ্ছিন্ন কার (যেমন: " েআলী" -> " আলী")
    s = re.sub(r"\s+([েিৈোৌাীুূৃ])\s*([ক-হড়ঢ়য়ৎ])", r" \2\1", s)
    s = s.replace("Ï", "ে").replace("াা", "া")
    return re.sub(r"\s+", " ", s).strip()


def clean_name(name: str) -> str:
    name = (name or "").strip()
    name = re.sub(r"(?:\s*(?:ভো|ভো|ভা|ভ|া|ত|ল|ি|ে|ো|চূ|র|্)+)*\s*টার\s*$", "", name)
    name = re.sub(
        r"\s*(?:ভোটার|ভোটার|ভাটার|ভো|ভা|া|ত|ল|ি|ে|চূ)(?:\s+(?:ভোটার|ভোটার|ভাটার|া|ত|ল|ি|ে|চূ))*$",
        "",
        name,
    )
    name = name.replace("স্তীমতি", "শ্রীমতি").replace("ত্ররাইয়া", "সুরাইয়া")

    tail_pattern = re.compile(
        r"(?:\s+(?:া|ি|ী|ু|ূ|ৃ|ে|ৈ|ো|ৌ|ং|ঃ|ঁ|ভ|চু|চূ|ত|ল|র|্|[\u25cc]+))+$"
    )
    while True:
        new_name = tail_pattern.sub("", name).strip()
        new_name = re.sub(r"\s*(?:ভো|ভো)?টার\s*$", "", new_name).strip()
        if new_name == name:
            break
        name = new_name

    return re.sub(r"\s+", " ", name).strip()


def clean_mother_name(mother: str) -> str:
    mother = (mother or "").strip()
    mother = re.sub(r"\s+[\u25cc]?\s*[ািীেোৌ]\s+", " ", mother)
    mother = re.sub(r"(?:\s+[\u25cc]?\s*[ািীেোৌ])+$", "", mother)
    return re.sub(r"\s+", " ", mother).strip()


def clean_occupation(occ: str) -> str:
    occ = (occ or "").strip().rstrip(",").strip()
    replacements = {
        "দ্বগৃহিনীী": "গৃহিনী",
        "দ্বগৃহিনী": "গৃহিনী",
        "গকৃহিনী": "গৃহিনী",
        "গৃহিনীী": "গৃহিনী",
        "গৃহীন": "গৃহিনী",
        "গৃহিন": "গৃহিনী",
        "কেবসরকারী চাকুরী": "বেসরকারী চাকুরী",
        "কেবকার": "বেকার",
    }
    for old, new in replacements.items():
        if old in occ:
            occ = occ.replace(old, new)
    if "গৃহিনী" in occ or "গৃহিণী" in occ:
        return "গৃহিনী"
    if "ছান্ধ" in occ or "ছাত্র" in occ:
        return "ছাত্র/ছাত্রী"
    if "গৃহকমে" in occ or "গৃহকর্ম" in occ:
        return "গৃহকর্মী"
    if "স্তমিক" in occ or "শ্রমিক" in occ:
        return "শ্রমিক"
    return occ


def parse_cell_to_row(page_num: int, raw: str, fallback_sl: int) -> list:
    txt = clean_text(raw)

    m_sl = re.search(r"([০-৯]{1,4})\.\s*নাম:", txt) or re.search(r"^([০-৯]{1,4})\.", txt)
    sl = m_sl.group(1) if m_sl else f"{fallback_sl:04d}".translate(EN_TO_BN)

    m_name = re.search(r"নাম:\s*(.*?)(?=ভোটার\s*নং:|ভাটার\s*নং:|ভোটার|ভোটার|নং:|$)", txt)
    name = clean_name(m_name.group(1)) if m_name else ""

    m_vno = re.search(r"নং:\s*([০-৯]+)", txt)
    voter_no = m_vno.group(1).strip() if m_vno else ""

    m_father = re.search(r"পিতা:\s*(.*?)(?=মাতা:|$)", txt)
    father = m_father.group(1).strip() if m_father else ""

    m_mother = re.search(r"মাতা:\s*(.*?)(?=পেশা:|জন্ম|$)", txt)
    mother = clean_mother_name(m_mother.group(1)) if m_mother else ""

    m_occ = re.search(r"পেশা:\s*(.*?)(?=,|জন্ম|$)", txt)
    occ = clean_occupation(m_occ.group(1) if m_occ else "")

    m_dob = re.search(
        r"(?:তারিখ|জন্ম\s*তারিখ)\s*:?\s*([০-৯র0-9]{1,2}\s*/\s*[০-৯র0-9]{1,2}\s*/\s*(?:[০-৯0-9]\s*র?\s*){4})",
        txt,
    ) or re.search(r"([০-৯র0-9]{1,2}\s*/\s*[০-৯র0-9]{1,2}\s*/\s*[০-৯র0-9]{4,6})", txt)

    dob = ""
    if m_dob:
        dob_raw = re.sub(r"[র\s]", "", m_dob.group(1))
        parts = dob_raw.split("/")
        if len(parts) == 3:
            d_en = parts[0].translate(BN_TO_EN)
            m_en = parts[1].translate(BN_TO_EN)
            y_en = parts[2].translate(BN_TO_EN)
            d = d_en.zfill(2).translate(EN_TO_BN) if d_en.isdigit() else parts[0]
            m = m_en.zfill(2).translate(EN_TO_BN) if m_en.isdigit() else parts[1]
            y = y_en.translate(EN_TO_BN)
            dob = f"{d}/{m}/{y}"

    m_addr = re.search(r"ঠিকানা:\s*(.*)$", txt)
    addr = m_addr.group(1).strip().lstrip(",.-= ").strip() if m_addr else ""

    dob_en = dob.translate(BN_TO_EN) if dob else ""
    birth_year = ""
    age_2026 = ""
    if "/" in dob_en:
        y_str = dob_en.split("/")[-1]
        if y_str.isdigit() and len(y_str) == 4:
            yr = int(y_str)
            birth_year = yr
            if 1900 <= yr <= 2010:
                age_2026 = 2026 - yr

    return [sl, name, voter_no, father, mother, occ, dob, birth_year, age_2026, addr, page_num]


def convert_pdf_to_xlsx(
    pdf_path: str,
    out_xlsx: str,
    start_page: Optional[int] = None,
    end_page: Optional[int] = None,
) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Voter List"

    header_fill = PatternFill("solid", fgColor="1B4F72")
    zebra_fill = PatternFill("solid", fgColor="F4F8FB")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    side = Side(style="thin", color="BDC3C7")
    border = Border(left=side, right=side, top=side, bottom=side)

    for c_idx, col in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=c_idx, value=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    row_num = 2
    row_counter = 0

    with pdfplumber.open(pdf_path) as pdf:
        total_pages = len(pdf.pages)
        first_idx = max(2, (start_page - 1) if start_page else 2)
        last_idx = min(total_pages, end_page if end_page else total_pages)

        for p_idx in range(first_idx, last_idx):
            page = pdf.pages[p_idx]
            tables = page.extract_tables() or []
            for table in tables:
                for table_row in table:
                    for cell_txt in table_row:
                        if not cell_txt or not cell_txt.strip():
                            continue
                        row_counter += 1
                        parsed = parse_cell_to_row(p_idx + 1, cell_txt.strip(), row_counter)
                        fill = zebra_fill if row_num % 2 else white_fill
                        for c_idx, val in enumerate(parsed, start=1):
                            c = ws.cell(row=row_num, column=c_idx, value=val)
                            c.fill = fill
                            c.border = border
                        row_num += 1
            page.flush_cache()
            del tables
            if (p_idx + 1) % 15 == 0:
                gc.collect()

    widths = {1: 11, 2: 28, 3: 17, 4: 26, 5: 26, 6: 18, 7: 14, 8: 10, 9: 16, 10: 36, 11: 10}
    for c_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(c_idx)].width = w
    ws.freeze_panes = "A2"
    last_row = max(1, row_num - 1)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{last_row}"

    wb.save(out_xlsx)
    wb.close()
    gc.collect()


@app.get("/")
def health():
    return {"status": "ok"}


@app.post("/convert")
async def convert(
    file: UploadFile = File(...),
    start_page: Optional[int] = Form(default=None),
    end_page: Optional[int] = Form(default=None),
    x_access_key: str = Header(default=""),
):
    if ACCESS_KEYS and x_access_key not in ACCESS_KEYS:
        raise HTTPException(status_code=401, detail="Invalid Access Key")
    if not file.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="Only PDF files allowed")

    persistent_out = os.path.join(tempfile.gettempdir(), f"voter_{os.urandom(6).hex()}.xlsx")

    with tempfile.TemporaryDirectory() as tmp:
        pdf_path = os.path.join(tmp, "input.pdf")
        out_xlsx = os.path.join(tmp, "voter_list.xlsx")
        with open(pdf_path, "wb") as f:
            while True:
                chunk = await file.read(1024 * 1024)
                if not chunk:
                    break
                f.write(chunk)
        convert_pdf_to_xlsx(pdf_path, out_xlsx, start_page=start_page, end_page=end_page)
        os.replace(out_xlsx, persistent_out)

    def cleanup():
        try:
            if os.path.exists(persistent_out):
                os.remove(persistent_out)
        except OSError:
            pass

    return FileResponse(
        persistent_out,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="voter_list_converted.xlsx",
        background=BackgroundTask(cleanup),
    )

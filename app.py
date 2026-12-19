import os
import re
import tempfile
from fastapi import FastAPI, File, Header, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import pdfplumber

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


def clean_text(s: str) -> str:
    if not s:
        return ""
    for k, v in CID_MAP.items():
        s = s.replace(k, v)
    s = re.sub(r"\(cid:\d+\)", "", s)
    s = re.sub(r"ে([ক-হড়ঢ়য়ৎ])", r"\1ে", s)
    s = re.sub(r"ি([ক-হড়ঢ়য়ৎ])", r"\1ি", s)
    s = re.sub(r"ৈ([ক-হড়ঢ়য়ৎ])", r"\1ৈ", s)
    s = s.replace("Ï", "ে").replace("াা", "া")
    return re.sub(r"\s+", " ", s).strip()


def clean_name(name: str) -> str:
    name = re.sub(r"(?:\s*(?:ভো|ভো|ভা|ভ|া|ত|ল|ি|ে|ো|চূ|র|্)+)*\s*টার\s*$", "", name)
    name = re.sub(
        r"\s*(?:ভোটার|ভোটার|ভাটার|ভো|ভা|া|ত|ল|ি|ে|চূ)(?:\s+(?:ভোটার|ভোটার|ভাটার|া|ত|ল|ি|ে|চূ))*$",
        "",
        name,
    )
    name = name.replace("স্তীমতি", "শ্রীমতি").replace("ত্ররাইয়া", "সুরাইয়া")
    name = re.sub(r"\s+(?:া|ভ|চু|ি|ে|ো|ত|ল|র|্)$", "", name)
    name = re.sub(r"\s+", " ", name).strip()
    return re.sub(r"\s*(?:ভো|ভো)?টার\s*$", "", name).strip()


def clean_mother_name(mother: str) -> str:
    mother = (mother or "").strip()
    mother = re.sub(r"\s+া\s+", " ", mother)
    mother = re.sub(r"\s+া$", "", mother)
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


def convert_pdf_to_xlsx(pdf_path: str, out_xlsx: str) -> None:
    all_cells = []
    with pdfplumber.open(pdf_path) as pdf:
        for p_idx in range(2, len(pdf.pages)):
            for t in pdf.pages[p_idx].extract_tables():
                for row in t:
                    for cell in row:
                        if cell and cell.strip():
                            all_cells.append((p_idx + 1, cell.strip()))

    records = []
    for page_num, raw in all_cells:
        txt = clean_text(raw)

        m_sl = re.search(r"([০-৯]{1,4})\.\s*নাম:", txt) or re.search(r"^([০-৯]{1,4})\.", txt)
        sl = m_sl.group(1) if m_sl else ""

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
        birth_year = None
        if "/" in dob_en:
            y_str = dob_en.split("/")[-1]
            if y_str.isdigit() and len(y_str) == 4:
                birth_year = int(y_str)
        age_2026 = (2026 - birth_year) if birth_year and 1900 <= birth_year <= 2010 else ""

        records.append(
            {
                "ক্রমিক নং": sl,
                "নাম": name,
                "ভোটার নং": voter_no,
                "পিতার নাম": father,
                "মাতার নাম": mother,
                "পেশা": occ,
                "জন্ম তারিখ": dob,
                "জন্ম সাল": birth_year if birth_year else "",
                "আনুমানিক বয়স (২০২৬)": age_2026,
                "ঠিকানা": addr,
                "পৃষ্ঠা নং": page_num,
            }
        )

    df = pd.DataFrame(records)
    for i in range(len(df)):
        if not df.at[i, "ক্রমিক নং"]:
            df.at[i, "ক্রমিক নং"] = f"{i + 1:04d}".translate(EN_TO_BN)

    wb = openpyxl.Workbook()
    header_fill = PatternFill("solid", fgColor="1B4F72")
    zebra_fill = PatternFill("solid", fgColor="F4F8FB")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    side = Side(style="thin", color="BDC3C7")
    border = Border(left=side, right=side, top=side, bottom=side)

    ws = wb.active
    ws.title = "Voter List"
    cols = list(df.columns)

    for c_idx, col in enumerate(cols, start=1):
        cell = ws.cell(row=1, column=c_idx, value=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for r_idx, row in enumerate(df.itertuples(index=False), start=2):
        fill = zebra_fill if r_idx % 2 else white_fill
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.fill = fill
            cell.border = border

    widths = {1: 11, 2: 28, 3: 17, 4: 26, 5: 26, 6: 18, 7: 14, 8: 10, 9: 16, 10: 36, 11: 10}
    for c_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(c_idx)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(df) + 1}"

    wb.save(out_xlsx)


@app.post("/convert")
async def convert(file: UploadFile = File(...), x_access_key: str = Header(default="")):
    if ACCESS_KEYS and x_access_key not in ACCESS_KEYS:
        raise HTTPException(status_code=401, detail="Invalid Access Key")
    if not file.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="Only PDF files allowed")

    with tempfile.TemporaryDirectory() as tmp:
        pdf_path = os.path.join(tmp, "input.pdf")
        out_xlsx = os.path.join(tmp, "voter_list.xlsx")
        with open(pdf_path, "wb") as f:
            f.write(await file.read())
        convert_pdf_to_xlsx(pdf_path, out_xlsx)

        persistent_out = os.path.join(tempfile.gettempdir(), f"voter_{os.urandom(6).hex()}.xlsx")
        os.replace(out_xlsx, persistent_out)

    return FileResponse(
        persistent_out,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="voter_list_converted.xlsx",
    )

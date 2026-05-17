"""
Visiting Card OCR Extractor
============================
Reads visiting card images from a folder, extracts Name, Designation,
Phone Number and Email using OCR + regex/heuristics, then:
  - Appends NEW contacts to an existing Excel file (no duplicates)
  - Also exports a fresh CSV

Requirements:
    pip install -r requirements.txt

    Tesseract binary:
        Ubuntu/Debian : sudo apt install tesseract-ocr
        macOS         : brew install tesseract
        Windows       : https://github.com/UB-Mannheim/tesseract/wiki

Usage:
    # Basic — process a folder, write contacts.xlsx + contacts.csv
    python visiting_card_extractor.py ./cards

    # Append into an EXISTING workbook (auto-updates, no duplicates)
    python visiting_card_extractor.py ./cards --existing contacts.xlsx

    # Choose output name and format
    python visiting_card_extractor.py ./cards -o my_contacts --format excel
"""

import os
import re
import cv2
import numpy as np
import pandas as pd
from PIL import Image
import argparse
from datetime import datetime

# ── OCR backend toggle ─────────────────────────────────────────────────────────
USE_EASYOCR = True   # Set False to use pytesseract instead

if USE_EASYOCR:
    import easyocr
    _reader = easyocr.Reader(["en"], gpu=False)
else:
    import pytesseract

# ── Designation keyword list ───────────────────────────────────────────────────
DESIGNATION_KEYWORDS = [
    "ceo", "cto", "cfo", "coo", "cmo", "ciso",
    "founder", "co-founder", "cofounder",
    "director", "managing director", "executive director",
    "president", "vice president", "vp",
    "manager", "senior manager", "general manager",
    "engineer", "software engineer", "senior engineer", "lead engineer",
    "developer", "software developer", "full stack", "backend", "frontend",
    "consultant", "senior consultant",
    "analyst", "business analyst", "data analyst",
    "associate", "senior associate",
    "partner", "head", "chief",
    "officer", "executive",
    "architect", "solution architect",
    "designer", "product designer", "ux designer",
    "scientist", "data scientist",
    "specialist", "coordinator", "administrator",
    "representative", "sales representative",
    "intern", "trainee",
    "professor", "dr", "doctor", "phd",
    "account", "marketing", "operations", "hr", "human resources",
    "chartered accountant", "ca", "advocate", "lawyer",
    "radiologist", "physician", "surgeon",
    "proprietor", "owner",
]

SUPPORTED_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".tif", ".webp"}


# ── Image preprocessing ────────────────────────────────────────────────────────

def preprocess_image(image_path: str) -> np.ndarray:
    img = cv2.imread(image_path)
    if img is None:
        raise FileNotFoundError(f"Cannot read image: {image_path}")

    h, w = img.shape[:2]
    if max(h, w) < 1000:
        scale = 1000 / max(h, w)
        img = cv2.resize(img, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)

    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    gray = cv2.fastNlMeansDenoising(gray, h=10)
    thresh = cv2.adaptiveThreshold(
        gray, 255,
        cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
        cv2.THRESH_BINARY, 31, 15
    )
    return thresh


# ── OCR extraction ─────────────────────────────────────────────────────────────

def extract_text_lines(image_path: str) -> list[str]:
    processed = preprocess_image(image_path)

    if USE_EASYOCR:
        results = _reader.readtext(processed, detail=1, paragraph=False)
        results.sort(key=lambda r: r[0][0][1])
        lines = [r[1].strip() for r in results if r[2] > 0.2 and r[1].strip()]
    else:
        pil_img = Image.fromarray(processed)
        raw = pytesseract.image_to_string(pil_img, config="--psm 6")
        lines = [ln.strip() for ln in raw.splitlines() if ln.strip()]

    return lines


# ── Field parsers ──────────────────────────────────────────────────────────────

PHONE_RE = re.compile(
    r"(?:Tel|Phone|Ph|Mobile|Mob|Cell|Fax|T|M|C|P)?\s*[:\-]?\s*"
    r"(\+?[\d][\d\s\-\.\(\)\/]{7,18}\d)",
    re.IGNORECASE,
)
EMAIL_RE = re.compile(r"[\w.\-+]+@[\w\-]+\.[a-zA-Z]{2,}", re.IGNORECASE)
URL_RE   = re.compile(r"(https?://|www\.)\S+", re.IGNORECASE)


def clean_phone(raw: str) -> str:
    return re.sub(
        r"^(Tel|Phone|Ph|Mobile|Mob|Cell|Fax|T|M|C|P)\s*[:\-]?\s*",
        "", raw, flags=re.IGNORECASE
    ).strip()


def extract_phone(lines: list[str]) -> str:
    for line in lines:
        m = PHONE_RE.search(line)
        if m:
            return clean_phone(m.group(0))
    return ""


def extract_email(lines: list[str]) -> str:
    for line in lines:
        m = EMAIL_RE.search(line)
        if m:
            return m.group(0)
    return ""


def is_likely_noise(line: str) -> bool:
    if EMAIL_RE.search(line):
        return True
    if URL_RE.search(line):
        return True
    if PHONE_RE.search(line):
        return True
    alpha_ratio = sum(c.isalpha() for c in line) / max(len(line), 1)
    return alpha_ratio < 0.4


def score_designation(line: str) -> int:
    lower = line.lower()
    score = 0
    for kw in DESIGNATION_KEYWORDS:
        if kw in lower:
            score += 2
    if len(line) > 60:
        score -= 1
    return score


def is_name_candidate(line: str) -> bool:
    if any(ch.isdigit() for ch in line):
        return False
    words = line.split()
    if not (2 <= len(words) <= 6):
        return False
    titled = sum(1 for w in words if w and w[0].isupper())
    return titled >= len(words) - 1


def extract_name_and_designation(lines: list[str]) -> tuple[str, str]:
    content_lines = [ln for ln in lines if not is_likely_noise(ln)]

    designation = ""
    name = ""
    best_desig_score = 0
    best_desig_idx = -1

    for i, line in enumerate(content_lines):
        s = score_designation(line)
        if s > best_desig_score:
            best_desig_score = s
            best_desig_idx = i
            designation = line

    for i, line in enumerate(content_lines):
        if i == best_desig_idx:
            continue
        if is_name_candidate(line):
            if not name or (best_desig_idx >= 0 and i < best_desig_idx):
                name = line

    if not name:
        for i, line in enumerate(content_lines):
            if i != best_desig_idx and line:
                name = line
                break

    return name.strip(), designation.strip()


# ── Per-card processing ────────────────────────────────────────────────────────

def process_card(image_path: str) -> dict:
    lines = extract_text_lines(image_path)
    name, designation = extract_name_and_designation(lines)
    phone = extract_phone(lines)
    email = extract_email(lines)

    return {
        "File":        os.path.basename(image_path),
        "Name":        name,
        "Designation": designation,
        "Phone":        phone,
        "Email":        email,
        "Date Added":  datetime.now().strftime("%Y-%m-%d %H:%M"),
        "Raw OCR":     " | ".join(lines),
    }


# ── Excel auto-update (append, no duplicates) ──────────────────────────────────

COLUMNS = ["File", "Name", "Designation", "Phone", "Email", "Date Added", "Raw OCR"]


def load_existing_excel(path: str) -> pd.DataFrame:
    """Load an existing contacts workbook into a DataFrame."""
    try:
        df = pd.read_excel(path, sheet_name="Contacts", dtype=str)
        df = df.fillna("")
        # Ensure all expected columns exist
        for col in COLUMNS:
            if col not in df.columns:
                df[col] = ""
        return df[COLUMNS]
    except Exception:
        return pd.DataFrame(columns=COLUMNS)


def merge_records(existing_df: pd.DataFrame, new_records: list[dict]) -> tuple[pd.DataFrame, int]:
    """
    Append new_records into existing_df.
    Deduplication: skip a new record if a row with the same Phone OR
    (same Name AND same Email) already exists.
    Returns (merged_df, count_of_added).
    """
    added = 0
    rows_to_add = []

    for rec in new_records:
        if rec.get("Name") == "ERROR":
            rows_to_add.append(rec)
            added += 1
            continue

        phone = rec.get("Phone", "").strip()
        name  = rec.get("Name",  "").strip().lower()
        email = rec.get("Email", "").strip().lower()

        is_duplicate = False

        # Check phone match
        if phone:
            phone_clean = re.sub(r"[\s\-\(\)\+]", "", phone)
            for _, row in existing_df.iterrows():
                existing_phone = re.sub(r"[\s\-\(\)\+]", "", str(row.get("Phone", "")))
                if existing_phone and existing_phone == phone_clean:
                    is_duplicate = True
                    break

        # Check name + email match
        if not is_duplicate and name and email:
            for _, row in existing_df.iterrows():
                if (str(row.get("Name",  "")).strip().lower() == name and
                        str(row.get("Email", "")).strip().lower() == email):
                    is_duplicate = True
                    break

        if not is_duplicate:
            rows_to_add.append(rec)
            added += 1

    new_df = pd.DataFrame(rows_to_add, columns=COLUMNS) if rows_to_add else pd.DataFrame(columns=COLUMNS)
    merged = pd.concat([existing_df, new_df], ignore_index=True)
    return merged, added


# ── Excel writer ───────────────────────────────────────────────────────────────

def save_to_excel(df: pd.DataFrame, output_path: str):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "Contacts"

    # ── header row
    header_fill = PatternFill("solid", start_color="1F4E79")
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    thin_border = Border(
        bottom=Side(style="thin", color="AAAAAA"),
        right=Side(style="thin", color="DDDDDD"),
    )

    for col_idx, col_name in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    ws.row_dimensions[1].height = 22

    # ── column widths
    col_widths = {"File": 22, "Name": 28, "Designation": 32,
                  "Phone": 20, "Email": 32, "Date Added": 18, "Raw OCR": 60}

    for col_idx, col_name in enumerate(COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = col_widths.get(col_name, 20)

    # ── data rows
    row_font       = Font(name="Arial", size=10)
    alt_fill       = PatternFill("solid", start_color="EBF3FB")
    cell_alignment = Alignment(vertical="center")

    for row_idx, (_, row) in enumerate(df.iterrows(), start=2):
        fill = alt_fill if row_idx % 2 == 0 else None
        for col_idx, col_name in enumerate(COLUMNS, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=str(row.get(col_name, "")))
            cell.font = row_font
            cell.alignment = Alignment(
                vertical="center",
                wrap_text=(col_name == "Raw OCR")
            )
            if fill:
                cell.fill = fill
            cell.border = Border(
                bottom=Side(style="thin", color="DDDDDD"),
                right=Side(style="thin", color="DDDDDD"),
            )
        ws.row_dimensions[row_idx].height = 18

    # ── summary row at the bottom
    summary_row = df.shape[0] + 2
    ws.cell(row=summary_row, column=1, value=f"Total contacts: {df.shape[0]}").font = Font(
        name="Arial", bold=True, italic=True, size=10, color="555555"
    )

    ws.freeze_panes = "A2"
    wb.save(output_path)


def save_to_csv(df: pd.DataFrame, output_path: str):
    df.to_csv(output_path, index=False, encoding="utf-8-sig")


# ── Main ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Extract contact info from visiting card images and save to Excel/CSV."
    )
    parser.add_argument("input_folder",
                        help="Folder containing card images (jpg, png, etc.)")
    parser.add_argument("--output", "-o", default="contacts",
                        help="Output base name (no extension). Default: contacts")
    parser.add_argument("--format", "-f",
                        choices=["excel", "csv", "both"], default="both",
                        help="Output format. Default: both")
    parser.add_argument("--existing", "-e", default=None,
                        help="Path to an EXISTING contacts.xlsx to auto-update "
                             "(new contacts are appended; duplicates are skipped).")
    args = parser.parse_args()

    # ── gather images
    image_files = [
        os.path.join(args.input_folder, f)
        for f in sorted(os.listdir(args.input_folder))
        if os.path.splitext(f)[1].lower() in SUPPORTED_EXTS
    ]

    if not image_files:
        print(f"No supported image files found in '{args.input_folder}'.")
        return

    print(f"Found {len(image_files)} card image(s). Processing...\n")

    # ── process each card
    new_records = []
    for img_path in image_files:
        print(f"  [{image_files.index(img_path)+1}/{len(image_files)}] {os.path.basename(img_path)}")
        try:
            record = process_card(img_path)
            new_records.append(record)
            print(f"    Name        : {record['Name']}")
            print(f"    Designation : {record['Designation']}")
            print(f"    Phone       : {record['Phone']}")
            print(f"    Email       : {record['Email']}")
        except Exception as exc:
            print(f"    ERROR: {exc}")
            new_records.append({
                "File": os.path.basename(img_path),
                "Name": "ERROR", "Designation": "", "Phone": "",
                "Email": "", "Date Added": datetime.now().strftime("%Y-%m-%d %H:%M"),
                "Raw OCR": str(exc),
            })
        print()

    # ── load existing workbook (if provided) and merge
    excel_path = (args.existing or args.output + ".xlsx")
    existing_df = load_existing_excel(excel_path) if args.existing else pd.DataFrame(columns=COLUMNS)

    merged_df, added_count = merge_records(existing_df, new_records)

    skipped = len(new_records) - added_count
    print(f"  → {added_count} new contact(s) added.")
    if skipped:
        print(f"  → {skipped} duplicate(s) skipped.")

    # ── write outputs
    if args.format in ("excel", "both"):
        save_to_excel(merged_df, excel_path)
        print(f"\nExcel saved  → {excel_path}  ({merged_df.shape[0]} total rows)")

    if args.format in ("csv", "both"):
        csv_path = args.output + ".csv"
        save_to_csv(merged_df, csv_path)
        print(f"CSV   saved  → {csv_path}")

    print(f"\nDone!")


if __name__ == "__main__":
    main()

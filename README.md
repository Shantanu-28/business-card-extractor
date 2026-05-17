# 📇 Visiting Card OCR Extractor

A Python tool that reads visiting card images and automatically extracts **Name**, **Designation**, **Phone Number**, and **Email** — then saves everything neatly into an Excel file and/or CSV. No LLMs or paid APIs required.

Built with EasyOCR, OpenCV, and pandas.

---

## ✨ Features

- 📷 Reads JPG, PNG, BMP, TIFF, and WebP card images from a folder
- 🔍 Extracts Name, Designation, Phone, and Email using OCR + smart heuristics
- 📊 **Auto-updates an existing Excel file** — appends new contacts without duplicating existing ones
- 🚫 Duplicate detection by phone number or Name + Email combination
- 📅 Records the date each contact was added
- 📁 Exports to both `.xlsx` (formatted) and `.csv`
- 🔄 Works offline — no internet or API keys needed

---

## 🛠️ Installation

### 1. Clone the repository
```bash
git clone https://github.com/YOUR_USERNAME/visiting-card-extractor.git
cd visiting-card-extractor
```

### 2. Install Python dependencies
```bash
pip install -r requirements.txt
```

### 3. Install Tesseract (only needed if you switch to pytesseract mode)
| OS | Command |
|---|---|
| Ubuntu/Debian | `sudo apt install tesseract-ocr` |
| macOS | `brew install tesseract` |
| Windows | [Download installer](https://github.com/UB-Mannheim/tesseract/wiki) |

> **Note:** By default the tool uses **EasyOCR** which does NOT need a separate Tesseract installation. Tesseract is only required if you set `USE_EASYOCR = False` in the script.

---

## 🚀 Usage

### Basic — process a folder, create new Excel + CSV
```bash
python visiting_card_extractor.py ./cards
```
This creates `contacts.xlsx` and `contacts.csv` in the current directory.

### Auto-update an existing Excel file
```bash
python visiting_card_extractor.py ./new_cards --existing contacts.xlsx
```
New contacts are appended. Duplicates (matched by phone, or name+email) are automatically skipped.

### Choose output name and format
```bash
python visiting_card_extractor.py ./cards --output my_contacts --format excel
```

### All options
```
positional arguments:
  input_folder          Folder containing card images

optional arguments:
  -o, --output          Output base name (default: contacts)
  -f, --format          Output format: excel | csv | both  (default: both)
  -e, --existing        Path to existing .xlsx to auto-update
```

---

## 📂 Project Structure

```
visiting-card-extractor/
├── visiting_card_extractor.py   # Main script
├── requirements.txt             # Python dependencies
├── README.md                   # This file
├── .gitignore                  # Git ignore rules
└── sample_cards/               # (Optional) Put test card images here
```

---

## 📊 Output Format

The Excel file contains the following columns:

| Column | Description |
|---|---|
| File | Source image filename |
| Name | Extracted person name |
| Designation | Job title / role |
| Phone | Phone number |
| Email | Email address |
| Date Added | Timestamp when the card was processed |
| Raw OCR | Full raw text detected from the card (for verification) |

---

## ⚙️ Configuration

At the top of `visiting_card_extractor.py`:

```python
USE_EASYOCR = True   # Set False to use pytesseract instead
```

You can also extend the `DESIGNATION_KEYWORDS` list with domain-specific titles (e.g., `"chartered accountant"`, `"advocate"`, `"radiologist"`).

---

## 🧠 How It Works

1. **Image Preprocessing** — OpenCV upscales, denoises, and applies adaptive thresholding to handle coloured backgrounds and uneven lighting.
2. **OCR** — EasyOCR (or pytesseract) extracts raw text lines from the cleaned image.
3. **Phone Extraction** — Regex patterns handle formats like `+91 98765 43210`, `(044) 2234-5678`, `Tel: 080-12345678`.
4. **Name Extraction** — Heuristics: Title Case, 2–6 words, no digits, no URLs. Prefers lines appearing above the designation.
5. **Designation Extraction** — Scores each line against 50+ designation keywords; highest-scoring line wins.
6. **Deduplication** — Before writing to Excel, checks existing rows for matching phone or name+email.

---

## 🤝 Contributing

Pull requests are welcome! For major changes, please open an issue first to discuss what you'd like to change.

---

## 📄 License

[MIT](LICENSE)

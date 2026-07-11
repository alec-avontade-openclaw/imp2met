# 🦞 Imperial→Metric Converter (imp2met)

**Drop any file. Get metric. One command.**

Built by Avontade People Development Systems  
Version 2.0 | July 2026

---

## What It Does

Converts imperial measurements to metric in **Excel, Word, PDF, and CSV files** — automatically.

| Imperial | → | Metric |
|----------|---|---------|
| lb, oz | → | kg, g |
| gal, qt, fl oz | → | L, mL |
| in, ft, yd, mi | → | cm, m, km |
| °F | → | °C |

Handles compound measurements like "5 ft 10 in" → "1.5 m + 25.4 cm"  
Already-metric values and count units (CT, EA) are left untouched.

---

## Step-by-Step Setup

### 1. Install Python (one time, free)

Go to **https://python.org** → Download → Run installer

**Windows:** ✅ CHECK "Add Python to PATH" during install — this is important!

**Mac:** The installer does everything for you.

**Linux:** Python is usually pre-installed. Open Terminal and type `python3 --version` to check.

### 2. Install the Converter Dependencies

**Windows:** Double-click `install.bat`

**Mac/Linux:** Open Terminal, navigate to this folder, and run:
```bash
bash install.sh
```

That's it. The installer grabs two lightweight libraries and you're ready.

### 3. You're Done — Start Converting

```bash
python3 imp2met.py yourfile.xlsx
```

(Mac/Linux: use `python3` | Windows: use `python`)

---

## Usage — All Commands

### Basic: Just Point at Any File

```bash
python3 imp2met.py invoice.xlsx
python3 imp2met.py document.docx
python3 imp2met.py scan.pdf
python3 imp2met.py data.csv
```

Creates a new file with `_metric` in the name (e.g., `invoice_metric.xlsx`).

### Excel: Target Specific Columns

```bash
python3 imp2met.py workbook.xlsx --cols B,E,F
```

Only columns B, E, and F get converted. Everything else stays.

### Excel: Target One Sheet or All Sheets

```bash
python3 imp2met.py workbook.xlsx --sheet "Invoice"     # One sheet
python3 imp2met.py workbook.xlsx --all-sheets          # Every sheet
```

### PDF: Plain Text Output

```bash
python3 imp2met.py document.pdf --text
```

Outputs a `.txt` file instead of a Word document.

### Name Your Output

```bash
python3 imp2met.py input.xlsx my_output_file.xlsx
```

---

## What the Output Looks Like

### Spreadsheet (XLSX)
- Converted cells appear in **bold blue text**
- All your formatting, colours, and other sheets are preserved
- A new sheet called **"Imp→Met Log"** shows every conversion: what it was, what it became, and where

### Word Document (DOCX)
- Original values appear as ~~**red strikethrough**~~  
- Metric replacements appear right next to them in **blue bold**: [22.7 kg]
- You can see exactly what changed at a glance

### PDF
- Output is a clean Word document with two sections:
  1. **Conversion Table** — every imperial measurement found and its metric equivalent
  2. **Converted Text** — the full document with all measurements in metric

---

## Examples

### Food Service Invoice

**Before (Excel):**
| Item | Pack Size |
|------|-----------|
| Potatoes | 50 lb |
| Basil | 8 oz |
| Milk | 4 gal |

**Command:** `python3 imp2met.py invoice.xlsx --cols B`

**After (Excel):**
| Item | Pack Size |
|------|-----------|
| Potatoes | 22.7 kg |
| Basil | 226.8 g |
| Milk | 15.1 L |

### Recipe Document

**Before (Word):** "Preheat oven to 350°F. Add 2 lb flour, 8 oz butter."

**After (Word):** "Preheat oven to ~~350°F~~ [176.7°C]. Add ~~2 lb~~ [0.9 kg] flour, ~~8 oz~~ [226.8 g] butter."

### Shipping Manifest (PDF)

`python3 imp2met.py shipping_manifest.pdf` → Word document with all weights in kg, dimensions in metres.

---

## Requirements

| Requirement | How to Get |
|-------------|------------|
| Python 3.8+ | https://python.org (free) |
| openpyxl | `pip install openpyxl` (installer handles this) |
| python-docx | `pip install python-docx` (installer handles this) |
| pandas (CSV only) | `pip install pandas` (installer handles this) |
| pdftotext (PDF only) | macOS: `brew install poppler` <br> Ubuntu: `sudo apt install poppler-utils` <br> Windows: https://github.com/oschwartz10612/poppler-windows/releases |

If you don't have `pdftotext`, everything else still works — PDFs just won't process.

---

## Troubleshooting

**"python: command not found"**  
→ Python isn't installed or not in PATH. Reinstall from python.org and check "Add Python to PATH".

**"No module named openpyxl"**  
→ Dependencies weren't installed. Run: `pip install openpyxl python-docx pandas`

**PDF returns "No text extracted"**  
→ The PDF is scanned (image). You need OCR software to extract text first. Or it's a digital PDF with no text layer.

**Gmail blocks the attachment**  
→ Gmail flags `.py` files. Share via Google Drive, Dropbox, or USB instead.

---

## Files in This Package

| File | Purpose |
|------|---------|
| `imp2met.py` | The converter — this is the main program |
| `install.sh` | One-click setup for Mac/Linux |
| `install.bat` | One-click setup for Windows |
| `README.md` | This file — setup + usage + examples |
| `LICENSE.txt` | License information |

---

## Questions?

Contact: Avontade People Development Systems  

---

*"Simple, reliable, everyone knows how to use it."*

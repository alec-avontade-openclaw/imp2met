# 🦞 IMP2MET — Quick Start Guide

**Imperial→Metric Converter v2.0**  
Built by Avontade People Development Systems | July 2026

---

## What This Is

A simple tool that converts imperial measurements to metric — in your spreadsheets, Word documents, PDFs, and text files. Just drop a file and you get the metric version back instantly.

No manual conversion. No calculator. No copy-paste.

---

## 🚀 Setup — 3 Steps ( ~2 Minutes)

### Step 1: Install Python

You only need Python 3.8 or newer. If you already have it, skip ahead.

→ Download from **https://python.org**  
→ Run the installer  

**Windows users:** During installation, **CHECK** the box that says **"Add Python to PATH"** — this is important!

**Mac users:** The installer handles everything automatically.

**Linux users:** Python is usually pre-installed. Open a Terminal and type `python3 --version` to confirm.

### Step 2: Run the Installer

**Windows:** Double-click `install.bat`

**Mac / Linux:** Open Terminal, go to this folder, and run:
```bash
bash install.sh
```

This installs a few lightweight packages. Takes about 30 seconds.

### Step 3: Start the App

**Windows:** Double-click `start.bat`

**Mac / Linux:**
```bash
bash start.sh
```

Your browser opens automatically. You'll see:

```
  🦞  IMP2MET — Imperial→Metric Converter
  ========================================

  → Drop any file. Get metric. One click.
```

---

## 📁 Using the Web App (Recommended)

### Just Drag & Drop

1. Open the app in your browser (`http://localhost:8090` or whatever port it shows)
2. Drop any file onto the page — or click to browse
3. See all conversions in a table so you can verify
4. Click **Download** to get your converted file

That's it.

### Built-In Demos

Click the demo buttons to try it right away:

| Demo | File Type | What It Converts |
|------|-----------|-----------------|
| 📊 **Invoice** | Spreadsheet | `50 lb` → `22.7 kg`, `8 oz` → `226.8 g`, `4 gal` → `15.1 L` |
| 📝 **Recipe** | Word Doc | `350°F` → `176.7°C`, `2 lb flour` → `0.91 kg` |
| 📦 **Shipping** | CSV | `350 lb` → `158.8 kg`, `3 ft` → `0.91 m` |

### Supported File Types

| You Drop | You Get |
|----------|---------|
| **Excel (.xlsx)** | Converted cells in blue + audit log sheet |
| **Word (.docx)** | Originals struck through in red + metric in blue |
| **CSV** | Formatted Excel file with conversions |
| **PDF** | Word document with conversion table + full text |
| **Plain text (.txt)** | Converted text with conversion summary |

---

## ⌨️ Command Line (Optional)

If you prefer the terminal:

```bash
# Basic conversion
python3 imp2met.py your_file.xlsx

# Target specific columns
python3 imp2met.py invoice.xlsx --cols B,E,F

# Convert one sheet
python3 imp2met.py workbook.xlsx --sheet "Invoice"

# Name your output file
python3 imp2met.py input.xlsx my_output.xlsx
```

On Windows, use `python` instead of `python3`.

---

## 📊 What the Output Looks Like

### Excel
- Converted cells appear in **blue, bold text**
- A new sheet called **"Imp→Met Log"** lists every conversion: what it was, what it became, and where
- All your original formatting, colours, and other sheets are preserved

### Word Documents
- Original imperial values: ~~**50 lb**~~ (red strikethrough)
- Metric replacements: **[22.7 kg]** (blue, bold, right next to it)
- You can see exactly what changed at a glance

### PDF
- Output is a clean Word document containing:
  1. **Conversion Table** — every imperial measurement found and its metric equivalent
  2. **Converted Text** — the full document with all measurements in metric

---

## 🔧 What It Converts

| Imperial | → | Metric |
|----------|---|---------|
| lb, lbs (pounds) | → | kg (kilograms) |
| oz (ounces) | → | g (grams) |
| gal (gallons) | → | L (litres) |
| qt (quarts) | → | L (litres) |
| fl oz (fluid ounces) | → | mL (millilitres) |
| in, inch, inches | → | cm (centimetres) |
| ft, feet | → | m (metres) |
| yd, yds (yards) | → | m (metres) |
| mi, miles | → | km (kilometres) |
| °F (Fahrenheit) | → | °C (Celsius) |

**Compound measurements:** `5 ft 10 in` → `1.5 m + 25.4 cm`  
`2 lb 8 oz` → `0.9 kg + 226.8 g`

**Already-metric values** (kg, g, L, mL, cm, m, km, °C) are left untouched — so you can safely run the tool on the same file multiple times.

---

## ❓ Troubleshooting

**"python: command not found"**  
→ Python isn't installed or added to PATH. Reinstall from python.org and check "Add Python to PATH".

**"No module named openpyxl" / "No module named flask"**  
→ Dependencies weren't installed. Run:
```bash
pip install flask openpyxl python-docx pandas
```

**Browser doesn't open automatically**  
→ Look at the Terminal/Command Prompt window — it shows the address. Copy `http://localhost:8090` (or whatever port is shown) and paste it into your browser.

**"Port already in use"**  
→ The app automatically finds the next available port. Check the Terminal window for the correct address.

**PDF returns no text**  
→ The PDF is scanned (image-only). You'll need OCR software to extract text first. Or it's a digital PDF with no text layer — try a different PDF.

**Converting a previously-converted file**  
→ Safe! Already-metric values are skipped, so nothing gets double-converted.

---

## 📦 Files in This Package

| File | Purpose |
|------|---------|
| `start.sh` / `start.bat` | **Double-click to launch the web app** |
| `install.sh` / `install.bat` | One-time setup — installs dependencies |
| `imp2met.py` | Command-line converter (optional, for advanced use) |
| `webapp/` | The web interface (runs locally in your browser) |
| `QUICKSTART.md` | This guide |
| `imp2met_User_Guide.md` | Detailed user manual |
| `README.md` | Product overview + examples |

---

## 🔒 Privacy

Everything runs **on your computer only**. No files are uploaded to the internet. No data leaves your machine. The web interface runs on `localhost` — it's only accessible from your own computer.

---

## 📧 Questions?

Contact: Avontade People Development Systems  

---

*"Simple, reliable, everyone knows how to use it."*  
— Toyota Philosophy

# imperial→Metric Converter — User Guide

**Version 2.0 | July 2026**  
**Built by Avontade People Development Systems**

---

## What It Does

Drop any document containing imperial measurements — and it instantly produces a metric version. No manual conversion, no calculator, no copy-paste.

It handles:

| Imperial | → | Metric |
|----------|---|--------|
| Pounds (lb) | → | Kilograms (kg) |
| Ounces (oz) | → | Grams (g) |
| Gallons (gal) | → | Litres (L) |
| Quarts (qt) | → | Litres (L) |
| Fluid ounces (fl oz) | → | Millilitres (mL) |
| Inches (in) | → | Centimetres (cm) |
| Feet (ft) | → | Metres (m) |
| Yards (yd) | → | Metres (m) |
| Miles (mi) | → | Kilometres (km) |
| Fahrenheit (°F) | → | Celsius (°C) |

Compound measurements too: "5 ft 10 in" → "1.5 m + 25.4 cm"

Already-metric values (kg, g, L, mL, cm, m, km, °C) and count units (CT, EA, cases) are left untouched.

---

## Supported File Types

| File Type | What You Get |
|-----------|--------------|
| **Excel (.xlsx)** | Converted cells highlighted in blue + a "Imp→Met Log" sheet showing every change |
| **Word (.docx)** | Original imperial values in red strikethrough, metric replacements in blue next to them |
| **PDF** | A clean Word document with a conversion table and the full converted text |
| **CSV** | Converted and saved as a formatted Excel file |

---

## How to Use It

### Basic — Just Point at a File

```bash
python3 imp2met.py filename.xlsx
```

That's it. It creates a new file with `_metric` added to the name (e.g., `filename_metric.xlsx`).

### Word Documents

```bash
python3 imp2met.py invoice.docx
```

Opens the document, finds all imperial measurements, strikes through the originals in red, and inserts the metric value right next to it in blue. You can see exactly what changed.

### PDF Documents

```bash
python3 imp2met.py document.pdf
```

Extracts all readable text from the PDF, converts measurements, and outputs a clean Word document with:
- A conversion summary table (what was found and what it became)
- The full converted text below it

For scanned/image-based PDFs, you'll need OCR first (the tool will let you know if no text was found).

### Spreadsheets — Target Specific Columns

If your spreadsheet has imperial measurements in only certain columns:

```bash
python3 imp2met.py invoice.xlsx --cols E,F,G
```

Only columns E, F, and G will be converted. Everything else stays as-is.

### Spreadsheets — Target a Specific Sheet

```bash
python3 imp2met.py workbook.xlsx --sheet "Produce"
```

### Convert Every Sheet in a Workbook

```bash
python3 imp2met.py workbook.xlsx --all-sheets
```

### Name Your Output File

```bash
python3 imp2met.py input.xlsx my_converted_file.xlsx
```

---

## What the Output Looks Like

### Excel Output
- Converted cells appear in **blue text**
- A new sheet called **"Imp→Met Log"** lists every conversion: what the original was, what it became, and where
- All formatting, columns, and other sheets are preserved

### Word Output
- Original imperial values: ~~**8 OZ**~~ (red strikethrough)
- Metric replacement: **[226.8 g]** (blue, bold)
- The rest of the document is untouched

### PDF Output
- A Word document with two main sections:
  1. **Conversions Found** — a table showing every change
  2. **Converted Document** — the full text with all measurements in metric

---

## Examples

### Example 1: Food Service Invoice

**Input (Excel):**
| Item | Pack Size |
|------|-----------|
| Potatoes | 50 lb |
| Basil | 8 oz |
| Milk | 4 gal |

**Command:**
```bash
python3 imp2met.py invoice.xlsx --cols B
```

**Output (Excel):**
| Item | Pack Size |
|------|-----------|
| Potatoes | 22.7 kg |
| Basil | 226.8 g |
| Milk | 15.1 L |

Plus the Imp→Met Log sheet shows every conversion.

### Example 2: Recipe Card (Word)

**Input (DOCX):**
> Preheat oven to 350°F. Combine 2 lb flour, 8 oz butter, and 1 qt milk.

**Output (DOCX):**
> Preheat oven to ~~350°F~~ **[176.7°C]**. Combine ~~2 lb~~ **[0.9 kg]** flour, ~~8 oz~~ **[226.8 g]** butter, and ~~1 qt~~ **[0.9 L]** milk.

### Example 3: Shipping Manifest (PDF)

**Command:**
```bash
python3 imp2met.py shipping.pdf
```

**Output:** A Word document with all weights and dimensions converted — 50 lb → 22.7 kg, 3 ft → 0.9 m, etc.

---

## Setup

The tool requires Python 3 and two libraries:

```bash
# Install once
pip3 install openpyxl python-docx --break-system-packages
```

For PDF support, `pdftotext` is needed (usually pre-installed on Linux and Mac; on Windows, install Poppler).

For CSV support:
```bash
pip3 install pandas --break-system-packages
```

---

## What It Won't Do

- **Scanned/image PDFs** — if the PDF is a photo of a document (not selectable text), you'll need OCR software first
- **Fahrenheit in words** — "three hundred and fifty degrees Fahrenheit" won't be caught. Use "350°F" or "350 deg F" format.
- **Already-metric values** — these are preserved as-is, so you can safely run the tool on the same file multiple times

---

## Questions?

Contact: Avontade People Development Systems  
Tool maintained by Alec 🦞  
Document version: 1.0 | July 2026

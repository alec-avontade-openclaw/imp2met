#!/usr/bin/env python3
"""
Imperial→Metric Converter (v2.0)
===================================
Supported formats: XLSX, CSV, DOCX, PDF

Usage:
  python3 imp2met.py input.xlsx                           # spreadsheets: metric values + log
  python3 imp2met.py input.xlsx --cols B,E,F               # target specific columns
  python3 imp2met.py input.docx                            # Word doc: metric replacements tracked
  python3 imp2met.py input.pdf                             # PDF: extracted text output as DOCX
  python3 imp2met.py input.pdf --text                      # PDF: plain text output

What it does:
  - Scans for imperial measurements (lb, oz, gal, qt, fl oz, in, ft, yd, mi, °F)
  - Converts to metric equivalents (kg, g, L, mL, cm, m, km, °C)
  - XLSX/CSV: blue highlighted cells + conversion log sheet
  - DOCX: red strike-through originals + blue replacements
  - PDF: extracts text, converts, outputs clean DOCX with conversion table
  - Handles: "50 lb", "4.5 LB", "8 oz", "2 GAL", "5 ft 10 in", "3 lb 8 oz", "350°F"

Toyota Philosophy: Simple, reliable, everyone knows how to use it.
"""

import re, sys, os, argparse
from pathlib import Path
from decimal import Decimal, getcontext, ROUND_HALF_UP

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter, column_index_from_string
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False
    print("⚠️  openpyxl not installed. Install with: uv pip install openpyxl")

try:
    import pandas as pd
    HAS_PANDAS = True
except ImportError:
    HAS_PANDAS = False

# ── Conversion Tables ──────────────────────────────────────────

# Primary conversions (single unit → metric)
SINGLE_UNIT = {
    # Weight
    'lb':  ('kg',   Decimal('0.453592')),
    'lbs': ('kg',   Decimal('0.453592')),
    'oz':  ('g',    Decimal('28.3495')),
    # Volume
    'gal': ('L',    Decimal('3.78541')),
    'gals':('L',    Decimal('3.78541')),
    'qt':  ('L',    Decimal('0.946353')),
    'qts': ('L',    Decimal('0.946353')),
    'fl oz':('mL',  Decimal('29.5735')),
    # Length
    'in':  ('cm',   Decimal('2.54')),
    'inch':('cm',   Decimal('2.54')),
    'inches':('cm',Decimal('2.54')),
    'ft':  ('m',    Decimal('0.3048')),
    'feet':('m',    Decimal('0.3048')),
    'yd':  ('m',    Decimal('0.9144')),
    'yds': ('m',    Decimal('0.9144')),
    'mile':('km',   Decimal('1.60934')),
    'miles':('km',  Decimal('1.60934')),
}

# Pattern to match a number + unit: "50 lb", "4.5 LB", "8oz"
MEASURE_PAT = re.compile(
    r'(?P<num>\d+(?:\.\d+)?)\s*(?P<unit>lb|lbs|oz|gal|gals|qt|qts|fl\s*oz|in|inch|inches|ft|feet|yd|yds|mile|miles)\b',
    re.IGNORECASE
)

# Pattern for compound measurements: "5 ft 10 in", "3 lb 8 oz"
COMPOUND_PAT = re.compile(
    r'(?P<num1>\d+(?:\.\d+)?)\s*(?P<unit1>lb|lbs|oz|gal|gals|qt|qts|ft|feet|yd|yds)\s+'
    r'(?P<num2>\d+(?:\.\d+)?)\s*(?P<unit2>oz|in|inch|inches)',
    re.IGNORECASE
)

# Already-metric units (skip these)
METRIC_UNITS = re.compile(
    r'\b(kg|g|grams?|L|litres?|liters?|mL|ml|cm|m|metres?|meters?|km|°C|celsius)\b',
    re.IGNORECASE
)

# Temperature: °F → °C (handles 350F, 350°F, 350 deg F)
TEMP_PAT = re.compile(
    r'(?P<num>\d+(?:\.\d+)?)\s*(?:°|deg\s*)?\s*[Ff]\b',
    re.IGNORECASE
)

# Count/unitless (skip)
COUNT_UNITS = re.compile(
    r'\b(CT|cts?|EA|ea\.?|each|PK|pk|BX|bx|CS|cs|case|cases|pcs|pieces?)\b',
    re.IGNORECASE
)

def convert_value(val, precision=1):
    """Convert a single measurement string (e.g. '50 lb' → '22.7 kg')"""
    original = str(val).strip()
    if not original:
        return original, None
    
    # Skip if already metric or count unit
    if METRIC_UNITS.search(original) and not MEASURE_PAT.search(original):
        return original, None
    if COUNT_UNITS.search(original):
        return original, None
    
    converted = original
    notes = []
    
    # Temperature: °F → °C
    temp_match = TEMP_PAT.search(converted)
    if temp_match:
        f_val = Decimal(temp_match.group('num'))
        c_val = (f_val - Decimal('32')) * Decimal('5') / Decimal('9')
        c_val = c_val.quantize(Decimal('0.1'), rounding=ROUND_HALF_UP)
        c_str = str(c_val).rstrip('0').rstrip('.') if '.' in str(c_val) else str(c_val)
        replacement = f"{c_str}°C"
        notes.append(f"[{temp_match.group(0).strip()} → {replacement}]")
        start, end = temp_match.span()
        converted = converted[:start] + replacement + converted[end:]
    
    # Also check original for measurements after temp conversion
    # (so we catch both temp and regular measurements in same string)
    
    # Try compound first: "5 ft 10 in" → "1.52 m + 25.4 cm"
    compound = COMPOUND_PAT.search(original)
    if compound:
        n1 = Decimal(compound.group('num1'))
        u1 = compound.group('unit1').lower()
        n2 = Decimal(compound.group('num2'))
        u2 = compound.group('unit2').lower()
        
        if u1 in SINGLE_UNIT and u2 in SINGLE_UNIT:
            m1_val = n1 * SINGLE_UNIT[u1][1]
            m2_val = n2 * SINGLE_UNIT[u2][1]
            m1_unit = SINGLE_UNIT[u1][0]
            m2_unit = SINGLE_UNIT[u2][0]
            
            # If both convert to same metric unit, add them
            if m1_unit == m2_unit:
                total = m1_val + m2_val
                total = total.quantize(Decimal('0.1'), rounding=ROUND_HALF_UP)
                new_val = f"{total} {m1_unit}"
            else:
                m1_str = m1_val.quantize(Decimal('0.1'), rounding=ROUND_HALF_UP)
                m2_str = m2_val.quantize(Decimal('0.1'), rounding=ROUND_HALF_UP)
                new_val = f"{m1_str} {m1_unit} + {m2_str} {m2_unit}"
            
            converted = new_val
            notes.append(f"[Original: {original}]")
            return converted, '; '.join(notes)
    
    # Single unit conversion
    matches = list(MEASURE_PAT.finditer(original))
    if not matches:
        if notes:
            return converted, '; '.join(notes)
        return original, None
    
    for match in reversed(matches):  # reverse to preserve string positions
        num = Decimal(match.group('num'))
        unit = match.group('unit').lower()
        
        if unit in SINGLE_UNIT:
            metric_unit, factor = SINGLE_UNIT[unit]
            result = num * factor
            result = result.quantize(Decimal('0.1') if result >= 10 else Decimal('0.01'), rounding=ROUND_HALF_UP)
            
            # Format: remove trailing .0
            result_str = str(result)
            if '.' in result_str:
                result_str = result_str.rstrip('0').rstrip('.')
            
            replacement = f"{result_str} {metric_unit}"
            notes.append(f"[{match.group(0).strip()} → {replacement}]")
            
            start, end = match.span()
            converted = converted[:start] + replacement + converted[end:]
    
    if notes:
        return converted, '; '.join(notes)
    return original, None


def process_cell(cell, conversions_log):
    """Convert a single openpyxl cell in-place, log the conversion."""
    val = cell.value
    if not val or not isinstance(val, str):
        return
    
    new_val, note = convert_value(val)
    if note and new_val != val:
        cell.value = new_val
        conversions_log.append({
            'sheet': cell.parent.title,
            'cell': cell.coordinate,
            'original': val,
            'converted': new_val,
        })
        # Blue font to mark converted cells
        cell.font = Font(name='Arial', size=10, color='2E75B6')


def process_dataframe(df, conversions_log):
    """Convert all cells in a pandas DataFrame."""
    for col in df.columns:
        for idx in df.index:
            val = df.at[idx, col]
            if pd.isna(val):
                continue
            new_val, note = convert_value(str(val))
            if note and new_val != str(val):
                df.at[idx, col] = new_val
                conversions_log.append({
                    'column': str(col),
                    'row': idx,
                    'original': str(val),
                    'converted': new_val,
                })
    return df


def add_conversion_log(ws, log, start_row):
    """Append a conversion log to a worksheet."""
    ws.cell(row=start_row, column=1, value="CONVERSION LOG").font = Font(name='Arial', size=12, bold=True)
    start_row += 1
    
    headers = ["Sheet/Column","Cell/Row","Original","Converted"]
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=col, value=h)
        c.font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
        c.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    start_row += 1
    
    for entry in log:
        ws.cell(row=start_row, column=1, value=entry.get('sheet', entry.get('column', '')))
        ws.cell(row=start_row, column=2, value=entry.get('cell', str(entry.get('row', ''))))
        ws.cell(row=start_row, column=3, value=entry['original'])
        ws.cell(row=start_row, column=4, value=entry['converted']).font = Font(name='Arial', size=10, color='2E75B6')
        start_row += 1
    
    return start_row


def process_xlsx(input_path, output_path, target_cols=None, target_sheets=None, all_sheets=False):
    """Process an xlsx file, converting imperial to metric throughout."""
    wb = openpyxl.load_workbook(input_path)
    conversions_log = []
    
    sheets_to_process = target_sheets or (wb.sheetnames if all_sheets else [wb.active.title])
    
    for sheet_name in sheets_to_process:
        if sheet_name not in wb.sheetnames:
            print(f"⚠️  Sheet '{sheet_name}' not found, skipping")
            continue
        ws = wb[sheet_name]
        
        # Determine columns to scan
        if target_cols:
            col_letters = [c.strip().upper() for c in target_cols.split(',')]
            col_indices = [column_index_from_string(c) for c in col_letters]
            cells_to_check = []
            for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
                for cell in row:
                    if cell.column in col_indices:
                        cells_to_check.append(cell)
        else:
            cells_to_check = [cell for row in ws.iter_rows(min_row=1, max_row=ws.max_row) for cell in row]
        
        for cell in cells_to_check:
            process_cell(cell, conversions_log)
    
    # Add conversion log as a new sheet
    if conversions_log:
        log_ws = wb.create_sheet("Imp→Met Log")
        add_conversion_log(log_ws, conversions_log, 1)
        # Adjust column widths
        log_ws.column_dimensions['A'].width = 20
        log_ws.column_dimensions['B'].width = 15
        log_ws.column_dimensions['C'].width = 30
        log_ws.column_dimensions['D'].width = 30
    
    wb.save(output_path)
    return len(conversions_log)


def process_csv(input_path, output_path):
    """Process CSV — convert then output as xlsx for proper formatting."""
    df = pd.read_csv(input_path)
    conversions_log = []
    df = process_dataframe(df, conversions_log)
    
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    
    # Write headers
    for col, header in enumerate(df.columns, 1):
        ws.cell(row=1, column=col, value=header).font = Font(name='Arial', size=10, bold=True)
    
    # Write data
    for ri, (_, row) in enumerate(df.iterrows(), 2):
        for ci, val in enumerate(row, 1):
            cell = ws.cell(row=ri, column=ci, value=val if not pd.isna(val) else None)
            cell.font = Font(name='Arial', size=10)
    
    if conversions_log:
        log_ws = wb.create_sheet("Imp→Met Log")
        add_conversion_log(log_ws, conversions_log, 1)
    
    wb.save(output_path)
    return len(conversions_log)


# ── DOCX Processing ───────────────────────────────────────────

def process_docx(input_path, output_path):
    """Process Word doc: strike-through originals, insert metric in blue."""
    from docx import Document
    from docx.shared import Pt, RGBColor
    from docx.oxml.ns import qn
    
    doc = Document(input_path)
    conversions_log = []
    
    def process_paragraph(para):
        """Replace imperial measurements in paragraph runs."""
        full_text = para.text
        if not full_text.strip():
            return False
        
        # Check if any measurement exists
        has_measure = False
        if MEASURE_PAT.search(full_text) or TEMP_PAT.search(full_text):
            has_measure = True
        if not has_measure:
            return False
        
        converted = False
        for run in para.runs:
            text = run.text
            if not text.strip():
                continue
            
            new_text, note = convert_value(text)
            if note and new_text != text:
                # Store original styling
                original_font = run.font
                
                # Strike through the original
                run.font.strike = True
                run.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)  # Red
                run.font.size = Pt(9)
                
                # Add metric replacement after in blue
                from docx.oxml import OxmlElement
                run_elem = run._element
                
                # Create new run with metric value
                new_run_elem = OxmlElement('w:r')
                rpr = OxmlElement('w:rPr')
                
                # Color: blue
                color = OxmlElement('w:color')
                color.set(qn('w:val'), '2E75B6')
                rpr.append(color)
                
                # Bold
                b = OxmlElement('w:b')
                rpr.append(b)
                
                new_run_elem.append(rpr)
                
                t = OxmlElement('w:t')
                t.set(qn('xml:space'), 'preserve')
                t.text = f" [{new_text}]"
                new_run_elem.append(t)
                
                # Insert after current run
                parent = run_elem.getparent()
                idx = list(parent).index(run_elem)
                parent.insert(idx + 1, new_run_elem)
                
                conversions_log.append({
                    'element': 'paragraph',
                    'text_preview': text[:60],
                    'original': text,
                    'converted': new_text,
                })
                converted = True
        
        return converted
    
    # Process all paragraphs
    for para in doc.paragraphs:
        process_paragraph(para)
    
    # Process tables too
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    process_paragraph(para)
    
    doc.save(output_path)
    return len(conversions_log)


# ── PDF Processing ────────────────────────────────────────────

def process_pdf(input_path, output_path, text_only=False):
    """Process PDF: extract text, convert measurements, output DOCX."""
    import subprocess, tempfile
    
    # Extract text with pdftotext (preserves layout)
    result = subprocess.run(
        ['pdftotext', '-layout', input_path, '-'],
        capture_output=True, text=True, timeout=30
    )
    
    if result.returncode != 0:
        # Try without layout flag
        result = subprocess.run(
            ['pdftotext', input_path, '-'],
            capture_output=True, text=True, timeout=30
        )
    
    text = result.stdout
    if not text.strip():
        print("⚠️  No text extracted from PDF — it may be a scanned document (OCR needed)")
        return 0
    
    # Process line by line
    lines = text.split('\n')
    converted_lines = []
    conversions_log = []
    
    for line_num, line in enumerate(lines, 1):
        new_line, note = convert_value(line)
        if note:
            converted_lines.append(new_line)
            conversions_log.append({
                'line': line_num,
                'original': line.strip()[:80],
                'converted': new_line.strip()[:80],
            })
        else:
            converted_lines.append(line)
    
    converted_text = '\n'.join(converted_lines)
    
    if text_only:
        # Plain text output
        with open(output_path, 'w') as f:
            f.write(converted_text)
        return len(conversions_log)
    
    # Output as DOCX with before/after table
    output_path = output_path.replace('.pdf', '_metric.docx').replace('.txt', '_metric.docx')
    if not output_path.endswith('.docx'):
        output_path += '_metric.docx'
    
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    
    doc = Document()
    
    # Title
    title = doc.add_heading('Imperial → Metric Conversion', level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    doc.add_paragraph(f'Source: {Path(input_path).name}').alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Conversion summary table
    doc.add_heading('Conversions Found', level=2)
    
    if conversions_log:
        table = doc.add_table(rows=1, cols=4, style='Table Grid')
        table.autofit = True
        
        # Header
        hdr = table.rows[0]
        for i, text in enumerate(['Line #', 'Original (Imperial)', 'Converted (Metric)', 'Context']):
            cell = hdr.cells[i]
            cell.text = text
            for para in cell.paragraphs:
                for run in para.runs:
                    run.bold = True
                    run.font.size = Pt(9)
        
        for entry in conversions_log:
            row = table.add_row()
            row.cells[0].text = str(entry.get('line', ''))
            row.cells[1].text = entry['original'][:100]
            row.cells[2].text = entry['converted'][:100]
            row.cells[3].text = ''
            
            # Style
            for para in row.cells[1].paragraphs:
                for run in para.runs:
                    run.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
                    run.font.strike = True
                    run.font.size = Pt(8)
            for para in row.cells[2].paragraphs:
                for run in para.runs:
                    run.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
                    run.font.bold = True
                    run.font.size = Pt(8)
    else:
        doc.add_paragraph('No imperial measurements found in this document.')
    
    # Full converted text
    doc.add_heading('Converted Document', level=2)
    for line in converted_lines:
        doc.add_paragraph(line).style.font.size = Pt(9)
    
    doc.save(output_path)
    return len(conversions_log)


def main():
    parser = argparse.ArgumentParser(
        description='🦞 Imperial→Metric Spreadsheet Converter',
        epilog='Example: python3 imp2met.py invoice.xlsx output.xlsx --cols E,F,G'
    )
    parser.add_argument('input', help='Input file (.xlsx, .xlsm, .csv, .docx, .pdf)')
    parser.add_argument('output', nargs='?', help='Output file (default: input_metric.xlsx/.docx)')
    parser.add_argument('--cols', help='Columns to convert (e.g. "B,E,F,H") — XLSX/CSV only')
    parser.add_argument('--sheet', help='Sheet name to process (default: active sheet) — XLSX only')
    parser.add_argument('--all-sheets', action='store_true', help='Process ALL sheets — XLSX only')
    parser.add_argument('--text', action='store_true', help='Output as plain text — PDF only')
    
    args = parser.parse_args()
    
    input_path = Path(args.input)
    if not input_path.exists():
        print(f"❌ File not found: {args.input}")
        sys.exit(1)
    
    if not args.output:
        suffix = input_path.suffix
        output_path = str(input_path).replace(suffix, f'_metric.xlsx')
    else:
        output_path = args.output
    
    ext = input_path.suffix.lower()
    
    print(f"🦞 Imperial→Metric Converter")
    print(f"   Input:  {args.input}")
    print(f"   Output: {output_path}")
    
    if ext in ('.xlsx', '.xlsm'):
        if not HAS_OPENPYXL:
            print("❌ openpyxl required. Install: pip3 install openpyxl --break-system-packages")
            sys.exit(1)
        
        target_sheets = [args.sheet] if args.sheet else None
        count = process_xlsx(
            str(input_path), output_path,
            target_cols=args.cols,
            target_sheets=target_sheets,
            all_sheets=args.all_sheets
        )
        
    elif ext == '.csv':
        if not HAS_PANDAS:
            print("❌ pandas required for CSV. Install: pip3 install pandas --break-system-packages")
            sys.exit(1)
        count = process_csv(str(input_path), output_path)
        
    elif ext == '.docx':
        if not args.output:
            suffix = input_path.suffix
            output_path = str(input_path).replace(suffix, '_metric.docx')
        count = process_docx(str(input_path), output_path)
        print(f"   📝 Originals in red strikethrough + metric replacements in blue")
        
    elif ext == '.pdf':
        if not args.output:
            if args.text:
                output_path = str(input_path).replace('.pdf', '_metric.txt')
            else:
                output_path = str(input_path).replace('.pdf', '_metric.docx')
        count = process_pdf(str(input_path), output_path, text_only=args.text)
        
    else:
        print(f"❌ Unsupported format: {ext}")
        print(f"   Supported: .xlsx, .xlsm, .csv, .docx, .pdf")
        sys.exit(1)
    
    print(f"   ✅ {count} measurements converted")
    print(f"   📋 Conversion log in 'Imp→Met Log' sheet")
    print(f"   🔵 Converted cells shown in blue")


if __name__ == '__main__':
    main()

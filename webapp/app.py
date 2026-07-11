#!/usr/bin/env python3
"""
IMP2MET Web Wrapper — Drop any file. Get metric. One click.
===========================================================
Flask app wrapping the Imperial→Metric Converter engine.
Drag & drop upload → instant conversion → download + preview.

Usage:
  python3 app.py
  Then open http://localhost:8090
"""

import os, re, sys, tempfile, shutil, io
from pathlib import Path
from datetime import datetime, timezone
from decimal import Decimal, getcontext, ROUND_HALF_UP
from flask import Flask, request, render_template_string, send_file, jsonify, url_for
from werkzeug.utils import secure_filename

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from docx import Document as DocxDocument
from docx.shared import Pt, RGBColor

# ── App Setup ──────────────────────────────────────────────────

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 32 * 1024 * 1024  # 32MB max
UPLOAD_FOLDER = Path(tempfile.gettempdir()) / 'imp2met_web'
UPLOAD_FOLDER.mkdir(exist_ok=True)

# ── Conversion Engine (from imp2met.py) ────────────────────────

SINGLE_UNIT = {
    'lb':  ('kg',   Decimal('0.453592')),
    'lbs': ('kg',   Decimal('0.453592')),
    'oz':  ('g',    Decimal('28.3495')),
    'gal': ('L',    Decimal('3.78541')),
    'gals':('L',    Decimal('3.78541')),
    'qt':  ('L',    Decimal('0.946353')),
    'qts': ('L',    Decimal('0.946353')),
    'fl oz':('mL',  Decimal('29.5735')),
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

MEASURE_PAT = re.compile(
    r'(?P<num>\d+(?:\.\d+)?)\s*(?P<unit>lb|lbs|oz|gal|gals|qt|qts|fl\s*oz|in|inch|inches|ft|feet|yd|yds|mile|miles)\b',
    re.IGNORECASE
)

COMPOUND_PAT = re.compile(
    r'(?P<num1>\d+(?:\.\d+)?)\s*(?P<unit1>lb|lbs|oz|gal|gals|qt|qts|ft|feet|yd|yds)\s+'
    r'(?P<num2>\d+(?:\.\d+)?)\s*(?P<unit2>oz|in|inch|inches)',
    re.IGNORECASE
)

TEMP_PAT = re.compile(
    r'(?P<num>\d+(?:\.\d+)?)\s*(?:°|deg\s*)?\s*[Ff]\b',
    re.IGNORECASE
)

def convert_measurement(match):
    """Convert a single measurement match."""
    num = Decimal(match.group('num'))
    unit_key = match.group('unit').lower().replace(' ', '')
    if unit_key in SINGLE_UNIT or unit_key.replace(' ', '') in SINGLE_UNIT:
        raw = match.group('unit').lower()
        info = SINGLE_UNIT.get(raw, SINGLE_UNIT.get(unit_key))
        if not info:
            return match.group(0)
        new_unit, factor = info
        result = num * factor
        if result >= 1:
            converted = f"{result:.1f} {new_unit}".rstrip('0').rstrip('.')
        else:
            converted = f"{result:.2f} {new_unit}".rstrip('0').rstrip('.')
        return converted
    return match.group(0)

def convert_temp(match):
    num = Decimal(match.group('num'))
    celsius = (num - Decimal('32')) * Decimal('5') / Decimal('9')
    return f"{celsius:.1f}°C"

def convert_compound(match):
    num1, unit1 = Decimal(match.group('num1')), match.group('unit1').lower()
    num2, unit2 = Decimal(match.group('num2')), match.group('unit2').lower()
    parts = []
    for n, u in [(num1, unit1), (num2, unit2)]:
        info = SINGLE_UNIT.get(u, SINGLE_UNIT.get(u.replace(' ', '')))
        if info:
            new_unit, factor = info
            result = n * factor
            if result >= 1:
                converted = f"{result:.1f} {new_unit}".rstrip('0').rstrip('.')
            else:
                converted = f"{result:.2f} {new_unit}".rstrip('0').rstrip('.')
            parts.append(converted)
    return ' + '.join(parts) if parts else match.group(0)

def convert_text(text):
    """Convert all imperial measurements in text, return (converted_text, log_entries)."""
    log = []
    
    # Compound first
    for m in COMPOUND_PAT.finditer(text):
        old = m.group(0)
        new = convert_compound(m)
        if old != new:
            log.append({'original': old, 'converted': new})
    text = COMPOUND_PAT.sub(convert_compound, text)
    
    # Temperature
    for m in TEMP_PAT.finditer(text):
        old = m.group(0)
        new = convert_temp(m)
        if old != new:
            log.append({'original': old, 'converted': new})
    text = TEMP_PAT.sub(convert_temp, text)
    
    # Single measurements
    for m in MEASURE_PAT.finditer(text):
        old = m.group(0)
        new = convert_measurement(m)
        if old != new:
            log.append({'original': old, 'converted': new})
    text = MEASURE_PAT.sub(convert_measurement, text)
    
    return text, log

# ── File Processors ────────────────────────────────────────────

def process_xlsx(input_path, output_path, target_cols=None):
    """Process Excel file."""
    wb = openpyxl.load_workbook(input_path)
    conversions = []
    
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=1):
            for cell in row:
                if cell.value and isinstance(cell.value, (int, float, str)):
                    if target_cols and cell.column_letter not in target_cols:
                        continue
                    text = str(cell.value)
                    converted, log = convert_text(text)
                    if log:
                        for entry in log:
                            conversions.append({
                                'sheet': ws.title,
                                'column': cell.column_letter,
                                'row': cell.row,
                                'original': entry['original'],
                                'converted': entry['converted']
                            })
                        cell.value = converted
                        cell.font = Font(color='0066CC', bold=True)
    
    # Add log sheet
    if conversions:
        if 'Imp→Met Log' in wb.sheetnames:
            del wb['Imp→Met Log']
        ws_log = wb.create_sheet('Imp→Met Log')
        headers = ['Sheet/Column', 'Cell/Row', 'Original', 'Converted']
        ws_log.append(headers)
        for cell in ws_log[1]:
            cell.font = Font(bold=True)
        for c in conversions:
            ws_log.append([c['sheet'], f"{c['column']}{c['row']}", c['original'], c['converted']])
    
    wb.save(output_path)
    return conversions

def process_docx(input_path, output_path):
    """Process Word document."""
    doc = DocxDocument(input_path)
    conversions = []
    
    for para in doc.paragraphs:
        full_text = para.text
        converted_text, log = convert_text(full_text)
        
        if log:
            for entry in log:
                conversions.append({
                    'sheet': 'Document',
                    'column': '-',
                    'row': '-',
                    'original': entry['original'],
                    'converted': entry['converted']
                })
            
            # Clear existing runs
            for run in para.runs:
                run.text = ''
            
            # Rebuild paragraph: original in red strikethrough, then metric in blue
            first = para.runs[0] if para.runs else para.add_run('')
            first.text = full_text
            first.font.strike = True
            first.font.color.rgb = RGBColor(0xCC, 0x00, 0x00)
            
            second = para.add_run(f' [{converted_text}]')
            second.font.bold = True
            second.font.color.rgb = RGBColor(0x00, 0x66, 0xCC)
    
    doc.save(output_path)
    return conversions

def process_csv(input_path, output_path):
    """Process CSV → XLSX with conversions."""
    import pandas as pd
    df = pd.read_csv(input_path)
    conversions = []
    
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = Path(input_path).stem[:31]
    
    # Headers
    for col_idx, col_name in enumerate(df.columns, 1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = Font(bold=True)
    
    # Data
    for row_idx, (_, row_data) in enumerate(df.iterrows(), 2):
        for col_idx, value in enumerate(row_data, 1):
            if pd.notna(value):
                text = str(value)
                converted, log = convert_text(text)
                if log:
                    for entry in log:
                        conversions.append({
                            'sheet': ws.title,
                            'column': openpyxl.utils.get_column_letter(col_idx),
                            'row': row_idx,
                            'original': entry['original'],
                            'converted': entry['converted']
                        })
                    cell = ws.cell(row=row_idx, column=col_idx, value=converted)
                    cell.font = Font(color='0066CC', bold=True)
                else:
                    ws.cell(row=row_idx, column=col_idx, value=value)
    
    # Log sheet
    if conversions:
        ws_log = wb.create_sheet('Imp→Met Log')
        headers = ['Sheet/Column', 'Cell/Row', 'Original', 'Converted']
        ws_log.append(headers)
        for cell in ws_log[1]:
            cell.font = Font(bold=True)
        for c in conversions:
            ws_log.append([f"{c['sheet']} ({c['column']})", f"Row {c['row']}", c['original'], c['converted']])
    
    wb.save(output_path)
    return conversions

def process_txt(input_path, output_path):
    """Process plain text file."""
    with open(input_path, 'r', encoding='utf-8', errors='replace') as f:
        text = f.read()
    
    converted, log = convert_text(text)
    
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write("── ORIGINAL ──\n")
        f.write(text)
        f.write("\n\n── METRIC CONVERSIONS ──\n")
        for entry in log:
            f.write(f"  {entry['original']} → {entry['converted']}\n")
        f.write("\n\n── CONVERTED ──\n")
        f.write(converted)
    
    return log

# ── Routes ─────────────────────────────────────────────────────

HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>IMP2MET — Imperial→Metric Converter</title>
    <style>
        * { box-sizing: border-box; margin: 0; padding: 0; }
        body {
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
            background: #0a0a0a; color: #e0e0e0;
            min-height: 100vh; display: flex; flex-direction: column; align-items: center;
        }
        .container { width: 100%; max-width: 900px; padding: 30px 20px; }
        header { text-align: center; padding: 40px 0 30px; }
        .logo { font-size: 2.8rem; font-weight: 700; letter-spacing: -1px; }
        .logo span { color: #e10600; }
        .tagline { color: #888; font-size: 1.1rem; margin-top: 8px; }
        .subtag { color: #666; font-size: 0.85rem; margin-top: 4px; }

        .upload-zone {
            border: 2px dashed #333; border-radius: 16px;
            padding: 50px 20px; text-align: center; cursor: pointer;
            transition: all 0.3s; background: #111; margin: 20px 0;
        }
        .upload-zone:hover, .upload-zone.drag-over {
            border-color: #e10600; background: #1a0a0a;
        }
        .upload-zone .icon { font-size: 3rem; margin-bottom: 15px; }
        .upload-zone .title { font-size: 1.3rem; color: #ccc; }
        .upload-zone .subtitle { color: #666; margin-top: 8px; font-size: 0.9rem; }
        .upload-zone .formats { color: #555; margin-top: 15px; font-size: 0.8rem; }

        .options-row {
            display: flex; gap: 12px; margin: 15px 0; flex-wrap: wrap; align-items: center;
        }
        .options-row label { font-size: 0.9rem; color: #888; white-space: nowrap; }
        .options-row input {
            background: #1a1a1a; border: 1px solid #333; border-radius: 6px;
            padding: 8px 12px; color: #e0e0e0; font-size: 0.9rem; width: 200px;
        }
        .options-row input:focus { outline: none; border-color: #e10600; }

        .btn {
            background: #e10600; color: #fff; border: none; border-radius: 8px;
            padding: 12px 28px; font-size: 1rem; font-weight: 600; cursor: pointer;
            transition: background 0.2s;
        }
        .btn:hover { background: #c00500; }
        .btn:disabled { background: #444; cursor: not-allowed; }

        .file-info {
            background: #1a1a1a; border: 1px solid #333; border-radius: 8px;
            padding: 12px 16px; margin: 10px 0; display: none;
        }
        .file-info.show { display: flex; justify-content: space-between; align-items: center; }
        .file-name { color: #e10600; font-weight: 600; }

        .result { display: none; margin-top: 25px; }
        .result.show { display: block; }

        .result-header {
            display: flex; justify-content: space-between; align-items: center;
            background: #1a2a1a; border: 1px solid #2a4a2a; border-radius: 12px;
            padding: 20px; margin-bottom: 20px;
        }
        .result-header h2 { color: #4ac74a; font-size: 1.2rem; }
        .result-header .count { background: #4ac74a; color: #000; border-radius: 20px; padding: 4px 14px; font-weight: 700; }

        .preview-section {
            background: #111; border: 1px solid #222; border-radius: 12px; overflow: hidden;
            margin-bottom: 20px;
        }
        .preview-header {
            background: #1a1a1a; padding: 14px 20px; font-weight: 600;
            border-bottom: 1px solid #222; display: flex; justify-content: space-between;
        }
        .preview-table { width: 100%; border-collapse: collapse; }
        .preview-table th {
            background: #1a1a1a; padding: 10px 16px; text-align: left;
            font-size: 0.8rem; color: #888; text-transform: uppercase; letter-spacing: 0.5px;
        }
        .preview-table td { padding: 10px 16px; border-top: 1px solid #1a1a1a; font-size: 0.9rem; }
        .preview-table .orig { color: #cc4444; text-decoration: line-through; }
        .preview-table .conv { color: #4499cc; font-weight: 600; }
        .preview-table .arrow { color: #555; padding: 0 8px; }

        .download-bar {
            background: #111; border: 1px solid #e10600; border-radius: 12px;
            padding: 20px; text-align: center; margin-top: 20px;
        }
        .download-bar .btn { font-size: 1.1rem; padding: 14px 40px; }

        .error-box {
            background: #2a0a0a; border: 1px solid #4a2a2a; border-radius: 8px;
            padding: 16px; color: #cc4444; display: none; margin-top: 15px;
        }
        .error-box.show { display: block; }

        .spinner {
            display: none; width: 24px; height: 24px; border: 3px solid #333;
            border-top-color: #e10600; border-radius: 50%; animation: spin 0.8s linear infinite;
            margin: 20px auto;
        }
        .spinner.show { display: block; }
        @keyframes spin { to { transform: rotate(360deg); } }

        footer {
            text-align: center; padding: 40px 20px; color: #444; font-size: 0.8rem;
        }
        footer span { color: #e10600; }

        #file-input { display: none; }

        /* Tabs for demo */
        .demo-tabs { display: flex; gap: 8px; margin: 20px 0 10px; flex-wrap: wrap; }
        .demo-tab {
            background: #1a1a1a; border: 1px solid #333; border-radius: 6px;
            padding: 8px 16px; color: #888; cursor: pointer; font-size: 0.85rem; transition: all 0.2s;
        }
        .demo-tab:hover { border-color: #666; color: #ccc; }
        .demo-tab.active { border-color: #e10600; color: #e10600; }
    </style>
</head>
<body>
    <div class="container">
        <header>
            <div class="logo">imp<span>2</span>met</div>
            <div class="tagline">Drop any file. Get metric. One click.</div>
            <div class="subtag">Imperial → Metric Converter · Built by Avontade</div>
        </header>

        <div class="upload-zone" id="drop-zone">
            <div class="icon">📁</div>
            <div class="title">Drop your file here</div>
            <div class="subtitle">or click to browse</div>
            <div class="formats">XLSX · CSV · DOCX · PDF · TXT (Max 32MB)</div>
            <input type="file" id="file-input" accept=".xlsx,.xlsm,.csv,.docx,.pdf,.txt">
        </div>

        <div class="file-info" id="file-info">
            <span class="file-name" id="file-name"></span>
            <button class="btn" id="convert-btn" onclick="uploadFile()">Convert →</button>
        </div>

        <div class="error-box" id="error-box"></div>
        <div class="spinner" id="spinner"></div>

        <div class="result" id="result">
            <div class="result-header">
                <h2 id="result-title">✅ Conversion Complete</h2>
                <span class="count" id="result-count">0</span>
            </div>

            <div class="preview-section" id="preview-section">
                <div class="preview-header">📋 Conversion Log</div>
                <table class="preview-table">
                    <thead><tr><th>Original</th><th></th><th>Metric</th></tr></thead>
                    <tbody id="preview-body"></tbody>
                </table>
            </div>

            <div class="download-bar">
                <button class="btn" id="download-btn" onclick="downloadFile()">⬇ Download Converted File</button>
            </div>
        </div>

        <div class="demo-tabs" style="margin-top: 30px;">
            <span style="color:#666;font-size:0.85rem;margin-right:8px;align-self:center;">Quick demo:</span>
            <span class="demo-tab active" onclick="loadDemo('invoice')">📊 Invoice</span>
            <span class="demo-tab" onclick="loadDemo('recipe')">📝 Recipe</span>
            <span class="demo-tab" onclick="loadDemo('shipping')">📦 Shipping</span>
        </div>
    </div>

    <footer>
        Built by <span>Avontade</span> People Development Systems · v2.0 · July 2026
    </footer>

    <script>
        const dropZone = document.getElementById('drop-zone');
        const fileInput = document.getElementById('file-input');
        const fileInfo = document.getElementById('file-info');
        const fileName = document.getElementById('file-name');
        const convertBtn = document.getElementById('convert-btn');
        
        let currentFile = null;
        let convertedFilename = null;

        dropZone.addEventListener('click', () => fileInput.click());
        fileInput.addEventListener('change', (e) => handleFile(e.target.files[0]));

        dropZone.addEventListener('dragover', (e) => {
            e.preventDefault();
            dropZone.classList.add('drag-over');
        });
        dropZone.addEventListener('dragleave', () => {
            dropZone.classList.remove('drag-over');
        });
        dropZone.addEventListener('drop', (e) => {
            e.preventDefault();
            dropZone.classList.remove('drag-over');
            if (e.dataTransfer.files.length) handleFile(e.dataTransfer.files[0]);
        });

        function handleFile(file) {
            if (!file) return;
            const ext = file.name.split('.').pop().toLowerCase();
            const allowed = ['xlsx', 'xlsm', 'csv', 'docx', 'pdf', 'txt'];
            if (!allowed.includes(ext)) {
                showError(`Unsupported file type: .${ext}. Supported: ${allowed.join(', ')}`);
                return;
            }
            currentFile = file;
            fileName.textContent = `📄 ${file.name} (${formatSize(file.size)})`;
            fileInfo.classList.add('show');
            document.getElementById('error-box').classList.remove('show');
            document.getElementById('result').classList.remove('show');
        }

        function uploadFile() {
            if (!currentFile) return;
            const formData = new FormData();
            formData.append('file', currentFile);
            
            const cols = document.getElementById('cols-input')?.value || '';
            if (cols) formData.append('cols', cols);

            document.getElementById('spinner').classList.add('show');
            document.getElementById('error-box').classList.remove('show');
            document.getElementById('result').classList.remove('show');
            convertBtn.disabled = true;

            fetch('/convert', { method: 'POST', body: formData })
                .then(r => r.json())
                .then(data => {
                    document.getElementById('spinner').classList.remove('show');
                    convertBtn.disabled = false;
                    if (data.error) { showError(data.error); return; }
                    showResult(data);
                })
                .catch(err => {
                    document.getElementById('spinner').classList.remove('show');
                    convertBtn.disabled = false;
                    showError('Upload failed: ' + err.message);
                });
        }

        function showResult(data) {
            document.getElementById('result-title').textContent = 
                `✅ ${data.filename} converted`;
            document.getElementById('result-count').textContent = 
                `${data.conversions} measurement${data.conversions !== 1 ? 's' : ''}`;
            
            const tbody = document.getElementById('preview-body');
            tbody.innerHTML = data.preview.map(c => 
                `<tr><td class="orig">${esc(c[0])}</td><td class="arrow">→</td><td class="conv">${esc(c[1])}</td></tr>`
            ).join('');
            
            convertedFilename = data.download;
            document.getElementById('preview-section').style.display = 
                data.preview.length ? '' : 'none';
            document.getElementById('result').classList.add('show');
        }

        function downloadFile() {
            if (convertedFilename) window.location.href = '/download/' + convertedFilename;
        }

        function loadDemo(type) {
            document.querySelectorAll('.demo-tab').forEach(t => t.classList.remove('active'));
            event.target.classList.add('active');
            const names = {invoice:'demo_invoice.xlsx', recipe:'demo_recipe.docx', shipping:'demo_shipping.csv'};
            
            document.getElementById('spinner').classList.add('show');
            fetch('/demo/' + type)
                .then(r => r.json())
                .then(data => {
                    document.getElementById('spinner').classList.remove('show');
                    if (data.error) { showError(data.error); return; }
                    fileInfo.classList.add('show');
                    fileName.textContent = `📄 Demo: ${names[type]} (sample)`;
                    showResult(data);
                });
        }

        function showError(msg) {
            const el = document.getElementById('error-box');
            el.textContent = '⚠ ' + msg;
            el.classList.add('show');
        }

        function formatSize(bytes) {
            if (bytes < 1024) return bytes + ' B';
            if (bytes < 1048576) return (bytes / 1024).toFixed(1) + ' KB';
            return (bytes / 1048576).toFixed(1) + ' MB';
        }

        function esc(s) { return s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
    </script>
</body>
</html>"""

@app.route('/')
def index():
    return render_template_string(HTML)

@app.route('/convert', methods=['POST'])
def convert():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    
    file = request.files['file']
    if not file.filename:
        return jsonify({'error': 'Empty filename'}), 400
    
    ext = Path(file.filename).suffix.lower()
    allowed = {'.xlsx', '.xlsm', '.csv', '.docx', '.pdf', '.txt'}
    if ext not in allowed:
        return jsonify({'error': f'Unsupported format: {ext}'}), 400
    
    # Save uploaded file
    safe_name = secure_filename(file.filename)
    ts = datetime.now(timezone.utc).strftime('%Y%m%d_%H%M%S')
    job_id = f"{ts}_{safe_name}"
    input_path = UPLOAD_FOLDER / f"in_{job_id}"
    file.save(input_path)
    
    try:
        output_name = f"{Path(safe_name).stem}_metric{Path(safe_name).suffix}" if ext != '.csv' else f"{Path(safe_name).stem}_metric.xlsx"
        output_path = UPLOAD_FOLDER / f"out_{job_id}.xlsx" if ext in ('.csv', '.xlsx', '.xlsm') else UPLOAD_FOLDER / f"out_{job_id}{ext}"
        
        # For Excel: support column targeting
        cols = request.form.get('cols', '').upper().replace(' ', '')
        target_cols = [c.strip() for c in cols.split(',') if c.strip()] if cols else None
        
        conversions = []
        
        if ext in ('.xlsx', '.xlsm'):
            output_path = UPLOAD_FOLDER / f"out_{job_id}.xlsx"
            conversions = process_xlsx(str(input_path), str(output_path), target_cols)
        
        elif ext == '.docx':
            output_path = UPLOAD_FOLDER / f"out_{job_id}.docx"
            conversions = process_docx(str(input_path), str(output_path))
        
        elif ext == '.csv':
            conversions = process_csv(str(input_path), str(output_path))
        
        elif ext == '.txt':
            output_path = UPLOAD_FOLDER / f"out_{job_id}.txt"
            conversions = process_txt(str(input_path), str(output_path))
        
        elif ext == '.pdf':
            # Try pdftotext
            try:
                import subprocess
                result = subprocess.run(
                    ['pdftotext', '-layout', str(input_path), '-'],
                    capture_output=True, text=True, timeout=30
                )
                text = result.stdout
                converted_text, pdf_log = convert_text(text)
                
                # Output as XLSX with log
                output_path = UPLOAD_FOLDER / f"out_{job_id}.xlsx"
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = 'Converted Text'
                ws.cell(row=1, column=1, value=converted_text)
                ws.column_dimensions['A'].width = 80
                
                if pdf_log:
                    ws_log = wb.create_sheet('Imp→Met Log')
                    ws_log.append(['Original', 'Converted'])
                    for entry in pdf_log:
                        ws_log.append([entry['original'], entry['converted']])
                    conversions = pdf_log
                
                wb.save(str(output_path))
            
            except FileNotFoundError:
                return jsonify({'error': 'PDF support requires pdftotext (install poppler-utils)'}), 400
        
        # Build preview
        preview = []
        for c in conversions[:50]:  # cap at 50 for display
            preview.append([c['original'], c['converted']])
        
        output_filename = output_path.name
        
        return jsonify({
            'filename': safe_name,
            'conversions': len(conversions),
            'preview': preview,
            'download': output_filename,
        })
    
    except Exception as e:
        return jsonify({'error': str(e)}), 500
    
    finally:
        # Clean up input
        if input_path.exists():
            input_path.unlink()

@app.route('/download/<filename>')
def download(filename):
    safe = secure_filename(filename)
    path = UPLOAD_FOLDER / safe
    if not path.exists():
        return 'File expired or not found', 404
    
    ext = Path(safe).suffix.lower()
    mime_map = {
        '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        '.txt': 'text/plain',
        '.pdf': 'application/pdf',
    }
    mimetype = mime_map.get(ext, 'application/octet-stream')
    
    return send_file(path, mimetype=mimetype, as_attachment=True, download_name=safe)

# ── Demo Routes ────────────────────────────────────────────────

@app.route('/demo/<demo_type>')
def demo(demo_type):
    """Run a demo conversion and return preview."""
    demos = {
        'invoice': {
            'data': [
                ['Item', 'Pack Size', 'Weight', 'Volume'],
                ['Potatoes', '50 lb', '50 lb', ''],
                ['Basil', '8 oz', '8 oz', ''],
                ['Milk', '', '', '4 gal'],
                ['Flour', '10 lb', '10 lb', ''],
                ['Olive Oil', '', '', '1 qt'],
                ['Water', '', '', '20 fl oz'],
                ['Cheese', '2 lb 8 oz', '', ''],
                ['Oven Temp', '350 °F', '', ''],
            ],
            'name': 'demo_invoice.xlsx',
            'cols': None,
        },
        'recipe': {
            'name': 'demo_recipe.docx',
            'text': """Recipe: Classic Chocolate Cake

Preheat oven to 350°F. Grease a 9-inch round pan with butter.
Mix 2 lb flour, 8 oz cocoa powder, and 1 lb sugar in a large bowl.
Add 1 qt milk, 4 oz melted butter, and 2 fl oz vanilla extract.
Pour batter into the prepared 9-inch pan and bake for 30-35 minutes at 350°F.
Yields one 3 lb cake. Serve with 8 fl oz of fresh cream.""",
        },
        'shipping': {
            'name': 'demo_shipping.csv',
            'text': """Item,Weight,Dimensions
Engine Block,350 lb,3 ft x 2 ft x 2 ft
Steel Pipe Bundle,1200 lb,20 ft long
Hydraulic Fluid,50 gal,N/A
Bolts (M8),5 lb,N/A
Aluminium Sheet,15 lb,6 ft x 3 ft""",
        },
    }
    
    if demo_type not in demos:
        return jsonify({'error': 'Unknown demo'}), 404
    
    d = demos[demo_type]
    ts = datetime.now(timezone.utc).strftime('%Y%m%d_%H%M%S')
    job_id = f"demo_{demo_type}_{ts}"
    
    try:
        if demo_type == 'invoice':
            output_path = UPLOAD_FOLDER / f"out_{job_id}.xlsx"
            input_path = UPLOAD_FOLDER / f"in_{job_id}.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = 'Invoice'
            for row in d['data']:
                ws.append(row)
            for cell in ws[1]:
                cell.font = Font(bold=True)
            wb.save(str(input_path))
            conversions = process_xlsx(str(input_path), str(output_path), d.get('cols'))
        
        elif demo_type == 'recipe':
            output_path = UPLOAD_FOLDER / f"out_{job_id}.docx"
            input_path = UPLOAD_FOLDER / f"in_{job_id}.docx"
            doc = DocxDocument()
            for line in d['text'].strip().split('\n'):
                if line.strip():
                    if line.startswith('Recipe:'):
                        doc.add_heading(line, level=1)
                    else:
                        doc.add_paragraph(line)
            doc.save(str(input_path))
            conversions = process_docx(str(input_path), str(output_path))
        
        elif demo_type == 'shipping':
            output_path = UPLOAD_FOLDER / f"out_{job_id}.xlsx"
            input_path = UPLOAD_FOLDER / f"in_{job_id}.csv"
            with open(input_path, 'w') as f:
                f.write(d['text'])
            conversions = process_csv(str(input_path), str(output_path))
        
        preview = []
        for c in conversions[:50]:
            preview.append([c['original'], c['converted']])
        
        output_filename = output_path.name
        
        # Clean inputs
        for p in UPLOAD_FOLDER.glob(f"in_{job_id}*"):
            p.unlink()
        
        return jsonify({
            'filename': d['name'],
            'conversions': len(conversions),
            'preview': preview,
            'download': output_filename,
        })
    
    except Exception as e:
        return jsonify({'error': str(e)}), 500


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 8090))
    print(f"\n🦞 IMP2MET Web App")
    print(f"   Open: http://localhost:{port}")
    print(f"   Drop any file. Get metric. One click.\n")
    app.run(host='0.0.0.0', port=port, debug=False)

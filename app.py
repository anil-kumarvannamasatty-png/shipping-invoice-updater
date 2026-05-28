"""
Shipping Invoice Automation — Web App
Flask backend that processes uploaded invoice files and returns updated Excel.
"""
import os
import io
import uuid
import tempfile
import shutil
import logging
from pathlib import Path
from flask import Flask, request, jsonify, send_file, render_template_string

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 100MB max upload

logging.basicConfig(level=logging.INFO)
log = logging.getLogger(__name__)

# ── HTML Template ──────────────────────────────────────────────────────────────
HTML = '''<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Shipping Invoice Updater</title>
<style>
  @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600&family=DM+Mono:wght@400;500&display=swap');

  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }

  :root {
    --bg: #0f1117;
    --surface: #1a1d27;
    --surface2: #222535;
    --border: #2e3348;
    --accent: #4f7cff;
    --accent2: #7c4fff;
    --success: #22c55e;
    --warning: #f59e0b;
    --error: #ef4444;
    --text: #e8eaf0;
    --text2: #8b90a8;
    --text3: #545870;
  }

  body {
    font-family: 'DM Sans', sans-serif;
    background: var(--bg);
    color: var(--text);
    min-height: 100vh;
    display: flex;
    flex-direction: column;
    align-items: center;
    padding: 2rem 1rem 4rem;
  }

  .grid-bg {
    position: fixed; inset: 0; z-index: 0;
    background-image:
      linear-gradient(rgba(79,124,255,0.03) 1px, transparent 1px),
      linear-gradient(90deg, rgba(79,124,255,0.03) 1px, transparent 1px);
    background-size: 40px 40px;
    pointer-events: none;
  }

  .glow {
    position: fixed; top: -200px; left: 50%; transform: translateX(-50%);
    width: 600px; height: 400px; z-index: 0;
    background: radial-gradient(ellipse, rgba(79,124,255,0.08) 0%, transparent 70%);
    pointer-events: none;
  }

  .container {
    position: relative; z-index: 1;
    width: 100%; max-width: 680px;
  }

  header {
    text-align: center;
    padding: 2rem 0 3rem;
  }

  .logo {
    display: inline-flex; align-items: center; gap: 10px;
    font-family: 'DM Mono', monospace;
    font-size: 11px; font-weight: 500;
    letter-spacing: 0.15em;
    color: var(--accent);
    text-transform: uppercase;
    margin-bottom: 1.5rem;
    padding: 6px 14px;
    border: 1px solid rgba(79,124,255,0.3);
    border-radius: 20px;
    background: rgba(79,124,255,0.06);
  }

  h1 {
    font-size: clamp(1.8rem, 4vw, 2.6rem);
    font-weight: 600;
    letter-spacing: -0.03em;
    line-height: 1.15;
    margin-bottom: 0.75rem;
    background: linear-gradient(135deg, #fff 40%, rgba(255,255,255,0.5));
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    background-clip: text;
  }

  .subtitle {
    color: var(--text2);
    font-size: 0.95rem;
    font-weight: 400;
    line-height: 1.6;
  }

  .card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 16px;
    padding: 1.75rem;
    margin-bottom: 1rem;
    transition: border-color 0.2s;
  }

  .card:hover { border-color: rgba(79,124,255,0.25); }

  .card-header {
    display: flex; align-items: center; gap: 10px;
    margin-bottom: 1.25rem;
  }

  .step-badge {
    width: 28px; height: 28px;
    border-radius: 50%;
    background: rgba(79,124,255,0.15);
    border: 1px solid rgba(79,124,255,0.3);
    display: flex; align-items: center; justify-content: center;
    font-family: 'DM Mono', monospace;
    font-size: 12px; font-weight: 500;
    color: var(--accent);
    flex-shrink: 0;
  }

  .card-title {
    font-size: 0.95rem;
    font-weight: 600;
    color: var(--text);
  }

  .card-desc {
    font-size: 0.82rem;
    color: var(--text3);
    margin-left: auto;
    font-family: 'DM Mono', monospace;
  }

  .drop-zone {
    border: 1.5px dashed var(--border);
    border-radius: 10px;
    padding: 2rem 1.5rem;
    text-align: center;
    cursor: pointer;
    transition: all 0.2s;
    position: relative;
    background: var(--surface2);
  }

  .drop-zone:hover, .drop-zone.drag-over {
    border-color: var(--accent);
    background: rgba(79,124,255,0.05);
  }

  .drop-zone input[type="file"] {
    position: absolute; inset: 0;
    opacity: 0; cursor: pointer; width: 100%; height: 100%;
  }

  .drop-icon {
    font-size: 2rem; margin-bottom: 0.75rem;
    display: block;
  }

  .drop-title {
    font-size: 0.9rem; font-weight: 500;
    color: var(--text); margin-bottom: 0.35rem;
  }

  .drop-sub {
    font-size: 0.78rem; color: var(--text3);
    font-family: 'DM Mono', monospace;
  }

  .file-list {
    margin-top: 1rem;
    display: flex; flex-direction: column; gap: 6px;
  }

  .file-item {
    display: flex; align-items: center; gap: 8px;
    padding: 8px 12px;
    background: var(--surface2);
    border: 1px solid var(--border);
    border-radius: 8px;
    font-size: 0.82rem;
  }

  .file-icon { font-size: 1rem; }

  .file-name {
    flex: 1; overflow: hidden;
    text-overflow: ellipsis; white-space: nowrap;
    color: var(--text);
    font-family: 'DM Mono', monospace;
    font-size: 0.78rem;
  }

  .file-size {
    color: var(--text3);
    font-size: 0.72rem;
    font-family: 'DM Mono', monospace;
    flex-shrink: 0;
  }

  .file-remove {
    cursor: pointer; color: var(--text3);
    font-size: 1rem; line-height: 1;
    transition: color 0.15s;
    background: none; border: none; padding: 0;
    flex-shrink: 0;
  }

  .file-remove:hover { color: var(--error); }

  .btn-process {
    width: 100%;
    padding: 1rem 2rem;
    border: none; border-radius: 12px;
    background: linear-gradient(135deg, var(--accent), var(--accent2));
    color: #fff;
    font-family: 'DM Sans', sans-serif;
    font-size: 0.95rem; font-weight: 600;
    letter-spacing: 0.02em;
    cursor: pointer;
    transition: all 0.2s;
    margin-top: 0.5rem;
    position: relative; overflow: hidden;
    display: flex; align-items: center; justify-content: center; gap: 8px;
  }

  .btn-process:hover:not(:disabled) {
    transform: translateY(-1px);
    box-shadow: 0 8px 24px rgba(79,124,255,0.35);
  }

  .btn-process:disabled {
    opacity: 0.5; cursor: not-allowed; transform: none;
  }

  .btn-process .spinner {
    width: 18px; height: 18px;
    border: 2px solid rgba(255,255,255,0.3);
    border-top-color: #fff;
    border-radius: 50%;
    animation: spin 0.7s linear infinite;
    display: none;
  }

  @keyframes spin { to { transform: rotate(360deg); } }

  .status-box {
    border-radius: 10px;
    padding: 1.25rem 1.5rem;
    margin-top: 1rem;
    display: none;
    font-size: 0.88rem;
    line-height: 1.6;
  }

  .status-box.processing {
    display: block;
    background: rgba(79,124,255,0.08);
    border: 1px solid rgba(79,124,255,0.25);
    color: var(--text2);
  }

  .status-box.success {
    display: block;
    background: rgba(34,197,94,0.08);
    border: 1px solid rgba(34,197,94,0.25);
    color: var(--success);
  }

  .status-box.error {
    display: block;
    background: rgba(239,68,68,0.08);
    border: 1px solid rgba(239,68,68,0.25);
    color: var(--error);
  }

  .status-title {
    font-weight: 600; font-size: 0.92rem;
    margin-bottom: 0.5rem;
    display: flex; align-items: center; gap: 8px;
  }

  .status-log {
    font-family: 'DM Mono', monospace;
    font-size: 0.78rem;
    color: var(--text3);
    margin-top: 0.75rem;
    max-height: 150px;
    overflow-y: auto;
    line-height: 1.8;
  }

  .btn-download {
    display: inline-flex; align-items: center; gap: 8px;
    margin-top: 1rem;
    padding: 0.7rem 1.5rem;
    border: 1px solid var(--success);
    border-radius: 8px;
    background: rgba(34,197,94,0.1);
    color: var(--success);
    font-family: 'DM Sans', sans-serif;
    font-size: 0.88rem; font-weight: 600;
    cursor: pointer;
    text-decoration: none;
    transition: all 0.2s;
  }

  .btn-download:hover {
    background: rgba(34,197,94,0.18);
    transform: translateY(-1px);
  }

  .stats-row {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 8px;
    margin-top: 1rem;
  }

  .stat-card {
    background: var(--surface2);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 0.85rem;
    text-align: center;
  }

  .stat-num {
    font-size: 1.4rem; font-weight: 600;
    font-family: 'DM Mono', monospace;
    color: var(--accent);
  }

  .stat-label {
    font-size: 0.72rem; color: var(--text3);
    margin-top: 2px;
    text-transform: uppercase;
    letter-spacing: 0.08em;
  }

  .how-it-works {
    margin-top: 2rem;
    padding: 1.5rem;
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 16px;
  }

  .how-title {
    font-size: 0.78rem;
    text-transform: uppercase;
    letter-spacing: 0.1em;
    color: var(--text3);
    font-family: 'DM Mono', monospace;
    margin-bottom: 1rem;
  }

  .steps-row {
    display: flex; align-items: center; gap: 0;
  }

  .step-item {
    flex: 1;
    text-align: center;
    padding: 0 0.5rem;
  }

  .step-icon {
    font-size: 1.4rem;
    margin-bottom: 0.4rem;
    display: block;
  }

  .step-text {
    font-size: 0.78rem;
    color: var(--text2);
    line-height: 1.4;
  }

  .step-arrow {
    color: var(--text3);
    font-size: 1rem;
    flex-shrink: 0;
  }

  footer {
    margin-top: 3rem;
    text-align: center;
    color: var(--text3);
    font-size: 0.78rem;
    font-family: 'DM Mono', monospace;
  }

  @media (max-width: 500px) {
    .stats-row { grid-template-columns: 1fr 1fr; }
    .steps-row { flex-wrap: wrap; }
    .step-arrow { display: none; }
  }
</style>
</head>
<body>
<div class="grid-bg"></div>
<div class="glow"></div>

<div class="container">
  <header>
    <div class="logo">⚡ Exela Technologies</div>
    <h1>Shipping Invoice<br>Auto-Updater</h1>
    <p class="subtitle">Upload your invoices and master Excel — get an updated<br>consolidation file back in seconds.</p>
  </header>

  <!-- Step 1: Master Excel -->
  <div class="card">
    <div class="card-header">
      <div class="step-badge">1</div>
      <div class="card-title">Upload Master Excel File</div>
      <div class="card-desc">.xlsx only</div>
    </div>
    <div class="drop-zone" id="excelDrop">
      <input type="file" id="excelFile" accept=".xlsx" />
      <span class="drop-icon">📊</span>
      <div class="drop-title">Drop your Shipping_Charges Excel here</div>
      <div class="drop-sub">or click to browse — .xlsx files only</div>
    </div>
    <div class="file-list" id="excelList"></div>
  </div>

  <!-- Step 2: Invoice Files -->
  <div class="card">
    <div class="card-header">
      <div class="step-badge">2</div>
      <div class="card-title">Upload Invoice Files</div>
      <div class="card-desc">.pdf + .xlsx</div>
    </div>
    <div class="drop-zone" id="invoiceDrop">
      <input type="file" id="invoiceFiles" accept=".pdf,.xlsx,.PDF" multiple />
      <span class="drop-icon">📁</span>
      <div class="drop-title">Drop FedEx PDFs, UPS PDFs, UPS Ann XLSXs</div>
      <div class="drop-sub">multiple files supported — all types at once</div>
    </div>
    <div class="file-list" id="invoiceList"></div>
  </div>

  <!-- Step 3: Process -->
  <button class="btn-process" id="processBtn" disabled onclick="processFiles()">
    <div class="spinner" id="spinner"></div>
    <span id="btnText">⚡ Process Invoices</span>
  </button>

  <!-- Status -->
  <div class="status-box" id="statusBox">
    <div class="status-title" id="statusTitle"></div>
    <div id="statusMsg"></div>
    <div class="status-log" id="statusLog"></div>
    <div id="statsArea"></div>
    <a class="btn-download" id="downloadBtn" style="display:none" href="#" onclick="downloadResult()">
      ⬇ Download Updated Excel
    </a>
  </div>

  <!-- How it works -->
  <div class="how-it-works">
    <div class="how-title">How it works</div>
    <div class="steps-row">
      <div class="step-item">
        <span class="step-icon">📤</span>
        <div class="step-text">Upload master Excel + invoices</div>
      </div>
      <div class="step-arrow">→</div>
      <div class="step-item">
        <span class="step-icon">🔍</span>
        <div class="step-text">Script reads all PDFs & XLSXs</div>
      </div>
      <div class="step-arrow">→</div>
      <div class="step-item">
        <span class="step-icon">✅</span>
        <div class="step-text">New rows added, duplicates skipped</div>
      </div>
      <div class="step-arrow">→</div>
      <div class="step-item">
        <span class="step-icon">⬇</span>
        <div class="step-text">Download updated Excel</div>
      </div>
    </div>
  </div>

  <footer>
    Shipping Invoice Automation · Account 540108 · FedEx + UPS
  </footer>
</div>

<script>
let excelFileObj = null;
let invoiceFileObjs = [];
let resultBlob = null;

// Excel drop zone
const excelInput = document.getElementById('excelFile');
const excelDrop = document.getElementById('excelDrop');
const excelList = document.getElementById('excelList');

excelInput.addEventListener('change', function(e) {
  console.log('Excel file selected:', e.target.files);
  if (e.target.files && e.target.files.length > 0) {
    setExcel(e.target.files[0]);
  }
});

excelDrop.addEventListener('click', function(e) {
  if (e.target !== excelInput) excelInput.click();
});

['dragover','dragleave','drop'].forEach(evt => {
  excelDrop.addEventListener(evt, e => {
    e.preventDefault();
    if (evt === 'dragover') excelDrop.classList.add('drag-over');
    else excelDrop.classList.remove('drag-over');
    if (evt === 'drop' && e.dataTransfer.files[0]) setExcel(e.dataTransfer.files[0]);
  });
});

function setExcel(file) {
  excelFileObj = file;
  excelList.innerHTML = `
    <div class="file-item">
      <span class="file-icon">📊</span>
      <span class="file-name">${file.name}</span>
      <span class="file-size">${formatSize(file.size)}</span>
      <button class="file-remove" onclick="removeExcel()">✕</button>
    </div>`;
  checkReady();
}

function removeExcel() {
  excelFileObj = null;
  excelList.innerHTML = '';
  excelInput.value = '';
  checkReady();
}

// Invoice drop zone
const invoiceInput = document.getElementById('invoiceFiles');
const invoiceDrop = document.getElementById('invoiceDrop');
const invoiceList = document.getElementById('invoiceList');

invoiceInput.addEventListener('change', e => addInvoices(Array.from(e.target.files)));

['dragover','dragleave','drop'].forEach(evt => {
  invoiceDrop.addEventListener(evt, e => {
    e.preventDefault();
    if (evt === 'dragover') invoiceDrop.classList.add('drag-over');
    else invoiceDrop.classList.remove('drag-over');
    if (evt === 'drop') addInvoices(Array.from(e.dataTransfer.files));
  });
});

function addInvoices(files) {
  files.forEach(f => {
    if (!invoiceFileObjs.find(x => x.name === f.name)) {
      invoiceFileObjs.push(f);
    }
  });
  renderInvoiceList();
  checkReady();
}

function removeInvoice(name) {
  invoiceFileObjs = invoiceFileObjs.filter(f => f.name !== name);
  renderInvoiceList();
  checkReady();
}

function renderInvoiceList() {
  invoiceList.innerHTML = invoiceFileObjs.map(f => `
    <div class="file-item">
      <span class="file-icon">${f.name.toLowerCase().endsWith('.pdf') ? '📄' : '📗'}</span>
      <span class="file-name">${f.name}</span>
      <span class="file-size">${formatSize(f.size)}</span>
      <button class="file-remove" onclick="removeInvoice('${f.name}')">✕</button>
    </div>`).join('');
}

function checkReady() {
  const btn = document.getElementById('processBtn');
  btn.disabled = !(excelFileObj && invoiceFileObjs.length > 0);
}

function formatSize(bytes) {
  if (bytes < 1024) return bytes + ' B';
  if (bytes < 1024*1024) return (bytes/1024).toFixed(0) + ' KB';
  return (bytes/1024/1024).toFixed(1) + ' MB';
}

async function processFiles() {
  const btn = document.getElementById('processBtn');
  const spinner = document.getElementById('spinner');
  const btnText = document.getElementById('btnText');
  const statusBox = document.getElementById('statusBox');
  const statusTitle = document.getElementById('statusTitle');
  const statusMsg = document.getElementById('statusMsg');
  const statusLog = document.getElementById('statusLog');
  const statsArea = document.getElementById('statsArea');
  const downloadBtn = document.getElementById('downloadBtn');

  btn.disabled = true;
  spinner.style.display = 'block';
  btnText.textContent = 'Processing...';
  downloadBtn.style.display = 'none';
  resultBlob = null;

  statusBox.className = 'status-box processing';
  statusTitle.innerHTML = '⚙ Processing invoices...';
  statusMsg.textContent = 'Reading files and updating Excel. This may take 1-2 minutes.';
  statusLog.textContent = '';
  statsArea.innerHTML = '';

  const formData = new FormData();
  formData.append('master', excelFileObj, excelFileObj.name);
  invoiceFileObjs.forEach(f => formData.append('invoices', f, f.name));

  try {
    const response = await fetch('/process', { method: 'POST', body: formData });

    if (!response.ok) {
      const err = await response.json();
      throw new Error(err.error || 'Server error');
    }

    // Check content type
    const ct = response.headers.get('content-type') || '';
    if (ct.includes('application/json')) {
      const data = await response.json();
      throw new Error(data.error || 'Processing failed');
    }

    resultBlob = await response.blob();

    // Parse stats from headers
    const rows_added = response.headers.get('X-Rows-Added') || '?';
    const sheets_updated = response.headers.get('X-Sheets-Updated') || '?';
    const files_processed = response.headers.get('X-Files-Processed') || '?';
    const log_text = response.headers.get('X-Log') || '';

    statusBox.className = 'status-box success';
    statusTitle.innerHTML = '✅ Successfully updated!';
    statusMsg.textContent = 'Your Excel file has been updated with new invoice data.';

    statsArea.innerHTML = `
      <div class="stats-row">
        <div class="stat-card">
          <div class="stat-num">${files_processed}</div>
          <div class="stat-label">Files Processed</div>
        </div>
        <div class="stat-card">
          <div class="stat-num">${rows_added}</div>
          <div class="stat-label">Rows Added</div>
        </div>
        <div class="stat-card">
          <div class="stat-num">${sheets_updated}</div>
          <div class="stat-label">Sheets Updated</div>
        </div>
      </div>`;

    if (log_text) {
      statusLog.textContent = decodeURIComponent(log_text).replace(/\\n/g, '\n');
    }

    downloadBtn.style.display = 'inline-flex';

  } catch (err) {
    statusBox.className = 'status-box error';
    statusTitle.innerHTML = '✗ Error';
    statusMsg.textContent = err.message;
  } finally {
    btn.disabled = false;
    spinner.style.display = 'none';
    btnText.textContent = '⚡ Process Invoices';
    checkReady();
  }
}

function downloadResult() {
  if (!resultBlob) return;
  const url = URL.createObjectURL(resultBlob);
  const a = document.createElement('a');
  a.href = url;
  a.download = 'Shipping_Charges_Updated.xlsx';
  a.click();
  URL.revokeObjectURL(url);
}
</script>
</body>
</html>'''


@app.route('/')
def index():
    return render_template_string(HTML)


@app.route('/process', methods=['POST'])
def process():
    """Process uploaded invoice files and return updated Excel."""
    tmp_dir = None
    try:
        # Validate inputs
        if 'master' not in request.files:
            return jsonify({'error': 'No master Excel file uploaded'}), 400
        if 'invoices' not in request.files:
            return jsonify({'error': 'No invoice files uploaded'}), 400

        master_file = request.files['master']
        invoice_files = request.files.getlist('invoices')

        if not master_file.filename.endswith('.xlsx'):
            return jsonify({'error': 'Master file must be .xlsx'}), 400

        # Create temp directory
        tmp_dir = tempfile.mkdtemp()
        inbox_dir = os.path.join(tmp_dir, 'inbox')
        os.makedirs(inbox_dir)

        # Save master Excel
        master_path = os.path.join(tmp_dir, 'master.xlsx')
        master_file.save(master_path)

        # Save invoice files
        saved_files = []
        for f in invoice_files:
            if f.filename:
                safe_name = os.path.basename(f.filename)
                fp = os.path.join(inbox_dir, safe_name)
                f.save(fp)
                saved_files.append(fp)

        if not saved_files:
            return jsonify({'error': 'No valid invoice files found'}), 400

        # Import and run the processor
        import sys
        sys.path.insert(0, os.path.dirname(__file__))

        # Capture log output
        import logging
        log_records = []
        class ListHandler(logging.Handler):
            def emit(self, record):
                log_records.append(self.format(record))

        list_handler = ListHandler()
        list_handler.setFormatter(logging.Formatter('%(levelname)s  %(message)s'))

        import importlib
        import process_invoices as pi
        importlib.reload(pi)

        # Add handler to capture logs
        pi.log.addHandler(list_handler)

        # Override backup and archive dirs
        pi.BACKUP_DIR = os.path.join(tmp_dir, 'backups')
        pi.PROCESSED_DIR = os.path.join(tmp_dir, 'processed')
        os.makedirs(pi.BACKUP_DIR, exist_ok=True)
        os.makedirs(pi.PROCESSED_DIR, exist_ok=True)

        # Run processing
        pi.process_files(saved_files, master_path, archive=False)

        # Remove handler
        pi.log.removeHandler(list_handler)

        # Count stats
        rows_added = sum(1 for r in log_records if 'rows added' in r.lower() or 'row added' in r.lower())
        sheets_updated = sum(1 for r in log_records if 'sheet' in r.lower() and 'rows added' in r.lower())
        total_rows = 0
        import re
        for r in log_records:
            m = re.search(r'(\d+) rows? added', r)
            if m: total_rows += int(m.group(1))

        log_text = '\n'.join(log_records[-30:])  # last 30 log lines

        # Return updated Excel
        with open(master_path, 'rb') as f:
            excel_data = f.read()

        response = app.response_class(
            response=excel_data,
            status=200,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        response.headers['Content-Disposition'] = 'attachment; filename=Shipping_Charges_Updated.xlsx'
        response.headers['X-Rows-Added'] = str(total_rows)
        response.headers['X-Sheets-Updated'] = str(sheets_updated)
        response.headers['X-Files-Processed'] = str(len(saved_files))
        response.headers['X-Log'] = '%0A'.join(log_records[-15:])
        response.headers['Access-Control-Expose-Headers'] = 'X-Rows-Added,X-Sheets-Updated,X-Files-Processed,X-Log'

        return response

    except Exception as e:
        log.error(f"Processing error: {e}", exc_info=True)
        return jsonify({'error': str(e)}), 500

    finally:
        if tmp_dir and os.path.exists(tmp_dir):
            shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)

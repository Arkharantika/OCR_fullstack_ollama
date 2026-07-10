"""
Simple invoice analyzer — upload an invoice, analyze it with a local
Ollama vision model (forced to return a fixed JSON schema), save the
raw JSON for review, then build the .xlsx with plain Python code
(no LLM involved in the Excel step).

Requirements:
    pip install flask ollama pymupdf openpyxl
    Ollama running locally.

Run:
    python app.py
    then open http://127.0.0.1:5000
"""

import importlib
import subprocess
import sys

# module name -> pip package name (only differs for pymupdf/fitz)
REQUIRED_PACKAGES = {
    "flask": "flask",
    "ollama": "ollama",
    "fitz": "pymupdf",
    "openpyxl": "openpyxl",
}

for _module, _package in REQUIRED_PACKAGES.items():
    try:
        importlib.import_module(_module)
    except ImportError:
        print(f"[setup] '{_module}' not found, installing '{_package}'...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", _package])

import base64
import json
import os
import re
import time
from datetime import datetime

import fitz  # pymupdf
import ollama
from flask import (
    Flask, flash, get_flashed_messages, redirect, render_template_string,
    request, send_from_directory, url_for,
)
from openpyxl import Workbook
from openpyxl.styles import Font

app = Flask(__name__)
app.secret_key = os.urandom(24)  # only needed to flash error messages across the redirect

BASE_DIR = os.path.dirname(__file__)
RESULTS_DIR = os.path.join(BASE_DIR, "results")
EXCEL_DIR = os.path.join(BASE_DIR, "results_excel")
os.makedirs(RESULTS_DIR, exist_ok=True)
os.makedirs(EXCEL_DIR, exist_ok=True)

DEFAULT_MODEL = "qwen2.5vl:7b"

PROMPT = (
    "You are an invoice analysis assistant. Read this invoice and extract:\n"
    "- vendor (supplier name)\n"
    "- invoice_number\n"
    "- invoice_date\n"
    "- due_date\n"
    "- bill_to (customer)\n"
    "- line_items: list of {description, qty, unit_price, amount}\n"
    "- subtotal\n"
    "- tax\n"
    "- total\n"
    "- currency\n"
    "If a field is missing, write 'not found'. Do not invent values."
)

# Fixed schema so every response has the same keys — required for a
# consistent, code-driven Excel export.
RESULT_SCHEMA = {
    "type": "object",
    "properties": {
        "vendor": {"type": "string"},
        "invoice_number": {"type": "string"},
        "invoice_date": {"type": "string"},
        "due_date": {"type": "string"},
        "bill_to": {"type": "string"},
        "line_items": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "description": {"type": "string"},
                    "qty": {"type": "string"},
                    "unit_price": {"type": "string"},
                    "amount": {"type": "string"},
                },
                "required": ["description", "qty", "unit_price", "amount"],
            },
        },
        "subtotal": {"type": "string"},
        "tax": {"type": "string"},
        "total": {"type": "string"},
        "currency": {"type": "string"},
    },
    "required": [
        "vendor", "invoice_number", "invoice_date", "due_date", "bill_to",
        "line_items", "subtotal", "tax", "total", "currency",
    ],
}


def safe_slug(name):
    """Collapse a filename down to characters safe for a URL query param."""
    return re.sub(r"[^A-Za-z0-9_-]+", "_", name).strip("_") or "invoice"


def extract_pdf_image(data):
    """Return the first page of the PDF as PNG bytes."""
    with fitz.open(stream=data, filetype="pdf") as doc:
        return doc[0].get_pixmap(dpi=150).tobytes("png")


def analyze(image_bytes):
    """Ask the vision model for the invoice data, forced into RESULT_SCHEMA."""
    if not image_bytes:
        return None, "This file has no image to analyze."

    messages = [{
        "role": "user",
        "content": PROMPT,
        "images": [base64.b64encode(image_bytes).decode()],
    }]

    try:
        resp = ollama.chat(model=DEFAULT_MODEL, messages=messages, format=RESULT_SCHEMA)
        return json.loads(resp["message"]["content"]), None
    except json.JSONDecodeError as e:
        return None, f"Model returned invalid JSON: {e}"
    except Exception as e:
        return None, f"Error: {e}"


def build_excel(data, path):
    """Write invoice data to an .xlsx file. Pure code, no LLM involved."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Invoice"
    bold = Font(bold=True)

    fields = [
        ("Vendor", data.get("vendor", "")),
        ("Invoice Number", data.get("invoice_number", "")),
        ("Invoice Date", data.get("invoice_date", "")),
        ("Due Date", data.get("due_date", "")),
        ("Bill To", data.get("bill_to", "")),
        ("Subtotal", data.get("subtotal", "")),
        ("Tax", data.get("tax", "")),
        ("Total", data.get("total", "")),
        ("Currency", data.get("currency", "")),
    ]
    for label, value in fields:
        ws.append([label, value])
        ws.cell(row=ws.max_row, column=1).font = bold

    ws.append([])
    ws.append(["Description", "Qty", "Unit Price", "Amount"])
    for cell in ws[ws.max_row]:
        cell.font = bold

    for item in data.get("line_items", []):
        ws.append([
            item.get("description", ""),
            item.get("qty", ""),
            item.get("unit_price", ""),
            item.get("amount", ""),
        ])

    for col_cells in ws.columns:
        width = max((len(str(c.value)) for c in col_cells if c.value is not None), default=10)
        ws.column_dimensions[col_cells[0].column_letter].width = min(width + 2, 50)

    wb.save(path)


PAGE = """
<!doctype html>
<html>
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Invoice Analyzer</title>
  <style>
    :root {
      --accent:#4f46e5; --accent-dark:#4338ca; --green:#059669; --green-dark:#047857;
      --ink:#1e2330; --muted:#6b7280; --line:#e5e7eb; --bg-card:#ffffff;
    }
    * { box-sizing:border-box; }
    body {
      font-family: -apple-system, "Segoe UI", system-ui, sans-serif;
      margin:0; min-height:100vh; color:var(--ink);
      background: radial-gradient(1200px 600px at 10% -10%, #eef2ff 0%, transparent 60%),
                  radial-gradient(1000px 500px at 110% 10%, #ecfdf5 0%, transparent 55%),
                  #f5f6fa;
      display:flex; justify-content:center; padding:3rem 1.25rem;
    }
    .container { width:100%; max-width:560px; }

    .brand { display:flex; align-items:center; gap:.6rem; margin-bottom:1.6rem; }
    .brand .logo {
      width:38px; height:38px; border-radius:10px; display:flex; align-items:center;
      justify-content:center; font-size:1.2rem;
      background:linear-gradient(135deg, var(--accent), #818cf8); box-shadow:0 4px 10px rgba(79,70,229,.25);
    }
    .brand h1 { font-size:1.25rem; margin:0; }
    .brand p { margin:0; font-size:.8rem; color:var(--muted); }

    .card {
      background:var(--bg-card); border-radius:16px; padding:1.5rem;
      box-shadow:0 1px 2px rgba(16,24,40,.04), 0 8px 24px rgba(16,24,40,.06);
      border:1px solid var(--line);
    }
    .card + .card { margin-top:1.25rem; }

    label { display:block; margin-bottom:.5rem; font-weight:600; font-size:.9rem; }

    .dropzone {
      border:1.5px dashed #c7ccdb; border-radius:12px; padding:1.5rem 1rem;
      text-align:center; cursor:pointer; transition:border-color .15s, background .15s;
      position:relative;
    }
    .dropzone:hover { border-color:var(--accent); background:#fafaff; }
    .dropzone input[type=file] {
      position:absolute; inset:0; opacity:0; cursor:pointer; width:100%; height:100%;
    }
    .dropzone .icon { font-size:1.6rem; margin-bottom:.35rem; }
    .dropzone .hint { font-size:.8rem; color:var(--muted); margin-top:.2rem; }
    .dropzone .filename { font-weight:600; font-size:.88rem; color:var(--accent-dark); word-break:break-all; }

    button[type=submit] {
      width:100%; margin-top:1.1rem; padding:.7rem 1.2rem; font-size:.95rem; font-weight:600;
      background:linear-gradient(135deg, var(--accent), var(--accent-dark)); color:#fff;
      border:none; border-radius:10px; cursor:pointer; transition:transform .1s, box-shadow .15s;
      box-shadow:0 6px 16px rgba(79,70,229,.28);
    }
    button[type=submit]:hover { box-shadow:0 8px 20px rgba(79,70,229,.36); }
    button[type=submit]:active { transform:translateY(1px); }
    button[type=submit]:disabled { opacity:.7; cursor:default; transform:none; }

    .result { animation: rise .35s ease; }
    @keyframes rise { from { opacity:0; transform:translateY(8px); } to { opacity:1; transform:none; } }

    .result-head { display:flex; align-items:center; gap:.7rem; margin-bottom:1rem; }
    .check {
      width:38px; height:38px; border-radius:50%; background:#ecfdf5; color:var(--green-dark);
      display:flex; align-items:center; justify-content:center; font-size:1.15rem; flex-shrink:0;
    }
    .result-head h2 { margin:0; font-size:1.05rem; }
    .result-head p { margin:0; font-size:.8rem; color:var(--muted); }

    .meta { display:grid; grid-template-columns:auto 1fr; gap:.4rem 1rem; font-size:.85rem; margin:0 0 1.25rem; }
    .meta dt { color:var(--muted); }
    .meta dd { margin:0; font-weight:600; text-align:right; word-break:break-all; }

    .actions { display:flex; gap:.6rem; flex-wrap:wrap; }
    .btn {
      flex:1; text-align:center; padding:.65rem 1rem; border-radius:10px; font-weight:600;
      font-size:.88rem; text-decoration:none; cursor:pointer; border:none;
      transition:transform .1s, box-shadow .15s;
    }
    .btn:active { transform:translateY(1px); }
    .btn-primary { background:linear-gradient(135deg, var(--green), var(--green-dark)); color:#fff; box-shadow:0 6px 16px rgba(5,150,105,.28); }
    .btn-secondary { background:#f3f4f6; color:var(--ink); border:1px solid var(--line); }
    .btn-secondary:hover { background:#eceef2; }

    .err-card { border-left:4px solid #dc2626; background:#fef2f2; }
    .err-card .result-head .check { background:#fee2e2; color:#dc2626; }

    .overlay {
      display:none; position:fixed; inset:0; background:rgba(245,246,250,.9); backdrop-filter:blur(2px);
      flex-direction:column; align-items:center; justify-content:center; gap:1rem; z-index:100;
    }
    .spinner {
      width:46px; height:46px; border-radius:50%;
      border:4px solid #dfe3ee; border-top-color:var(--accent); border-right-color:var(--accent);
      animation: spin .8s linear infinite;
    }
    @keyframes spin { to { transform: rotate(360deg); } }
    .overlay p { color:var(--ink); font-weight:600; font-size:.9rem; max-width:280px; text-align:center; }
  </style>
</head>
<body>
  <div class="container">
    <div class="brand">
      <div class="logo">📄</div>
      <div>
        <h1>Invoice Analyzer</h1>
        <p>Local vision model &middot; JSON + Excel output</p>
      </div>
    </div>

    <div class="card">
      <form method="post" enctype="multipart/form-data" onsubmit="showLoading()">
        <label>Invoice file</label>
        <div class="dropzone" id="dropzone">
          <input type="file" name="invoice" id="file-input" accept=".pdf,.png,.jpg,.jpeg,.webp" required
                 onchange="updateFilename(this)">
          <div class="icon">🗂️</div>
          <div id="dz-text">
            <div class="filename" id="dz-filename" style="display:none;"></div>
            <div class="hint" id="dz-hint">Click to choose a PDF, PNG or JPG</div>
          </div>
        </div>
        <button type="submit" id="submit-btn">Analyze Invoice</button>
      </form>
    </div>

    {% if error %}
      <div class="card err-card result">
        <div class="result-head">
          <div class="check">⚠️</div>
          <div>
            <h2>Couldn't analyze this file</h2>
            <p>{{ error }}</p>
          </div>
        </div>
      </div>
    {% endif %}

    {% if finished %}
      <div class="card result">
        <div class="result-head">
          <div class="check">✓</div>
          <div>
            <h2>Finished processing</h2>
            <p>Ready to review or download</p>
          </div>
        </div>
        <dl class="meta">
          <dt>Source</dt><dd>{{ source_file }}</dd>
          <dt>Model</dt><dd>{{ model }}</dd>
          <dt>Duration</dt><dd>{{ duration }}s</dd>
        </dl>
        <div class="actions">
          <a class="btn btn-secondary" href="/results/{{ json_filename }}" target="_blank" rel="noopener">View JSON</a>
          <a class="btn btn-primary" href="/results_excel/{{ excel_filename }}" download>⬇ Download Excel</a>
        </div>
      </div>
    {% endif %}
  </div>

  <div class="overlay" id="loading-overlay">
    <div class="spinner"></div>
    <p>Analyzing invoice&hellip; this can take a while on CPU/partial-GPU models.</p>
  </div>

  <script>
    function showLoading() {
      document.getElementById("loading-overlay").style.display = "flex";
      var btn = document.getElementById("submit-btn");
      btn.disabled = true;
      btn.textContent = "Analyzing...";
    }

    function updateFilename(input) {
      if (!input.files || !input.files[0]) return;
      document.getElementById("dz-filename").textContent = input.files[0].name;
      document.getElementById("dz-filename").style.display = "block";
      document.getElementById("dz-hint").textContent = "Click to choose a different file";
    }

    {% if finished or error %}
    // Strip ?r=... (or the error state) from the address bar so a plain
    // refresh afterward reloads a blank "/" instead of re-showing this result.
    window.history.replaceState(null, "", window.location.pathname);
    {% endif %}
  </script>
</body>
</html>
"""


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        upload = request.files.get("invoice")

        image = None
        if upload and upload.filename:
            data = upload.read()
            if upload.filename.lower().endswith(".pdf"):
                image = extract_pdf_image(data)
            else:
                image = data

        start = time.time()
        result, error = analyze(image)
        elapsed = time.time() - start

        if not result:
            flash(error, "error")
            return redirect(url_for("index"))

        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        base = safe_slug(os.path.splitext(os.path.basename(upload.filename))[0])
        stem = f"{base}_{stamp}"

        record = {
            "source_file": upload.filename,
            "model": DEFAULT_MODEL,
            "analyzed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "duration_seconds": round(elapsed, 1),
            "data": result,
        }

        with open(os.path.join(RESULTS_DIR, f"{stem}.json"), "w", encoding="utf-8") as f:
            json.dump(record, f, indent=2, ensure_ascii=False)

        build_excel(result, os.path.join(EXCEL_DIR, f"{stem}.xlsx"))

        # Redirect to a plain GET so refreshing the result page never
        # resubmits the upload / re-runs the model (POST/Redirect/GET).
        return redirect(url_for("index", r=stem))

    finished = json_filename = excel_filename = source_file = model = duration = None
    errors = get_flashed_messages(category_filter=["error"])
    error = errors[0] if errors else None

    stem = request.args.get("r")
    if stem and re.fullmatch(r"[A-Za-z0-9_-]+", stem):
        json_path = os.path.join(RESULTS_DIR, f"{stem}.json")
        if os.path.exists(json_path):
            with open(json_path, encoding="utf-8") as f:
                record = json.load(f)
            finished = True
            json_filename = f"{stem}.json"
            excel_filename = f"{stem}.xlsx"
            source_file = record["source_file"]
            model = record["model"]
            duration = record["duration_seconds"]

    return render_template_string(
        PAGE, finished=finished, error=error,
        json_filename=json_filename, excel_filename=excel_filename,
        source_file=source_file, model=model, duration=duration,
    )


@app.route("/results/<path:filename>")
def get_result(filename):
    return send_from_directory(RESULTS_DIR, filename, as_attachment=False)


@app.route("/results_excel/<path:filename>")
def get_excel(filename):
    return send_from_directory(EXCEL_DIR, filename, as_attachment=True)


if __name__ == "__main__":
    app.run(debug=True, port=5000)
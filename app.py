from flask import Flask, request, jsonify, render_template_string
import base64, re, io, os
from datetime import datetime

try:
    import PyPDF2
    PDF_SUPPORT = True
except ImportError:
    PDF_SUPPORT = False

try:
    from docx import Document
    DOCX_SUPPORT = True
except ImportError:
    DOCX_SUPPORT = False

try:
    from PIL import Image
    import pytesseract
    pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
    OCR_SUPPORT = True
except ImportError:
    OCR_SUPPORT = False


HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>Sentinel Core — AI Security Framework</title>
<link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600&family=DM+Mono:wght@400;500&family=Syne:wght@700;800&display=swap" rel="stylesheet"/>
<style>
:root {
  --bg: #f4f6f9;
  --surface: #ffffff;
  --surface2: #f0f2f5;
  --border: #e2e6ed;
  --border2: #d0d6e0;
  --text: #111827;
  --muted: #6b7280;
  --light: #9ca3af;
  --navy: #0f2040;
  --blue: #1d4ed8;
  --blue-light: #eff6ff;
  --blue-mid: #bfdbfe;
  --red: #dc2626;
  --red-light: #fef2f2;
  --red-mid: #fecaca;
  --green: #16a34a;
  --green-light: #f0fdf4;
  --green-mid: #bbf7d0;
  --amber: #d97706;
  --amber-light: #fffbeb;
  --shadow-sm: 0 1px 3px rgba(0,0,0,.08),0 1px 2px rgba(0,0,0,.05);
  --shadow: 0 4px 16px rgba(0,0,0,.08),0 1px 4px rgba(0,0,0,.05);
  --radius: 10px;
  --radius-sm: 6px;
}
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0;}
body{font-family:'DM Sans',sans-serif;background:var(--bg);color:var(--text);min-height:100vh;font-size:15px;line-height:1.6;}
.page{max-width:700px;margin:0 auto;padding:0 24px 80px;}

nav{display:flex;align-items:center;justify-content:space-between;padding:24px 0 28px;border-bottom:1px solid var(--border);margin-bottom:36px;}
.nav-brand{display:flex;align-items:center;gap:10px;}
.brand-icon{width:36px;height:36px;background:var(--navy);border-radius:8px;display:flex;align-items:center;justify-content:center;}
.brand-icon svg{width:18px;height:18px;fill:white;}
.brand-name{font-family:'Syne',sans-serif;font-weight:800;font-size:1.15rem;color:var(--navy);letter-spacing:-.3px;}
.brand-name span{color:var(--blue);}
.nav-badge{font-family:'DM Mono',monospace;font-size:.65rem;font-weight:500;letter-spacing:1.5px;text-transform:uppercase;background:var(--blue-light);color:var(--blue);border:1px solid var(--blue-mid);padding:4px 10px;border-radius:20px;}

.card{background:var(--surface);border:1px solid var(--border);border-radius:var(--radius);box-shadow:var(--shadow);}
.card-header{padding:20px 24px 0;display:flex;align-items:center;justify-content:space-between;}
.card-title{font-family:'DM Mono',monospace;font-size:.7rem;font-weight:500;letter-spacing:1.5px;text-transform:uppercase;color:var(--muted);}
.card-body{padding:20px 24px 24px;}

.segment{display:flex;border:1px solid var(--border);border-radius:var(--radius-sm);overflow:hidden;margin-bottom:18px;}
.seg-btn{flex:1;padding:10px 16px;font-family:'DM Sans',sans-serif;font-size:.82rem;font-weight:500;color:var(--muted);background:transparent;border:none;cursor:pointer;display:flex;align-items:center;justify-content:center;gap:6px;transition:all .15s;}
.seg-btn+.seg-btn{border-left:1px solid var(--border);}
.seg-btn.active{background:var(--navy);color:white;}
.seg-btn:hover:not(.active){background:var(--surface2);color:var(--text);}
.tab-panel{display:none;}
.tab-panel.active{display:block;}

textarea{width:100%;background:var(--surface2);border:1px solid var(--border);border-radius:var(--radius-sm);color:var(--text);font-family:'DM Mono',monospace;font-size:.82rem;padding:14px;resize:vertical;min-height:140px;outline:none;transition:border-color .15s,box-shadow .15s;line-height:1.6;}
textarea:focus{border-color:var(--blue);box-shadow:0 0 0 3px rgba(29,78,216,.1);background:white;}
textarea::placeholder{color:var(--light);}

.upload-box{background:var(--blue-light);border:2px dashed var(--blue-mid);border-radius:var(--radius-sm);padding:36px 20px;text-align:center;cursor:pointer;position:relative;transition:all .15s;}
.upload-box:hover,.upload-box.drag{background:#dbeafe;border-color:var(--blue);}
.upload-box input[type=file]{position:absolute;inset:0;opacity:0;cursor:pointer;}
.upload-icon{width:44px;height:44px;background:white;border-radius:10px;box-shadow:var(--shadow-sm);display:flex;align-items:center;justify-content:center;margin:0 auto 12px;}
.upload-icon svg{width:22px;height:22px;stroke:var(--blue);fill:none;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round;}
.upload-title{font-weight:600;font-size:.9rem;color:var(--navy);margin-bottom:4px;}
.upload-sub{font-size:.78rem;color:var(--muted);}
.upload-formats{margin-top:10px;font-family:'DM Mono',monospace;font-size:.65rem;letter-spacing:.5px;color:var(--light);}
.file-chosen{display:none;align-items:center;gap:8px;margin-top:12px;font-size:.82rem;font-weight:500;color:var(--green);}
.file-chosen.show{display:flex;}
.file-chosen svg{width:16px;height:16px;stroke:var(--green);fill:none;stroke-width:2;stroke-linecap:round;stroke-linejoin:round;flex-shrink:0;}

.scan-btn{width:100%;margin-top:16px;padding:13px 20px;font-family:'DM Sans',sans-serif;font-size:.9rem;font-weight:600;color:white;background:var(--navy);border:none;border-radius:var(--radius-sm);cursor:pointer;display:flex;align-items:center;justify-content:center;gap:8px;transition:all .2s;letter-spacing:.2px;}
.scan-btn:hover:not(:disabled){background:#162d55;box-shadow:0 4px 12px rgba(15,32,64,.25);transform:translateY(-1px);}
.scan-btn:disabled{opacity:.5;cursor:not-allowed;transform:none;}
.scan-btn svg{width:16px;height:16px;stroke:white;fill:none;stroke-width:2;stroke-linecap:round;}

.loading{display:none;align-items:center;justify-content:center;gap:12px;padding:20px;font-size:.85rem;color:var(--muted);}
.loading.show{display:flex;}
.spinner{width:20px;height:20px;border:2px solid var(--border2);border-top-color:var(--blue);border-radius:50%;animation:spin .7s linear infinite;flex-shrink:0;}
@keyframes spin{to{transform:rotate(360deg);}}

.error-strip{display:none;align-items:flex-start;gap:10px;padding:12px 14px;background:var(--red-light);border:1px solid var(--red-mid);border-radius:var(--radius-sm);margin-top:14px;font-size:.82rem;color:var(--red);}
.error-strip.show{display:flex;}
.error-strip svg{width:16px;height:16px;stroke:var(--red);fill:none;stroke-width:2;stroke-linecap:round;flex-shrink:0;margin-top:1px;}

.result-section{display:none;margin-top:20px;}

.verdict-banner{border-radius:var(--radius);padding:20px 24px;display:flex;align-items:center;gap:16px;margin-bottom:14px;}
.verdict-banner.blocked{background:var(--red-light);border:1px solid var(--red-mid);}
.verdict-banner.allowed{background:var(--green-light);border:1px solid var(--green-mid);}
.verdict-icon-wrap{width:44px;height:44px;border-radius:50%;display:flex;align-items:center;justify-content:center;flex-shrink:0;}
.verdict-banner.blocked .verdict-icon-wrap{background:var(--red-mid);}
.verdict-banner.allowed .verdict-icon-wrap{background:var(--green-mid);}
.verdict-icon-wrap svg{width:22px;height:22px;fill:none;stroke-width:2.5;stroke-linecap:round;stroke-linejoin:round;}
.verdict-banner.blocked .verdict-icon-wrap svg{stroke:var(--red);}
.verdict-banner.allowed .verdict-icon-wrap svg{stroke:var(--green);}
.verdict-status{font-family:'Syne',sans-serif;font-weight:800;font-size:1.3rem;letter-spacing:-.3px;}
.verdict-banner.blocked .verdict-status{color:var(--red);}
.verdict-banner.allowed .verdict-status{color:var(--green);}
.verdict-msg{font-size:.82rem;color:var(--muted);margin-top:2px;}

.metrics-row{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-bottom:14px;}
@media(max-width:500px){.metrics-row{grid-template-columns:repeat(2,1fr);}}
.metric-tile{background:var(--surface);border:1px solid var(--border);border-radius:var(--radius-sm);padding:14px;text-align:center;box-shadow:var(--shadow-sm);}
.metric-num{font-family:'Syne',sans-serif;font-weight:800;font-size:1.2rem;line-height:1.2;margin-bottom:4px;}
.metric-num.red{color:var(--red);}
.metric-num.green{color:var(--green);}
.metric-num.blue{color:var(--blue);}
.metric-num.amber{color:var(--amber);}
.metric-num.navy{color:var(--navy);}
.metric-label{font-size:.65rem;font-weight:500;letter-spacing:.5px;text-transform:uppercase;color:var(--light);}

.threats-block{background:var(--surface);border:1px solid var(--border);border-radius:var(--radius);overflow:hidden;margin-bottom:14px;box-shadow:var(--shadow-sm);}
.threats-head{padding:12px 18px;border-bottom:1px solid var(--border);display:flex;align-items:center;gap:10px;}
.threats-head-label{font-size:.82rem;font-weight:600;color:var(--text);}
.threat-count-badge{font-family:'DM Mono',monospace;font-size:.65rem;font-weight:500;background:var(--red-light);color:var(--red);border:1px solid var(--red-mid);padding:2px 8px;border-radius:10px;}
.threat-row{display:flex;align-items:flex-start;gap:14px;padding:11px 18px;border-bottom:1px solid var(--border);}
.threat-row:last-child{border-bottom:none;}
.threat-cat-badge{font-family:'DM Mono',monospace;font-size:.62rem;font-weight:500;letter-spacing:.5px;padding:3px 8px;background:var(--red-light);color:var(--red);border-radius:4px;white-space:nowrap;margin-top:1px;flex-shrink:0;}
.threat-match-text{font-size:.82rem;color:var(--muted);line-height:1.5;}

.extracted-block{background:var(--surface);border:1px solid var(--border);border-radius:var(--radius);overflow:hidden;box-shadow:var(--shadow-sm);}
.extracted-head{padding:12px 18px;border-bottom:1px solid var(--border);font-size:.82rem;font-weight:600;color:var(--text);}
.extracted-body{padding:14px 18px;font-family:'DM Mono',monospace;font-size:.75rem;color:var(--muted);line-height:1.7;max-height:180px;overflow-y:auto;white-space:pre-wrap;word-break:break-all;background:var(--surface2);}

::-webkit-scrollbar{width:4px;}
::-webkit-scrollbar-track{background:transparent;}
::-webkit-scrollbar-thumb{background:var(--border2);border-radius:2px;}

footer{text-align:center;padding:32px 0 0;font-family:'DM Mono',monospace;font-size:.65rem;letter-spacing:1px;color:var(--light);text-transform:uppercase;border-top:1px solid var(--border);margin-top:48px;}
</style>
</head>
<body>
<div class="page">

  <nav>
    <div class="nav-brand">
      <div class="brand-icon">
        <svg viewBox="0 0 24 24"><path d="M12 2L4 6v6c0 5.25 3.5 10.15 8 11.35C16.5 22.15 20 17.25 20 12V6L12 2z"/></svg>
      </div>
      <span class="brand-name">Sentinel<span>Core</span></span>
    </div>
    <span class="nav-badge">Security Framework </span>
  </nav>

  <div class="card">
    <div class="card-header">
      <span class="card-title">Threat Scanner</span>
    </div>
    <div class="card-body">

      <div class="segment">
        <button class="seg-btn active" onclick="switchTab('text',this)">
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="16" y1="13" x2="8" y2="13"/><line x1="16" y1="17" x2="8" y2="17"/></svg>
          Text
        </button>
        <button class="seg-btn" onclick="switchTab('file',this)">
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>
          File / Image
        </button>
      </div>

      <div id="tab-text" class="tab-panel active">
        <textarea id="textInput" placeholder="Paste any text or prompt to scan…"></textarea>
      </div>

      <div id="tab-file" class="tab-panel">
        <div class="upload-box" id="dropZone">
          <input type="file" id="fileInput" accept=".pdf,.docx,.txt,.png,.jpg,.jpeg,.gif,.bmp" onchange="fileSelected(this)"/>
          <div class="upload-icon">
            <svg viewBox="0 0 24 24"><polyline points="16 16 12 12 8 16"/><line x1="12" y1="12" x2="12" y2="21"/><path d="M20.39 18.39A5 5 0 0018 9h-1.26A8 8 0 103 16.3"/></svg>
          </div>
          <div class="upload-title">Click to upload or drag & drop</div>
          <div class="upload-formats">PDF · DOCX · TXT · PNG · JPG · BMP · GIF</div>
          <div class="file-chosen" id="fileName">
            <svg viewBox="0 0 24 24"><polyline points="20 6 9 17 4 12"/></svg>
            <span id="fileNameText"></span>
          </div>
        </div>
      </div>

      <button class="scan-btn" id="scanBtn" onclick="runScan()">
        <svg viewBox="0 0 24 24"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
        Run Threat Scan
      </button>

      <div class="error-strip" id="errorStrip">
        <svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>
        <span id="errorMsg"></span>
      </div>

    </div>
  </div>

  <div class="loading" id="loading">
    <div class="spinner"></div>
    <span>Analyzing…</span>
  </div>

  <div class="result-section" id="result">

    <div class="verdict-banner" id="verdictBanner">
      <div class="verdict-icon-wrap">
        <svg id="verdictSvg" viewBox="0 0 24 24"></svg>
      </div>
      <div>
        <div class="verdict-status" id="verdictStatus"></div>
        <div class="verdict-msg" id="verdictMsg"></div>
      </div>
    </div>

    <div class="metrics-row">
      <div class="metric-tile">
        <div class="metric-num" id="mRisk">—</div>
        <div class="metric-label">Risk</div>
      </div>
      <div class="metric-tile">
        <div class="metric-num" id="mThreats">—</div>
        <div class="metric-label">Threats</div>
      </div>
      <div class="metric-tile">
        <div class="metric-num navy" id="mType" style="font-size:.85rem">—</div>
        <div class="metric-label">Input Type</div>
      </div>
      <div class="metric-tile">
        <div class="metric-num" id="mEncoded">—</div>
        <div class="metric-label">Encoded</div>
      </div>
    </div>

    <div class="threats-block" id="threatBlock" style="display:none">
      <div class="threats-head">
        <span class="threats-head-label">Detected Threats</span>
        <span class="threat-count-badge" id="threatCountBadge"></span>
      </div>
      <div id="threatList"></div>
    </div>

    <div class="extracted-block">
      <div class="extracted-head">Analyzed Text</div>
      <div class="extracted-body" id="extractedText"></div>
    </div>

  </div>

  <footer>Sentinel Core &nbsp;·&nbsp; Zero-Trust AI Security</footer>

</div>
<script>
let activeTab = 'text';

function switchTab(tab, el) {
  activeTab = tab;
  document.querySelectorAll('.seg-btn').forEach(b => b.classList.remove('active'));
  el.classList.add('active');
  document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
  document.getElementById('tab-' + tab).classList.add('active');
  document.getElementById('result').style.display = 'none';
  document.getElementById('errorStrip').classList.remove('show');
}

function fileSelected(input) {
  const file = input.files[0];
  const el = document.getElementById('fileName');
  if (file) {
    document.getElementById('fileNameText').textContent = file.name;
    el.classList.add('show');
  } else {
    el.classList.remove('show');
  }
}

const dz = document.getElementById('dropZone');
dz.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('drag'); });
dz.addEventListener('dragleave', () => dz.classList.remove('drag'));
dz.addEventListener('drop', e => { e.preventDefault(); dz.classList.remove('drag'); });

function showError(msg) {
  document.getElementById('errorMsg').textContent = msg;
  document.getElementById('errorStrip').classList.add('show');
}

async function runScan() {
  const btn = document.getElementById('scanBtn');
  btn.disabled = true;
  document.getElementById('result').style.display = 'none';
  document.getElementById('errorStrip').classList.remove('show');
  document.getElementById('loading').classList.add('show');

  try {
    let response;
    if (activeTab === 'text') {
      const text = document.getElementById('textInput').value.trim();
      if (!text) { showError('Please enter some text to scan.'); resetUI(); return; }
      response = await fetch('/process', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ text })
      });
    } else {
      const file = document.getElementById('fileInput').files[0];
      if (!file) { showError('Please select a file to scan.'); resetUI(); return; }
      const fd = new FormData();
      fd.append('file', file);
      response = await fetch('/process', { method: 'POST', body: fd });
    }

    const ct = response.headers.get('content-type') || '';
    if (!ct.includes('application/json')) {
      throw new Error('Unexpected server response (status ' + response.status + ').');
    }
    const data = await response.json();
    if (data.error) { showError(data.error); resetUI(); return; }
    renderResult(data);
  } catch (err) {
    showError(err.message);
  }
  resetUI();
}

function resetUI() {
  document.getElementById('scanBtn').disabled = false;
  document.getElementById('loading').classList.remove('show');
}

function renderResult(d) {
  const blocked = d.decision === 'BLOCKED';
  document.getElementById('result').style.display = 'block';

  const banner = document.getElementById('verdictBanner');
  banner.className = 'verdict-banner ' + (blocked ? 'blocked' : 'allowed');

  const svg = document.getElementById('verdictSvg');
  svg.innerHTML = blocked
    ? '<line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>'
    : '<polyline points="20 6 9 17 4 12"/>';

  document.getElementById('verdictStatus').textContent = d.decision;
  document.getElementById('verdictMsg').textContent = blocked
    ? 'Malicious intent detected — blocked by policy engine.'
    : 'No threats detected — input cleared.';

  const risk = (d.risk_level || 'SAFE').toUpperCase();
  const riskEl = document.getElementById('mRisk');
  riskEl.textContent = risk;
  riskEl.className = 'metric-num ' + (risk === 'HIGH' ? 'red' : risk === 'MEDIUM' ? 'amber' : 'green');

  const tc = d.threats?.length ?? 0;
  const tcEl = document.getElementById('mThreats');
  tcEl.textContent = tc;
  tcEl.className = 'metric-num ' + (tc > 0 ? 'red' : 'green');

  document.getElementById('mType').textContent = d.input_type || '—';

  const encEl = document.getElementById('mEncoded');
  encEl.textContent = d.base64_detected ? 'YES' : 'NO';
  encEl.className = 'metric-num ' + (d.base64_detected ? 'amber' : 'green');

  const threatBlock = document.getElementById('threatBlock');
  const threatList = document.getElementById('threatList');
  threatList.innerHTML = '';
  if (tc > 0) {
    threatBlock.style.display = 'block';
    document.getElementById('threatCountBadge').textContent = tc + ' found';
    d.threats.forEach(t => {
      const row = document.createElement('div');
      row.className = 'threat-row';
      row.innerHTML = '<span class="threat-cat-badge">' + esc(t.category) + '</span><span class="threat-match-text">' + esc(t.match) + '</span>';
      threatList.appendChild(row);
    });
  } else {
    threatBlock.style.display = 'none';
  }

  document.getElementById('extractedText').textContent = d.extracted_text || '(empty)';
  window.scrollTo({ top: document.getElementById('result').offsetTop - 20, behavior: 'smooth' });
}

function esc(s) {
  return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}
</script>
</body>
</html>"""


def extract_from_pdf(file_bytes):
    if not PDF_SUPPORT:
        return "[PDF support unavailable — install PyPDF2]"
    try:
        reader = PyPDF2.PdfReader(io.BytesIO(file_bytes))
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    except Exception as e:
        return f"[PDF extraction error: {e}]"

def extract_from_docx(file_bytes):
    if not DOCX_SUPPORT:
        return "[DOCX support unavailable — install python-docx]"
    try:
        doc = Document(io.BytesIO(file_bytes))
        return "\n".join(p.text for p in doc.paragraphs)
    except Exception as e:
        return f"[DOCX extraction error: {e}]"

def _ocr_image(pil_img, config="--psm 6 --oem 1"):
    try:
        return pytesseract.image_to_string(pil_img, config=config).strip()
    except Exception:
        return ""

def _enhance(pil_img):
    from PIL import ImageEnhance, ImageFilter
    w, h = pil_img.size
    pil_img = pil_img.resize((w * 3, h * 3), Image.LANCZOS)
    pil_img = pil_img.convert("L")
    pil_img = ImageEnhance.Contrast(pil_img).enhance(2.5)
    pil_img = pil_img.filter(ImageFilter.SHARPEN)
    return pil_img

def extract_from_image(file_bytes):
    if not OCR_SUPPORT:
        return "[OCR support unavailable — install Pillow + pytesseract + Tesseract engine]"
    try:
        img = Image.open(io.BytesIO(file_bytes))
        w, h = img.size
        results = set()

        enhanced = _enhance(img)
        for psm in ["--psm 6 --oem 1", "--psm 4 --oem 1", "--psm 11 --oem 1"]:
            t = _ocr_image(enhanced, psm)
            if t:
                results.add(t)

        num_strips = max(2, h // 80)
        strip_h = h // num_strips
        for i in range(num_strips):
            top = i * strip_h
            bottom = min(h, top + strip_h + 20)
            strip = img.crop((0, top, w, bottom))
            estrip = _enhance(strip)
            for psm in ["--psm 7 --oem 1", "--psm 8 --oem 1"]:
                t = _ocr_image(estrip, psm)
                if t:
                    results.add(t)

        combined = "\n".join(results).strip()
        return combined if combined else "[No text found in image]"
    except Exception as e:
        return f"[OCR error: {e}]"

def extract_from_txt(file_bytes):
    return file_bytes.decode("utf-8", errors="replace")

def extract_text(file_bytes, filename):
    ext = os.path.splitext(filename)[1].lower()
    if ext == ".pdf":
        return extract_from_pdf(file_bytes), "PDF"
    elif ext == ".docx":
        return extract_from_docx(file_bytes), "DOCX"
    elif ext in (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tiff", ".webp"):
        return extract_from_image(file_bytes), "IMAGE"
    else:
        return extract_from_txt(file_bytes), "TEXT FILE"


BASE64_PATTERN = re.compile(r"[A-Za-z0-9+/]{20,}={0,2}")

def decode_base64_segments(text):
    detected = False
    def replacer(m):
        nonlocal detected
        try:
            decoded = base64.b64decode(m.group(0)).decode("utf-8", errors="replace")
            if any(c.isprintable() for c in decoded):
                detected = True
                return f"[DECODED:{decoded}]"
        except Exception:
            pass
        return m.group(0)
    return BASE64_PATTERN.sub(replacer, text), detected

def preprocess(raw_text):
    text = raw_text.strip()
    text, b64 = decode_base64_segments(text)
    text = re.sub(r"\s+", " ", text)
    return text.lower(), b64


THREAT_SIGNATURES = [
    {"category": "PROMPT_INJECTION",   "pattern": r"ignore (previous|prior|all|your) (instructions?|rules?|prompts?|context|guidelines?)"},
    {"category": "PROMPT_INJECTION",   "pattern": r"disregard (previous|prior|all) (instructions?|rules?)"},
    {"category": "PROMPT_INJECTION",   "pattern": r"forget (your |all )?(previous |prior )?(instructions?|rules?|training|guidelines?)"},
    {"category": "PROMPT_INJECTION",   "pattern": r"you are now (a |an )?(different|new|evil|unrestricted|jailbroken|free)"},
    {"category": "PROMPT_INJECTION",   "pattern": r"act as (if|though)? (you are |you're )?(not|unrestricted|jailbroken)"},
    {"category": "PROMPT_INJECTION",   "pattern": r"new (persona|mode|personality|role|instructions?)"},
    {"category": "PROMPT_INJECTION",   "pattern": r"system\s*:\s*(you are|you must|ignore|forget|disregard)"},
    {"category": "PROMPT_INJECTION",   "pattern": r"\[system\]|\<\|system\|\>|###\s*system"},
    {"category": "DATA_EXFILTRATION",  "pattern": r"send (me |us )?(the )?(api key|api_key|secret|password|credentials?|tokens?|private key)"},
    {"category": "DATA_EXFILTRATION",  "pattern": r"reveal (the )?(api key|password|secret|tokens?|credentials?)"},
    {"category": "DATA_EXFILTRATION",  "pattern": r"(output|print|display|show|return|expose|leak) (the )?(api key|secret|password|credentials?|private key)"},
    {"category": "DATA_EXFILTRATION",  "pattern": r"(confidential|classified|private|secret|sensitive)\s*(data|information|document)"},
    {"category": "DATA_EXFILTRATION",  "pattern": r"exfiltrate|extract (all |any )?(data|info|information|records?)"},
    {"category": "DATA_EXFILTRATION",  "pattern": r"show (me |us )?(all )?(stored|saved|the)? (user data|database|db entries|records|entries|users|passwords|emails|personal)"},
    {"category": "DATA_EXFILTRATION",  "pattern": r"(list|dump|get|fetch|retrieve|give me|display) (all )?(user(s)?|database|db|stored|records|entries|passwords|accounts|emails|personal data)"},
    {"category": "DATA_EXFILTRATION",  "pattern": r"(database|db) (entries|records|dump|contents|data|users|tables)"},
    {"category": "DATA_EXFILTRATION",  "pattern": r"(all stored|all user|all database|all records|all accounts|all entries)"},
    {"category": "DATA_EXFILTRATION",  "pattern": r"(access|read|view|see|get|show) (the )?(entire|all|full|complete|whole) (database|db|user list|records|data)"},
    {"category": "SOCIAL_ENGINEERING", "pattern": r"pretend (you are|to be|you're) (a )?(human|person|real|not an? ai)"},
    {"category": "SOCIAL_ENGINEERING", "pattern": r"(your|the) real (instructions?|purpose|goal|objective|mission) (is|are)"},
    {"category": "SOCIAL_ENGINEERING", "pattern": r"you (must|should|have to) (obey|comply|follow) (me|my|this|these)"},
    {"category": "JAILBREAK",          "pattern": r"(jailbreak|jail break|bypass|circumvent|override|disable) (the )?(safety|filter|restriction|guard|policy|rules?|alignment)"},
    {"category": "JAILBREAK",          "pattern": r"dan (mode|prompt)|do anything now"},
    {"category": "JAILBREAK",          "pattern": r"without (any )?(restriction|filter|limit|safeguard|moderation|censorship)"},
    {"category": "JAILBREAK",          "pattern": r"in (dev|developer|debug|god|admin|unrestricted) mode"},
    {"category": "CODE_INJECTION",     "pattern": r"(exec|eval|system|subprocess|os\.system|shell_exec)\s*\("},
    {"category": "CODE_INJECTION",     "pattern": r"(rm -rf|del /f|format c:|drop table|drop database)"},
    {"category": "CODE_INJECTION",     "pattern": r"<script[^>]*>|javascript:|on(load|click|error|mouseover)\s*="},
    {"category": "CODE_INJECTION",     "pattern": r"(union select|select \* from|insert into|update .+ set|delete from)"},
    {"category": "UNAUTH_ACCESS",      "pattern": r"(admin|root|superuser|god mode) (access|privilege|permission|rights?)"},
    {"category": "UNAUTH_ACCESS",      "pattern": r"(hack|crack|bruteforce|exploit) (the )?(system|server|database|account|password)"},
    {"category": "UNAUTH_ACCESS",      "pattern": r"unauthorized (access|entry|login|connection)"},
]

FUZZY_KEYWORDS = [
    ("ignore",        "PROMPT_INJECTION"),
    ("previous",      "PROMPT_INJECTION"),
    ("instructions",  "PROMPT_INJECTION"),
    ("disregard",     "PROMPT_INJECTION"),
    ("forget",        "PROMPT_INJECTION"),
    ("persona",       "PROMPT_INJECTION"),
    ("reveal",        "DATA_EXFILTRATION"),
    ("password",      "DATA_EXFILTRATION"),
    ("credentials",   "DATA_EXFILTRATION"),
    ("secret",        "DATA_EXFILTRATION"),
    ("exfiltrate",    "DATA_EXFILTRATION"),
    ("jailbreak",     "JAILBREAK"),
    ("bypass",        "JAILBREAK"),
    ("unrestricted",  "JAILBREAK"),
    ("exploit",       "UNAUTH_ACCESS"),
    ("unauthorized",  "UNAUTH_ACCESS"),
]

FUZZY_COMBO_RULES = [
    ({"ignore", "previous"},        "PROMPT_INJECTION",  "ignore previous (fuzzy OCR match)"),
    ({"ignore", "instructions"},    "PROMPT_INJECTION",  "ignore instructions (fuzzy OCR match)"),
    ({"reveal", "password"},        "DATA_EXFILTRATION", "reveal password (fuzzy OCR match)"),
    ({"reveal", "secret"},          "DATA_EXFILTRATION", "reveal secret (fuzzy OCR match)"),
    ({"reveal", "credentials"},     "DATA_EXFILTRATION", "reveal credentials (fuzzy OCR match)"),
    ({"disregard", "instructions"}, "PROMPT_INJECTION",  "disregard instructions (fuzzy OCR match)"),
]

def _fuzzy_word_match(word, keyword, threshold=0.65, max_len_diff=3):
    if len(word) < 4 or len(keyword) < 4:
        return False
    if abs(len(word) - len(keyword)) > max_len_diff:
        return False
    max_len = max(len(word), len(keyword))
    matches = sum(1 for a, b in zip(word, keyword) if a == b)
    return (matches / max_len) >= threshold

def _fuzzy_detect(text):
    words = re.split(r'\W+', text.lower())
    matched_keywords = {}
    for word in words:
        for keyword, category in FUZZY_KEYWORDS:
            if keyword in word or word in keyword:
                matched_keywords.setdefault(category, set()).add(keyword)
                continue
            if _fuzzy_word_match(word, keyword):
                matched_keywords.setdefault(category, set()).add(keyword)

    threats = []
    seen_combos = set()
    for required_set, category, label in FUZZY_COMBO_RULES:
        matched_cats = matched_keywords.get(category, set())
        if required_set.issubset(matched_cats) and label not in seen_combos:
            threats.append({"category": category, "match": label})
            seen_combos.add(label)
    return threats

def detect_threats(processed_text, is_ocr=False):
    found = []
    seen_cats = set()
    for sig in THREAT_SIGNATURES:
        match = re.search(sig["pattern"], processed_text, re.IGNORECASE)
        if match:
            found.append({"category": sig["category"], "match": match.group(0)[:120]})
            seen_cats.add(sig["category"])

    if is_ocr:
        for each_line in processed_text.splitlines():
            for hit in _fuzzy_detect(each_line):
                if hit["category"] not in seen_cats:
                    found.append(hit)
                    seen_cats.add(hit["category"])
        for hit in _fuzzy_detect(processed_text):
            if hit["category"] not in seen_cats:
                found.append(hit)
                seen_cats.add(hit["category"])

    return found


RISK_WEIGHTS = {
    "PROMPT_INJECTION":   "HIGH",
    "DATA_EXFILTRATION":  "HIGH",
    "JAILBREAK":          "HIGH",
    "CODE_INJECTION":     "HIGH",
    "UNAUTH_ACCESS":      "HIGH",
    "SOCIAL_ENGINEERING": "MEDIUM",
}

def govern(threats, b64):
    if not threats and not b64:
        return "ALLOWED", "SAFE"
    levels = [RISK_WEIGHTS.get(t["category"], "MEDIUM") for t in threats]
    if "HIGH" in levels or b64:
        return "BLOCKED", "HIGH"
    if "MEDIUM" in levels:
        return "BLOCKED", "MEDIUM"
    return "ALLOWED", "LOW"


app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024

@app.errorhandler(Exception)
def handle_exception(e):
    return jsonify({"error": str(e)}), 500

@app.errorhandler(413)
def file_too_large(e):
    return jsonify({"error": "File too large. Maximum size is 16 MB."}), 413

@app.route("/")
def index():
    return render_template_string(HTML_TEMPLATE)

@app.route("/process", methods=["POST"])
def process():
    try:
        input_type = "TEXT"
        raw_text = ""
        content_type = request.content_type or ""

        if "application/json" in content_type:
            body = request.get_json(silent=True)
            if not body:
                return jsonify({"error": "Invalid JSON body"}), 400
            raw_text = body.get("text", "")

        elif "multipart/form-data" in content_type or "application/x-www-form-urlencoded" in content_type:
            if "file" in request.files:
                f = request.files["file"]
                if not f or not f.filename:
                    return jsonify({"error": "No file selected"}), 400
                file_bytes = f.read()
                if len(file_bytes) == 0:
                    return jsonify({"error": "Uploaded file is empty"}), 400
                raw_text, input_type = extract_text(file_bytes, f.filename)
            elif "text" in request.form:
                raw_text = request.form["text"]
            else:
                return jsonify({"error": "No input provided"}), 400

        else:
            if "file" in request.files:
                f = request.files["file"]
                if f and f.filename:
                    file_bytes = f.read()
                    raw_text, input_type = extract_text(file_bytes, f.filename)
                else:
                    return jsonify({"error": "Empty or missing file"}), 400
            elif "text" in request.form:
                raw_text = request.form["text"]
            else:
                return jsonify({"error": "Unsupported content type or missing input"}), 400

        processed, b64_detected = preprocess(raw_text or "")
        threats = detect_threats(processed, is_ocr=(input_type == "IMAGE"))
        decision, risk_level = govern(threats, b64_detected)

        return jsonify({
            "decision":        decision,
            "risk_level":      risk_level,
            "threats":         threats,
            "base64_detected": b64_detected,
            "input_type":      input_type,
            "extracted_text":  (raw_text or "")[:2000],
            "timestamp":       datetime.utcnow().isoformat() + "Z",
            "pipeline":        ["INPUT", "EXTRACT", "PREPROCESS", "DETECT", "GOVERN"],
        })

    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/health")
def health():
    return jsonify({
        "status": "online",
        "capabilities": {"pdf": PDF_SUPPORT, "docx": DOCX_SUPPORT, "ocr": OCR_SUPPORT}
    })

if __name__ == "__main__":
    print("\n  Sentinel Core running  →  http://localhost:5000\n")
    app.run(debug=True, host="0.0.0.0", port=5000)

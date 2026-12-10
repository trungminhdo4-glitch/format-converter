"""Zero-dependency offline local web UI for format_convert (127.0.0.1 only).

Start via:
  python format_convert.py --ui [--port 8765] [--open]
  python format_convert_ui.py [--port 8765] [--open]
"""
import argparse
import base64
import json
import re
import tempfile
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlsplit

import format_convert

MAX_UPLOAD_BYTES = 50 * 1024 * 1024  # 50 MiB safety limit for HTTP JSON request body
MAX_DECODED_BYTES = 40 * 1024 * 1024  # 40 MiB total decoded upload limit
MAX_UPLOAD_FILES = 50
ALLOWED_BIND_HOSTS = frozenset({"127.0.0.1", "localhost", "::1"})
_UNSAFE_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


class PayloadTooLargeError(ValueError):
    """Raised when an HTTP request body exceeds MAX_UPLOAD_BYTES."""


class UnsupportedMediaTypeError(ValueError):
    """Raised when a POST request does not use application/json."""


INDEX_HTML = r"""<!DOCTYPE html>
<html lang="de">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Format Converter — Offline UI</title>
<style>
  :root {
    --bg: #0f172a; --card: #1e293b; --muted: #94a3b8; --text: #f1f5f9;
    --border: #334155; --accent: #38bdf8; --accent-hover: #0ea5e9;
    --ok: #22c55e; --warn: #f59e0b; --err: #ef4444; --info: #60a5fa;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0; font-family: system-ui, -apple-system, Segoe UI, Roboto, sans-serif;
    background: var(--bg); color: var(--text); line-height: 1.5;
  }
  header {
    padding: 1rem 1.5rem; border-bottom: 1px solid var(--border);
    display: flex; justify-content: space-between; align-items: center; gap: 0.75rem; flex-wrap: wrap;
  }
  header h1 { margin: 0; font-size: 1.2rem; }
  header span { color: var(--muted); font-size: 0.85rem; }
  main { max-width: 1020px; margin: 1.5rem auto; padding: 0 1rem 3rem; }
  .intro { color: var(--muted); font-size: 0.9rem; margin: 0 0 1rem; }
  details.matrix-box {
    background: var(--card); border: 1px solid var(--border);
    border-radius: 8px; padding: 0.7rem 1rem; margin-bottom: 1rem; font-size: 0.86rem;
  }
  details.matrix-box summary { cursor: pointer; font-weight: 600; color: var(--accent); }
  .matrix-grid {
    display: grid; grid-template-columns: repeat(auto-fill, minmax(220px, 1fr));
    gap: 0.45rem 0.9rem; margin-top: 0.65rem;
  }
  .matrix-item { background: #0b1220; border: 1px solid var(--border); border-radius: 6px; padding: 0.35rem 0.6rem; }
  .matrix-item strong { color: var(--accent); }
  .tabs { display: flex; gap: 0.5rem; margin-bottom: 1rem; flex-wrap: wrap; }
  .tab {
    background: var(--card); color: var(--muted); border: 1px solid var(--border);
    padding: 0.55rem 1rem; border-radius: 6px; cursor: pointer; font-weight: 600;
  }
  .tab.active { color: var(--bg); background: var(--accent); border-color: var(--accent); }
  .panel { display: none; }
  .panel.active { display: block; }
  .card {
    background: var(--card); border: 1px solid var(--border);
    border-radius: 8px; padding: 1.2rem; margin-bottom: 1rem;
  }
  .card h2 { margin: 0 0 0.8rem; font-size: 1rem; color: var(--accent); }
  .row { display: flex; flex-wrap: wrap; gap: 0.8rem; align-items: flex-end; margin-bottom: 0.8rem; }
  label { display: flex; flex-direction: column; gap: 0.3rem; font-size: 0.85rem; color: var(--muted); }
  input[type="text"], select, textarea {
    background: #0b1220; color: var(--text); border: 1px solid var(--border);
    border-radius: 6px; padding: 0.5rem 0.65rem; font-size: 0.9rem;
  }
  textarea { width: 100%; min-height: 90px; font-family: ui-monospace, Consolas, monospace; }
  .dropzone {
    border: 2px dashed var(--border); border-radius: 8px; padding: 1.4rem;
    text-align: center; cursor: pointer; transition: border-color 0.15s;
    margin-bottom: 0.8rem;
  }
  .dropzone.drag { border-color: var(--accent); background: rgba(56,189,248,0.08); }
  :focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; }
  button {
    background: var(--accent); color: #082f49; border: none; border-radius: 6px;
    padding: 0.55rem 1rem; font-weight: 700; cursor: pointer; font-size: 0.9rem;
  }
  button:hover:not(:disabled) { background: var(--accent-hover); }
  button:disabled { opacity: 0.5; cursor: not-allowed; }
  button.secondary { background: #334155; color: var(--text); }
  button.secondary:hover:not(:disabled) { background: #475569; }
  .diag {
    padding: 0.5rem 0.75rem; border-radius: 6px; margin-bottom: 0.45rem;
    font-size: 0.88rem; border-left: 4px solid var(--info); background: rgba(96,165,250,0.1);
  }
  .diag.warning { border-left-color: var(--warn); background: rgba(245,158,11,0.12); }
  .diag.error { border-left-color: var(--err); background: rgba(239,68,68,0.14); }
  .diag.ok { border-left-color: var(--ok); background: rgba(34,197,94,0.12); }
  table { width: 100%; border-collapse: collapse; font-size: 0.85rem; overflow-x: auto; display: block; }
  th, td { border: 1px solid var(--border); padding: 0.4rem 0.55rem; text-align: left; white-space: pre-wrap; }
  th { background: #0b1220; color: var(--accent); }
  pre {
    background: #0b1220; padding: 0.75rem; border-radius: 6px; overflow-x: auto;
    font-size: 0.84rem; margin: 0; border: 1px solid var(--border);
  }
  .meta-pills { display: flex; flex-wrap: wrap; gap: 0.4rem; margin-bottom: 0.8rem; }
  .pill {
    background: #0b1220; border: 1px solid var(--border); border-radius: 999px;
    padding: 0.2rem 0.65rem; font-size: 0.8rem; color: var(--text);
  }
  .inline-check { flex-direction: row; align-items: center; gap: 0.4rem; cursor: pointer; }
  .hint { color: var(--muted); font-size: 0.82rem; margin: 0.35rem 0 0.75rem; }
  .status-bar { font-size: 0.86rem; color: var(--accent); min-height: 1.3em; margin-top: 0.4rem; }
  @media (max-width: 640px) {
    header { padding: 0.85rem 1rem; }
    .row { flex-direction: column; align-items: stretch; }
    .row > * { width: 100%; }
  }
</style>
</head>
<body>
<header>
  <h1>Format Converter</h1>
  <span>Offline &bull; Fail-Closed &bull; 127.0.0.1</span>
</header>
<main>
  <p class="intro">
    Konvertiert Tabellen, Texte, Bilder und PDFs vollstaendig lokal ohne Internetzugriff — mit Vorschau und expliziten Warnungen vor moeglichem Datenverlust.
  </p>

  <details class="matrix-box">
    <summary>Unterstuetzte Formate &amp; Grenzen anzeigen</summary>
    <div id="matrixGrid" class="matrix-grid"></div>
    <p id="refusedNote" class="hint"></p>
  </details>

  <div class="tabs" role="tablist" aria-label="Konvertierungsmodus">
    <button id="tabBtnSingle" class="tab active" role="tab" aria-selected="true" aria-controls="tab-single" data-tab="single" type="button">Vorschau &amp; Konvertieren</button>
    <button id="tabBtnBatch" class="tab" role="tab" aria-selected="false" aria-controls="tab-batch" data-tab="batch" type="button">Batch-Konvertierung</button>
  </div>

  <section id="tab-single" class="panel active" role="tabpanel" aria-labelledby="tabBtnSingle">
    <div class="card">
      <h2>1. Datei(en) auswaehlen</h2>
      <div id="dropzone" class="dropzone" tabindex="0" role="button" aria-label="Dateien auswaehlen oder hierher ziehen">
        Dateien hierher ziehen, klicken oder Enter druecken (mehrere Bilder/PDFs zum Zusammenfuehren moeglich)
        <input id="fileInput" type="file" multiple style="display:none">
      </div>
      <div id="fileList" class="meta-pills"></div>
      <div id="selectionHint" class="hint" aria-live="polite"></div>
      <div class="row">
        <label style="min-width:140px">Zielformat
          <select id="targetFormat"></select>
        </label>
        <label id="sheetWrap" style="min-width:180px;display:none">XLSX-Blatt
          <select id="sheetSelect"></select>
        </label>
        <label class="inline-check">
          <input id="singleAudit" type="checkbox" checked> Roundtrip-Audit (Tabellen)
        </label>
        <button id="btnInspect" class="secondary" type="button">Pruefen &amp; Vorschau</button>
        <button id="btnConvert" type="button">Konvertieren &amp; Herunterladen</button>
        <button id="btnClear" class="secondary" type="button" style="display:none">Auswahl leeren</button>
      </div>
      <div id="singleProgress" class="status-bar" aria-live="polite"></div>
    </div>

    <div id="inspectCard" class="card" style="display:none">
      <h2>2. Inspektion, Vorschau &amp; Datenintegritaet</h2>
      <div id="inspectMeta" class="meta-pills"></div>
      <div id="inspectDiags" aria-live="polite"></div>
      <div id="inspectPreview"></div>
    </div>

    <div id="convertStatus" class="card" style="display:none">
      <h2>3. Ergebnis</h2>
      <div id="convertResult" aria-live="polite"></div>
    </div>
  </section>

  <section id="tab-batch" class="panel" role="tabpanel" aria-labelledby="tabBtnBatch">
    <div class="card">
      <h2>Batch-Konvertierung (lokale Dateipfade)</h2>
      <p class="hint">
        Atomizitaet pro Datei: Jede Datei wird einzeln ueber eine temporaere Datei atomar geschrieben. Schlaegt eine spaetere Datei fehl, bleiben bereits erfolgreich konvertierte Dateien erhalten und die fehlerhafte Datei hinterlaesst keine Teildatei.
      </p>
      <label style="margin-bottom:0.8rem">Eingabedateien (ein absoluter Pfad pro Zeile)
        <textarea id="batchPaths" placeholder="C:\Pfad\zur\datei1.csv&#10;C:\Pfad\zur\datei2.json"></textarea>
      </label>
      <div class="row">
        <label style="flex:1;min-width:240px">Zielverzeichnis
          <input id="batchOutDir" type="text" placeholder="C:\Pfad\zum\ausgabeordner">
        </label>
        <label style="min-width:130px">Zielformat
          <select id="batchTarget">
            <option value=".json">.json</option>
            <option value=".csv">.csv</option>
            <option value=".xlsx">.xlsx</option>
            <option value=".pdf">.pdf</option>
            <option value=".md">.md</option>
            <option value=".txt">.txt</option>
            <option value=".docx">.docx</option>
          </select>
        </label>
        <label class="inline-check">
          <input id="batchOverwrite" type="checkbox"> Ueberschreiben (--overwrite)
        </label>
        <label class="inline-check">
          <input id="batchFailFast" type="checkbox"> Bei erstem Fehler stoppen (--fail-fast)
        </label>
        <button id="btnBatch" type="button">Batch starten</button>
      </div>
      <div id="overwriteWarn" class="diag warning" style="display:none">
        Achtung: Bestehende Zieldateien im Zielverzeichnis werden bei aktivem --overwrite nach erfolgreicher Konvertierung ersetzt. Bei fehlerhaften Quellen bleiben bestehende Zieldateien unberuehrt.
      </div>
      <div id="batchProgress" class="status-bar" aria-live="polite"></div>
    </div>
    <div id="batchResultCard" class="card" style="display:none">
      <h2>Batch-Ergebnis</h2>
      <div id="batchSummary" class="meta-pills"></div>
      <div id="batchTable" aria-live="polite"></div>
    </div>
  </section>
</main>
<script>
let matrix = {};
let selectedFiles = [];

function formatBytes(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function addPill(container, text) {
  const span = document.createElement('span');
  span.className = 'pill';
  span.textContent = text;
  container.appendChild(span);
}

document.querySelectorAll('.tab').forEach(btn => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.tab').forEach(b => {
      b.classList.remove('active');
      b.setAttribute('aria-selected', 'false');
    });
    document.querySelectorAll('.panel').forEach(p => p.classList.remove('active'));
    btn.classList.add('active');
    btn.setAttribute('aria-selected', 'true');
    document.getElementById('tab-' + btn.dataset.tab).classList.add('active');
  });
});

async function loadMatrix() {
  try {
    const res = await fetch('/api/matrix');
    const data = await res.json();
    matrix = data.inputs || {};
    const grid = document.getElementById('matrixGrid');
    grid.innerHTML = '';
    Object.keys(matrix).sort().forEach(ext => {
      const item = document.createElement('div');
      item.className = 'matrix-item';
      const strong = document.createElement('strong');
      strong.textContent = ext;
      item.appendChild(strong);
      item.appendChild(document.createTextNode(' -> ' + matrix[ext].join(', ')));
      grid.appendChild(item);
    });
    const refused = data.refused || [];
    document.getElementById('refusedNote').textContent =
      'Ausgenommen (fail-closed): ' + refused.join(', ') + ' | Upload-Limit: 50 MiB';
  } catch (err) {
    document.getElementById('refusedNote').textContent = 'Matrix konnte nicht geladen werden: ' + err.message;
  }
}
loadMatrix();

const dropzone = document.getElementById('dropzone');
const fileInput = document.getElementById('fileInput');
dropzone.addEventListener('click', () => fileInput.click());
dropzone.addEventListener('keydown', e => {
  if (e.key === 'Enter' || e.key === ' ') {
    e.preventDefault();
    fileInput.click();
  }
});
dropzone.addEventListener('dragover', e => { e.preventDefault(); dropzone.classList.add('drag'); });
dropzone.addEventListener('dragleave', () => dropzone.classList.remove('drag'));
dropzone.addEventListener('drop', e => {
  e.preventDefault(); dropzone.classList.remove('drag');
  setFiles(Array.from(e.dataTransfer.files));
});
fileInput.addEventListener('change', () => setFiles(Array.from(fileInput.files)));

document.getElementById('btnClear').addEventListener('click', () => {
  fileInput.value = '';
  setFiles([]);
  document.getElementById('inspectCard').style.display = 'none';
  document.getElementById('convertStatus').style.display = 'none';
  document.getElementById('singleProgress').textContent = '';
});

document.getElementById('batchOverwrite').addEventListener('change', e => {
  document.getElementById('overwriteWarn').style.display = e.target.checked ? 'block' : 'none';
});

function extOf(name) {
  const i = name.lastIndexOf('.');
  return i >= 0 ? name.slice(i).toLowerCase() : '';
}

function setFiles(files) {
  selectedFiles = files;
  const list = document.getElementById('fileList');
  list.innerHTML = '';
  files.forEach(f => addPill(list, `${f.name} (${formatBytes(f.size)})`));
  document.getElementById('btnClear').style.display = files.length ? 'inline-block' : 'none';
  const sel = document.getElementById('targetFormat');
  sel.innerHTML = '';
  const hint = document.getElementById('selectionHint');
  hint.textContent = '';
  let opts = [];
  if (files.length === 1) {
    opts = matrix[extOf(files[0].name)] || [];
    if (!opts.length) {
      hint.textContent = `Dateityp ${extOf(files[0].name) || '(ohne Endung)'} wird nicht unterstuetzt.`;
    }
  } else if (files.length > 1) {
    const exts = files.map(f => extOf(f.name));
    const allImages = exts.every(e => ['.png', '.jpg', '.jpeg'].includes(e));
    const allPdfs = exts.every(e => e === '.pdf');
    if (allImages || allPdfs) {
      opts = ['.pdf'];
      hint.textContent = allImages
        ? `${files.length} Bilder werden zu einer mehrseitigen PDF zusammengefuehrt.`
        : `${files.length} PDF-Dateien werden zu einer PDF zusammengefuehrt.`;
    } else {
      opts = ['.pdf'];
      hint.textContent = 'Mehrere Dateien hier nur fuer Bilder->PDF oder PDF-Merge. Fuer mehrere Tabellen/Texte nutze den Tab "Batch-Konvertierung".';
    }
  }
  opts.forEach(o => {
    const opt = document.createElement('option');
    opt.value = o; opt.textContent = o;
    sel.appendChild(opt);
  });
  document.getElementById('sheetWrap').style.display = 'none';
  document.getElementById('btnConvert').disabled = files.length === 0;
  if (files.length > 0) runInspect();
}

function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const idx = reader.result.indexOf(',');
      resolve(idx >= 0 ? reader.result.slice(idx + 1) : reader.result);
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

async function buildUploads() {
  const uploads = [];
  for (const f of selectedFiles) {
    uploads.push({ name: f.name, content_b64: await fileToBase64(f) });
  }
  return uploads;
}

function renderDiags(container, blockers, diags) {
  container.innerHTML = '';
  (blockers || []).forEach(msg => {
    const d = document.createElement('div');
    d.className = 'diag error';
    d.textContent = 'BLOCKER: ' + msg;
    container.appendChild(d);
  });
  (diags || []).forEach(item => {
    const d = document.createElement('div');
    d.className = 'diag ' + (item.severity === 'warning' ? 'warning' : 'info');
    d.textContent = `[${item.code}] ${item.message}`;
    container.appendChild(d);
  });
  if ((!blockers || !blockers.length) && (!diags || !diags.length)) {
    const d = document.createElement('div');
    d.className = 'diag ok';
    d.textContent = 'Keine Integritaetswarnungen fuer diese Route erkannt.';
    container.appendChild(d);
  }
}

async function runInspect() {
  if (!selectedFiles.length) return;
  const prog = document.getElementById('singleProgress');
  const btnInspect = document.getElementById('btnInspect');
  const btnConvert = document.getElementById('btnConvert');
  btnInspect.disabled = true;
  btnConvert.disabled = true;
  prog.textContent = 'Pruefe Eingabedatei(en) und erstelle Vorschau...';
  try {
    const uploads = await buildUploads();
    const target = document.getElementById('targetFormat').value || null;
    const sheetSel = document.getElementById('sheetSelect');
    const sheet = document.getElementById('sheetWrap').style.display !== 'none' ? sheetSel.value : null;
    const res = await fetch('/api/inspect', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ uploads, target_format: target, sheet, preview_rows: 5 })
    });
    const data = await res.json();
    document.getElementById('inspectCard').style.display = 'block';
    const meta = document.getElementById('inspectMeta');
    meta.innerHTML = '';
    if (!res.ok) {
      renderDiags(document.getElementById('inspectDiags'), [data.error || `HTTP ${res.status}`], []);
      document.getElementById('inspectPreview').innerHTML = '';
      return;
    }
    (data.inputs || []).forEach(f => {
      if (f.encoding) addPill(meta, `Encoding: ${f.encoding}`);
      if (f.delimiter_label) addPill(meta, `Trennzeichen: ${f.delimiter_label}`);
      if (f.width) addPill(meta, `${f.name}: ${f.width}x${f.height} (${f.mode})`);
      if (f.page_count !== undefined && f.page_count !== null) addPill(meta, `${f.name}: ${f.page_count} Seite(n)`);
      if (f.sheets && f.sheets.length) {
        document.getElementById('sheetWrap').style.display = 'flex';
        sheetSel.innerHTML = '';
        f.sheets.forEach(s => {
          const opt = document.createElement('option');
          opt.value = s; opt.textContent = s;
          if (s === f.selected_sheet) opt.selected = true;
          sheetSel.appendChild(opt);
        });
      }
    });
    if (data.schema && data.schema.row_count !== undefined) {
      addPill(meta, `${data.schema.row_count} Zeilen x ${data.schema.column_count} Spalten`);
    }
    renderDiags(document.getElementById('inspectDiags'), data.blocking_errors, data.diagnostics);
    const prev = document.getElementById('inspectPreview');
    prev.innerHTML = '';
    if (data.preview && data.preview.type === 'table') {
      const tbl = document.createElement('table');
      const thead = document.createElement('thead');
      const trh = document.createElement('tr');
      data.preview.header.forEach(h => {
        const th = document.createElement('th'); th.textContent = h; trh.appendChild(th);
      });
      thead.appendChild(trh); tbl.appendChild(thead);
      const tbody = document.createElement('tbody');
      data.preview.rows.forEach(r => {
        const tr = document.createElement('tr');
        r.forEach(c => { const td = document.createElement('td'); td.textContent = c; tr.appendChild(td); });
        tbody.appendChild(tr);
      });
      tbl.appendChild(tbody); prev.appendChild(tbl);
    } else if (data.preview && data.preview.type === 'text') {
      const pre = document.createElement('pre');
      pre.textContent = data.preview.lines.join('\n');
      prev.appendChild(pre);
    }
    btnConvert.disabled = !data.can_convert;
  } catch (err) {
    document.getElementById('inspectCard').style.display = 'block';
    renderDiags(document.getElementById('inspectDiags'), ['Verbindungsfehler: ' + err.message], []);
  } finally {
    btnInspect.disabled = false;
    prog.textContent = '';
  }
}

document.getElementById('btnInspect').addEventListener('click', runInspect);
document.getElementById('targetFormat').addEventListener('change', runInspect);
document.getElementById('sheetSelect').addEventListener('change', runInspect);

document.getElementById('btnConvert').addEventListener('click', async () => {
  if (!selectedFiles.length) return;
  const prog = document.getElementById('singleProgress');
  const btnConvert = document.getElementById('btnConvert');
  btnConvert.disabled = true;
  prog.textContent = 'Konvertiere Datei(en)...';
  try {
    const uploads = await buildUploads();
    const target = document.getElementById('targetFormat').value;
    const sheetSel = document.getElementById('sheetSelect');
    const sheet = document.getElementById('sheetWrap').style.display !== 'none' ? sheetSel.value : null;
    const audit = document.getElementById('singleAudit').checked;
    const res = await fetch('/api/convert', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ uploads, target_format: target, sheet, audit })
    });
    const data = await res.json();
    document.getElementById('convertStatus').style.display = 'block';
    const box = document.getElementById('convertResult');
    box.innerHTML = '';
    if (!res.ok || data.status !== 'ok') {
      renderDiags(box, [data.error || `Konvertierung fehlgeschlagen (HTTP ${res.status})`], []);
      return;
    }
    const ok = document.createElement('div');
    ok.className = 'diag ok';
    ok.textContent = `Erfolgreich konvertiert: ${data.filename}`;
    box.appendChild(ok);
    (data.diagnostics || []).forEach(item => {
      const d = document.createElement('div');
      d.className = 'diag ' + (item.severity === 'warning' ? 'warning' : 'info');
      d.textContent = `[${item.code}] ${item.message}`;
      box.appendChild(d);
    });
    if (data.audit && data.audit.status && data.audit.status !== 'skipped') {
      const a = data.audit;
      const aDiv = document.createElement('div');
      const total = (a.summary && a.summary.total_findings) || 0;
      aDiv.className = 'diag ' + (total === 0 ? 'ok' : 'warning');
      if (total === 0) {
        aDiv.textContent = 'Roundtrip-Audit: Keine stillen Abweichungen erkannt.';
      } else {
        const cats = Object.entries((a.summary && a.summary.by_category) || {})
          .filter(([, v]) => v > 0)
          .map(([k, v]) => `${k}=${v}`)
          .join(', ');
        aDiv.textContent = `Roundtrip-Audit: ${total} Abweichung(en) erkannt (${cats})`;
      }
      box.appendChild(aDiv);
      (a.findings || []).slice(0, 10).forEach(f => {
        const fd = document.createElement('div');
        fd.className = 'diag ' + (f.severity === 'error' ? 'error' : 'warning');
        const loc = f.row > 0 ? `Zeile ${f.row}, Spalte ${f.column}` : f.column;
        fd.textContent = `[audit:${f.category}] ${loc}: ${f.message}`;
        box.appendChild(fd);
      });
    }
    const bin = atob(data.content_b64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    const blob = new Blob([bytes]);
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = data.filename; a.click();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  } catch (err) {
    document.getElementById('convertStatus').style.display = 'block';
    renderDiags(document.getElementById('convertResult'), ['Verbindungsfehler: ' + err.message], []);
  } finally {
    btnConvert.disabled = false;
    prog.textContent = '';
  }
});

document.getElementById('btnBatch').addEventListener('click', async () => {
  const paths = document.getElementById('batchPaths').value.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
  const output_dir = document.getElementById('batchOutDir').value.trim();
  const target_format = document.getElementById('batchTarget').value;
  const overwrite = document.getElementById('batchOverwrite').checked;
  const fail_fast = document.getElementById('batchFailFast').checked;
  const prog = document.getElementById('batchProgress');
  const btn = document.getElementById('btnBatch');
  btn.disabled = true;
  prog.textContent = `Konvertiere ${paths.length} Datei(en)...`;
  try {
    const res = await fetch('/api/batch', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ paths, output_dir, target_format, overwrite, fail_fast })
    });
    const data = await res.json();
    document.getElementById('batchResultCard').style.display = 'block';
    const sum = document.getElementById('batchSummary');
    sum.innerHTML = '';
    if (!res.ok || data.error) {
      renderDiags(document.getElementById('batchTable'), [data.error || `HTTP ${res.status}`], []);
      return;
    }
    addPill(sum, `Gesamt: ${data.total}`);
    addPill(sum, `OK: ${data.succeeded}`);
    addPill(sum, `Fehler: ${data.failed}`);
    addPill(sum, `Warnungen: ${data.warnings_count}`);
    const tbl = document.createElement('table');
    const thead = document.createElement('thead');
    const trh = document.createElement('tr');
    ['Eingabe', 'Status', 'Ausgabe / Details'].forEach(col => {
      const th = document.createElement('th');
      th.textContent = col;
      trh.appendChild(th);
    });
    thead.appendChild(trh);
    tbl.appendChild(thead);
    const tbody = document.createElement('tbody');
    (data.results || []).forEach(r => {
      const tr = document.createElement('tr');
      const tdIn = document.createElement('td');
      tdIn.textContent = r.input;
      const tdStatus = document.createElement('td');
      tdStatus.textContent = String(r.status || '').toUpperCase();
      const tdDetail = document.createElement('td');
      tdDetail.textContent = r.status === 'ok'
        ? r.output + (r.diagnostics && r.diagnostics.length ? ' | ' + r.diagnostics.map(d => `[${d.code}] ${d.message}`).join('; ') : '')
        : (r.error || '');
      tr.appendChild(tdIn);
      tr.appendChild(tdStatus);
      tr.appendChild(tdDetail);
      tbody.appendChild(tr);
    });
    tbl.appendChild(tbody);
    const wrap = document.getElementById('batchTable');
    wrap.innerHTML = '';
    wrap.appendChild(tbl);
  } catch (err) {
    document.getElementById('batchResultCard').style.display = 'block';
    document.getElementById('batchSummary').innerHTML = '';
    renderDiags(document.getElementById('batchTable'), ['Verbindungsfehler: ' + err.message], []);
  } finally {
    btn.disabled = false;
    prog.textContent = '';
  }
});
</script>
</body>
</html>
"""


def _is_allowed_host_header(host_header: str | None, server_port: int) -> bool:
    """Validate Host header against loopback hostnames and active server port (DNS rebinding guard)."""
    if not host_header:
        return False
    raw = host_header.strip()
    if not raw or any(ch.isspace() for ch in raw):
        return False
    parsed = urlsplit(f"http://{raw}")
    if parsed.path or parsed.query or parsed.fragment or parsed.username or parsed.password:
        return False
    hostname = (parsed.hostname or "").lower()
    if hostname not in ALLOWED_BIND_HOSTS:
        return False
    try:
        port = parsed.port
    except ValueError:
        return False
    if port is not None and port != server_port:
        return False
    return True


def _is_allowed_origin_url(origin_url: str, server_port: int) -> bool:
    """Validate an Origin or Referer URL matches this local loopback HTTP server."""
    raw = origin_url.strip()
    if not raw or raw.lower() == "null":
        return False
    parsed = urlsplit(raw)
    if parsed.scheme != "http":
        return False
    hostname = (parsed.hostname or "").lower()
    if hostname not in ALLOWED_BIND_HOSTS:
        return False
    try:
        port = parsed.port
    except ValueError:
        return False
    effective_port = 80 if port is None else port
    return effective_port == server_port


def _sanitize_upload_name(raw_name: object, idx: int) -> str:
    """Return a safe basename for an uploaded file, rejecting traversal, reserved names, and unsafe characters."""
    text = str(raw_name if raw_name is not None else f"file_{idx}")
    if "\x00" in text:
        raise ValueError("Ungueltiger Dateiname im Upload (NUL-Byte)")
    # Strip both POSIX and Windows directory components
    base = text.replace("\\", "/").rsplit("/", 1)[-1]
    if not base or not base.strip() or base.strip() in (".", ".."):
        raise ValueError("Ungueltiger Dateiname im Upload")
    if base.endswith((" ", ".")):
        raise ValueError(f"Dateiname darf nicht mit Leerzeichen oder Punkt enden: {base!r}")
    base = base.strip()
    if _UNSAFE_FILENAME_RE.search(base):
        raise ValueError(f"Ungueltige Zeichen im Dateinamen: {base!r}")
    if format_convert._is_windows_reserved_name(base):
        raise ValueError(f"Reservierter Windows-Geraetename im Upload nicht erlaubt: {base!r}")
    if len(base) > 200:
        raise ValueError("Dateiname im Upload ist zu lang")
    return base


def _materialize_uploads(uploads: list[dict], tmpdir: Path) -> list[Path]:
    if not isinstance(uploads, list) or not uploads:
        raise ValueError("uploads muss eine nicht-leere Liste sein")
    if len(uploads) > MAX_UPLOAD_FILES:
        raise ValueError(f"Zu viele Dateien im Upload (Limit: {MAX_UPLOAD_FILES})")
    resolved_tmp = tmpdir.resolve()
    paths: list[Path] = []
    total_decoded = 0
    for idx, item in enumerate(uploads):
        if not isinstance(item, dict):
            raise ValueError("Ungueltiger Upload-Eintrag")
        raw_name = _sanitize_upload_name(item.get("name", f"file_{idx}"), idx)
        content = base64.b64decode(item.get("content_b64", ""), validate=True)
        total_decoded += len(content)
        if total_decoded > MAX_DECODED_BYTES:
            raise PayloadTooLargeError(f"Uploads zu gross (Limit: {MAX_DECODED_BYTES} Bytes)")
        dest = tmpdir / f"{idx}_{raw_name}"
        if dest.resolve().parent != resolved_tmp:
            raise ValueError("Ungueltiger Zielpfad im Upload")
        dest.write_bytes(content)
        paths.append(dest)
    return paths

/* app.js — TDS 194Q Reconciliation UI Logic */

const FILES = ['purchase', 'books', 'tds'];
const fileMap = {}; // track selected files (arrays for purchase/books, single for tds)

// ── Drag & drop + click on each drop-zone ──────────────────────
FILES.forEach(id => {
  const dz   = document.getElementById(`dz-${id}`);
  const inp  = document.getElementById(id === 'tds' ? 'tds_file' : `${id}_files`);
  const fn   = document.getElementById(`fn-${id}`);
  const card = document.getElementById(`card-${id}`);

  // click anywhere in drop-zone
  dz.addEventListener('click', () => inp.click());

  // file chosen
  inp.addEventListener('change', () => {
    if (id === 'tds') {
      if (inp.files[0]) setFile(id, [inp.files[0]], fn, card);
    } else {
      if (inp.files.length > 0) setFile(id, Array.from(inp.files), fn, card);
    }
  });

  // drag events
  dz.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('dragover'); });
  dz.addEventListener('dragleave', () => dz.classList.remove('dragover'));
  dz.addEventListener('drop', e => {
    e.preventDefault(); dz.classList.remove('dragover');
    const files = Array.from(e.dataTransfer.files).filter(f => f.name.match(/\.xlsx?$/i));
    if (files.length > 0) {
      if (id === 'tds') {
        inp.files = e.dataTransfer.files;
        setFile(id, [files[0]], fn, card);
      } else {
        inp.files = e.dataTransfer.files;
        setFile(id, files, fn, card);
      }
    }
  });
});

function setFile(id, files, fnEl, card) {
  fileMap[id] = files;
  if (files.length === 1) fnEl.textContent = files[0].name;
  else fnEl.textContent = `${files.length} files selected`;
  card.classList.add('has-file');
  updateRunBtn();
}

function updateRunBtn() {
  const btn  = document.getElementById('btnRun');
  const hint = document.querySelector('.run-hint');
  const all3 = FILES.every(id => fileMap[id] && fileMap[id].length > 0);
  btn.disabled = !all3;
  hint.textContent = all3 ? 'Ready to process' : 'All 3 file types required to proceed';
}

// ── Form submit ───────────────────────────────────────────────
document.getElementById('uploadForm').addEventListener('submit', async e => {
  e.preventDefault();
  showProcessing(true);

  const data = new FormData();
  fileMap['purchase'].forEach(f => data.append('purchase_files', f));
  fileMap['books'].forEach(f => data.append('books_files', f));
  data.append('tds_file', fileMap['tds'][0]);

  // Fake step progression
  const steps = animateSteps();

  try {
    const res  = await fetch('/process', { method: 'POST', body: data });
    const json = await res.json();
    clearInterval(steps);

    if (!res.ok || json.error) {
      showProcessing(false);
      showError(json.error, json.trace);
      return;
    }

    // Mark all steps done
    document.querySelectorAll('.proc-step').forEach(s => {
      s.classList.remove('active'); s.classList.add('done');
    });

    // Short pause so user sees completion, then show results
    await sleep(500);
    showProcessing(false);
    renderResults(json);

  } catch (err) {
    clearInterval(steps);
    showProcessing(false);
    showError('Network error: ' + err.message, '');
  }
});

function animateSteps() {
  const steps = document.querySelectorAll('.proc-step');
  let i = 0;
  steps.forEach(s => { s.classList.remove('active','done'); });
  steps[0].classList.add('active');
  return setInterval(() => {
    if (i < steps.length - 1) {
      steps[i].classList.remove('active'); steps[i].classList.add('done');
      i++; steps[i].classList.add('active');
    }
  }, 900);
}

function showProcessing(on) {
  const ov = document.getElementById('processingOverlay');
  ov.hidden = !on;
  document.getElementById('btnRun').querySelector('.btn-run-inner').hidden = on;
  document.getElementById('btnRun').querySelector('.btn-run-loader').hidden = !on;
  document.getElementById('btnRun').disabled = on;
}

// ── Error display ──────────────────────────────────────────────
function showError(msg, trace) {
  const banner = document.getElementById('errorBanner');
  document.getElementById('errorMsg').textContent   = msg || 'Unknown error';
  document.getElementById('errorTrace').textContent = trace || '';
  banner.hidden = false;
  banner.scrollIntoView({ behavior: 'smooth', block: 'center' });
}

// ── Render results ─────────────────────────────────────────────
function renderResults(data) {
  const sec = document.getElementById('resultsSection');
  sec.hidden = false;
  sec.scrollIntoView({ behavior: 'smooth', block: 'start' });

  // Metrics
  const m = data.metrics;
  setText('m-purchase', m.total_purchase);
  setText('m-required', m.tds_required);
  setText('m-books',    m.tds_books);
  setText('m-26q',      m.tds_26q);
  setText('m-parties',  m.parties_liable);
  setDelta('d-books',   m.books_delta);
  setDelta('d-26q',     m.tds26q_delta);

  // Alert
  const alertRow = document.getElementById('alertRow');
  const sb = m.short_books_count, s2 = m.short_26q_count;
  if (sb > 0 || s2 > 0) {
    const parts = [];
    if (sb > 0) parts.push(`<strong>${sb}</strong> parties with short deduction in Books`);
    if (s2 > 0) parts.push(`<strong>${s2}</strong> parties with short deduction in 26Q`);
    alertRow.innerHTML = `<div class="alert-box alert-warn">⚠️ &nbsp;${parts.join(' &nbsp;·&nbsp; ')}</div>`;
  } else {
    alertRow.innerHTML = `<div class="alert-box alert-ok">✅ &nbsp;All parties with liability show adequate TDS deduction in both Books and 26Q.</div>`;
  }

  // Tables
  buildTable('table-tab1', data.tabs.tab1);
  buildTable('table-tab2', data.tabs.tab2);
  buildTable('table-tab3', data.tabs.tab3, { statusCol: 'Status', diffCol: 'Difference (₹)' });
  buildTable('table-tab4', data.tabs.tab4, { statusCol: 'Status', diffCol: 'Difference (₹)' });
  buildTable('table-tab5', data.tabs.tab5, { statusCol: 'Books Status', diffCol: 'Books Δ (₹)' });

  // DQ tables
  const dq = data.dq;
  if (dq.name_only.length === 0) {
    document.getElementById('dq-nameonly').innerHTML = '<p style="font-size:0.76rem;color:#22c55e;padding:8px 0">None — all parties matched by PAN.</p>';
  } else {
    buildTable('dq-nameonly', dq.name_only);
  }
  if (dq.no_purchase.length === 0) {
    document.getElementById('dq-nopurchase').innerHTML = '<p style="font-size:0.76rem;color:#22c55e;padding:8px 0">None.</p>';
  } else {
    buildTable('dq-nopurchase', dq.no_purchase);
  }

  // Download link
  document.getElementById('btnDownload').href = `/download/${data.token}`;
}

function setText(id, val) { document.getElementById(id).textContent = val; }
function setDelta(id, val) {
  const el = document.getElementById(id);
  el.textContent = val;
  const num = parseFloat(val.replace(/[₹,]/g, ''));
  el.className = 'metric-delta ' + (num >= 0 ? 'delta-pos' : 'delta-neg');
}

// ── Build HTML table from array of row objects ─────────────────
const NUM_COLS  = new Set(['₹','(₹)','amt','amount','purchase','liable','reqd','tds','26q','books','gross','delta','diff','Δ']);
const DIFF_COLS = new Set(['difference (₹)', 'books δ (₹)', '26q δ (₹)']);
const STATUS_COLS = new Set(['status', 'books status', '26q status']);

function buildTable(containerId, rows, opts = {}) {
  const wrap = document.getElementById(containerId);
  if (!rows || rows.length === 0) {
    wrap.innerHTML = '<p style="font-size:0.76rem;color:var(--text-muted);padding:8px 0">No data.</p>';
    return;
  }
  const cols = Object.keys(rows[0]);
  let html = '<table><thead><tr>';
  cols.forEach(c => { html += `<th>${c}</th>`; });
  html += '</tr></thead><tbody>';

  rows.forEach(row => {
    html += '<tr>';
    cols.forEach(c => {
      const val = row[c] ?? '';
      const cLow = c.toLowerCase();
      const isNum = NUM_COLS.has(cLow) || cLow.includes('(₹)') || cLow.includes('amount') || cLow.includes('purchase') || cLow.includes('tds') || cLow.includes('gross');
      const isDiff = DIFF_COLS.has(cLow) || cLow.includes('δ') || cLow.includes('difference');
      const isStatus = STATUS_COLS.has(cLow) || cLow.includes('status');

      let cls = '';
      if (isNum) cls = 'num';

      if (isDiff && typeof val === 'string') {
        const n = parseFloat(val.replace(/[,–]/g, ''));
        if (!isNaN(n) && n < 0) cls += ' diff-neg';
        else if (!isNaN(n) && n > 0) cls += ' diff-pos';
      }

      let display = val;
      if (isStatus) {
        const v = String(val);
        if      (v === 'OK')     display = `<span class="status-ok">✅ OK</span>`;
        else if (v === 'Short')  display = `<span class="status-short">⚠️ Short</span>`;
        else if (v === 'Excess') display = `<span class="status-excess">↑ Excess</span>`;
        else if (v === 'N/A')    display = `<span class="status-na">N/A</span>`;
      }

      html += `<td class="${cls.trim()}">${display}</td>`;
    });
    html += '</tr>';
  });
  html += '</tbody></table>';
  wrap.innerHTML = html;
}

// ── Tabs ──────────────────────────────────────────────────────
document.querySelectorAll('.tab-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    const target = btn.dataset.tab;
    document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
    document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
    btn.classList.add('active');
    document.getElementById(target).classList.add('active');
  });
});

// ── Reset ─────────────────────────────────────────────────────
document.getElementById('btnReset').addEventListener('click', () => {
  FILES.forEach(id => {
    delete fileMap[id];
    document.getElementById(`fn-${id}`).textContent = '';
    document.getElementById(`card-${id}`).classList.remove('has-file');
    const inp = document.getElementById(id === 'tds' ? 'tds_file' : `${id}_files`);
    inp.value = '';
  });
  document.getElementById('resultsSection').hidden = true;
  document.getElementById('errorBanner').hidden    = true;
  updateRunBtn();
  document.getElementById('uploadSection').scrollIntoView({ behavior: 'smooth' });
});

// ── Utility ───────────────────────────────────────────────────
const sleep = ms => new Promise(r => setTimeout(r, ms));

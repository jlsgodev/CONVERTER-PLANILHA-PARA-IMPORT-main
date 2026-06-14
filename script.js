'use strict';

// ============================================================
// State — single source of truth
// ============================================================
const state = {
  file:   null,
  result: null,
};

// ============================================================
// DOM references
// ============================================================
const $ = id => document.getElementById(id);

const dropZone     = $('drop-zone');
const fileInput    = $('file-input');
const fileInfo     = $('file-info');
const fileNameEl   = $('file-name');
const clearBtn     = $('clear-btn');
const modelInput   = $('model-input');
const convertBtn   = $('convert-btn');
const btnText      = $('btn-text');
const spinner      = $('spinner');
const errorMsg     = $('error-msg');
const results      = $('results');
const statTotal    = $('stat-total');
const statModels   = $('stat-models');
const statColors   = $('stat-colors');
const statAcc        = $('stat-acc');
const statAccCard    = $('stat-acc-card');
const statAccLabel   = $('stat-acc-label');
const modelsTbody    = $('models-tbody');
const accBoxesCard   = $('acc-boxes-card');
const accBoxesTbody  = $('acc-boxes-tbody');
const accCard        = $('acc-card');
const accTbody       = $('acc-tbody');
const printBtn     = $('print-btn');
const warnCard     = $('warn-card');
const warnList     = $('warn-list');
const downloadBtn  = $('download-btn');
const downloadLabel= $('download-label');
const newBtn       = $('new-btn');

// History
const historySection  = $('history-section');
const historyList     = $('history-list');
const clearHistoryBtn = $('clear-history-btn');

// Settings
const customColorsList = $('custom-colors-list');
const addColorCn     = $('add-color-cn');
const addColorEn     = $('add-color-en');
const addColorBtn    = $('add-color-btn');
const customPartsList = $('custom-parts-list');
const addPartCn      = $('add-part-cn');
const addPartEn      = $('add-part-en');
const addPartPt      = $('add-part-pt');
const addPartBtn     = $('add-part-btn');

// Preview
const previewCard      = $('preview-card');
const previewToggle    = $('preview-toggle');
const previewTableWrap = $('preview-table-wrap');
const previewTbody     = $('preview-tbody');
const previewFooter    = $('preview-footer');

// ============================================================
// Color → CSS hex map (for visual dots in results table)
// ============================================================
const COLOR_HEX = {
  'Red':                '#ef4444',
  'Green':              '#22c55e',
  'White':              '#f1f5f9',
  'Black':              '#374151',
  'Blue':               '#3b82f6',
  'Wine Red':           '#9f1239',
  'Silver Gray':        '#94a3b8',
  'Metallic Gray':      '#6b7280',
  'Orange':             '#f97316',
  'Coffee':             '#92400e',
  'Yellow':             '#eab308',
  'Black carbon fiber': '#1c1917',
  'UK Flag':            '#dc2626',
};

// ============================================================
// Storage keys
// ============================================================
const HISTORY_KEY       = 'sic-history';
const CUSTOM_COLORS_KEY = 'sic-custom-colors';
const CUSTOM_PARTS_KEY  = 'sic-custom-parts';
const MAX_HISTORY       = 5;

// ============================================================
// File validation — CC: 2
// ============================================================

function isAcceptedFile(file) {
  return file && /\.xlsx?$/i.test(file.name);
}

// ============================================================
// File selection — CC: 2
// ============================================================

function selectFile(file) {
  if (!isAcceptedFile(file)) {
    showError('Selecione um arquivo .xlsx ou .xls');
    return;
  }
  state.file = file;
  fileNameEl.textContent = file.name;
  fileInfo.classList.remove('hidden');
  dropZone.classList.add('hidden');
  convertBtn.disabled = false;
  hideError();
}

function clearFile() {
  state.file        = null;
  fileInput.value   = '';
  fileInfo.classList.add('hidden');
  dropZone.classList.remove('hidden');
  convertBtn.disabled = true;
}

// ============================================================
// Drag & Drop — CC ≤ 2
// ============================================================

function onDragOver(e) {
  e.preventDefault();
  dropZone.classList.add('drag-over');
}

function onDragLeave(e) {
  if (!dropZone.contains(e.relatedTarget)) {
    dropZone.classList.remove('drag-over');
  }
}

function onDrop(e) {
  e.preventDefault();
  dropZone.classList.remove('drag-over');
  selectFile(e.dataTransfer.files[0]);
}

// ============================================================
// Loading state — CC: 1
// ============================================================

function setLoading(on) {
  btnText.textContent     = on ? 'Processando…' : 'Converter Planilha';
  spinner.classList.toggle('hidden', !on);
  convertBtn.disabled     = on;
}

// ============================================================
// File → base64 — CC: 1
// ============================================================

function readAsBase64(file) {
  return new Promise((resolve, reject) => {
    const reader  = new FileReader();
    reader.onload = e  => resolve(e.target.result.split(',')[1]);
    reader.onerror = () => reject(new Error('Falha ao ler o arquivo'));
    reader.readAsDataURL(file);
  });
}

// ============================================================
// Custom colors / parts (localStorage) — CC ≤ 2
// ============================================================

function getCustomColors() {
  try { return JSON.parse(localStorage.getItem(CUSTOM_COLORS_KEY)) || []; }
  catch { return []; }
}

function getCustomParts() {
  try { return JSON.parse(localStorage.getItem(CUSTOM_PARTS_KEY)) || []; }
  catch { return []; }
}

function saveCustomColors(list) {
  localStorage.setItem(CUSTOM_COLORS_KEY, JSON.stringify(list));
}

function saveCustomParts(list) {
  localStorage.setItem(CUSTOM_PARTS_KEY, JSON.stringify(list));
}

function addCustomColor(cn, en) {
  if (!cn || !en) return false;
  const list = getCustomColors().filter(c => c.cn !== cn);
  list.unshift({ cn, en });
  saveCustomColors(list);
  return true;
}

function deleteCustomColor(cn) {
  saveCustomColors(getCustomColors().filter(c => c.cn !== cn));
}

function addCustomPart(cn, en, pt) {
  if (!cn || !en) return false;
  const list = getCustomParts().filter(p => p.cn !== cn);
  list.unshift({ cn, en, pt: pt || en });
  saveCustomParts(list);
  return true;
}

function deleteCustomPart(cn) {
  saveCustomParts(getCustomParts().filter(p => p.cn !== cn));
}

function customColorsToApi() {
  const obj = {};
  getCustomColors().forEach(c => { obj[c.cn] = c.en; });
  return Object.keys(obj).length ? obj : null;
}

function customPartsToApi() {
  const obj = {};
  getCustomParts().forEach(p => { obj[p.cn] = { en: p.en, pt: p.pt || p.en }; });
  return Object.keys(obj).length ? obj : null;
}

// ============================================================
// Render settings panel — CC: 2
// ============================================================

function renderSettings() {
  const colors = getCustomColors();
  customColorsList.innerHTML = colors.length === 0
    ? '<li class="custom-empty">Nenhuma cor adicionada</li>'
    : colors.map(c =>
        `<li class="custom-item">
          <span class="custom-cn">${c.cn}</span>
          <span class="custom-arrow">→</span>
          <span class="custom-en">${c.en}</span>
          <button class="btn-icon" data-del-color="${c.cn}" title="Remover">✕</button>
        </li>`
      ).join('');

  const parts = getCustomParts();
  customPartsList.innerHTML = parts.length === 0
    ? '<li class="custom-empty">Nenhuma peça adicionada</li>'
    : parts.map(p =>
        `<li class="custom-item">
          <span class="custom-cn">${p.cn}</span>
          <span class="custom-arrow">→</span>
          <span class="custom-en">${p.en}</span>
          <span class="custom-pt">${p.pt}</span>
          <button class="btn-icon" data-del-part="${p.cn}" title="Remover">✕</button>
        </li>`
      ).join('');
}

// Delegated delete events inside settings lists
document.addEventListener('click', e => {
  const delColor = e.target.dataset.delColor;
  const delPart  = e.target.dataset.delPart;
  if (delColor !== undefined) { deleteCustomColor(delColor); renderSettings(); }
  if (delPart  !== undefined) { deleteCustomPart(delPart);   renderSettings(); }
});

// ============================================================
// History (localStorage) — CC ≤ 2
// ============================================================

function getHistory() {
  try { return JSON.parse(localStorage.getItem(HISTORY_KEY)) || []; }
  catch { return []; }
}

function saveToHistory(result) {
  const entry = {
    id:       Date.now(),
    filename: result.filename,
    date:     new Date().toISOString(),
    stats:    result.stats,
    file_b64: result.file_b64,
  };
  const history = [entry, ...getHistory()].slice(0, MAX_HISTORY);
  try {
    localStorage.setItem(HISTORY_KEY, JSON.stringify(history));
  } catch {
    // quota: persist without the file binary
    const slim = history.map(({ file_b64: _, ...rest }) => rest);
    try { localStorage.setItem(HISTORY_KEY, JSON.stringify(slim)); } catch { /* ignore */ }
  }
}

function clearHistory() {
  localStorage.removeItem(HISTORY_KEY);
  renderHistory();
}

function downloadHistoryEntry(entry) {
  if (!entry.file_b64) return;
  const bytes = Uint8Array.from(atob(entry.file_b64), c => c.charCodeAt(0));
  const blob  = new Blob([bytes], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a   = Object.assign(document.createElement('a'), { href: url, download: entry.filename });
  a.click();
  URL.revokeObjectURL(url);
}

function formatHistoryDate(iso) {
  const d = new Date(iso);
  return d.toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit', year: 'numeric' })
    + ' ' + d.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });
}

function renderHistory() {
  const history = getHistory();
  historySection.classList.toggle('hidden', history.length === 0);
  if (history.length === 0) return;

  historyList.innerHTML = history.map(entry => {
    const modelNames = Object.keys(entry.stats.models).join(', ') || '—';
    return `<li class="history-item">
      <div class="history-meta">
        <span class="history-filename">${entry.filename}</span>
        <span class="history-date">${formatHistoryDate(entry.date)}</span>
      </div>
      <div class="history-info">
        <span class="history-models">${modelNames}</span>
        <span class="history-count">${entry.stats.total} scooters</span>
      </div>
      ${entry.file_b64
        ? `<button class="btn-download-sm" data-history-id="${entry.id}">⬇ Baixar</button>`
        : `<span class="history-no-file">arquivo não salvo</span>`
      }
    </li>`;
  }).join('');
}

historyList.addEventListener('click', e => {
  const btn = e.target.closest('[data-history-id]');
  if (!btn) return;
  const id    = Number(btn.dataset.historyId);
  const entry = getHistory().find(h => h.id === id);
  if (entry) downloadHistoryEntry(entry);
});

// ============================================================
// API call — CC: 2
// ============================================================

async function callAPI(fileB64, model) {
  const res  = await fetch('/api/convert', {
    method:  'POST',
    headers: { 'Content-Type': 'application/json' },
    body:    JSON.stringify({
      file:          fileB64,
      model,
      custom_colors: customColorsToApi(),
      custom_parts:  customPartsToApi(),
    }),
  });
  const data = await res.json();
  if (!res.ok) throw new Error(data.error || `Erro ${res.status}`);
  return data;
}

// ============================================================
// Main convert flow — CC: 3
// ============================================================

async function convert() {
  if (!state.file) return;
  hideError();
  setLoading(true);
  try {
    const b64    = await readAsBase64(state.file);
    const model  = modelInput.value.trim();
    state.result = await callAPI(b64, model);
    saveToHistory(state.result);
    renderHistory();
    renderResults(state.result);
  } catch (err) {
    showError(err.message);
  } finally {
    setLoading(false);
  }
}

// ============================================================
// Rendering helpers — CC ≤ 2
// ============================================================

function countUp(el, target) {                              // CC: 1
  const duration = 700;
  const start    = performance.now();
  const tick = now => {
    const t = Math.min((now - start) / duration, 1);
    el.textContent = Math.round(t * target);
    if (t < 1) requestAnimationFrame(tick);
  };
  requestAnimationFrame(tick);
}

function colorDot(name) {                                   // CC: 1
  const hex = COLOR_HEX[name] || '#9ca3af';
  return `<span class="color-dot" style="background:${hex}" title="${name}"></span>`;
}

function colorBadge(name, count) {                          // CC: 1
  return `<span class="color-badge">${colorDot(name)}${name} <strong>${count}</strong></span>`;
}

// ============================================================
// Render stat cards — CC: 2
// ============================================================

function renderStatCards(stats) {
  const allColors = new Set(
    Object.values(stats.models).flatMap(m => Object.keys(m.colors))
  );
  const hasAcc     = stats.accessories.length > 0;
  const hasAccBoxes = stats.acc_boxes && stats.acc_boxes.length > 0;

  countUp(statTotal,  stats.total);
  countUp(statModels, Object.keys(stats.models).length);
  countUp(statColors, allColors.size);

  if (hasAcc) {
    countUp(statAcc, stats.accessories.length);
    statAccLabel.textContent = 'Tipos de Peça';
    statAccCard.classList.add('has-warning');
  } else if (hasAccBoxes) {
    countUp(statAcc, stats.acc_boxes.length);
    statAccLabel.textContent = 'Caixas c/ Peças';
    statAccCard.classList.add('has-warning');
  } else {
    statAcc.textContent = '—';
    statAccLabel.textContent = 'Acessórios';
    statAccCard.classList.remove('has-warning');
  }
}

// ============================================================
// Render models table — CC: 2
// ============================================================

function renderModelsTable(models) {
  modelsTbody.innerHTML = Object.entries(models)
    .sort((a, b) => b[1].count - a[1].count)
    .map(([model, data]) => {
      const badges = Object.entries(data.colors)
        .sort((a, b) => b[1] - a[1])
        .map(([c, n]) => colorBadge(c, n))
        .join('');
      return `<tr>
        <td><span class="model-name">${model}</span></td>
        <td>${data.count}</td>
        <td>${badges}</td>
      </tr>`;
    })
    .join('');
}

// ============================================================
// Render acc-boxes table (XE-11 inline parts) — CC: 2
// ============================================================

function renderAccBoxes(accBoxes) {
  const has = accBoxes && accBoxes.length > 0;
  accBoxesCard.classList.toggle('hidden', !has);
  if (!has) return;
  accBoxesTbody.innerHTML = accBoxes
    .map(b => `<tr>
      <td><strong class="model-name">${b.box}</strong></td>
      <td class="acc-note">${b.note}</td>
    </tr>`)
    .join('');
}

// ============================================================
// Render accessories table — CC: 2
// ============================================================

function partCell(a) {                                      // CC: 2
  const translated = a.name_en && a.name_en !== a.name;
  if (!translated) return `<span class="part-unknown" title="Sem tradução">${a.name}</span>`;
  return `<span class="part-en">${a.name_en}</span><span class="part-pt">${a.name_pt}</span>`;
}

function renderAccessoriesTable(accessories) {              // CC: 2
  const hasAcc = accessories.length > 0;
  accCard.classList.toggle('hidden', !hasAcc);
  if (!hasAcc) return;
  accTbody.innerHTML = accessories
    .map(a => `<tr><td>${partCell(a)}</td><td>${a.unit}</td><td>${a.qty}</td></tr>`)
    .join('');
}

// ============================================================
// Render warnings — CC: 2
// ============================================================

function renderWarnings(warnings) {
  const hasWarn = warnings && warnings.length > 0;
  warnCard.classList.toggle('hidden', !hasWarn);
  if (!hasWarn) return;
  warnList.innerHTML = warnings
    .map(w => `<li class="warn-item"><span class="warn-bullet" aria-hidden="true">!</span>${w}</li>`)
    .join('');
}

// ============================================================
// Render preview — CC: 2
// ============================================================

function renderPreview(preview, total) {
  if (!preview || preview.length === 0) {
    previewCard.classList.add('hidden');
    return;
  }
  previewCard.classList.remove('hidden');
  previewTbody.innerHTML = preview.map(v =>
    `<tr>
      <td><span class="model-name">${v.model}</span></td>
      <td>${v.box}</td>
      <td class="vin-cell">${v.vin}</td>
      <td class="motor-cell">${v.motor}</td>
      <td>${colorDot(v.color)} ${v.color}</td>
    </tr>`
  ).join('');

  if (total > preview.length) {
    previewFooter.textContent = `Mostrando ${preview.length} de ${total} linhas`;
    previewFooter.classList.remove('hidden');
  } else {
    previewFooter.classList.add('hidden');
  }

  // Always start collapsed
  previewTableWrap.classList.add('hidden');
  previewToggle.textContent = 'Mostrar';
}

// ============================================================
// Render download button & orchestrate results — CC: 1
// ============================================================

function renderDownloadButton(filename) {
  downloadLabel.textContent = filename;
}

function renderPrintButton(stats) {                         // CC: 1
  const show = (stats.acc_boxes && stats.acc_boxes.length > 0) || stats.accessories.length > 0;
  printBtn.classList.toggle('hidden', !show);
}

function renderResults(data) {                              // CC: 1
  renderStatCards(data.stats);
  renderModelsTable(data.stats.models);
  renderAccBoxes(data.stats.acc_boxes);
  renderAccessoriesTable(data.stats.accessories);
  renderWarnings(data.stats.warnings);
  renderPreview(data.preview, data.stats.total);
  renderDownloadButton(data.filename);
  renderPrintButton(data.stats);
  results.classList.remove('hidden');
  results.scrollIntoView({ behavior: 'smooth', block: 'start' });
}

// ============================================================
// Download — CC: 1
// ============================================================

function triggerDownload() {
  if (!state.result) return;
  const bytes = Uint8Array.from(atob(state.result.file_b64), c => c.charCodeAt(0));
  const blob  = new Blob([bytes], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a   = Object.assign(document.createElement('a'), {
    href: url, download: state.result.filename,
  });
  a.click();
  URL.revokeObjectURL(url);
}

// ============================================================
// Error display — CC: 1
// ============================================================

function showError(msg) {
  errorMsg.textContent = msg;
  errorMsg.classList.remove('hidden');
}

function hideError() {
  errorMsg.classList.add('hidden');
}

// ============================================================
// Reset — CC: 1
// ============================================================

function resetAll() {
  clearFile();
  results.classList.add('hidden');
  state.result     = null;
  modelInput.value = '';
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

// ============================================================
// Keyboard: Enter/Space activates drop zone — CC: 2
// ============================================================

function onDropZoneKey(e) {
  if (e.key === 'Enter' || e.key === ' ') {
    e.preventDefault();
    fileInput.click();
  }
}

// ============================================================
// Event listeners
// ============================================================

dropZone.addEventListener('dragover',  onDragOver);
dropZone.addEventListener('dragleave', onDragLeave);
dropZone.addEventListener('drop',      onDrop);
dropZone.addEventListener('click',     () => fileInput.click());
dropZone.addEventListener('keydown',   onDropZoneKey);

fileInput.addEventListener('change',   e => selectFile(e.target.files[0]));
clearBtn.addEventListener('click',     clearFile);
convertBtn.addEventListener('click',   convert);
downloadBtn.addEventListener('click',  triggerDownload);
printBtn.addEventListener('click',     () => window.print());
newBtn.addEventListener('click',       resetAll);

clearHistoryBtn.addEventListener('click', clearHistory);

addColorBtn.addEventListener('click', () => {
  if (addCustomColor(addColorCn.value.trim(), addColorEn.value.trim())) {
    addColorCn.value = '';
    addColorEn.value = '';
    renderSettings();
  }
});
addColorCn.addEventListener('keydown', e => { if (e.key === 'Enter') addColorBtn.click(); });
addColorEn.addEventListener('keydown', e => { if (e.key === 'Enter') addColorBtn.click(); });

addPartBtn.addEventListener('click', () => {
  if (addCustomPart(addPartCn.value.trim(), addPartEn.value.trim(), addPartPt.value.trim())) {
    addPartCn.value = '';
    addPartEn.value = '';
    addPartPt.value = '';
    renderSettings();
  }
});
addPartCn.addEventListener('keydown', e => { if (e.key === 'Enter') addPartBtn.click(); });
addPartEn.addEventListener('keydown', e => { if (e.key === 'Enter') addPartBtn.click(); });
addPartPt.addEventListener('keydown', e => { if (e.key === 'Enter') addPartBtn.click(); });

previewToggle.addEventListener('click', () => {
  const hidden = previewTableWrap.classList.toggle('hidden');
  previewToggle.textContent = hidden ? 'Mostrar' : 'Ocultar';
});

// ============================================================
// PWA — Service Worker registration
// ============================================================

if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('/sw.js').catch(() => {});
  });
}

// ============================================================
// Init
// ============================================================

renderHistory();
renderSettings();

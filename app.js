/**
 * Excel Splitter – app.js
 * 100% client-side | No data leaves the browser
 * Depends on: ExcelJS 4.4.0, JSZip 3.10.1, FileSaver 2.0.5 (loaded via CDN in index.html)
 */

'use strict';

// ── State ─────────────────────────────────────────────────────────────────────
const state = {
  workbook: null,          // ExcelJS workbook parsed from the uploaded file
  originalFileName: '',    // e.g. "data.xlsx"
  selectedSheet: null,     // name of the chosen sheet
  headerRow: 1,            // 1-based row index of the header
  splitColumn: null,       // 0-based column index to split on
  splitColumnName: '',     // display name of the split column
  uniqueValues: [],        // [{value, count}, …] preview rows (for split column)
  cfUniqueValues: [],      // [{value, count}, …] unique values from the CF format column
  cfRules: [],             // [{value, matchType, color}, …]
  cfColumn: null,          // 0-based column index for conditional formatting
  cfMode: 'native',        // 'native' | 'static'
  cfEnabled: false,
  blobs: [],               // [{name, blob, rows}, …] – generated output files
};

// ── DOM refs ──────────────────────────────────────────────────────────────────
const $ = id => document.getElementById(id);

const els = {
  dropZone:        $('drop-zone'),
  fileInput:       $('file-input'),
  fileInfo:        $('file-info'),
  fileInfoName:    $('file-info-name'),
  fileInfoSize:    $('file-info-size'),

  stepCards: [
    $('card-upload'),
    $('card-configure'),
    $('card-cf'),
    $('card-process'),
    $('card-result'),
  ],

  sheetSelect:     $('sheet-select'),
  headerRowInput:  $('header-row'),
  splitColSelect:  $('split-col-select'),

  previewSection:  $('preview-section'),
  previewBody:     $('preview-body'),
  previewCount:    $('preview-count'),

  cfToggle:        $('cf-toggle'),
  cfSettings:      $('cf-settings'),
  cfColSelect:     $('cf-col-select'),
  cfModeNative:    $('cf-mode-native'),
  cfModeStatic:    $('cf-mode-static'),
  cfRulesList:     $('cf-rules-list'),
  addRuleBtn:      $('add-rule-btn'),

  splitBtn:        $('split-btn'),
  progressWrapper: $('progress-wrapper'),
  progressFill:    $('progress-fill'),
  progressPct:     $('progress-pct'),
  progressStatus:  $('progress-status'),

  resultCard:      $('card-result'),
  summaryFiles:    $('summary-files'),
  summaryRows:     $('summary-rows'),
  summaryOrig:     $('summary-orig'),
  downloadAll:     $('download-all-btn'),
  downloadList:    $('download-list'),

  alertFile:       $('alert-file'),
  alertConfigure:  $('alert-configure'),

  libError:        $('lib-error'),
};

// ── Step tracker ──────────────────────────────────────────────────────────────
const STEP_NODES = document.querySelectorAll('.step-item');
function setStep(active) {
  STEP_NODES.forEach((el, i) => {
    el.classList.toggle('active', i === active);
    el.classList.toggle('done',   i < active);
  });
}
setStep(0);

// ── Library guard ─────────────────────────────────────────────────────────────
function checkLibraries() {
  const missing = [];
  if (typeof ExcelJS === 'undefined') missing.push('ExcelJS');
  if (typeof JSZip   === 'undefined') missing.push('JSZip');
  if (typeof saveAs  === 'undefined') missing.push('FileSaver');
  if (missing.length) {
    els.libError.classList.add('visible');
    $('lib-missing-list').textContent = missing.join(', ');
    return false;
  }
  return true;
}

// ── File upload ───────────────────────────────────────────────────────────────
els.dropZone.addEventListener('dragover', e => {
  e.preventDefault();
  els.dropZone.classList.add('drag-over');
});
els.dropZone.addEventListener('dragleave', () => els.dropZone.classList.remove('drag-over'));
els.dropZone.addEventListener('drop', e => {
  e.preventDefault();
  els.dropZone.classList.remove('drag-over');
  handleFile(e.dataTransfer.files[0]);
});
els.fileInput.addEventListener('change', e => handleFile(e.target.files[0]));

function formatBytes(b) {
  if (b < 1024)      return b + ' B';
  if (b < 1048576)   return (b/1024).toFixed(1) + ' KB';
  return (b/1048576).toFixed(2) + ' MB';
}

async function handleFile(file) {
  if (!file) return;
  if (!checkLibraries()) return;

  const ext = file.name.split('.').pop().toLowerCase();
  hideAlert(els.alertFile);

  // Warn on non-xlsx files
  if (ext === 'xls') {
    showAlert(els.alertFile, 'warning',
      '⚠️ <strong>.xls format detected.</strong> Only .xlsx is fully supported. Formatting may not be preserved. Consider saving as .xlsx first.');
  } else if (ext === 'csv') {
    showAlert(els.alertFile, 'warning',
      '⚠️ <strong>.csv format detected.</strong> CSV files have no formatting. The file will be processed but no styles will be preserved.');
  } else if (ext !== 'xlsx') {
    showAlert(els.alertFile, 'danger',
      '❌ Unsupported file type. Please upload an .xlsx file.');
    return;
  }

  // Show loading state
  els.fileInfoName.textContent = '⏳ Parsing workbook…';
  els.fileInfo.classList.remove('hidden');

  try {
    const buffer = await file.arrayBuffer();
    const wb = new ExcelJS.Workbook();
    // password-protected files throw during load
    await wb.xlsx.load(buffer);

    state.workbook        = wb;
    state.originalFileName = file.name.replace(/\.xlsx?$/i, '');
    state.blobs           = [];

    els.fileInfoName.textContent = `📄 ${file.name}`;
    els.fileInfoSize.textContent = formatBytes(file.size);

    populateSheetDropdown(wb);
    $('card-configure').classList.remove('hidden');
    setStep(1);
  } catch (err) {
    console.error(err);
    if (err.message && err.message.toLowerCase().includes('password')) {
      showAlert(els.alertFile, 'danger', '🔒 This file is password-protected. Please remove the password and try again.');
    } else {
      showAlert(els.alertFile, 'danger', `❌ Failed to parse file: ${err.message}`);
    }
    els.fileInfo.classList.add('hidden');
  }
}

// ── Sheet dropdown ────────────────────────────────────────────────────────────
function populateSheetDropdown(wb) {
  els.sheetSelect.innerHTML = '';
  wb.worksheets.forEach(ws => {
    const opt = document.createElement('option');
    opt.value = ws.name;
    opt.textContent = ws.name;
    els.sheetSelect.appendChild(opt);
  });
  onSheetChange();
}

els.sheetSelect.addEventListener('change', onSheetChange);
els.headerRowInput.addEventListener('change', onHeaderChange);

function onSheetChange() {
  state.selectedSheet = els.sheetSelect.value;
  state.headerRow = parseInt(els.headerRowInput.value) || 1;
  populateColumnDropdown();
}

function onHeaderChange() {
  state.headerRow = Math.max(1, parseInt(els.headerRowInput.value) || 1);
  populateColumnDropdown();
}

function populateColumnDropdown() {
  const ws = state.workbook.getWorksheet(state.selectedSheet);
  if (!ws) return;

  const headerRowObj = ws.getRow(state.headerRow);
  els.splitColSelect.innerHTML = '<option value="">— Select column —</option>';
  els.cfColSelect.innerHTML    = '<option value="">— Select column —</option>';

  headerRowObj.eachCell({ includeEmpty: false }, (cell, colNum) => {
    const label = String(cell.value ?? `Column ${colNum}`).trim() || `Column ${colNum}`;
    const opt1 = new Option(label, colNum - 1);   // 0-based index stored
    const opt2 = new Option(label, colNum - 1);
    els.splitColSelect.appendChild(opt1);
    els.cfColSelect.appendChild(opt2);
  });

  els.previewSection.classList.add('hidden');
  hideAlert(els.alertConfigure);
}

els.splitColSelect.addEventListener('change', onSplitColumnChange);

async function onSplitColumnChange() {
  const colIdx = parseInt(els.splitColSelect.value);
  if (isNaN(colIdx)) { els.previewSection.classList.add('hidden'); return; }

  state.splitColumn     = colIdx;
  state.splitColumnName = els.splitColSelect.options[els.splitColSelect.selectedIndex].text;

  hideAlert(els.alertConfigure);
  await buildPreview();

  $('card-cf').classList.remove('hidden');
  setStep(2);
}

// ── Preview unique values ─────────────────────────────────────────────────────
async function buildPreview() {
  const ws    = state.workbook.getWorksheet(state.selectedSheet);
  const colIdx = state.splitColumn + 1;  // ExcelJS is 1-based
  const hRow   = state.headerRow;
  const counts = new Map();

  ws.eachRow({ includeEmpty: false }, (row, rowNum) => {
    if (rowNum <= hRow) return;
    const raw = row.getCell(colIdx).value;
    const key = normCellValue(raw);
    counts.set(key, (counts.get(key) || 0) + 1);
  });

  state.uniqueValues = [...counts.entries()]
    .map(([v, c]) => ({ value: v, count: c }))
    .sort((a, b) => b.count - a.count);

  renderPreview();
}

function normCellValue(val) {
  if (val === null || val === undefined || val === '') return '(Blank)';
  if (typeof val === 'object' && val.richText) return val.richText.map(r => r.text).join('');
  if (typeof val === 'object' && val.formula)  return String(val.result ?? '');
  if (val instanceof Date) return val.toISOString().slice(0, 10);
  return String(val).trim() === '' ? '(Blank)' : String(val).trim();
}

function renderPreview() {
  els.previewBody.innerHTML = '';
  state.uniqueValues.forEach(({ value, count }) => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${escHtml(value)}</td>
      <td><span class="badge-count">${count.toLocaleString()}</span></td>
    `;
    els.previewBody.appendChild(tr);
  });
  els.previewCount.textContent = `${state.uniqueValues.length} unique value(s) detected`;
  els.previewSection.classList.remove('hidden');
}

function escHtml(s) {
  return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}

// ── Conditional formatting UI ─────────────────────────────────────────────────
els.cfToggle.addEventListener('change', () => {
  state.cfEnabled = els.cfToggle.checked;
  els.cfSettings.classList.toggle('hidden', !state.cfEnabled);
});

els.cfColSelect.addEventListener('change', () => {
  const colIdx = parseInt(els.cfColSelect.value);
  if (isNaN(colIdx)) {
    state.cfColumn        = null;
    state.cfUniqueValues  = [];
    updateCfValueOptions();
    return;
  }
  state.cfColumn = colIdx;
  buildCfColumnUniqueValues(colIdx);   // scan the chosen column for its own unique values
  updateCfValueOptions();
});

/**
 * Scan the worksheet for unique values in the given 0-based column index
 * and store them in state.cfUniqueValues (sorted by frequency, descending).
 * This is separate from state.uniqueValues which belongs to the split column.
 */
function buildCfColumnUniqueValues(colIdx0) {
  const ws     = state.workbook.getWorksheet(state.selectedSheet);
  const hRow   = state.headerRow;
  const colIdx = colIdx0 + 1;  // ExcelJS is 1-based
  const counts = new Map();

  ws.eachRow({ includeEmpty: false }, (row, rowNum) => {
    if (rowNum <= hRow) return;
    const raw = row.getCell(colIdx).value;
    const key = normCellValue(raw);
    counts.set(key, (counts.get(key) || 0) + 1);
  });

  state.cfUniqueValues = [...counts.entries()]
    .map(([v, c]) => ({ value: v, count: c }))
    .sort((a, b) => b.count - a.count);
}

/** Refresh every rule's <datalist> with the CF column's unique values. */
function updateCfValueOptions() {
  document.querySelectorAll('.cf-val-datalist').forEach(dl => {
    dl.innerHTML = state.cfUniqueValues.map(uv =>
      `<option value="${escHtml(uv.value)}">`
    ).join('');
  });
}

els.addRuleBtn.addEventListener('click', addCfRule);

function addCfRule() {
  const ruleId = Date.now();
  state.cfRules.push({ id: ruleId, value: '', matchType: 'equals', color: '#fef08a' });
  renderCfRules();
}

function removeCfRule(id) {
  state.cfRules = state.cfRules.filter(r => r.id !== id);
  renderCfRules();
}

function renderCfRules() {
  els.cfRulesList.innerHTML = '';
  state.cfRules.forEach(rule => {
    const dlId = `dl-${rule.id}`;
    const div = document.createElement('div');
    div.className = 'cf-rule';
    div.dataset.id = rule.id;
    div.innerHTML = `
      <div>
        <datalist id="${dlId}" class="cf-val-datalist">
          ${state.cfUniqueValues.map(uv => `<option value="${escHtml(uv.value)}">`).join('')}
        </datalist>
        <input type="text" class="form-control cf-rule-value" list="${dlId}"
               value="${escHtml(rule.value)}" placeholder="Value to match…">
      </div>
      <select class="form-control cf-rule-match">
        <option value="equals"     ${rule.matchType==='equals'     ?'selected':''}>Equals</option>
        <option value="contains"   ${rule.matchType==='contains'   ?'selected':''}>Contains</option>
        <option value="startsWith" ${rule.matchType==='startsWith' ?'selected':''}>Starts with</option>
        <option value="endsWith"   ${rule.matchType==='endsWith'   ?'selected':''}>Ends with</option>
      </select>
      <input type="color" class="color-preview cf-rule-color" value="${rule.color}" title="Pick fill colour">
      <button class="btn btn-danger btn-sm cf-rule-delete" title="Remove rule">✕</button>
    `;
    // Events
    div.querySelector('.cf-rule-value').addEventListener('input',  e => { rule.value     = e.target.value; });
    div.querySelector('.cf-rule-match').addEventListener('change', e => { rule.matchType = e.target.value; });
    div.querySelector('.cf-rule-color').addEventListener('input',  e => { rule.color     = e.target.value; });
    div.querySelector('.cf-rule-delete').addEventListener('click', () => removeCfRule(rule.id));
    els.cfRulesList.appendChild(div);
  });
}

// ── Helpers: colour → ARGB ────────────────────────────────────────────────────
function hexToArgb(hex) {
  // "#RRGGBB" → "FFRRGGBB"
  const h = hex.replace('#','');
  return 'FF' + (h.length === 3
    ? h.split('').map(c => c+c).join('')
    : h
  ).toUpperCase();
}

function ruleMatcher(rule) {
  const v = rule.value.toLowerCase();
  switch (rule.matchType) {
    case 'equals':     return cell => String(cell).toLowerCase() === v;
    case 'contains':   return cell => String(cell).toLowerCase().includes(v);
    case 'startsWith': return cell => String(cell).toLowerCase().startsWith(v);
    case 'endsWith':   return cell => String(cell).toLowerCase().endsWith(v);
    default:           return () => false;
  }
}

// ── Sanitise filename ─────────────────────────────────────────────────────────
function sanitizeFilename(s) {
  if (!s || String(s).trim() === '' || s === '(Blank)') return 'Blank';
  return String(s)
    .replace(/[/\\?%*:|"<>]/g, '_')
    .replace(/\s+/g, '_')
    .substring(0, 80);
}

// ── Progress helpers ──────────────────────────────────────────────────────────
function setProgress(pct, msg) {
  els.progressFill.style.width = pct + '%';
  els.progressPct.textContent  = Math.round(pct) + '%';
  if (msg) els.progressStatus.textContent = msg;
}

// ── Yield to browser event loop ───────────────────────────────────────────────
function yieldToUI() { return new Promise(r => setTimeout(r, 0)); }

// ── Deep copy cell value (preserving type) ────────────────────────────────────
function copyCellValue(src, dst) {
  const v = src.value;
  if (v === null || v === undefined) { dst.value = null; return; }

  // Rich text object
  if (typeof v === 'object' && v.richText) {
    dst.value = { richText: v.richText.map(r => ({ ...r, font: r.font ? { ...r.font } : undefined, text: r.text })) };
    return;
  }

  // ── Shared formula clone ─────────────────────────────────────────────────
  // ExcelJS stores shared-formula clones as { sharedFormula: 'masterAddr', result: ... }.
  // When rows are copied selectively (not in full top-to-bottom order) the master
  // cell may not exist in the output sheet, causing:
  //   "Shared Formula master must exist above and or left of clone"
  // Fix: resolve the clone to a standalone formula using src.formula (ExcelJS
  // adjusts relative references for each clone cell automatically).
  // If resolution fails, fall back to the cached numeric/string result.
  if (typeof v === 'object' && v.sharedFormula) {
    try {
      const formula = src.formula; // ExcelJS getter – returns adjusted formula string
      if (formula) {
        dst.value = { formula, result: v.result };
      } else {
        // No formula string available – use cached result as a plain value
        dst.value = (v.result !== undefined && v.result !== null) ? v.result : null;
      }
    } catch (_) {
      dst.value = (v.result !== undefined && v.result !== null) ? v.result : null;
    }
    return;
  }

  // Regular (non-shared) formula – copy formula + cached result
  if (typeof v === 'object' && v.formula) {
    dst.value = { formula: v.formula, result: v.result };
    return;
  }
  // Date
  if (v instanceof Date) {
    dst.value = new Date(v.getTime());
    return;
  }
  // Primitive (number, string, boolean)
  dst.value = v;
}

// ── Deep copy cell style (style-copy logic) ───────────────────────────────────
/**
 * copyStyle transfers every ExcelJS style property from src to dst.
 * We deliberately clone each object to avoid shared references between
 * worksheets that would cause later mutations to affect earlier copies.
 */
function copyStyle(src, dst) {
  // numFmt – preserves leading zeros, date patterns, number formats
  if (src.numFmt) dst.numFmt = src.numFmt;

  // Font – face, size, bold, italic, colour, underline, strike
  if (src.font) dst.font = JSON.parse(JSON.stringify(src.font));

  // Fill – pattern, fgColor, bgColor, gradient
  if (src.fill) dst.fill = JSON.parse(JSON.stringify(src.fill));

  // Border – top, bottom, left, right, diagonal
  if (src.border) dst.border = JSON.parse(JSON.stringify(src.border));

  // Alignment – horizontal, vertical, wrapText, indent, rotation
  if (src.alignment) dst.alignment = JSON.parse(JSON.stringify(src.alignment));

  // Protection
  if (src.protection) dst.protection = JSON.parse(JSON.stringify(src.protection));
}

// ── Deep copy an entire row (value + style) ───────────────────────────────────
function copyRow(srcRow, dstRow) {
  srcRow.eachCell({ includeEmpty: true }, (srcCell, colNum) => {
    const dstCell = dstRow.getCell(colNum);
    copyCellValue(srcCell, dstCell);
    copyStyle(srcCell, dstCell);

    // Hyperlink
    if (srcCell.hyperlink) dstCell.hyperlink = srcCell.hyperlink;

    // Note / comment
    if (srcCell.note) dstCell.note = srcCell.note;
  });

  // Row height
  if (srcRow.height) dstRow.height = srcRow.height;

  // Hidden row
  if (srcRow.hidden) dstRow.hidden = true;
}

// ── Copy worksheet-level properties ───────────────────────────────────────────
function copySheetMeta(srcWs, dstWs) {
  // Column widths + hidden + styles
  srcWs.columns.forEach((srcCol, i) => {
    const dstCol = dstWs.getColumn(i + 1);
    if (srcCol.width)  dstCol.width  = srcCol.width;
    if (srcCol.hidden) dstCol.hidden = srcCol.hidden;
    if (srcCol.style)  dstCol.style  = JSON.parse(JSON.stringify(srcCol.style));
  });

  // Freeze panes
  if (srcWs.views && srcWs.views.length) {
    dstWs.views = JSON.parse(JSON.stringify(srcWs.views));
  }

  // Merged cells
  if (srcWs.hasMerges) {
    // ExcelJS merges stored in _merges
    const merges = srcWs['_merges'] || {};
    Object.values(merges).forEach(merge => {
      try { dstWs.mergeCells(merge.model || merge); } catch {}
    });
  }

  // Auto filter
  if (srcWs.autoFilter) dstWs.autoFilter = srcWs.autoFilter;

  // Tab color
  if (srcWs.properties && srcWs.properties.tabColor) {
    dstWs.properties.tabColor = srcWs.properties.tabColor;
  }

  // Page setup
  if (srcWs.pageSetup) dstWs.pageSetup = JSON.parse(JSON.stringify(srcWs.pageSetup));
}

// ── Apply conditional formatting rules to a cell ──────────────────────────────
function applyStaticCf(dstCell, cellText) {
  if (!state.cfEnabled || !state.cfRules.length) return;
  for (const rule of state.cfRules) {
    if (!rule.value) continue;
    const matcher = ruleMatcher(rule);
    if (matcher(cellText)) {
      const existingFill = dstCell.fill || {};
      dstCell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: hexToArgb(rule.color) },
        // preserve background colour if any
        bgColor: existingFill.bgColor || { argb: 'FFFFFFFF' },
      };
      break; // first match wins
    }
  }
}

function buildNativeCfRules(dstWs, colLetter) {
  if (!state.cfEnabled || !state.cfRules.length || state.cfMode !== 'native') return;

  state.cfRules.forEach((rule, priority) => {
    if (!rule.value) return;

    let formulaStr;
    const ref = `${colLetter}1`;  // ExcelJS needs a ref
    switch (rule.matchType) {
      case 'equals':     formulaStr = `${colLetter}1="${rule.value}"`;              break;
      case 'contains':   formulaStr = `NOT(ISERROR(SEARCH("${rule.value}",${colLetter}1)))`;  break;
      case 'startsWith': formulaStr = `LEFT(${colLetter}1,${rule.value.length})="${rule.value}"`; break;
      case 'endsWith':   formulaStr = `RIGHT(${colLetter}1,${rule.value.length})="${rule.value}"`; break;
      default: return;
    }

    dstWs.addConditionalFormatting({
      ref: `${colLetter}:${colLetter}`,
      rules: [{
        type: 'expression',
        priority: priority + 1,
        formulae: [formulaStr],
        style: {
          fill: {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: hexToArgb(rule.color) },
          },
        },
      }],
    });
  });
}

// ── Column index → Excel letter ───────────────────────────────────────────────
function colIndexToLetter(idx) { // 0-based
  let col = idx + 1; let result = '';
  while (col > 0) {
    const rem = (col - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    col = Math.floor((col - 1) / 26);
  }
  return result;
}

// ── Main split function ───────────────────────────────────────────────────────
els.splitBtn.addEventListener('click', async () => {
  if (!state.workbook || state.splitColumn === null) {
    showAlert(els.alertConfigure, 'danger', '❌ Please complete all required steps before splitting.');
    return;
  }
  if (state.cfEnabled && state.cfRules.length && !els.cfColSelect.value) {
    showAlert(els.alertConfigure, 'danger', '❌ Conditional formatting is ON – please select the column to format.');
    return;
  }

  // Read CF mode
  state.cfMode   = document.querySelector('input[name="cf-mode"]:checked')?.value ?? 'native';
  state.cfColumn = parseInt(els.cfColSelect.value);

  els.splitBtn.disabled    = true;
  els.splitBtn.innerHTML   = '<span class="spinner"></span> Processing…';
  els.progressWrapper.classList.remove('hidden');
  setProgress(0, 'Preparing…');
  await yieldToUI();

  try {
    state.blobs = await splitWorkbook();
    renderResult();
    setStep(4);
    $('card-result').classList.remove('hidden');
    $('card-result').scrollIntoView({ behavior: 'smooth' });
  } catch (err) {
    console.error(err);
    showAlert(els.alertConfigure, 'danger', `❌ Error during splitting: ${err.message}`);
  } finally {
    els.splitBtn.disabled  = false;
    els.splitBtn.innerHTML = '✂️ Split & Generate Files';
  }
});

async function splitWorkbook() {
  const srcWs   = state.workbook.getWorksheet(state.selectedSheet);
  const hRow    = state.headerRow;
  const splitCol = state.splitColumn + 1;  // 1-based
  const cfCol    = state.cfColumn   + 1;   // 1-based
  const cfColLetter = colIndexToLetter(state.cfColumn);

  // ── 1. Collect all data rows grouped by split value ──────────────────────
  setProgress(5, 'Reading source data…');
  await yieldToUI();

  const groups = new Map();   // key → [rowNumber, …]
  let totalDataRows = 0;

  srcWs.eachRow({ includeEmpty: false }, (row, rowNum) => {
    if (rowNum <= hRow) return;
    const raw = row.getCell(splitCol).value;
    const key = normCellValue(raw);
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(rowNum);
    totalDataRows++;
  });

  setProgress(10, `Found ${groups.size} unique values across ${totalDataRows} rows.`);
  await yieldToUI();

  // ── 2. Build output files ─────────────────────────────────────────────────
  const blobs    = [];
  const groupArr = [...groups.entries()];
  let  processed = 0;

  for (const [groupKey, rowNums] of groupArr) {
    const safeName = sanitizeFilename(groupKey);
    const fileName = `${state.originalFileName}_${safeName}.xlsx`;

    // Create new workbook + worksheet
    const newWb = new ExcelJS.Workbook();
    newWb.creator  = state.workbook.creator  || 'Excel Splitter';
    newWb.company  = state.workbook.company  || '';
    newWb.created  = new Date();
    const newWs = newWb.addWorksheet(state.selectedSheet, {
      properties: srcWs.properties ? JSON.parse(JSON.stringify(srcWs.properties)) : {},
    });

    // Copy worksheet-level metadata (columns, freeze, merges, etc.)
    copySheetMeta(srcWs, newWs);

    // ── Copy pre-header rows (titles, logos, etc.) ────────────────────────
    for (let r = 1; r < hRow; r++) {
      const srcRow = srcWs.getRow(r);
      const dstRow = newWs.getRow(r);
      copyRow(srcRow, dstRow);
    }

    // ── Copy header row ───────────────────────────────────────────────────
    const srcHeaderRow = srcWs.getRow(hRow);
    const dstHeaderRow = newWs.getRow(hRow);
    copyRow(srcHeaderRow, dstHeaderRow);

    // ── Copy data rows ────────────────────────────────────────────────────
    let dstRowNum = hRow + 1;
    for (const srcRowNum of rowNums) {
      const srcRow = srcWs.getRow(srcRowNum);
      const dstRow = newWs.getRow(dstRowNum);
      copyRow(srcRow, dstRow);

      // Apply static conditional formatting
      if (state.cfEnabled && state.cfRules.length && state.cfMode === 'static') {
        const cfCellVal = normCellValue(dstRow.getCell(cfCol).value);
        const cfCell    = dstRow.getCell(cfCol);
        applyStaticCf(cfCell, cfCellVal);
      }

      dstRowNum++;
    }

    // ── Apply native ExcelJS conditional formatting ───────────────────────
    if (state.cfEnabled && state.cfRules.length && state.cfMode === 'native') {
      buildNativeCfRules(newWs, cfColLetter);
    }

    // ── Serialise to Blob ─────────────────────────────────────────────────
    const buffer = await newWb.xlsx.writeBuffer();
    const blob   = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    blobs.push({ name: fileName, blob, rows: rowNums.length, key: groupKey });

    processed++;
    const pct = 10 + (processed / groupArr.length) * 85;
    setProgress(pct, `Creating: ${fileName} (${rowNums.length} rows)`);
    await yieldToUI();     // yield so the browser stays responsive
  }

  setProgress(100, `Done! ${blobs.length} files created.`);
  return blobs;
}

// ── Render results ────────────────────────────────────────────────────────────
function renderResult() {
  const totalRows = state.blobs.reduce((s, b) => s + b.rows, 0);
  const srcWs     = state.workbook.getWorksheet(state.selectedSheet);
  let   origRows  = 0;
  srcWs.eachRow({ includeEmpty: false }, (_, rn) => { if (rn > state.headerRow) origRows++; });

  els.summaryFiles.textContent = state.blobs.length;
  els.summaryRows.textContent  = totalRows.toLocaleString();
  els.summaryOrig.textContent  = origRows.toLocaleString();

  if (totalRows !== origRows) {
    showAlert($('alert-rowcount'), 'warning',
      `⚠️ Row count mismatch: original had ${origRows} rows, output has ${totalRows} rows.`);
  } else {
    showAlert($('alert-rowcount'), 'success',
      `✅ Row count verified: all ${origRows} rows accounted for across ${state.blobs.length} files.`);
  }

  // Individual download links
  els.downloadList.innerHTML = '';
  state.blobs.forEach(({ name, blob, rows }) => {
    const item = document.createElement('div');
    item.className = 'download-item';
    item.innerHTML = `
      <span class="download-item-name" title="${escHtml(name)}">📄 ${escHtml(name)}</span>
      <span class="download-item-rows">${rows.toLocaleString()} rows</span>
      <button class="btn btn-outline btn-sm">⬇ Download</button>
    `;
    item.querySelector('button').addEventListener('click', () => saveAs(blob, name));
    els.downloadList.appendChild(item);
  });
}

// ── Download all as ZIP ───────────────────────────────────────────────────────
els.downloadAll.addEventListener('click', async () => {
  if (!state.blobs.length) return;

  els.downloadAll.disabled    = true;
  els.downloadAll.innerHTML   = '<span class="spinner"></span> Zipping…';
  setProgress(0, 'Building ZIP archive…');

  try {
    const zip = new JSZip();
    state.blobs.forEach(({ name, blob }) => zip.file(name, blob));

    const zipBlob = await zip.generateAsync(
      { type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } },
      ({ percent }) => setProgress(percent, `Compressing… ${Math.round(percent)}%`)
    );

    const zipName = `${state.originalFileName}_split.zip`;
    saveAs(zipBlob, zipName);
    setProgress(100, 'ZIP downloaded!');
  } catch (err) {
    showAlert($('alert-rowcount'), 'danger', `❌ ZIP error: ${err.message}`);
  } finally {
    els.downloadAll.disabled  = false;
    els.downloadAll.innerHTML = '📦 Download All as ZIP';
  }
});

// ── Alert helpers ─────────────────────────────────────────────────────────────
function showAlert(el, type, html) {
  if (!el) return;
  el.className  = `alert alert-${type}`;
  el.innerHTML  = html;
  el.classList.remove('hidden');
}
function hideAlert(el) {
  if (!el) return;
  el.classList.add('hidden');
}

// ── Lib error retry ───────────────────────────────────────────────────────────
$('lib-retry-btn').addEventListener('click', () => location.reload());

// ── On load: check libraries ──────────────────────────────────────────────────
window.addEventListener('DOMContentLoaded', () => {
  setTimeout(checkLibraries, 1500); // give CDN scripts time to load
});

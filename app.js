'use strict';

const XLSX_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';
const TEMPLATE_URL = 'template.xlsx';
const DRAFT_KEY = 'tnc-cutting-workbook-draft-v1';

const REPORT = {
  startRow: 9,
  endRow: 127,
  cols: ['CK', 'CL', 'CM', 'CN', 'CO', 'CP', 'CQ'],
  headers: ['Marker Name', 'PlacedSizeQty', 'Width', 'Length', 'Utilization', 'Total Perimeter', 'Số bộ']
};

const PLAN_GROUPS = [
  { id: 'main', name: 'Vải chính', start: 12, end: 339, step: 3 },
  { id: 'lining', name: 'Vải lót', start: 347, end: 359, step: 2 },
  { id: 'trim', name: 'Vải phối', start: 367, end: 379, step: 2 },
  { id: 'glue1', name: 'Keo 1', start: 387, end: 399, step: 2 },
  { id: 'glue2', name: 'Keo 2', start: 407, end: 419, step: 2 },
  { id: 'glue3', name: 'Keo 3', start: 427, end: 439, step: 2 }
];

const ALL_SIZE_COLS = columnRange('B', 'BS');

const app = {
  templateBuffer: null,
  templateName: '',
  templateSize: 0,
  sheets: [],
  sharedStrings: [],
  states: new Map(),
  currentSheetId: '',
  currentGroup: 'main',
  showAllSizes: false,
  savedDraft: null,
  dirtySheets: new Set()
};

const el = {};

document.addEventListener('DOMContentLoaded', init);

async function init() {
  cacheElements();
  bindEvents();
  try {
    const response = await fetch(TEMPLATE_URL, { cache: 'no-store' });
    if (!response.ok) throw new Error(`Không đọc được ${TEMPLATE_URL}`);
    await loadWorkbook(await response.arrayBuffer(), 'TNC-LONG AN-THANG 03-2026-WS68-TAR - Phan 2.xlsx');
  } catch (error) {
    console.error(error);
    hideLoading();
    el.templateStatus.textContent = 'Chưa có file mẫu';
    el.templateStatus.style.background = '#fff0ef';
    el.templateStatus.style.color = '#9d2219';
    showMessage('Không thể tự nạp file mẫu. Hãy bấm “Nạp file mẫu khác” và chọn file .xlsx trên máy.', 'error');
  }
}

function cacheElements() {
  [
    'loading', 'sheetSelect', 'templateStatus', 'templateFile', 'saveDraftBtn', 'exportBtn',
    'exportBtnBottom', 'messageBox', 'metricProduction', 'metricCut', 'metricRemaining',
    'metricMarkers', 'metricProductionNorm', 'showAllSizes', 'resetProductionBtn', 'productionTable', 'reportPaste',
    'applyReportBtn', 'loadReportBtn', 'clearReportBtn', 'reportPreview', 'reportCapacity',
    'planGroupSelect', 'fillPlanFromReportBtn', 'addPlanRowBtn', 'showMorePlanBtn',
    'resetPlanBtn', 'planTable', 'validationSummary', 'resetAllBtn'
  ].forEach(id => { el[id] = document.getElementById(id); });
}

function bindEvents() {
  el.templateFile.addEventListener('change', async event => {
    const file = event.target.files?.[0];
    if (!file) return;
    showLoading('Đang đọc file mẫu đã chọn…');
    try {
      await loadWorkbook(await file.arrayBuffer(), file.name);
      showMessage(`Đã nạp file mẫu: ${file.name}`, 'success');
    } catch (error) {
      console.error(error);
      hideLoading();
      showMessage('File không đọc được hoặc không đúng định dạng .xlsx.', 'error');
    } finally {
      event.target.value = '';
    }
  });

  el.sheetSelect.addEventListener('change', async () => {
    app.currentSheetId = el.sheetSelect.value;
    await renderCurrentSheet();
  });

  el.planGroupSelect.addEventListener('change', () => {
    app.currentGroup = el.planGroupSelect.value;
    renderPlanTable(getCurrentState());
    updateSummaryAndValidation();
  });

  el.showAllSizes.addEventListener('change', () => {
    app.showAllSizes = el.showAllSizes.checked;
    renderProductionTable(getCurrentState());
    renderPlanTable(getCurrentState());
  });

  el.productionTable.addEventListener('input', handleCellInput);
  el.planTable.addEventListener('input', handleCellInput);
  el.productionTable.addEventListener('paste', handleGridPaste);
  el.planTable.addEventListener('paste', handleGridPaste);
  el.planTable.addEventListener('click', handlePlanTableClick);

  el.applyReportBtn.addEventListener('click', () => applyReportText(true));
  el.reportPaste.addEventListener('blur', () => applyReportText(false));
  el.loadReportBtn.addEventListener('click', () => {
    const state = getCurrentState();
    el.reportPaste.value = reportRowsToText(state.reportRows);
    showMessage('Đã nạp report hiện có vào vùng soạn thảo.', 'info');
  });
  el.clearReportBtn.addEventListener('click', () => {
    const state = getCurrentState();
    state.reportRows = [];
    state.reportChanged = true;
    el.reportPaste.value = '';
    syncDirtyState(state);
    renderReportPreview(state);
    updateSummaryAndValidation();
  });

  el.fillPlanFromReportBtn.addEventListener('click', fillPlanFromReport);
  el.addPlanRowBtn.addEventListener('click', addEmptyPlanRow);
  el.showMorePlanBtn.addEventListener('click', () => {
    const state = getCurrentState();
    const group = getCurrentGroup();
    state.renderCounts[group.id] = Math.min(groupRowNumbers(group).length, (state.renderCounts[group.id] || 10) + 10);
    renderPlanTable(state);
  });

  el.resetProductionBtn.addEventListener('click', resetProduction);
  el.resetPlanBtn.addEventListener('click', resetCurrentPlanGroup);
  el.resetAllBtn.addEventListener('click', resetAll);
  el.saveDraftBtn.addEventListener('click', saveDraft);
  el.exportBtn.addEventListener('click', exportWorkbook);
  el.exportBtnBottom.addEventListener('click', exportWorkbook);
}

async function loadWorkbook(arrayBuffer, fileName) {
  if (typeof JSZip === 'undefined') throw new Error('Thiếu thư viện JSZip.');
  app.templateBuffer = arrayBuffer.slice(0);
  app.templateName = fileName;
  app.templateSize = arrayBuffer.byteLength;
  app.states.clear();
  app.dirtySheets.clear();
  app.currentGroup = 'main';
  app.savedDraft = loadSavedDraft(fileName, arrayBuffer.byteLength);

  const zip = await JSZip.loadAsync(arrayBuffer.slice(0));
  const workbookXml = await zip.file('xl/workbook.xml').async('string');
  const relsXml = await zip.file('xl/_rels/workbook.xml.rels').async('string');
  const workbookDoc = parseXml(workbookXml);
  const relsDoc = parseXml(relsXml);
  const relMap = new Map();

  for (const rel of Array.from(relsDoc.getElementsByTagNameNS(PKG_REL_NS, 'Relationship'))) {
    relMap.set(rel.getAttribute('Id'), rel.getAttribute('Target'));
  }

  app.sheets = Array.from(workbookDoc.getElementsByTagNameNS(XLSX_NS, 'sheet')).map(sheet => {
    const relId = sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id')
      || sheet.getAttribute('r:id');
    return {
      id: relId,
      name: sheet.getAttribute('name'),
      path: normalizeSheetPath(relMap.get(relId))
    };
  });

  const sharedFile = zip.file('xl/sharedStrings.xml');
  app.sharedStrings = sharedFile ? parseSharedStrings(await sharedFile.async('string')) : [];

  renderPlanGroupOptions();
  const preferred = app.sheets.find(sheet => /W1038/i.test(sheet.name)) || app.sheets[0];
  app.currentSheetId = preferred?.id || '';
  renderSheetOptions();
  el.sheetSelect.value = app.currentSheetId;
  el.sheetSelect.disabled = !app.sheets.length;
  el.exportBtn.disabled = !app.sheets.length;
  el.exportBtnBottom.disabled = !app.sheets.length;
  el.templateStatus.textContent = `${fileName} · ${formatFileSize(arrayBuffer.byteLength)}`;
  el.templateStatus.style.background = '';
  el.templateStatus.style.color = '';

  await renderCurrentSheet();
  hideLoading();
  if (app.savedDraft) showMessage('Đã khôi phục bản nhập tạm phù hợp với file mẫu này.', 'info');
}

async function ensureState(sheetId) {
  if (app.states.has(sheetId)) return app.states.get(sheetId);
  const sheet = app.sheets.find(item => item.id === sheetId);
  if (!sheet) throw new Error('Không tìm thấy sheet.');

  const zip = await JSZip.loadAsync(app.templateBuffer.slice(0));
  const xml = await zip.file(sheet.path).async('string');
  const doc = parseXml(xml);
  const cellMap = buildCellMap(doc);
  const values = new Map();
  const initialValues = new Map();

  const read = ref => getCellValue(cellMap.get(ref), app.sharedStrings);
  const store = ref => {
    const value = normalizeInputValue(read(ref));
    values.set(ref, value);
    initialValues.set(ref, value);
    return value;
  };

  const headers = [];
  for (const col of ALL_SIZE_COLS) {
    const label = normalizeInputValue(read(`${col}9`));
    if (label !== '') headers.push({ col, label: String(label) });
    for (let row = 2; row <= 6; row++) store(`${col}${row}`);
  }
  for (let row = 2; row <= 6; row++) store(`A${row}`);

  const planRows = {};
  for (const group of PLAN_GROUPS) {
    planRows[group.id] = groupRowNumbers(group).map(row => {
      store(`BU${row}`);
      store(`BW${row}`);
      for (const col of ALL_SIZE_COLS) store(`${col}${row}`);
      return row;
    });
  }

  const existingReportByRow = new Map();
  for (let row = REPORT.startRow; row <= REPORT.endRow; row++) {
    const record = REPORT.cols.map(col => normalizeInputValue(read(`${col}${row}`)));
    if (record.some(value => value !== '')) existingReportByRow.set(row, record);
  }
  const reportSeparators = detectInternalBlankRows(existingReportByRow);
  const reportRows = Array.from(existingReportByRow.entries())
    .filter(([row]) => !reportSeparators.has(row))
    .sort((a, b) => a[0] - b[0])
    .map(([, record]) => record);

  const state = {
    sheet,
    headers,
    values,
    initialValues,
    changedCells: new Map(),
    reportRows,
    initialReportRows: deepClone(reportRows),
    reportSeparators,
    reportChanged: false,
    renderCounts: {},
    dirty: false
  };

  for (const group of PLAN_GROUPS) {
    const rows = planRows[group.id];
    const lastActive = rows.reduce((last, row, index) => isPlanRowActive(state, row) ? index : last, -1);
    state.renderCounts[group.id] = group.id === 'main'
      ? Math.min(rows.length, Math.max(15, lastActive + 6))
      : rows.length;
  }

  applyDraftToState(state);
  app.states.set(sheetId, state);
  syncDirtyState(state);
  return state;
}

async function renderCurrentSheet() {
  if (!app.currentSheetId) return;
  showLoading('Đang đọc cấu trúc sheet…');
  try {
    const state = await ensureState(app.currentSheetId);
    renderProductionTable(state);
    el.reportPaste.value = reportRowsToText(state.reportRows);
    renderReportPreview(state);
    renderPlanTable(state);
    updateSummaryAndValidation();
    renderSheetOptions();
    el.sheetSelect.value = app.currentSheetId;
  } finally {
    hideLoading();
  }
}

function renderProductionTable(state) {
  const headers = getVisibleHeaders(state);
  let html = '<thead><tr><th>Dòng / PO</th>';
  for (const header of headers) html += `<th>${escapeHtml(header.label)}<small class="cell-ref">${header.col}</small></th>`;
  html += '</tr></thead><tbody>';
  for (let row = 2; row <= 6; row++) {
    html += `<tr><td><input class="cell-label" data-ref="A${row}" data-grid-row="${row}" data-grid-col="0" value="${escapeAttr(state.values.get(`A${row}`) ?? '')}" title="Ô A${row}"></td>`;
    headers.forEach((header, index) => {
      const ref = `${header.col}${row}`;
      html += `<td><input inputmode="decimal" data-ref="${ref}" data-grid-row="${row}" data-grid-col="${index + 1}" value="${escapeAttr(state.values.get(ref) ?? '')}" title="Ô ${ref}"></td>`;
    });
    html += '</tr>';
  }
  html += '</tbody>';
  el.productionTable.innerHTML = html;
}

function renderPlanTable(state) {
  const group = getCurrentGroup();
  const allRows = groupRowNumbers(group);
  const headers = getVisibleHeaders(state, group.id);
  const renderCount = Math.min(allRows.length, state.renderCounts[group.id] || allRows.length);
  const visibleRows = allRows.slice(0, renderCount);

  let html = '<thead><tr><th>STT</th><th>Dòng Excel</th><th>Tên sơ đồ</th><th>Số lớp</th>';
  headers.forEach(header => { html += `<th>${escapeHtml(header.label)}<small class="cell-ref">${header.col}</small></th>`; });
  html += '<th></th></tr></thead><tbody>';

  visibleRows.forEach((row, rowIndex) => {
    html += `<tr><td>${rowIndex + 1}</td><td>${row}</td>`;
    html += `<td><input class="cell-text" data-ref="BU${row}" data-grid-row="${row}" data-grid-col="0" value="${escapeAttr(state.values.get(`BU${row}`) ?? '')}" placeholder="C50, TOP, L01…"></td>`;
    html += `<td><input class="cell-layer" inputmode="numeric" data-ref="BW${row}" data-grid-row="${row}" data-grid-col="1" value="${escapeAttr(state.values.get(`BW${row}`) ?? '')}"></td>`;
    headers.forEach((header, index) => {
      const ref = `${header.col}${row}`;
      html += `<td><input inputmode="decimal" data-ref="${ref}" data-grid-row="${row}" data-grid-col="${index + 2}" value="${escapeAttr(state.values.get(ref) ?? '')}"></td>`;
    });
    html += `<td><button class="mini-delete" type="button" data-delete-row="${row}" title="Xóa dữ liệu dòng này">×</button></td></tr>`;
  });
  html += '</tbody>';
  el.planTable.innerHTML = html;
  el.showMorePlanBtn.disabled = renderCount >= allRows.length;
}

function renderReportPreview(state) {
  let html = '<thead><tr><th>STT</th>';
  REPORT.headers.forEach(header => { html += `<th>${escapeHtml(header)}</th>`; });
  html += '</tr></thead><tbody>';
  state.reportRows.forEach((row, index) => {
    html += `<tr><td>${index + 1}</td>${REPORT.cols.map((_, colIndex) => `<td>${escapeHtml(row[colIndex] ?? '')}</td>`).join('')}</tr>`;
  });
  if (!state.reportRows.length) html += `<tr><td colspan="8" class="empty-row">Chưa có dữ liệu report</td></tr>`;
  html += '</tbody>';
  el.reportPreview.innerHTML = html;
  const capacity = reportWritableRows(state).length;
  el.reportCapacity.textContent = `${state.reportRows.length}/${capacity} dòng`;
  el.reportCapacity.style.color = state.reportRows.length > capacity ? '#b42318' : '';
}

function handleCellInput(event) {
  const input = event.target.closest('input[data-ref]');
  if (!input) return;
  const state = getCurrentState();
  setStateCell(state, input.dataset.ref, input.value);
  updateSummaryAndValidation();
}

function handleGridPaste(event) {
  const startInput = event.target.closest('input[data-grid-row][data-grid-col]');
  if (!startInput) return;
  const text = event.clipboardData?.getData('text/plain');
  if (!text || (!text.includes('\t') && !text.includes('\n'))) return;
  event.preventDefault();

  const table = event.currentTarget;
  const matrix = text.replace(/\r/g, '').split('\n').filter((line, index, arr) => !(index === arr.length - 1 && line === '')).map(line => line.split('\t'));
  const startRow = Number(startInput.dataset.gridRow);
  const startCol = Number(startInput.dataset.gridCol);
  const rowOrder = Array.from(new Set(Array.from(table.querySelectorAll('input[data-grid-row]')).map(input => Number(input.dataset.gridRow))));
  const startRowIndex = rowOrder.indexOf(startRow);

  matrix.forEach((rowValues, rowOffset) => {
    const targetRow = rowOrder[startRowIndex + rowOffset];
    if (targetRow === undefined) return;
    rowValues.forEach((value, colOffset) => {
      const target = table.querySelector(`input[data-grid-row="${targetRow}"][data-grid-col="${startCol + colOffset}"]`);
      if (!target) return;
      target.value = value;
      target.dispatchEvent(new Event('input', { bubbles: true }));
    });
  });
}

function handlePlanTableClick(event) {
  const button = event.target.closest('[data-delete-row]');
  if (!button) return;
  const state = getCurrentState();
  clearPlanRow(state, Number(button.dataset.deleteRow));
  renderPlanTable(state);
  updateSummaryAndValidation();
}

function applyReportText(showConfirmation) {
  const state = getCurrentState();
  const parsed = parseReportText(el.reportPaste.value);
  if (!parsed.length && el.reportPaste.value.trim()) {
    showMessage('Không nhận diện được dữ liệu. Hãy copy trực tiếp các cột từ Excel/Marker Report.', 'error');
    return;
  }
  if (JSON.stringify(parsed) === JSON.stringify(state.reportRows)) return;
  state.reportRows = parsed;
  state.reportChanged = JSON.stringify(parsed) !== JSON.stringify(state.initialReportRows);
  syncDirtyState(state);
  renderReportPreview(state);
  updateSummaryAndValidation();
  if (showConfirmation) showMessage(`Đã ghi nhận ${parsed.length} dòng report.`, 'success');
}

function parseReportText(text) {
  const lines = text.replace(/\r/g, '').split('\n').map(line => line.trimEnd()).filter(line => line.trim() !== '');
  const rows = [];
  for (const line of lines) {
    let cols = line.split('\t');
    if (cols.length === 1) cols = line.trim().split(/\s{2,}/);
    const joined = cols.join(' ').toLowerCase();
    if (joined.includes('marker name') && joined.includes('placedsizeqty')) continue;
    if (cols.length < 2) continue;
    const row = Array.from({ length: REPORT.cols.length }, (_, index) => normalizeInputValue(cols[index] ?? ''));
    rows.push(row);
  }
  return rows;
}

function fillPlanFromReport() {
  const state = getCurrentState();
  const group = getCurrentGroup();
  const sourceRows = state.reportRows
    .map(record => ({ record, code: extractMarkerCode(record[0]) }))
    .filter(item => item.code && markerMatchesGroup(item.code, group.id));

  if (!sourceRows.length) {
    showMessage(`Không tìm thấy sơ đồ phù hợp nhóm “${group.name}” trong report.`, 'error');
    return;
  }

  const planRows = groupRowNumbers(group);
  const usedRows = new Set();
  let applied = 0;

  sourceRows.forEach(({ record, code }) => {
    let targetRow = planRows.find(row => !usedRows.has(row) && normalizeKey(state.values.get(`BU${row}`)) === normalizeKey(code));
    if (!targetRow) targetRow = planRows.find(row => !usedRows.has(row) && !isPlanRowActive(state, row));
    if (!targetRow) return;
    usedRows.add(targetRow);
    setStateCell(state, `BU${targetRow}`, code);

    for (const col of ALL_SIZE_COLS) setStateCell(state, `${col}${targetRow}`, '');
    const ratios = parsePlacedSizeQty(record[1]);
    for (const [size, qty] of ratios) {
      const col = chooseSizeColumn(state, size);
      if (col) setStateCell(state, `${col}${targetRow}`, qty);
    }
    applied++;
    const index = planRows.indexOf(targetRow);
    state.renderCounts[group.id] = Math.max(state.renderCounts[group.id] || 0, index + 1);
  });

  renderPlanTable(state);
  updateSummaryAndValidation();
  showMessage(`Đã tạo ${applied} dòng sơ đồ từ report. Bạn chỉ cần kiểm tra và nhập SỐ LỚP.`, 'success');
}

function addEmptyPlanRow() {
  const state = getCurrentState();
  const group = getCurrentGroup();
  const rows = groupRowNumbers(group);
  const row = rows.find(item => !isPlanRowActive(state, item));
  if (!row) {
    showMessage('Nhóm này đã hết số dòng có sẵn trong file mẫu.', 'error');
    return;
  }
  const index = rows.indexOf(row);
  state.renderCounts[group.id] = Math.max(state.renderCounts[group.id] || 0, index + 1);
  renderPlanTable(state);
  requestAnimationFrame(() => el.planTable.querySelector(`input[data-ref="BU${row}"]`)?.focus());
}

function resetProduction() {
  const state = getCurrentState();
  for (let row = 2; row <= 6; row++) {
    resetStateCell(state, `A${row}`);
    for (const col of ALL_SIZE_COLS) resetStateCell(state, `${col}${row}`);
  }
  renderProductionTable(state);
  updateSummaryAndValidation();
  showMessage('Đã khôi phục vùng Sản lượng / PO theo file mẫu.', 'info');
}

function resetCurrentPlanGroup() {
  const state = getCurrentState();
  const group = getCurrentGroup();
  for (const row of groupRowNumbers(group)) {
    resetStateCell(state, `BU${row}`);
    resetStateCell(state, `BW${row}`);
    for (const col of ALL_SIZE_COLS) resetStateCell(state, `${col}${row}`);
  }
  renderPlanTable(state);
  updateSummaryAndValidation();
  showMessage(`Đã khôi phục nhóm “${group.name}” theo file mẫu.`, 'info');
}

async function resetAll() {
  if (!confirm('Khôi phục toàn bộ dữ liệu theo file mẫu ban đầu?')) return;
  const currentId = app.currentSheetId;
  app.states.clear();
  app.dirtySheets.clear();
  app.savedDraft = null;
  localStorage.removeItem(DRAFT_KEY);
  app.currentSheetId = currentId;
  await renderCurrentSheet();
  showMessage('Đã khôi phục toàn bộ workbook theo file mẫu.', 'info');
}

function clearPlanRow(state, row) {
  setStateCell(state, `BU${row}`, '');
  setStateCell(state, `BW${row}`, '');
  for (const col of ALL_SIZE_COLS) setStateCell(state, `${col}${row}`, '');
}

function setStateCell(state, ref, rawValue) {
  const value = normalizeInputValue(rawValue);
  state.values.set(ref, value);
  const initial = state.initialValues.get(ref) ?? '';
  if (String(value) === String(initial)) state.changedCells.delete(ref);
  else state.changedCells.set(ref, value);
  syncDirtyState(state);
}

function resetStateCell(state, ref) {
  setStateCell(state, ref, state.initialValues.get(ref) ?? '');
}

function syncDirtyState(state) {
  state.dirty = state.changedCells.size > 0 || state.reportChanged;
  if (state.dirty) app.dirtySheets.add(state.sheet.name);
  else app.dirtySheets.delete(state.sheet.name);
  renderSheetOptions();
  if (app.currentSheetId) el.sheetSelect.value = app.currentSheetId;
}

function updateSummaryAndValidation() {
  const state = getCurrentState();
  if (!state) return;
  const production = calculateProduction(state);
  const cut = calculateCut(state);
  const remaining = production - cut;
  el.metricProduction.textContent = formatNumber(production);
  el.metricCut.textContent = formatNumber(cut);
  el.metricRemaining.textContent = formatNumber(remaining);
  el.metricRemaining.style.color = remaining < 0 ? '#b42318' : '';
  el.metricMarkers.textContent = formatNumber(state.reportRows.length);

  // CE6 = CE5 / CA7; CE5 = CE4 / 0.9144;
  // CE4 = SUMIF(BZ12:BZ339, "<>0", CC12:CC339).
  // Giá trị được tính trực tiếp trên trình duyệt theo dữ liệu người dùng đang nhập.
  const productionNorm = calculateProductionNorm(state);
  el.metricProductionNorm.textContent = productionNorm === null ? '—' : formatDecimal(productionNorm, 3);
  el.metricProductionNorm.title = productionNorm === null
    ? 'Chưa đủ dữ liệu để tính ô CE6.'
    : `Giá trị mô phỏng ô CE6: ${productionNorm}`;

  const warnings = validateState(state);
  el.validationSummary.innerHTML = warnings.length
    ? warnings.map(item => `<div class="warning">⚠ ${escapeHtml(item)}</div>`).join('')
    : '<div class="ok">✓ Dữ liệu hiện tại không có cảnh báo cơ bản.</div>';

  const reportOverflow = state.reportRows.length > reportWritableRows(state).length;
  el.exportBtn.disabled = !app.templateBuffer || reportOverflow;
  el.exportBtnBottom.disabled = !app.templateBuffer || reportOverflow;
}

function calculateProduction(state) {
  let total = 0;
  for (let row = 2; row <= 6; row++) for (const col of ALL_SIZE_COLS) total += toNumber(state.values.get(`${col}${row}`));
  return total;
}

function calculateCut(state) {
  let total = 0;
  for (const group of PLAN_GROUPS) {
    for (const row of groupRowNumbers(group)) {
      const layers = toNumber(state.values.get(`BW${row}`));
      if (!layers) continue;
      let ratio = 0;
      for (const col of ALL_SIZE_COLS) ratio += toNumber(state.values.get(`${col}${row}`));
      total += layers * ratio;
    }
  }
  return total;
}

/**
 * Mô phỏng đúng chuỗi công thức của ô CE6 trong file mẫu:
 *   CE6 = IF(CA7=0, "", CE5/CA7)
 *   CE5 = CE4/0.9144
 *   CE4 = SUMIF(BZ12:BZ339, "<>0", CC12:CC339)
 *   CC  = (BZ + 0.02) * SỐ_LỚP
 *   CA7 = tổng (SỐ_LỚP * tổng tỷ lệ size) của nhóm Vải chính.
 *
 * Cột trợ giúp CI trong Excel dùng LEFT(Length, 5), vì vậy ở đây cũng chỉ
 * lấy 5 ký tự đầu của giá trị Length trước khi chuyển sang số.
 */
function calculateProductionNorm(state) {
  const mainGroup = PLAN_GROUPS.find(group => group.id === 'main');
  if (!mainGroup) return null;

  const lengthByMarker = new Map();
  for (const record of state.reportRows) {
    const markerCode = normalizeKey(extractLookupMarkerCode(record[0]));
    if (!markerCode || lengthByMarker.has(markerCode)) continue;
    lengthByMarker.set(markerCode, parseExcelMarkerLength(record[3]));
  }

  let totalCutQuantity = 0; // CA7
  let totalActualFabricMeters = 0; // CE4

  for (const row of groupRowNumbers(mainGroup)) {
    const layers = toNumber(state.values.get(`BW${row}`));
    if (!layers) continue;

    let ratio = 0;
    for (const col of ALL_SIZE_COLS) ratio += toNumber(state.values.get(`${col}${row}`));
    totalCutQuantity += layers * ratio;

    const markerCode = normalizeKey(state.values.get(`BU${row}`));
    const markerLength = lengthByMarker.get(markerCode) ?? 0;
    if (markerLength !== 0) totalActualFabricMeters += (markerLength + 0.02) * layers;
  }

  if (totalCutQuantity === 0) return null;
  return (totalActualFabricMeters / 0.9144) / totalCutQuantity;
}

function extractLookupMarkerCode(markerName) {
  const text = String(markerName || '').trim();
  // Trong file Excel, cột CH lấy RIGHT(Marker Name, 3).
  return text ? text.slice(-3) : '';
}

function parseExcelMarkerLength(value) {
  const firstFiveCharacters = String(value ?? '').trim().slice(0, 5).replace(',', '.');
  const match = firstFiveCharacters.match(/^-?\d+(?:\.\d+)?/);
  if (!match) return 0;
  const number = Number(match[0]);
  return Number.isFinite(number) ? number : 0;
}

function validateState(state) {
  const warnings = [];
  const reportCapacity = reportWritableRows(state).length;
  if (state.reportRows.length > reportCapacity) warnings.push(`Report có ${state.reportRows.length} dòng, vượt sức chứa ${reportCapacity} dòng của mẫu.`);

  const reportCodes = state.reportRows.map(row => normalizeKey(extractMarkerCode(row[0]))).filter(Boolean);
  const duplicateCodes = [...new Set(reportCodes.filter((code, index) => reportCodes.indexOf(code) !== index))];
  if (duplicateCodes.length) warnings.push(`Report có mã sơ đồ trùng: ${duplicateCodes.slice(0, 8).join(', ')}${duplicateCodes.length > 8 ? '…' : ''}`);

  let missingMarker = 0;
  let missingLayers = 0;
  let notInReport = 0;
  for (const group of PLAN_GROUPS) {
    for (const row of groupRowNumbers(group)) {
      if (!isPlanRowActive(state, row)) continue;
      const marker = normalizeInputValue(state.values.get(`BU${row}`));
      const layers = toNumber(state.values.get(`BW${row}`));
      let ratio = 0;
      for (const col of ALL_SIZE_COLS) ratio += toNumber(state.values.get(`${col}${row}`));
      if (!marker && (layers || ratio)) missingMarker++;
      if (marker && !layers) missingLayers++;
      if (marker && reportCodes.length && !reportCodes.includes(normalizeKey(marker))) notInReport++;
    }
  }
  if (missingMarker) warnings.push(`${missingMarker} dòng có tỷ lệ/số lớp nhưng chưa nhập tên sơ đồ.`);
  if (missingLayers) warnings.push(`${missingLayers} dòng có tên sơ đồ nhưng chưa nhập SỐ LỚP.`);
  if (notInReport) warnings.push(`${notInReport} tên sơ đồ trong tác nghiệp chưa tìm thấy trong Marker Report.`);
  return warnings;
}

function getVisibleHeaders(state, groupId = null) {
  if (app.showAllSizes) return state.headers;
  const used = new Set();
  for (const header of state.headers) {
    let active = false;
    for (let row = 2; row <= 6 && !active; row++) active = toNumber(state.values.get(`${header.col}${row}`)) !== 0;
    if (groupId) {
      const group = PLAN_GROUPS.find(item => item.id === groupId);
      for (const row of groupRowNumbers(group)) if (toNumber(state.values.get(`${header.col}${row}`)) !== 0) { active = true; break; }
    } else {
      for (const group of PLAN_GROUPS) {
        for (const row of groupRowNumbers(group)) if (toNumber(state.values.get(`${header.col}${row}`)) !== 0) { active = true; break; }
        if (active) break;
      }
    }
    if (active) used.add(header.col);
  }
  const filtered = state.headers.filter(header => used.has(header.col));
  return filtered.length ? filtered : state.headers.slice(0, 12);
}

function isPlanRowActive(state, row) {
  if (toNumber(state.values.get(`BW${row}`)) !== 0) return true;
  if (ALL_SIZE_COLS.some(col => toNumber(state.values.get(`${col}${row}`)) !== 0)) return true;
  const markerRef = `BU${row}`;
  return state.changedCells.has(markerRef) && normalizeInputValue(state.values.get(markerRef)) !== '';
}

function parsePlacedSizeQty(value) {
  const result = [];
  String(value || '').split(/[,;]+/).forEach(part => {
    const match = part.trim().match(/^(.+?)\s*\/\s*(-?[0-9]+(?:[.,][0-9]+)?)$/);
    if (match) result.push([match[1].trim(), normalizeInputValue(match[2])]);
  });
  return result;
}

function chooseSizeColumn(state, size) {
  const candidates = state.headers.filter(header => normalizeKey(header.label) === normalizeKey(size));
  if (!candidates.length) return '';
  const withProduction = candidates.find(header => {
    let total = 0;
    for (let row = 2; row <= 6; row++) total += toNumber(state.values.get(`${header.col}${row}`));
    return total > 0;
  });
  return (withProduction || candidates[0]).col;
}

function extractMarkerCode(markerName) {
  const text = String(markerName || '').trim();
  if (!text) return '';
  const parts = text.split('-').map(part => part.trim()).filter(Boolean);
  return parts.at(-1) || text;
}

function markerMatchesGroup(code, groupId) {
  const key = String(code).toUpperCase();
  if (groupId === 'lining') return /^L\d+/.test(key);
  if (groupId === 'trim') return /^P\d+/.test(key) && !/^PL/.test(key);
  if (groupId === 'glue1') return /^KA/.test(key);
  if (groupId === 'glue2') return /^KB/.test(key);
  if (groupId === 'glue3') return /^KC/.test(key);
  return !(/^L\d+/.test(key) || (/^P\d+/.test(key) && !/^PL/.test(key)) || /^K[ABC]/.test(key));
}

function saveDraft() {
  if (!app.templateBuffer) return;
  const sheets = {};
  for (const [id, state] of app.states.entries()) {
    if (!state.dirty) continue;
    sheets[id] = {
      changedCells: Object.fromEntries(state.changedCells),
      reportRows: state.reportRows,
      reportChanged: state.reportChanged
    };
  }
  const payload = { fileName: app.templateName, fileSize: app.templateSize, sheets, savedAt: new Date().toISOString() };
  localStorage.setItem(DRAFT_KEY, JSON.stringify(payload));
  showMessage('Đã lưu tạm dữ liệu trên trình duyệt này.', 'success');
}

function loadSavedDraft(fileName, fileSize) {
  try {
    const draft = JSON.parse(localStorage.getItem(DRAFT_KEY) || 'null');
    return draft && draft.fileName === fileName && draft.fileSize === fileSize ? draft : null;
  } catch { return null; }
}

function applyDraftToState(state) {
  const draft = app.savedDraft?.sheets?.[state.sheet.id];
  if (!draft) return;
  for (const [ref, value] of Object.entries(draft.changedCells || {})) setStateCell(state, ref, value);
  if (draft.reportChanged) {
    state.reportRows = deepClone(draft.reportRows || []);
    state.reportChanged = JSON.stringify(state.reportRows) !== JSON.stringify(state.initialReportRows);
  }
}

async function exportWorkbook() {
  if (!app.templateBuffer) return;
  const current = getCurrentState();
  if (current && el.reportPaste.value.trim() !== reportRowsToText(current.reportRows).trim()) applyReportText(false);

  for (const state of app.states.values()) {
    if (state.reportRows.length > reportWritableRows(state).length) {
      showMessage(`Sheet “${state.sheet.name}” có report vượt số dòng cho phép.`, 'error');
      return;
    }
  }

  showLoading('Đang ghi dữ liệu và đóng gói file Excel…');
  el.exportBtn.disabled = true;
  el.exportBtnBottom.disabled = true;

  try {
    const zip = await JSZip.loadAsync(app.templateBuffer.slice(0));
    for (const state of app.states.values()) {
      if (!state.dirty) continue;
      const xmlText = await zip.file(state.sheet.path).async('string');
      const doc = parseXml(xmlText);
      const cellMap = buildCellMap(doc);

      for (const [ref, value] of state.changedCells.entries()) {
        setCellValue(doc, cellMap, ref, value, inferCellType(ref));
      }

      if (state.reportChanged) {
        const writableRows = reportWritableRows(state);
        for (const row of writableRows) {
          for (const col of REPORT.cols) setCellValue(doc, cellMap, `${col}${row}`, '', inferCellType(`${col}${row}`));
        }
        state.reportRows.forEach((record, index) => {
          const row = writableRows[index];
          if (row === undefined) return;
          REPORT.cols.forEach((col, colIndex) => setCellValue(doc, cellMap, `${col}${row}`, record[colIndex] ?? '', inferCellType(`${col}${row}`)));
        });
      }
      zip.file(state.sheet.path, serializeXml(doc));
    }

    await forceFullRecalculation(zip);
    const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    const baseName = app.templateName.replace(/\.xlsx$/i, '');
    const date = new Date().toISOString().slice(0, 10);
    downloadBlob(blob, `${sanitizeFileName(baseName)}_DA_NHAP_${date}.xlsx`);
    showMessage(`Đã xuất file Excel. ${app.dirtySheets.size || 0} sheet có dữ liệu chỉnh sửa. Excel sẽ tự tính lại công thức khi mở file.`, 'success');
  } catch (error) {
    console.error(error);
    showMessage(`Không thể xuất file: ${error.message || error}`, 'error');
  } finally {
    hideLoading();
    updateSummaryAndValidation();
  }
}

async function forceFullRecalculation(zip) {
  const workbookFile = zip.file('xl/workbook.xml');
  if (workbookFile) {
    const doc = parseXml(await workbookFile.async('string'));
    let calcPr = doc.getElementsByTagNameNS(XLSX_NS, 'calcPr')[0];
    if (!calcPr) {
      calcPr = doc.createElementNS(XLSX_NS, 'calcPr');
      doc.documentElement.appendChild(calcPr);
    }
    calcPr.setAttribute('calcMode', 'auto');
    calcPr.setAttribute('fullCalcOnLoad', '1');
    calcPr.setAttribute('forceFullCalc', '1');
    calcPr.setAttribute('calcId', '191029');
    zip.file('xl/workbook.xml', serializeXml(doc));
  }

  zip.remove('xl/calcChain.xml');

  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (relsFile) {
    const doc = parseXml(await relsFile.async('string'));
    for (const rel of Array.from(doc.getElementsByTagNameNS(PKG_REL_NS, 'Relationship'))) {
      if ((rel.getAttribute('Type') || '').endsWith('/calcChain')) rel.parentNode.removeChild(rel);
    }
    zip.file('xl/_rels/workbook.xml.rels', serializeXml(doc));
  }

  const typesFile = zip.file('[Content_Types].xml');
  if (typesFile) {
    const doc = parseXml(await typesFile.async('string'));
    for (const node of Array.from(doc.documentElement.children)) {
      if ((node.getAttribute('PartName') || '').toLowerCase() === '/xl/calcchain.xml') node.parentNode.removeChild(node);
    }
    zip.file('[Content_Types].xml', serializeXml(doc));
  }
}

function inferCellType(ref) {
  const { col, row } = splitCellRef(ref);
  if (col === 'A' && row >= 2 && row <= 6) return 'text';
  if (col === 'BU') return 'text';
  if (['CK', 'CL', 'CN'].includes(col)) return 'text';
  if (['CM', 'CO', 'CP', 'CQ'].includes(col)) return 'number';
  return 'number';
}

function setCellValue(doc, cellMap, ref, rawValue, type) {
  const cell = getOrCreateCell(doc, cellMap, ref);
  for (const child of Array.from(cell.children)) {
    if (['f', 'v', 'is'].includes(child.localName)) cell.removeChild(child);
  }
  cell.removeAttribute('t');
  const value = normalizeInputValue(rawValue);
  if (value === '') return;

  if (type === 'number') {
    const number = parseNumber(value);
    if (number !== null) {
      const v = doc.createElementNS(XLSX_NS, 'v');
      v.textContent = String(number);
      cell.appendChild(v);
      return;
    }
  }

  cell.setAttribute('t', 'inlineStr');
  const is = doc.createElementNS(XLSX_NS, 'is');
  const t = doc.createElementNS(XLSX_NS, 't');
  if (/^\s|\s$/.test(String(value))) t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
  t.textContent = String(value);
  is.appendChild(t);
  cell.appendChild(is);
}

function getOrCreateCell(doc, cellMap, ref) {
  if (cellMap.has(ref)) return cellMap.get(ref);
  const { col, row } = splitCellRef(ref);
  const sheetData = doc.getElementsByTagNameNS(XLSX_NS, 'sheetData')[0];
  let rowNode = Array.from(sheetData.getElementsByTagNameNS(XLSX_NS, 'row')).find(node => Number(node.getAttribute('r')) === row);
  if (!rowNode) {
    rowNode = doc.createElementNS(XLSX_NS, 'row');
    rowNode.setAttribute('r', String(row));
    const next = Array.from(sheetData.children).find(node => Number(node.getAttribute('r')) > row);
    sheetData.insertBefore(rowNode, next || null);
  }
  const cell = doc.createElementNS(XLSX_NS, 'c');
  cell.setAttribute('r', ref);
  const targetCol = columnToNumber(col);
  const nextCell = Array.from(rowNode.children).find(node => columnToNumber(splitCellRef(node.getAttribute('r')).col) > targetCol);
  rowNode.insertBefore(cell, nextCell || null);
  cellMap.set(ref, cell);
  return cell;
}

function parseSharedStrings(xmlText) {
  const doc = parseXml(xmlText);
  return Array.from(doc.getElementsByTagNameNS(XLSX_NS, 'si')).map(si =>
    Array.from(si.getElementsByTagNameNS(XLSX_NS, 't')).map(t => t.textContent || '').join('')
  );
}

function buildCellMap(doc) {
  const map = new Map();
  for (const cell of Array.from(doc.getElementsByTagNameNS(XLSX_NS, 'c'))) map.set(cell.getAttribute('r'), cell);
  return map;
}

function getCellValue(cell, sharedStrings) {
  if (!cell) return '';
  const type = cell.getAttribute('t');
  if (type === 'inlineStr') return Array.from(cell.getElementsByTagNameNS(XLSX_NS, 't')).map(t => t.textContent || '').join('');
  const valueNode = Array.from(cell.children).find(node => node.localName === 'v');
  const value = valueNode?.textContent ?? '';
  if (type === 's') return sharedStrings[Number(value)] ?? '';
  if (type === 'b') return value === '1';
  return value;
}

function parseXml(text) {
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  const error = doc.getElementsByTagName('parsererror')[0];
  if (error) throw new Error('Lỗi đọc cấu trúc XML trong file Excel.');
  return doc;
}

function serializeXml(doc) {
  const xml = new XMLSerializer().serializeToString(doc);
  return xml.startsWith('<?xml') ? xml : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${xml}`;
}

function detectInternalBlankRows(existingReportByRow) {
  const rows = [...existingReportByRow.keys()].sort((a, b) => a - b);
  const separators = new Set();
  if (rows.length < 2) return separators;
  const min = rows[0];
  const max = rows.at(-1);
  for (let row = min + 1; row < max; row++) {
    if (!existingReportByRow.has(row) && rows.some(item => item < row) && rows.some(item => item > row)) separators.add(row);
  }
  return separators;
}

function reportWritableRows(state) {
  const rows = [];
  for (let row = REPORT.startRow; row <= REPORT.endRow; row++) if (!state.reportSeparators.has(row)) rows.push(row);
  return rows;
}

function renderPlanGroupOptions() {
  el.planGroupSelect.innerHTML = PLAN_GROUPS.map(group => `<option value="${group.id}">${escapeHtml(group.name)}</option>`).join('');
  el.planGroupSelect.value = app.currentGroup;
}

function renderSheetOptions() {
  if (!app.sheets.length) return;
  el.sheetSelect.innerHTML = app.sheets.map(sheet => {
    const dirty = app.dirtySheets.has(sheet.name) ? '● ' : '';
    return `<option value="${escapeAttr(sheet.id)}">${dirty}${escapeHtml(sheet.name)}</option>`;
  }).join('');
}

function getCurrentState() { return app.states.get(app.currentSheetId); }
function getCurrentGroup() { return PLAN_GROUPS.find(group => group.id === app.currentGroup) || PLAN_GROUPS[0]; }
function groupRowNumbers(group) { const rows = []; for (let row = group.start; row <= group.end; row += group.step) rows.push(row); return rows; }

function columnRange(start, end) {
  const result = [];
  for (let index = columnToNumber(start); index <= columnToNumber(end); index++) result.push(numberToColumn(index));
  return result;
}

function columnToNumber(col) {
  return String(col).split('').reduce((sum, char) => sum * 26 + char.charCodeAt(0) - 64, 0);
}

function numberToColumn(number) {
  let col = '';
  while (number > 0) {
    const remainder = (number - 1) % 26;
    col = String.fromCharCode(65 + remainder) + col;
    number = Math.floor((number - 1) / 26);
  }
  return col;
}

function splitCellRef(ref) {
  const match = String(ref).match(/^([A-Z]+)(\d+)$/);
  if (!match) throw new Error(`Địa chỉ ô không hợp lệ: ${ref}`);
  return { col: match[1], row: Number(match[2]) };
}

function normalizeSheetPath(target) {
  if (!target) return '';
  const cleaned = target.replace(/^\//, '');
  if (cleaned.startsWith('xl/')) return cleaned;
  return `xl/${cleaned.replace(/^\.\.\//, '')}`;
}

function normalizeInputValue(value) {
  if (value === null || value === undefined) return '';
  if (typeof value === 'boolean') return value ? '1' : '0';
  return String(value).trim();
}

function normalizeKey(value) {
  return String(value || '').trim().toUpperCase().replace(/\s+/g, '');
}

function toNumber(value) {
  return parseNumber(value) ?? 0;
}

function parseNumber(value) {
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  let text = String(value ?? '').trim().replace(/\s+/g, '');
  if (!text) return null;
  if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(text)) text = text.replace(/,/g, '');
  else if (/^-?\d+,\d+$/.test(text) && !text.includes('.')) text = text.replace(',', '.');
  if (!/^-?\d+(\.\d+)?$/.test(text)) return null;
  const number = Number(text);
  return Number.isFinite(number) ? number : null;
}

function formatNumber(value) {
  return new Intl.NumberFormat('vi-VN', { maximumFractionDigits: 3 }).format(value || 0);
}

function formatDecimal(value, digits = 3) {
  return new Intl.NumberFormat('vi-VN', {
    minimumFractionDigits: digits,
    maximumFractionDigits: digits
  }).format(value);
}

function formatFileSize(bytes) {
  return bytes >= 1024 * 1024 ? `${(bytes / 1024 / 1024).toFixed(1)} MB` : `${Math.round(bytes / 1024)} KB`;
}

function reportRowsToText(rows) { return rows.map(row => REPORT.cols.map((_, index) => row[index] ?? '').join('\t')).join('\n'); }
function deepClone(value) { return JSON.parse(JSON.stringify(value)); }

function sanitizeFileName(name) {
  return name.replace(/[\\/:*?"<>|]+/g, '_').replace(/\s+/g, ' ').trim();
}

function downloadBlob(blob, fileName) {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

function showMessage(text, type = 'info') {
  el.messageBox.textContent = text;
  el.messageBox.className = `message message--${type}`;
  clearTimeout(showMessage.timer);
  showMessage.timer = setTimeout(() => el.messageBox.classList.add('hidden'), 8000);
}

function showLoading(text) {
  if (!el.loading) return;
  const strong = el.loading.querySelector('strong');
  if (strong && text) strong.textContent = text;
  el.loading.classList.remove('hidden');
}

function hideLoading() { el.loading?.classList.add('hidden'); }

function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>"]/g, char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[char]));
}

function escapeAttr(value) { return escapeHtml(value).replace(/'/g, '&#39;'); }

let fileHandle = null;
let excelState = null;
let undoStack = [];
let saveTimer = null;

// Selection state
let activeCell = null; // { row, col } — col is index into headers
let editingCell = null;
let clipboard = null; // { value, type: 'cell'|'row' }

// References
const $ = (id) => document.getElementById(id);

document.addEventListener('DOMContentLoaded', () => {
  $('open-file-btn').addEventListener('click', openFile);
  $('create-new-btn').addEventListener('click', createNewFile);
  $('refresh-btn').addEventListener('click', refreshFromDisk);
  $('change-file-btn').addEventListener('click', openFile);
  $('download-btn').addEventListener('click', downloadExcel);
  $('add-row-btn').addEventListener('click', addEmptyRow);
  $('add-col-btn').addEventListener('click', addColumn);
  $('del-row-btn').addEventListener('click', () => { if (activeCell) deleteRow(activeCell.row); });
  $('del-col-btn').addEventListener('click', () => { if (activeCell) deleteColumn(activeCell.col); });
  $('clear-cell-btn').addEventListener('click', clearActiveCell);
  $('undo-btn').addEventListener('click', undo);
  $('bulk-paste-btn').addEventListener('click', bulkPaste);
  $('help-btn').addEventListener('click', showShortcutHelp);

  // Value bar editing
  const valueInput = $('value-input');
  valueInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { commitValueBar(); e.preventDefault(); }
    if (e.key === 'Escape') { cancelValueBar(); e.preventDefault(); }
  });
  valueInput.addEventListener('blur', commitValueBar);

  // Search
  $('search-input').addEventListener('input', debounce(onSearch, 200));

  // Keyboard navigation
  document.addEventListener('keydown', handleKeyDown);

  // Click outside context menu closes it
  document.addEventListener('click', () => hideContextMenu());

  // Context menu items
  $('ctx-menu').querySelectorAll('.ctx-item').forEach(item => {
    item.addEventListener('click', (e) => {
      e.stopPropagation();
      handleContextAction(item.dataset.action);
      hideContextMenu();
    });
  });

  // Listen for storage changes (background paste)
  chrome.storage.onChanged.addListener((changes, area) => {
    if (area === 'local' && changes.excelState) {
      const newState = changes.excelState.newValue;
      if (newState && newState._pendingWrite) {
        pushUndo();
        delete newState._pendingWrite;
        excelState = newState;

        // If manager section is hidden (first paste with no file), show it
        if (!$('manager-section').classList.contains('hidden') === false || $('upload-section').classList.contains('hidden') === false) {
          $('upload-section').classList.add('hidden');
          $('manager-section').classList.remove('hidden');
          $('file-name-display').textContent = excelState.fileName || 'Unsaved';
        }

        renderSpreadsheet();
        highlightLastRow();
        writeToFile();
      }
    }
  });

  // Restore state on load
  chrome.storage.local.get('excelState', (result) => {
    if (result.excelState) {
      excelState = result.excelState;
      $('upload-section').classList.add('hidden');
      $('manager-section').classList.remove('hidden');
      $('file-name-display').textContent = excelState.fileName || 'Unsaved';
      renderSpreadsheet();
      updateSaveStatus('error', '⚠ No file linked');
      $('subtitle').textContent = `${excelState.rows.length} rows loaded — Click 📂 File to reconnect, or ⬇️ Download to save.`;
    }
  });
});

// ═══════════════════════════════════════
// File Operations
// ═══════════════════════════════════════

async function openFile() {
  try {
    const [handle] = await window.showOpenFilePicker({
      types: [{
        description: 'Excel Files',
        accept: {
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
          'application/vnd.ms-excel': ['.xls'],
          'text/csv': ['.csv']
        }
      }]
    });
    fileHandle = handle;
    const perm = await fileHandle.requestPermission({ mode: 'readwrite' });
    if (perm !== 'granted') {
      showStatus('Permission denied — cannot save to file.', 'error');
      return;
    }
    await readFromDisk();
    $('upload-section').classList.add('hidden');
    $('manager-section').classList.remove('hidden');
    $('subtitle').textContent = 'Real-time saving active. Keep this tab open.';
    showStatus('File connected! Real-time saving is active.', 'success');
  } catch (err) {
    if (err.name !== 'AbortError') showStatus('Error: ' + err.message, 'error');
  }
}

const ZI_DEFAULT_HEADERS = ['COMPANY_NAME', 'SECTOR', 'POC1', 'DESIGNATION', 'PHONE_NUMBER', 'MAIL', 'POC2', 'DESIGNATION_2', 'PHONE', 'MAIL_2'];

async function createNewFile() {
  try {
    const handle = await window.showSaveFilePicker({
      suggestedName: 'scrapdata.xlsx',
      types: [{
        description: 'Excel Files',
        accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] }
      }]
    });
    fileHandle = handle;
    const perm = await fileHandle.requestPermission({ mode: 'readwrite' });
    if (perm !== 'granted') {
      showStatus('Permission denied — cannot save to file.', 'error');
      return;
    }

    // Check if there's existing data in storage (buffered from sidebar pastes)
    const result = await chrome.storage.local.get('excelState');
    if (result.excelState && result.excelState.rows && result.excelState.rows.length > 0) {
      // Keep the existing buffered data, just update the filename
      excelState = result.excelState;
      excelState.fileName = handle.name;
      if (!excelState.sheetName) excelState.sheetName = 'Sheet1';
    } else {
      // Brand new empty sheet with ZoomInfo headers
      excelState = {
        fileName: handle.name,
        headers: ZI_DEFAULT_HEADERS,
        rows: [],
        sheetName: 'Sheet1'
      };
    }

    undoStack = [];
    updateUndoBtn();
    activeCell = null;
    updateToolbarState();

    await chrome.storage.local.set({ excelState });
    chrome.runtime.sendMessage({ action: 'updateMenus', headers: excelState.headers });

    // Write to disk immediately
    await writeToFile();

    $('upload-section').classList.add('hidden');
    $('manager-section').classList.remove('hidden');
    $('file-name-display').textContent = handle.name;
    $('subtitle').textContent = 'Real-time saving active. Keep this tab open.';
    renderSpreadsheet();
    const rowCount = excelState.rows.length;
    showStatus(`File created with ${rowCount} existing row${rowCount !== 1 ? 's' : ''}. Real-time saving is active.`, 'success');
  } catch (err) {
    if (err.name !== 'AbortError') showStatus('Error: ' + err.message, 'error');
  }
}

async function downloadExcel() {
  if (!excelState) { showStatus('No data to download.', 'error'); return; }
  try {
    const ws = XLSX.utils.json_to_sheet(excelState.rows, { header: excelState.headers });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, excelState.sheetName || 'Sheet1');
    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = excelState.fileName || 'scrapdata.xlsx';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    showStatus('Downloaded ' + (excelState.fileName || 'scrapdata.xlsx'), 'success');
  } catch (err) {
    showStatus('Download error: ' + err.message, 'error');
  }
}

async function readFromDisk() {
  if (!fileHandle) return;
  const file = await fileHandle.getFile();
  const data = await file.arrayBuffer();
  let workbook;
  try { workbook = XLSX.read(data); } catch (err) {
    showStatus('Cannot read file: ' + err.message, 'error');
    return;
  }
  const sheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const allData = XLSX.utils.sheet_to_json(sheet, { header: 1 });

  if (allData.length === 0) {
    showStatus('File is empty! Add headers to the first row.', 'error');
    return;
  }

  const rawHeaders = allData[0].map(h => h != null ? String(h).trim() : '');
  const headers = [];
  const seen = {};
  rawHeaders.forEach(h => {
    if (!h) return;
    let name = h;
    if (seen[name]) { let n = 2; while (seen[name + '_' + n]) n++; name = name + '_' + n; }
    seen[name] = true;
    headers.push(name);
  });

  if (headers.length === 0) {
    showStatus('No column headers found in row 1!', 'error');
    return;
  }

  const rows = [];
  for (let i = 1; i < allData.length; i++) {
    const row = {};
    let hasData = false;
    headers.forEach((h, idx) => {
      const val = allData[i][idx];
      row[h] = val != null ? String(val) : '';
      if (row[h]) hasData = true;
    });
    if (hasData) rows.push(row);
  }

  excelState = { fileName: file.name, headers, rows, sheetName };
  undoStack = [];
  updateUndoBtn();
  activeCell = null;
  updateToolbarState();

  await chrome.storage.local.set({ excelState });
  chrome.runtime.sendMessage({ action: 'updateMenus', headers });

  $('file-name-display').textContent = file.name;
  updateSaveStatus('saved', 'Saved ✓');
  renderSpreadsheet();
}

async function refreshFromDisk() {
  if (!fileHandle) { showStatus('No file connected. Click 📂 to select.', 'error'); return; }
  await readFromDisk();
  showStatus('Refreshed from disk!', 'success');
}

// ═══════════════════════════════════════
// Write with debounce
// ═══════════════════════════════════════

function scheduleWrite() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => writeToFile(), 300);
}

async function writeToFile() {
  if (!fileHandle) {
    updateSaveStatus('error', '⚠ No file linked');
    // Data is safe in chrome.storage — just can't write to disk
    return;
  }
  updateSaveStatus('saving', 'Saving...');
  try {
    const ws = XLSX.utils.json_to_sheet(excelState.rows, { header: excelState.headers });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, excelState.sheetName || 'Sheet1');
    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const writable = await fileHandle.createWritable();
    await writable.write(new Blob([wbout], { type: 'application/octet-stream' }));
    await writable.close();
    updateSaveStatus('saved', 'Saved ✓');
  } catch (err) {
    updateSaveStatus('error', 'Save failed');
    showStatus('Save error: ' + err.message, 'error');
  }
}

// ═══════════════════════════════════════
// Undo
// ═══════════════════════════════════════

function pushUndo() {
  if (!excelState) return;
  undoStack.push(JSON.stringify({ headers: excelState.headers, rows: excelState.rows }));
  if (undoStack.length > 30) undoStack.shift();
  updateUndoBtn();
}

async function undo() {
  if (undoStack.length === 0) return;
  const prev = JSON.parse(undoStack.pop());
  excelState.headers = prev.headers;
  excelState.rows = prev.rows;
  await chrome.storage.local.set({ excelState });
  chrome.runtime.sendMessage({ action: 'updateMenus', headers: excelState.headers });
  renderSpreadsheet();
  writeToFile();
  updateUndoBtn();
  setLastAction('Undone');
}

function updateUndoBtn() {
  const btn = $('undo-btn');
  btn.disabled = undoStack.length === 0;
  btn.textContent = undoStack.length > 0 ? `↩ Undo (${undoStack.length})` : '↩ Undo';
  btn.title = undoStack.length > 0 ? `Undo (${undoStack.length} steps) ⌘Z` : 'Nothing to undo';
}

// ═══════════════════════════════════════
// Render Spreadsheet
// ═══════════════════════════════════════

function renderSpreadsheet() {
  if (!excelState) return;
  const thead = $('spreadsheet-head');
  const tbody = $('spreadsheet-body');

  // Header
  let headHtml = '<tr><th class="row-num-col">#</th>';
  excelState.headers.forEach((h, i) => {
    const cls = activeCell && activeCell.col === i ? ' selected-col' : '';
    headHtml += `<th class="${cls}" data-col-idx="${i}">${esc(h)}</th>`;
  });
  headHtml += '</tr>';
  thead.innerHTML = headHtml;

  // Header click → select column
  thead.querySelectorAll('th[data-col-idx]').forEach(th => {
    th.addEventListener('click', () => {
      activeCell = { row: 0, col: parseInt(th.dataset.colIdx) };
      renderSpreadsheet();
      updateToolbarState();
    });
    th.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      activeCell = { row: 0, col: parseInt(th.dataset.colIdx) };
      updateToolbarState();
      showContextMenu(e.clientX, e.clientY);
    });
  });

  // Data rows
  let bodyHtml = '';
  excelState.rows.forEach((row, ri) => {
    const rowSel = activeCell && activeCell.row === ri ? ' selected-row' : '';
    bodyHtml += `<tr data-row="${ri}" class="${rowSel}">`;
    const rnCls = activeCell && activeCell.row === ri ? 'row-num selected-row' : 'row-num';
    bodyHtml += `<td class="${rnCls}" data-row="${ri}">${ri + 1}</td>`;
    excelState.headers.forEach((h, ci) => {
      const val = row[h] || '';
      const isActive = activeCell && activeCell.row === ri && activeCell.col === ci;
      let cls = 'cell';
      if (!val) cls += ' empty-cell';
      if (isActive) cls += ' active-cell';
      if (searchHits.has(`${ri}:${ci}`)) cls += ' search-hit';
      bodyHtml += `<td class="${cls}" data-row="${ri}" data-col="${ci}" title="${escAttr(val)}">${esc(val)}</td>`;
    });
    bodyHtml += '</tr>';
  });
  tbody.innerHTML = bodyHtml;

  // Cell click → select
  tbody.querySelectorAll('td.cell').forEach(td => {
    td.addEventListener('click', () => {
      selectCell(parseInt(td.dataset.row), parseInt(td.dataset.col));
    });
    td.addEventListener('dblclick', () => {
      selectCell(parseInt(td.dataset.row), parseInt(td.dataset.col));
      startEditingInline(td);
    });
    td.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      selectCell(parseInt(td.dataset.row), parseInt(td.dataset.col));
      showContextMenu(e.clientX, e.clientY);
    });
  });

  // Row num click → select row
  tbody.querySelectorAll('td.row-num').forEach(td => {
    td.addEventListener('click', () => {
      activeCell = { row: parseInt(td.dataset.row), col: 0 };
      renderSpreadsheet();
      updateToolbarState();
    });
    td.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      activeCell = { row: parseInt(td.dataset.row), col: 0 };
      updateToolbarState();
      showContextMenu(e.clientX, e.clientY);
    });
  });

  updateFooter();
  updateValueBar();
}

// ═══════════════════════════════════════
// Cell Selection & Navigation
// ═══════════════════════════════════════

function selectCell(row, col) {
  if (editingCell) commitEdit();
  activeCell = { row, col };
  renderSpreadsheet();
  updateToolbarState();
  scrollCellIntoView(row, col);
}

function scrollCellIntoView(row, col) {
  const tbody = $('spreadsheet-body');
  const tr = tbody.children[row];
  if (!tr) return;
  const td = tr.children[col + 1]; // +1 for row-num col
  if (td) td.scrollIntoView({ block: 'nearest', inline: 'nearest' });
}

function handleKeyDown(e) {
  // Undo
  if ((e.ctrlKey || e.metaKey) && e.key === 'z' && undoStack.length > 0) {
    e.preventDefault();
    undo();
    return;
  }

  // If editing inline, don't handle navigation
  if (editingCell) return;

  // If value bar is focused, don't handle arrow navigation
  if (document.activeElement === $('value-input')) return;
  if (document.activeElement === $('search-input')) return;

  if (!activeCell || !excelState) return;
  const maxRow = excelState.rows.length - 1;
  const maxCol = excelState.headers.length - 1;

  switch (e.key) {
    case 'ArrowUp':
      e.preventDefault();
      if (activeCell.row > 0) selectCell(activeCell.row - 1, activeCell.col);
      break;
    case 'ArrowDown':
      e.preventDefault();
      if (activeCell.row < maxRow) selectCell(activeCell.row + 1, activeCell.col);
      break;
    case 'ArrowLeft':
      e.preventDefault();
      if (activeCell.col > 0) selectCell(activeCell.row, activeCell.col - 1);
      break;
    case 'ArrowRight':
      e.preventDefault();
      if (activeCell.col < maxCol) selectCell(activeCell.row, activeCell.col + 1);
      break;
    case 'Tab':
      e.preventDefault();
      if (e.shiftKey) {
        if (activeCell.col > 0) selectCell(activeCell.row, activeCell.col - 1);
        else if (activeCell.row > 0) selectCell(activeCell.row - 1, maxCol);
      } else {
        if (activeCell.col < maxCol) selectCell(activeCell.row, activeCell.col + 1);
        else if (activeCell.row < maxRow) selectCell(activeCell.row + 1, 0);
      }
      break;
    case 'Enter':
      e.preventDefault();
      startEditingActiveCell();
      break;
    case 'F2':
      e.preventDefault();
      startEditingActiveCell();
      break;
    case 'Delete':
    case 'Backspace':
      e.preventDefault();
      clearActiveCell();
      break;
    case 'Escape':
      activeCell = null;
      renderSpreadsheet();
      updateToolbarState();
      break;
    default:
      // Ctrl/Cmd shortcuts
      if (e.ctrlKey || e.metaKey) {
        switch (e.key.toLowerCase()) {
          case 'c': e.preventDefault(); copyCell(); break;
          case 'x': e.preventDefault(); cutCell(); break;
          case 'v': e.preventDefault(); bulkPaste(); break;
          case 'd': e.preventDefault(); duplicateRow(); break;
          case 'f': e.preventDefault(); $('search-input').focus(); break;
          case 'home': e.preventDefault(); selectCell(0, 0); break;
          case 'end': e.preventDefault(); selectCell(maxRow, maxCol); break;
        }
        return;
      }
      // ? key for shortcut help
      if (e.key === '?' && !e.ctrlKey && !e.metaKey) {
        showShortcutHelp();
        return;
      }
      // Typing starts editing
      if (e.key.length === 1 && !e.altKey) {
        e.preventDefault();
        startEditingActiveCell(e.key);
      }
  }
}

// ═══════════════════════════════════════
// Inline Cell Editing
// ═══════════════════════════════════════

function startEditingActiveCell(initialChar) {
  if (!activeCell || !excelState) return;
  const tbody = $('spreadsheet-body');
  const tr = tbody.children[activeCell.row];
  if (!tr) return;
  const td = tr.children[activeCell.col + 1];
  if (!td) return;
  startEditingInline(td, initialChar);
}

function startEditingInline(td, initialChar) {
  if (editingCell) commitEdit();
  const row = parseInt(td.dataset.row);
  const colIdx = parseInt(td.dataset.col);
  const col = excelState.headers[colIdx];
  const currentVal = excelState.rows[row][col] || '';

  editingCell = { row, colIdx, col, td, originalVal: currentVal };

  td.classList.add('editing');
  td.classList.remove('empty-cell');
  td.textContent = '';

  const input = document.createElement('input');
  input.type = 'text';
  input.value = initialChar !== undefined ? initialChar : currentVal;
  input.className = 'cell-input';
  td.appendChild(input);
  input.focus();
  if (initialChar !== undefined) {
    input.setSelectionRange(input.value.length, input.value.length);
  } else {
    input.select();
  }

  input.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      commitEdit();
      // Move down after Enter
      if (activeCell && activeCell.row < excelState.rows.length - 1) {
        selectCell(activeCell.row + 1, activeCell.col);
      }
    } else if (e.key === 'Tab') {
      e.preventDefault();
      commitEdit();
      const maxCol = excelState.headers.length - 1;
      if (e.shiftKey) {
        if (activeCell.col > 0) selectCell(activeCell.row, activeCell.col - 1);
      } else {
        if (activeCell.col < maxCol) selectCell(activeCell.row, activeCell.col + 1);
        else if (activeCell.row < excelState.rows.length - 1) selectCell(activeCell.row + 1, 0);
      }
    } else if (e.key === 'Escape') {
      cancelEdit();
    }
    e.stopPropagation();
  });

  input.addEventListener('blur', () => {
    // Small delay to allow keydown handlers to fire first
    setTimeout(() => { if (editingCell && editingCell.td === td) commitEdit(); }, 50);
  });

  // Sync value bar
  $('value-input').value = input.value;
  input.addEventListener('input', () => {
    $('value-input').value = input.value;
  });
}

function commitEdit() {
  if (!editingCell) return;
  const { row, col, td, originalVal } = editingCell;
  const input = td.querySelector('input');
  const newVal = input ? input.value : originalVal;
  editingCell = null;

  if (newVal !== originalVal) {
    pushUndo();
    excelState.rows[row][col] = newVal;
    chrome.storage.local.set({ excelState });
    scheduleWrite();
    setLastAction(`Edited R${row + 1}C${excelState.headers.indexOf(col) + 1}`);
  }

  td.classList.remove('editing');
  td.textContent = newVal;
  td.title = newVal;
  td.classList.toggle('empty-cell', !newVal);
  updateValueBar();
}

function cancelEdit() {
  if (!editingCell) return;
  const { td, originalVal } = editingCell;
  editingCell = null;
  td.classList.remove('editing');
  td.textContent = originalVal;
  td.title = originalVal;
  td.classList.toggle('empty-cell', !originalVal);
  updateValueBar();
}

// ═══════════════════════════════════════
// Value Bar
// ═══════════════════════════════════════

function updateValueBar() {
  const vi = $('value-input');
  if (!activeCell || !excelState) {
    vi.value = '';
    vi.disabled = true;
    $('cell-ref').textContent = '—';
    return;
  }
  const col = excelState.headers[activeCell.col];
  const val = excelState.rows[activeCell.row] ? excelState.rows[activeCell.row][col] || '' : '';
  vi.value = val;
  vi.disabled = false;
  $('cell-ref').textContent = `R${activeCell.row + 1} · ${col}`;
}

function commitValueBar() {
  if (!activeCell || !excelState) return;
  const vi = $('value-input');
  const col = excelState.headers[activeCell.col];
  const oldVal = excelState.rows[activeCell.row][col] || '';
  const newVal = vi.value;
  if (newVal !== oldVal) {
    pushUndo();
    excelState.rows[activeCell.row][col] = newVal;
    chrome.storage.local.set({ excelState });
    renderSpreadsheet();
    scheduleWrite();
    setLastAction(`Edited R${activeCell.row + 1} · ${col}`);
  }
}

function cancelValueBar() {
  updateValueBar(); // reset to stored value
  $('value-input').blur();
}

// ═══════════════════════════════════════
// Row & Column Operations
// ═══════════════════════════════════════

async function addEmptyRow() {
  if (!excelState) return;
  pushUndo();
  const newRow = {};
  excelState.headers.forEach(h => { newRow[h] = ''; });
  excelState.rows.push(newRow);
  await saveAndRender();
  const container = $('spreadsheet-container');
  container.scrollTop = container.scrollHeight;
  setLastAction('Row added');
}

async function insertRowAt(idx) {
  if (!excelState) return;
  pushUndo();
  const newRow = {};
  excelState.headers.forEach(h => { newRow[h] = ''; });
  excelState.rows.splice(idx, 0, newRow);
  if (activeCell && activeCell.row >= idx) activeCell.row++;
  await saveAndRender();
  setLastAction(`Row inserted at ${idx + 1}`);
}

async function deleteRow(rowIdx) {
  if (!excelState || rowIdx < 0 || rowIdx >= excelState.rows.length) return;
  if (!confirm(`Delete row ${rowIdx + 1}?`)) return;
  pushUndo();
  excelState.rows.splice(rowIdx, 1);
  if (activeCell) {
    if (activeCell.row >= excelState.rows.length) activeCell.row = Math.max(0, excelState.rows.length - 1);
    if (excelState.rows.length === 0) activeCell = null;
  }
  await saveAndRender();
  setLastAction(`Row ${rowIdx + 1} deleted`);
}

async function addColumn() {
  if (!excelState) return;
  const name = prompt('New column name:');
  if (!name || !name.trim()) return;
  const colName = name.trim();
  if (excelState.headers.includes(colName)) {
    showStatus('Column "' + colName + '" already exists!', 'error');
    return;
  }
  pushUndo();
  excelState.headers.push(colName);
  excelState.rows.forEach(r => { r[colName] = ''; });
  await saveAndRender();
  chrome.runtime.sendMessage({ action: 'updateMenus', headers: excelState.headers });
  setLastAction(`Column "${colName}" added`);
}

async function insertColumnAt(idx, side) {
  if (!excelState) return;
  const name = prompt('New column name:');
  if (!name || !name.trim()) return;
  const colName = name.trim();
  if (excelState.headers.includes(colName)) {
    showStatus('Column "' + colName + '" already exists!', 'error');
    return;
  }
  pushUndo();
  const insertIdx = side === 'right' ? idx + 1 : idx;
  excelState.headers.splice(insertIdx, 0, colName);
  excelState.rows.forEach(r => { r[colName] = ''; });
  if (activeCell && activeCell.col >= insertIdx) activeCell.col++;
  await saveAndRender();
  chrome.runtime.sendMessage({ action: 'updateMenus', headers: excelState.headers });
  setLastAction(`Column "${colName}" inserted`);
}

async function deleteColumn(colIdx) {
  if (!excelState || colIdx < 0 || colIdx >= excelState.headers.length) return;
  const colName = excelState.headers[colIdx];
  if (!confirm(`Delete column "${colName}" and all its data?`)) return;
  pushUndo();
  excelState.headers.splice(colIdx, 1);
  excelState.rows.forEach(r => { delete r[colName]; });
  if (activeCell) {
    if (activeCell.col >= excelState.headers.length) activeCell.col = Math.max(0, excelState.headers.length - 1);
    if (excelState.headers.length === 0) activeCell = null;
  }
  await saveAndRender();
  chrome.runtime.sendMessage({ action: 'updateMenus', headers: excelState.headers });
  setLastAction(`Column "${colName}" deleted`);
}

async function renameColumn(colIdx) {
  if (!excelState || colIdx < 0 || colIdx >= excelState.headers.length) return;
  const oldName = excelState.headers[colIdx];
  const newName = prompt('Rename column:', oldName);
  if (!newName || !newName.trim() || newName.trim() === oldName) return;
  const colName = newName.trim();
  if (excelState.headers.includes(colName)) {
    showStatus('Column "' + colName + '" already exists!', 'error');
    return;
  }
  pushUndo();
  excelState.headers[colIdx] = colName;
  excelState.rows.forEach(r => {
    r[colName] = r[oldName] || '';
    delete r[oldName];
  });
  await saveAndRender();
  chrome.runtime.sendMessage({ action: 'updateMenus', headers: excelState.headers });
  setLastAction(`Renamed "${oldName}" → "${colName}"`);
}

async function clearActiveCell() {
  if (!activeCell || !excelState) return;
  const col = excelState.headers[activeCell.col];
  if (!excelState.rows[activeCell.row]) return;
  const oldVal = excelState.rows[activeCell.row][col];
  if (!oldVal) return;
  pushUndo();
  excelState.rows[activeCell.row][col] = '';
  await saveAndRender();
  setLastAction(`Cleared R${activeCell.row + 1} · ${col}`);
}

// ═══════════════════════════════════════
// Sort
// ═══════════════════════════════════════

async function sortColumn(colIdx, direction) {
  if (!excelState || colIdx < 0) return;
  pushUndo();
  const col = excelState.headers[colIdx];
  excelState.rows.sort((a, b) => {
    const va = (a[col] || '').toLowerCase();
    const vb = (b[col] || '').toLowerCase();
    const na = parseFloat(va), nb = parseFloat(vb);
    if (!isNaN(na) && !isNaN(nb)) return direction === 'asc' ? na - nb : nb - na;
    return direction === 'asc' ? va.localeCompare(vb) : vb.localeCompare(va);
  });
  await saveAndRender();
  setLastAction(`Sorted by "${col}" ${direction === 'asc' ? 'A→Z' : 'Z→A'}`);
}

// ═══════════════════════════════════════
// Search
// ═══════════════════════════════════════

let searchHits = new Set();

function onSearch() {
  const q = $('search-input').value.trim().toLowerCase();
  searchHits = new Set();
  if (q && excelState) {
    excelState.rows.forEach((row, ri) => {
      excelState.headers.forEach((h, ci) => {
        if ((row[h] || '').toLowerCase().includes(q)) {
          searchHits.add(`${ri}:${ci}`);
        }
      });
    });
  }
  renderSpreadsheet();
  // Scroll to first hit
  if (searchHits.size > 0) {
    const first = [...searchHits][0].split(':').map(Number);
    scrollCellIntoView(first[0], first[1]);
  }
}

// ═══════════════════════════════════════
// Context Menu
// ═══════════════════════════════════════

function showContextMenu(x, y) {
  const menu = $('ctx-menu');
  menu.classList.remove('hidden');
  menu.style.left = Math.min(x, window.innerWidth - 220) + 'px';
  menu.style.top = Math.min(y, window.innerHeight - 350) + 'px';
}

function hideContextMenu() {
  $('ctx-menu').classList.add('hidden');
}

function handleContextAction(action) {
  if (!activeCell || !excelState) return;
  switch (action) {
    case 'edit': startEditingActiveCell(); break;
    case 'clear-cell': clearActiveCell(); break;
    case 'insert-row-above': insertRowAt(activeCell.row); break;
    case 'insert-row-below': insertRowAt(activeCell.row + 1); break;
    case 'del-row': deleteRow(activeCell.row); break;
    case 'insert-col-left': insertColumnAt(activeCell.col, 'left'); break;
    case 'insert-col-right': insertColumnAt(activeCell.col, 'right'); break;
    case 'rename-col': renameColumn(activeCell.col); break;
    case 'del-col': deleteColumn(activeCell.col); break;
    case 'sort-asc': sortColumn(activeCell.col, 'asc'); break;
    case 'sort-desc': sortColumn(activeCell.col, 'desc'); break;
  }
}

// ═══════════════════════════════════════
// Toolbar State
// ═══════════════════════════════════════

function updateToolbarState() {
  const hasCell = !!activeCell;
  $('del-row-btn').disabled = !hasCell;
  $('del-col-btn').disabled = !hasCell;
  $('clear-cell-btn').disabled = !hasCell;
  updateValueBar();
  updateCursorInfo();
}

function updateCursorInfo() {
  const el = $('cursor-info');
  if (!activeCell || !excelState) {
    el.textContent = '';
    return;
  }
  el.textContent = `R${activeCell.row + 1}C${activeCell.col + 1} · ${excelState.headers[activeCell.col]}`;
}

// ═══════════════════════════════════════
// Helpers
// ═══════════════════════════════════════

async function saveAndRender() {
  await chrome.storage.local.set({ excelState });
  renderSpreadsheet();
  scheduleWrite();
}

function highlightLastRow() {
  const tbody = $('spreadsheet-body');
  const rows = tbody.querySelectorAll('tr');
  const last = rows[rows.length - 1];
  if (last) {
    last.classList.add('highlight-row');
    last.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
  }
}

function updateFooter() {
  if (!excelState) return;
  $('row-count-display').textContent = `${excelState.rows.length} rows · ${excelState.headers.length} columns`;
}

function updateSaveStatus(type, text) {
  const badge = $('save-status');
  badge.textContent = text;
  badge.className = 'save-badge ' + type;
}

function setLastAction(text) {
  const el = $('last-action');
  el.textContent = text;
  setTimeout(() => { if (el.textContent === text) el.textContent = ''; }, 3000);
}

function esc(text) {
  const div = document.createElement('div');
  div.textContent = text;
  return div.innerHTML;
}

function escAttr(text) {
  return String(text).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function showStatus(msg, type) {
  const el = $('status-bar');
  el.textContent = msg;
  el.className = type;
  setTimeout(() => { el.className = 'hidden'; }, 4000);
}

function debounce(fn, ms) {
  let t;
  return function (...a) { clearTimeout(t); t = setTimeout(() => fn.apply(this, a), ms); };
}

// ═══════════════════════════════════════
// Clipboard & Row Operations
// ═══════════════════════════════════════

function copyCell() {
  if (!activeCell || !excelState) return;
  const col = excelState.headers[activeCell.col];
  clipboard = { value: excelState.rows[activeCell.row][col] || '', type: 'cell' };
  setLastAction('Copied');
}

async function cutCell() {
  if (!activeCell || !excelState) return;
  const col = excelState.headers[activeCell.col];
  clipboard = { value: excelState.rows[activeCell.row][col] || '', type: 'cell' };
  pushUndo();
  excelState.rows[activeCell.row][col] = '';
  await saveAndRender();
  setLastAction('Cut');
}

async function pasteCell() {
  if (!activeCell || !excelState || !clipboard) return;
  const col = excelState.headers[activeCell.col];
  pushUndo();
  excelState.rows[activeCell.row][col] = clipboard.value;
  await saveAndRender();
  setLastAction('Pasted');
}

async function duplicateRow() {
  if (!activeCell || !excelState) return;
  const srcRow = excelState.rows[activeCell.row];
  if (!srcRow) return;
  pushUndo();
  const newRow = {};
  excelState.headers.forEach(h => { newRow[h] = srcRow[h] || ''; });
  excelState.rows.splice(activeCell.row + 1, 0, newRow);
  await saveAndRender();
  selectCell(activeCell.row + 1, activeCell.col);
  setLastAction(`Row ${activeCell.row} duplicated`);
}

// ═══════════════════════════════════════
// Bulk Paste — paste tab/newline-separated text across cells
// ═══════════════════════════════════════

async function bulkPaste() {
  if (!excelState) return;
  let text;
  try { text = await navigator.clipboard.readText(); } catch {
    showStatus('Cannot read clipboard — allow clipboard permission.', 'error');
    return;
  }
  if (!text || !text.trim()) { showStatus('Clipboard is empty.', 'error'); return; }

  // Detect format: rows separated by newlines, columns by tabs
  const lines = text.trim().split('\n');
  const matrix = lines.map(line => line.split('\t'));

  const startRow = activeCell ? activeCell.row : excelState.rows.length;
  const startCol = activeCell ? activeCell.col : 0;

  pushUndo();

  matrix.forEach((cells, ri) => {
    const rowIdx = startRow + ri;
    // Ensure row exists
    while (excelState.rows.length <= rowIdx) {
      const newRow = {};
      excelState.headers.forEach(h => { newRow[h] = ''; });
      excelState.rows.push(newRow);
    }
    cells.forEach((val, ci) => {
      const colIdx = startCol + ci;
      if (colIdx < excelState.headers.length) {
        excelState.rows[rowIdx][excelState.headers[colIdx]] = val;
      }
    });
  });

  await saveAndRender();
  setLastAction(`Bulk pasted ${matrix.length} rows × ${matrix[0].length} cols`);
  showStatus(`Pasted ${matrix.length} × ${matrix[0].length} cells from clipboard`, 'success');
}

// ═══════════════════════════════════════
// Keyboard Shortcut Reference Modal
// ═══════════════════════════════════════

function showShortcutHelp() {
  const overlay = document.createElement('div');
  overlay.style.cssText = 'position:fixed;inset:0;background:rgba(0,0,0,0.6);z-index:10001;display:flex;align-items:center;justify-content:center;';
  overlay.addEventListener('click', (e) => { if (e.target === overlay) overlay.remove(); });

  const shortcuts = [
    ['Arrow keys', 'Navigate cells'],
    ['Enter / F2', 'Edit cell'],
    ['Tab / Shift+Tab', 'Next / previous cell'],
    ['Delete / Backspace', 'Clear cell'],
    ['Esc', 'Deselect / Cancel edit'],
    ['Type any character', 'Start editing (replace)'],
    ['⌘/Ctrl + Z', 'Undo'],
    ['⌘/Ctrl + C', 'Copy cell'],
    ['⌘/Ctrl + X', 'Cut cell'],
    ['⌘/Ctrl + V', 'Paste cell (or Bulk paste tab-separated)'],
    ['⌘/Ctrl + D', 'Duplicate row'],
    ['⌘/Ctrl + F', 'Focus search'],
    ['⌘/Ctrl + Home', 'Jump to first cell'],
    ['⌘/Ctrl + End', 'Jump to last cell'],
    ['Right-click', 'Context menu (insert, delete, sort, rename...)'],
    ['? key', 'Show this help'],
  ];

  let html = '<div style=\"background:#13132b;border:1px solid #2a2a4a;border-radius:16px;padding:24px 30px;max-width:480px;width:90%;max-height:80vh;overflow:auto;color:#d0d0e8;font-family:-apple-system,sans-serif;\">';
  html += '<h2 style=\"color:#fff;font-size:16px;margin-bottom:16px;\">⌨️ Keyboard Shortcuts</h2>';
  html += '<table style=\"width:100%;border-collapse:collapse;\">';
  shortcuts.forEach(([key, desc]) => {
    html += `<tr style="border-bottom:1px solid #1e1e42;"><td style="padding:8px 10px 8px 0;color:#667eea;font-weight:600;font-size:12px;white-space:nowrap;">${key}</td><td style="padding:8px 0;font-size:12px;color:#aaa;">${desc}</td></tr>`;
  });
  html += '</table>';
  html += '<p style=\"margin-top:14px;text-align:center;color:#555;font-size:11px;\">Click outside or press Esc to close</p></div>';

  overlay.innerHTML = html;
  document.body.appendChild(overlay);

  const closeOnEsc = (e) => { if (e.key === 'Escape') { overlay.remove(); document.removeEventListener('keydown', closeOnEsc); } };
  document.addEventListener('keydown', closeOnEsc);
}

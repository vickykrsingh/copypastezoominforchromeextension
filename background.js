// Background service worker — context menus, quick-paste, coordination

const MENU_PARENT = 'ecp-parent';
const MENU_QUICK_PREFIX = 'ecp-quick-';
const MENU_NEXT = 'ecp-next';
const MENU_GRID = 'ecp-grid';
const MENU_AUTO = 'ecp-auto';

chrome.runtime.onInstalled.addListener(() => rebuildMenus());
chrome.runtime.onStartup.addListener(() => rebuildMenus());

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (msg.action === 'updateMenus') {
    rebuildMenus().then(() => sendResponse({ ok: true }));
    return true;
  } else if (msg.action === 'clearMenus') {
    chrome.storage.local.remove('autoPaste');
    chrome.contextMenus.removeAll().then(() => sendResponse({ ok: true }));
    return true;
  } else if (msg.action === 'cellSelected') {
    handleCellSelection(msg.rowIdx, msg.colName, msg.text)
      .then(() => sendResponse({ ok: true }));
    return true;
  } else if (msg.action === 'quickPaste') {
    handleQuickPaste(msg.colName, msg.text)
      .then(() => sendResponse({ ok: true }));
    return true;
  } else if (msg.action === 'nextPaste') {
    handleNextPaste(msg.text)
      .then(() => sendResponse({ ok: true }));
    return true;
  } else if (msg.action === 'openAppTab') {
    chrome.tabs.create({ url: chrome.runtime.getURL('app.html') });
    sendResponse({ ok: true });
  } else if (msg.action === 'toggleAutoPaste') {
    toggleAutoPaste().then(state => sendResponse({ autoPaste: state }));
    return true;
  } else if (msg.action === 'autoPasteText') {
    // From content script when auto-paste mode is on
    // Only accept from the active tab to prevent multi-tab firing
    chrome.tabs.query({ active: true, lastFocusedWindow: true }, (tabs) => {
      const activeTab = tabs && tabs[0];
      if (!activeTab || !sender.tab || sender.tab.id !== activeTab.id) {
        sendResponse({ ok: false, reason: 'not active tab' });
        return;
      }
      handleNextPaste(msg.text).then(() => {
        notifyTab({ id: sender.tab.id }, '\u26a1 Auto-pasted');
        sendResponse({ ok: true });
      });
    });
    return true;
  } else if (msg.action === 'zoominfoPaste') {
    // Paste a full ZoomInfo company row with POC data
    handleZoomInfoPaste(msg.rowData).then((result) => {
      if (result) {
        if (sender.tab) notifyTab({ id: sender.tab.id }, '✓ Row pasted to Excel');
        sendResponse({ ok: true });
      } else {
        sendResponse({ ok: false });
      }
    });
    return true;
  } else if (msg.action === 'openZiPanel') {
    // Forward to active tab's content script
    chrome.tabs.query({ active: true, lastFocusedWindow: true }, async (tabs) => {
      if (tabs[0]) {
        await ensureContentScript(tabs[0].id);
        try { await chrome.tabs.sendMessage(tabs[0].id, { action: 'openZiPanel' }); } catch {}
      }
      sendResponse({ ok: true });
    });
    return true;
  }
});

// ─── Cursor: tracks next row + column to fill ───
// Write lock to prevent concurrent paste operations from multiple tabs
let writeLock = false;
const writeQueue = [];

async function withWriteLock(fn) {
  if (writeLock) {
    // Queue it and wait
    return new Promise((resolve) => {
      writeQueue.push(async () => { resolve(await fn()); });
    });
  }
  writeLock = true;
  try {
    return await fn();
  } finally {
    writeLock = false;
    if (writeQueue.length > 0) {
      const next = writeQueue.shift();
      next();
    }
  }
}

async function getCursor(state) {
  const result = await chrome.storage.local.get('cursor');
  let c = result.cursor;
  if (!c || !state) return { row: 0, col: 0 };
  // Clamp to valid range
  if (c.row < 0) c.row = 0;
  if (c.col < 0) c.col = 0;
  if (c.col >= state.headers.length) { c.col = 0; c.row++; }
  return c;
}

function advanceCursor(state, row, colIdx) {
  let nextCol = colIdx + 1;
  let nextRow = row;
  if (nextCol >= state.headers.length) {
    nextCol = 0;
    nextRow = row + 1;
  }
  return { row: nextRow, col: nextCol };
}

// ─── Menu Building ───

async function rebuildMenus() {
  await chrome.contextMenus.removeAll();

  const result = await chrome.storage.local.get(['excelState', 'cursor']);
  const state = result.excelState;
  const hasFile = state && state.headers && state.headers.length > 0;

  if (!hasFile) {
    chrome.contextMenus.create({
      id: MENU_PARENT,
      title: '📋 Excel Copy Paste — Set up first',
      contexts: ['selection']
    });
    return;
  }

  // Parent
  chrome.contextMenus.create({
    id: MENU_PARENT,
    title: '📋 Send to Excel',
    contexts: ['selection']
  });

  // Smart "Next" suggestion based on cursor
  const cursor = await getCursor(state);
  const nextColName = state.headers[cursor.col] || state.headers[0];
  const nextRowNum = cursor.row + 1;
  const rowLabel = cursor.row < state.rows.length ? `Row ${nextRowNum}` : `New Row ${nextRowNum}`;

  chrome.contextMenus.create({
    id: MENU_NEXT,
    parentId: MENU_PARENT,
    title: `⚡ Next: ${rowLabel} → "${nextColName}"`,
    contexts: ['selection']
  });

  chrome.contextMenus.create({
    id: 'ecp-sep-1',
    parentId: MENU_PARENT,
    type: 'separator',
    contexts: ['selection']
  });

  // One item per column header → auto next-empty-row
  state.headers.forEach((h, i) => {
    chrome.contextMenus.create({
      id: MENU_QUICK_PREFIX + i,
      parentId: MENU_PARENT,
      title: `→ ${h}`,
      contexts: ['selection']
    });
  });

  // Separator + grid picker
  chrome.contextMenus.create({
    id: 'ecp-sep-2',
    parentId: MENU_PARENT,
    type: 'separator',
    contexts: ['selection']
  });
  chrome.contextMenus.create({
    id: MENU_GRID,
    parentId: MENU_PARENT,
    title: '🔲 Choose exact cell...',
    contexts: ['selection']
  });

  // Auto-paste toggle
  const autoResult = await chrome.storage.local.get('autoPaste');
  const isAuto = !!autoResult.autoPaste;
  chrome.contextMenus.create({
    id: 'ecp-sep-3',
    parentId: MENU_PARENT,
    type: 'separator',
    contexts: ['selection']
  });
  chrome.contextMenus.create({
    id: MENU_AUTO,
    parentId: MENU_PARENT,
    title: isAuto ? '🟢 Auto-paste ON (click to stop)' : '🔴 Auto-paste OFF (click to start)',
    contexts: ['selection']
  });
}

// ─── Click Handler ───

chrome.contextMenus.onClicked.addListener(async (info, tab) => {
  const id = info.menuItemId;
  const text = info.selectionText;
  if (!text) return;

  const result = await chrome.storage.local.get('excelState');
  const state = result.excelState;

  if (id === MENU_PARENT && (!state || !state.headers)) {
    chrome.tabs.create({ url: chrome.runtime.getURL('app.html') });
    return;
  }

  // ⚡ Next cursor paste
  if (id === MENU_NEXT) {
    await handleNextPaste(text);
    const fresh = await chrome.storage.local.get(['excelState', 'cursor']);
    const c = fresh.cursor || { row: 0, col: 0 };
    const colName = fresh.excelState.headers[c.col] || '?';
    await notifyTab(tab, `⚡ Row ${c.row} → "${colName}" next`);
    return;
  }

  // Auto-paste toggle
  if (id === MENU_AUTO) {
    const state = await toggleAutoPaste();
    await notifyTab(tab, state ? '🟢 Auto-paste ON — just select text!' : '🔴 Auto-paste OFF');
    // Inject/remove the auto-paste listener in the content script
    if (tab && tab.id) {
      await ensureContentScript(tab.id);
      try {
        await chrome.tabs.sendMessage(tab.id, { action: 'setAutoPaste', enabled: state });
      } catch { }
    }
    return;
  }

  // Quick column paste (always fills next empty row in that column)
  if (typeof id === 'string' && id.startsWith(MENU_QUICK_PREFIX)) {
    const idx = parseInt(id.replace(MENU_QUICK_PREFIX, ''), 10);
    const colName = state.headers[idx];
    if (colName) {
      await handleQuickPaste(colName, text);
      await notifyTab(tab, `✓ "${colName}" ← ${truncate(text, 30)}`);
    }
    return;
  }

  // Grid picker
  if (id === MENU_GRID) {
    if (!tab || !tab.id) return;
    const canInject = await ensureContentScript(tab.id);
    if (!canInject) {
      if (state.headers.length > 0) {
        await handleNextPaste(text);
      }
      return;
    }
    const cursor = await getCursor(state);
    try {
      await chrome.tabs.sendMessage(tab.id, {
        action: 'showCellPicker',
        selectedText: text,
        headers: state.headers,
        rows: state.rows,
        cursor: cursor
      });
    } catch (err) {
      console.warn('Grid picker failed:', err.message);
    }
    return;
  }
});

// ─── Inject content script ───

async function ensureContentScript(tabId) {
  try {
    await chrome.tabs.sendMessage(tabId, { action: 'ping' });
    return true;
  } catch {
    try {
      await chrome.scripting.executeScript({
        target: { tabId },
        files: ['content.js']
      });
      return true;
    } catch (err) {
      console.warn('Cannot inject:', err.message);
      return false;
    }
  }
}

// ─── Next paste: use cursor position ───

async function handleNextPaste(text) {
  return withWriteLock(async () => {
    const result = await chrome.storage.local.get('excelState');
    if (!result.excelState) return;

    const state = result.excelState;
    const cursor = await getCursor(state);
    const colName = state.headers[cursor.col];
    if (!colName) return;

    // Ensure the row exists
    while (state.rows.length <= cursor.row) {
      const newRow = {};
      state.headers.forEach(h => { newRow[h] = ''; });
      state.rows.push(newRow);
    }

    state.rows[cursor.row][colName] = text;

    // Advance cursor
    const next = advanceCursor(state, cursor.row, cursor.col);
    await chrome.storage.local.set({ cursor: next });

    state._pendingWrite = true;
    await chrome.storage.local.set({ excelState: state });
    await rebuildMenus();

    showBadge();
  });
}

// ─── Quick paste: fills next empty row in given column, also updates cursor ───

async function handleQuickPaste(colName, text) {
  return withWriteLock(async () => {
    const result = await chrome.storage.local.get('excelState');
    if (!result.excelState) return;

    const state = result.excelState;
    const colIdx = state.headers.indexOf(colName);
    if (colIdx === -1) return;

    // Find first row where this column is empty
    let rowIdx = state.rows.findIndex(r => !r[colName] && r[colName] !== 0);
    if (rowIdx === -1) {
      const newRow = {};
      state.headers.forEach(h => { newRow[h] = ''; });
      state.rows.push(newRow);
      rowIdx = state.rows.length - 1;
    }
    state.rows[rowIdx][colName] = text;

    // Set cursor to next cell after this one
    const next = advanceCursor(state, rowIdx, colIdx);
    await chrome.storage.local.set({ cursor: next });

    state._pendingWrite = true;
    await chrome.storage.local.set({ excelState: state });
    await rebuildMenus();

    showBadge();
  });
}

// ─── Cell selection from Grid picker ───

async function handleCellSelection(rowIdx, colName, text) {
  return withWriteLock(async () => {
    const result = await chrome.storage.local.get('excelState');
    if (!result.excelState) return;

    const state = result.excelState;
    const colIdx = state.headers.indexOf(colName);

    if (rowIdx === -1) {
      const newRow = {};
      state.headers.forEach(h => { newRow[h] = ''; });
      newRow[colName] = text;
      state.rows.push(newRow);
      rowIdx = state.rows.length - 1;
    } else if (rowIdx >= 0 && rowIdx < state.rows.length) {
      state.rows[rowIdx][colName] = text;
    }

    // Advance cursor from where user clicked
    const next = advanceCursor(state, rowIdx, colIdx >= 0 ? colIdx : 0);
    await chrome.storage.local.set({ cursor: next });

    state._pendingWrite = true;
    await chrome.storage.local.set({ excelState: state });
    await rebuildMenus();

    showBadge();
  });
}

// ─── Auto-paste toggle ───

async function toggleAutoPaste() {
  const result = await chrome.storage.local.get('autoPaste');
  const newState = !result.autoPaste;
  await chrome.storage.local.set({ autoPaste: newState });
  await rebuildMenus();
  // Only send to the active tab in the focused window — prevents multi-tab firing
  const tabs = await chrome.tabs.query({ active: true, lastFocusedWindow: true });
  if (tabs[0]) {
    try {
      await ensureContentScript(tabs[0].id);
      await chrome.tabs.sendMessage(tabs[0].id, { action: 'setAutoPaste', enabled: newState });
    } catch { }
  }
  return newState;
}

// ─── ZoomInfo full-row paste ───

const ZI_DEFAULT_HEADERS = ['COMPANY_NAME', 'SECTOR', 'POC1', 'DESIGNATION', 'PHONE_NUMBER', 'MAIL', 'POC2', 'DESIGNATION_2', 'PHONE', 'MAIL_2'];

async function ensureExcelState() {
  const result = await chrome.storage.local.get('excelState');
  if (result.excelState && result.excelState.headers && result.excelState.headers.length > 0) {
    return result.excelState;
  }
  // Auto-create with default ZoomInfo headers
  const state = {
    fileName: 'scrapdata.xlsx',
    headers: ZI_DEFAULT_HEADERS,
    rows: [],
    sheetName: 'Sheet1'
  };
  await chrome.storage.local.set({ excelState: state });
  return state;
}

async function handleZoomInfoPaste(rowData) {
  return withWriteLock(async () => {
    const state = await ensureExcelState();

    // Build a new row, mapping rowData keys to existing headers
    const newRow = {};
    state.headers.forEach(h => { newRow[h] = ''; });

    // Map the known ZoomInfo fields to Excel headers
    // Support exact matches AND case-insensitive/partial matches
    const mapping = {
      COMPANY_NAME: rowData.COMPANY_NAME || '',
      SECTOR: rowData.SECTOR || '',
      POC1: rowData.POC1 || '',
      DESIGNATION: rowData.DESIGNATION || '',
      PHONE_NUMBER: rowData.PHONE_NUMBER || '',
      MAIL: rowData.MAIL || '',
      POC2: rowData.POC2 || '',
      DESIGNATION_2: rowData.DESIGNATION_2 || '',
      PHONE: rowData.PHONE || '',
      MAIL_2: rowData.MAIL_2 || ''
    };

    for (const header of state.headers) {
      const upperH = header.toUpperCase().replace(/\s+/g, '_');
      if (mapping.hasOwnProperty(upperH)) {
        newRow[header] = mapping[upperH];
      } else if (mapping.hasOwnProperty(header)) {
        newRow[header] = mapping[header];
      }
    }

    state.rows.push(newRow);

    // Update cursor to the new row's end
    const nextRow = state.rows.length;
    await chrome.storage.local.set({ cursor: { row: nextRow, col: 0 } });

    state._pendingWrite = true;
    await chrome.storage.local.set({ excelState: state });
    await rebuildMenus();

    showBadge();
    return true;
  });
}

// ─── Helpers ───

function showBadge() {
  try {
    chrome.action.setBadgeText({ text: '✓' });
    chrome.action.setBadgeBackgroundColor({ color: '#38ef7d' });
    setTimeout(() => chrome.action.setBadgeText({ text: '' }), 1500);
  } catch { }
}

async function notifyTab(tab, message) {
  if (!tab || !tab.id) return;
  try {
    await chrome.tabs.sendMessage(tab.id, { action: 'showToast', message });
  } catch { }
}

function truncate(str, len) {
  return str.length > len ? str.substring(0, len) + '...' : str;
}

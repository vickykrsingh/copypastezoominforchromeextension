document.addEventListener('DOMContentLoaded', () => {
  // Open manager buttons
  document.getElementById('open-manager').addEventListener('click', openManager);

  chrome.storage.local.get(['excelState', 'cursor'], (result) => {
    const state = result.excelState;
    if (!state || !state.headers || state.headers.length === 0) return;

    // Show file section, hide empty state
    document.getElementById('no-file-section').classList.add('hidden');
    document.getElementById('file-section').classList.remove('hidden');

    document.getElementById('current-file').textContent = state.fileName;
    document.getElementById('row-badge').textContent = state.rows.length + ' rows';

    // Cursor info
    const cursor = result.cursor || { row: 0, col: 0 };
    const nextColName = state.headers[cursor.col] || state.headers[0];
    const nextRowNum = cursor.row + 1;

    // Build quick-paste column buttons
    const container = document.getElementById('column-buttons');

    // "⚡ Next" button — the fastest one-click
    const nextBtn = document.createElement('button');
    nextBtn.className = 'col-btn next-suggested';
    nextBtn.textContent = `⚡ Row ${nextRowNum} → ${nextColName}`;
    nextBtn.title = `Paste into Row ${nextRowNum}, "${nextColName}" (next in sequence)`;
    nextBtn.addEventListener('click', async () => {
      const text = await getSelectedTextFromTab();
      if (!text) return;
      await chrome.runtime.sendMessage({ action: 'nextPaste', text });
      showPopupMsg(`✓ Row ${nextRowNum} → "${nextColName}"`, 'success');
      setTimeout(() => location.reload(), 600);
    });
    container.appendChild(nextBtn);

    // All column buttons
    state.headers.forEach((h, i) => {
      const btn = document.createElement('button');
      const isNext = (i === cursor.col);
      btn.className = 'col-btn' + (isNext ? ' is-next' : '');
      btn.textContent = h;
      btn.title = `Paste into next empty row of "${h}"`;
      btn.addEventListener('click', async () => {
        const text = await getSelectedTextFromTab();
        if (!text) return;
        await chrome.runtime.sendMessage({ action: 'quickPaste', colName: h, text });
        showPopupMsg(`✓ Pasted into "${h}"`, 'success');
        setTimeout(() => location.reload(), 600);
      });
      container.appendChild(btn);
    });

    // Manager & clear buttons
    document.getElementById('open-manager-2').addEventListener('click', openManager);
    document.getElementById('clear-data').addEventListener('click', async () => {
      await chrome.storage.local.remove(['excelState', 'cursor']);
      chrome.runtime.sendMessage({ action: 'clearMenus' });
      location.reload();
    });

    // Auto-paste toggle
    const autoBtn = document.getElementById('auto-paste-btn');
    const autoHint = document.getElementById('auto-hint');
    chrome.storage.local.get('autoPaste', (r) => {
      const isOn = !!r.autoPaste;
      autoBtn.textContent = isOn ? '🟢 Auto-paste ON' : '🔴 Auto-paste OFF';
      autoBtn.classList.toggle('on', isOn);
      autoHint.textContent = isOn ? 'Select any text on a page — it auto-fills the next cell!' : 'When ON, just select text — it auto-fills the next cell';
    });
    autoBtn.addEventListener('click', async () => {
      const resp = await chrome.runtime.sendMessage({ action: 'toggleAutoPaste' });
      const isOn = resp && resp.autoPaste;
      autoBtn.textContent = isOn ? '🟢 Auto-paste ON' : '🔴 Auto-paste OFF';
      autoBtn.classList.toggle('on', isOn);
      autoHint.textContent = isOn ? 'Select any text on a page — it auto-fills the next cell!' : 'When ON, just select text — it auto-fills the next cell';
    });

    // ZoomInfo scraper button
    const ziBtn = document.getElementById('zi-scrape-btn');
    ziBtn.addEventListener('click', async () => {
      await chrome.runtime.sendMessage({ action: 'openZiPanel' });
      window.close();
    });
  });
});

async function getSelectedTextFromTab() {
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (!tab) return null;
  try {
    const [{ result: text }] = await chrome.scripting.executeScript({
      target: { tabId: tab.id },
      func: () => window.getSelection().toString().trim()
    });
    if (!text) {
      showPopupMsg('⚠️ Select some text on the page first!', 'warn');
      return null;
    }
    return text;
  } catch {
    showPopupMsg('⚠️ Cannot read selection on this page', 'warn');
    return null;
  }
}

function openManager() {
  chrome.runtime.sendMessage({ action: 'openAppTab' });
  window.close();
}

function showPopupMsg(msg, type) {
  let el = document.getElementById('popup-msg');
  if (!el) {
    el = document.createElement('div');
    el.id = 'popup-msg';
    document.querySelector('.container').appendChild(el);
  }
  el.textContent = msg;
  el.className = 'popup-msg ' + type;
  setTimeout(() => el.remove(), 2500);
}

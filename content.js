// Content script — ZoomInfo scraper sidebar + Cell picker overlay + toast + auto-paste

let overlayContainer = null;
let activeShadow = null;
let toastTimeout = null;
let autoPasteEnabled = false;
let autoPasteDebounce = null;
let lastAutoPastedText = '';
let ziPanel = null; // ZoomInfo sidebar panel

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (msg.action === 'ping') {
    sendResponse({ ok: true });
    return;
  }
  if (msg.action === 'showCellPicker') {
    showCellPicker(msg.selectedText, msg.headers, msg.rows, msg.cursor);
    sendResponse({ ok: true });
  }
  if (msg.action === 'showToast') {
    showToast(msg.message);
    sendResponse({ ok: true });
  }
  if (msg.action === 'getSelectedText') {
    sendResponse({ text: window.getSelection().toString().trim() });
  }
  if (msg.action === 'setAutoPaste') {
    autoPasteEnabled = msg.enabled;
    lastAutoPastedText = '';
    if (autoPasteEnabled) {
      showToast('🟢 Auto-paste ON — select text to paste');
      document.addEventListener('mouseup', onAutoPasteSelect);
    } else {
      showToast('🔴 Auto-paste OFF');
      document.removeEventListener('mouseup', onAutoPasteSelect);
    }
    sendResponse({ ok: true });
  }
  if (msg.action === 'openZiPanel') {
    openZoomInfoPanel();
    sendResponse({ ok: true });
  }
  if (msg.action === 'scrapeZoomInfo') {
    const data = scrapeZoomInfoPage();
    sendResponse(data);
  }
});

// Do NOT auto-restore auto-paste on page load.
function onAutoPasteSelect() {
  clearTimeout(autoPasteDebounce);
  autoPasteDebounce = setTimeout(() => {
    if (!autoPasteEnabled) return;
    if (document.hidden) return;
    const text = window.getSelection().toString().trim();
    if (!text || text.length < 2) return;
    if (text === lastAutoPastedText) return;
    if (overlayContainer && overlayContainer.contains(document.activeElement)) return;
    if (ziPanel && ziPanel.contains(document.activeElement)) return;
    lastAutoPastedText = text;
    chrome.runtime.sendMessage({ action: 'autoPasteText', text });
  }, 600);
}

// ═══════════════════════════════════════
// ZoomInfo Page Detection & Auto-Launch
// ═══════════════════════════════════════

function isZoomInfoPage() {
  return location.hostname.includes('zoominfo.com');
}

// Auto-show a small floating button on ZoomInfo pages
if (isZoomInfoPage()) {
  window.addEventListener('load', () => {
    setTimeout(injectZoomInfoFAB, 2000);
  });
}

function injectZoomInfoFAB() {
  if (document.getElementById('ecp-zi-fab')) return;
  const fab = document.createElement('div');
  fab.id = 'ecp-zi-fab';
  fab.innerHTML = '📋';
  fab.title = 'Excel Copy Paste — Scrape this page';
  fab.style.cssText = `
    position: fixed; bottom: 24px; right: 24px; z-index: 2147483640;
    width: 52px; height: 52px; border-radius: 50%; background: linear-gradient(135deg, #667eea, #764ba2);
    display: flex; align-items: center; justify-content: center; font-size: 24px;
    cursor: pointer; box-shadow: 0 4px 20px rgba(102,126,234,0.5);
    transition: transform 0.2s, box-shadow 0.2s; user-select: none;
  `;
  fab.addEventListener('mouseenter', () => { fab.style.transform = 'scale(1.1)'; fab.style.boxShadow = '0 6px 30px rgba(102,126,234,0.7)'; });
  fab.addEventListener('mouseleave', () => { fab.style.transform = 'scale(1)'; fab.style.boxShadow = '0 4px 20px rgba(102,126,234,0.5)'; });
  fab.addEventListener('click', openZoomInfoPanel);
  document.body.appendChild(fab);
}

// ═══════════════════════════════════════
// ZoomInfo Scraper
// ═══════════════════════════════════════

function scrapeZoomInfoPage() {
  const result = { company: '', sector: '', contacts: [] };

  // --- Company name ---
  const companySelectors = [
    'h1[class*="company-name"]', 'h1[data-testid="company-name"]',
    '.company-header h1', 'h1.company-name', 'h1[class*="CompanyName"]',
    '[class*="companyName"]', '[class*="header"] h1', 'h1'
  ];
  for (const sel of companySelectors) {
    const el = document.querySelector(sel);
    if (el) {
      const text = el.textContent.trim();
      if (text && text.length > 1 && text.length < 200) {
        result.company = text; break;
      }
    }
  }

  // --- Industry / Sector ---
  // ZoomInfo DOM: <span class="text-desc">Industry </span><span class="text-content">value</span>
  // Strategy A: Find the exact ZoomInfo pattern — label span + content span
  const descSpans = document.querySelectorAll('span[class*="text-desc"], span[class*="label"], dt, th');
  for (const span of descSpans) {
    if (/^\s*industry\s*$/i.test(span.textContent)) {
      // Sibling span with the value
      const next = span.nextElementSibling;
      if (next) {
        const val = next.textContent.trim();
        if (val && val.length > 1 && val.length < 200) { result.sector = val; break; }
      }
      // Or parent might contain both label + value
      const parent = span.parentElement;
      if (parent) {
        const contentSpan = parent.querySelector('[class*="text-content"], [class*="value"], span:not([class*="desc"]):not([class*="label"])');
        if (contentSpan && contentSpan !== span) {
          const val = contentSpan.textContent.trim();
          if (val && val.length > 1 && val.length < 200) { result.sector = val; break; }
        }
      }
    }
  }

  // Strategy B: Look for "Industry" in any container div and extract just the value after it
  if (!result.sector) {
    const allEls = document.querySelectorAll('div, td, dd, p');
    for (const el of allEls) {
      const text = el.textContent.trim();
      const m = text.match(/^Industry\s*[:：]?\s*(.+)/i);
      if (m) {
        let val = m[1].trim().split('\n')[0].trim();
        val = val.replace(/\s*(Employees|Revenue|Location|Founded|Headquarters)\b.*/i, '').trim();
        if (val && val.length > 1 && val.length < 200) { result.sector = val; break; }
      }
    }
  }

  // Strategy C: links inside /industry/ paths
  if (!result.sector) {
    const indLinks = document.querySelectorAll('a[href*="/industry/"], a[href*="/pic/"]');
    for (const el of indLinks) {
      const text = el.textContent.trim();
      if (text && text.length > 1 && text.length < 150) { result.sector = text; break; }
    }
  }

  // Clean: strip "Industry" label prefix if it snuck through
  if (result.sector) {
    result.sector = result.sector.replace(/^industry\s*[:：]?\s*/i, '').trim();
  }

  // --- Contacts ---
  const seen = new Set();

  // Strategy 1: ZoomInfo-specific — <a> with data-automation-data attribute (exact person name)
  const ziNameLinks = document.querySelectorAll('a[data-automation-data]');
  ziNameLinks.forEach(link => {
    const name = (link.getAttribute('data-automation-data') || '').trim();
    if (name && looksLikePersonName(name) && !seen.has(name)) {
      const contact = extractZiContact(link, name);
      seen.add(name);
      result.contacts.push(contact);
    }
  });

  // Strategy 2: ZoomInfo profile links <a href*="/apps/profile/person/"> or /p/
  if (result.contacts.length === 0) {
    const profileLinks = document.querySelectorAll('a[href*="/profile/person/"], a[href*="/p/"], a[href*="/people/"]');
    profileLinks.forEach(link => {
      const name = link.textContent.trim();
      if (name && looksLikePersonName(name) && !seen.has(name)) {
        const contact = extractZiContact(link, name);
        seen.add(name);
        result.contacts.push(contact);
      }
    });
  }

  // Strategy 3: Broader — any <a> with person-name-like text
  if (result.contacts.length === 0) {
    document.querySelectorAll('a').forEach(link => {
      const text = link.textContent.trim();
      if (looksLikePersonName(text) && !seen.has(text)) {
        const contact = extractZiContact(link, text);
        seen.add(text);
        result.contacts.push(contact);
      }
    });
  }

  return result;
}

// Extract a single contact's full data from ZoomInfo's accordion DOM
function extractZiContact(nameEl, name) {
  const contact = { name, designation: '', emails: [], phones: [] };

  // Walk up to find the accordion panel / contact-card container
  let panel = nameEl;
  for (let i = 0; i < 12; i++) {
    if (!panel.parentElement) break;
    panel = panel.parentElement;
    const tag = panel.tagName.toLowerCase();
    const cls = (panel.className || '').toLowerCase();
    // ZoomInfo uses mat-expansion-panel or zi-contact-card or contact-card-custom
    if (tag === 'mat-expansion-panel' || /contact-card|expansion-panel|accordion/i.test(cls) || tag.startsWith('zi-')) {
      // Keep going up if we hit zi-contact-card — the real container is mat-expansion-panel above it
      if (tag === 'mat-expansion-panel') break;
      if (/contact-card/i.test(cls) && panel.parentElement && panel.parentElement.tagName.toLowerCase() === 'mat-expansion-panel-header') {
        continue;
      }
    }
    if (tag === 'tr' || tag === 'li' || tag === 'article') break;
    if (panel.children.length > 15) break;
  }

  const panelText = panel.innerText || '';
  const panelLines = panelText.split('\n').map(l => l.trim()).filter(Boolean);

  // --- Designation ---
  const headerEl = panel.querySelector('mat-expansion-panel-header') || panel.querySelector('[class*="title-row"]') || panel;

  // Helper: reject strings that are clearly not a designation
  const isNotDesignation = (t) =>
    !t || t === name || t.length < 3 || t.length > 150 ||
    /@/.test(t) ||                             // email
    /^[\d\s+()\-.]{7,}$/.test(t) ||            // phone
    /^\d+$/.test(t) ||                         // just numbers
    /^(emails?|phone\s*numbers?|direct|hq|fax|show|hide|connect|view all|view|more|less|copy|share|actions?|expand|collapse|save|edit|delete|close|open|search|filter|linkedin|download|export|mobile|work|personal|contact info|intent|technologies|department|seniority|management|attributes|\d+\s*(employees?|contacts?))$/i.test(t.trim());

  // Strategy 1 — Positional: in ZoomInfo headers the title is the line right after the name
  const headerText = (headerEl.innerText || '').trim();
  const headerLines = headerText.split('\n').map(l => l.trim()).filter(l => l.length > 1);
  let nameLineIdx = -1;
  for (let i = 0; i < headerLines.length; i++) {
    if (headerLines[i] === name || headerLines[i].includes(name) || name.includes(headerLines[i])) {
      nameLineIdx = i;
      break;
    }
  }
  if (nameLineIdx >= 0) {
    for (let i = nameLineIdx + 1; i < Math.min(nameLineIdx + 4, headerLines.length); i++) {
      const c = headerLines[i];
      if (!isNotDesignation(c)) { contact.designation = c; break; }
    }
  }

  // Strategy 2 — Leaf text elements inside the contact card that aren't the name
  if (!contact.designation) {
    const cardEl = headerEl.querySelector('zi-contact-card, [class*="contact-card"]') || headerEl;
    for (const el of cardEl.querySelectorAll('div, span, p')) {
      if (el.contains(nameEl) || el.children.length > 0) continue;
      const t = el.textContent.trim();
      if (!isNotDesignation(t)) { contact.designation = t; break; }
    }
  }

  // Strategy 3 — Keyword-based scan of all panel text
  if (!contact.designation) {
    for (const line of panelLines) {
      if (line !== name && line.length > 3 && line.length < 150 && looksLikeJobTitle(line)) {
        contact.designation = line;
        break;
      }
    }
  }

  // --- Emails & Phones: only from expanded accordion content ---
  // Check if accordion is expanded
  const header = panel.querySelector('mat-expansion-panel-header');
  const isExpanded = header ? header.getAttribute('aria-expanded') === 'true' : true;

  if (isExpanded) {
    // Emails from visible text
    contact.emails = extractEmails(panelText);
    // Also from mailto links
    const seenEmails = new Set(contact.emails.map(e => e.value.toLowerCase()));
    panel.querySelectorAll('a[href^="mailto:"]').forEach(a => {
      const e = a.href.replace('mailto:', '').split('?')[0].trim();
      if (e && !seenEmails.has(e.toLowerCase())) { seenEmails.add(e.toLowerCase()); contact.emails.push({ value: e, label: '' }); }
    });
    // Also from data attributes
    panel.querySelectorAll('[data-email]').forEach(el => {
      const val = el.getAttribute('data-email');
      if (val && !seenEmails.has(val.toLowerCase())) { seenEmails.add(val.toLowerCase()); contact.emails.push({ value: val, label: '' }); }
    });

    // Phones
    contact.phones = extractPhones(panelText);
    const seenPhoneNorms = new Set(contact.phones.map(p => normalizePhone(p.value)));
    panel.querySelectorAll('a[href^="tel:"]').forEach(p => {
      const val = p.href.replace('tel:', '').trim();
      const norm = normalizePhone(val);
      if (val && !seenPhoneNorms.has(norm)) { seenPhoneNorms.add(norm); contact.phones.push({ value: val, label: '' }); }
    });
  }

  return contact;
}

// Re-scrape a single contact by index — called after user expands an accordion
function reScrapeContact(contactName) {
  // Find the name element on the page again
  const allLinks = document.querySelectorAll('a[data-automation-data], a[href*="/profile/person/"], a[href*="/p/"], a');
  for (const link of allLinks) {
    const name = (link.getAttribute('data-automation-data') || link.textContent || '').trim();
    if (name === contactName) {
      return extractZiContact(link, name);
    }
  }
  return null;
}

function looksLikePersonName(text) {
  if (!text || text.length < 3 || text.length > 60) return false;
  const words = text.trim().split(/\s+/);
  if (words.length < 2 || words.length > 5) return false;
  const namePattern = /^[A-Z\u00C0-\u024F][a-z\u00C0-\u024F'.]+$/;
  const validWords = words.filter(w => namePattern.test(w) || /^(de|van|del|von|la|le|el|al|bin|das|dos|di)$/i.test(w) || w.length <= 2);
  if (validWords.length < 2) return false;
  if (/\d/.test(text)) return false;
  if (/company|industry|overview|employee|organization|contact|about|home|search|login|sign|navigation|attributes|department/i.test(text)) return false;
  return true;
}

function looksLikeJobTitle(text) {
  if (!text || text.length < 3 || text.length > 150) return false;
  if (looksLikePersonName(text)) return false;
  // Common title keywords (comprehensive)
  const titleWords = /chief|officer|president|vice|director|manager|head\b|lead\b|engineer|analyst|coordinator|specialist|consultant|advisor|executive|founder|owner|partner|ceo|cto|cfo|cio|coo|cmo|chro|svp|vp|avp|evp|development|marketing|sales|business|operations|human|resources|finance|accounting|technology|information|strategy|customer|relationship|supply|chain|senior|junior|associate|assistant|general|regional|global|national|architect|administrator|superintendent|supervisor|controller|treasurer|secretary|counsel|attorney|planner|recruiter|procurement|logistics|quality|proprietor|buyer|scientist|researcher|designer|developer|programmer|intern|trainee|promoter|member|staff|representative|agent|clerk|auditor|inspector|assessor|evaluator|reviewer|writer|editor|legal|compliance|affairs|support|service|communication|engagement|advocacy|innovation|transformation|digital|technical|clinical|medical|dental|pharmaceutical|surgical|nursing|health|safety|environment|production|manufacturing|warehouse|maintenance|mechanical|electrical|civil|structural|chemical|industrial|project|program|portfolio|product|brand|content|creative|media|public|relations|corporate|commercial|retail|wholesale|distribution|import|export|trade|investment|banking|insurance|mortgage|credit|risk|audit|tax|payroll|pension|benefit|training|learning|talent|people|culture|diversity|inclusion|welfare|administration|facilities|security|governance|regulatory|systems|network|database|software|hardware|cloud|devops|data\b|analytics|intelligence|research|science|academic|professor|lecturer|teacher|instructor|faculty|dean|provost|chancellor|registrar|librarian|curator|warden|chaplain|pastor|minister|bishop|rabbi|imam|diplomat|ambassador|consul|attache|commissioner|ombudsman|magistrate|judge|justice|arbitrator|sheriff|marshal|constable|captain|colonel|major|lieutenant|sergeant|commander|admiral|brigadier|commodore|corporal|private|cadet|volunteer|missionary|aide|steward|concierge|butler|valet|chauffeur|pilot|navigator|machinist|welder|foreman|craftsman|artisan|chef|baker|brewer|sommelier|barista|pharmacist|dentist|optometrist|physiotherapist|radiologist|pathologist|surgeon|physician|anesthetist|veterinarian|surveyor|estimator|appraiser|actuary|statistician|economist|sociologist|psychologist|therapist|counselor|advisor|advocate|solicitor|barrister|notary|paralegal|mediator/i;
  return titleWords.test(text);
}

// Returns [{value, label}] — label is e.g. 'B' from '(B)' shown on ZoomInfo
function extractEmails(text) {
  const regex = /([\w.+-]+@[\w.-]+\.\w{2,})\s*(?:\(([A-Za-z]+)\))?/g;
  const seen = new Set();
  const result = [];
  let m;
  while ((m = regex.exec(text)) !== null) {
    const email = m[1];
    const label = m[2] || '';
    if (seen.has(email.toLowerCase())) continue;
    seen.add(email.toLowerCase());
    result.push({ value: email, label });
  }
  return result;
}

function normalizePhone(p) {
  return p.replace(/[^\d+]/g, '');
}

// Returns [{value, label}] — label is e.g. 'M', 'D', 'HQ' from ZoomInfo
function extractPhones(text) {
  // Handles: (602) 625-1515 (M), +91 70212 12296 (D), 2240100393 (HQ)
  // The optional \(\d{1,5}\) at the start captures parenthesized area codes
  // The label \(([A-Za-z]+)\) at the end captures the type tag like (M), (D), (HQ)
  const regex = /(\+?(?:\(\d{1,5}\)\s?)?[\d][\d\s.\-]{4,}\d)\s*(?:\(([A-Za-z]+)\))?/g;
  const seen = new Set();
  const result = [];
  let m;
  while ((m = regex.exec(text)) !== null) {
    const value = m[1].trim();
    const label = m[2] || '';
    const digits = value.replace(/[^\d]/g, '');
    if (digits.length < 7 || digits.length > 15) continue;
    const norm = normalizePhone(value);
    if (seen.has(norm)) continue;
    seen.add(norm);
    result.push({ value, label });
  }
  return result;
}

// Legacy fallback — also used by non-ZoomInfo pages
function extractContactAroundElement(el) {
  return extractZiContact(el, el.textContent.trim());
}

// ═══════════════════════════════════════
// ZoomInfo Sidebar Panel
// ═══════════════════════════════════════

function openZoomInfoPanel() {
  if (ziPanel) { ziPanel.remove(); ziPanel = null; }

  const data = scrapeZoomInfoPage();

  ziPanel = document.createElement('div');
  ziPanel.id = 'ecp-zi-panel';
  ziPanel.style.cssText = `
    position: fixed; top: 0; right: 0; width: 520px; height: 100vh; z-index: 2147483645;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    box-shadow: -4px 0 20px rgba(0,0,0,0.15);
  `;
  const shadow = ziPanel.attachShadow({ mode: 'open' });

  // State for POC selection
  const state = {
    company: data.company,
    sector: data.sector,
    poc1: { name: '', designation: '', phone: '', email: '' },
    poc2: { name: '', designation: '', phone: '', email: '' },
    pickTarget: null // e.g. { poc: '1', field: 'name' } — active "pick from page" target
  };

  // "Pick from page" listener
  let pagePickHandler = null;

  function startPicking(poc, field) {
    // Remove previous handler
    stopPicking();
    state.pickTarget = { poc, field };
    // Highlight the active pick button
    shadow.querySelectorAll('.zi-pick-btn').forEach(b => b.classList.remove('picking'));
    const activeBtn = shadow.querySelector(`.zi-pick-btn[data-poc="${poc}"][data-field="${field}"]`);
    if (activeBtn) activeBtn.classList.add('picking');
    // Update status
    const statusEl = shadow.getElementById('zi-pick-status');
    statusEl.textContent = `🎯 Select text on the page for POC ${poc} → ${field}`;
    statusEl.classList.add('active');
    // Listen for mouseup on the page (outside shadow DOM)
    pagePickHandler = () => {
      setTimeout(() => {
        const sel = window.getSelection().toString().trim();
        if (!sel || sel.length < 1) return;
        const pocObj = state.pickTarget.poc === '1' ? state.poc1 : state.poc2;
        pocObj[state.pickTarget.field] = sel;
        syncPocFields(state.pickTarget.poc);
        updatePocTags();
        showToast(`✓ "${sel.substring(0, 30)}${sel.length > 30 ? '...' : ''}" → POC ${state.pickTarget.poc} ${state.pickTarget.field}`);
      }, 50);
    };
    document.addEventListener('mouseup', pagePickHandler);
  }

  function stopPicking() {
    if (pagePickHandler) {
      document.removeEventListener('mouseup', pagePickHandler);
      pagePickHandler = null;
    }
    state.pickTarget = null;
    shadow.querySelectorAll('.zi-pick-btn').forEach(b => b.classList.remove('picking'));
    const statusEl = shadow.getElementById('zi-pick-status');
    if (statusEl) { statusEl.textContent = ''; statusEl.classList.remove('active'); }
  }

  function buildFieldRow(label, poc, field, placeholder) {
    return `
      <div class="zi-field">
        <label>${label}</label>
        <div class="zi-field-row">
          <input type="text" class="zi-input zi-poc-input" data-poc="${poc}" data-field="${field}" placeholder="${placeholder}">
          <button class="zi-pick-btn" data-poc="${poc}" data-field="${field}" title="Pick from page — select text on ZoomInfo">🎯</button>
        </div>
      </div>
    `;
  }

  shadow.innerHTML = `
    <style>${ZI_PANEL_CSS}</style>
    <div class="zi-sidebar">
      <div class="zi-header">
        <div class="zi-title-row">
          <h2>📋 Excel Scraper</h2>
          <div class="zi-header-btns">
            <button class="zi-btn-rescrape" title="Re-scrape page">🔄</button>
            <button class="zi-btn-close" title="Close">✕</button>
          </div>
        </div>
        <div class="zi-badge">${data.contacts.length} contacts found on page</div>
        <div class="zi-pick-status" id="zi-pick-status"></div>
      </div>

      <div class="zi-body">
        <!-- Company Info -->
        <div class="zi-section">
          <div class="zi-section-title">Company Info</div>
          <div class="zi-field">
            <label>Company Name</label>
            <div class="zi-field-row">
              <input type="text" class="zi-input" id="zi-company" value="${escAttrZi(data.company)}" placeholder="Company name...">
              <button class="zi-pick-btn" data-target="company" title="Pick from page">🎯</button>
            </div>
          </div>
          <div class="zi-field">
            <label>Sector / Industry</label>
            <div class="zi-field-row">
              <input type="text" class="zi-input" id="zi-sector" value="${escAttrZi(data.sector)}" placeholder="Industry...">
              <button class="zi-pick-btn" data-target="sector" title="Pick from page">🎯</button>
            </div>
          </div>
        </div>

        <!-- POC 1 -->
        <div class="zi-section">
          <div class="zi-section-title">POC 1 <span class="zi-assigned-tag" id="zi-poc1-tag">Not assigned</span></div>
          <div class="zi-poc-fields" id="zi-poc1-fields">
            ${buildFieldRow('Name', '1', 'name', 'Click 🎯 then select name on page')}
            ${buildFieldRow('Designation', '1', 'designation', 'Title...')}
            ${buildFieldRow('Phone', '1', 'phone', 'Phone...')}
            ${buildFieldRow('Email', '1', 'email', 'Email...')}
          </div>
        </div>

        <!-- POC 2 -->
        <div class="zi-section">
          <div class="zi-section-title">POC 2 <span class="zi-assigned-tag" id="zi-poc2-tag">Not assigned</span></div>
          <div class="zi-poc-fields" id="zi-poc2-fields">
            ${buildFieldRow('Name', '2', 'name', 'Click 🎯 then select name on page')}
            ${buildFieldRow('Designation', '2', 'designation', 'Title...')}
            ${buildFieldRow('Phone', '2', 'phone', 'Phone...')}
            ${buildFieldRow('Email', '2', 'email', 'Email...')}
          </div>
        </div>

        <!-- Contacts List -->
        <div class="zi-section">
          <div class="zi-section-title">Scraped Contacts</div>
          <div class="zi-hint">Click <b>→ POC 1</b> or <b>→ POC 2</b> to assign all fields at once. Or use 🎯 on individual fields to pick text from the page.</div>
          <div id="zi-contacts-list" class="zi-contacts-list">
            ${data.contacts.length === 0 ? '<div class="zi-empty">No contacts auto-detected.<br>Use the 🎯 buttons to pick text directly from the page,<br>or expand accordions and click 🔄 to re-scrape.</div>' : ''}
          </div>
        </div>
      </div>

      <!-- Bottom action bar -->
      <div class="zi-footer">
        <button class="zi-paste-btn" id="zi-paste-btn">📋 Paste Row</button>
        <button class="zi-paste-btn zi-paste-secondary" id="zi-paste-company-btn">📋 Company Only</button>
        <button class="zi-paste-btn zi-open-excel" id="zi-open-excel-btn">📊 Open Excel</button>
      </div>
    </div>
  `;

  document.body.appendChild(ziPanel);

  // Render contacts
  const listEl = shadow.getElementById('zi-contacts-list');
  data.contacts.forEach((c, idx) => {
    const card = document.createElement('div');
    card.className = 'zi-contact-card';

    let emailsHtml = c.emails.map(e =>
      `<span class="zi-chip zi-email-chip" data-idx="${idx}" data-email="${escAttrZi(e.value)}" title="Click to use this email">${escHtmlZi(e.value)}${e.label ? ' <span class="zi-tag">' + escHtmlZi(e.label) + '</span>' : ''}</span>`
    ).join('');
    let phonesHtml = c.phones.map(p =>
      `<span class="zi-chip zi-phone-chip" data-idx="${idx}" data-phone="${escAttrZi(p.value)}" title="Click to use this phone">${escHtmlZi(p.value)}${p.label ? ' <span class="zi-tag">' + escHtmlZi(p.label) + '</span>' : ''}</span>`
    ).join('');

    const hasDetails = c.emails.length > 0 || c.phones.length > 0 || c.designation;
    card.innerHTML = `
      <div class="zi-contact-main">
        <div class="zi-contact-name-row">
          <div class="zi-contact-name">${escHtmlZi(c.name)}</div>
          <button class="zi-refetch-btn" data-idx="${idx}" title="Expand the accordion on the page first, then click to re-fetch this contact's details">🔄 Fetch</button>
        </div>
        <div class="zi-contact-title" id="zi-contact-title-${idx}">${escHtmlZi(c.designation)}${!c.designation ? '<span class="zi-no-data">expand accordion → click 🔄 Fetch</span>' : ''}</div>
      </div>
      <div class="zi-contact-details" id="zi-contact-details-${idx}">
        ${emailsHtml ? '<div class="zi-detail-row">📧 ' + emailsHtml + '</div>' : (!hasDetails ? '<div class="zi-no-data">No email/phone yet</div>' : '')}
        ${phonesHtml ? '<div class="zi-detail-row">📞 ' + phonesHtml + '</div>' : ''}
      </div>
      <div class="zi-contact-actions">
        <button class="zi-assign-btn" data-poc="1" data-idx="${idx}">→ POC 1</button>
        <button class="zi-assign-btn zi-assign-btn-2" data-poc="2" data-idx="${idx}">→ POC 2</button>
      </div>
    `;
    listEl.appendChild(card);
  });

  // --- Event handlers ---

  shadow.querySelector('.zi-btn-close').addEventListener('click', () => {
    stopPicking();
    ziPanel.remove(); ziPanel = null;
  });

  shadow.querySelector('.zi-btn-rescrape').addEventListener('click', () => {
    stopPicking();
    openZoomInfoPanel();
  });

  // Per-contact re-fetch: re-scrapes the DOM around a specific contact's name
  // to find now-visible details (after accordion expansion)
  shadow.querySelectorAll('.zi-refetch-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      const idx = parseInt(btn.dataset.idx);
      const contactName = data.contacts[idx]?.name;
      if (!contactName) return;

      // Use targeted re-scrape (finds the name link again and walks up to the panel)
      const freshContact = reScrapeContact(contactName);
      if (freshContact) {
        // Update in-memory data
        data.contacts[idx] = freshContact;

        // Update the card UI
        const titleEl = shadow.getElementById('zi-contact-title-' + idx);
        if (titleEl) {
          titleEl.innerHTML = freshContact.designation
            ? escHtmlZi(freshContact.designation)
            : '<span class="zi-no-data">No title found</span>';
        }

        const detailsEl = shadow.getElementById('zi-contact-details-' + idx);
        if (detailsEl) {
          let html = '';
          if (freshContact.emails.length) {
            html += '<div class="zi-detail-row">📧 ' + freshContact.emails.map(e =>
              `<span class="zi-chip zi-email-chip" data-idx="${idx}" data-email="${escAttrZi(e.value)}">${escHtmlZi(e.value)}${e.label ? ' <span class="zi-tag">' + escHtmlZi(e.label) + '</span>' : ''}</span>`
            ).join('') + '</div>';
          }
          if (freshContact.phones.length) {
            html += '<div class="zi-detail-row">📞 ' + freshContact.phones.map(p =>
              `<span class="zi-chip zi-phone-chip" data-idx="${idx}" data-phone="${escAttrZi(p.value)}">${escHtmlZi(p.value)}${p.label ? ' <span class="zi-tag">' + escHtmlZi(p.label) + '</span>' : ''}</span>`
            ).join('') + '</div>';
          }
          if (!html) html = '<div class="zi-no-data">No email/phone found</div>';
          detailsEl.innerHTML = html;

          // Re-bind email/phone chip click handlers
          detailsEl.querySelectorAll('.zi-email-chip').forEach(chip => {
            chip.addEventListener('click', (e) => {
              e.stopPropagation();
              const email = chip.dataset.email;
              const targetPoc = state.poc1.name ? (state.poc2.name ? '1' : '2') : '1';
              const poc = targetPoc === '1' ? state.poc1 : state.poc2;
              poc.email = email;
              syncPocFields(targetPoc);
              updatePocTags();
              showToast(`📧 ${email} → POC ${targetPoc}`);
            });
          });
          detailsEl.querySelectorAll('.zi-phone-chip').forEach(chip => {
            chip.addEventListener('click', (e) => {
              e.stopPropagation();
              const phone = chip.dataset.phone;
              const targetPoc = state.poc1.name ? (state.poc2.name ? '1' : '2') : '1';
              const poc = targetPoc === '1' ? state.poc1 : state.poc2;
              poc.phone = phone;
              syncPocFields(targetPoc);
              updatePocTags();
              showToast(`📞 ${phone} → POC ${targetPoc}`);
            });
          });
        }

        btn.textContent = '✓ Fetched';
        btn.style.color = '#38ef7d';
        btn.style.borderColor = '#2a5a3a';
        setTimeout(() => { btn.textContent = '🔄 Fetch'; btn.style.color = ''; btn.style.borderColor = ''; }, 2000);
        showToast(`✓ Updated ${contactName}: ${freshContact.emails.length} emails, ${freshContact.phones.length} phones`);
      } else {
        showToast(`⚠ Could not find ${contactName} on page — try expanding the accordion`);
      }
    });
  });

  // Company/sector input sync
  shadow.getElementById('zi-company').addEventListener('input', (e) => { state.company = e.target.value; });
  shadow.getElementById('zi-sector').addEventListener('input', (e) => { state.sector = e.target.value; });

  // Company/sector pick buttons
  shadow.querySelectorAll('.zi-pick-btn[data-target]').forEach(btn => {
    btn.addEventListener('click', () => {
      const target = btn.dataset.target; // 'company' or 'sector'
      stopPicking();
      btn.classList.add('picking');
      const statusEl = shadow.getElementById('zi-pick-status');
      statusEl.textContent = `🎯 Select text on the page for ${target}`;
      statusEl.classList.add('active');
      const handler = () => {
        setTimeout(() => {
          const sel = window.getSelection().toString().trim();
          if (!sel) return;
          if (target === 'company') {
            state.company = sel;
            shadow.getElementById('zi-company').value = sel;
          } else {
            state.sector = sel;
            shadow.getElementById('zi-sector').value = sel;
          }
          showToast(`✓ "${sel.substring(0, 40)}" → ${target}`);
        }, 50);
      };
      document.addEventListener('mouseup', handler);
      // Replace previous handler ref so stopPicking cleans up
      if (pagePickHandler) document.removeEventListener('mouseup', pagePickHandler);
      pagePickHandler = handler;
    });
  });

  // POC field pick buttons
  shadow.querySelectorAll('.zi-pick-btn[data-poc]').forEach(btn => {
    btn.addEventListener('click', () => {
      startPicking(btn.dataset.poc, btn.dataset.field);
    });
  });

  // POC input sync
  shadow.querySelectorAll('.zi-poc-input').forEach(inp => {
    inp.addEventListener('input', () => {
      const poc = inp.dataset.poc === '1' ? state.poc1 : state.poc2;
      poc[inp.dataset.field] = inp.value;
      updatePocTags();
    });
  });

  // Assign contact to POC
  shadow.querySelectorAll('.zi-assign-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      const idx = parseInt(btn.dataset.idx);
      const pocNum = btn.dataset.poc;
      const c = data.contacts[idx];
      if (!c) return;
      const poc = pocNum === '1' ? state.poc1 : state.poc2;
      poc.name = c.name;
      poc.designation = c.designation;
      poc.email = c.emails[0]?.value || '';
      poc.phone = c.phones[0]?.value || '';
      syncPocFields(pocNum);
      updatePocTags();
      showToast(`✓ ${c.name} → POC ${pocNum}`);
    });
  });

  // Click individual email/phone chips
  shadow.querySelectorAll('.zi-email-chip').forEach(chip => {
    chip.addEventListener('click', (e) => {
      e.stopPropagation();
      const email = chip.dataset.email;
      const targetPoc = state.poc1.name ? (state.poc2.name ? '1' : '2') : '1';
      const poc = targetPoc === '1' ? state.poc1 : state.poc2;
      poc.email = email;
      syncPocFields(targetPoc);
      updatePocTags();
      showToast(`📧 ${email} → POC ${targetPoc}`);
    });
  });

  shadow.querySelectorAll('.zi-phone-chip').forEach(chip => {
    chip.addEventListener('click', (e) => {
      e.stopPropagation();
      const phone = chip.dataset.phone;
      const targetPoc = state.poc1.name ? (state.poc2.name ? '1' : '2') : '1';
      const poc = targetPoc === '1' ? state.poc1 : state.poc2;
      poc.phone = phone;
      syncPocFields(targetPoc);
      updatePocTags();
      showToast(`📞 ${phone} → POC ${targetPoc}`);
    });
  });

  // PASTE to Excel
  shadow.getElementById('zi-paste-btn').addEventListener('click', () => {
    stopPicking();
    const rowData = {
      COMPANY_NAME: state.company,
      SECTOR: state.sector,
      POC1: state.poc1.name,
      DESIGNATION: state.poc1.designation,
      PHONE_NUMBER: state.poc1.phone,
      MAIL: state.poc1.email,
      POC2: state.poc2.name,
      DESIGNATION_2: state.poc2.designation,
      PHONE: state.poc2.phone,
      MAIL_2: state.poc2.email
    };
    chrome.runtime.sendMessage({ action: 'zoominfoPaste', rowData }, (resp) => {
      if (resp && resp.ok) {
        showToast('✓ Row pasted to Excel!');
        state.poc1 = { name: '', designation: '', phone: '', email: '' };
        state.poc2 = { name: '', designation: '', phone: '', email: '' };
        syncPocFields('1');
        syncPocFields('2');
        updatePocTags();
      } else {
        showToast('⚠ Failed — open Manager & connect a file first');
      }
    });
  });

  shadow.getElementById('zi-open-excel-btn').addEventListener('click', () => {
    chrome.runtime.sendMessage({ action: 'openAppTab' });
  });

  shadow.getElementById('zi-paste-company-btn').addEventListener('click', () => {
    stopPicking();
    const rowData = {
      COMPANY_NAME: state.company,
      SECTOR: state.sector,
      POC1: '', DESIGNATION: '', PHONE_NUMBER: '', MAIL: '',
      POC2: '', DESIGNATION_2: '', PHONE: '', MAIL_2: ''
    };
    chrome.runtime.sendMessage({ action: 'zoominfoPaste', rowData }, (resp) => {
      if (resp && resp.ok) showToast('✓ Company info pasted!');
      else showToast('⚠ Failed — open Manager & connect a file first');
    });
  });

  function syncPocFields(pocNum) {
    const poc = pocNum === '1' ? state.poc1 : state.poc2;
    shadow.querySelectorAll(`.zi-poc-input[data-poc="${pocNum}"]`).forEach(inp => {
      inp.value = poc[inp.dataset.field];
    });
  }

  function updatePocTags() {
    const tag1 = shadow.getElementById('zi-poc1-tag');
    const tag2 = shadow.getElementById('zi-poc2-tag');
    tag1.textContent = state.poc1.name ? `✓ ${state.poc1.name}` : 'Not assigned';
    tag1.classList.toggle('assigned', !!state.poc1.name);
    tag2.textContent = state.poc2.name ? `✓ ${state.poc2.name}` : 'Not assigned';
    tag2.classList.toggle('assigned', !!state.poc2.name);
  }
}

function escAttrZi(s) { return String(s || '').replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
function escHtmlZi(s) { return String(s || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }

const ZI_PANEL_CSS = `
  * { margin: 0; padding: 0; box-sizing: border-box; }
  .zi-sidebar {
    width: 100%; height: 100vh; background: #ffffff;
    display: flex; flex-direction: column; color: #1a1a2e;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    border-left: 2px solid #667eea;
  }
  .zi-header {
    padding: 16px 20px; background: #f0f2ff; border-bottom: 1px solid #d0d5f0;
  }
  .zi-title-row {
    display: flex; justify-content: space-between; align-items: center;
  }
  .zi-title-row h2 { font-size: 17px; color: #1a1a2e; font-weight: 700; }
  .zi-header-btns { display: flex; gap: 6px; }
  .zi-header-btns button {
    background: #fff; border: 1px solid #d0d5f0; color: #555; font-size: 15px;
    width: 32px; height: 32px; border-radius: 6px; cursor: pointer; transition: all 0.15s;
  }
  .zi-header-btns button:hover { background: #e8ecff; border-color: #667eea; color: #333; }
  .zi-badge {
    margin-top: 6px; font-size: 12px; color: #667eea; font-weight: 600;
  }
  .zi-pick-status {
    margin-top: 6px; font-size: 12px; color: #999; min-height: 18px;
    transition: color 0.2s;
  }
  .zi-pick-status.active { color: #d48806; font-weight: 600; }
  .zi-body {
    flex: 1; overflow-y: auto; padding: 14px 20px;
  }
  .zi-section {
    margin-bottom: 16px; padding: 14px 16px; background: #f7f8fc;
    border: 1px solid #e0e3f0; border-radius: 10px;
  }
  .zi-section-title {
    font-size: 13px; font-weight: 700; color: #667eea; text-transform: uppercase;
    letter-spacing: 0.5px; margin-bottom: 10px; display: flex; align-items: center; gap: 8px;
  }
  .zi-assigned-tag {
    font-size: 11px; padding: 2px 10px; border-radius: 12px;
    background: #eee; color: #888; font-weight: 500; text-transform: none;
  }
  .zi-assigned-tag.assigned {
    background: #e6f9ee; color: #0a7c3e;
  }
  .zi-field {
    margin-bottom: 10px;
  }
  .zi-field label {
    display: block; font-size: 11px; color: #777; margin-bottom: 4px;
    text-transform: uppercase; letter-spacing: 0.3px; font-weight: 600;
  }
  .zi-field-row {
    display: flex; gap: 6px; align-items: center;
  }
  .zi-input {
    flex: 1; padding: 8px 12px; background: #fff; border: 1px solid #d0d5f0;
    border-radius: 6px; color: #1a1a2e; font-size: 13px; outline: none; font-family: inherit;
    min-width: 0;
  }
  .zi-input:focus { border-color: #667eea; box-shadow: 0 0 0 2px rgba(102,126,234,0.15); }
  .zi-input::placeholder { color: #aab; }
  .zi-pick-btn {
    width: 34px; height: 34px; flex-shrink: 0; border: 1px solid #d0d5f0; background: #fff;
    border-radius: 6px; font-size: 15px; cursor: pointer; transition: all 0.15s;
    display: flex; align-items: center; justify-content: center;
  }
  .zi-pick-btn:hover { border-color: #d48806; background: #fffbe6; }
  .zi-pick-btn.picking {
    border-color: #d48806; background: #fffbe6; animation: zi-pulse 1s infinite;
  }
  @keyframes zi-pulse {
    0%, 100% { box-shadow: 0 0 0 0 rgba(212,136,6,0.3); }
    50% { box-shadow: 0 0 0 4px rgba(212,136,6,0.1); }
  }
  .zi-hint {
    font-size: 11px; color: #888; margin-bottom: 10px; line-height: 1.5;
  }
  .zi-hint b { color: #667eea; }
  .zi-contacts-list {
    display: flex; flex-direction: column; gap: 10px; max-height: 400px; overflow-y: auto;
  }
  .zi-empty {
    text-align: center; color: #888; font-size: 13px; padding: 24px 12px; line-height: 1.8;
  }
  .zi-contact-card {
    background: #fff; border: 1px solid #e0e3f0; border-radius: 10px;
    padding: 12px 14px; transition: border-color 0.15s;
  }
  .zi-contact-card:hover { border-color: #667eea; }
  .zi-contact-main { margin-bottom: 8px; }
  .zi-contact-name-row { display: flex; justify-content: space-between; align-items: center; gap: 8px; }
  .zi-contact-name { font-size: 14px; font-weight: 600; color: #1a1a2e; }
  .zi-refetch-btn {
    padding: 4px 10px; background: #fffbe6; border: 1px solid #ffe58f; border-radius: 5px;
    color: #d48806; font-size: 11px; font-weight: 600; cursor: pointer; transition: all 0.15s;
    white-space: nowrap; flex-shrink: 0;
  }
  .zi-refetch-btn:hover { background: #fff1b8; border-color: #d48806; }
  .zi-contact-title { font-size: 12px; color: #666; margin-top: 3px; }
  .zi-no-data { color: #aaa; font-style: italic; font-size: 11px; }
  .zi-contact-details { margin-bottom: 8px; }
  .zi-detail-row { font-size: 12px; color: #555; margin-bottom: 4px; display: flex; flex-wrap: wrap; gap: 5px; align-items: center; }
  .zi-chip {
    display: inline-block; padding: 3px 10px; border-radius: 12px;
    font-size: 11px; cursor: pointer; transition: all 0.15s;
  }
  .zi-email-chip { background: #e8f0fe; color: #1a73e8; border: 1px solid #c6dafc; }
  .zi-email-chip:hover { background: #c6dafc; border-color: #1a73e8; }
  .zi-phone-chip { background: #e6f9ee; color: #0a7c3e; border: 1px solid #b7ebc9; }
  .zi-phone-chip:hover { background: #b7ebc9; border-color: #0a7c3e; }
  .zi-contact-actions {
    display: flex; gap: 8px;
  }
  .zi-assign-btn {
    padding: 5px 14px; background: #e8ecff;
    border: 1px solid #c0c8f0; border-radius: 6px; color: #4a5cc5;
    font-size: 12px; font-weight: 600; cursor: pointer; transition: all 0.15s;
  }
  .zi-assign-btn:hover { background: #667eea; color: #fff; }
  .zi-assign-btn-2 { border-color: #ffe58f; color: #d48806; background: #fffbe6; }
  .zi-assign-btn-2:hover { background: #d48806; color: #fff; }
  .zi-footer {
    padding: 14px 20px; background: #f0f2ff; border-top: 1px solid #d0d5f0;
    display: flex; gap: 10px;
  }
  .zi-paste-btn {
    flex: 1; padding: 12px; border: none; border-radius: 10px;
    font-size: 14px; font-weight: 700; cursor: pointer; transition: all 0.15s;
    background: linear-gradient(135deg, #667eea, #764ba2); color: #fff;
  }
  .zi-paste-btn:hover { opacity: 0.9; transform: translateY(-1px); }
  .zi-paste-secondary {
    background: #fff; color: #667eea; border: 1px solid #d0d5f0;
  }
  .zi-paste-secondary:hover { background: #e8ecff; border-color: #667eea; opacity: 1; }
  .zi-open-excel {
    background: #f0faf4; color: #0a7c3e; border: 1px solid #b7ebc9; flex: 0.7;
  }
  .zi-open-excel:hover { background: #d4f5e0; border-color: #0a7c3e; opacity: 1; }
  .zi-no-details {
    font-size: 11px; color: #aaa; font-style: italic;
  }
  .zi-tag {
    display: inline-block; font-size: 9px; font-weight: 700; color: #888;
    background: #f0f0f0; border-radius: 4px; padding: 0 4px; margin-left: 3px;
    vertical-align: middle; letter-spacing: 0.3px;
  }
  .zi-email-chip .zi-tag { color: #1a73e8; background: #d4e4fd; }
  .zi-phone-chip .zi-tag { color: #0a7c3e; background: #c8ecd5; }
  .zi-body::-webkit-scrollbar, .zi-contacts-list::-webkit-scrollbar { width: 6px; }
  .zi-body::-webkit-scrollbar-thumb, .zi-contacts-list::-webkit-scrollbar-thumb {
    background: #d0d5f0; border-radius: 3px;
  }
  .zi-body::-webkit-scrollbar-track, .zi-contacts-list::-webkit-scrollbar-track { background: transparent; }
`;

// ─── Toast notification ───
function showToast(message) {
  let host = document.getElementById('ecp-toast-host');
  if (!host) {
    host = document.createElement('div');
    host.id = 'ecp-toast-host';
    host.style.cssText = 'position:fixed;bottom:24px;right:24px;z-index:2147483646;pointer-events:none;';
    document.body.appendChild(host);
    host.attachShadow({ mode: 'open' });
    host.shadowRoot.innerHTML = `
      <style>
        .toast {
          padding: 10px 18px; border-radius: 10px; background: #1a2a1a; color: #38ef7d;
          border: 1px solid #2a5a2a; font: 600 13px -apple-system, BlinkMacSystemFont, sans-serif;
          box-shadow: 0 8px 30px rgba(0,0,0,0.4); opacity: 0; transform: translateY(10px);
          transition: all 0.25s ease; pointer-events: none; max-width: 400px;
          word-break: break-word;
        }
        .toast.show { opacity: 1; transform: translateY(0); }
      </style>
      <div class="toast"></div>
    `;
  }
  const toast = host.shadowRoot.querySelector('.toast');
  toast.textContent = message;
  toast.classList.add('show');
  clearTimeout(toastTimeout);
  toastTimeout = setTimeout(() => toast.classList.remove('show'), 2500);
}

// ─── Cell Picker Overlay ───
function showCellPicker(selectedText, headers, rows, cursor) {
  cursor = cursor || { row: 0, col: 0 };
  if (overlayContainer) overlayContainer.remove();

  overlayContainer = document.createElement('div');
  overlayContainer.id = 'excel-copypaste-overlay-host';
  overlayContainer.style.cssText = 'position:fixed;top:0;left:0;width:100%;height:100%;z-index:2147483647;';
  document.body.appendChild(overlayContainer);

  const shadow = overlayContainer.attachShadow({ mode: 'open' });
  activeShadow = shadow;

  const style = document.createElement('style');
  style.textContent = CSS_TEXT;
  shadow.appendChild(style);

  const bg = document.createElement('div');
  bg.className = 'overlay-bg';
  bg.addEventListener('click', e => { if (e.target === bg) closeOverlay(); });

  const panel = document.createElement('div');
  panel.className = 'panel';

  // ── Header
  const hdr = document.createElement('div');
  hdr.className = 'panel-header';

  const hdrLeft = document.createElement('div');
  hdrLeft.className = 'header-left';
  const title = document.createElement('h2');
  title.textContent = 'Send to Excel';
  hdrLeft.appendChild(title);
  const preview = document.createElement('div');
  preview.className = 'selected-text';
  preview.textContent = selectedText.length > 100 ? selectedText.substring(0, 100) + '...' : selectedText;
  preview.title = selectedText;
  hdrLeft.appendChild(preview);
  hdr.appendChild(hdrLeft);

  const hdrRight = document.createElement('div');
  hdrRight.className = 'header-right';

  // Mode toggle
  const modeToggle = document.createElement('div');
  modeToggle.className = 'mode-toggle';
  const btnQuick = document.createElement('button');
  btnQuick.className = 'mode-btn active';
  btnQuick.textContent = '⚡ Quick';
  btnQuick.title = 'Pick a column — auto fills next empty row';
  const btnGrid = document.createElement('button');
  btnGrid.className = 'mode-btn';
  btnGrid.textContent = '🔲 Grid';
  btnGrid.title = 'Pick exact row & column';
  modeToggle.appendChild(btnQuick);
  modeToggle.appendChild(btnGrid);
  hdrRight.appendChild(modeToggle);

  const closeBtn = document.createElement('button');
  closeBtn.className = 'close-btn';
  closeBtn.textContent = '✕';
  closeBtn.addEventListener('click', closeOverlay);
  hdrRight.appendChild(closeBtn);
  hdr.appendChild(hdrRight);
  panel.appendChild(hdr);

  // ── Quick mode (column cards)
  const quickView = document.createElement('div');
  quickView.className = 'quick-view';

  const quickHint = document.createElement('div');
  quickHint.className = 'quick-hint';
  const nextColName = headers[cursor.col] || headers[0];
  const nextRowNum = cursor.row + 1;
  quickHint.textContent = `Next: Row ${nextRowNum} → "${nextColName}" · Pick a column or press 1-9.`;
  quickView.appendChild(quickHint);

  // ⚡ Next button
  const nextBtn = document.createElement('button');
  nextBtn.className = 'next-btn';
  nextBtn.textContent = `⚡ Paste to Row ${nextRowNum} → "${nextColName}"`;
  nextBtn.addEventListener('click', () => doNextPaste(selectedText));
  quickView.appendChild(nextBtn);

  const cardGrid = document.createElement('div');
  cardGrid.className = 'card-grid';

  headers.forEach((h, i) => {
    // Find how many filled cells + next empty row number
    const filledCount = rows.filter(r => r[h] && String(r[h]).trim() !== '').length;
    const nextRow = rows.findIndex(r => !r[h] || String(r[h]).trim() === '');
    const targetRowNum = nextRow >= 0 ? nextRow + 1 : rows.length + 1;

    const card = document.createElement('div');
    card.className = 'col-card' + (i === cursor.col ? ' suggested' : '');
    card.tabIndex = 0;

    const shortcut = document.createElement('span');
    shortcut.className = 'shortcut-key';
    shortcut.textContent = i < 9 ? (i + 1) : '';
    card.appendChild(shortcut);

    const colName = document.createElement('div');
    colName.className = 'col-name';
    colName.textContent = h;
    card.appendChild(colName);

    const meta = document.createElement('div');
    meta.className = 'col-meta';
    meta.textContent = `${filledCount} filled · Row ${targetRowNum}`;
    card.appendChild(meta);

    card.addEventListener('click', () => doQuickPaste(h, selectedText));
    if (i === cursor.col) {
      // Auto-focus the suggested card
      setTimeout(() => card.focus(), 100);
    }
    cardGrid.appendChild(card);
  });

  quickView.appendChild(cardGrid);
  panel.appendChild(quickView);

  // ── Grid mode (full spreadsheet)
  const gridView = document.createElement('div');
  gridView.className = 'grid-view hidden';

  // Search bar for large tables
  if (rows.length > 10) {
    const searchBar = document.createElement('div');
    searchBar.className = 'search-bar';
    const searchInput = document.createElement('input');
    searchInput.type = 'text';
    searchInput.placeholder = 'Search rows...';
    searchInput.className = 'search-input';
    searchInput.addEventListener('input', () => {
      const q = searchInput.value.toLowerCase();
      gridView.querySelectorAll('tbody tr').forEach(tr => {
        if (tr.classList.contains('new-row-tr')) { tr.style.display = ''; return; }
        const text = tr.textContent.toLowerCase();
        tr.style.display = text.includes(q) ? '' : 'none';
      });
    });
    searchBar.appendChild(searchInput);
    gridView.appendChild(searchBar);
  }

  const tableWrap = document.createElement('div');
  tableWrap.className = 'table-wrap';

  const table = document.createElement('table');
  const thead = document.createElement('thead');
  const thr = document.createElement('tr');
  const thNum = document.createElement('th');
  thNum.textContent = '#';
  thr.appendChild(thNum);
  headers.forEach(h => {
    const th = document.createElement('th');
    th.textContent = h;
    th.className = 'col-header';
    th.title = `New row → "${h}"`;
    th.addEventListener('click', () => {
      chrome.runtime.sendMessage({ action: 'cellSelected', rowIdx: -1, colName: h, text: selectedText });
      flashAndClose(`New row → ${h}`);
    });
    thr.appendChild(th);
  });
  thead.appendChild(thr);
  table.appendChild(thead);

  const tbody = document.createElement('tbody');
  rows.forEach((row, ri) => {
    const tr = document.createElement('tr');
    const tdN = document.createElement('td');
    tdN.textContent = ri + 1;
    tdN.className = 'row-num';
    tr.appendChild(tdN);

    headers.forEach(h => {
      const td = document.createElement('td');
      const val = row[h] || '';
      td.textContent = val;
      const isSuggested = (ri === cursor.row && headers.indexOf(h) === cursor.col);
      td.className = (val ? 'cell filled' : 'cell empty') + (isSuggested ? ' suggested-cell' : '');
      td.title = val ? `Replace: "${val}"` : `Row ${ri + 1} → ${h}`;
      td.addEventListener('click', () => {
        chrome.runtime.sendMessage({ action: 'cellSelected', rowIdx: ri, colName: h, text: selectedText });
        flashAndClose(`Row ${ri + 1} → ${h}`);
      });
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });

  // New row at bottom
  const newTr = document.createElement('tr');
  newTr.className = 'new-row-tr';
  const newTdN = document.createElement('td');
  newTdN.textContent = '+';
  newTdN.className = 'row-num plus';
  newTr.appendChild(newTdN);
  headers.forEach(h => {
    const td = document.createElement('td');
    td.className = 'cell new-row-cell';
    td.textContent = '+ new row';
    td.addEventListener('click', () => {
      chrome.runtime.sendMessage({ action: 'cellSelected', rowIdx: -1, colName: h, text: selectedText });
      flashAndClose(`New row → ${h}`);
    });
    newTr.appendChild(td);
  });
  tbody.appendChild(newTr);
  table.appendChild(tbody);
  tableWrap.appendChild(table);
  gridView.appendChild(tableWrap);
  panel.appendChild(gridView);

  // ── Footer
  const footer = document.createElement('div');
  footer.className = 'panel-footer';
  footer.id = 'ecp-footer';
  footer.textContent = 'Enter = paste next · 1-9 = column · Tab = switch mode · Esc = close';
  panel.appendChild(footer);

  bg.appendChild(panel);
  shadow.appendChild(bg);

  // ── Mode toggle logic
  btnQuick.addEventListener('click', () => {
    btnQuick.classList.add('active');
    btnGrid.classList.remove('active');
    quickView.classList.remove('hidden');
    gridView.classList.add('hidden');
  });
  btnGrid.addEventListener('click', () => {
    btnGrid.classList.add('active');
    btnQuick.classList.remove('active');
    gridView.classList.remove('hidden');
    quickView.classList.add('hidden');
  });

  // ── Keyboard shortcuts
  const keyHandler = (e) => {
    if (e.key === 'Escape') {
      closeOverlay();
      document.removeEventListener('keydown', keyHandler);
      return;
    }
    // Number keys 1-9 for quick column selection (only in quick mode)
    if (!quickView.classList.contains('hidden')) {
      if (e.key === 'Enter') {
        doNextPaste(selectedText);
        document.removeEventListener('keydown', keyHandler);
        return;
      }
      const num = parseInt(e.key, 10);
      if (num >= 1 && num <= Math.min(9, headers.length)) {
        doQuickPaste(headers[num - 1], selectedText);
        document.removeEventListener('keydown', keyHandler);
      }
    }
    // Tab to switch modes
    if (e.key === 'Tab') {
      e.preventDefault();
      if (quickView.classList.contains('hidden')) {
        btnQuick.click();
      } else {
        btnGrid.click();
      }
    }
  };
  document.addEventListener('keydown', keyHandler);

  // Auto-scroll grid to cursor row
  const scrollTarget = cursor.row;
  if (scrollTarget > 3) {
    setTimeout(() => {
      const targetTr = tbody.children[scrollTarget];
      if (targetTr) targetTr.scrollIntoView({ block: 'center', behavior: 'smooth' });
    }, 100);
  }
}

function doQuickPaste(colName, text) {
  chrome.runtime.sendMessage({ action: 'quickPaste', colName, text });
  flashAndClose(`⚡ "${colName}" ← done`);
}

function doNextPaste(text) {
  chrome.runtime.sendMessage({ action: 'nextPaste', text });
  flashAndClose('⚡ Pasted to next cell');
}

function flashAndClose(message) {
  if (activeShadow) {
    const footer = activeShadow.getElementById('ecp-footer');
    if (footer) {
      footer.textContent = '✓ ' + message;
      footer.style.color = '#38ef7d';
      footer.style.borderColor = '#2a5a2a';
    }
  }
  showToast(message);
  setTimeout(closeOverlay, 400);
}

function closeOverlay() {
  if (overlayContainer) {
    overlayContainer.remove();
    overlayContainer = null;
    activeShadow = null;
  }
}

// ─── Styles ───
const CSS_TEXT = `
  * { margin: 0; padding: 0; box-sizing: border-box; }

  .overlay-bg {
    position: fixed; top: 0; left: 0; width: 100%; height: 100%;
    background: rgba(0,0,0,0.55); display: flex; align-items: center; justify-content: center;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    animation: fadeIn 0.15s ease;
  }
  @keyframes fadeIn { from { opacity: 0; } to { opacity: 1; } }

  .panel {
    background: #13132b; border-radius: 16px; border: 1px solid #2a2a4a;
    width: 92%; max-width: 850px; max-height: 82vh; display: flex; flex-direction: column;
    box-shadow: 0 24px 80px rgba(0,0,0,0.6);
    animation: slideUp 0.2s ease;
  }
  @keyframes slideUp { from { transform: translateY(20px); opacity: 0; } to { transform: translateY(0); opacity: 1; } }

  .panel-header {
    padding: 16px 20px; border-bottom: 1px solid #2a2a4a;
    display: flex; justify-content: space-between; align-items: flex-start; gap: 12px;
  }
  .header-left { flex: 1; min-width: 0; }
  .header-right { display: flex; align-items: center; gap: 10px; flex-shrink: 0; }

  .panel-header h2 { color: #fff; font-size: 15px; margin-bottom: 6px; }

  .selected-text {
    display: inline-block; padding: 5px 12px; background: #667eea18; border: 1px solid #667eea55;
    border-radius: 8px; color: #a0b4ff; font-size: 12px; max-width: 100%;
    overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
  }

  .mode-toggle {
    display: flex; background: #1a1a3e; border-radius: 8px; border: 1px solid #2a2a4a; overflow: hidden;
  }
  .mode-btn {
    padding: 6px 14px; border: none; background: none; color: #666; font-size: 12px;
    font-weight: 600; cursor: pointer; transition: all 0.15s;
  }
  .mode-btn.active { background: #667eea; color: #fff; }
  .mode-btn:hover:not(.active) { color: #aaa; }

  .close-btn {
    background: none; border: none; color: #ff6b6b; font-size: 20px; cursor: pointer;
    padding: 2px 6px; line-height: 1; border-radius: 6px; transition: background 0.15s;
  }
  .close-btn:hover { background: #ff6b6b22; }

  /* ── Quick Mode ── */
  .quick-view { padding: 16px 20px; overflow-y: auto; flex: 1; }
  .quick-hint { color: #555; font-size: 12px; margin-bottom: 10px; text-align: center; }
  .next-btn {
    display: block; width: 100%; padding: 12px; margin-bottom: 14px;
    background: linear-gradient(135deg, #667eea, #764ba2); color: #fff;
    border: none; border-radius: 10px; font-size: 14px; font-weight: 700;
    cursor: pointer; transition: all 0.15s; letter-spacing: 0.3px;
  }
  .next-btn:hover { transform: translateY(-1px); box-shadow: 0 4px 16px rgba(102, 126, 234, 0.35); }

  .card-grid {
    display: grid; grid-template-columns: repeat(auto-fill, minmax(160px, 1fr)); gap: 10px;
  }
  .col-card {
    position: relative; padding: 16px 14px; background: #1a1a3e;
    border: 1px solid #2a2a4a; border-radius: 12px; cursor: pointer;
    transition: all 0.15s; outline: none;
  }
  .col-card.suggested {
    border-color: #667eea; background: linear-gradient(135deg, #1e1e50, #2a2060);
    box-shadow: 0 0 12px rgba(102, 126, 234, 0.25);
  }
  .col-card:hover, .col-card:focus {
    border-color: #667eea; background: #1e1e45;
    transform: translateY(-2px); box-shadow: 0 6px 20px rgba(102, 126, 234, 0.15);
  }
  .shortcut-key {
    position: absolute; top: 8px; right: 10px; font-size: 10px; color: #555;
    background: #12122a; padding: 2px 6px; border-radius: 4px; font-weight: 700;
  }
  .col-name { font-size: 14px; font-weight: 600; color: #e0e0f0; margin-bottom: 6px; }
  .col-meta { font-size: 11px; color: #667eea; }

  /* ── Grid Mode ── */
  .grid-view { display: flex; flex-direction: column; flex: 1; overflow: hidden; }
  .search-bar { padding: 10px 16px; border-bottom: 1px solid #1e1e3a; }
  .search-input {
    width: 100%; padding: 8px 12px; background: #1a1a3e; color: #e0e0e0;
    border: 1px solid #2a2a4a; border-radius: 8px; font-size: 13px; outline: none;
  }
  .search-input:focus { border-color: #667eea; }
  .search-input::placeholder { color: #444; }

  .table-wrap { overflow: auto; flex: 1; }

  table { width: 100%; border-collapse: collapse; font-size: 12px; }

  thead th {
    position: sticky; top: 0; background: #16163a; padding: 9px 12px;
    text-align: left; color: #667eea; font-weight: 700; font-size: 11px;
    text-transform: uppercase; letter-spacing: 0.5px; border-bottom: 2px solid #2a2a4a;
    cursor: pointer; transition: background 0.15s;
  }
  thead th:hover { background: #1e2a50; }
  thead th:first-child { width: 44px; text-align: center; color: #444; cursor: default; }

  tbody td.row-num { text-align: center; color: #444; font-size: 11px; cursor: default; }
  tbody td.row-num.plus { color: #667eea; font-weight: 700; }

  tbody td.cell {
    padding: 7px 12px; border-bottom: 1px solid #1a1a30; cursor: pointer;
    transition: all 0.12s; max-width: 200px; overflow: hidden;
    text-overflow: ellipsis; white-space: nowrap;
  }
  tbody td.cell.filled { color: #a0a0c0; }
  tbody td.cell.empty { color: #333; }
  tbody td.cell.empty::after { content: '—'; }
  tbody td.cell:hover {
    background: #2a2a5a; outline: 2px solid #667eea; outline-offset: -2px; border-radius: 3px;
  }
  tbody td.cell.suggested-cell {
    background: #1e2a50; outline: 2px solid #667eea; outline-offset: -2px; border-radius: 3px;
    animation: pulse-cell 1.5s infinite;
  }
  @keyframes pulse-cell {
    0%, 100% { outline-color: #667eea; }
    50% { outline-color: #a0b4ff; }
  }
  tbody td.new-row-cell {
    color: #667eea !important; font-weight: 600; text-align: center; cursor: pointer;
  }
  tbody td.new-row-cell:hover { background: #1a2a4a; }

  .panel-footer {
    padding: 10px 20px; border-top: 1px solid #2a2a4a;
    color: #444; font-size: 11px; text-align: center;
    transition: all 0.2s;
  }

  .hidden { display: none !important; }
`;

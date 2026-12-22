/* מלאי חכם — לוגיקת אפליקציה לסנכרון מלאי ומכירות מול Google Sheets */

const STORAGE_KEYS = {
  scriptUrl: 'inv_sync_script_url',
  geminiKey: 'inv_sync_gemini_key',
  geminiModel: 'inv_sync_gemini_model'
};

const SHEET_URL = 'https://docs.google.com/spreadsheets/d/1PTKcJAHeoRtK_3u4K38eKwVU2gh3dEhiijxA2jfKiy8/edit';

const APPS_SCRIPT_CODE = `const SHEET_MAIN = 'מלאי ומכירות';
const SHEET_LOG = 'היסטוריית עדכונים';

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_MAIN);
    if (!sheet) return jsonResponse({ ok: false, error: 'לא נמצאה לשונית בשם ' + SHEET_MAIN });
    const lastRow = sheet.getLastRow();
    const items = [];
    if (lastRow >= 2) {
      const values = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
      values.forEach(function (row, idx) {
        if (!row[0] && !row[1]) return;
        items.push({
          row: idx + 2,
          sku: String(row[0] || '').trim(),
          name: String(row[1] || '').trim(),
          opening: toNumberOrNull(row[2]),
          sales: toNumberOrNull(row[3]),
          expected: toNumberOrNull(row[4]),
          counted: toNumberOrNull(row[5]),
          gap: toNumberOrNull(row[6]),
          status: String(row[7] || ''),
          updatedAt: formatDateCell(row[8])
        });
      });
    }
    return jsonResponse({ ok: true, spreadsheetName: ss.getName(), items: items });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const payload = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    const items = Array.isArray(payload.items) ? payload.items : [];
    const mode = payload.mode || 'both';
    const source = payload.source || 'אפליקציית ווב';
    const updateDate = payload.date || formatDate(new Date());
    const notes = payload.notes || '';
    const salesAction = payload.salesAction || 'replace';
    if (items.length === 0) return jsonResponse({ ok: false, error: 'לא התקבלו פריטים לעדכון' });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_MAIN);
    const logSheet = ss.getSheetByName(SHEET_LOG);
    if (!sheet) return jsonResponse({ ok: false, error: 'לא נמצאה לשונית בשם ' + SHEET_MAIN });

    const lastRow = sheet.getLastRow();
    const existingData = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, 9).getValues() : [];
    const skuMap = {}, nameMap = {};
    existingData.forEach(function (row, i) {
      const rNum = i + 2;
      const sku = normalizeKey(row[0]);
      const name = normalizeKey(row[1]);
      if (sku) skuMap[sku] = rNum;
      if (name) nameMap[name] = rNum;
    });

    let updatedCount = 0, addedCount = 0, nextRow = Math.max(lastRow + 1, 2);
    const timestamp = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd HH:mm');
    const logRows = [];

    items.forEach(function (item) {
      const sku = String(item.sku || '').trim();
      const name = String(item.name || '').trim();
      if (!sku && !name) return;
      let targetRow = (sku && skuMap[normalizeKey(sku)]) || (name && nameMap[normalizeKey(name)]) || null;
      const hasOpening = item.opening !== undefined && item.opening !== null && item.opening !== '';
      const hasSales = item.sales !== undefined && item.sales !== null && item.sales !== '';
      const hasCounted = item.counted !== undefined && item.counted !== null && item.counted !== '';
      const openingVal = hasOpening ? Number(item.opening) : null;
      const salesVal = hasSales ? Number(item.sales) : null;
      const countedVal = hasCounted ? Number(item.counted) : null;

      if (targetRow) {
        if (hasOpening && !isNaN(openingVal)) sheet.getRange(targetRow, 3).setValue(openingVal);
        if ((mode === 'sales' || mode === 'both') && hasSales && !isNaN(salesVal)) {
          const cell = sheet.getRange(targetRow, 4);
          cell.setValue(salesAction === 'add' ? (Number(cell.getValue()) || 0) + salesVal : salesVal);
        }
        if ((mode === 'inventory' || mode === 'both') && hasCounted && !isNaN(countedVal)) {
          sheet.getRange(targetRow, 6).setValue(countedVal);
        }
        sheet.getRange(targetRow, 9).setValue(updateDate);
        ensureRowFormulas(sheet, targetRow);
        updatedCount++;
      } else {
        targetRow = nextRow++;
        const finalSku = sku || ('NEW-' + (targetRow - 1));
        const finalName = name || finalSku;
        sheet.getRange(targetRow, 1).setValue(finalSku);
        sheet.getRange(targetRow, 2).setValue(finalName);
        sheet.getRange(targetRow, 3).setValue(hasOpening && !isNaN(openingVal) ? openingVal : 0);
        sheet.getRange(targetRow, 4).setValue(hasSales && !isNaN(salesVal) ? salesVal : 0);
        if (hasCounted && !isNaN(countedVal)) sheet.getRange(targetRow, 6).setValue(countedVal);
        sheet.getRange(targetRow, 9).setValue(updateDate);
        ensureRowFormulas(sheet, targetRow);
        skuMap[normalizeKey(finalSku)] = targetRow;
        nameMap[normalizeKey(finalName)] = targetRow;
        addedCount++;
      }

      if (logSheet) {
        if ((mode === 'inventory' || mode === 'both') && hasCounted && !isNaN(countedVal)) {
          logRows.push([timestamp, 'ספירת מלאי', sku || '-', name || '-', countedVal, source, notes]);
        }
        if ((mode === 'sales' || mode === 'both') && hasSales && !isNaN(salesVal)) {
          logRows.push([timestamp, 'מכירות', sku || '-', name || '-', salesVal, source, notes]);
        }
      }
    });

    if (logSheet && logRows.length > 0) {
      logSheet.getRange(logSheet.getLastRow() + 1, 1, logRows.length, 7).setValues(logRows);
    }
    return jsonResponse({ ok: true, updated: updatedCount, added: addedCount, logged: logRows.length, date: updateDate });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function ensureRowFormulas(sheet, row) {
  sheet.getRange(row, 5).setFormula('=IF(A' + row + '="","",C' + row + '-D' + row + ')');
  sheet.getRange(row, 7).setFormula('=IF(OR(A' + row + '="",F' + row + '=""),"",F' + row + '-E' + row + ')');
  sheet.getRange(row, 8).setFormula('=IF(A' + row + '="","",IF(F' + row + '="","ממתין לספירה",IF(G' + row + '=0,"תקין",IF(G' + row + '<0,"חוסר","עודף"))))');
}
function normalizeKey(v) { return String(v || '').trim().toLowerCase().replace(/\\s+/g, ' '); }
function toNumberOrNull(v) { if (v === '' || v === null || v === undefined) return null; const n = Number(v); return isNaN(n) ? null : n; }
function formatDate(d) { return Utilities.formatDate(d, 'Asia/Jerusalem', 'yyyy-MM-dd'); }
function formatDateCell(v) { return !v ? '' : (Object.prototype.toString.call(v) === '[object Date]' ? formatDate(v) : String(v)); }
function jsonResponse(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }`;

const DEMO_ITEMS = [
  { sku: 'CF-001', name: 'פולי קפה אספרסו (ק"ג)', opening: 25, sales: 9, counted: 15 },
  { sku: 'ML-001', name: 'חלב טרי 3% (ליטר)', opening: 40, sales: 24, counted: 16 },
  { sku: 'ML-002', name: 'חלב שיבולת שועל (ליטר)', opening: 24, sales: 11, counted: 12 },
  { sku: 'BK-001', name: 'קרואסון חמאה (יח\')', opening: 60, sales: 45, counted: 15 },
  { sku: 'BK-002', name: 'בייגל שומשום (יח\')', opening: 45, sales: 30, counted: 16 },
  { sku: 'DR-001', name: 'קולה זירו פחית (יח\')', opening: 72, sales: 28, counted: 42 }
];

const state = {
  inventoryFile: null,
  salesFile: null,
  items: [],
  knownSheetItems: [],
  filter: ''
};

// Elements
const els = {};

document.addEventListener('DOMContentLoaded', () => {
  bindElements();
  initDefaults();
  bindEvents();
  updateConnectionBadge();
  renderTable();
});

function bindElements() {
  const ids = [
    'connectionStatus', 'connectionStatusText', 'openSheetLink', 'openSettingsBtn',
    'noticeBanner', 'noticeText', 'noticeClose',
    'inventoryDropzone', 'inventoryFileInput', 'inventoryCameraInput', 'inventoryPreview',
    'salesDropzone', 'salesFileInput', 'salesCameraInput', 'salesPreview',
    'updateDate', 'salesAction', 'updateNotes',
    'loadDemoBtn', 'fetchSheetBtn', 'analyzeBtn', 'analyzeBtnSpinner', 'analyzeBtnLabel',
    'kpiTotal', 'kpiOk', 'kpiShort', 'kpiOver',
    'searchInput', 'addRowBtn', 'clearTableBtn',
    'itemsTableBody', 'emptyState', 'footerSummary',
    'exportCsvBtn', 'syncSheetBtn', 'syncBtnSpinner', 'syncBtnLabel',
    'settingsModal', 'closeSettingsBtn', 'scriptUrlInput', 'geminiKeyInput', 'geminiModelSelect',
    'copyScriptBtn', 'scriptCodePreview', 'testConnectionBtn', 'saveSettingsBtn'
  ];
  ids.forEach(id => { els[id] = document.getElementById(id); });
}

function initDefaults() {
  const today = new Date();
  const yyyy = today.getFullYear();
  const mm = String(today.getMonth() + 1).padStart(2, '0');
  const dd = String(today.getDate()).padStart(2, '0');
  els.updateDate.value = `${yyyy}-${mm}-${dd}`;
  els.openSheetLink.href = SHEET_URL;
  els.scriptCodePreview.textContent = APPS_SCRIPT_CODE;

  els.scriptUrlInput.value = localStorage.getItem(STORAGE_KEYS.scriptUrl) || '';
  els.geminiKeyInput.value = localStorage.getItem(STORAGE_KEYS.geminiKey) || '';
  els.geminiModelSelect.value = localStorage.getItem(STORAGE_KEYS.geminiModel) || 'gemini-2.5-flash';
}

function bindEvents() {
  // Dropzones & file inputs
  setupUploadZone(els.inventoryDropzone, els.inventoryFileInput, els.inventoryCameraInput, 'inventory');
  setupUploadZone(els.salesDropzone, els.salesFileInput, els.salesCameraInput, 'sales');

  // Notice close
  els.noticeClose.addEventListener('click', hideNotice);

  // Actions
  els.loadDemoBtn.addEventListener('click', () => {
    state.items = DEMO_ITEMS.map(item => ({ ...item }));
    renderTable();
    showNotice('נטענו 6 פריטי דוגמה. אפשר לערוך כל תא ולבדוק את החישוב או לשלוח לגיליון.', 'info');
  });

  els.fetchSheetBtn.addEventListener('click', fetchFromSheet);
  els.analyzeBtn.addEventListener('click', analyzeUploads);
  els.addRowBtn.addEventListener('click', () => {
    state.items.push({ sku: '', name: '', opening: '', sales: '', counted: '' });
    renderTable();
    const lastInput = els.itemsTableBody.querySelector('tr:last-child input[data-field="name"]');
    if (lastInput) lastInput.focus();
  });

  els.clearTableBtn.addEventListener('click', () => {
    if (state.items.length === 0) return;
    if (confirm('לנקות את כל השורות מטבלת הבדיקה? (הגיליון עצמו לא יימחק)')) {
      state.items = [];
      renderTable();
    }
  });

  els.searchInput.addEventListener('input', (e) => {
    state.filter = e.target.value.trim().toLowerCase();
    renderTable();
  });

  els.exportCsvBtn.addEventListener('click', exportCsv);
  els.syncSheetBtn.addEventListener('click', syncToSheet);

  // Modal
  els.openSettingsBtn.addEventListener('click', () => els.settingsModal.classList.add('open'));
  els.closeSettingsBtn.addEventListener('click', () => els.settingsModal.classList.remove('open'));
  els.settingsModal.addEventListener('click', (e) => {
    if (e.target === els.settingsModal) els.settingsModal.classList.remove('open');
  });

  els.saveSettingsBtn.addEventListener('click', () => {
    localStorage.setItem(STORAGE_KEYS.scriptUrl, els.scriptUrlInput.value.trim());
    localStorage.setItem(STORAGE_KEYS.geminiKey, els.geminiKeyInput.value.trim());
    localStorage.setItem(STORAGE_KEYS.geminiModel, els.geminiModelSelect.value);
    updateConnectionBadge();
    els.settingsModal.classList.remove('open');
    showNotice('ההגדרות נשמרו בדפדפן.', 'success');
  });

  els.testConnectionBtn.addEventListener('click', async () => {
    const url = els.scriptUrlInput.value.trim();
    if (!url) {
      showNotice('הדבק קודם את כתובת Google Apps Script Web App URL.', 'warning');
      return;
    }
    localStorage.setItem(STORAGE_KEYS.scriptUrl, url);
    els.testConnectionBtn.disabled = true;
    els.testConnectionBtn.textContent = 'בודק...';
    try {
      const res = await fetch(url, { method: 'GET' });
      const data = await res.json();
      if (data && data.ok) {
        state.knownSheetItems = data.items || [];
        updateConnectionBadge(true);
        showNotice(`החיבור תקין! הגיליון "${data.spreadsheetName}" זמין (${state.knownSheetItems.length} פריטים).`, 'success');
      } else {
        throw new Error((data && data.error) || 'תגובה לא צפויה מהשרת');
      }
    } catch (err) {
      showNotice('הבדיקה נכשלה: ודא שפרסת את ה-Web App עם גישה ל-Anyone. פרטים: ' + err.message, 'error');
    } finally {
      els.testConnectionBtn.disabled = false;
      els.testConnectionBtn.textContent = 'בדוק חיבור';
    }
  });

  els.copyScriptBtn.addEventListener('click', async () => {
    try {
      await navigator.clipboard.writeText(APPS_SCRIPT_CODE);
      els.copyScriptBtn.textContent = 'הועתק!';
      setTimeout(() => { els.copyScriptBtn.textContent = 'העתק קוד'; }, 1800);
    } catch {
      const range = document.createRange();
      range.selectNodeContents(els.scriptCodePreview);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
      document.execCommand('copy');
      sel.removeAllRanges();
      els.copyScriptBtn.textContent = 'הועתק!';
      setTimeout(() => { els.copyScriptBtn.textContent = 'העתק קוד'; }, 1800);
    }
  });
}

function setupUploadZone(dropzone, fileInput, cameraInput, kind) {
  const handleFile = (file) => {
    if (!file) return;
    if (kind === 'inventory') state.inventoryFile = file;
    else state.salesFile = file;
    renderFilePreview(kind, file);
  };

  fileInput.addEventListener('change', (e) => handleFile(e.target.files[0]));
  cameraInput.addEventListener('change', (e) => handleFile(e.target.files[0]));

  ['dragenter', 'dragover'].forEach(evt => {
    dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      dropzone.classList.add('dragover');
    });
  });
  ['dragleave', 'drop'].forEach(evt => {
    dropzone.addEventListener(evt, (e) => {
      e.preventDefault();
      dropzone.classList.remove('dragover');
    });
  });
  dropzone.addEventListener('drop', (e) => {
    const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    if (file) handleFile(file);
  });
}

function renderFilePreview(kind, file) {
  const container = kind === 'inventory' ? els.inventoryPreview : els.salesPreview;
  if (!file) {
    container.classList.add('hidden');
    container.innerHTML = '';
    return;
  }

  const isImg = file.type.startsWith('image/');
  const ext = (file.name.split('.').pop() || 'FILE').toUpperCase().slice(0, 4);
  const sizeKb = file.size < 1024 * 1024
    ? `${Math.max(1, Math.round(file.size / 1024))} KB`
    : `${(file.size / (1024 * 1024)).toFixed(1)} MB`;

  container.classList.remove('hidden');
  container.innerHTML = `
    ${isImg ? `<img alt="תצוגה מקדימה" />` : `<div class="file-preview-icon">${escapeHtml(ext)}</div>`}
    <div class="file-meta">
      <div class="name">${escapeHtml(file.name)}</div>
      <div class="size">${isImg ? 'תמונה לפענוח AI' : 'קובץ טבלה'} • ${sizeKb}</div>
    </div>
    <button type="button" class="btn-danger-ghost" aria-label="הסר קובץ">הסר</button>
  `;

  if (isImg) {
    const imgEl = container.querySelector('img');
    const url = URL.createObjectURL(file);
    imgEl.src = url;
    imgEl.onload = () => URL.revokeObjectURL(url);
  }

  container.querySelector('button').addEventListener('click', () => {
    if (kind === 'inventory') {
      state.inventoryFile = null;
      els.inventoryFileInput.value = '';
      els.inventoryCameraInput.value = '';
    } else {
      state.salesFile = null;
      els.salesFileInput.value = '';
      els.salesCameraInput.value = '';
    }
    renderFilePreview(kind, null);
  });
}

function updateConnectionBadge(forceConnected) {
  const url = localStorage.getItem(STORAGE_KEYS.scriptUrl) || '';
  if (url || forceConnected) {
    els.connectionStatus.classList.add('connected');
    els.connectionStatusText.textContent = 'מוכן לסנכרון';
  } else {
    els.connectionStatus.classList.remove('connected');
    els.connectionStatusText.textContent = 'ממתין לחיבור';
  }
}

async function fetchFromSheet() {
  const url = getScriptUrl();
  if (!url) {
    showNotice('כדי לטעון נתונים מהגיליון, הגדר את כתובת ה-Apps Script תחת "הגדרות וחיבור".', 'warning');
    els.settingsModal.classList.add('open');
    return;
  }

  els.fetchSheetBtn.disabled = true;
  els.fetchSheetBtn.textContent = 'טוען...';
  try {
    const res = await fetch(url, { method: 'GET' });
    const data = await res.json();
    if (!data || !data.ok) throw new Error((data && data.error) || 'שגיאה בקריאת הגיליון');
    state.knownSheetItems = data.items || [];
    state.items = state.knownSheetItems.map(item => ({
      sku: item.sku || '',
      name: item.name || '',
      opening: item.opening ?? '',
      sales: item.sales ?? '',
      counted: item.counted ?? ''
    }));
    renderTable();
    showNotice(`נטענו ${state.items.length} פריטים ישירות מגיליון Google Sheets.`, 'success');
  } catch (err) {
    showNotice('שגיאה בטעינת הגיליון: ' + err.message, 'error');
  } finally {
    els.fetchSheetBtn.disabled = false;
    els.fetchSheetBtn.textContent = 'טען מהגיליון';
  }
}

async function analyzeUploads() {
  if (!state.inventoryFile && !state.salesFile) {
    showNotice('בחר לפחות קובץ ספירת מלאי או תמונת מכירות לפני הניתוח.', 'warning');
    return;
  }

  const hasImage =
    (state.inventoryFile && state.inventoryFile.type.startsWith('image/')) ||
    (state.salesFile && state.salesFile.type.startsWith('image/'));

  const geminiKey = localStorage.getItem(STORAGE_KEYS.geminiKey) || '';
  if (hasImage && !geminiKey) {
    showNotice('לפענוח תמונות באמצעות AI יש להזין מפתח Gemini API בהגדרות. (קבצי Excel ו-CSV עובדים גם בלי מפתח!)', 'warning');
    els.settingsModal.classList.add('open');
    return;
  }

  setLoading(els.analyzeBtn, els.analyzeBtnSpinner, els.analyzeBtnLabel, true, 'מנתח...');
  try {
    // במידה ויש חיבור, נמשוך שמות פריטים קיימים לשיפור הדיוק של הזיהוי
    const scriptUrl = getScriptUrl();
    if (scriptUrl && state.knownSheetItems.length === 0) {
      try {
        const res = await fetch(scriptUrl, { method: 'GET' });
        const data = await res.json();
        if (data && data.ok && Array.isArray(data.items)) {
          state.knownSheetItems = data.items;
        }
      } catch {
        // ממשיכים גם אם משיכת הקיימים נכשלה
      }
    }

    const mergedMap = new Map();

    // שומרים מלאי פתיחה ידוע מהגיליון כבסיס
    state.items.forEach(item => {
      const key = makeItemKey(item.sku, item.name);
      if (key) mergedMap.set(key, { ...item });
    });

    const upsertRow = (incoming, kind) => {
      const sku = String(incoming.sku || '').trim();
      const name = String(incoming.name || '').trim();
      if (!sku && !name) return;

      // התאמה חכמה מול פריט קיים בטבלה או בגיליון
      let matchKey = findMatchingKey(mergedMap, sku, name);
      if (!matchKey) {
        const known = findKnownSheetItem(sku, name);
        const finalSku = sku || (known ? known.sku : '');
        const finalName = name || (known ? known.name : '');
        matchKey = makeItemKey(finalSku, finalName);
        mergedMap.set(matchKey, {
          sku: finalSku,
          name: finalName,
          opening: known && known.opening !== null ? known.opening : (incoming.opening ?? ''),
          sales: '',
          counted: ''
        });
      }

      const row = mergedMap.get(matchKey);
      if (incoming.opening !== undefined && incoming.opening !== null && incoming.opening !== '') {
        row.opening = toNumber(incoming.opening);
      }
      if (kind === 'inventory') {
        if (incoming.counted !== undefined && incoming.counted !== null && incoming.counted !== '') {
          row.counted = toNumber(incoming.counted);
        }
        if (incoming.sales !== undefined && incoming.sales !== null && incoming.sales !== '') {
          row.sales = toNumber(incoming.sales);
        }
      } else if (kind === 'sales') {
        if (incoming.sales !== undefined && incoming.sales !== null && incoming.sales !== '') {
          row.sales = toNumber(incoming.sales);
        }
      }
    };

    let extractedCount = 0;

    if (state.inventoryFile) {
      const rows = state.inventoryFile.type.startsWith('image/')
        ? await parseImageWithGemini(state.inventoryFile, 'inventory', geminiKey)
        : await parseSpreadsheetFile(state.inventoryFile, 'inventory');
      rows.forEach(r => upsertRow(r, 'inventory'));
      extractedCount += rows.length;
    }

    if (state.salesFile) {
      const rows = state.salesFile.type.startsWith('image/')
        ? await parseImageWithGemini(state.salesFile, 'sales', geminiKey)
        : await parseSpreadsheetFile(state.salesFile, 'sales');
      rows.forEach(r => upsertRow(r, 'sales'));
      extractedCount += rows.length;
    }

    state.items = Array.from(mergedMap.values());
    renderTable();

    if (extractedCount === 0) {
      showNotice('לא זוהו שורות פריטים בקבצים שהועלו. בדוק שהתמונה ברורה או שכותרות הקובץ תקינות.', 'warning');
    } else {
      showNotice(`הניתוח הושלם! זוהו ${extractedCount} רשומות ואוחדו ל-${state.items.length} פריטים בטבלה. בדוק לפני העדכון לגיליון.`, 'success');
    }
  } catch (err) {
    showNotice('שגיאה בניתוח הקבצים: ' + err.message, 'error');
  } finally {
    setLoading(els.analyzeBtn, els.analyzeBtnSpinner, els.analyzeBtnLabel, false, 'נתח קבצים ותמונות');
  }
}

async function parseSpreadsheetFile(file, kind) {
  const buf = await file.arrayBuffer();
  const workbook = XLSX.read(buf, { type: 'array' });
  const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
  const jsonRows = XLSX.utils.sheet_to_json(firstSheet, { defval: '' });

  return jsonRows.map(obj => {
    const sku = pickColumn(obj, ['מק"ט', 'מקט', 'קוד', 'קוד פריט', 'sku', 'code', 'id', 'barcode', 'ברקוד']);
    const name = pickColumn(obj, ['שם פריט', 'פריט', 'מוצר', 'שם מוצר', 'תיאור', 'name', 'item', 'product', 'description']);
    const opening = pickColumn(obj, ['מלאי פתיחה', 'פתיחה', 'opening', 'start', 'initial']);
    const salesRaw = pickColumn(obj, ['מכירות', 'נמכר', 'כמות שנמכרה', 'מכירה', 'sales', 'sold', 'qty sold']);
    const countedRaw = pickColumn(obj, ['ספירה נוכחית', 'ספירה', 'מלאי נוכחי', 'כמות', 'כמות בפועל', 'מלאי בפועל', 'counted', 'count', 'qty', 'quantity', 'stock']);

    if (kind === 'sales') {
      return {
        sku: String(sku || '').trim(),
        name: String(name || '').trim(),
        sales: salesRaw !== '' ? toNumber(salesRaw) : (countedRaw !== '' ? toNumber(countedRaw) : '')
      };
    }

    return {
      sku: String(sku || '').trim(),
      name: String(name || '').trim(),
      opening: opening !== '' ? toNumber(opening) : '',
      sales: salesRaw !== '' ? toNumber(salesRaw) : '',
      counted: countedRaw !== '' ? toNumber(countedRaw) : ''
    };
  }).filter(r => r.sku || r.name);
}

async function parseImageWithGemini(file, kind, apiKey) {
  const model = localStorage.getItem(STORAGE_KEYS.geminiModel) || 'gemini-2.5-flash';
  const base64Data = await fileToBase64(file);
  const catalogHint = state.knownSheetItems.length > 0
    ? `\nExisting catalog items in the restaurant sheet (match names/SKUs to these when appropriate):\n` +
      state.knownSheetItems.slice(0, 120).map(i => `- ${i.sku}: ${i.name}`).join('\n')
    : '';

  const prompt = kind === 'inventory'
    ? `You are an expert OCR assistant for a restaurant/café inventory system in Israel (Hebrew and English).
Extract all inventory count rows visible in this image (printed or handwritten).
Return ONLY a JSON object with key "items", which is an array of objects with fields:
- "sku": string (empty string if not shown)
- "name": string (item name as written or matched to existing catalog)
- "counted": number (actual counted quantity)
- "opening": number or null (only if explicitly shown)
Ignore totals, headers, dates, or signature rows.${catalogHint}`
    : `You are an expert OCR assistant for a restaurant/café POS sales report / Z-report in Israel (Hebrew and English).
Extract all sold items and their quantities sold from this image.
Return ONLY a JSON object with key "items", which is an array of objects with fields:
- "sku": string (empty string if not shown)
- "name": string (item name as written or matched to existing catalog)
- "sales": number (quantity sold; do NOT put monetary totals/prices here)
Ignore monetary subtotals, tax, totals, dates, or payment lines.${catalogHint}`;

  const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(apiKey)}`;
  const res = await fetch(endpoint, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      contents: [{
        parts: [
          { text: prompt },
          { inlineData: { mimeType: file.type || 'image/jpeg', data: base64Data } }
        ]
      }],
      generationConfig: {
        temperature: 0.1,
        responseMimeType: 'application/json'
      }
    })
  });

  if (!res.ok) {
    const errText = await res.text();
    throw new Error(`שגיאת Gemini API (${res.status}): ${errText.slice(0, 180)}`);
  }

  const data = await res.json();
  const text = data?.candidates?.[0]?.content?.parts?.[0]?.text || '{}';
  const parsed = JSON.parse(text);
  return Array.isArray(parsed.items) ? parsed.items : (Array.isArray(parsed) ? parsed : []);
}

async function syncToSheet() {
  if (state.items.length === 0) {
    showNotice('אין פריטים לשליחה. העלה קובץ, טען דוגמה או הוסף שורות.', 'warning');
    return;
  }

  const url = getScriptUrl();
  if (!url) {
    showNotice('כדי לעדכן את Google Sheets, הגדר קודם את כתובת ה-Apps Script בחלון "הגדרות וחיבור".', 'warning');
    els.settingsModal.classList.add('open');
    return;
  }

  const payload = {
    mode: 'both',
    source: buildSourceLabel(),
    date: els.updateDate.value,
    salesAction: els.salesAction.value,
    notes: els.updateNotes.value.trim(),
    items: state.items
      .filter(i => i.sku || i.name)
      .map(i => ({
        sku: String(i.sku || '').trim(),
        name: String(i.name || '').trim(),
        opening: i.opening === '' ? null : Number(i.opening),
        sales: i.sales === '' ? null : Number(i.sales),
        counted: i.counted === '' ? null : Number(i.counted)
      }))
  };

  setLoading(els.syncSheetBtn, els.syncBtnSpinner, els.syncBtnLabel, true, 'מעדכן...');
  try {
    // שליחה כ-text/plain מונעת בעיות CORS preflight ב-Google Apps Script
    const res = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload)
    });
    const data = await res.json();
    if (!data || !data.ok) {
      throw new Error((data && data.error) || 'שגיאה בעדכון הגיליון');
    }
    showNotice(`הגיליון עודכן בהצלחה! עודכנו ${data.updated} פריטים, נוספו ${data.added} פריטים חדשים (${data.logged} רשומות תועדו בהיסטוריה).`, 'success');
  } catch (err) {
    showNotice('שגיאה בסנכרון מול Google Sheets: ' + err.message, 'error');
  } finally {
    setLoading(els.syncSheetBtn, els.syncBtnSpinner, els.syncBtnLabel, false, 'עדכן ב-Google Sheets');
  }
}

function renderTable() {
  const tbody = els.itemsTableBody;
  tbody.innerHTML = '';

  const filtered = state.items
    .map((item, idx) => ({ item, idx }))
    .filter(({ item }) => {
      if (!state.filter) return true;
      return String(item.name || '').toLowerCase().includes(state.filter) ||
             String(item.sku || '').toLowerCase().includes(state.filter);
    });

  let okCount = 0, shortCount = 0, overCount = 0;
  state.items.forEach(item => {
    const calc = computeRow(item);
    if (calc.statusKey === 'ok') okCount++;
    else if (calc.statusKey === 'short') shortCount++;
    else if (calc.statusKey === 'over') overCount++;
  });

  els.kpiTotal.textContent = state.items.length;
  els.kpiOk.textContent = okCount;
  els.kpiShort.textContent = shortCount;
  els.kpiOver.textContent = overCount;

  if (state.items.length === 0) {
    els.emptyState.classList.remove('hidden');
    els.footerSummary.textContent = 'ניתן לערוך כל תא בטבלה לפני השליחה לגיליון.';
    return;
  }

  els.emptyState.classList.add('hidden');
  els.footerSummary.textContent = `מציג ${filtered.length} מתוך ${state.items.length} פריטים • התאריכים והנוסחאות מתעדכנים אוטומטית בגיליון.`;

  filtered.forEach(({ item, idx }) => {
    const calc = computeRow(item);
    const tr = document.createElement('tr');
    tr.dataset.idx = idx;

    const gapClass = calc.gap === null ? '' : (calc.gap < 0 ? 'neg' : (calc.gap > 0 ? 'pos' : 'zero'));
    const gapText = calc.gap === null ? '—' : (calc.gap > 0 ? `+${calc.gap}` : String(calc.gap));

    tr.innerHTML = `
      <td><input class="cell-input sku" data-field="sku" value="${escapeAttr(item.sku)}" placeholder="SKU" /></td>
      <td><input class="cell-input" data-field="name" value="${escapeAttr(item.name)}" placeholder="שם הפריט" /></td>
      <td class="center"><input class="cell-input num" type="number" step="any" data-field="opening" value="${escapeAttr(item.opening)}" placeholder="0" /></td>
      <td class="center"><input class="cell-input num" type="number" step="any" data-field="sales" value="${escapeAttr(item.sales)}" placeholder="0" /></td>
      <td class="center"><span class="calc-val" data-role="expected">${calc.expected === null ? '—' : calc.expected}</span></td>
      <td class="center"><input class="cell-input num" type="number" step="any" data-field="counted" value="${escapeAttr(item.counted)}" placeholder="—" /></td>
      <td class="center"><span class="calc-val ${gapClass}" data-role="gap">${gapText}</span></td>
      <td class="center"><span class="badge ${calc.badgeClass}" data-role="status">${calc.statusText}</span></td>
      <td class="center"><button type="button" class="btn-danger-ghost" data-action="delete" title="מחק שורה">מחק</button></td>
    `;

    tr.querySelectorAll('input').forEach(input => {
      input.addEventListener('input', (e) => {
        const field = e.target.dataset.field;
        state.items[idx][field] = e.target.value;
        updateRowComputed(tr, state.items[idx]);
        updateKpis();
      });
    });

    tr.querySelector('[data-action="delete"]').addEventListener('click', () => {
      state.items.splice(idx, 1);
      renderTable();
    });

    tbody.appendChild(tr);
  });
}

function updateRowComputed(tr, item) {
  const calc = computeRow(item);
  tr.querySelector('[data-role="expected"]').textContent = calc.expected === null ? '—' : calc.expected;
  const gapEl = tr.querySelector('[data-role="gap"]');
  gapEl.textContent = calc.gap === null ? '—' : (calc.gap > 0 ? `+${calc.gap}` : String(calc.gap));
  gapEl.className = 'calc-val ' + (calc.gap === null ? '' : (calc.gap < 0 ? 'neg' : (calc.gap > 0 ? 'pos' : 'zero')));
  const statusEl = tr.querySelector('[data-role="status"]');
  statusEl.textContent = calc.statusText;
  statusEl.className = `badge ${calc.badgeClass}`;
}

function updateKpis() {
  let okCount = 0, shortCount = 0, overCount = 0;
  state.items.forEach(item => {
    const calc = computeRow(item);
    if (calc.statusKey === 'ok') okCount++;
    else if (calc.statusKey === 'short') shortCount++;
    else if (calc.statusKey === 'over') overCount++;
  });
  els.kpiTotal.textContent = state.items.length;
  els.kpiOk.textContent = okCount;
  els.kpiShort.textContent = shortCount;
  els.kpiOver.textContent = overCount;
}

function computeRow(item) {
  const hasOpening = item.opening !== '' && item.opening !== null && item.opening !== undefined;
  const hasSales = item.sales !== '' && item.sales !== null && item.sales !== undefined;
  const hasCounted = item.counted !== '' && item.counted !== null && item.counted !== undefined;

  const opening = hasOpening ? Number(item.opening) : 0;
  const sales = hasSales ? Number(item.sales) : 0;
  const counted = hasCounted ? Number(item.counted) : null;

  const expected = (hasOpening || hasSales) ? round2(opening - sales) : null;
  const gap = (expected !== null && counted !== null && !isNaN(counted)) ? round2(counted - expected) : null;

  if (gap === null) {
    return { expected, gap: null, statusKey: 'wait', statusText: 'ממתין לספירה', badgeClass: 'badge-wait' };
  }
  if (gap === 0) {
    return { expected, gap, statusKey: 'ok', statusText: 'תקין', badgeClass: 'badge-ok' };
  }
  if (gap < 0) {
    return { expected, gap, statusKey: 'short', statusText: 'חוסר', badgeClass: 'badge-short' };
  }
  return { expected, gap, statusKey: 'over', statusText: 'עודף', badgeClass: 'badge-over' };
}

function exportCsv() {
  if (state.items.length === 0) {
    showNotice('אין נתונים לייצוא.', 'warning');
    return;
  }
  const headers = ['מק"ט', 'שם פריט', 'מלאי פתיחה', 'מכירות', 'מלאי צפוי', 'ספירה נוכחית', 'פער / חוסר', 'סטטוס', 'תאריך עדכון'];
  const rows = state.items.map(item => {
    const calc = computeRow(item);
    return [
      item.sku || '',
      item.name || '',
      item.opening ?? '',
      item.sales ?? '',
      calc.expected ?? '',
      item.counted ?? '',
      calc.gap ?? '',
      calc.statusText,
      els.updateDate.value
    ].map(csvEscape).join(',');
  });
  const csv = '\uFEFF' + [headers.map(csvEscape).join(','), ...rows].join('\r\n');
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = `inventory-sync-${els.updateDate.value || 'export'}.csv`;
  link.click();
  URL.revokeObjectURL(link.href);
}

// Helpers
function getScriptUrl() {
  return (localStorage.getItem(STORAGE_KEYS.scriptUrl) || '').trim();
}

function buildSourceLabel() {
  const parts = [];
  if (state.inventoryFile) parts.push(state.inventoryFile.type.startsWith('image/') ? 'תמונת מלאי' : 'קובץ מלאי');
  if (state.salesFile) parts.push(state.salesFile.type.startsWith('image/') ? 'תמונת מכירות' : 'קובץ מכירות');
  return parts.length ? parts.join(' + ') : 'עריכה ידנית';
}

function pickColumn(obj, candidates) {
  const keys = Object.keys(obj);
  for (const c of candidates) {
    const normC = c.toLowerCase().replace(/["'״׳\s]/g, '');
    const found = keys.find(k => k.toLowerCase().replace(/["'״׳\s]/g, '') === normC);
    if (found && obj[found] !== '') return obj[found];
  }
  for (const c of candidates) {
    const normC = c.toLowerCase().replace(/["'״׳\s]/g, '');
    const found = keys.find(k => k.toLowerCase().replace(/["'״׳\s]/g, '').includes(normC));
    if (found && obj[found] !== '') return obj[found];
  }
  return '';
}

function makeItemKey(sku, name) {
  const s = String(sku || '').trim().toLowerCase();
  const n = String(name || '').trim().toLowerCase().replace(/\s+/g, ' ');
  return s ? `sku:${s}` : (n ? `name:${n}` : '');
}

function findMatchingKey(map, sku, name) {
  const s = String(sku || '').trim().toLowerCase();
  const n = String(name || '').trim().toLowerCase().replace(/\s+/g, ' ');
  for (const [k, v] of map.entries()) {
    if (s && String(v.sku || '').trim().toLowerCase() === s) return k;
    if (n && String(v.name || '').trim().toLowerCase().replace(/\s+/g, ' ') === n) return k;
  }
  return null;
}

function findKnownSheetItem(sku, name) {
  const s = String(sku || '').trim().toLowerCase();
  const n = String(name || '').trim().toLowerCase().replace(/\s+/g, ' ');
  return state.knownSheetItems.find(item =>
    (s && String(item.sku || '').trim().toLowerCase() === s) ||
    (n && String(item.name || '').trim().toLowerCase().replace(/\s+/g, ' ') === n)
  ) || null;
}

function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const result = String(reader.result || '');
      const idx = result.indexOf(',');
      resolve(idx >= 0 ? result.slice(idx + 1) : result);
    };
    reader.onerror = () => reject(new Error('שגיאה בקריאת התמונה'));
    reader.readAsDataURL(file);
  });
}

function toNumber(val) {
  const cleaned = String(val).replace(/[^\d.-]/g, '');
  const n = Number(cleaned);
  return isNaN(n) ? '' : round2(n);
}

function round2(n) {
  return Math.round(n * 100) / 100;
}

function setLoading(btn, spinner, labelEl, isLoading, text) {
  btn.disabled = isLoading;
  spinner.classList.toggle('hidden', !isLoading);
  labelEl.textContent = text;
}

function showNotice(message, type = 'info') {
  els.noticeText.textContent = message;
  els.noticeBanner.className = `notice show ${type}`;
}

function hideNotice() {
  els.noticeBanner.className = 'notice';
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function escapeAttr(str) {
  return escapeHtml(str).replace(/'/g, '&#39;');
}

function csvEscape(val) {
  const s = String(val ?? '');
  if (s.includes(',') || s.includes('"') || s.includes('\n')) {
    return `"${s.replace(/"/g, '""')}"`;
  }
  return s;
}

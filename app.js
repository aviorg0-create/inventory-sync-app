/* מלאי חכם — עגלת קפה אסיף (סנכרון מול Google Sheets במבנה השבועי) */

const STORAGE_KEYS = {
  scriptUrl: 'inv_sync_script_url',
  geminiKey: 'inv_sync_gemini_key',
  geminiModel: 'inv_sync_gemini_model',
  mappings: 'inv_sync_myshop_mappings'
};

// רק מודלים שקיימים ב-Gemini API (v1beta) ותומכים בפענוח תמונות.
// gemini-3.8-pro אינו קיים ב-API ולכן הוסר מהרשימה.
const GEMINI_MODELS = ['gemini-3.8-flash', 'gemini-4-carbon'];
const DEFAULT_GEMINI_MODEL = GEMINI_MODELS[0];
// שרשרת גיבוי פנימית לעומס זמני (503/429) — מודלים תקפים נוספים
// שמנסים אוטומטית אם המודל הנבחר עמוס, בלי להציג אותם בהגדרות.
const GEMINI_FALLBACK_MODELS = [
  'gemini-3.8-flash',
  'gemini-3.6-flash',
  'gemini-3.5-flash-lite',
  'gemini-4-carbon',
  'gemini-4-neon'
];

function normalizeGeminiModel(model) {
  return GEMINI_MODELS.includes(model) ? model : DEFAULT_GEMINI_MODEL;
}

const SHEET_URL = 'https://docs.google.com/spreadsheets/d/1PTKcJAHeoRtK_3u4K38eKwVU2gh3dEhiijxA2jfKiy8/edit';

const APPS_SCRIPT_CODE = `/**
 * Google Apps Script - סנכרון מלאי ומכירות לגיליון עגלת קפה אסיף
 * ----------------------------------------------------------------
 * מבנה הגיליון (מלאי ומכירות):
 * - שורה 1: כותרת שבוע ממוזגת (7 עמודות לכל שבוע)
 * - שורה 2: סיכום מספר פריטים פעילים
 * - שורה 4: כותרות עמודות:
 *   עמודה A: מחלקה | עמודה B: פריט | עמודה C: ספק
 *   ומעמודה D ואילך בלוקים שבועיים של 7 עמודות:
 *   1. מלאי פתיחה <תאריך>  (נוסחה מהשבוע הקודם: סגירה + הזמנה)
 *   2. לא במלאי סגירה      (נוסחה: פתיחה - סגירה)
 *   3. מלאי סגירה          (ספירה)
 *   4. נמכר MY SHOP        (מכירות קופה)
 *   5. פחת                 (נוסחה: לא במלאי סגירה - נמכר MY SHOP)
 *   6. הזמנה               (הזמנה לתקופה הבאה)
 *   7. הערות
 *
 * הוראות התקנה:
 * 1. פתח את הגיליון -> Extensions (תוספים) -> Apps Script
 * 2. מחק את הקוד הקיים והדבק את כל הקוד הזה
 * 3. לחץ Deploy (פריסה) -> New deployment -> Web app
 * 4. Execute as: Me | Who has access: Anyone
 * 5. העתק את כתובת ה-Web App URL והדבק בהגדרות האפליקציה
 */

const SHEET_MAIN = 'מלאי ומכירות';
const SHEET_LOG = 'היסטוריית עדכונים';
const HEADER_ROW = 4;
const DATA_START_ROW = 6;
const WEEK_WIDTH = 7;

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_MAIN);
    if (!sheet) {
      return jsonResponse({ ok: false, error: 'לא נמצאה לשונית בשם ' + SHEET_MAIN });
    }

    const lastCol = Math.max(sheet.getLastColumn(), 10);
    const lastRow = sheet.getLastRow();
    const headers = sheet.getRange(HEADER_ROW, 1, 1, lastCol).getValues()[0];
    const weeks = findWeekBlocks(headers);

    if (weeks.length === 0) {
      return jsonResponse({ ok: false, error: 'לא נמצאו בלוקים שבועיים בשורה 4 (מלאי פתיחה)' });
    }

    // בחירת השבוע המבוקש או השבוע האחרון בגיליון
    const requestedWeekCol = e && e.parameter && e.parameter.weekCol ? Number(e.parameter.weekCol) : null;
    const activeWeek = (requestedWeekCol && weeks.find(function (w) { return w.startCol === requestedWeekCol; })) || weeks[weeks.length - 1];

    const items = [];
    if (lastRow >= DATA_START_ROW) {
      const fixedVals = sheet.getRange(DATA_START_ROW, 1, lastRow - DATA_START_ROW + 1, 3).getValues();
      const weekVals = sheet.getRange(DATA_START_ROW, activeWeek.startCol, lastRow - DATA_START_ROW + 1, WEEK_WIDTH).getValues();

      for (let i = 0; i < fixedVals.length; i++) {
        const dept = String(fixedVals[i][0] || '').trim();
        const name = String(fixedVals[i][1] || '').trim();
        const supplier = String(fixedVals[i][2] || '').trim();
        if (!name) continue;

        const wRow = weekVals[i];
        items.push({
          row: DATA_START_ROW + i,
          department: dept,
          name: name,
          supplier: supplier,
          opening: toNumberOrNull(wRow[0]),
          used: toNumberOrNull(wRow[1]),
          counted: toNumberOrNull(wRow[2]),
          sales: toNumberOrNull(wRow[3]),
          waste: toNumberOrNull(wRow[4]),
          order: toNumberOrNull(wRow[5]),
          notes: String(wRow[6] || '').trim()
        });
      }
    }

    return jsonResponse({
      ok: true,
      spreadsheetName: ss.getName(),
      updatedAt: new Date().toISOString(),
      activeWeek: activeWeek,
      weeks: weeks,
      items: items
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);

    const items = Array.isArray(payload.items) ? payload.items : [];
    const mode = payload.mode || 'both'; // 'inventory' | 'sales' | 'both'
    const source = payload.source || 'אפליקציית ווב';
    const updateDate = payload.date || formatDate(new Date());
    const notes = payload.notes || '';
    const salesAction = payload.salesAction || 'replace'; // 'replace' | 'add'
    const createNewWeek = Boolean(payload.createNewWeek);

    if (items.length === 0) {
      return jsonResponse({ ok: false, error: 'לא התקבלו פריטים לעדכון' });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_MAIN);
    const logSheet = ss.getSheetByName(SHEET_LOG);

    if (!sheet) {
      return jsonResponse({ ok: false, error: 'לא נמצאה לשונית בשם ' + SHEET_MAIN });
    }

    const lastCol = Math.max(sheet.getLastColumn(), 10);
    const headers = sheet.getRange(HEADER_ROW, 1, 1, lastCol).getValues()[0];
    let weeks = findWeekBlocks(headers);

    let targetWeek;
    let prevWeek = null;
    if (createNewWeek || weeks.length === 0) {
      prevWeek = weeks.length > 0 ? weeks[weeks.length - 1] : null;
      targetWeek = appendNewWeekBlock(sheet, prevWeek, updateDate);
    } else if (payload.weekCol) {
      const idx = weeks.findIndex(function (w) { return w.startCol === Number(payload.weekCol); });
      if (idx >= 0) {
        targetWeek = weeks[idx];
        prevWeek = idx > 0 ? weeks[idx - 1] : null;
      } else {
        targetWeek = weeks[weeks.length - 1];
        prevWeek = weeks.length > 1 ? weeks[weeks.length - 2] : null;
      }
    } else {
      targetWeek = weeks[weeks.length - 1];
      prevWeek = weeks.length > 1 ? weeks[weeks.length - 2] : null;
    }

    const cOpen = targetWeek.startCol;
    const cClose = targetWeek.startCol + 2;
    const cSales = targetWeek.startCol + 3;
    const cOrder = targetWeek.startCol + 5;
    const cNotes = targetWeek.startCol + 6;

    const lastRow = sheet.getLastRow();
    const existingData = lastRow >= DATA_START_ROW
      ? sheet.getRange(DATA_START_ROW, 1, lastRow - DATA_START_ROW + 1, 3).getValues()
      : [];

    const nameMap = {};
    existingData.forEach(function (row, i) {
      const name = normalizeKey(row[1]);
      if (name) nameMap[name] = DATA_START_ROW + i;
    });

    let updatedCount = 0;
    let addedCount = 0;
    let nextRow = Math.max(lastRow + 1, DATA_START_ROW);
    const timestamp = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd HH:mm');
    const logRows = [];

    items.forEach(function (item) {
      let name = String(item.name || '').trim();
      let dept = String(item.department || '').trim();
      if (name.indexOf(' / ') !== -1) {
        const parts = name.split(' / ');
        if (!dept) dept = parts[0].trim();
        name = parts.slice(1).join(' / ').trim();
      }
      if (!name) return;

      const supplier = String(item.supplier || '').trim();
      const normName = normalizeKey(name);
      let targetRow = nameMap[normName] || null;

      const hasOpening = isProvided(item.opening);
      const hasCounted = isProvided(item.counted);
      const hasSales = isProvided(item.sales);
      const hasOrder = isProvided(item.order);
      const hasNotes = item.notes !== undefined && item.notes !== null && String(item.notes).trim() !== '';

      const openingVal = hasOpening ? Number(item.opening) : null;
      const countedVal = hasCounted ? Number(item.counted) : null;
      const salesVal = hasSales ? Number(item.sales) : null;
      const orderVal = hasOrder ? Number(item.order) : null;

      if (targetRow) {
        if (dept && !sheet.getRange(targetRow, 1).getValue()) {
          sheet.getRange(targetRow, 1).setValue(dept);
        }
        if (supplier && !sheet.getRange(targetRow, 3).getValue()) {
          sheet.getRange(targetRow, 3).setValue(supplier);
        }
        if (hasOpening && !isNaN(openingVal)) {
          // כותב מלאי פתיחה ידני רק אם אין נוסחה בתא
          const openCell = sheet.getRange(targetRow, cOpen);
          if (!openCell.getFormula()) {
            openCell.setValue(openingVal);
          }
        }
        if ((mode === 'inventory' || mode === 'both') && hasCounted && !isNaN(countedVal)) {
          sheet.getRange(targetRow, cClose).setValue(countedVal);
        }
        if ((mode === 'sales' || mode === 'both') && hasSales && !isNaN(salesVal)) {
          const salesCell = sheet.getRange(targetRow, cSales);
          if (salesAction === 'add') {
            salesCell.setValue((Number(salesCell.getValue()) || 0) + salesVal);
          } else {
            salesCell.setValue(salesVal);
          }
        }
        if (hasOrder && !isNaN(orderVal)) {
          sheet.getRange(targetRow, cOrder).setValue(orderVal);
        }
        if (hasNotes) {
          sheet.getRange(targetRow, cNotes).setValue(String(item.notes).trim());
        }
        ensureWeekRowFormulas(sheet, targetRow, targetWeek.startCol, prevWeek ? prevWeek.startCol : null);
        updatedCount++;
      } else {
        targetRow = nextRow++;
        sheet.getRange(targetRow, 1).setValue(dept);
        sheet.getRange(targetRow, 2).setValue(name);
        sheet.getRange(targetRow, 3).setValue(supplier);
        if (hasOpening && !isNaN(openingVal)) {
          sheet.getRange(targetRow, cOpen).setValue(openingVal);
        }
        if ((mode === 'inventory' || mode === 'both') && hasCounted && !isNaN(countedVal)) {
          sheet.getRange(targetRow, cClose).setValue(countedVal);
        }
        if ((mode === 'sales' || mode === 'both') && hasSales && !isNaN(salesVal)) {
          sheet.getRange(targetRow, cSales).setValue(salesVal);
        }
        if (hasOrder && !isNaN(orderVal)) {
          sheet.getRange(targetRow, cOrder).setValue(orderVal);
        }
        if (hasNotes) {
          sheet.getRange(targetRow, cNotes).setValue(String(item.notes).trim());
        }
        ensureWeekRowFormulas(sheet, targetRow, targetWeek.startCol, prevWeek ? prevWeek.startCol : null);
        nameMap[normName] = targetRow;
        addedCount++;
      }

      if (logSheet) {
        if ((mode === 'inventory' || mode === 'both') && hasCounted && !isNaN(countedVal)) {
          logRows.push([timestamp, 'מלאי סגירה', dept || '-', name, countedVal, source, notes || targetWeek.label]);
        }
        if ((mode === 'sales' || mode === 'both') && hasSales && !isNaN(salesVal)) {
          logRows.push([timestamp, 'נמכר MY SHOP', dept || '-', name, salesVal, source, notes || targetWeek.label]);
        }
        if (hasOrder && !isNaN(orderVal)) {
          logRows.push([timestamp, 'הזמנה', dept || '-', name, orderVal, source, notes || targetWeek.label]);
        }
      }
    });

    if (logSheet && logRows.length > 0) {
      logSheet.getRange(logSheet.getLastRow() + 1, 1, logRows.length, 7).setValues(logRows);
    }

    return jsonResponse({
      ok: true,
      updated: updatedCount,
      added: addedCount,
      logged: logRows.length,
      weekLabel: targetWeek.label,
      weekCol: targetWeek.startCol,
      date: updateDate
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function findWeekBlocks(headers) {
  const weeks = [];
  for (let i = 0; i < headers.length; i++) {
    const h = String(headers[i] || '').trim();
    if (h.indexOf('מלאי פתיחה') !== -1) {
      const label = h.replace('מלאי פתיחה', '').trim() || ('שבוע ' + (weeks.length + 1));
      weeks.push({
        startCol: i + 1, // 1-indexed
        label: label,
        header: h
      });
    }
  }
  return weeks;
}

function appendNewWeekBlock(sheet, prevWeek, dateStr) {
  const startCol = prevWeek ? prevWeek.startCol + WEEK_WIDTH : 4;
  const maxCols = sheet.getMaxColumns();
  if (startCol + WEEK_WIDTH - 1 > maxCols) {
    sheet.insertColumnsAfter(maxCols, startCol + WEEK_WIDTH - 1 - maxCols);
  }

  const label = dateStr ? dateStr.slice(5).split('-').reverse().join('.') : 'חדש';
  const bannerRange = sheet.getRange(1, startCol, 1, WEEK_WIDTH);
  bannerRange.merge();
  bannerRange.setValue('עגלת קפה אסיף | ' + label)
    .setBackground('#0F766E')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  const hdrs = [
    'מלאי פתיחה ' + label,
    'לא במלאי סגירה ' + label,
    'מלאי סגירה ' + label,
    'נמכר ' + label + ' MY SHOP',
    'פחת',
    'הזמנה ' + label,
    'הערות'
  ];
  sheet.getRange(HEADER_ROW, startCol, 1, WEEK_WIDTH).setValues([hdrs])
    .setBackground('#CCFBF1')
    .setFontColor('#0F172A')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true);

  const lastRow = sheet.getLastRow();
  for (let r = DATA_START_ROW; r <= lastRow; r++) {
    const itemName = String(sheet.getRange(r, 2).getValue() || '').trim();
    if (!itemName) continue;
    if (prevWeek) {
      const prevCloseL = colToLetter(prevWeek.startCol + 2);
      const prevOrderL = colToLetter(prevWeek.startCol + 5);
      sheet.getRange(r, startCol).setFormula('=IF(AND(' + prevCloseL + r + '="",' + prevOrderL + r + '=""),"",N(' + prevCloseL + r + ')+N(' + prevOrderL + r + '))');
    }
    ensureWeekRowFormulas(sheet, r, startCol);
  }

  return { startCol: startCol, label: label, header: hdrs[0] };
}

function ensureWeekRowFormulas(sheet, row, startCol, prevStartCol) {
  if (prevStartCol) {
    const openCell = sheet.getRange(row, startCol);
    if (openCell.getValue() === '' && !openCell.getFormula()) {
      const prevCloseL = colToLetter(prevStartCol + 2);
      const prevOrderL = colToLetter(prevStartCol + 5);
      openCell.setFormula('=IF(AND(' + prevCloseL + row + '="",' + prevOrderL + row + '=""),"",N(' + prevCloseL + row + ')+N(' + prevOrderL + row + '))');
    }
  }
  const openL = colToLetter(startCol);
  const usedL = colToLetter(startCol + 1);
  const closeL = colToLetter(startCol + 2);
  const salesL = colToLetter(startCol + 3);
  sheet.getRange(row, startCol + 1).setFormula('=IF(' + closeL + row + '="","",N(' + openL + row + ')-N(' + closeL + row + '))');
  sheet.getRange(row, startCol + 4).setFormula('=IF(OR(' + usedL + row + '="",' + salesL + row + '=""),"",N(' + usedL + row + ')-N(' + salesL + row + '))');
}

function colToLetter(col1) {
  let n = col1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function isProvided(val) {
  return val !== undefined && val !== null && val !== '';
}

function normalizeKey(val) {
  return String(val || '')
    .trim()
    .toLowerCase()
    .replace(/["'״׳\`]/g, '')
    .replace(/\\s+/g, ' ');
}

function toNumberOrNull(val) {
  if (val === '' || val === null || val === undefined) return null;
  const n = Number(val);
  return isNaN(n) ? null : n;
}

function formatDate(d) {
  return Utilities.formatDate(d, 'Asia/Jerusalem', 'yyyy-MM-dd');
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
`;

const DEMO_ITEMS = [
  { department: 'גבינות', name: 'גבינה בולגרית', supplier: 'יעקבס', opening: 4, counted: 2, sales: 2, order: 0, notes: '' },
  { department: 'לחמים', name: "פוקצ'ה שטוחה", supplier: 'מאפה הבלקן', opening: 57, counted: 35, sales: 19, order: 0, notes: '' },
  { department: 'לחמים', name: "פוקצ'ה כריך", supplier: 'מאפה הבלקן', opening: 158, counted: 20, sales: 130, order: 120, notes: '' },
  { department: 'מאפים', name: 'בריוש', supplier: 'ביסקוטי', opening: 29, counted: 0, sales: 31, order: 32, notes: '' },
  { department: 'קפה', name: 'פנגיאה', supplier: 'פרסקו', opening: 19, counted: 15, sales: 4, order: 0, notes: '' },
  { department: 'משקאות קלים', name: 'קוקה קולה', supplier: 'סקול מרקט', opening: 41, counted: 29, sales: 8, order: 24, notes: '' }
];

const DEFAULT_MAPPINGS = [
  // לחמים וכריכים (לפי הנוסחה של עגלת קפה אסיף)
  { from: 'טוסט איטלינו', to: "פוקצ'ה כריך", factor: 1 },
  { from: 'בוקר בקטנה', to: "פוקצ'ה כריך", factor: 1 },
  { from: 'כריך רענן', to: "פוקצ'ה כריך", factor: 1 },
  { from: 'הרענני - כריך גבינה וירק', to: "פוקצ'ה כריך", factor: 1 },
  { from: 'כריך אדמתי', to: "פוקצ'ה כריך", factor: 1 },
  { from: 'אוסטרי בקיבוץ', to: 'פרעצל', factor: 1 },
  { from: 'כריך אוסטרי בקיבוץ', to: 'פרעצל', factor: 1 },
  { from: "פוקצ'ה", to: "פוקצ'ה שטוחה", factor: 1 },
  { from: 'בייגל אבוקדו', to: 'בייגל עגול', factor: 1 },
  // בורקס
  { from: 'בורקס טורקי פיצה', to: 'בורקס טורקי', factor: 1 },
  { from: 'בורקס טורקי תרד גבינה', to: 'בורקס טורקי', factor: 1 },
  // מאפים וקינוחים (כולל מארזים ×2)
  { from: '2 כדורי שוקולד עם סוכריות', to: 'כדורי שוקולד', factor: 2 },
  { from: '2 מקרון צבעוני', to: 'מקרון (ללא גלוטן)', factor: 2 },
  { from: '2 אלפחורס', to: 'אלפחורס', factor: 2 },
  { from: 'מאפה שקדים', to: 'שקדים', factor: 1 },
  { from: 'בריוש שוקולד נגט', to: 'בריוש', factor: 1 },
  { from: "קרואסון פטה מנצ'גו", to: "מאפה פטה מנצ'גו", factor: 1 },
  { from: 'קיש בטטה טבעוני ללא קמח', to: 'קיש בטטה קטן', factor: 1 },
  { from: 'קיש בצל ויין לבן', to: 'קיש בצל קטן', factor: 1 },
  { from: 'קיש פטריות משובח', to: 'קיש פטריות קטן', factor: 1 },
  { from: 'מגולגלת קינדר', to: 'רולדת קינדר', factor: 1 },
  { from: 'פאי תפוחים רשת', to: 'פאי תפוחים', factor: 1 },
  { from: 'גבינה פירורים', to: 'גבינת פירורים', factor: 1 },
  { from: 'עוגת הולי קינדר', to: 'הולי קוקי - נוטלה', factor: 1 },
  { from: 'הולי קוקי פיסטוק - דובאי', to: 'הולי קוקי דובאי', factor: 1 },
  { from: "ג'חנון אמיתי", to: "ג'חנון", factor: 1 },
  // שתייה קרה
  { from: 'תפוח תמח גזר', to: 'תפוחים וגזר', factor: 1 },
  { from: "תפוח תמח ג'ינג'ר", to: "תפוחים וג'ינגר", factor: 1 },
  { from: 'תפוח אננס', to: 'תפוחים ואננס', factor: 1 },
  { from: 'תפוז מנדרינה', to: 'מנדרינה ותפוז', factor: 1 },
  { from: 'מים מינרליים', to: 'מים מינרלים', factor: 1 },
  // חליטות תה (מאוחד)
  { from: 'חליטה אדומה', to: 'חליטת תה', factor: 1 },
  { from: 'חליטת תה ירוק יסמין', to: 'חליטת תה', factor: 1 },
  { from: 'חליטת תה קמומיל', to: 'חליטת תה', factor: 1 },
  { from: 'חליטת תה ירוק', to: 'חליטת תה', factor: 1 },
  { from: 'חליטת תה לואיזה', to: 'חליטת תה', factor: 1 },
  { from: 'חליטת צאי סנאלי', to: 'חליטת תה', factor: 1 },
  { from: "חליטה ג'ינג'ר לימון ודבש", to: 'חליטת תה', factor: 1 }
];

const state = {
  inventoryFiles: [],
  salesFiles: [],
  items: [],
  knownSheetItems: [],
  activeWeekLabel: '',
  filter: '',
  mappings: []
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
    'weekSelect', 'updateDate', 'salesAction', 'updateNotes',
    'loadDemoBtn', 'fetchSheetBtn', 'analyzeBtn', 'analyzeBtnSpinner', 'analyzeBtnLabel',
    'kpiTotal', 'kpiOk', 'kpiShort', 'kpiOver',
    'searchInput', 'addRowBtn', 'clearTableBtn',
    'itemsTableBody', 'emptyState', 'footerSummary',
    'exportCsvBtn', 'syncSheetBtn', 'syncBtnSpinner', 'syncBtnLabel',
    'settingsModal', 'closeSettingsBtn', 'scriptUrlInput', 'geminiKeyInput', 'geminiModelSelect',
    'copyScriptBtn', 'scriptCodePreview', 'testConnectionBtn', 'saveSettingsBtn',
    'openMappingsBtn', 'mappingsModal', 'closeMappingsBtn', 'doneMappingsBtn', 'resetMappingsBtn',
    'mapFromInput', 'mapToInput', 'mapFactorInput', 'addMappingBtn', 'mappingsTableBody',
    'openWhatsappBtn', 'whatsappModal', 'closeWhatsappBtn', 'doneWhatsappBtn', 'whatsappOrdersBody',
    'mobileBottomBar', 'mobileBarCount', 'mobileBarOrders', 'mobileWhatsappBtn', 'mobileSyncBtn'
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
  const savedModel = localStorage.getItem(STORAGE_KEYS.geminiModel) || '';
  const activeModel = normalizeGeminiModel(savedModel);
  if (savedModel !== activeModel) localStorage.setItem(STORAGE_KEYS.geminiModel, activeModel);
  els.geminiModelSelect.value = activeModel;
  state.mappings = loadMappings();
  renderMappingsTable();
}

function bindEvents() {
  setupUploadZone(els.inventoryDropzone, els.inventoryFileInput, els.inventoryCameraInput, 'inventory');
  setupUploadZone(els.salesDropzone, els.salesFileInput, els.salesCameraInput, 'sales');

  els.noticeClose.addEventListener('click', hideNotice);

  els.loadDemoBtn.addEventListener('click', () => {
    state.items = DEMO_ITEMS.map(item => ({ ...item }));
    renderTable();
    showNotice('נטענו 6 פריטי דוגמה מהקובץ שלך (עגלת קפה אסיף). אפשר לערוך כל תא ולשלוח לגיליון.', 'info');
  });

  els.fetchSheetBtn.addEventListener('click', fetchFromSheet);
  els.analyzeBtn.addEventListener('click', analyzeUploads);
  els.addRowBtn.addEventListener('click', () => {
    state.items.push({ department: '', name: '', supplier: '', opening: '', counted: '', sales: '', order: '', notes: '' });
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

  // Mappings Modal
  if (els.openMappingsBtn) {
    els.openMappingsBtn.addEventListener('click', () => {
      renderMappingsTable();
      els.mappingsModal.classList.add('open');
    });
  }
  const closeMappings = () => els.mappingsModal && els.mappingsModal.classList.remove('open');
  if (els.closeMappingsBtn) els.closeMappingsBtn.addEventListener('click', closeMappings);
  if (els.doneMappingsBtn) els.doneMappingsBtn.addEventListener('click', closeMappings);
  if (els.mappingsModal) {
    els.mappingsModal.addEventListener('click', (e) => {
      if (e.target === els.mappingsModal) closeMappings();
    });
  }
  if (els.addMappingBtn) {
    els.addMappingBtn.addEventListener('click', () => {
      const from = (els.mapFromInput.value || '').trim();
      const to = (els.mapToInput.value || '').trim();
      const factor = Number(els.mapFactorInput.value) || 1;
      if (!from || !to) {
        showNotice('הזן גם שם מוצר ב-MY SHOP וגם שם פריט בגיליון.', 'warning');
        return;
      }
      state.mappings.unshift({ from, to, factor: factor > 0 ? factor : 1 });
      saveMappings();
      els.mapFromInput.value = '';
      els.mapToInput.value = '';
      els.mapFactorInput.value = '1';
      renderMappingsTable();
      showNotice(`נוסף כלל מיפוי: "${from}" ← "${to}" (×${factor > 0 ? factor : 1})`, 'success');
    });
  }
  if (els.resetMappingsBtn) {
    els.resetMappingsBtn.addEventListener('click', () => {
      if (!confirm('לאפס את טבלת המיפוי לברירת המחדל של עגלת קפה אסיף?')) return;
      state.mappings = DEFAULT_MAPPINGS.map(m => ({ ...m }));
      saveMappings();
      renderMappingsTable();
      showNotice('טבלת המיפוי אופסה לברירת המחדל.', 'info');
    });
  }

  // WhatsApp Modal
  const openWhatsapp = () => {
    renderWhatsappModal();
    if (els.whatsappModal) els.whatsappModal.classList.add('open');
  };
  const closeWhatsapp = () => els.whatsappModal && els.whatsappModal.classList.remove('open');
  if (els.openWhatsappBtn) els.openWhatsappBtn.addEventListener('click', openWhatsapp);
  if (els.mobileWhatsappBtn) els.mobileWhatsappBtn.addEventListener('click', openWhatsapp);
  if (els.closeWhatsappBtn) els.closeWhatsappBtn.addEventListener('click', closeWhatsapp);
  if (els.doneWhatsappBtn) els.doneWhatsappBtn.addEventListener('click', closeWhatsapp);
  if (els.whatsappModal) {
    els.whatsappModal.addEventListener('click', (e) => {
      if (e.target === els.whatsappModal) closeWhatsapp();
    });
  }
  if (els.mobileSyncBtn) {
    els.mobileSyncBtn.addEventListener('click', () => syncToSheet());
  }

  // Settings Modal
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
        state.activeWeekLabel = data.activeWeek ? data.activeWeek.label : '';
        if (Array.isArray(data.weeks)) {
          populateWeekSelect(data.weeks, data.activeWeek ? data.activeWeek.startCol : '');
        }
        updateConnectionBadge(true);
        showNotice(`החיבור תקין! הגיליון "${data.spreadsheetName}" זמין (${state.knownSheetItems.length} פריטים, שבוע פעיל: ${state.activeWeekLabel}).`, 'success');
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
  const addFiles = (fileList) => {
    const incoming = Array.from(fileList || []).filter(Boolean);
    if (incoming.length === 0) return;
    const arr = kind === 'inventory' ? state.inventoryFiles : state.salesFiles;
    incoming.forEach(file => {
      const dup = arr.some(f => f.name === file.name && f.size === file.size && f.lastModified === file.lastModified);
      if (!dup) arr.push(file);
    });
    renderFilePreview(kind);
  };

  fileInput.addEventListener('change', (e) => {
    addFiles(e.target.files);
    e.target.value = '';
  });
  cameraInput.addEventListener('change', (e) => {
    addFiles(e.target.files);
    e.target.value = '';
  });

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
    addFiles(e.dataTransfer && e.dataTransfer.files);
  });
}

function renderFilePreview(kind) {
  const container = kind === 'inventory' ? els.inventoryPreview : els.salesPreview;
  const files = kind === 'inventory' ? state.inventoryFiles : state.salesFiles;
  if (!files || files.length === 0) {
    container.classList.add('hidden');
    container.innerHTML = '';
    return;
  }

  container.classList.remove('hidden');
  container.innerHTML = '';

  if (files.length > 1) {
    const hdr = document.createElement('div');
    hdr.className = 'file-preview-header';
    hdr.innerHTML = `<span>נבחרו ${files.length} קבצים</span><button type="button" class="btn-danger-ghost" data-clear-all="1">נקה הכל</button>`;
    hdr.querySelector('[data-clear-all]').addEventListener('click', () => {
      if (kind === 'inventory') state.inventoryFiles = [];
      else state.salesFiles = [];
      renderFilePreview(kind);
    });
    container.appendChild(hdr);
  }

  files.forEach((file, idx) => {
    const isImg = file.type.startsWith('image/');
    const ext = (file.name.split('.').pop() || 'FILE').toUpperCase().slice(0, 4);
    const sizeKb = file.size < 1024 * 1024
      ? `${Math.max(1, Math.round(file.size / 1024))} KB`
      : `${(file.size / (1024 * 1024)).toFixed(1)} MB`;

    const row = document.createElement('div');
    row.className = 'file-preview';
    row.innerHTML = `
      ${isImg ? '<img alt="תצוגה מקדימה" />' : `<div class="file-preview-icon">${escapeHtml(ext)}</div>`}
      <div class="file-meta">
        <div class="name">${escapeHtml(file.name)}</div>
        <div class="size">${isImg ? 'תמונה לפענוח AI' : 'קובץ טבלה'} • ${sizeKb}</div>
      </div>
      <button type="button" class="btn-danger-ghost" aria-label="הסר קובץ">הסר</button>
    `;

    if (isImg) {
      const imgEl = row.querySelector('img');
      const url = URL.createObjectURL(file);
      imgEl.src = url;
      imgEl.onload = () => URL.revokeObjectURL(url);
    }

    row.querySelector('button').addEventListener('click', () => {
      files.splice(idx, 1);
      renderFilePreview(kind);
    });

    container.appendChild(row);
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

function populateWeekSelect(weeks, activeWeekCol) {
  if (!els.weekSelect) return;
  const currentVal = els.weekSelect.value;
  els.weekSelect.innerHTML = '';
  const autoOpt = document.createElement('option');
  autoOpt.value = '';
  autoOpt.textContent = 'השבוע האחרון (אוטומטי)';
  els.weekSelect.appendChild(autoOpt);

  if (Array.isArray(weeks) && weeks.length > 0) {
    [...weeks].reverse().forEach(w => {
      const opt = document.createElement('option');
      opt.value = String(w.startCol);
      opt.textContent = `שבוע ${w.label}`;
      els.weekSelect.appendChild(opt);
    });
  }

  const newOpt = document.createElement('option');
  newOpt.value = '__new__';
  newOpt.textContent = '+ צור שבוע חדש בגיליון';
  els.weekSelect.appendChild(newOpt);

  if (activeWeekCol && Array.isArray(weeks) && weeks.some(w => String(w.startCol) === String(activeWeekCol))) {
    els.weekSelect.value = String(activeWeekCol);
  } else if (currentVal) {
    els.weekSelect.value = currentVal;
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
    const selectedWeek = els.weekSelect && els.weekSelect.value && els.weekSelect.value !== '__new__' ? els.weekSelect.value : '';
    const fetchUrl = selectedWeek ? `${url}${url.includes('?') ? '&' : '?'}weekCol=${encodeURIComponent(selectedWeek)}` : url;
    const res = await fetch(fetchUrl, { method: 'GET' });
    const data = await res.json();
    if (!data || !data.ok) throw new Error((data && data.error) || 'שגיאה בקריאת הגיליון');
    state.knownSheetItems = data.items || [];
    state.activeWeekLabel = data.activeWeek ? data.activeWeek.label : '';
    if (Array.isArray(data.weeks)) {
      populateWeekSelect(data.weeks, data.activeWeek ? data.activeWeek.startCol : '');
    }
    state.items = state.knownSheetItems.map(item => ({
      department: item.department || '',
      name: item.name || '',
      supplier: item.supplier || '',
      opening: item.opening ?? '',
      counted: item.counted ?? '',
      sales: item.sales ?? '',
      order: item.order ?? '',
      notes: item.notes || ''
    }));
    renderTable();
    showNotice(`נטענו ${state.items.length} פריטים מהגיליון (שבוע: ${state.activeWeekLabel || 'אחרון'}).`, 'success');
  } catch (err) {
    showNotice('שגיאה בטעינת הגיליון: ' + err.message, 'error');
  } finally {
    els.fetchSheetBtn.disabled = false;
    els.fetchSheetBtn.textContent = 'טען מהגיליון';
  }
}

async function analyzeUploads() {
  const totalFiles = state.inventoryFiles.length + state.salesFiles.length;
  if (totalFiles === 0) {
    showNotice('בחר לפחות קובץ ספירת מלאי או תמונת מכירות לפני הניתוח.', 'warning');
    return;
  }

  const allFiles = [...state.inventoryFiles, ...state.salesFiles];
  const hasImage = allFiles.some(f => f.type.startsWith('image/'));

  const geminiKey = localStorage.getItem(STORAGE_KEYS.geminiKey) || '';
  if (hasImage && !geminiKey) {
    showNotice('לפענוח תמונות באמצעות AI יש להזין מפתח Gemini API בהגדרות. (קבצי Excel ו-CSV עובדים גם בלי מפתח!)', 'warning');
    els.settingsModal.classList.add('open');
    return;
  }

  setLoading(els.analyzeBtn, els.analyzeBtnSpinner, els.analyzeBtnLabel, true, `מנתח 1/${totalFiles}...`);
  try {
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
    state.items.forEach(item => {
      const key = makeItemKey(item.name);
      if (key) mergedMap.set(key, { ...item });
    });

    // צבירת מכירות מדוחות MY SHOP של הריצה הנוכחית (כולל איחוד כריכים/בורקס/חליטות)
    const runSalesTotals = new Map();

    const upsertRow = (incoming, kind) => {
      let rawName = String(incoming.name || '').trim();
      let rawDept = String(incoming.department || '').trim();
      if (rawName.includes(' / ')) {
        const parts = rawName.split(' / ');
        if (!rawDept) rawDept = parts[0].trim();
        rawName = parts.slice(1).join(' / ').trim();
      }
      incoming.department = rawDept;
      if (!rawName) return;

      const mapped = applyMapping(rawName);
      const name = mapped.name;
      const factor = mapped.factor;
      let matchKey = makeItemKey(name);

      if (!mergedMap.has(matchKey)) {
        const known = findKnownSheetItem(name);
        mergedMap.set(matchKey, {
          department: incoming.department || (known ? known.department : ''),
          name: known ? known.name : name,
          supplier: incoming.supplier || (known ? known.supplier : ''),
          opening: known && known.opening !== null ? known.opening : (incoming.opening ?? ''),
          counted: '',
          sales: '',
          order: '',
          notes: ''
        });
      }

      const row = mergedMap.get(matchKey);
      if (incoming.department && !row.department) row.department = incoming.department;
      if (incoming.supplier && !row.supplier) row.supplier = incoming.supplier;
      if (incoming.opening !== undefined && incoming.opening !== null && incoming.opening !== '') {
        row.opening = toNumber(incoming.opening);
      }

      if (kind === 'inventory') {
        if (incoming.counted !== undefined && incoming.counted !== null && incoming.counted !== '') {
          row.counted = toNumber(incoming.counted);
        }
        if (incoming.sales !== undefined && incoming.sales !== null && incoming.sales !== '') {
          const val = toNumber(incoming.sales);
          if (val !== '') row.sales = round2(val * factor);
        }
        if (incoming.order !== undefined && incoming.order !== null && incoming.order !== '') {
          row.order = toNumber(incoming.order);
        }
        if (incoming.notes) row.notes = incoming.notes;
      } else if (kind === 'sales') {
        if (incoming.sales !== undefined && incoming.sales !== null && incoming.sales !== '') {
          const val = toNumber(incoming.sales);
          if (val !== '') {
            const addVal = round2(val * factor);
            const prev = runSalesTotals.get(matchKey) || 0;
            const next = round2(prev + addVal);
            runSalesTotals.set(matchKey, next);
            row.sales = next;
          }
        }
      }
    };

    let extractedCount = 0;
    let processed = 0;

    for (const file of state.inventoryFiles) {
      processed++;
      els.analyzeBtnLabel.textContent = `מנתח מלאי ${processed}/${totalFiles}...`;
      const rows = file.type.startsWith('image/')
        ? await parseImageWithGemini(file, 'inventory', geminiKey)
        : await parseSpreadsheetFile(file, 'inventory');
      rows.forEach(r => upsertRow(r, 'inventory'));
      extractedCount += rows.length;
    }

    for (const file of state.salesFiles) {
      processed++;
      els.analyzeBtnLabel.textContent = `מנתח MY SHOP ${processed}/${totalFiles}...`;
      const rows = file.type.startsWith('image/')
        ? await parseImageWithGemini(file, 'sales', geminiKey)
        : await parseSpreadsheetFile(file, 'sales');
      rows.forEach(r => upsertRow(r, 'sales'));
      extractedCount += rows.length;
    }

    state.items = Array.from(mergedMap.values());
    renderTable();

    if (extractedCount === 0) {
      showNotice('לא זוהו שורות פריטים בקבצים שהועלו. בדוק שהתמונה ברורה או שכותרות הקובץ תקינות.', 'warning');
    } else {
      showNotice(`הניתוח הושלם (${totalFiles} קבצים)! זוהו ${extractedCount} רשומות ואוחדו ל-${state.items.length} פריטים לפי טבלת המיפוי.`, 'success');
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
  const matrix = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: '' });

  // זיהוי אוטומטי של שורת הכותרת (שורה 4 בקובץ השבועי הרב-עמודתי או שורה 1 בקובץ רגיל)
  let headerRowIdx = -1;
  for (let i = 0; i < Math.min(matrix.length, 10); i++) {
    const row = matrix[i].map(c => String(c || '').trim());
    if (row.some(c => c === 'פריט' || c === 'שם פריט')) {
      headerRowIdx = i;
      break;
    }
  }
  if (headerRowIdx === -1) headerRowIdx = 0;

  const headers = matrix[headerRowIdx].map(c => String(c || '').trim());
  const weekStarts = [];
  headers.forEach((h, i) => {
    if (h.includes('מלאי פתיחה')) weekStarts.push(i);
  });

  // מצב 1: קובץ שבועי מלא כמו גיליון_מעקב_מלאיםאוטומטי (מחלקה, פריט, ספק + בלוקים של 7 עמודות)
  if (weekStarts.length >= 2) {
    const cDept = headers.findIndex(h => h.includes('מחלקה'));
    const cItem = headers.findIndex(h => h === 'פריט' || h.includes('שם פריט'));
    const cSup = headers.findIndex(h => h.includes('ספק'));

    // בחירת השבוע האחרון שבו יש נתוני סגירה/מכירות (או השבוע האחרון)
    let chosenStart = weekStarts[weekStarts.length - 1];
    for (let w = weekStarts.length - 1; w >= 0; w--) {
      const s = weekStarts[w];
      const hasData = matrix.slice(headerRowIdx + 1).some(r =>
        String(r[s + 2] ?? '').trim() !== '' || String(r[s + 3] ?? '').trim() !== ''
      );
      if (hasData) {
        chosenStart = s;
        break;
      }
    }

    const label = headers[chosenStart].replace('מלאי פתיחה', '').trim();
    state.activeWeekLabel = label;

    return matrix.slice(headerRowIdx + 1).map(r => ({
      department: cDept >= 0 ? String(r[cDept] || '').trim() : '',
      name: cItem >= 0 ? String(r[cItem] || '').trim() : '',
      supplier: cSup >= 0 ? String(r[cSup] || '').trim() : '',
      opening: toNumber(r[chosenStart]),
      counted: toNumber(r[chosenStart + 2]),
      sales: toNumber(r[chosenStart + 3]),
      order: toNumber(r[chosenStart + 5]),
      notes: String(r[chosenStart + 6] || '').trim()
    })).filter(item => item.name);
  }

  // מצב 2: קובץ טבלה סטנדרטי (עמודה אחת לכל שדה)
  const jsonRows = XLSX.utils.sheet_to_json(firstSheet, { range: headerRowIdx, defval: '' });
  return jsonRows.map(obj => {
    const department = pickColumn(obj, ['מחלקה', 'קטגוריה', 'department', 'category']);
    const name = pickColumn(obj, ['פריט', 'שם פריט', 'מוצר', 'שם מוצר', 'תיאור', 'name', 'item', 'product']);
    const supplier = pickColumn(obj, ['ספק', 'supplier']);
    const opening = pickColumn(obj, ['מלאי פתיחה', 'פתיחה', 'opening']);
    const countedRaw = pickColumn(obj, ['מלאי סגירה', 'ספירה נוכחית', 'ספירה', 'מלאי נוכחי', 'כמות בפועל', 'counted', 'count', 'stock']);
    const salesRaw = pickColumn(obj, ['נמכר', 'my shop', 'מכירות', 'כמות שנמכרה', 'sales', 'sold']);
    const orderRaw = pickColumn(obj, ['הזמנה', 'order']);
    const notesRaw = pickColumn(obj, ['הערות', 'notes', 'comment']);

    if (kind === 'sales') {
      return {
        department: String(department || '').trim(),
        name: String(name || '').trim(),
        supplier: String(supplier || '').trim(),
        sales: salesRaw !== '' ? toNumber(salesRaw) : (countedRaw !== '' ? toNumber(countedRaw) : '')
      };
    }

    return {
      department: String(department || '').trim(),
      name: String(name || '').trim(),
      supplier: String(supplier || '').trim(),
      opening: opening !== '' ? toNumber(opening) : '',
      counted: countedRaw !== '' ? toNumber(countedRaw) : '',
      sales: salesRaw !== '' ? toNumber(salesRaw) : '',
      order: orderRaw !== '' ? toNumber(orderRaw) : '',
      notes: String(notesRaw || '').trim()
    };
  }).filter(r => r.name);
}

async function parseImageWithGemini(file, kind, apiKey) {
  const savedModel = localStorage.getItem(STORAGE_KEYS.geminiModel) || '';
  const model = normalizeGeminiModel(savedModel);
  if (savedModel !== model) {
    localStorage.setItem(STORAGE_KEYS.geminiModel, model);
  }
  const base64Data = await fileToBase64(file);
  const catalogHint = state.knownSheetItems.length > 0
    ? `
Existing catalog item names (return ONLY the exact item name without any department prefix or slash):
` +
      state.knownSheetItems.slice(0, 180).map(i => `- ${String(i.name || '').trim()}`).filter(Boolean).join('\n')
    : '';

  const prompt = kind === 'inventory'
    ? `You are an expert OCR assistant for a café inventory system in Israel (Hebrew and English).
Extract all inventory count rows visible in this image (printed or handwritten).
Return ONLY a JSON object with key "items", array of objects with:
- "department": string (empty if not shown)
- "name": string (exact item name ONLY, NO department prefix, NO "/" slash)
- "counted": number (closing count / actual quantity)
- "opening": number or null (only if shown)
- "order": number or null (only if shown)
Ignore totals, headers, dates, or signature rows.${catalogHint}`
    : `You are an expert OCR assistant for a MY SHOP POS sales report in Israel (Hebrew and English).
Extract all sold items and their quantities sold from this image.
Return ONLY a JSON object with key "items", array of objects with:
- "name": string (exact item name ONLY, NO department prefix, NO "/" slash)
- "sales": number (quantity sold; do NOT put monetary totals/prices here)
Ignore monetary subtotals, tax, totals, dates, or payment lines.${catalogHint}`;

  const fallbackModels = [model, ...GEMINI_FALLBACK_MODELS].filter((m, i, arr) => arr.indexOf(m) === i);
  const bodyStr = JSON.stringify({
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
  });

  let lastErr = null;
  // שני סבבים על כל שרשרת המודלים: עומס זמני (503/429) או מודל
  // לא קיים (404) מעבירים מיד למודל הבא, ובין הסבבים ממתינים מעט.
  for (let round = 0; round < 2; round++) {
    if (round > 0) await new Promise(r => setTimeout(r, 4000));
    for (const candidateModel of fallbackModels) {
      const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(candidateModel)}:generateContent`;
      const res = await fetch(endpoint, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'x-goog-api-key': apiKey
        },
        body: bodyStr
      });

      if (res.ok) {
        const data = await res.json();
        const text = data?.candidates?.[0]?.content?.parts?.[0]?.text || '{}';
        const parsed = JSON.parse(text);
        return Array.isArray(parsed.items) ? parsed.items : (Array.isArray(parsed) ? parsed : []);
      }

      const errText = await res.text();
      lastErr = new Error(`שגיאת Gemini API (${res.status} - ${candidateModel}): ${errText.slice(0, 180)}`);

      if (res.status === 503 || res.status === 429 || res.status === 404) continue;
      throw lastErr;
    }
  }

  throw lastErr || new Error('שירות ה-AI עמוס כרגע. נסה שוב בעוד כמה שניות.');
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

  const validItems = state.items.filter(i => i.name);
  const anyCounted = validItems.some(i => i.counted !== '' && i.counted !== null && i.counted !== undefined);
  const anySales = validItems.some(i => i.sales !== '' && i.sales !== null && i.sales !== undefined);
  const syncMode = (anyCounted && anySales) ? 'both' : (anySales ? 'sales' : 'inventory');
  const selectedWeek = els.weekSelect ? els.weekSelect.value : '';

  const payload = {
    mode: syncMode,
    weekCol: (selectedWeek && selectedWeek !== '__new__') ? Number(selectedWeek) : null,
    createNewWeek: selectedWeek === '__new__',
    source: buildSourceLabel(),
    date: els.updateDate.value,
    salesAction: els.salesAction.value,
    notes: els.updateNotes.value.trim(),
    items: validItems.map(i => ({
      department: String(i.department || '').trim(),
      name: String(i.name || '').trim().replace(/^.+\s\/\s+/, '').trim(),
      supplier: String(i.supplier || '').trim(),
      opening: i.opening === '' ? null : Number(i.opening),
      counted: i.counted === '' ? null : Number(i.counted),
      sales: i.sales === '' ? null : Number(i.sales),
      order: i.order === '' ? null : Number(i.order),
      notes: String(i.notes || '').trim()
    }))
  };

  setLoading(els.syncSheetBtn, els.syncBtnSpinner, els.syncBtnLabel, true, 'מעדכן...');
  try {
    const res = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload)
    });
    const data = await res.json();
    if (!data || !data.ok) {
      throw new Error((data && data.error) || 'שגיאה בעדכון הגיליון');
    }
    showNotice(`הגיליון עודכן בהצלחה (שבוע ${data.weekLabel || ''})! עודכנו ${data.updated} פריטים, נוספו ${data.added} חדשים.`, 'success');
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
             String(item.department || '').toLowerCase().includes(state.filter) ||
             String(item.supplier || '').toLowerCase().includes(state.filter);
    });

  updateKpis();

  if (state.items.length === 0) {
    els.emptyState.classList.remove('hidden');
    els.footerSummary.textContent = 'ניתן לערוך כל תא בטבלה לפני השליחה לגיליון.';
    return;
  }

  els.emptyState.classList.add('hidden');
  const weekTag = state.activeWeekLabel ? ` • שבוע: ${state.activeWeekLabel}` : '';
  els.footerSummary.textContent = `מציג ${filtered.length} מתוך ${state.items.length} פריטים${weekTag} • לא במלאי סגירה = פתיחה - סגירה • פחת = לא במלאי - MY SHOP`;

  filtered.forEach(({ item, idx }) => {
    const calc = computeRow(item);
    const tr = document.createElement('tr');
    tr.dataset.idx = idx;

    const wasteClass = calc.waste === null ? '' : (calc.waste > 0 ? 'neg' : (calc.waste < 0 ? 'pos' : 'zero'));
    const wasteText = calc.waste === null ? '—' : String(calc.waste);

    tr.innerHTML = `
      <td><input class="cell-input" data-field="department" value="${escapeAttr(item.department)}" placeholder="מחלקה" /></td>
      <td><input class="cell-input" data-field="name" value="${escapeAttr(item.name)}" placeholder="שם הפריט" /></td>
      <td><input class="cell-input" data-field="supplier" value="${escapeAttr(item.supplier)}" placeholder="ספק" /></td>
      <td class="center"><input class="cell-input num" type="number" step="any" data-field="opening" value="${escapeAttr(item.opening)}" placeholder="0" /></td>
      <td class="center"><span class="calc-val" data-role="used">${calc.used === null ? '—' : calc.used}</span></td>
      <td class="center"><input class="cell-input num" type="number" step="any" data-field="counted" value="${escapeAttr(item.counted)}" placeholder="—" /></td>
      <td class="center"><input class="cell-input num" type="number" step="any" data-field="sales" value="${escapeAttr(item.sales)}" placeholder="0" /></td>
      <td class="center"><span class="calc-val ${wasteClass}" data-role="waste">${wasteText}</span></td>
      <td class="center"><input class="cell-input num" type="number" step="any" data-field="order" value="${escapeAttr(item.order)}" placeholder="0" /></td>
      <td><input class="cell-input" data-field="notes" value="${escapeAttr(item.notes)}" placeholder="הערות" /></td>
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
  tr.querySelector('[data-role="used"]').textContent = calc.used === null ? '—' : calc.used;
  const wasteEl = tr.querySelector('[data-role="waste"]');
  wasteEl.textContent = calc.waste === null ? '—' : String(calc.waste);
  wasteEl.className = 'calc-val ' + (calc.waste === null ? '' : (calc.waste > 0 ? 'neg' : (calc.waste < 0 ? 'pos' : 'zero')));
}

function updateKpis() {
  let okCount = 0, shortCount = 0, overCount = 0;
  state.items.forEach(item => {
    const calc = computeRow(item);
    if (calc.waste === null) return;
    if (calc.waste === 0) okCount++;
    else if (calc.waste > 0) shortCount++;
    else overCount++;
  });
  els.kpiTotal.textContent = state.items.length;
  els.kpiOk.textContent = okCount;
  els.kpiShort.textContent = shortCount;
  els.kpiOver.textContent = overCount;
  updateMobileBar();
}

function updateMobileBar() {
  if (els.mobileBarCount) {
    els.mobileBarCount.textContent = `${state.items.length} פריטים`;
  }
  if (els.mobileBarOrders) {
    const orderCount = state.items.filter(i => {
      const n = Number(i.order);
      return i.order !== '' && i.order !== null && !isNaN(n) && n > 0;
    }).length;
    els.mobileBarOrders.textContent = `${orderCount} להזמנה`;
  }
}

// Fixed Mapping Table helpers
function loadMappings() {
  try {
    const raw = localStorage.getItem(STORAGE_KEYS.mappings);
    if (!raw) return DEFAULT_MAPPINGS.map(m => ({ ...m }));
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed) || parsed.length === 0) return DEFAULT_MAPPINGS.map(m => ({ ...m }));
    return parsed.map(m => ({
      from: String(m.from || '').trim(),
      to: String(m.to || '').trim(),
      factor: Number(m.factor) > 0 ? Number(m.factor) : 1
    })).filter(m => m.from && m.to);
  } catch {
    return DEFAULT_MAPPINGS.map(m => ({ ...m }));
  }
}

function saveMappings() {
  localStorage.setItem(STORAGE_KEYS.mappings, JSON.stringify(state.mappings));
}

function applyMapping(rawName) {
  const key = makeItemKey(rawName);
  const rules = state.mappings && state.mappings.length > 0 ? state.mappings : DEFAULT_MAPPINGS;
  const exact = rules.find(r => makeItemKey(r.from) === key);
  if (exact) return { name: exact.to, factor: Number(exact.factor) > 0 ? Number(exact.factor) : 1 };
  // התאמה חלקית בטוחה (למשל "הרענני" מתאים לכלל של "כריך רענן" / "הרענני")
  const partial = rules.find(r => {
    const rk = makeItemKey(r.from);
    return rk.length >= 4 && key.includes(rk);
  });
  if (partial) return { name: partial.to, factor: Number(partial.factor) > 0 ? Number(partial.factor) : 1 };
  return { name: rawName, factor: 1 };
}

function renderMappingsTable() {
  if (!els.mappingsTableBody) return;
  els.mappingsTableBody.innerHTML = '';
  state.mappings.forEach((m, idx) => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td>${escapeHtml(m.from)}</td>
      <td><strong>${escapeHtml(m.to)}</strong></td>
      <td class="center"><span class="mapping-factor-pill">×${m.factor}</span></td>
      <td class="center"><button type="button" class="btn-danger-ghost" data-del-map="${idx}">מחק</button></td>
    `;
    tr.querySelector('[data-del-map]').addEventListener('click', () => {
      state.mappings.splice(idx, 1);
      saveMappings();
      renderMappingsTable();
    });
    els.mappingsTableBody.appendChild(tr);
  });
}

// WhatsApp Orders Export grouped by supplier
function renderWhatsappModal() {
  if (!els.whatsappOrdersBody) return;
  const groups = new Map();
  state.items.forEach(item => {
    const qty = Number(item.order);
    if (item.order === '' || item.order === null || isNaN(qty) || qty <= 0) return;
    if (!item.name) return;
    const sup = String(item.supplier || '').trim() || 'ללא ספק מוגדר';
    if (!groups.has(sup)) groups.set(sup, []);
    groups.get(sup).push({ name: item.name, qty: round2(qty), notes: String(item.notes || '').trim() });
  });

  if (groups.size === 0) {
    els.whatsappOrdersBody.innerHTML = `
      <div class="empty-state" style="padding:24px;">
        <strong>אין כרגע פריטים עם כמות הזמנה גדולה מ-0</strong>
        <span>טען מהגיליון או הזן כמויות בעמודת "הזמנה", והמערכת תקבץ אוטומטית הודעה נפרדת לכל ספק.</span>
      </div>
    `;
    return;
  }

  const dateLbl = state.activeWeekLabel || els.updateDate.value || '';
  els.whatsappOrdersBody.innerHTML = '';

  groups.forEach((list, supplier) => {
    const lines = [
      `היי ${supplier}, הזמנה לעגלת קפה אסיף${dateLbl ? ' (' + dateLbl + ')' : ''}:`,
      ...list.map(i => `• ${i.name}: ${i.qty}${i.notes ? ' (' + i.notes + ')' : ''}`),
      'תודה רבה!'
    ];
    const msg = lines.join('\n');
    const waUrl = `https://wa.me/?text=${encodeURIComponent(msg)}`;

    const card = document.createElement('div');
    card.className = 'wa-supplier-card';
    card.innerHTML = `
      <div class="wa-supplier-head">
        <div class="wa-supplier-title">
          <strong>${escapeHtml(supplier)}</strong>
          <span class="wa-count-badge">${list.length} פריטים</span>
        </div>
        <div class="wa-supplier-actions">
          <button type="button" class="btn btn-secondary" data-copy-wa="1">העתק</button>
          <a class="btn btn-whatsapp" href="${waUrl}" target="_blank" rel="noopener">שלח בוואטסאפ</a>
        </div>
      </div>
      <textarea class="wa-preview" readonly>${escapeHtml(msg)}</textarea>
    `;

    const ta = card.querySelector('textarea');
    const copyBtn = card.querySelector('[data-copy-wa]');
    copyBtn.addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(ta.value);
      } catch {
        ta.select();
        document.execCommand('copy');
      }
      copyBtn.textContent = 'הועתק!';
      setTimeout(() => { copyBtn.textContent = 'העתק'; }, 1600);
    });

    els.whatsappOrdersBody.appendChild(card);
  });
}

function computeRow(item) {
  const hasOpening = item.opening !== '' && item.opening !== null && item.opening !== undefined;
  const hasCounted = item.counted !== '' && item.counted !== null && item.counted !== undefined;
  const hasSales = item.sales !== '' && item.sales !== null && item.sales !== undefined;

  const opening = hasOpening ? Number(item.opening) : 0;
  const counted = hasCounted ? Number(item.counted) : null;
  const sales = hasSales ? Number(item.sales) : null;

  const used = (hasCounted && !isNaN(counted)) ? round2(opening - counted) : null;
  const waste = (used !== null && sales !== null && !isNaN(sales)) ? round2(used - sales) : null;

  return { used, waste };
}

function exportCsv() {
  if (state.items.length === 0) {
    showNotice('אין נתונים לייצוא.', 'warning');
    return;
  }
  const lbl = state.activeWeekLabel || els.updateDate.value || 'נוכחי';
  const headers = [
    'מחלקה',
    'פריט',
    'ספק',
    `מלאי פתיחה ${lbl}`,
    `לא במלאי סגירה ${lbl}`,
    `מלאי סגירה ${lbl}`,
    `נמכר ${lbl} MY SHOP`,
    'פחת',
    `הזמנה ${lbl}`,
    'הערות'
  ];
  const rows = state.items.map(item => {
    const calc = computeRow(item);
    return [
      item.department || '',
      item.name || '',
      item.supplier || '',
      item.opening ?? '',
      calc.used ?? '',
      item.counted ?? '',
      item.sales ?? '',
      calc.waste ?? '',
      item.order ?? '',
      item.notes || ''
    ].map(csvEscape).join(',');
  });
  const csv = '﻿' + [headers.map(csvEscape).join(','), ...rows].join('\n');
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = `גיליון_מעקב_מלאים_${lbl}.csv`;
  link.click();
  URL.revokeObjectURL(link.href);
}

// Helpers
function getScriptUrl() {
  return (localStorage.getItem(STORAGE_KEYS.scriptUrl) || '').trim();
}

function buildSourceLabel() {
  const parts = [];
  if (state.inventoryFiles.length > 0) parts.push(`מלאי (${state.inventoryFiles.length})`);
  if (state.salesFiles.length > 0) parts.push(`MY SHOP (${state.salesFiles.length})`);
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

function makeItemKey(name) {
  return String(name || '')
    .trim()
    .toLowerCase()
    .replace(/["'״׳`]/g, '')
    .replace(/\s+/g, ' ');
}

function findKnownSheetItem(name) {
  const n = makeItemKey(name);
  return state.knownSheetItems.find(item => makeItemKey(item.name) === n) || null;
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
  if (val === '' || val === null || val === undefined) return '';
  const cleaned = String(val).replace(/[^\d.-]/g, '');
  if (cleaned === '' || cleaned === '-') return '';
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

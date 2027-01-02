/**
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
    .replace(/["'״׳`]/g, '')
    .replace(/\s+/g, ' ');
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

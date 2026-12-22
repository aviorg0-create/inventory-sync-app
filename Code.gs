/**
 * Google Apps Script - סנכרון מלאי ומכירות לגיליון Google Sheets
 * ----------------------------------------------------------------
 * הוראות התקנה:
 * 1. פתח את הגיליון ב-Google Sheets
 * 2. תפריט עליון: Extensions (תוספים) -> Apps Script
 * 3. מחק את הקוד הקיים והדבק את כל הקוד הזה
 * 4. לחץ Deploy (פריסה) -> New deployment (פריסה חדשה)
 * 5. בחר סוג: Web app
 *    - Execute as: Me (אני)
 *    - Who has access: Anyone (כל אחד)
 * 6. העתק את כתובת ה-Web App URL והדבק בהגדרות האפליקציה
 */

const SHEET_MAIN = 'מלאי ומכירות';
const SHEET_LOG = 'היסטוריית עדכונים';

function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_MAIN);
    if (!sheet) {
      return jsonResponse({ ok: false, error: 'לא נמצאה לשונית בשם ' + SHEET_MAIN });
    }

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

    return jsonResponse({
      ok: true,
      spreadsheetName: ss.getName(),
      updatedAt: new Date().toISOString(),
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

    if (items.length === 0) {
      return jsonResponse({ ok: false, error: 'לא התקבלו פריטים לעדכון' });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_MAIN);
    const logSheet = ss.getSheetByName(SHEET_LOG);

    if (!sheet) {
      return jsonResponse({ ok: false, error: 'לא נמצאה לשונית בשם ' + SHEET_MAIN });
    }

    const lastRow = sheet.getLastRow();
    const existingData = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, 9).getValues() : [];

    // אינדקס מהיר לפי מק"ט ולפי שם פריט
    const skuMap = {};
    const nameMap = {};
    existingData.forEach(function (row, i) {
      const rNum = i + 2;
      const sku = normalizeKey(row[0]);
      const name = normalizeKey(row[1]);
      if (sku) skuMap[sku] = rNum;
      if (name) nameMap[name] = rNum;
    });

    let updatedCount = 0;
    let addedCount = 0;
    let nextRow = Math.max(lastRow + 1, 2);
    const timestamp = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd HH:mm');
    const logRows = [];

    items.forEach(function (item) {
      const sku = String(item.sku || '').trim();
      const name = String(item.name || '').trim();
      if (!sku && !name) return;

      const normSku = normalizeKey(sku);
      const normName = normalizeKey(name);
      let targetRow = (normSku && skuMap[normSku]) || (normName && nameMap[normName]) || null;

      const hasOpening = item.opening !== undefined && item.opening !== null && item.opening !== '';
      const hasSales = item.sales !== undefined && item.sales !== null && item.sales !== '';
      const hasCounted = item.counted !== undefined && item.counted !== null && item.counted !== '';

      const openingVal = hasOpening ? Number(item.opening) : null;
      const salesVal = hasSales ? Number(item.sales) : null;
      const countedVal = hasCounted ? Number(item.counted) : null;

      if (targetRow) {
        // עדכון שורה קיימת בלי למחוק נוסחאות
        if (hasOpening && !isNaN(openingVal)) {
          sheet.getRange(targetRow, 3).setValue(openingVal);
        }
        if ((mode === 'sales' || mode === 'both') && hasSales && !isNaN(salesVal)) {
          const salesCell = sheet.getRange(targetRow, 4);
          if (salesAction === 'add') {
            const currentSales = Number(salesCell.getValue()) || 0;
            salesCell.setValue(currentSales + salesVal);
          } else {
            salesCell.setValue(salesVal);
          }
        }
        if ((mode === 'inventory' || mode === 'both') && hasCounted && !isNaN(countedVal)) {
          sheet.getRange(targetRow, 6).setValue(countedVal);
        }
        sheet.getRange(targetRow, 9).setValue(updateDate);
        ensureRowFormulas(sheet, targetRow);
        updatedCount++;
      } else {
        // הוספת פריט חדש כולל נוסחאות מלאות
        targetRow = nextRow++;
        const finalSku = sku || ('NEW-' + (targetRow - 1));
        const finalName = name || finalSku;
        sheet.getRange(targetRow, 1).setValue(finalSku);
        sheet.getRange(targetRow, 2).setValue(finalName);
        sheet.getRange(targetRow, 3).setValue(hasOpening && !isNaN(openingVal) ? openingVal : 0);
        sheet.getRange(targetRow, 4).setValue(hasSales && !isNaN(salesVal) ? salesVal : 0);
        if (hasCounted && !isNaN(countedVal)) {
          sheet.getRange(targetRow, 6).setValue(countedVal);
        }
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

    return jsonResponse({
      ok: true,
      updated: updatedCount,
      added: addedCount,
      logged: logRows.length,
      date: updateDate
    });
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

function normalizeKey(val) {
  return String(val || '').trim().toLowerCase().replace(/\s+/g, ' ');
}

function toNumberOrNull(val) {
  if (val === '' || val === null || val === undefined) return null;
  const n = Number(val);
  return isNaN(n) ? null : n;
}

function formatDate(d) {
  return Utilities.formatDate(d, 'Asia/Jerusalem', 'yyyy-MM-dd');
}

function formatDateCell(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]') {
    return formatDate(val);
  }
  return String(val);
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

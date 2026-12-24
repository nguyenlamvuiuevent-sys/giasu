/**
 * Gia Sư Hub — Two-Way JSON Sync API (SyncAPI.gs)
 * ------------------------------------------------
 * Safe to paste as a new file (`SyncAPI.gs`) inside your existing Apps Script project.
 * - Does NOT define or override `onEdit`, `onOpen`, or custom menu functions.
 * - All internal helpers are prefixed with `syncApi_` to prevent namespace collisions.
 * - Protects existing sheet formulas (e.g., Column A day-of-week formulas, Q3:AE3 summary
 *   sparklines/percentages, and TRANG CHỦ live summary blocks) via narrow cell writes.
 *
 * Deployment steps:
 * 1. Open Google Sheet -> Extensions -> Apps Script.
 * 2. Click `+` (Add a file) -> Script -> Name it `SyncAPI` -> Paste this file & Save.
 * 3. Click `Deploy` -> `New deployment` -> Select type `Web app`.
 * 4. Execute as: `Me` | Who has access: `Anyone`.
 * 5. Copy the Web App URL (`https://script.google.com/macros/s/.../exec`) and paste it into
 *    Gia Sư Hub -> Settings (Cài đặt Sync API).
 */

var SYNC_API_SPREADSHEET_ID = '1SBc-AyH_3TCXxaV7FkGOJPIhK20d8UahP08w_sBc5p4';
var SYNC_API_STUDENT_TABS = { 'RIO': true, 'BỐI': true, 'SURI': true };

function doGet(e) {
  try {
    var params = (e && e.parameter) ? e.parameter : {};
    var action = params.action || 'all';

    if (action === 'ping') {
      return syncApi_jsonResponse_({
        ok: true,
        service: 'Gia Su Hub SyncAPI',
        version: '1.0.0',
        timestamp: new Date().toISOString()
      });
    }

    var ss = syncApi_getSpreadsheet_();
    if (action === 'sheet' && params.sheet) {
      var singleSheet = ss.getSheetByName(params.sheet);
      if (!singleSheet) {
        return syncApi_jsonResponse_({ ok: false, error: 'Không tìm thấy sheet: ' + params.sheet });
      }
      return syncApi_jsonResponse_({
        ok: true,
        updatedAt: new Date().toISOString(),
        tab: syncApi_serializeSheet_(singleSheet)
      });
    }

    var sheets = ss.getSheets();
    var tabs = [];
    for (var i = 0; i < sheets.length; i++) {
      tabs.push(syncApi_serializeSheet_(sheets[i]));
    }

    return syncApi_jsonResponse_({
      ok: true,
      spreadsheetId: ss.getId(),
      title: ss.getName(),
      updatedAt: new Date().toISOString(),
      tabs: tabs
    });
  } catch (err) {
    return syncApi_jsonResponse_({
      ok: false,
      error: String(err && err.message ? err.message : err)
    });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var hasLock = false;
  try {
    hasLock = lock.tryLock(10000);
    var payload = syncApi_parseBody_(e);
    var action = payload.action || '';
    var ss = syncApi_getSpreadsheet_();

    if (action === 'batchOps' && Array.isArray(payload.ops)) {
      var results = [];
      for (var i = 0; i < payload.ops.length; i++) {
        results.push(syncApi_executeOp_(ss, payload.ops[i]));
      }
      SpreadsheetApp.flush();
      return syncApi_jsonResponse_({
        ok: true,
        updatedAt: new Date().toISOString(),
        results: results
      });
    }

    var result = syncApi_executeOp_(ss, payload);
    SpreadsheetApp.flush();

    var response = {
      ok: true,
      updatedAt: new Date().toISOString(),
      result: result
    };

    if (payload.returnSheet && payload.sheet) {
      var refreshed = ss.getSheetByName(payload.sheet);
      if (refreshed) response.tab = syncApi_serializeSheet_(refreshed);
    }

    return syncApi_jsonResponse_(response);
  } catch (err) {
    return syncApi_jsonResponse_({
      ok: false,
      error: String(err && err.message ? err.message : err)
    });
  } finally {
    if (hasLock) {
      try { lock.releaseLock(); } catch (_) {}
    }
  }
}

function syncApi_executeOp_(ss, payload) {
  var action = payload.action;
  var sheetName = payload.sheet;
  var sheet = sheetName ? ss.getSheetByName(sheetName) : null;

  if (!sheet) {
    throw new Error('Không tìm thấy sheet: ' + sheetName);
  }

  if (action === 'updateCell') {
    var r = Number(payload.row);
    var c = Number(payload.col);
    syncApi_writeSafeCell_(sheet, r, c, payload.value, !!payload.allowOverwriteFormula);
    return { action: action, sheet: sheetName, row: r, col: c };
  }

  if (action === 'updateCells') {
    var updates = payload.updates || [];
    for (var i = 0; i < updates.length; i++) {
      var u = updates[i];
      syncApi_writeSafeCell_(
        sheet,
        Number(u.row),
        Number(u.col),
        u.value,
        !!u.allowOverwriteFormula
      );
    }
    return { action: action, sheet: sheetName, count: updates.length };
  }

  if (action === 'saveStudyLog') {
    // Student study logs live in rows >= 4, columns A:O (1..15).
    // Column A holds the day-of-week formula `=IF(ISBLANK(B4); ""; TEXT(B4; "ddd"))` -> preserved!
    var targetRow = payload.row ? Number(payload.row) : syncApi_findNextEmptyBlockRow_(sheet, 4, 2, 14);
    if (targetRow < 4) targetRow = 4;
    var d = payload.data || {};
    var rowValues = [
      syncApi_parseDateOrText_(d.date),
      d.session !== undefined && d.session !== '' ? d.session : '',
      d.mathTopic || '',
      d.mathNote || '',
      d.mathLevel || '',
      d.mathHw || '',
      d.vietTopic || '',
      d.vietNote || '',
      d.vietLevel || '',
      d.vietHw || '',
      d.engTopic || '',
      d.engNote || '',
      d.engLevel || '',
      d.engHw || ''
    ];
    sheet.getRange(targetRow, 2, 1, 14).setValues([rowValues]);

    // Copy Column A weekday formula from Row 4 if empty on newly created row
    var colACell = sheet.getRange(targetRow, 1);
    if (!colACell.getFormula() && !colACell.getValue() && targetRow > 4) {
      var templateCell = sheet.getRange(4, 1);
      if (templateCell.getFormula()) {
        templateCell.copyTo(colACell, SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
      }
    }
    return { action: action, sheet: sheetName, row: targetRow };
  }

  if (action === 'saveChecklistItem') {
    // Math checklist: Q:W (17..23), rows >= 5
    // English checklist: Y:AE (25..31), rows >= 5
    var isEng = String(payload.subject || '').toLowerCase() === 'eng';
    var startCol = isEng ? 25 : 17;
    var chkRow = payload.row ? Number(payload.row) : syncApi_findNextChecklistRow_(sheet, 5, startCol);
    if (chkRow < 5) chkRow = 5;

    var item = payload.data || {};
    var known = !!item.known;
    var review = known ? false : !!item.review;
    var todayStr = syncApi_todayStr_();
    var learnedDate = item.learnedDate !== undefined ? item.learnedDate : '';
    var reviewDate = item.reviewDate !== undefined ? item.reviewDate : '';

    if (known && !learnedDate) learnedDate = todayStr;
    if (review && !reviewDate) reviewDate = todayStr;

    var block = [[
      item.unit !== undefined ? item.unit : '',
      item.title !== undefined ? item.title : '',
      known,
      review,
      syncApi_parseDateOrText_(learnedDate),
      syncApi_parseDateOrText_(reviewDate),
      item.note !== undefined ? item.note : ''
    ]];

    sheet.getRange(chkRow, startCol, 1, 7).setValues(block);
    // Ensure native checkbox validation exists on known/review columns
    var boolRange = sheet.getRange(chkRow, startCol + 2, 1, 2);
    if (!boolRange.getDataValidation()) {
      boolRange.insertCheckboxes();
      boolRange.setValues([[known, review]]);
    }

    return { action: action, sheet: sheetName, subject: isEng ? 'eng' : 'math', row: chkRow };
  }

  if (action === 'toggleChecklist') {
    // Fast atomic toggle for mutually exclusive checkboxes in Q:AE (rows >= 5)
    var isEngToggle = String(payload.subject || '').toLowerCase() === 'eng';
    var baseCol = isEngToggle ? 25 : 17;
    var tRow = Number(payload.row);
    if (tRow < 5) throw new Error('Checklist bắt đầu từ dòng 5.');

    var field = payload.field; // 'known' | 'review'
    var checked = !!payload.checked;
    var knownVal = false;
    var reviewVal = false;
    var dateStr = payload.dateStr || syncApi_todayStr_();

    var curDates = sheet.getRange(tRow, baseCol + 4, 1, 2).getDisplayValues()[0];
    var learnedVal = curDates[0] || '';
    var reviewDateVal = curDates[1] || '';

    if (field === 'known') {
      knownVal = checked;
      reviewVal = false;
      if (checked) learnedVal = dateStr;
    } else if (field === 'review') {
      reviewVal = checked;
      knownVal = false;
      if (checked) reviewDateVal = dateStr;
    }

    var chkRange = sheet.getRange(tRow, baseCol + 2, 1, 2);
    if (!chkRange.getDataValidation()) {
      chkRange.insertCheckboxes();
    }
    chkRange.setValues([[knownVal, reviewVal]]);

    if (field === 'known' && checked) {
      sheet.getRange(tRow, baseCol + 4).setValue(syncApi_parseDateOrText_(learnedVal));
    } else if (field === 'review' && checked) {
      sheet.getRange(tRow, baseCol + 5).setValue(syncApi_parseDateOrText_(reviewDateVal));
    }

    return {
      action: action,
      sheet: sheetName,
      subject: isEngToggle ? 'eng' : 'math',
      row: tRow,
      known: knownVal,
      review: reviewVal,
      learnedDate: learnedVal,
      reviewDate: reviewDateVal
    };
  }

  if (action === 'clearBlock') {
    // Clears only a bounded horizontal block (e.g., A10:O10 or Q10:W10) without shifting side-by-side tables
    var cRow = Number(payload.row);
    var cStart = Number(payload.startCol || 1);
    var cCount = Number(payload.numCols || 1);
    for (var colOffset = 0; colOffset < cCount; colOffset++) {
      var cell = sheet.getRange(cRow, cStart + colOffset);
      if (!cell.getFormula()) {
        var dv = cell.getDataValidation();
        if (dv && dv.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.CHECKBOX) {
          cell.setValue(false);
        } else {
          cell.clearContent();
        }
      }
    }
    return { action: action, sheet: sheetName, row: cRow, startCol: cStart, numCols: cCount };
  }

  if (action === 'saveGenericRow') {
    var gStartCol = Number(payload.startCol || 1);
    var vals = Array.isArray(payload.values) ? payload.values : [];
    var gRow = payload.row
      ? Number(payload.row)
      : syncApi_findNextEmptyBlockRow_(sheet, Number(payload.minRow || 3), gStartCol, Math.max(vals.length, 1));

    for (var k = 0; k < vals.length; k++) {
      syncApi_writeSafeCell_(sheet, gRow, gStartCol + k, vals[k], false);
    }
    return { action: action, sheet: sheetName, row: gRow };
  }

  throw new Error('Action không hợp lệ: ' + action);
}

function syncApi_writeSafeCell_(sheet, row, col, value, allowOverwriteFormula) {
  var cell = sheet.getRange(row, col);
  if (!allowOverwriteFormula && cell.getFormula()) {
    return;
  }
  if (typeof value === 'boolean') {
    if (!cell.getDataValidation()) {
      cell.insertCheckboxes();
    }
    cell.setValue(value);
    return;
  }
  cell.setValue(syncApi_parseDateOrText_(value));
}

function syncApi_serializeSheet_(sheet) {
  var name = sheet.getName();
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();

  if (lastRow === 0 || lastCol === 0) {
    return {
      id: sheet.getSheetId(),
      title: name,
      hidden: sheet.isSheetHidden(),
      rows: []
    };
  }

  var range = sheet.getRange(1, 1, lastRow, lastCol);
  var rawValues = range.getValues();
  var displayValues = range.getDisplayValues();
  var richValues = null;

  // Extract embedded URLs cleanly on manageable ranges
  if (lastRow * lastCol <= 4500) {
    try {
      richValues = range.getRichTextValues();
    } catch (_) {
      richValues = null;
    }
  }

  var trimmedLastRow = 0;
  for (var r = lastRow - 1; r >= 0; r--) {
    var hasData = false;
    for (var c = 0; c < lastCol; c++) {
      var rv = rawValues[r][c];
      var dv = displayValues[r][c];
      if (typeof rv === 'boolean') {
        // Ignore trailing rows that only contain unchecked template checkboxes
        if (rv === true) { hasData = true; break; }
      } else if (dv !== '' && dv !== null && dv !== undefined) {
        hasData = true;
        break;
      }
    }
    if (hasData) {
      trimmedLastRow = r + 1;
      break;
    }
  }

  // Keep at least header rows on student tabs
  if (SYNC_API_STUDENT_TABS[name] && trimmedLastRow < 5) {
    trimmedLastRow = Math.min(lastRow, 5);
  }

  var outRows = [];
  for (var i = 0; i < trimmedLastRow; i++) {
    var rowArr = [];
    for (var j = 0; j < lastCol; j++) {
      var raw = rawValues[i][j];
      var disp = displayValues[i][j];
      if (typeof raw === 'boolean') {
        rowArr.push(raw);
      } else if (richValues && richValues[i] && richValues[i][j]) {
        var linkUrl = richValues[i][j].getLinkUrl();
        if (linkUrl && disp) {
          rowArr.push('[' + disp + '](' + linkUrl + ')');
        } else {
          rowArr.push(disp);
        }
      } else {
        rowArr.push(disp);
      }
    }
    outRows.push(rowArr);
  }

  return {
    id: sheet.getSheetId(),
    title: name,
    hidden: sheet.isSheetHidden(),
    rows: outRows
  };
}

function syncApi_findNextEmptyBlockRow_(sheet, startRow, startCol, numCols) {
  var lastRow = Math.max(sheet.getLastRow(), startRow);
  if (lastRow < startRow) return startRow;
  var vals = sheet.getRange(startRow, startCol, lastRow - startRow + 1, numCols).getDisplayValues();
  for (var i = 0; i < vals.length; i++) {
    var empty = true;
    for (var j = 0; j < vals[i].length; j++) {
      if (String(vals[i][j]).trim() !== '') {
        empty = false;
        break;
      }
    }
    if (empty) return startRow + i;
  }
  return lastRow + 1;
}

function syncApi_findNextChecklistRow_(sheet, startRow, startCol) {
  // Check unit + lesson title columns (first 2 cols of checklist block)
  return syncApi_findNextEmptyBlockRow_(sheet, startRow, startCol, 2);
}

function syncApi_parseDateOrText_(val) {
  if (val === null || val === undefined) return '';
  if (typeof val !== 'string') return val;
  var s = val.trim();
  // Match DD/MM/YY or DD/MM/YYYY
  var m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})$/);
  if (m) {
    var day = parseInt(m[1], 10);
    var month = parseInt(m[2], 10) - 1;
    var year = parseInt(m[3], 10);
    if (year < 100) year += 2000;
    var dt = new Date(year, month, day);
    if (!isNaN(dt.getTime())) return dt;
  }
  return val;
}

function syncApi_todayStr_() {
  var tz = Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh';
  return Utilities.formatDate(new Date(), tz, 'dd/MM/yy');
}

function syncApi_getSpreadsheet_() {
  try {
    var active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (_) {}
  return SpreadsheetApp.openById(SYNC_API_SPREADSHEET_ID);
}

function syncApi_parseBody_(e) {
  if (!e) return {};
  if (e.postData && e.postData.contents) {
    return JSON.parse(e.postData.contents);
  }
  if (e.parameter && e.parameter.payload) {
    return JSON.parse(e.parameter.payload);
  }
  return {};
}

function syncApi_jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

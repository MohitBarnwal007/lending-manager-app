// ============================================================================
// Google Apps Script Backend for Lending Business Manager (Free Cloud Sync)
// ============================================================================
// Setup (3 minutes, one-time):
// 1. Open https://sheets.google.com and create a new Sheet: "LENDING BUSINESS"
// 2. Click Extensions -> Apps Script
// 3. Delete existing code, paste this ENTIRE file, and Save (Ctrl+S)
// 4. Click Deploy -> New deployment -> Select type: Web app
//    - Description: Lending Sync v1
//    - Execute as: Me
//    - Who has access: Anyone
// 5. Authorize permissions, then copy the generated "/exec" Web App URL
// 6. Open your Lending Manager app -> History & Sync -> Paste URL -> Save
//    (Paste the same URL on both mobile & laptop for instant two-way sync!)
// ============================================================================

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dataSheet = ss.getSheetByName('_APP_DATA');
  let raw = '';
  if (dataSheet) {
    raw = dataSheet.getRange('A1').getValue() || '';
  }
  const output = raw ? raw : JSON.stringify({ empty: true });
  return ContentService
    .createTextOutput(output)
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const payload = JSON.parse(e.postData.contents);
    if (payload.action !== 'save' || !payload.state) {
      return jsonOut({ ok: false, error: 'Invalid request' });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. Store exact JSON state in hidden sheet for two-way sync
    let dataSheet = ss.getSheetByName('_APP_DATA');
    if (!dataSheet) {
      dataSheet = ss.insertSheet('_APP_DATA');
      dataSheet.hideSheet();
    }
    const updatedAt = new Date().toISOString();
    const jsonStr = JSON.stringify({ ok: true, updatedAt: updatedAt, state: payload.state });
    dataSheet.getRange('A1').setValue(jsonStr);

    // 2. Mirror clean readable Loans table into "Loans" tab
    let loanSheet = ss.getSheetByName('Loans');
    if (!loanSheet) loanSheet = ss.insertSheet('Loans');
    loanSheet.clear();
    const rows = [['DATE', 'NAME', 'LOAN ID', 'PRINCIPAL', 'ROI (MONTHLY %)', 'LAST SETTLED', 'STATUS', 'PHONE', 'NOTES']];
    const borrowers = payload.state.borrowers || {};
    (payload.state.loans || []).forEach(function (l) {
      const b = borrowers[(l.name || '').trim().toUpperCase()] || {};
      rows.push([
        l.date || '',
        l.name || '',
        l.loanId || '',
        Number(l.principal) || 0,
        Number(l.roi) || 0,
        l.lastSettled || '',
        l.status || 'active',
        b.phone || '',
        l.notes || ''
      ]);
    });
    loanSheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    loanSheet.getRange(1, 1, 1, rows[0].length).setFontWeight('bold');
    loanSheet.setFrozenRows(1);

    // 3. Mirror History log into "History" tab
    let histSheet = ss.getSheetByName('History');
    if (!histSheet) histSheet = ss.insertSheet('History');
    histSheet.clear();
    const hRows = [['TIMESTAMP', 'LOAN ID', 'NAME', 'TYPE', 'AMOUNT', 'MONTHS', 'NOTE']];
    (payload.state.history || []).forEach(function (h) {
      hRows.push([
        h.timestamp || '',
        h.loanId || '',
        h.name || '',
        h.type || '',
        Number(h.amount) || 0,
        h.months || '',
        h.note || ''
      ]);
    });
    histSheet.getRange(1, 1, hRows.length, hRows[0].length).setValues(hRows);
    histSheet.getRange(1, 1, 1, hRows[0].length).setFontWeight('bold');
    histSheet.setFrozenRows(1);

    return jsonOut({ ok: true, updatedAt: updatedAt, count: rows.length - 1 });
  } catch (err) {
    return jsonOut({ ok: false, error: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

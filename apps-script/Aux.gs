// Separate Apps Script project "Aux" (NOT a file inside the main project).
// Web app: Execute as Me, access Anyone. Handles update_bin and update_request_qty.
const SPREADSHEET_ID = '1TA4M1lIdYMIszomOP0A4xyJtilbvQPxOW8tEHk-F93g';

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
      const tp = String(data.part || '').trim().toUpperCase();
      if (data.action === 'update_bin') {
        const st = ss.getSheetByName('Stock');
        const bin = String(data.bin || '').trim().toUpperCase();
        if (!st || !bin || !tp) return out_({ ok: false, error: 'bad request' });
        const parts = st.getRange(4, 2, Math.max(1, st.getLastRow() - 3), 1).getValues();
        for (let i = 0; i < parts.length; i++) {
          if (String(parts[i][0] || '').trim().toUpperCase() === tp) {
            st.getRange(i + 4, 10).setValue(bin);
            return out_({ ok: true, updated: true });
          }
        }
        return out_({ ok: true, updated: false });
      }
      if (data.action === 'update_request_qty') {
        const rs = ss.getSheetByName('DDLB702_Requests');
        const q = Number(data.qty);
        if (!rs || !(q > 0) || !tp) return out_({ ok: false, error: 'bad request' });
        const rows = rs.getDataRange().getValues();
        for (let i = rows.length - 1; i >= 1; i--) {
          if (String(rows[i][2] || '').trim().toUpperCase() === tp &&
              String(rows[i][7] || '').toUpperCase().indexOf('RECEIVED') === -1) {
            rs.getRange(i + 1, 5).setValue(q);
            return out_({ ok: true, updated: true });
          }
        }
        return out_({ ok: true, updated: false });
      }
    } finally {
      try { lock.releaseLock(); } catch (x) {}
    }
  } catch (err) {}
  return out_({ ok: false, error: 'Unknown action' });
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

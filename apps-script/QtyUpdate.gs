// =====================================================================
// NEW FILE: in Apps Script click "+" -> Script -> name it  QtyUpdate
// Paste all of this. Then in Code.gs change ONE word:
//     function doPost(e) {      -->      function doPostMain_(e) {
// Save, then Deploy -> Manage deployments -> pencil -> New version -> Deploy
// =====================================================================
function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (data.action === 'update_request_qty') {
      const lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try {
        const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
        const reqSheet = ss.getSheetByName('DDLB702_Requests');
        const newQty = Number(data.qty);
        if (!reqSheet || !(newQty > 0)) return qtyJson_({ ok: false, error: 'bad request' });
        const rows = reqSheet.getDataRange().getValues();
        const tp = String(data.part || '').trim().toUpperCase();
        let updated = false;
        for (let i = rows.length - 1; i >= 1; i--) {
          if (String(rows[i][2] || '').trim().toUpperCase() === tp &&
              String(rows[i][7] || '').toUpperCase().indexOf('RECEIVED') === -1) {
            reqSheet.getRange(i + 1, 5).setValue(newQty); // column E = Qty
            updated = true;
            break;
          }
        }
        return qtyJson_({ ok: true, action: 'update_request_qty', updated: updated });
      } finally {
        try { lock.releaseLock(); } catch (x) {}
      }
    }
    if (data.action === 'update_bin') {
      const lock2 = LockService.getScriptLock();
      lock2.waitLock(20000);
      try {
        const st = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Stock');
        const bin = String(data.bin || '').trim().toUpperCase();
        if (!st || !bin) return qtyJson_({ ok: false, error: 'bad request' });
        const parts = st.getRange(4, 2, Math.max(1, st.getLastRow() - 3), 1).getValues();
        const tp2 = String(data.part || '').trim().toUpperCase();
        let done = false;
        for (let i = 0; i < parts.length; i++) {
          if (String(parts[i][0] || '').trim().toUpperCase() === tp2) { st.getRange(i + 4, 10).setValue(bin); done = true; break; }
        }
        return qtyJson_({ ok: true, action: 'update_bin', updated: done });
      } finally {
        try { lock2.releaseLock(); } catch (x) {}
      }
    }
  } catch (err) {
    // not our action / bad body: fall through to the normal handler
  }
  return doPostMain_(e); // everything else = your existing script
}

function qtyJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

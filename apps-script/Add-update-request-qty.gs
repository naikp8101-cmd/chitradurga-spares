// ---------------------------------------------------------------
// ADD THIS BLOCK in Chitradurga Apps Script (Code.gs), inside doPost,
// just ABOVE the line:   if (action === 'receive_request') {
// Then: Deploy -> Manage deployments -> pencil -> New version -> Deploy
// ---------------------------------------------------------------
    if (action === 'update_request_qty') {
      const reqSheet = ss.getSheetByName('DDLB702_Requests');
      const newQty = Number(data.qty);
      if (!reqSheet || !(newQty > 0)) return jsonResponse({ ok: false, error: 'bad request' });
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
      return jsonResponse({ ok: true, action: 'update_request_qty', updated: updated });
    }

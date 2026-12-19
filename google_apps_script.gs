// Google Apps Script for LOVE CAMBODIA (NGO) Accounting System
// 1. Open your Google Sheet -> Extensions -> Apps Script
// 2. Paste this entire code, click Save
// 3. Deploy -> New deployment -> Web app (Execute as: Me, Who has access: Anyone)
// 4. Copy the Web App URL into Settings -> Google Sheets in the accounting app

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var stateSheet = ss.getSheetByName('_SYS_STATE');
  if (!stateSheet) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, empty: true }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  var json = stateSheet.getRange('A1').getValue() || '{}';
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. Save full JSON state in _SYS_STATE
    var stateSheet = ss.getSheetByName('_SYS_STATE') || ss.insertSheet('_SYS_STATE');
    stateSheet.clear();
    stateSheet.getRange('A1').setValue(JSON.stringify(payload));
    stateSheet.getRange('A2').setValue('Last Synced: ' + new Date().toISOString());

    // 2. Write readable Transactions sheet
    writeTableSheet_(ss, 'Transactions',
      ['Date', 'Invoice No', 'Type', 'Project', 'Debit', 'Credit', 'Amount', 'Description'],
      (payload.transactions || []).map(function(tx) {
        var dr = Array.isArray(tx.items) ? tx.items.filter(function(i){return i.type==='Dr';}).map(function(i){return i.accCode;}).join(', ') : (tx.debitAcc || '');
        var cr = Array.isArray(tx.items) ? tx.items.filter(function(i){return i.type==='Cr';}).map(function(i){return i.accCode;}).join(', ') : (tx.creditAcc || '');
        return [tx.date || '', tx.invoiceNo || '', tx.type || '', tx.project || '', dr, cr, Number(tx.amount || 0), tx.desc || ''];
      })
    );

    // 3. Write readable ChartOfAccounts sheet
    writeTableSheet_(ss, 'ChartOfAccounts',
      ['Code', 'Name', 'Type', 'Debit', 'Credit'],
      (payload.coaData || []).map(function(c) {
        return [c.code, c.name, c.type, Number(c.debit || 0), Number(c.credit || 0)];
      })
    );

    // 4. Write readable Projects sheet
    writeTableSheet_(ss, 'Projects',
      ['Code', 'Name', 'Location', 'Status', 'Description'],
      (payload.projects || []).map(function(p, idx) {
        if (typeof p === 'string') return ['PRJ-' + (idx + 1), p, '', 'Active', ''];
        return [p.code || '', p.name || '', p.location || '', p.status || 'Active', p.description || ''];
      })
    );

    // 5. Write readable Donors & Suppliers
    writeTableSheet_(ss, 'Donors',
      ['Code', 'Name', 'Phone', 'Address', 'Balance'],
      (payload.customers || []).map(function(c) { return [c.code, c.name, c.phone || '', c.address || '', Number(c.balance || 0)]; })
    );
    writeTableSheet_(ss, 'Suppliers',
      ['Code', 'Name', 'Phone', 'Address', 'Balance'],
      (payload.suppliers || []).map(function(s) { return [s.code, s.name, s.phone || '', s.address || '', Number(s.balance || 0)]; })
    );

    return ContentService.createTextOutput(JSON.stringify({ ok: true, syncedAt: new Date().toISOString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function writeTableSheet_(ss, name, headers, rows) {
  var sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  sheet.clear();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }
}

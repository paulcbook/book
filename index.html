// Google Apps Script: paste into Extensions > Apps Script of your Google Sheet.
const HEADERS = ['Order ID', 'Time', 'Status', 'Name', 'Email', 'Address', 'Postal code', 'City', 'Country',
                 'Total EUR', 'BTC amount', 'BTC address', 'Transaction ID'];

// Stops spreadsheet formulas from being injected through form fields.
const clean = v => {
  v = String(v == null ? '' : v).slice(0, 150);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
};

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const sh = SpreadsheetApp.getActiveSheet();
    if (sh.getLastRow() === 0) sh.appendRow(HEADERS);

    if (d.type === 'paid') {
      const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
      for (let i = 1; i < ids.length; i++) {
        if (ids[i][0] === d.orderId) {
          sh.getRange(i + 1, 3).setValue('Buyer says paid');
          sh.getRange(i + 1, 13).setValue(clean(d.txid));
          break;
        }
      }
    } else if (d.type === 'order') {
      sh.appendRow([clean(d.orderId), new Date(), 'Awaiting payment', clean(d.name), clean(d.email),
                    clean(d.address), clean(d.zip), clean(d.city), clean(d.country),
                    Number(d.total) || 0, clean(d.btc), clean(d.btcAddress), '']);
    }
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

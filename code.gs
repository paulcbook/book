// Paste into Extensions > Apps Script of your Google Sheet, then deploy as a Web app (Anyone can access).
const OWNER = {
  btcAddress: 'YOUR_BITCOIN_ADDRESS',  // same address as in index.html
  bookEUR: 35,
  shipEUR: 22,
  cardTolerance: 0.85,                 // card payments: accept a Bitcoin amount of at least 85% of the price (card fees)
  minConfirmations: 1,                 // 0 = accept as soon as the payment is seen (riskier)
  bookName: 'PAUL C BOOK'
};
const HEADERS = ['Order ID', 'Time', 'Status', 'Name', 'Email', 'Phone', 'Street', 'Number', 'Postal code', 'City',
                 'Region', 'Country', 'Books', 'Total shown', 'Currency', 'Total EUR', 'Sats paid', 'Transaction ID'];

const clean = v => { v = String(v == null ? '' : v).slice(0, 150); return /^[=+\-@]/.test(v) ? "'" + v : v; };
const json = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const get = url => UrlFetchApp.fetch(url, { muteHttpExceptions: true }).getContentText();

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const qty = Math.floor(Number(d.qty)), sats = Math.floor(Number(d.sats));
    if (!(qty >= 1 && qty <= 10) || !(sats > 0) || !/^[^@\s]+@[^@\s]+\.[A-Za-z]{2,}$/.test(String(d.email))) return json({ error: 'invalid' });

    const sh = SpreadsheetApp.getActiveSheet();
    if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
    const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues() : [];
    if (rows.some(r => r[0] === d.orderId)) return json({ paid: true });   // already processed

    // The price is worked out here, not taken from the browser.
    const eur = qty * (OWNER.bookEUR + OWNER.shipEUR);
    const rate = Number(JSON.parse(get('https://api.coinbase.com/v2/prices/BTC-EUR/spot')).data.amount);
    const card = d.method !== 'btc';
    if (!card && !(sats >= Math.floor(eur / rate * 1e8 * 0.97))) return json({ error: 'amount too low' });
    const minCard = Math.floor(eur / rate * 1e8 * OWNER.cardTolerance);

    // Look for a payment of exactly that many satoshis to your address.
    const used = new Set(rows.map(r => r[17]));
    const tip = Number(get('https://mempool.space/api/blocks/tip/height'));
    const txs = JSON.parse(get('https://mempool.space/api/address/' + OWNER.btcAddress + '/txs'));
    let txid = null, got = 0, pending = false;
    for (const t of txs) {
      if (used.has(t.txid)) continue;
      const out = t.vout.find(o => o.scriptpubkey_address === OWNER.btcAddress && (card ? o.value >= minCard : o.value === sats));
      if (!out) continue;
      if (t.status.confirmed && t.status.block_time * 1000 < Number(d.createdAt) - 300000) continue;
      const conf = t.status.confirmed ? tip - t.status.block_height + 1 : 0;
      if (conf >= OWNER.minConfirmations) { txid = t.txid; got = out.value; break; }
      pending = true;
    }
    if (!txid) return json({ paid: false, pending: pending });

    sh.appendRow([clean(d.orderId), new Date(), card ? 'Paid (card)' : 'Paid (bitcoin)', clean(d.name), clean(d.email), clean(d.phone), clean(d.street),
                  clean(d.number), clean(d.zip), clean(d.city), clean(d.region), clean(d.country), qty,
                  Number(d.shownTotal) || 0, clean(d.currency), eur, got, txid]);

    MailApp.sendEmail(String(d.email), 'Your ' + OWNER.bookName + ' order is paid (' + d.orderId + ')',
      'Hi ' + String(d.name).slice(0, 100) + ',\n\nThank you! We received your payment for ' + qty + ' x ' + OWNER.bookName + '.\n\n' +
      'Order number: ' + d.orderId + '\n' +
      'Total: ' + d.shownTotal + ' ' + d.currency + '\n\n' +
      'Shipping to:\n' + [d.street + ' ' + d.number, d.zip + ' ' + d.city, d.region, d.country].filter(String).join('\n') + '\n\n' +
      'Your book is printed and shipped from South Korea. Your country may charge import VAT or customs on delivery.\n');
    return json({ paid: true });
  } finally {
    lock.releaseLock();
  }
}

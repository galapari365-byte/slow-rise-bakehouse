/**
 * Slow Rise Bakehouse: orders, live stock and reminder list.
 *
 * One-time setup (on a computer, about 3 minutes):
 * 1. Open the "Slow Rise Bakehouse orders" Google Sheet.
 * 2. Extensions > Apps Script. Delete what's there, paste this whole file, Save.
 * 3. Deploy > New deployment > type "Web app".
 *    Execute as: Me. Who has access: Anyone. Deploy, and allow access.
 * 4. Copy the Web app URL into ORDER_URL at the top of the script in index.html.
 *
 * Each week, change the numbers in the "Stock" tab to how many you'll bake.
 * Cancel an order by ticking "Cancelled?": its items go back on sale.
 */

const BAKERY_NAME = 'Slow Rise Bakehouse';
const OWNER_EMAIL = '';           // '' = the Google account that owns this Sheet
const DEFAULT_STOCK = [           // used only to create the Stock tab the first time
  ['boule', 'Classic sourdough boule', 12],
  ['flav', 'Flavour of the week', 6],
  ['foc', 'Sourdough focaccia', 4],
  ['pav', 'Soft pull-apart dinner rolls', 6],
  ['bun', 'Sourdough burger buns', 6],
];
const HEADERS = ['Received', 'Order no.', 'Bake day', 'Bake key', 'Name', 'Phone', 'Email',
  'Pickup or delivery', 'Address', 'Postal code', 'Items', 'Subtotal', 'Delivery', 'Total',
  'Payment', 'Allergies or notes', 'Paid?', 'Handed over?', 'Cancelled?', 'Item data'];

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'stock') return json_({ ok: true, left: left_(p.bake) });
  return json_({ ok: true, message: 'Order receiver is running.' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const o = JSON.parse(e.postData.contents);
    if (o.action === 'remind') {
      sheet_('Reminders', ['Signed up', 'Email']).appendRow([new Date(), o.email]);
      return json_({ ok: true });
    }
    // order: check stock first
    const left = left_(o.bakeKey);
    const want = {};
    (o.items || []).forEach(i => want[i.id] = (want[i.id] || 0) + Number(i.qty));
    const short = Object.keys(want).filter(id => (left[id] || 0) < want[id]);
    if (short.length) {
      const names = stockRows_().filter(r => short.indexOf(r[0]) > -1).map(r => r[1]);
      return json_({ ok: false, soldOut: names, left: left });
    }
    const items = o.items.map(i => i.qty + ' x ' + i.name).join('\n');
    const sh = orders_();
    sh.appendRow([new Date(), o.orderNo, o.bakeDay, o.bakeKey, o.name, "'" + o.phone, o.email,
      o.delivery ? 'Delivery' : 'Pickup', o.address || '', o.postalCode || '', items,
      o.subtotal, o.deliveryFee, o.total, o.pay === 'cash' ? 'Cash' : 'e-Transfer',
      o.notes || '', false, false, false, JSON.stringify(want)]);
    sh.getRange(sh.getLastRow(), 17, 1, 3).insertCheckboxes();
    Object.keys(want).forEach(id => left[id] -= want[id]);
    try { emails_(o, items); } catch (err) { /* order is saved even if email fails */ }
    return json_({ ok: true, left: left });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function stockRows_() {
  const sh = sheet_('Stock', ['Item id', 'Item', 'Baking this week']);
  if (sh.getLastRow() < 2) sh.getRange(2, 1, DEFAULT_STOCK.length, 3).setValues(DEFAULT_STOCK);
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
}

function left_(bakeKey) {
  const left = {};
  stockRows_().forEach(r => { if (r[0]) left[r[0]] = Number(r[2]) || 0; });
  const sh = orders_();
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues().forEach(r => {
      if (String(r[3]) !== String(bakeKey) || r[18] === true) return;
      try {
        const d = JSON.parse(r[19] || '{}');
        Object.keys(d).forEach(id => { if (id in left) left[id] -= d[id]; });
      } catch (err) {}
    });
  }
  Object.keys(left).forEach(id => left[id] = Math.max(0, left[id]));
  return left;
}

function orders_() { return sheet_('Orders', HEADERS); }

function sheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sh;
}

function emails_(o, items) {
  const money = n => '$' + Number(n).toFixed(2);
  const owner = OWNER_EMAIL || Session.getEffectiveUser().getEmail();
  const hand = o.delivery
    ? 'Delivery to ' + o.address + ', ' + o.postalCode + ' on ' + o.bakeDay + ', 12 to 6 PM.'
    : 'Pickup on ' + o.bakeDay + ', 2 to 4 PM. We will text you the address.';
  const pay = o.pay === 'cash'
    ? 'Payment: ' + money(o.total) + ' in cash at handover.'
    : 'Payment: please send ' + money(o.total) + ' by Interac e-Transfer to ' + o.etransferTo +
      ' with "' + o.orderNo + '" in the message, by ' + o.payBy + ', 8 PM.';
  if (o.email) MailApp.sendEmail({ to: o.email, replyTo: owner, name: BAKERY_NAME,
    subject: BAKERY_NAME + ' order ' + o.orderNo,
    body: 'Hi ' + o.name + ',\n\nThanks for your pre-order ' + o.orderNo + '.\n\n' + items +
      '\n\nTotal: ' + money(o.total) + '\n' + hand + '\n' + pay +
      '\n\nReply to this email to change anything before orders close.\n\n' + BAKERY_NAME });
  MailApp.sendEmail({ to: owner, name: BAKERY_NAME + ' website',
    subject: 'New order ' + o.orderNo + ' from ' + o.name + ' (' + money(o.total) + ')',
    body: o.name + ', ' + o.phone + ', ' + o.email + '\n\n' + items + '\n\n' + hand + '\n' +
      (o.pay === 'cash' ? 'Cash' : 'e-Transfer') + '\nNotes: ' + (o.notes || 'none') });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

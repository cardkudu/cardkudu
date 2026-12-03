/**
 * Card Kudu Christmas Drop order receiver.
 * Writes every Christmas Drop order into the "Christmas drop web orders" sheet:
 * https://docs.google.com/spreadsheets/d/1ivcaT5SFPXQdW-Y_oN-tti4FIXLfsekbNIOPgna3vAI/edit
 *
 * Setup (one time):
 * 1. Open the sheet above > Extensions > Apps Script. Paste this whole file in and save.
 * 2. Deploy > New deployment > type "Web app". Execute as: Me. Who has access: Anyone.
 * 3. Authorise when Google asks, then copy the Web App URL (ends in /exec).
 * 4. Paste that URL into ORDER_ENDPOINT in christmas.html.
 * Test: open the /exec URL in a browser; it should say the receiver is live.
 */
const SPREADSHEET_ID = '1ivcaT5SFPXQdW-Y_oN-tti4FIXLfsekbNIOPgna3vAI';

const HEADERS = [
  'Order ID', 'Submitted At', 'Status', 'Full Name', 'WhatsApp', 'Email', 'Contact Number',
  'Street', 'Unit', 'City', 'District', 'Country', 'Delivery Instructions',
  'Items', 'Total Quantity', 'Subtotal (Rs.)', 'Delivery Charge (Rs.)', 'Order Total (Rs.)'
];

function getSheet_() {
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheets()[0]; // first tab of the sheet
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#8B1C2C').setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const c = data.customer || {};
    if (!c.fullName || !(data.items || []).length) throw new Error('Missing customer name or items');

    const sheet = getSheet_();
    const orderId = 'XMAS-' + String(Math.max(sheet.getLastRow(), 1)).padStart(4, '0');
    const itemText = (data.items || []).map(x =>
      `${x.title} | Size ${x.size} | Qty ${x.quantity} | Rs. ${x.lineTotal}`
    ).join('\n');

    sheet.appendRow([
      orderId, new Date(), 'New',
      c.fullName || '', "'" + (c.whatsapp || ''), c.email || '', "'" + (c.contact || ''),
      c.street || '', c.unit || '', c.city || '', c.district || '', c.country || 'Sri Lanka',
      c.deliveryNotes || '', itemText,
      Number(data.quantity) || 0, Number(data.subtotal) || 0, Number(data.delivery) || 0, Number(data.total) || 0
    ]);
    return json_({ ok: true, orderId: orderId });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function doGet() {
  return json_({ ok: true, message: 'Card Kudu Christmas Drop order receiver is live.' });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

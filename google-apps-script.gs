// Google Apps Script – استقبال طلبات RDC-QENA: يحفظها في Google Sheets ويرسلها لإيميلك فورًا
const EMAIL = 'salemvalley02@gmail.com';
const KEY = 'ضع-هنا-مفتاح-سري-طويل'; // غيّره؛ هو نفسه الذي تكتبه في لوحة المسؤول

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('Requests');
  if (!s) { s = ss.insertSheet('Requests'); s.appendRow(['id', 'date', 'n', 'm', 'p', 't', 'd']); }
  return s;
}
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  sheet_().appendRow([d.id, d.date, d.n, d.m, d.p, d.t, d.d]);
  MailApp.sendEmail(EMAIL, 'طلب جديد ' + d.id + ' – ' + d.t,
    'رقم الطلب: ' + d.id + '\nالاسم: ' + d.n + '\nالبريد: ' + d.m + '\nالهاتف: ' + d.p +
    '\nالنوع: ' + d.t + '\n\nالتفاصيل:\n' + d.d);
  return ContentService.createTextOutput('ok');
}
function doGet(e) {
  const out = ContentService.createTextOutput().setMimeType(ContentService.MimeType.JSON);
  if (!e.parameter.key || e.parameter.key !== KEY) return out.setContent(JSON.stringify({ error: 'forbidden' }));
  const v = sheet_().getDataRange().getValues(), h = v.shift();
  const rows = v.map(r => { const o = {}; h.forEach((k, i) => o[k] = String(r[i])); return o; }).reverse();
  return out.setContent(JSON.stringify({ rows: rows }));
}

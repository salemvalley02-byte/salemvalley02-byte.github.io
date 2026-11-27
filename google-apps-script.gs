// Google Apps Script – استقبال طلبات RDC-QENA وتخزينها في Google Sheets
// غيّر قيمة KEY إلى كلمة سر طويلة من اختيارك (هي نفسها التي ستكتبها في لوحة المسؤول)
const KEY = 'ضع-هنا-مفتاح-سري-طويل';

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('Requests');
  if (!s) {
    s = ss.insertSheet('Requests');
    s.appendRow(['id', 'date', 'n', 'm', 'p', 't', 'd']);
  }
  return s;
}
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  sheet_().appendRow([d.id, d.date, d.n, d.m, d.p, d.t, d.d]);
  return ContentService.createTextOutput('ok');
}
function doGet(e) {
  const out = ContentService.createTextOutput().setMimeType(ContentService.MimeType.JSON);
  if (!e.parameter.key || e.parameter.key !== KEY) return out.setContent(JSON.stringify({ error: 'forbidden' }));
  const v = sheet_().getDataRange().getValues(), h = v.shift();
  const rows = v.map(r => { const o = {}; h.forEach((k, i) => o[k] = String(r[i])); return o; }).reverse();
  return out.setContent(JSON.stringify({ rows: rows }));
}

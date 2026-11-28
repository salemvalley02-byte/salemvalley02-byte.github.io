// Google Apps Script – RDC-QENA: طلبات الخدمة + حسابات المستخدمين الجديدة
const EMAIL = 'salemvalley02@gmail.com';
const KEY = 'ضع-هنا-مفتاح-سري-طويل'; // غيّره؛ هو نفسه الذي تكتبه في لوحة المسؤول

function sh_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); }
  return s;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doPost(e) {
  const d = JSON.parse(e.postData.contents);

  // إضافة مستخدم (للمسؤول فقط: يتطلب المفتاح)
  if (d.a === 'addUser') {
    if (d.key !== KEY) return json_({ ok: false, error: 'forbidden' });
    const u = d.user;
    sh_('Users', ['u', 'g', 'h', 'rec']).appendRow([u.u, u.g, u.h, JSON.stringify(u)]);
    return json_({ ok: true });
  }
  // رفع ملف إلى Google Drive (للمسؤول فقط)
  if (d.a === 'upload') {
    if (d.key !== KEY) return json_({ ok: false });
    const it = DriveApp.getFoldersByName('RDC-QENA Files');
    const folder = it.hasNext() ? it.next() : DriveApp.createFolder('RDC-QENA Files');
    const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(d.data), d.mime || 'application/octet-stream', d.u + '-' + d.name));
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return json_({ ok: true, url: f.getUrl() });
  }
  // حفظ ملفات وملاحظات الطالب (للمسؤول فقط)
  if (d.a === 'addAttach') {
    if (d.key !== KEY) return json_({ ok: false });
    const s = sh_('Attach', ['u', 'item']);
    d.items.forEach(i => s.appendRow([d.u, JSON.stringify(i)]));
    return json_({ ok: true });
  }
  // قراءة ملفات وملاحظات الطالب
  if (d.a === 'attach') {
    const v = sh_('Attach', ['u', 'item']).getDataRange().getValues();
    return json_({ items: v.filter((r, i) => i > 0 && r[0] === d.u).map(r => JSON.parse(r[1])) });
  }
  // تسجيل دخول مستخدم أُنشئ من لوحة المسؤول
  if (d.a === 'login') {
    const rows = sh_('Users', ['u', 'g', 'h', 'rec']).getDataRange().getValues();
    for (let i = rows.length - 1; i > 0; i--) {
      if (rows[i][0] === d.u && rows[i][1] === d.g && rows[i][2] === d.h) return json_({ ok: true, rec: JSON.parse(rows[i][3]) });
    }
    return json_({ ok: false });
  }
  // طلب خدمة
  const s = sh_('Requests', ['id', 'date', 'n', 'm', 'p', 't', 'd']);
  s.appendRow([d.id, d.date, d.n, d.m, d.p, d.t, d.d]);
  MailApp.sendEmail(EMAIL, 'طلب جديد ' + d.id + ' – ' + d.t,
    'رقم الطلب: ' + d.id + '\nالاسم: ' + d.n + '\nالبريد: ' + d.m + '\nالهاتف: ' + d.p +
    '\nالنوع: ' + d.t + '\n\nالتفاصيل:\n' + d.d);
  return ContentService.createTextOutput('ok');
}

function doGet(e) {
  if (!e.parameter.key || e.parameter.key !== KEY) return json_({ error: 'forbidden' });
  const v = sh_('Requests', ['id', 'date', 'n', 'm', 'p', 't', 'd']).getDataRange().getValues(), h = v.shift();
  const rows = v.map(r => { const o = {}; h.forEach((k, i) => o[k] = String(r[i])); return o; }).reverse();
  return json_({ rows: rows });
}

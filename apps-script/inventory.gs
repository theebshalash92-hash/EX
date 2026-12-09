// كود جوجل شيت لبرنامج تواريخ الانتهاء
// يحفظ المواد في ورقة اسمها "المخزون" (تنشأ تلقائياً)

const SHEET_NAME = 'المخزون';
const HEADERS = ['id', 'الباركود', 'اسم الصنف', 'القسم', 'مكان التخزين', 'الكمية', 'تاريخ الانتهاء', 'وقت الإضافة', 'وقت الحذف', 'حذفها'];

function doGet() {
  return respond_(function () {});
}

function doPost(e) {
  return respond_(function (sheet) {
    const data = JSON.parse(e.postData.contents);
    if (data.action === 'add') addItems_(sheet, data.items);
    else if (data.action === 'delete') deleteItem_(sheet, data.id, data.user);
    else throw new Error('unknown action');
  });
}

function respond_(work) {
  const lock = LockService.getScriptLock();
  let result;
  try {
    lock.waitLock(20000);
    const sheet = getSheet_();
    work(sheet);
    SpreadsheetApp.flush();
    result = { ok: true, items: listItems_(sheet) };
  } catch (err) {
    result = { ok: false, error: String(err) };
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function rows_(sheet) {
  return sheet.getDataRange().getDisplayValues().slice(1);
}

// يمنع تنفيذ النص كمعادلة، ويحافظ على أصفار الباركود
function text_(v) {
  return "'" + String(v == null ? '' : v);
}

function addItems_(sheet, items) {
  const existing = new Set(rows_(sheet).map(function (r) { return r[0]; }));
  items.forEach(function (i) {
    if (!i.id || !i.name || !i.expiryDate) throw new Error('missing fields');
    if (existing.has(i.id)) return;
    sheet.appendRow([text_(i.id), text_(i.barcode), text_(i.name), text_(i.department),
      text_(i.location), Number(i.quantity) || 0, text_(i.expiryDate), new Date(), '', '']);
    existing.add(i.id);
  });
}

// الحذف لا يمسح السطر، فقط يعلّمه كمحذوف
function deleteItem_(sheet, id, user) {
  const index = rows_(sheet).findIndex(function (r) { return r[0] === id; });
  if (index === -1) throw new Error('not found');
  sheet.getRange(index + 2, 9, 1, 2).setValues([[new Date(), text_(user)]]);
}

function listItems_(sheet) {
  return rows_(sheet)
    .filter(function (r) { return r[0] && !r[8]; })
    .map(function (r) {
      return { id: r[0], barcode: r[1], name: r[2], department: r[3], location: r[4], quantity: Number(r[5]), expiryDate: r[6] };
    });
}

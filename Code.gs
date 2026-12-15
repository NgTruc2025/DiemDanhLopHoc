/**
 * Điểm danh QR + quản lý lớp — Apps Script nhận dữ liệu từ web GitHub Pages.
 * Dán toàn bộ mã này vào Tiện ích mở rộng > Apps Script của Google Sheet,
 * rồi Triển khai > Ứng dụng web (quyền truy cập: Bất kỳ ai).
 */

function doGet(e) {
  return jsonOut_({ ok: true, message: 'OK - Web App diem danh dang hoat dong', time: new Date().toISOString() });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var payload = JSON.parse(e.postData.contents);
    var records = payload.records || [];
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var done = 0;
    for (var i = 0; i < records.length; i++) {
      upsertRecord_(ss, records[i]);
      done++;
    }
    return jsonOut_({ ok: true, received: done });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

var SHEETS_ = {
  attendance: { name: 'DiemDanh',
    headers: ['MaBanGhi','Ngay','Lop','MaHocSinh','HoTen','TrangThai','GioDiemDanh','GhiChuBuoi','CapNhatLuc'],
    row: function (r) { var d = r.data; return [r.id, d.date, d.className, d.code, d.name, d.status, d.time, d.note, r.ts]; } },
  student: { name: 'HocSinh',
    headers: ['MaBanGhi','MaHocSinh','HoTen','Lop','CapNhatLuc'],
    row: function (r) { var d = r.data; return [r.id, d.code, d.name, d.className, r.ts]; } },
  class: { name: 'LopHoc',
    headers: ['MaBanGhi','TenLop','CapNhatLuc'],
    row: function (r) { var d = r.data; return [r.id, d.name, r.ts]; } }
};

function upsertRecord_(ss, record) {
  var cfg = SHEETS_[record.type];
  if (!cfg) return;
  var sheet = ss.getSheetByName(cfg.name);
  if (!sheet) {
    sheet = ss.insertSheet(cfg.name);
    sheet.appendRow(cfg.headers);
    sheet.setFrozenRows(1);
  }
  var values = cfg.row(record);
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (ids[i][0] === record.id) {
        sheet.getRange(i + 2, 1, 1, values.length).setValues([values]);
        return; // da co: cap nhat dong cu, khong ghi trung
      }
    }
  }
  sheet.appendRow(values);
}

/**
 * Máy chủ lưu dữ liệu cho trang "Biên bản coi kiểm tra" (thuyetdung-dev.github.io/bien-ban-coi-kiem-tra)
 * Dữ liệu mỗi buổi thi (người gác thay, thư ký, sĩ số, bốc thăm, đổi phòng, kiểm đếm…) lưu thành 1 dòng
 * trong trang tính "DuLieu" của Google Sheet chứa đoạn mã này.
 *
 * Cài đặt (làm 1 lần): Tiện ích mở rộng → Apps Script → dán đoạn mã → Triển khai → Tùy chọn triển khai mới
 *   → Loại: Ứng dụng web; Thực thi với tư cách: Tôi; Người có quyền truy cập: Bất kỳ ai → Triển khai.
 * Sao chép "URL ứng dụng web" dán vào tệp du-lieu/dong-bo.js của trang.
 */
const MA_DONG_BO = 'pdl-d996e278cbda'; // phải giống "ma" trong du-lieu/dong-bo.js
const TEN_TRANG = 'DuLieu';

function doGet(e) {
  return xuLy_(e && e.parameter ? e.parameter : {});
}
function doPost(e) {
  let p = {};
  try {
    p = JSON.parse(e.postData.contents);
  } catch (err) {}
  return xuLy_(p);
}

function traVe_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function trang_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TEN_TRANG);
  if (!sh) {
    sh = ss.insertSheet(TEN_TRANG);
    sh.appendRow(['Buổi (khóa)', 'Dữ liệu (JSON)', 'Lưu lúc (ms)', 'Lưu lúc', 'Người lưu']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function timDong_(sh, key) {
  const n = sh.getLastRow();
  if (n < 2) return 0;
  const keys = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < keys.length; i++) if (String(keys[i][0]) === key) return i + 2;
  return 0;
}

function xuLy_(p) {
  if (String(p.ma || '') !== MA_DONG_BO) return traVe_({ ok: false, err: 'sai-ma' });
  const sh = trang_();
  const key = String(p.key || '');
  if (p.action === 'ping') return traVe_({ ok: true });
  if (p.action === 'get') {
    const r = key ? timDong_(sh, key) : 0;
    if (!r) return traVe_({ ok: true, found: false });
    const v = sh.getRange(r, 1, 1, 5).getValues()[0];
    let data = null;
    try {
      data = JSON.parse(v[1]);
    } catch (err) {}
    return traVe_({ ok: true, found: true, data: data, at: Number(v[2]) || 0, by: v[4] || '' });
  }
  if (p.action === 'set') {
    if (!key) return traVe_({ ok: false, err: 'thieu-khoa' });
    const json = JSON.stringify(p.data || {});
    if (json.length > 45000) return traVe_({ ok: false, err: 'qua-lon' });
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const at = Date.now();
      const row = [key, json, at, new Date(at), String(p.by || '').slice(0, 80)];
      const r = timDong_(sh, key);
      if (r) sh.getRange(r, 1, 1, 5).setValues([row]);
      else sh.appendRow(row);
      return traVe_({ ok: true, at: at });
    } finally {
      lock.releaseLock();
    }
  }
  return traVe_({ ok: false, err: 'sai-lenh' });
}

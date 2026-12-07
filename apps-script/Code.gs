/**
 * Thiệp mời Tất niên 2026 — Mini Hippo
 * Web app Google Apps Script: hiển thị thiệp (Index.html) và ghi xác nhận vào Google Sheet.
 */

// Sheet nhận xác nhận. Để trống ('') nếu script được tạo từ chính sheet đó (Tiện ích mở rộng > Apps Script).
const SHEET_ID = '1TjdT7rDwIetYuSXgmydyPMFQ3i-CpGNd4jLJSKPTVPE'; // RSVP Tất niên 2026 - Mini Hippo
const TAB_NAME = 'RSVP TẤT NIÊN';
const HEADERS = ['Thời gian', 'Họ tên', 'Phòng ban', 'Team / Bộ phận', 'Số điện thoại', 'Tham dự', 'Ghi chú', 'Lời chúc'];

// API cho thiệp chạy trên Vercel: POST {action:'submit', data:{...}} hoặc {action:'stats'}
function doPost(e) {
  let out;
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const stats = body.action === 'submit' ? submitRsvp(body.data) : getStats();
    out = { ok: true, stats: stats };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// Mở link /exec trên trình duyệt: hiện thiệp nếu dự án có file Index, nếu không thì báo API đang chạy
function doGet() {
  try {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Thiệp mời Tất niên 2026 · Mini Hippo')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return ContentService.createTextOutput('API thiệp Tất niên 2026 đang chạy.');
  }
}

function sheet_() {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TAB_NAME);
  if (!sh) {
    sh = ss.insertSheet(TAB_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#1e3a9e').setFontColor('#ffffff');
    sh.getRange('E:E').setNumberFormat('@'); // giữ số 0 đầu SĐT
  }
  return sh;
}

// Chặn chuỗi bị Sheets hiểu thành công thức
function clean_(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max || 200);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function submitRsvp(d) {
  d = d || {};
  const name = clean_(d.name, 60);
  const phone = String(d.phone || '').replace(/[^\d+]/g, '');
  const attend = d.attend === 'Không tham dự' ? 'Không tham dự' : 'Tham dự';
  if (!name) throw new Error('Thiếu họ tên');
  if (!/^\+?\d{9,12}$/.test(phone)) throw new Error('Số điện thoại chưa đúng');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const row = [new Date(), name, clean_(d.dept, 40), clean_(d.team, 60), "'" + phone, attend,  // dấu ' giữ số 0 đầu SĐT
                  clean_(d.note, 200), clean_(d.wish, 300)];
    // Cùng SĐT gửi lại = cập nhật dòng cũ, không tạo trùng
    const last = sh.getLastRow();
    let at = 0;
    if (last > 1) {
      const phones = sh.getRange(2, 5, last - 1, 1).getDisplayValues();
      const i = phones.findIndex(r => r[0] === phone);
      if (i > -1) at = i + 2;
    }
    if (at) sh.getRange(at, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
  } finally {
    lock.releaseLock();
  }
  return getStats();
}

function getStats() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return { yes: 0, no: 0, wishes: [] };
  const v = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const yes = v.filter(r => r[5] === 'Tham dự').length;
  // 40 lời chúc mới nhất, chỉ gửi tên + lời chúc (không gửi SĐT)
  const wishes = v.filter(r => String(r[7]).trim())
    .sort((a, b) => new Date(b[0]) - new Date(a[0]))
    .slice(0, 40)
    .map(r => ({ name: String(r[1]).replace(/^'/, ''), wish: String(r[7]).replace(/^'/, '') }));
  return { yes: yes, no: v.length - yes, wishes: wishes };
}

/**
 * Thiệp mời Tất niên 2026 — Mini Hippo
 * Web app Google Apps Script: hiển thị thiệp (Index.html) và ghi xác nhận vào Google Sheet.
 */

// Sheet nhận xác nhận. Để trống ('') nếu script được tạo từ chính sheet đó (Tiện ích mở rộng > Apps Script).
const SHEET_ID = '1TjdT7rDwIetYuSXgmydyPMFQ3i-CpGNd4jLJSKPTVPE'; // RSVP Tất niên 2026 - Mini Hippo
const TAB_NAME = 'RSVP TẤT NIÊN';
const HEADERS = ['Thời gian', 'Họ tên', 'Phòng ban', 'Team / Bộ phận', 'Số điện thoại', 'Tham dự', 'Ghi chú', 'Lời chúc', 'Ảnh chân dung', 'Ẩn ảnh trên thiệp', 'ID ảnh hiển thị'];
const PHOTO_FOLDER_ID = '1SvVRXYnhjkDCR4PJj02i7yIAypDaiUTL'; // thư mục "Ảnh chân dung - Tất niên 2026" trên Drive
const PHOTO_FOLDER = 'Ảnh chân dung - Tất niên 2026';       // dùng khi không mở được thư mục theo ID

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
  // Sheet cũ chưa có cột Ảnh chân dung thì thêm vào
  if (sh.getMaxColumns() < HEADERS.length) sh.insertColumnsAfter(sh.getMaxColumns(), HEADERS.length - sh.getMaxColumns());
  const head = sh.getRange(1, 1, 1, HEADERS.length);
  if (head.getValues()[0].join('|') !== HEADERS.join('|')) {
    head.setValues([HEADERS]).setFontWeight('bold').setBackground('#7d0f1c').setFontColor('#ffffff');
    sh.setColumnWidth(9, 320);
    const n = lastRow_(sh);
    if (n > 1) sh.getRange(2, 10, n - 1, 1).insertCheckboxes();      // tick = ẩn ảnh người đó khỏi thiệp
    sh.hideColumns(11);                                              // cột ID ảnh chỉ để script dùng
  }
  return sh;
}

// Dòng cuối có họ tên (cột B). Không dùng getLastRow vì ô tích / bảng thống kê bên phải làm sai.
function lastRow_(sh) {
  const v = sh.getRange(1, 2, sh.getMaxRows(), 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]).trim()) return i + 1;
  return 1;
}

// Thư mục gốc chứa ảnh
function photoRoot_() {
  try { return DriveApp.getFolderById(PHOTO_FOLDER_ID); } catch (e) {}
  const it = DriveApp.getFoldersByName(PHOTO_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
}

// Lưu ảnh (base64 JPEG) vào thư mục con mang tên người điền, trả về link thư mục con
function savePhotos_(name, phone, photos) {
  if (!Array.isArray(photos) || !photos.length) return { url: '', showId: '' };
  if (photos.length > 5) throw new Error('Tối đa 5 ảnh');
  const root = photoRoot_();
  const folderName = String(name).replace(/^'/, '').replace(/[\\/:*?"<>|]/g, '').trim() || phone;
  // Mỗi người một thư mục; trùng tên khác SĐT thì thêm 3 số cuối SĐT để không lẫn ảnh
  const alt = folderName + ' (' + phone.slice(-3) + ')';
  const find = n => { const it = root.getFoldersByName(n); while (it.hasNext()) { const f = it.next(); if (f.getDescription() === phone) return f; } return null; };
  let folder = find(folderName) || find(alt);
  if (!folder) folder = root.createFolder(root.getFoldersByName(folderName).hasNext() ? alt : folderName);
  folder.setDescription(phone);
  let showId = '';
  photos.forEach((p, i) => {
    const bytes = Utilities.base64Decode(String(p && p.data || ''));
    if (!bytes.length || bytes.length > 8 * 1024 * 1024) throw new Error('Ảnh ' + (i + 1) + ' quá lớn hoặc bị lỗi');
    const f = folder.createFile(Utilities.newBlob(bytes, 'image/jpeg', folderName + ' - ' + (i + 1) + '.jpg'));
    if (i === 0) {   // ảnh đầu tiên được hiện trên thiệp → cho phép xem bằng link
      try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); showId = f.getId(); } catch (e) {}
    }
  });
  return { url: folder.getUrl(), showId: showId };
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
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    // Mỗi SĐT chỉ xác nhận 1 lần, không cho gửi lại để sửa
    const last = lastRow_(sh);
    if (last > 1) {
      const phones = sh.getRange(2, 5, last - 1, 1).getDisplayValues().map(r => String(r[0]).replace(/^'/, ''));
      if (phones.indexOf(phone) > -1) throw new Error('Số điện thoại này đã xác nhận rồi. Nếu cần thay đổi, bạn nhắn Ban tổ chức nhé');
    }
    const saved = savePhotos_(name, phone, d.photos);
    const row = [new Date(), name, clean_(d.dept, 40), clean_(d.team, 60), "'" + phone, attend,  // dấu ' giữ số 0 đầu SĐT
                  clean_(d.note, 200), clean_(d.wish, 300), saved.url, false, saved.showId];
    const at = last + 1;
    if (at > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
    sh.getRange(at, 1, 1, row.length).setValues([row]);
    sh.getRange(at, 10).insertCheckboxes();
  } finally {
    lock.releaseLock();
  }
  return getStats();
}

function getStats() {
  const sh = sheet_();
  const last = lastRow_(sh);
  if (last < 2) return { yes: 0, no: 0, wishes: [], gallery: [] };
  const v = sh.getRange(2, 1, last - 1, HEADERS.length).getValues().filter(r => String(r[1]).trim());
  const yes = v.filter(r => r[5] === 'Tham dự').length;
  // 40 lời chúc mới nhất, chỉ gửi tên + lời chúc (không gửi SĐT)
  const wishes = v.filter(r => String(r[7]).trim())
    .sort((a, b) => new Date(b[0]) - new Date(a[0]))
    .slice(0, 40)
    .map(r => ({ name: String(r[1]).replace(/^'/, ''), wish: String(r[7]).replace(/^'/, '') }));
  // Ảnh cảm ơn: mỗi người 1 ảnh, bỏ người đã tick "Ẩn ảnh trên thiệp"
  const gallery = v.filter(r => r[10] && r[9] !== true && /^[\w-]+$/.test(String(r[10])))
    .map(r => ({ name: String(r[1]).replace(/^'/, ''), dept: String(r[2]), id: String(r[10]) }))
    .slice(0, 300);
  return { yes: yes, no: v.length - yes, wishes: wishes, gallery: gallery };
}

// CHẠY 1 LẦN trong trình soạn Apps Script (chọn hàm này > Chạy):
// lấy ảnh đầu tiên của những người gửi trước khi có mục ảnh cảm ơn, ghi ID vào cột K để hiện trên thiệp.
function capNhatAnhCu() {
  const sh = sheet_();
  const last = lastRow_(sh);
  if (last < 2) return;
  const v = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  let done = 0;
  v.forEach((r, i) => {
    if (!r[8] || String(r[10]).trim()) return;                 // không có thư mục ảnh, hoặc đã có ID
    const m = String(r[8]).match(/folders\/([\w-]+)/);
    if (!m) return;
    try {
      const files = [], it = DriveApp.getFolderById(m[1]).getFiles();
      while (it.hasNext()) files.push(it.next());
      if (!files.length) return;
      files.sort((a, b) => a.getName().localeCompare(b.getName(), 'vi', { numeric: true }));
      const f = files.find(x => / - 1\.jpg$/i.test(x.getName())) || files[0];
      f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      sh.getRange(i + 2, 11).setValue(f.getId());
      done++;
    } catch (e) { Logger.log('Dòng ' + (i + 2) + ': ' + e); }
  });
  Logger.log('Đã cập nhật ảnh cho ' + done + ' người');
}

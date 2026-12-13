/**
 * Wave Story – xuất lịch thuê máy từ Google Sheet cho website.
 * Chỉ trả về: máy, ngày/giờ nhận, ngày/giờ trả. KHÔNG trả tên, Instagram, SĐT hay ghi chú của khách.
 * Thêm ?photos=1: danh sách ảnh mẫu trong thư mục Drive "ẢNH MẪU" (mỗi máy 1 thư mục con).
 *
 * Cài đặt: Tiện ích mở rộng → Apps Script → dán file này → Triển khai → Tùy chọn triển khai mới
 *   Loại: Ứng dụng web · Thực thi với tư cách: Tôi · Ai có quyền truy cập: Bất kỳ ai
 * Copy URL dạng https://script.google.com/macros/s/…/exec gửi cho Claude.
 */
const SHEET_NAME = 'DATABASE';
// Thư mục Drive "ẢNH MẪU": mỗi máy một thư mục con, tên thư mục chứa từ khoá bên dưới
const PHOTO_FOLDER = '1tPlRYvaA_WOdAgfKJ95SI5s9Yx3xpj9P';
const PHOTO_KEYS = [['luna', 'luna'], ['mju', 'mju115'], ['zup', 'zup150'], ['konica', 'zup150'], ['90mc', 'espio90'], ['espio', 'espio90'], ['oz105', 'oz105'], ['oz', 'oz105']];
// Tên thiết bị trong sheet → mã máy trên website
const CAMS = {
  'OLYMPUS MJU 115 DLX': 'mju115',
  'KONICA Z-UP 150': 'zup150',
  'CANON AUTOBOY LUNA': 'luna',
  'PENTAX 90MC': 'espio90',
  'OLYMPUS OZ 105R': 'oz105'
};
// Trạng thái còn giữ máy (Hoàn thành / Đã hủy thì bỏ qua)
const ACTIVE = ['Đặt lịch', 'Đang thuê', 'Chờ trả'];
// Cột (tính từ 0): D=3 Thiết bị, E=4 Ngày giao, F=5 Giờ giao, G=6 Ngày trả dự kiến, H=7 Giờ trả dự kiến, K=10 Trạng thái
const COL = { cam: 3, from: 4, fromTime: 5, to: 6, toTime: 7, status: 10 };

function doGet(e) {
  if (e && e.parameter && e.parameter.photos) return photos_();
  const cache = CacheService.getScriptCache();
  const hit = cache.get('bookings');
  if (hit) return json_(hit);
  const body = JSON.stringify({ updated: new Date().toISOString(), bookings: readBookings_() });
  cache.put('bookings', body, 60); // làm mới tối đa mỗi 60 giây
  return json_(body);
}

function readBookings_() {
  const tz = Session.getScriptTimeZone();
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  const rows = sh.getDataRange().getValues();
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const cam = CAMS[String(r[COL.cam]).trim().toUpperCase()];
    if (!cam) continue;
    const status = String(r[COL.status]).trim();
    if (ACTIVE.indexOf(status) < 0) continue;
    const from = toDate_(r[COL.from]);
    let to = toDate_(r[COL.to]);
    if (!from || !to) continue;
    if (to < from) to = from;
    if (to < today) {
      if (status === 'Đặt lịch') continue; // lịch cũ chưa cập nhật
      to = today;                          // đang thuê / chờ trả quá hạn: máy vẫn chưa về
    }
    out.push({
      cam: cam,
      from: Utilities.formatDate(from, tz, 'yyyy-MM-dd'),
      to: Utilities.formatDate(to, tz, 'yyyy-MM-dd'),
      fromTime: toTime_(r[COL.fromTime], tz),
      toTime: toTime_(r[COL.toTime], tz)
    });
  }
  return out;
}

function toDate_(v) {
  if (v instanceof Date && !isNaN(v)) { const d = new Date(v); d.setHours(0, 0, 0, 0); return d; }
  const m = String(v).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? new Date(+m[3], +m[2] - 1, +m[1]) : null;
}

function toTime_(v, tz) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, tz, 'HH:mm');
  const m = String(v).trim().match(/^(\d{1,2}):(\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}

function photos_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('photos');
  if (hit) return json_(hit);
  const out = [];
  const subs = DriveApp.getFolderById(PHOTO_FOLDER).getFolders();
  while (subs.hasNext()) {
    const f = subs.next();
    const key = f.getName().toLowerCase().replace(/[^a-z0-9]/g, '');
    const hitKey = PHOTO_KEYS.find(k => key.indexOf(k[0]) >= 0);
    if (!hitKey) continue;
    const files = f.getFiles();
    while (files.hasNext()) {
      const x = files.next();
      if (x.getMimeType().indexOf('image/') !== 0 || x.isTrashed()) continue;
      out.push({ cam: hitKey[1], id: x.getId(), name: x.getName(), t: x.getDateCreated().getTime() });
    }
  }
  out.sort((a, b) => a.cam < b.cam ? -1 : a.cam > b.cam ? 1 : b.t - a.t);
  const body = JSON.stringify({ updated: new Date().toISOString(), photos: out.map(p => ({ cam: p.cam, id: p.id, name: p.name })) });
  cache.put('photos', body, 300); // làm mới tối đa mỗi 5 phút
  return json_(body);
}

function json_(s) {
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);
}

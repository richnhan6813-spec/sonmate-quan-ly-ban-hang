/**
 * ROOM MASTER - phòng, người ở, đặt cọc, phiếu thu tiền hàng tháng (điện thoại + máy tính)
 * Cách dùng: tạo file Google Sheets mới, Tiện ích mở rộng > Apps Script, dán toàn bộ file này,
 * lưu, chạy hàm khoiTaoMenu một lần (cấp quyền), rồi Triển khai > Ứng dụng web.
 */
var TZ = 'Asia/Ho_Chi_Minh';
var TEN_APP = 'RENTFLOW – Rental Management';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('RENTFLOW')
    .addItem('Khởi tạo các trang tính', 'khoiTaoMenu')
    .addItem('Đặt lại mật khẩu một tài khoản', 'datLaiMatKhau')
    .addToUi();
}
function khoiTaoMenu() {
  khoiTao_();
  SpreadsheetApp.getUi().alert('Đã tạo xong các trang tính. Bước tiếp theo: Triển khai > Ứng dụng web, mở đường dẫn và tạo tài khoản quản trị đầu tiên.');
}
function doGet() {
  return HtmlService.createHtmlOutput(HTML_)
    .setTitle(TEN_APP)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


/* ---------- tiện ích ---------- */
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name) {
  var s = ss_().getSheetByName(name);
  if (!s && !sheet_.busy && typeof H_ !== 'undefined' && H_[name]) {
    sheet_.busy = true;
    try { khoiTao_(); } finally { sheet_.busy = false; }
    s = ss_().getSheetByName(name);
  }
  if (!s) throw new Error('Thiếu tab: ' + name);
  return s;
}
function sha_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
function tempPass_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10); }
function num_(v) { var n = Number(v); return isFinite(n) ? n : 0; }
function key_(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : ''; }
function dmy_(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'dd/MM/yyyy') : String(d || ''); }
function parseDate_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  if (!m) throw new Error('Ngày không hợp lệ.');
  return new Date(+m[1], +m[2] - 1, +m[3]);
}
function lastRow_(sh, col) {
  var n = sh.getMaxRows() - 1;
  if (n < 1) return 1;
  var v = sh.getRange(2, col, n, 1).getValues(), last = 1;
  for (var i = 0; i < v.length; i++) if (String(v[i][0]) !== '') last = i + 2;
  return last;
}
function nextNo_(sh, col, prefix, sep) {
  var v = sh.getRange(2, col, Math.max(1, sh.getMaxRows() - 1), 1).getValues(), mx = 0;
  var re = new RegExp('^' + prefix + (sep || '') + '(\\d+)$');
  for (var i = 0; i < v.length; i++) { var m = re.exec(String(v[i][0])); if (m) mx = Math.max(mx, +m[1]); }
  return prefix + (sep || '') + ('000' + (mx + 1)).slice(-3);
}
function ensureRows_(sh, upto) {
  var need = upto - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need);
}
function rd_(name, n) {
  var s = sheet_(name), r = s.getMaxRows() - 1;
  return r < 1 ? [] : s.getRange(2, 1, r, n).getValues();
}
function slug_(t) {
  var s = String(t || '').replace(/đ/g, 'd').replace(/Đ/g, 'D').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^A-Za-z0-9]/g, '');
  return s.slice(0, 12) || 'KH';
}
function uniqCode_(base, used) {
  var c = base, i = 2;
  while (used[c.toLowerCase()]) { c = base + i; i++; }
  return c;
}
function delRow_(sh, row, ncols) {
  if (row <= 2) sh.getRange(row, 1, 1, ncols).clearContent(); else sh.deleteRow(row);
}
function delRowBan_(sh, row) {
  if (row <= 2) { sh.getRange(row, 1, 1, 12).clearContent(); sh.getRange(row, 14).clearContent(); } else sh.deleteRow(row);
}
function log_(se, act, ref, note) {
  var s = ss_().getSheetByName('Nhật ký');
  if (!s) {
    s = ss_().insertSheet('Nhật ký');
    s.getRange(1, 1, 1, 5).setValues([['Thời gian', 'Người dùng', 'Thao tác', 'Đối tượng', 'Chi tiết']]);
    s.setFrozenRows(1);
  }
  s.appendRow([new Date(), se.u, act, ref, note || '']);
}

/* ---------- tài khoản ---------- */
function users_(create) {
  var s = ss_().getSheetByName('Tài khoản');
  if (!s && create) {
    s = ss_().insertSheet('Tài khoản');
    s.getRange(1, 1, 1, 7).setValues([['Tên đăng nhập', 'Muối', 'Mã băm', 'Phải đổi mật khẩu', 'Họ tên', 'Vai trò', 'Hoạt động']]);
    s.hideSheet();
  }
  return s;
}
function userRows_() {
  var s = users_(false); if (!s || s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, 7).getValues().map(function (r, i) {
    return { row: i + 2, u: String(r[0]).toLowerCase(), salt: r[1], hash: r[2], must: r[3] === true || String(r[3]).toUpperCase() === 'TRUE', name: r[4], role: r[5] || 'staff', active: !(r[6] === false || String(r[6]).toUpperCase() === 'FALSE') };
  });
}
function findUser_(u) {
  u = String(u || '').toLowerCase();
  var l = userRows_();
  for (var i = 0; i < l.length; i++) if (l[i].u === u) return l[i];
  return null;
}
function setPass_(user, pass, must) {
  var s = users_(true), salt = Utilities.getUuid(), f = findUser_(user);
  s.getRange(f.row, 2, 1, 3).setValues([[salt, sha_(salt + pass), must]]);
}
function createUser_(user, pass, must, name, role) {
  var s = users_(true), salt = Utilities.getUuid();
  s.appendRow([user, salt, sha_(salt + pass), must, name || user, role || 'staff', true]);
}
function datLaiMatKhau() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Đặt lại mật khẩu', 'Nhập tên đăng nhập cần đặt lại:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var f = findUser_(r.getResponseText().trim());
  if (!f) { ui.alert('Không có tài khoản này.'); return; }
  var p = tempPass_();
  setPass_(f.u, p, true);
  users_(true).getRange(f.row, 7).setValue(true);
  ui.alert('Mật khẩu tạm của ' + f.u + ': ' + p + '\nĐăng nhập xong sẽ phải đổi mật khẩu.');
}
function login(user, pass) {
  user = String(user || '').trim().toLowerCase();
  pass = String(pass || '');
  var cache = CacheService.getScriptCache(), lk = 'fail_' + user, f = +cache.get(lk) || 0;
  if (f >= 5) return { ok: false, msg: 'Sai quá nhiều lần. Thử lại sau 10 phút.' };
  var u = findUser_(user);
  if (u && u.active && sha_(u.salt + pass) === u.hash) {
    cache.remove(lk);
    var token = Utilities.getUuid();
    cache.put('s_' + token, JSON.stringify({ u: u.u }), 21600);
    return { ok: true, token: token, name: u.name, role: u.role, must: u.must };
  }
  cache.put(lk, String(f + 1), 600);
  return { ok: false, msg: (u && !u.active) ? 'Tài khoản đã bị khóa. Liên hệ quản trị viên.' : 'Sai tên đăng nhập hoặc mật khẩu.' };
}
function session_(token) {
  var raw = CacheService.getScriptCache().get('s_' + token);
  if (!raw) throw new Error('HET_PHIEN');
  var se = JSON.parse(raw), u = findUser_(se.u);
  if (!u || !u.active) throw new Error('HET_PHIEN');
  return { u: u.u, name: u.name, role: u.role, must: u.must, token: token };
}
function logout(token) { CacheService.getScriptCache().remove('s_' + token); return true; }
function changePassword(token, oldp, newp) {
  var se = session_(token);
  newp = String(newp || '');
  if (newp.length < 8) throw new Error('Mật khẩu mới tối thiểu 8 ký tự.');
  if (newp === oldp) throw new Error('Mật khẩu mới phải khác mật khẩu cũ.');
  var u = findUser_(se.u);
  if (sha_(u.salt + oldp) !== u.hash) throw new Error('Mật khẩu cũ không đúng.');
  setPass_(se.u, newp, false);
  return true;
}
function setupStatus() { return userRows_().length === 0; }
function firstSetup(user, pass) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (!setupStatus()) return { ok: false, msg: 'Đã có tài khoản. Vui lòng đăng nhập.' };
    user = String(user || '').trim().toLowerCase();
    pass = String(pass || '');
    if (!/^[a-z0-9._-]{3,30}$/.test(user)) return { ok: false, msg: 'Tên đăng nhập 3-30 ký tự: chữ thường, số, . _ -' };
    if (pass.length < 8) return { ok: false, msg: 'Mật khẩu tối thiểu 8 ký tự.' };
    khoiTao_();
    createUser_(user, pass, false, 'Quản trị', 'admin');
    var token = Utilities.getUuid();
    CacheService.getScriptCache().put('s_' + token, JSON.stringify({ u: user }), 21600);
    return { ok: true, token: token, name: 'Quản trị', role: 'admin', must: false };
  } finally { lock.releaseLock(); }
}

/* ---------- cổng API ---------- */
function api(token, action, p) {
  var se = session_(token);
  if (se.must) throw new Error('Cần đổi mật khẩu trước.');
  var A = ACTIONS_[action];
  if (!A) throw new Error('Chức năng không hợp lệ.');
  if (A.admin && se.role !== 'admin') throw new Error('Chỉ quản trị viên được dùng chức năng này.');
  if (A.write) {
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { var r = A.fn(p || {}, se); SpreadsheetApp.flush(); return r; }
    finally { lock.releaseLock(); }
  }
  return A.fn(p || {}, se);
}


/* ---------- khởi tạo các trang tính ---------- */
var P_HD = 'Hợp đồng', P_PHONG = 'Phòng', P_NG = 'Lý lịch người ở', P_COC = 'Đặt cọc', P_PT = 'Phiếu thu', P_THU = 'Thu tiền', P_CAI = 'Cài đặt';
var H_ = {};
H_[P_PHONG] = ['Mã phòng', 'Tầng', 'Tên phòng', 'Giá thuê', 'Loại phòng', 'Số người tối đa', 'Điện ban đầu', 'Nước ban đầu', 'Ghi chú', 'Hoạt động'];
H_[P_NG] = ['Mã', 'Mã phòng', 'Họ tên', 'CCCD', 'Số điện thoại', 'Loại xe', 'Biển số', 'Ngày vào', 'Ngày ra', 'Ghi chú', 'Đại diện thuê', 'Ảnh CCCD mặt trước (ID Drive)', 'Ảnh CCCD mặt sau (ID Drive)'];
H_[P_COC] = ['Mã', 'Mã phòng', 'Họ tên', 'Số điện thoại', 'Ngày cọc', 'Số tiền cọc', 'Ngày dự kiến vào', 'Trạng thái', 'Ghi chú', 'Ngày kết thúc', 'Số tiền hoàn'];
H_[P_PT] = ['Mã phiếu', 'Tháng', 'Mã phòng', 'Người thuê', 'Giá thuê', 'Điện đầu', 'Điện cuối', 'Tiền điện', 'Nước đầu', 'Nước cuối', 'Tiền nước', 'Phí khác', 'Chi tiết phí khác', 'Tổng cộng', 'Đã thu', 'Ngày lập', 'Ghi chú', 'Đơn giá điện', 'Đơn giá nước', 'Cách tính nước'];
H_[P_HD] = ['Mã', 'Mã phòng', 'Bên thuê', 'CCCD', 'Số điện thoại', 'Ngày ký', 'Từ ngày', 'Đến ngày', 'Giá thuê', 'Tiền cọc', 'Ngày thu tiền', 'Số người ở', 'Ghi chú', 'Trạng thái', 'Giá điện', 'Giá nước'];
H_[P_THU] = ['Ngày', 'Mã phiếu', 'Mã phòng', 'Số tiền', 'Hình thức', 'Ghi chú', 'Người nhập'];
var NOI_QUY_ = ['Giữ gìn vệ sinh chung, bỏ rác đúng nơi quy định.', 'Giữ trật tự, không gây ồn sau 22 giờ.', 'Khách đến chơi phải báo chủ nhà, người ở qua đêm cần đăng ký tạm trú theo quy định.', 'Không nấu ăn bằng bếp than; không để bếp, thiết bị điện hoạt động khi vắng người (phòng cháy nổ).', 'Không tự ý sửa chữa, đục tường, sơn lại phòng khi chưa được chủ nhà đồng ý.', 'Xe để đúng nơi quy định và khóa cổ cẩn thận; chủ nhà không chịu trách nhiệm khi mất tài sản do thiếu cẩn thận.', 'Tắt điện, nước khi ra khỏi phòng, sử dụng tiết kiệm.', 'Thanh toán tiền phòng và điện nước đúng ngày quy định hàng tháng.', 'Không tàng trữ, sử dụng chất cấm, vũ khí, chất cháy nổ; không cờ bạc và các tệ nạn khác.', 'Báo trước ít nhất 30 ngày khi trả phòng.'].join('\n');
var CAI_ = [
  ['ten', 'Tên nhà trọ (in trên phiếu)', 'Nhà trọ của tôi'],
  ['ngan', 'Tên hiển thị trong app', 'RENTFLOW'],
  ['diachi', 'Địa chỉ', ''],
  ['sdt', 'Điện thoại / Zalo', ''],
  ['nuoc_mode', 'Cách tính nước mặc định: so (theo số nước) hoặc tien (nhập số tiền)', 'so'],
  ['ngay_thu', 'Ngày thu tiền hàng tháng (1-28)', 5],
  ['nganhang', 'Ngân hàng (vd: Techcombank - 1234567890 - NGUYEN VAN A)', ''],
  ['gia_dien', 'Đơn giá điện (đồng / số)', 3500],
  ['gia_nuoc', 'Đơn giá nước (đồng / khối)', 20000],
  ['phi', 'Phí khác mặc định (mỗi dòng: Tên: số tiền)', ''],
  ['chu_nha', 'Họ tên chủ nhà (ghi trên hợp đồng)', ''],
  ['noi_quy', 'Nội quy', NOI_QUY_]
];
function fmtCol_(s, cols, f) { cols.forEach(function (c) { s.getRange(2, c, Math.max(1, s.getMaxRows() - 1), 1).setNumberFormat(f); }); }
function khoiTao_() {
  var ss = ss_();
  Object.keys(H_).forEach(function (n) {
    var s = ss.getSheetByName(n);
    if (!s) {
      s = ss.insertSheet(n);
      s.getRange(1, 1, 1, H_[n].length).setValues([H_[n]]).setFontWeight('bold').setBackground('#d1fae5');
      s.setFrozenRows(1);
    }
  });
  fmtCol_(ss.getSheetByName(P_PHONG), [1], '@'); fmtCol_(ss.getSheetByName(P_PHONG), [4], '#,##0');
  fmtCol_(ss.getSheetByName(P_NG), [1, 2, 4, 5, 7], '@'); fmtCol_(ss.getSheetByName(P_NG), [8, 9], 'dd/MM/yyyy');
  fmtCol_(ss.getSheetByName(P_COC), [1, 2, 4], '@'); fmtCol_(ss.getSheetByName(P_COC), [5, 7, 10], 'dd/MM/yyyy'); fmtCol_(ss.getSheetByName(P_COC), [6, 11], '#,##0');
  fmtCol_(ss.getSheetByName(P_PT), [1, 2, 3], '@'); fmtCol_(ss.getSheetByName(P_PT), [5, 8, 11, 12, 14, 15, 18, 19], '#,##0'); fmtCol_(ss.getSheetByName(P_PT), [16], 'dd/MM/yyyy');
  fmtCol_(ss.getSheetByName(P_THU), [2, 3], '@'); fmtCol_(ss.getSheetByName(P_THU), [1], 'dd/MM/yyyy'); fmtCol_(ss.getSheetByName(P_THU), [4], '#,##0');
  var c = ss.getSheetByName(P_CAI);
  if (!c) {
    c = ss.insertSheet(P_CAI);
    c.getRange(1, 1, 1, 3).setValues([['Khóa', 'Giá trị', 'Mô tả']]).setFontWeight('bold').setBackground('#d1fae5');
    c.getRange(2, 1, CAI_.length, 3).setValues(CAI_.map(function (r) { return [r[0], r[2], r[1]]; }));
    c.setColumnWidth(2, 320); c.setColumnWidth(3, 380); c.setFrozenRows(1);
  }
  var d = ss.getSheetByName('Dashboard');
  if (!d) {
    d = ss.insertSheet('Dashboard', 0);
    var R = "'Lý lịch người ở'!", Q = "'Phiếu thu'!", K = "'Đặt cọc'!";
    var rows = [
      ['TỔNG QUAN NHÀ CHO THUÊ', ''],
      ['Tổng số phòng', '=COUNTA(Phòng!A2:A500)'],
      ['Phòng đang có người', '=SUMPRODUCT((Phòng!A2:A500<>"")*(COUNTIFS(' + R + 'B2:B1000,Phòng!A2:A500,' + R + 'I2:I1000,"")>0))'],
      ['Phòng trống', '=B2-B3'],
      ['Số người đang ở', '=COUNTIFS(' + R + 'B2:B1000,"<>",' + R + 'I2:I1000,"")'],
      ['Tháng hiện tại', '=TEXT(TODAY(),"yyyy-MM")'],
      ['Phải thu trong tháng', '=SUMIFS(' + Q + 'N2:N3000,' + Q + 'B2:B3000,B6)'],
      ['Đã thu trong tháng', '=SUMIFS(' + Q + 'O2:O3000,' + Q + 'B2:B3000,B6)'],
      ['Còn phải thu trong tháng', '=B7-B8'],
      ['Tổng còn nợ (mọi tháng)', '=SUM(' + Q + 'N2:N3000)-SUM(' + Q + 'O2:O3000)'],
      ['Tiền cọc đang giữ', '=SUMIFS(' + K + 'F2:F1000,' + K + 'H2:H1000,"Đang giữ")+SUMIFS(' + K + 'F2:F1000,' + K + 'H2:H1000,"Đã vào ở")']
    ];
    d.getRange(1, 1, rows.length, 2).setFormulas(rows);
    d.getRange(1, 1).setFontWeight('bold').setFontSize(14);
    d.getRange(2, 1, rows.length - 1, 1).setFontWeight('bold');
    d.getRange(7, 2, 5, 1).setNumberFormat('#,##0');
    d.setColumnWidth(1, 260); d.setColumnWidth(2, 160);
  }
  ss.getSheetByName(P_PHONG).getRange(1, 5).setValue('Loại phòng');
  ss.getSheetByName(P_PT).getRange(1, 20).setValue('Cách tính nước');
  var ng = ss.getSheetByName(P_NG); ng.getRange(1, 12, 1, 2).setValues([[H_[P_NG][11], H_[P_NG][12]]]);
  fmtCol_(ss.getSheetByName(P_HD), [1, 2, 4, 5], '@'); fmtCol_(ss.getSheetByName(P_HD), [6, 7, 8, 11], 'dd/MM/yyyy'); fmtCol_(ss.getSheetByName(P_HD), [9, 10], '#,##0');
  try { ng.hideSheet(); var hs = ss.getSheetByName(P_HD); hs.showSheet(); hs.setColumnWidth(3, 180); hs.setColumnWidth(4, 130); } catch (e) {}
  users_(true);
}

/* ---------- đọc dữ liệu ---------- */
function str_(v) { return v == null ? '' : String(v).trim(); }
function bool_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }
function cfg_() {
  var o = {}; CAI_.forEach(function (r) { o[r[0]] = r[2]; });
  var s = ss_().getSheetByName(P_CAI);
  if (s && s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 2).getValues().forEach(function (r) { if (String(r[0])) o[String(r[0])] = r[1]; });
  if (o.ngan === 'Quản lý nhà cho thuê' || o.ngan === 'Room' + ' Master') o.ngan = 'RENTFLOW';
  o.nuoc_mode = o.nuoc_mode === 'tien' ? 'tien' : 'so';
  o.gia_dien = num_(o.gia_dien); o.gia_nuoc = num_(o.gia_nuoc);
  o.ngay_thu = Math.min(28, Math.max(1, Math.round(num_(o.ngay_thu)) || 5));
  return o;
}
function rooms_() {
  return rd_(P_PHONG, 10).map(function (r, i) {
    return { row: i + 2, ma: str_(r[0]), tang: num_(r[1]), ten: str_(r[2]), gia: num_(r[3]), loai: /kios|vp|văn phòng/i.test(str_(r[4])) ? 'kios' : 'nha', max: num_(r[5]) || 1, dien0: num_(r[6]), nuoc0: num_(r[7]), gc: str_(r[8]), on: !(r[9] === false || String(r[9]).toUpperCase() === 'FALSE') };
  }).filter(function (r) { return r.ma; });
}
function ppl_() {
  return rd_(P_NG, 13).map(function (r, i) {
    return { row: i + 2, id: str_(r[0]), ph: str_(r[1]), ten: str_(r[2]), cccd: str_(r[3]), sdt: str_(r[4]), xe: str_(r[5]), bs: str_(r[6]), vao: key_(r[7]), ra: key_(r[8]), gc: str_(r[9]), dd: bool_(r[10]), fT: str_(r[11]), fS: str_(r[12]) };
  }).filter(function (r) { return r.id; });
}
function cocs_() {
  return rd_(P_COC, 11).map(function (r, i) {
    return { row: i + 2, id: str_(r[0]), ph: str_(r[1]), ten: str_(r[2]), sdt: str_(r[3]), ngay: key_(r[4]), tien: num_(r[5]), vao: key_(r[6]), tt: str_(r[7]) || 'Đang giữ', gc: str_(r[8]), kt: key_(r[9]), hoan: num_(r[10]) };
  }).filter(function (r) { return r.id; });
}
function bills_() {
  return rd_(P_PT, 20).map(function (r, i) {
    var phi = []; try { phi = JSON.parse(String(r[12] || '[]')); } catch (e) {}
    return { row: i + 2, id: str_(r[0]), thang: str_(r[1]), ph: str_(r[2]), nguoi: str_(r[3]), gia: num_(r[4]), d0: num_(r[5]), d1: num_(r[6]), tdien: num_(r[7]), n0: num_(r[8]), n1: num_(r[9]), tnuoc: num_(r[10]), khac: num_(r[11]), phi: phi, tong: num_(r[13]), thu: num_(r[14]), lap: key_(r[15]), gc: str_(r[16]), gd: num_(r[17]), gn: num_(r[18]), nm: str_(r[19]) === 'tien' ? 'tien' : 'so' };
  }).filter(function (r) { return r.id; });
}
function pays_() {
  return rd_(P_THU, 7).map(function (r, i) {
    return { row: i + 2, key: key_(r[0]), ngay: dmy_(r[0]), id: str_(r[1]), ph: str_(r[2]), tien: num_(r[3]), ht: str_(r[4]), gc: str_(r[5]), u: str_(r[6]) };
  }).filter(function (r) { return r.id; });
}
function admin_(se) { return se.role === 'admin'; }
function mask_(v, se) { v = String(v || ''); return admin_(se) || !v ? v : '•••• ' + v.slice(-3); }
function lastRead_(bills, ph, before) {
  var best = null;
  bills.forEach(function (b) { if (b.ph === ph && (!before || b.thang < before) && (!best || b.thang > best.thang)) best = b; });
  return best;
}
function phiText_(t) {
  var out = [];
  String(t || '').split('\n').forEach(function (l) {
    var m = /^\s*(.+?)\s*[:=]\s*([\d.,]+)\s*$/.exec(l);
    if (m) { var n = num_(m[2].replace(/[.,]/g, '')); if (n) out.push({ ten: m[1], tien: n }); }
  });
  return out;
}
function month_(t) {
  t = String(t || '');
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(t)) throw new Error('Chọn tháng hợp lệ.');
  return t;
}
function nowMonth_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM'); }
function nextId_(prefix, ids) {
  var mx = 0, re = new RegExp('^' + prefix + '(\\d+)$');
  ids.forEach(function (x) { var m = re.exec(x); if (m) mx = Math.max(mx, +m[1]); });
  return prefix + ('000' + (mx + 1)).slice(-3);
}

/* ---------- tổng quan, phòng ---------- */
function me_(p, se) { return { name: se.name, role: se.role, u: se.u, cfg: cfg_() }; }
function setCfg_(p, se) {
  var s = ss_().getSheetByName(P_CAI), v = s.getRange(2, 1, Math.max(1, s.getLastRow() - 1), 1).getValues();
  CAI_.forEach(function (r) {
    if (p[r[0]] === undefined) return;
    var val = p[r[0]];
    if (r[0] === 'gia_dien' || r[0] === 'gia_nuoc') { val = num_(val); if (val < 0) throw new Error('Đơn giá không được âm.'); }
    var row = 0; for (var i = 0; i < v.length; i++) if (String(v[i][0]) === r[0]) { row = i + 2; break; }
    if (!row) { row = s.getLastRow() + 1; s.getRange(row, 1).setValue(r[0]); s.getRange(row, 3).setValue(r[1]); }
    s.getRange(row, 2).setValue(typeof val === 'number' ? val : String(val));
  });
  log_(se, 'Sửa cài đặt', '', Object.keys(p).join(', '));
  return cfg_();
}
function roomsView_(se) {
  var R = rooms_(), P = ppl_(), C = cocs_(), B = bills_();
  return R.map(function (r) {
    var o = P.filter(function (x) { return x.ph === r.ma && !x.ra; }), c = C.filter(function (x) { return x.ph === r.ma && x.tt === 'Đang giữ'; }), lr = lastRead_(B, r.ma);
    var rep = o.filter(function (x) { return x.dd; })[0] || o[0];
    return { ma: r.ma, tang: r.tang, ten: r.ten, gia: r.gia, loai: r.loai, max: r.max, dien0: r.dien0, nuoc0: r.nuoc0, gc: r.gc, on: r.on,
      soNguoi: r.loai === 'kios' ? 0 : o.length, coNguoi: o.length > 0, nguoi: o.map(function (x) { return { id: x.id, ten: x.ten, sdt: x.sdt, dd: x.dd, xe: x.xe, bs: x.bs }; }), rep: rep ? rep.ten : '',
      tt: o.length ? 'Đang ở' : (c.length ? 'Đã cọc' : 'Trống'), coc: c.length ? c[0].tien : 0,
      dien: lr ? lr.d1 : r.dien0, nuoc: lr ? lr.n1 : r.nuoc0, kyDien: lr ? lr.thang : '' };
  }).sort(function (a, b) { return a.tang - b.tang || (a.ten < b.ten ? -1 : a.ten > b.ten ? 1 : 0); });
}
function rooms_view_(p, se) { return roomsView_(se); }
function saveRoom_(p, se) {
  var ten = str_(p.ten), tang = num_(p.tang);
  if (!ten) throw new Error('Cần tên hoặc số phòng.');
  if (!(tang >= 0)) throw new Error('Tầng không hợp lệ.');
  var gia = num_(p.gia), kios = p.loai === 'kios', max = kios ? 99 : (Math.round(num_(p.max)) || 1);
  if (gia < 0) throw new Error('Giá thuê không được âm.');
  if (!kios && (max < 1 || max > 30)) throw new Error('Số người tối đa từ 1 đến 30.');
  var R = rooms_(), sh = sheet_(P_PHONG), row = 0, ma = str_(p.ma);
  R.forEach(function (r) { if (r.ten.toLowerCase() === ten.toLowerCase() && r.tang === tang && r.ma !== ma) throw new Error('Tầng ' + tang + ' đã có phòng "' + ten + '".'); });
  if (ma) {
    R.forEach(function (r) { if (r.ma === ma) row = r.row; });
    if (!row) throw new Error('Không tìm thấy phòng.');
    var occ = ppl_().filter(function (x) { return x.ph === ma && !x.ra; }).length;
    if (!kios && max < occ) throw new Error('Phòng đang có ' + occ + ' người, số người tối đa không được nhỏ hơn.');
  } else {
    var used = {}; R.forEach(function (r) { used[r.ma.toLowerCase()] = 1; });
    ma = uniqCode_('P' + slug_(ten).replace(/[^A-Za-z0-9]/g, '').slice(0, 8), used);
    row = lastRow_(sh, 1) + 1; ensureRows_(sh, row);
  }
  sh.getRange(row, 1, 1, 10).setValues([[ma, tang, ten, gia, kios ? 'Kios/VP' : 'Nhà ở', max, num_(p.dien0), num_(p.nuoc0), str_(p.gc), p.on !== false]]);
  log_(se, ma === p.ma ? 'Sửa phòng' : 'Thêm phòng', ma, 'Tầng ' + tang + ' · ' + ten + ' · ' + gia);
  return { ma: ma };
}
function delRoom_(p, se) {
  var ma = str_(p.ma), r = rooms_().filter(function (x) { return x.ma === ma; })[0];
  if (!r) throw new Error('Không tìm thấy phòng.');
  var n = ppl_().filter(function (x) { return x.ph === ma; }).length, b = bills_().filter(function (x) { return x.ph === ma; }).length, c = cocs_().filter(function (x) { return x.ph === ma; }).length;
  if (n || b || c) throw new Error('Không xóa được vì phòng đã có ' + [n ? n + ' hồ sơ người ở' : '', b ? b + ' phiếu thu' : '', c ? c + ' khoản đặt cọc' : ''].filter(String).join(', ') + '. Có thể tắt hoạt động của phòng thay vì xóa.');
  sheet_(P_PHONG).deleteRow(r.row);
  log_(se, 'Xóa phòng', ma, r.ten);
  return { ma: ma };
}

/* ---------- người ở ---------- */
function tenants_(p, se) {
  var R = {}; rooms_().forEach(function (r) { R[r.ma] = r; });
  var all = !!p.tatca, ph = str_(p.ph);
  return ppl_().filter(function (x) { return (all || !x.ra) && (!ph || x.ph === ph); }).map(function (x) {
    var r = R[x.ph];
    return { id: x.id, ph: x.ph, phong: r ? r.ten : x.ph, tang: r ? r.tang : 0, ten: x.ten, cccd: mask_(x.cccd, se), sdt: x.sdt, xe: x.xe, bs: x.bs, vao: x.vao, ra: x.ra, gc: x.gc, dd: x.dd, anhT: !!x.fT, anhS: !!x.fS };
  }).sort(function (a, b) { return a.tang - b.tang || (a.phong < b.phong ? -1 : 1) || (a.ten < b.ten ? -1 : 1); });
}
function saveTenant_(p, se) {
  var ten = str_(p.ten), ph = str_(p.ph), id = str_(p.id);
  if (!ten) throw new Error('Cần họ tên người ở.');
  var room = rooms_().filter(function (x) { return x.ma === ph; })[0];
  if (!room) throw new Error('Chọn phòng.');
  var cccd = str_(p.cccd).replace(/\s/g, ''), sdt = str_(p.sdt).replace(/[\s.]/g, '');
  var old0 = id ? ppl_().filter(function (x) { return x.id === id; })[0] : null;
  if (old0 && !admin_(se) && !cccd) cccd = old0.cccd;
  if (cccd && !/^(\d{9}|\d{12})$/.test(cccd)) throw new Error('CCCD gồm 12 số (hoặc CMND 9 số).');
  if (sdt && !/^\+?\d{8,12}$/.test(sdt)) throw new Error('Số điện thoại không hợp lệ.');
  var xe = str_(p.xe); if (['', 'Xe máy', 'Xe điện', 'Khác'].indexOf(xe) < 0) throw new Error('Loại xe không hợp lệ.');
  var bs = str_(p.bs).toUpperCase();
  if (bs && !xe) xe = 'Xe máy';
  var P = ppl_(), sh = sheet_(P_NG), row = 0, cur = null;
  if (id) { P.forEach(function (x) { if (x.id === id) { row = x.row; cur = x; } }); if (!row) throw new Error('Không tìm thấy người ở.'); }
  if (cccd) P.forEach(function (x) { if (x.cccd === cccd && !x.ra && x.id !== id) throw new Error('CCCD này đang được dùng cho "' + x.ten + '".'); });
  var occ = P.filter(function (x) { return x.ph === ph && !x.ra && x.id !== id; });
  var dangO = !cur || !cur.ra;
  if (dangO && room.loai !== 'kios' && occ.length >= room.max) throw new Error('Phòng ' + room.ten + ' đã đủ ' + room.max + ' người.');
  var vao = p.vao ? parseDate_(p.vao) : (cur && cur.vao ? parseDate_(cur.vao) : parseDate_(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd')));
  var dd = p.dd === true || (!occ.length && dangO);
  if (!id) { id = nextId_('NO', P.map(function (x) { return x.id; })); row = lastRow_(sh, 1) + 1; ensureRows_(sh, row); }
  if (dd && dangO) occ.forEach(function (x) { if (x.dd) sh.getRange(x.row, 11).setValue(false); });
  sh.getRange(row, 1, 1, 11).setValues([[id, ph, ten, cccd, sdt, xe, bs, vao, cur && cur.ra ? parseDate_(cur.ra) : '', str_(p.gc), dd]]);
  log_(se, cur ? 'Sửa người ở' : 'Thêm người ở', id, ten + ' · phòng ' + room.ten);
  return { id: id };
}
function moveOut_(p, se) {
  var id = str_(p.id), x = ppl_().filter(function (y) { return y.id === id; })[0];
  if (!x) throw new Error('Không tìm thấy người ở.');
  if (x.ra) throw new Error('Người này đã trả phòng.');
  var ngay = p.ngay ? parseDate_(p.ngay) : parseDate_(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'));
  if (key_(ngay) < x.vao) throw new Error('Ngày trả phòng không được trước ngày vào.');
  var sh = sheet_(P_NG);
  sh.getRange(x.row, 9).setValue(ngay); sh.getRange(x.row, 11).setValue(false);
  var rest = ppl_().filter(function (y) { return y.ph === x.ph && !y.ra; });
  if (x.dd && rest.length) sh.getRange(rest[0].row, 11).setValue(true);
  var no = 0, P = pays_(); bills_().forEach(function (b) { if (b.ph === x.ph) no += b.tong - b.thu; });
  log_(se, 'Trả phòng', id, x.ten + ' · ' + key_(ngay));
  return { id: id, conNo: no, conNguoi: rest.length };
}
function delTenant_(p, se) {
  var id = str_(p.id), x = ppl_().filter(function (y) { return y.id === id; })[0];
  if (!x) throw new Error('Không tìm thấy người ở.');
  [x.fT, x.fS].forEach(function (f) { if (f) { try { DriveApp.getFileById(f).setTrashed(true); } catch (e) {} } });
  sheet_(P_NG).deleteRow(x.row);
  log_(se, 'Xóa hồ sơ người ở', id, x.ten);
  return { id: id };
}

/* ---------- đặt cọc ---------- */
function deposits_(p, se) {
  var R = {}; rooms_().forEach(function (r) { R[r.ma] = r; });
  return cocs_().map(function (c) { var r = R[c.ph]; return { id: c.id, ph: c.ph, phong: r ? r.ten : c.ph, tang: r ? r.tang : 0, ten: c.ten, sdt: c.sdt, ngay: c.ngay, tien: c.tien, vao: c.vao, tt: c.tt, gc: c.gc, kt: c.kt, hoan: c.hoan }; })
    .sort(function (a, b) { return a.ngay < b.ngay ? 1 : a.ngay > b.ngay ? -1 : 0; });
}
function saveDeposit_(p, se) {
  var ph = str_(p.ph), ten = str_(p.ten), tien = num_(p.tien), id = str_(p.id);
  if (!rooms_().some(function (r) { return r.ma === ph; })) throw new Error('Chọn phòng.');
  if (!ten) throw new Error('Cần họ tên người đặt cọc.');
  if (!(tien > 0)) throw new Error('Số tiền cọc phải lớn hơn 0.');
  var sdt = str_(p.sdt).replace(/[\s.]/g, '');
  if (sdt && !/^\+?\d{8,12}$/.test(sdt)) throw new Error('Số điện thoại không hợp lệ.');
  var C = cocs_(), sh = sheet_(P_COC), row = 0, cur = null;
  if (id) { C.forEach(function (c) { if (c.id === id) { row = c.row; cur = c; } }); if (!row) throw new Error('Không tìm thấy khoản cọc.'); if (cur.tt !== 'Đang giữ' && !admin_(se)) throw new Error('Chỉ quản trị viên sửa được khoản cọc đã xử lý.'); }
  else {
    if (C.some(function (c) { return c.ph === ph && c.tt === 'Đang giữ'; })) throw new Error('Phòng này đã có khoản cọc đang giữ.');
    id = nextId_('DC', C.map(function (c) { return c.id; })); row = lastRow_(sh, 1) + 1; ensureRows_(sh, row);
  }
  sh.getRange(row, 1, 1, 9).setValues([[id, ph, ten, sdt, p.ngay ? parseDate_(p.ngay) : parseDate_(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd')), tien, p.vao ? parseDate_(p.vao) : '', cur ? cur.tt : 'Đang giữ', str_(p.gc)]]);
  log_(se, cur ? 'Sửa đặt cọc' : 'Nhận đặt cọc', id, ten + ' · ' + ph + ' · ' + tien);
  return { id: id };
}
function depositAct_(p, se) {
  var id = str_(p.id), c = cocs_().filter(function (x) { return x.id === id; })[0], act = str_(p.act), sh = sheet_(P_COC);
  if (!c) throw new Error('Không tìm thấy khoản cọc.');
  var today = parseDate_(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'));
  if (act === 'vao') {
    if (c.tt !== 'Đang giữ') throw new Error('Khoản cọc không ở trạng thái đang giữ.');
    sh.getRange(c.row, 8).setValue('Đã vào ở'); log_(se, 'Cọc: khách vào ở', id, c.ten); return { id: id };
  }
  if (!admin_(se)) throw new Error('Chỉ quản trị viên được hoàn hoặc xử lý mất cọc.');
  if (c.tt === 'Đã hoàn' || c.tt === 'Mất cọc') throw new Error('Khoản cọc này đã được xử lý.');
  if (act === 'hoan') {
    var h = num_(p.tien); if (h < 0 || h > c.tien) throw new Error('Số tiền hoàn phải từ 0 đến ' + c.tien + '.');
    sh.getRange(c.row, 8, 1, 1).setValue('Đã hoàn'); sh.getRange(c.row, 10).setValue(today); sh.getRange(c.row, 11).setValue(h);
    if (str_(p.gc)) sh.getRange(c.row, 9).setValue((c.gc ? c.gc + ' | ' : '') + str_(p.gc));
    log_(se, 'Hoàn cọc', id, c.ten + ' · hoàn ' + h + ' / ' + c.tien); return { id: id };
  }
  if (act === 'mat') {
    sh.getRange(c.row, 8).setValue('Mất cọc'); sh.getRange(c.row, 10).setValue(today); sh.getRange(c.row, 11).setValue(0);
    if (str_(p.gc)) sh.getRange(c.row, 9).setValue((c.gc ? c.gc + ' | ' : '') + str_(p.gc));
    log_(se, 'Mất cọc', id, c.ten + ' · ' + c.tien); return { id: id };
  }
  throw new Error('Thao tác không hợp lệ.');
}
function delDeposit_(p, se) {
  var id = str_(p.id), c = cocs_().filter(function (x) { return x.id === id; })[0];
  if (!c) throw new Error('Không tìm thấy khoản cọc.');
  sheet_(P_COC).deleteRow(c.row); log_(se, 'Xóa đặt cọc', id, c.ten + ' · ' + c.tien); return { id: id };
}

/* ---------- phiếu thu tiền hàng tháng ---------- */
function billMonth_(p, se) {
  var th = month_(p.thang), R = rooms_(), P = ppl_(), B = bills_(), cf = cfg_();
  return R.filter(function (r) { return r.on; }).map(function (r) {
    var o = P.filter(function (x) { return x.ph === r.ma && !x.ra; }), b = B.filter(function (x) { return x.ph === r.ma && x.thang === th; })[0], lr = lastRead_(B, r.ma, th);
    if (!o.length && !b) return null;
    var rep = o.filter(function (x) { return x.dd; })[0] || o[0];
    return { ph: r.ma, ten: r.ten, tang: r.tang, nguoi: rep ? rep.ten : (b ? b.nguoi : ''), loai: r.loai, soNguoi: r.loai === 'kios' ? 0 : o.length, gia: r.gia, d0: lr ? lr.d1 : r.dien0, n0: lr ? lr.n1 : r.nuoc0,
      gd: cf.gia_dien, gn: cf.gia_nuoc, phiMD: phiText_(cf.phi), nm: b ? b.nm : (lr ? lr.nm : cf.nuoc_mode), tnuocGoiY: lr && lr.nm === 'tien' ? lr.tnuoc : 0,
      bill: b ? { id: b.id, gia: b.gia, d0: b.d0, d1: b.d1, n0: b.n0, n1: b.n1, tdien: b.tdien, tnuoc: b.tnuoc, nm: b.nm, phi: b.phi, khac: b.khac, tong: b.tong, thu: b.thu, gc: b.gc, gd: b.gd, gn: b.gn } : null };
  }).filter(function (x) { return x; }).sort(function (a, b) { return a.tang - b.tang || (a.ten < b.ten ? -1 : 1); });
}
function saveBill_(p, se) {
  var th = month_(p.thang), ph = str_(p.ph), room = rooms_().filter(function (r) { return r.ma === ph; })[0];
  if (!room) throw new Error('Không tìm thấy phòng.');
  var B = bills_(), cf = cfg_(), cur = B.filter(function (b) { return b.ph === ph && b.thang === th; })[0];
  var P = ppl_().filter(function (x) { return x.ph === ph && !x.ra; });
  if (!P.length && !cur) throw new Error('Phòng ' + room.ten + ' đang trống, không lập phiếu.');
  var lr = lastRead_(B, ph, th), d0 = cur ? cur.d0 : (lr ? lr.d1 : room.dien0), n0 = cur ? cur.n0 : (lr ? lr.n1 : room.nuoc0);
  if (admin_(se) && p.d0 !== undefined && p.d0 !== '') d0 = num_(p.d0);
  if (admin_(se) && p.n0 !== undefined && p.n0 !== '') n0 = num_(p.n0);
  var nm = p.nm === 'tien' ? 'tien' : 'so', d1 = num_(p.d1), n1 = num_(p.n1), gia = num_(p.gia), tnuocTay = Math.round(num_(p.tnuoc));
  if (p.d1 === '' || p.d1 == null) throw new Error('Nhập số điện cuối kỳ.');
  if (d1 < d0) throw new Error('Số điện cuối (' + d1 + ') nhỏ hơn số đầu (' + d0 + ').');
  if (nm === 'tien') { n1 = n0; if (!(tnuocTay >= 0)) throw new Error('Tiền nước không hợp lệ.'); }
  else {
    if (p.n1 === '' || p.n1 == null) throw new Error('Nhập số nước cuối kỳ.');
    if (n1 < n0) throw new Error('Số nước cuối (' + n1 + ') nhỏ hơn số đầu (' + n0 + ').');
  }
  if (gia < 0) throw new Error('Giá thuê không được âm.');
  var gd = cur ? cur.gd : cf.gia_dien, gn = cur ? cur.gn : cf.gia_nuoc;
  var phi = (p.phi || []).map(function (x) { return { ten: str_(x.ten), tien: Math.round(num_(x.tien)) }; }).filter(function (x) { return x.ten || x.tien; });
  phi.forEach(function (x) { if (!x.ten) throw new Error('Mỗi khoản phí khác cần có tên.'); });
  var khac = phi.reduce(function (s, x) { return s + x.tien; }, 0), tdien = Math.round((d1 - d0) * gd), tnuoc = nm === 'tien' ? tnuocTay : Math.round((n1 - n0) * gn), tong = Math.round(gia) + tdien + tnuoc + khac;
  var sh = sheet_(P_PT), id = 'PT' + th.replace('-', '') + '-' + ph, row;
  var rep = P.filter(function (x) { return x.dd; })[0] || P[0], nguoi = rep ? rep.ten : (cur ? cur.nguoi : '');
  if (cur) {
    if (tong < cur.thu) throw new Error('Tổng mới (' + tong + ') nhỏ hơn số tiền đã thu (' + cur.thu + '). Hãy xóa bớt khoản thu trước.');
    row = cur.row;
  } else { row = lastRow_(sh, 1) + 1; ensureRows_(sh, row); }
  sh.getRange(row, 1, 1, 20).setValues([[id, th, ph, nguoi, Math.round(gia), d0, d1, tdien, n0, n1, tnuoc, khac, JSON.stringify(phi), tong, cur ? cur.thu : 0, cur ? parseDate_(cur.lap) : parseDate_(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd')), str_(p.gc), gd, gn, nm]]);
  log_(se, cur ? 'Sửa phiếu thu' : 'Lập phiếu thu', id, room.ten + ' · ' + th + ' · tổng ' + tong + (cur && cur.tong !== tong ? ' (trước ' + cur.tong + ')' : ''));
  return { id: id, tong: tong };
}
function getBill_(p, se) {
  var id = str_(p.id), b = bills_().filter(function (x) { return x.id === id; })[0];
  if (!b) throw new Error('Không tìm thấy phiếu.');
  var room = rooms_().filter(function (r) { return r.ma === b.ph; })[0] || { ten: b.ph, tang: 0 }, cf = cfg_();
  var pay = pays_().filter(function (x) { return x.id === id; }), tong = 0;
  var noCu = 0; bills_().forEach(function (x) { if (x.ph === b.ph && x.thang < b.thang) noCu += x.tong - x.thu; });
  var ng = ppl_().filter(function (x) { return x.ph === b.ph && !x.ra; }), rep = ng.filter(function (x) { return x.dd; })[0] || ng[0];
  return { id: b.id, thang: b.thang, ph: b.ph, phong: room.ten, tang: room.tang, nguoi: b.nguoi, sdt: rep ? rep.sdt : '', loai: room.loai, soNguoi: room.loai === 'kios' ? 0 : ng.length, gia: b.gia, d0: b.d0, d1: b.d1, tdien: b.tdien, gd: b.gd, n0: b.n0, n1: b.n1, tnuoc: b.tnuoc, nm: b.nm, gn: b.gn, phi: b.phi, khac: b.khac, tong: b.tong, thu: b.thu, gc: b.gc, lap: dmy_(parseDate_(b.lap)), noCu: noCu,
    pay: pay.map(function (x) { return { row: x.row, ngay: x.ngay, tien: x.tien, ht: x.ht, gc: x.gc, u: x.u }; }), cfg: { ten: cf.ten, diachi: cf.diachi, sdt: cf.sdt, nganhang: cf.nganhang } };
}
function syncPaid_(id) {
  var sum = 0; pays_().forEach(function (x) { if (x.id === id) sum += x.tien; });
  var b = bills_().filter(function (x) { return x.id === id; })[0];
  if (b) sheet_(P_PT).getRange(b.row, 15).setValue(sum);
  return sum;
}
function payBill_(p, se) {
  var id = str_(p.id), b = bills_().filter(function (x) { return x.id === id; })[0], tien = Math.round(num_(p.tien));
  if (!b) throw new Error('Không tìm thấy phiếu.');
  if (!(tien > 0)) throw new Error('Số tiền thu phải lớn hơn 0.');
  var con = b.tong - b.thu;
  if (tien > con) throw new Error('Số tiền thu (' + tien + ') lớn hơn số còn lại (' + con + ').');
  var ht = str_(p.ht) || 'Tiền mặt', sh = sheet_(P_THU), row = lastRow_(sh, 1) + 1; ensureRows_(sh, row);
  sh.getRange(row, 1, 1, 7).setValues([[p.ngay ? parseDate_(p.ngay) : parseDate_(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd')), id, b.ph, tien, ht, str_(p.gc), se.u]]);
  var sum = syncPaid_(id);
  log_(se, 'Thu tiền phòng', id, tien + ' (' + ht + ') · còn ' + (b.tong - sum));
  return { id: id, thu: sum, con: b.tong - sum };
}
function delPay_(p, se) {
  var row = Math.round(num_(p.row)), x = pays_().filter(function (y) { return y.row === row; })[0];
  if (!x) throw new Error('Không tìm thấy khoản thu.');
  sheet_(P_THU).deleteRow(row); syncPaid_(x.id);
  log_(se, 'Xóa khoản thu', x.id, x.tien + ' · ' + x.ngay);
  return { id: x.id };
}
function delBill_(p, se) {
  var id = str_(p.id), b = bills_().filter(function (x) { return x.id === id; })[0];
  if (!b) throw new Error('Không tìm thấy phiếu.');
  var P = pays_().filter(function (x) { return x.id === id; }).sort(function (a, c) { return c.row - a.row; });
  var sh = sheet_(P_THU); P.forEach(function (x) { sh.deleteRow(x.row); });
  sheet_(P_PT).deleteRow(b.row);
  log_(se, 'Xóa phiếu thu', id, 'tổng ' + b.tong + ', đã thu ' + b.thu + ', ' + P.length + ' khoản thu bị xóa');
  return { id: id };
}
function bills_list_(p, se) {
  var R = {}; rooms_().forEach(function (r) { R[r.ma] = r; });
  var th = str_(p.thang);
  return bills_().filter(function (b) { return !th || b.thang === th; }).map(function (b) { var r = R[b.ph]; return { id: b.id, thang: b.thang, ph: b.ph, phong: r ? r.ten : b.ph, tang: r ? r.tang : 0, nguoi: b.nguoi, tong: b.tong, thu: b.thu }; });
}

/* ---------- tổng quan ---------- */
function dash_(p, se) {
  var th = p.thang ? month_(p.thang) : nowMonth_(), R = rooms_().filter(function (r) { return r.on; }), P = ppl_(), C = cocs_(), B = bills_();
  var occ = {}; P.forEach(function (x) { if (!x.ra) occ[x.ph] = (occ[x.ph] || 0) + 1; });
  var held = {}; C.forEach(function (c) { if (c.tt === 'Đang giữ') held[c.ph] = 1; });
  var rooms = R.length, co = 0, coc = 0, ng = 0, tang = {}, daDu = 0;
  R.forEach(function (r) {
    var t = tang[r.tang] = tang[r.tang] || { tang: r.tang, tong: 0, co: 0 };
    t.tong++;
    if (occ[r.ma]) { co++; t.co++; if (r.loai !== 'kios') { ng += occ[r.ma]; if (occ[r.ma] >= r.max) daDu++; } } else if (held[r.ma]) coc++;
  });
  var m = { phai: 0, thu: 0, so: 0 }, tongNo = 0, ds = [];
  var RM = {}; rooms_().forEach(function (r) { RM[r.ma] = r; });
  B.forEach(function (b) {
    if (b.thang === th) { m.phai += b.tong; m.thu += b.thu; m.so++; }
    if (b.tong - b.thu > 0) { tongNo += b.tong - b.thu; ds.push({ id: b.id, thang: b.thang, phong: RM[b.ph] ? RM[b.ph].ten : b.ph, nguoi: b.nguoi, con: b.tong - b.thu }); }
  });
  ds.sort(function (a, b) { return a.thang < b.thang ? -1 : a.thang > b.thang ? 1 : 0; });
  var giu = 0, sapVao = []; C.forEach(function (c) { if (c.tt === 'Đang giữ' || c.tt === 'Đã vào ở') giu += c.tien; if (c.tt === 'Đang giữ') sapVao.push({ id: c.id, ten: c.ten, phong: RM[c.ph] ? RM[c.ph].ten : c.ph, vao: c.vao, tien: c.tien }); });
  var hdHet = [], t0 = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), t30 = Utilities.formatDate(new Date(Date.now() + 30 * 86400000), TZ, 'yyyy-MM-dd');
  hds_().forEach(function (h) { if (h.tt === 'Hiệu lực' && h.den && h.den <= t30) hdHet.push({ id: h.id, ten: h.ten, phong: RM[h.ph] ? RM[h.ph].ten : h.ph, den: h.den, het: h.den < t0 }); });
  hdHet.sort(function (a, b) { return a.den < b.den ? -1 : 1; });
  var chuaLap = 0; Object.keys(occ).forEach(function (ph) { if (!B.some(function (b) { return b.ph === ph && b.thang === th; })) chuaLap++; });
  return { thang: th, phong: rooms, co: co, full: co, daDu: daDu, coc: coc, trong: rooms - co - coc, nguoi: ng, tang: Object.keys(tang).map(function (k) { return tang[k]; }).sort(function (a, b) { return a.tang - b.tang; }),
    phai: m.phai, thu: m.thu, conThang: m.phai - m.thu, soPhieu: m.so, chuaLap: chuaLap, tongNo: tongNo, ds: ds.slice(0, 20), giu: giu, sapVao: sapVao.slice(0, 10), hdHet: hdHet.slice(0, 10) };
}



/* ---------- ảnh CCCD (lưu trong thư mục riêng trên Google Drive của chủ file) ---------- */
function kvSet_(key, val, mota) {
  var s = ss_().getSheetByName(P_CAI), v = s.getRange(2, 1, Math.max(1, s.getLastRow() - 1), 1).getValues(), row = 0;
  for (var i = 0; i < v.length; i++) if (String(v[i][0]) === key) { row = i + 2; break; }
  if (!row) { row = s.getLastRow() + 1; s.getRange(row, 1).setValue(key); s.getRange(row, 3).setValue(mota || key); }
  s.getRange(row, 2).setValue(val);
}
function cccdFolder_() {
  var id = String(cfg_().cccd_folder || '');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder('RENTFLOW - Ảnh CCCD (không chia sẻ)');
  kvSet_('cccd_folder', f.getId(), 'Thư mục Drive chứa ảnh CCCD');
  return f;
}
function cccdUp_(p, se) {
  var id = str_(p.id), side = p.side === 'sau' ? 'sau' : 'truoc', x = ppl_().filter(function (y) { return y.id === id; })[0];
  if (!x) throw new Error('Không tìm thấy người ở.');
  var d = String(p.data || ''), k = d.indexOf(';base64,'), head = d.slice(0, k), isPng = head === 'data:image/png';
  if (k < 0 || (head !== 'data:image/jpeg' && !isPng)) throw new Error('Chỉ nhận ảnh JPG hoặc PNG.');
  var b64 = d.slice(k + 8);
  if (b64.length > 4000000) throw new Error('Ảnh quá lớn, hãy chọn ảnh nhỏ hơn.');
  var blob = Utilities.newBlob(Utilities.base64Decode(b64), isPng ? 'image/png' : 'image/jpeg', 'CCCD-' + id + '-' + side + (isPng ? '.png' : '.jpg'));
  var file = cccdFolder_().createFile(blob), col = side === 'truoc' ? 12 : 13, sh = sheet_(P_NG), old = side === 'truoc' ? x.fT : x.fS;
  sh.getRange(x.row, col).setValue(file.getId());
  if (old) { try { DriveApp.getFileById(old).setTrashed(true); } catch (e) {} }
  log_(se, 'Thêm ảnh CCCD', id, x.ten + ' · mặt ' + (side === 'truoc' ? 'trước' : 'sau'));
  return { id: id, side: side };
}
function cccdGet_(p, se) {
  var id = str_(p.id), side = p.side === 'sau' ? 'sau' : 'truoc', x = ppl_().filter(function (y) { return y.id === id; })[0];
  if (!x) throw new Error('Không tìm thấy người ở.');
  var fid = side === 'truoc' ? x.fT : x.fS;
  if (!fid) throw new Error('Chưa có ảnh mặt này.');
  var blob = DriveApp.getFileById(fid).getBlob();
  log_(se, 'Xem ảnh CCCD', id, x.ten + ' · mặt ' + (side === 'truoc' ? 'trước' : 'sau'));
  return { data: 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes()) };
}
function cccdDel_(p, se) {
  var id = str_(p.id), side = p.side === 'sau' ? 'sau' : 'truoc', x = ppl_().filter(function (y) { return y.id === id; })[0];
  if (!x) throw new Error('Không tìm thấy người ở.');
  var fid = side === 'truoc' ? x.fT : x.fS;
  if (fid) { try { DriveApp.getFileById(fid).setTrashed(true); } catch (e) {} }
  sheet_(P_NG).getRange(x.row, side === 'truoc' ? 12 : 13).setValue('');
  log_(se, 'Xóa ảnh CCCD', id, x.ten + ' · mặt ' + (side === 'truoc' ? 'trước' : 'sau'));
  return { id: id };
}

/* ---------- hợp đồng ---------- */
function hds_() {
  return rd_(P_HD, 16).map(function (r, i) {
    return { row: i + 2, id: str_(r[0]), ph: str_(r[1]), ten: str_(r[2]), cccd: str_(r[3]), sdt: str_(r[4]), ky: key_(r[5]), tu: key_(r[6]), den: key_(r[7]), gia: num_(r[8]), coc: num_(r[9]), ngayThu: num_(r[10]), soNguoi: num_(r[11]), gc: str_(r[12]), tt: str_(r[13]) || 'Hiệu lực', gd: num_(r[14]), gn: num_(r[15]) };
  }).filter(function (r) { return r.id; });
}
function hdView_(h, RM, se) {
  var r = RM[h.ph], t = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), tt = h.tt === 'Hiệu lực' && h.den && h.den < t ? 'Hết hạn' : h.tt;
  return { id: h.id, ph: h.ph, phong: r ? r.ten : h.ph, tang: r ? r.tang : 0, loai: r ? r.loai : 'nha', ten: h.ten, cccd: mask_(h.cccd, se), sdt: h.sdt, ky: h.ky, tu: h.tu, den: h.den, gia: h.gia, coc: h.coc, ngayThu: h.ngayThu, soNguoi: h.soNguoi, gc: h.gc, tt: tt, gd: h.gd, gn: h.gn };
}
function contracts_(p, se) {
  var RM = {}; rooms_().forEach(function (r) { RM[r.ma] = r; });
  return hds_().map(function (h) { return hdView_(h, RM, se); }).sort(function (a, b) { return a.tu < b.tu ? 1 : a.tu > b.tu ? -1 : 0; });
}
function getContract_(p, se) {
  var id = str_(p.id), h = hds_().filter(function (x) { return x.id === id; })[0];
  if (!h) throw new Error('Không tìm thấy hợp đồng.');
  var RM = {}; rooms_().forEach(function (r) { RM[r.ma] = r; });
  var v = hdView_(h, RM, se), cf = cfg_();
  v.cfg = { ten: cf.ten, diachi: cf.diachi, sdt: cf.sdt, chu_nha: cf.chu_nha, noi_quy: String(cf.noi_quy || ''), phi: phiText_(cf.phi) };
  return v;
}
function saveContract_(p, se) {
  var id = str_(p.id), ph = str_(p.ph), room = rooms_().filter(function (r) { return r.ma === ph; })[0];
  if (!room) throw new Error('Chọn phòng.');
  var ten = str_(p.ten), cccd = str_(p.cccd).replace(/\s/g, ''), sdt = str_(p.sdt).replace(/[\s.]/g, ''), nid = str_(p.nguoi), old = null;
  if (nid) { var n = ppl_().filter(function (x) { return x.id === nid; })[0]; if (n) { ten = ten || n.ten; if (!cccd) cccd = n.cccd; if (!sdt) sdt = n.sdt; } }
  var H = hds_();
  if (id) { if (!admin_(se)) throw new Error('Chỉ quản trị viên được sửa hợp đồng.'); old = H.filter(function (x) { return x.id === id; })[0]; if (!old) throw new Error('Không tìm thấy hợp đồng.'); if (!cccd && old.ten === ten) cccd = old.cccd; }
  if (!ten) throw new Error('Cần họ tên bên thuê.');
  if (cccd && !/^(\d{9}|\d{12})$/.test(cccd)) throw new Error('CCCD gồm 12 số (hoặc CMND 9 số).');
  if (!cccd) throw new Error('Cần số CCCD của bên thuê (nhập ở phần Người ở trước).');
  if (!p.tu || !p.den) throw new Error('Cần ngày bắt đầu và ngày kết thúc.');
  var tu = parseDate_(p.tu), den = parseDate_(p.den), ky = p.ky ? parseDate_(p.ky) : tu;
  if (key_(den) <= key_(tu)) throw new Error('Ngày kết thúc phải sau ngày bắt đầu.');
  var gia = Math.round(num_(p.gia)), coc = Math.round(num_(p.coc));
  if (gia < 0 || coc < 0) throw new Error('Giá thuê và tiền cọc không được âm.');
  var sh = sheet_(P_HD), row, cf = cfg_();
  if (old) row = old.row;
  else { id = nextId_('HD' + key_(tu).slice(0, 4) + '-', H.map(function (x) { return x.id; })); row = lastRow_(sh, 1) + 1; ensureRows_(sh, row); }
  var sn = room.loai === 'kios' ? 0 : ppl_().filter(function (x) { return x.ph === ph && !x.ra; }).length;
  sh.getRange(row, 1, 1, 16).setValues([[id, ph, ten, cccd, sdt, ky, tu, den, gia, coc, cf.ngay_thu, sn, str_(p.gc), old ? old.tt : 'Hiệu lực', old ? old.gd : cf.gia_dien, old ? old.gn : cf.gia_nuoc]]);
  log_(se, old ? 'Sửa hợp đồng' : 'Lập hợp đồng', id, ten + ' · phòng ' + room.ten + ' · ' + key_(tu) + ' đến ' + key_(den));
  return { id: id };
}
function endContract_(p, se) {
  var id = str_(p.id), h = hds_().filter(function (x) { return x.id === id; })[0];
  if (!h) throw new Error('Không tìm thấy hợp đồng.');
  sheet_(P_HD).getRange(h.row, 14).setValue('Đã thanh lý');
  log_(se, 'Thanh lý hợp đồng', id, h.ten); return { id: id };
}
function delContract_(p, se) {
  var id = str_(p.id), h = hds_().filter(function (x) { return x.id === id; })[0];
  if (!h) throw new Error('Không tìm thấy hợp đồng.');
  sheet_(P_HD).deleteRow(h.row); log_(se, 'Xóa hợp đồng', id, h.ten); return { id: id };
}

/* ---------- nhật ký từng phòng ---------- */
function roomHist_(p, se) {
  var ph = str_(p.ph), RM = {}; rooms_().forEach(function (r) { RM[r.ma] = r; });
  var room = ph ? RM[ph] : { ma: '', ten: 'Tất cả phòng', tang: 0, gia: 0, loai: 'nha' };
  if (!room) throw new Error('Không tìm thấy phòng.');
  function ok(x) { return !ph || x.ph === ph; }
  function pn(x) { return RM[x.ph] ? 'Phòng ' + RM[x.ph].ten : x.ph; }
  var P = ppl_().filter(ok), C = cocs_().filter(ok), B = bills_().filter(ok), Y = pays_().filter(ok);
  var ev = [], bm = {}; B.forEach(function (b) { bm[b.id] = b; });
  P.forEach(function (x) { if (x.vao) ev.push({ ph: pn(x), k: x.vao, loai: 'Người ở', nd: x.ten + ' vào ở' + (x.dd ? ' (đại diện)' : '') }); if (x.ra) ev.push({ ph: pn(x), k: x.ra, loai: 'Người ở', nd: x.ten + ' trả phòng' }); });
  C.forEach(function (c) {
    if (c.ngay) ev.push({ ph: pn(c), k: c.ngay, loai: 'Đặt cọc', nd: 'Nhận cọc của ' + c.ten, tien: c.tien });
    if (c.tt === 'Đã hoàn' && c.kt) ev.push({ ph: pn(c), k: c.kt, loai: 'Đặt cọc', nd: 'Hoàn cọc cho ' + c.ten, tien: -c.hoan });
    if (c.tt === 'Mất cọc' && c.kt) ev.push({ ph: pn(c), k: c.kt, loai: 'Đặt cọc', nd: c.ten + ' mất cọc', tien: 0 });
  });
  B.forEach(function (b) { if (b.lap) ev.push({ ph: pn(b), k: b.lap, loai: 'Phiếu thu', nd: 'Lập phiếu tháng ' + b.thang + ' (điện ' + (b.d1 - b.d0) + ' số, nước ' + (b.n1 - b.n0) + ' khối)', tien: b.tong }); });
  Y.forEach(function (y) { var b = bm[y.id]; ev.push({ ph: pn(y), k: y.key, loai: 'Thu tiền', nd: 'Thu tiền phiếu tháng ' + (b ? b.thang : y.id) + ' (' + y.ht + ')' + (y.gc ? ' · ' + y.gc : ''), tien: y.tien }); });
  ev.sort(function (a, b) { return a.k < b.k ? 1 : a.k > b.k ? -1 : 0; });
  return { room: { ma: room.ma, ten: room.ten, tang: room.tang, gia: room.gia, loai: room.loai },
    people: P.map(function (x) { return { ten: x.ten, cccd: mask_(x.cccd, se), sdt: x.sdt, xe: x.xe, bs: x.bs, vao: x.vao, ra: x.ra, dd: x.dd }; }),
    bills: B.sort(function (a, b) { return a.thang < b.thang ? -1 : 1; }).map(function (b) { return { thang: b.thang, gia: b.gia, d0: b.d0, d1: b.d1, tdien: b.tdien, n0: b.n0, n1: b.n1, tnuoc: b.tnuoc, khac: b.khac, tong: b.tong, thu: b.thu }; }),
    cocs: C.map(function (c) { return { ten: c.ten, ngay: c.ngay, tien: c.tien, tt: c.tt, kt: c.kt, hoan: c.hoan }; }), ev: ev };
}

/* ---------- người dùng ---------- */
function listUsers_(p, se) {
  return userRows_().map(function (u) { return { u: u.u, name: u.name, role: u.role, active: u.active, must: u.must }; });
}
function addUser_(p, se) {
  var u = str_(p.u).toLowerCase(), name = str_(p.name), role = p.role === 'admin' ? 'admin' : 'staff';
  if (!/^[a-z0-9._-]{3,30}$/.test(u)) throw new Error('Tên đăng nhập 3-30 ký tự: chữ thường không dấu, số, . _ -');
  if (findUser_(u)) throw new Error('Tên đăng nhập này đã tồn tại.');
  var pass = str_(p.pass) || tempPass_();
  if (pass.length < 8) throw new Error('Mật khẩu tối thiểu 8 ký tự.');
  createUser_(u, pass, true, name || u, role);
  log_(se, 'Tạo tài khoản', u, role);
  return { u: u, pass: pass };
}
function resetUser_(p, se) {
  var u = findUser_(str_(p.u)); if (!u) throw new Error('Không có tài khoản này.');
  var pass = tempPass_(); setPass_(u.u, pass, true);
  log_(se, 'Đặt lại mật khẩu', u.u, '');
  return { u: u.u, pass: pass };
}
function setUser_(p, se) {
  var u = findUser_(str_(p.u)); if (!u) throw new Error('Không có tài khoản này.');
  var sh = users_(true), active = p.active === undefined ? u.active : p.active === true, role = p.role === undefined ? u.role : (p.role === 'admin' ? 'admin' : 'staff');
  var admins = userRows_().filter(function (x) { return x.role === 'admin' && x.active && x.u !== u.u; }).length;
  if (u.u === se.u && (!active || role !== 'admin')) throw new Error('Không thể khóa hoặc hạ quyền chính tài khoản đang đăng nhập.');
  if ((!active || role !== 'admin') && u.role === 'admin' && u.active && !admins) throw new Error('Phải còn ít nhất một quản trị viên đang hoạt động.');
  sh.getRange(u.row, 7).setValue(active); sh.getRange(u.row, 6).setValue(role);
  if (p.name !== undefined && str_(p.name)) sh.getRange(u.row, 5).setValue(str_(p.name));
  log_(se, 'Sửa tài khoản', u.u, (active ? 'hoạt động' : 'khóa') + ', ' + role);
  return { u: u.u };
}

var ACTIONS_ = {
  me: { fn: me_ }, setCfg: { write: true, admin: true, fn: setCfg_ },
  rooms: { fn: rooms_view_ }, saveRoom: { write: true, admin: true, fn: saveRoom_ }, delRoom: { write: true, admin: true, fn: delRoom_ },
  tenants: { fn: tenants_ }, saveTenant: { write: true, fn: saveTenant_ }, moveOut: { write: true, fn: moveOut_ }, delTenant: { write: true, admin: true, fn: delTenant_ },
  deposits: { fn: deposits_ }, saveDeposit: { write: true, fn: saveDeposit_ }, depositAct: { write: true, fn: depositAct_ }, delDeposit: { write: true, admin: true, fn: delDeposit_ },
  billMonth: { fn: billMonth_ }, saveBill: { write: true, fn: saveBill_ }, getBill: { fn: getBill_ }, payBill: { write: true, fn: payBill_ }, delPay: { write: true, admin: true, fn: delPay_ }, delBill: { write: true, admin: true, fn: delBill_ }, bills: { fn: bills_list_ },
  cccdUp: { write: true, fn: cccdUp_ }, cccdGet: { admin: true, fn: cccdGet_ }, cccdDel: { write: true, admin: true, fn: cccdDel_ },
  contracts: { fn: contracts_ }, getContract: { fn: getContract_ }, saveContract: { write: true, fn: saveContract_ }, endContract: { write: true, admin: true, fn: endContract_ }, delContract: { write: true, admin: true, fn: delContract_ },
  dash: { fn: dash_ }, roomHist: { fn: roomHist_ },
  users: { admin: true, fn: listUsers_ }, addUser: { write: true, admin: true, fn: addUser_ }, resetUser: { write: true, admin: true, fn: resetUser_ }, setUser: { write: true, admin: true, fn: setUser_ }
};

/* ---------- giao diện (nhúng sẵn) ---------- */
var HTML_ = String.raw`<!DOCTYPE html>
<html lang="vi">
<head>
<base target="_top">
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="theme-color" content="#065f46">
<title>RENTFLOW – Rental Management</title>
<style>
:root{--p:#047857;--p2:#065f46;--p3:#d1fae5;--p4:#ecfdf5;--ink:#0f172a;--mut:#64748b;--line:#e2e8f0;--bg:#f1f5f9;--card:#fff;--red:#dc2626;--amb:#d97706;--blue:#2563eb;--r:14px;--sh:0 1px 2px rgba(15,23,42,.06),0 4px 14px rgba(15,23,42,.05)}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
html{-webkit-text-size-adjust:100%}
body{margin:0;font:15px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif;background:var(--bg);color:var(--ink)}
.hidden{display:none!important}
svg.i{width:20px;height:20px;fill:none;stroke:currentColor;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round;flex:none}
h1,h2,h3{margin:0;line-height:1.25}
h2.pt{font-size:22px;font-weight:750;letter-spacing:-.01em}
h3{font-size:15px;font-weight:700}
.sub{color:var(--mut);font-size:13.5px;margin:3px 0 0}
.mut{color:var(--mut);font-size:13px}
input,select,textarea,button{font:inherit;color:inherit}
input,select,textarea{width:100%;min-height:44px;padding:10px 12px;border:1px solid var(--line);border-radius:10px;background:#fff;transition:border-color .15s,box-shadow .15s}
input:focus,select:focus,textarea:focus{outline:0;border-color:var(--p);box-shadow:0 0 0 3px rgba(4,120,87,.15)}
label{display:block;font-size:12.5px;font-weight:600;color:#475569;margin:12px 0 5px}
.btn{display:inline-flex;align-items:center;justify-content:center;gap:8px;min-height:44px;padding:0 18px;border:0;border-radius:10px;background:var(--p);color:#fff;font-weight:650;cursor:pointer;transition:background .15s,transform .05s}
.btn:hover{background:var(--p2)}.btn:active{transform:scale(.98)}
.btn.sec{background:#fff;color:var(--ink);border:1px solid var(--line)}.btn.sec:hover{background:#f8fafc}
.btn.soft{background:var(--p4);color:var(--p2)}.btn.soft:hover{background:var(--p3)}
.btn.red{background:var(--red)}.btn.red:hover{background:#b91c1c}
.btn.sm{min-height:36px;padding:0 12px;font-size:13.5px;border-radius:9px}
.btn.block{width:100%}
.btn:disabled{opacity:.55;cursor:not-allowed}
.card{background:var(--card);border-radius:var(--r);box-shadow:var(--sh);padding:16px;margin-bottom:14px}
.card.flat{box-shadow:none;border:1px solid var(--line)}
.row{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,230px),1fr));gap:0 12px}
.bar{display:flex;gap:10px;align-items:center;justify-content:space-between;margin-bottom:16px;flex-wrap:wrap}
.search{position:relative;flex:1;min-width:200px}
.search svg{position:absolute;left:12px;top:12px;color:var(--mut)}
.search input{padding-left:40px}
.grid{display:grid;gap:12px;grid-template-columns:1fr}
.kpis{display:grid;gap:12px;grid-template-columns:repeat(2,1fr);margin-bottom:14px}
.kpi{background:var(--card);border-radius:var(--r);box-shadow:var(--sh);padding:14px 16px}
.kpi small{color:var(--mut);font-size:12.5px;font-weight:600;display:block}
.kpi b{display:block;font-size:18px;font-weight:750;margin-top:4px;letter-spacing:-.01em}
.kpi span{font-size:12.5px;color:var(--mut)}
.kpi.g b{color:var(--p)}.kpi.a b{color:var(--amb)}.kpi.b b{color:var(--blue)}
.li{display:flex;gap:12px;align-items:center;justify-content:space-between}
.li .l{min-width:0}.li .l b{display:block;font-weight:650;overflow:hidden;text-overflow:ellipsis}
.li .r{text-align:right;flex:none}
.click{cursor:pointer;transition:box-shadow .15s,transform .1s}.click:hover{box-shadow:0 2px 4px rgba(15,23,42,.08),0 8px 22px rgba(15,23,42,.09)}
.tag{display:inline-block;padding:2px 10px;border-radius:99px;font-size:12px;font-weight:650;background:#e2e8f0;color:#334155}
.tag.ok{background:var(--p3);color:var(--p2)}.tag.low{background:#fef3c7;color:#92400e}.tag.out{background:#fee2e2;color:#991b1b}
.empty{text-align:center;color:var(--mut);padding:36px 12px}
.empty svg{width:40px;height:40px;opacity:.45;margin-bottom:8px}
.sk{height:64px;border-radius:var(--r);background:linear-gradient(90deg,#e8edf3 25%,#f4f7fa 50%,#e8edf3 75%);background-size:200% 100%;animation:sk 1.2s infinite;margin-bottom:12px}
@keyframes sk{to{background-position:-200% 0}}
.line{display:grid;grid-template-columns:1fr 84px;gap:8px;padding:12px;border:1px solid var(--line);border-radius:12px;margin-bottom:10px;background:#fcfdfd;position:relative}
.line .lm{grid-column:1/-1}
.line .ft{grid-column:1/-1;display:flex;justify-content:space-between;align-items:center;font-size:13px;color:var(--mut)}
.line .x{background:none;border:0;color:var(--red);cursor:pointer;padding:4px;min-height:0;width:auto}
.line.p3{grid-template-columns:90px 1fr}
.tot{display:flex;justify-content:space-between;align-items:center;padding:14px 16px;background:var(--p4);border-radius:12px;margin:14px 0 12px}
.tot b{font-size:20px;color:var(--p2)}
.chart{display:flex;align-items:flex-end;gap:8px;height:120px;margin-top:10px}
.chart div{flex:1;display:flex;flex-direction:column;justify-content:flex-end;align-items:center;height:100%;font-size:11px;color:var(--mut)}
.chart i{display:block;width:100%;max-width:34px;background:linear-gradient(var(--p),#34d399);border-radius:6px 6px 0 0;min-height:3px}
table{width:100%;border-collapse:collapse}
th,td{padding:8px 8px;border-bottom:1px solid var(--line);text-align:left;font-size:14px}
th{font-size:12px;text-transform:uppercase;letter-spacing:.04em;color:var(--mut);background:#f8fafc}
.n{text-align:right}
/* đăng nhập */
.auth{min-height:100vh;display:flex}
.auth .hero{display:none;flex:1;background:linear-gradient(145deg,#064e3b,#047857 60%,#10b981);color:#fff;padding:56px;flex-direction:column;justify-content:center}
.auth .hero h1{font-size:38px;font-weight:800;letter-spacing:-.02em;margin-bottom:14px}
.auth .hero p{font-size:17px;opacity:.9;max-width:420px}
.auth .hero ul{margin:26px 0 0;padding:0;list-style:none;opacity:.92}.auth .hero li{margin:8px 0}
.auth .form{flex:1;display:flex;align-items:center;justify-content:center;padding:20px}
.auth .box{width:100%;max-width:390px}
.auth .logo{display:flex;align-items:center;gap:10px;font-weight:800;font-size:19px;color:var(--p2);margin-bottom:24px}
.logo .m{width:40px;height:40px;border-radius:11px;background:var(--p);color:#fff;display:flex;align-items:center;justify-content:center}
.err{color:var(--red);font-size:13.5px;min-height:20px;margin:10px 0 2px}
.pw{position:relative}.pw button{position:absolute;right:4px;top:4px;min-height:36px;width:40px;background:none;border:0;color:var(--mut);cursor:pointer}
/* khung ứng dụng */
#app{display:flex;min-height:100vh}
#side{display:none}
#top{position:sticky;top:0;z-index:10;display:flex;align-items:center;justify-content:space-between;height:54px;padding:0 14px;background:rgba(255,255,255,.92);backdrop-filter:blur(8px);border-bottom:1px solid var(--line)}
#top b{font-size:16px}
#wrap{flex:1;min-width:0}
main{padding:16px 14px 100px;max-width:1120px;margin:0 auto}
#bn{position:fixed;left:0;right:0;bottom:0;z-index:10;display:flex;background:#fff;border-top:1px solid var(--line);padding-bottom:env(safe-area-inset-bottom)}
#bn a{flex:1;display:flex;flex-direction:column;align-items:center;gap:2px;padding:8px 2px 7px;font-size:11px;color:var(--mut);cursor:pointer;font-weight:600}
#bn a.on{color:var(--p)}
.ov{position:fixed;inset:0;background:rgba(15,23,42,.45);z-index:30;display:flex;align-items:flex-end;justify-content:center}
.sheet{background:#fff;width:100%;max-width:520px;border-radius:20px 20px 0 0;padding:18px;max-height:85vh;overflow:auto}
.sheet .mi{display:flex;align-items:center;gap:12px;padding:13px 8px;border-radius:10px;cursor:pointer;font-weight:600}
.sheet .mi:hover{background:#f1f5f9}
#toast{position:fixed;left:50%;bottom:84px;transform:translateX(-50%);background:#0f172a;color:#fff;padding:11px 18px;border-radius:12px;z-index:50;max-width:92vw;white-space:pre-line;box-shadow:0 8px 28px rgba(0,0,0,.25);font-size:14px}
#toast.err{background:var(--red)}
/* hóa đơn */
.doc{background:#fff;border:1px solid var(--line);border-radius:6px;padding:26px;font-family:"Times New Roman",Times,serif;color:#000;max-width:800px;margin:0 auto}
.doc h1{text-align:center;margin:14px 0 4px;font-size:24px}
.doc .hd{display:flex;justify-content:space-between;gap:12px;border-bottom:2px solid #000;padding-bottom:10px}
.doc table th,.doc table td{border:1px solid #000;font-size:14px;color:#000;background:#fff;text-transform:none;letter-spacing:0}
.doc table th{background:#f1f1f1}
.doc .sig{display:flex;justify-content:space-around;margin-top:26px;text-align:center}
@media(min-width:760px){.kpi b{font-size:22px}.grid{grid-template-columns:repeat(2,1fr)}.kpis{grid-template-columns:repeat(4,1fr)}.auth .hero{display:flex}}
@media(min-width:900px){
 #side{display:flex;flex-direction:column;position:sticky;top:0;height:100vh;width:248px;flex:none;background:#fff;border-right:1px solid var(--line);padding:18px 12px}
 #side .brand{display:flex;gap:10px;align-items:center;font-weight:800;font-size:17px;color:var(--p2);padding:4px 8px 18px}
 #side nav{flex:1;overflow:auto}
 #side nav a{display:flex;gap:12px;align-items:center;padding:11px 12px;border-radius:10px;color:#334155;font-weight:600;cursor:pointer;margin-bottom:2px}
 #side nav a:hover{background:#f1f5f9}
 #side nav a.on{background:var(--p4);color:var(--p2)}
 #side .me{border-top:1px solid var(--line);padding:12px 8px 2px;font-size:13px}
 #top,#bn{display:none}
 main{padding:30px 34px 50px}
 #toast{bottom:28px}
 .line{grid-template-columns:1fr 90px 150px 1fr}
 .line .lm{grid-column:auto}.line .ft{grid-column:auto;flex-direction:column;align-items:flex-end;gap:4px;justify-content:center}
 .line.p3{grid-template-columns:1fr 90px 150px 1fr}
 .line:not(.p3){grid-template-columns:1fr 90px 1fr}
 .ov{align-items:center}.sheet{border-radius:18px}
}
@media(min-width:1300px){.grid{grid-template-columns:repeat(3,1fr)}}
.hm-top{display:flex;justify-content:space-between;align-items:center;gap:10px;margin:2px 0 14px}.hm-top h2{margin:0;font-size:26px;font-weight:800;color:#0b6b3a;letter-spacing:-.01em}.hm-top p{margin:3px 0 0;color:var(--mut);font-size:15px}
.hm-gear{flex:none;width:46px;height:46px;border-radius:14px;border:1px solid var(--line);background:#fff;color:#0b6b3a;display:flex;align-items:center;justify-content:center;cursor:pointer}.hm-gear svg{width:24px;height:24px}
.hm-hero{background:linear-gradient(135deg,#0a6e3a 0%,#18a257 100%);color:#fff;border-radius:22px;padding:18px 18px 16px;margin-bottom:14px;box-shadow:0 8px 24px rgba(10,110,58,.28)}
.hm-card{background:#fff;border-radius:22px;padding:18px;margin-bottom:14px;box-shadow:var(--sh);border:1px solid #d9efe2}
.hm-hh{display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap}.hm-hh>b{font-size:20px;font-weight:800}
.hm-tabs{display:inline-flex;background:#e8f3ec;border-radius:99px;padding:3px}.hm-tabs button{border:0;background:transparent;border-radius:99px;min-height:38px;padding:0 15px;font-size:15px;font-weight:700;color:#0b6b3a;cursor:pointer}.hm-tabs button.on{background:#fff;box-shadow:0 1px 4px rgba(0,0,0,.18)}
.hm-tabs.w{background:rgba(255,255,255,.22)}.hm-tabs.w button{color:#fff}.hm-tabs.w button.on{background:#fff;color:#0a6e3a}
.hm-hero .num,.hm-card .num{font-size:38px;font-weight:850;letter-spacing:-.02em;margin:12px 0 4px;line-height:1.1}.hm-card .num.g{color:#0b6b3a}
.hm-cmp{font-size:16px;font-weight:700}.hm-hero .hm-cmp{color:#d9ffe8}.hm-cmp.up{color:#0b8a4a}.hm-cmp.dn{color:#c92a2a}.hm-hero .hm-cmp.up{color:#c8ffdc}.hm-hero .hm-cmp.dn{color:#ffd0d0}
.hm-sub{font-size:15px;margin-top:6px;opacity:.9}.hm-card .hm-sub{color:var(--mut);opacity:1}
.hm-two{display:grid;grid-template-columns:1fr 1fr;gap:12px;margin-bottom:14px}
.hm-mini{border-radius:20px;padding:16px;cursor:pointer}.hm-mini small{display:block;font-size:16px;font-weight:700;color:#475569}.hm-mini b{display:block;font-size:24px;font-weight:850;margin:6px 0 4px;letter-spacing:-.01em}.hm-mini span{font-size:14.5px;color:#64748b}
.hm-mini.am{background:#fff4e0;border:1px solid #fbdca4}.hm-mini.am b{color:#c2570a}.hm-mini.bl{background:#e9f1ff;border:1px solid #bcd3fb}.hm-mini.bl b{color:#1d4ed8}
.hm-cal{border-radius:22px;overflow:hidden;background:#fff;box-shadow:var(--sh);margin-bottom:14px}.hm-ch{background:linear-gradient(135deg,#0a6e3a,#18a257);color:#fff;font-weight:800;font-size:17px;letter-spacing:.05em;padding:12px 18px}
.hm-cb{display:grid;grid-template-columns:1fr 1.3fr;text-align:center;padding:14px 8px}.hm-cb>div{padding:4px 6px}.hm-cb .am{border-left:1px solid var(--line)}.hm-cb small{display:block;font-size:17px;font-weight:700}.hm-cb .big{display:block;font-size:60px;line-height:1.05;font-weight:850;color:#0b6b3a}.hm-cb span{display:block;font-size:16px;font-weight:600;color:#334155}.hm-cb .am b{display:block;font-size:26px;font-weight:850;margin:4px 0}
.hm-nhac{background:#fff6dc;border:1px solid #f5dc93;border-radius:22px;padding:16px;margin-bottom:14px}.hm-nt{font-size:20px;font-weight:800;color:#a2420a;margin-bottom:8px}
.hm-nh{display:flex;align-items:center;gap:12px;padding:10px 0;border-top:1px solid #efd98c}.hm-nh:first-of-type{border-top:0}.hm-nh i{flex:none;width:46px;height:46px;border-radius:50%;background:#0b7a43;color:#fff;font-style:normal;font-weight:800;font-size:20px;display:flex;align-items:center;justify-content:center}.hm-nh div{flex:1;min-width:0}.hm-nh b{display:block;font-size:17px}.hm-nh span{font-size:14.5px;color:#64748b}.hm-nh em{flex:none;font-style:normal;background:#c8f0a8;color:#245c10;font-weight:800;font-size:15px;border-radius:99px;padding:6px 12px}
.hm-fg{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}.hm-ft{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:8px;min-height:94px;padding:10px 6px;background:#f2f8f4;border:1px solid #d9efe2;border-radius:18px;text-align:center;font-weight:700;font-size:15px;color:#0b4f2c;cursor:pointer}.hm-ft svg{width:30px;height:30px}
.hm-tel{flex:none;margin-left:6px;background:#0b7a43;color:#fff;border-radius:99px;padding:8px 14px;font-weight:700;font-size:15px;text-decoration:none}.hm-nh{cursor:pointer}.hm-nh em{background:#fde2c8}.hm-inl{display:none}.hm-ht{font-size:20px;font-weight:800;margin:6px 0 10px;color:#0b6b3a}
.hm-dr{position:fixed;left:0;right:0;z-index:9;background:#fff;border-radius:24px 24px 0 0;box-shadow:0 -8px 28px rgba(15,23,42,.18);padding:0 14px 16px;max-height:72vh;overflow:auto;transform:translateY(calc(100% - 58px));transition:transform .28s ease}.hm-dr.open{transform:translateY(0)}
.hm-hd{display:flex;flex-direction:column;align-items:center;gap:4px;padding:9px 0 12px;cursor:pointer;position:sticky;top:0;background:#fff}.hm-hd i{width:46px;height:5px;border-radius:99px;background:#cbd5e1}.hm-hd b{font-size:15px;color:#0b6b3a}
.hm-sw{display:flex;justify-content:space-between;align-items:center;gap:10px;padding:13px 2px;border-bottom:1px solid var(--line);font-size:17px;font-weight:650;margin:0;color:var(--ink)}.hm-sw input{width:26px;height:26px;min-height:0;flex:none}
@media(min-width:900px){.hm-dr{display:none}.hm-inl{display:block}.hm-fg{grid-template-columns:repeat(6,1fr)}.hm-hero .num,.hm-card .num{font-size:44px}}
@media print{body{background:#fff}#side,#top,#bn,.noprint,#toast{display:none!important}main{padding:0;max-width:none}.doc{border:0;padding:0;max-width:none}}

/* giao diện cũ (đơn giản) */
body.simple{background:#fff;font-size:16px}
body.simple #side,body.simple #bn{display:none!important}
body.simple #top{display:flex!important;background:#0f5132;color:#fff;border:0}
body.simple #top .btn.sec{background:transparent;color:#fff;border-color:rgba(255,255,255,.5)}
body.simple #top #thome{margin-right:8px}
body.simple #wrap{width:100%}
body.simple main{max-width:820px;padding:14px 12px 40px}
body.simple .card,body.simple .kpi{box-shadow:none;border:1px solid #cbd5e1;border-radius:6px}
body.simple .btn{border-radius:6px}
body.simple h2.pt{font-size:19px}
body.simple #toast{bottom:20px}
.shead{background:#14532d;color:#fff;text-align:center;padding:14px 10px;font-weight:800;font-size:18px;border-radius:4px;margin-bottom:10px}
.shead small{display:block;font-weight:400;font-size:13px;opacity:.9;margin-top:2px}
.tiles{display:grid;grid-template-columns:repeat(auto-fit,minmax(138px,1fr));gap:8px}
.tile{padding:14px 10px;color:#fff;cursor:pointer;border-radius:4px;display:flex;flex-direction:column;gap:2px;min-height:96px;justify-content:center}
.tile svg{width:26px;height:26px}.tile b{font-size:15px;letter-spacing:.02em}.tile span{font-size:12.5px;opacity:.92}
.t-g{background:#2e7d32}.t-b{background:#1565c0}.t-o{background:#ef6c00}.t-p{background:#6a1b9a}.t-t{background:#00838f}
.stitle{margin:16px 0 6px;font-weight:800;font-size:13px;color:#475569;letter-spacing:.04em}
.lks{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:6px}
.lk{display:flex;gap:8px;align-items:center;padding:12px 10px;border:1px solid #cbd5e1;background:#f8fafc;border-radius:4px;cursor:pointer;font-weight:600;font-size:14.5px}
.lk:hover{background:#e2e8f0}
.stab{border:1px solid #cbd5e1;border-radius:4px}
.sr{display:flex;justify-content:space-between;gap:10px;padding:9px 12px;border-bottom:1px solid #e2e8f0;font-size:15px}
.sr:last-child{border-bottom:0}.sr:nth-child(odd){background:#f8fafc}
.sbt{width:100%;border-collapse:collapse;min-width:520px;font-size:14.5px}
.sbt th{background:#14532d;color:#fff;padding:8px 6px;font-size:13px;text-align:left}
.sbt td{border-bottom:1px solid #e2e8f0;padding:3px 4px}
.sbt td.n{text-align:right;white-space:nowrap;padding-right:8px}
.sbt td.stt{width:30px;text-align:center;color:#64748b}
.sbt input{width:100%;padding:8px 6px;border:1px solid #cbd5e1;border-radius:4px;font-size:15px;min-height:0;height:auto}
.sbt td:nth-child(3) input{width:58px}.sbt td:nth-child(4) input{width:92px}
.sbt td:nth-child(2) input{min-width:170px}.sbt{min-width:640px}
.hdv{background:#fff;border:1px solid var(--line);border-radius:14px;padding:30px 34px;max-width:760px;margin:0 auto;color:#1a1a1a;font-family:system-ui,-apple-system,"Segoe UI",Roboto,Arial,sans-serif;box-sizing:border-box;overflow-x:auto}
.hdv .hv-t{font-size:26px;font-weight:800;color:#e0590d;line-height:1.25;overflow-wrap:anywhere}
.hdv .hv-s{color:#555;font-size:15px;line-height:1.55}.hdv .hv-sm{font-size:13px;color:#888}
.hdv .hv-o{border:0;border-top:3px solid #e0590d;margin:14px 0 18px}
.hdv h1{text-align:center;font-size:30px;margin:0;letter-spacing:.2px;color:#1a1a1a}
.hdv .hv-m{text-align:center;color:#666;font-size:15px;margin:4px 0 16px}
.hdv .hv-k{margin-bottom:14px;font-size:17px}
.hdv .hv-tb{width:100%;border-collapse:collapse;font-size:16px}
.hdv .hv-tb th{background:#f3efe8;text-align:left;padding:11px 12px;font-size:16px;color:#1a1a1a;text-transform:none;letter-spacing:0;border:0}
.hdv .hv-tb td{padding:13px 12px;border-bottom:1px solid #eee;border-top:0;border-left:0;border-right:0;color:#1a1a1a;background:#fff;font-size:16px}
.hdv .r{text-align:right;white-space:nowrap}
.hdv .hv-tot{border-top:3px solid #1a1a1a;margin-top:8px;padding:4px 12px 8px}
.hdv .hv-l{display:flex;justify-content:space-between;gap:12px;padding:5px 0;color:#555;font-size:15px}
.hdv .hv-l b{color:#1a1a1a}
.hdv .hv-g{display:flex;justify-content:space-between;align-items:baseline;gap:12px;padding:12px 0 6px;font-size:26px;font-weight:800}
.hdv .hv-or{color:#e0590d;font-size:30px}.hdv .hv-rd{color:#c92a2a!important}
.hdv .hv-pay{display:flex;justify-content:space-between;align-items:flex-end;gap:16px;border-top:1px solid #ddd;margin-top:10px;padding-top:16px;font-size:16px;line-height:1.7}
.hdv .hv-ph{font-size:19px}.hdv .hv-q svg{display:block;width:150px;height:150px}
.hdv .hv-th{text-align:center;font-style:italic;color:#777;margin-top:22px;font-size:17px}
@media(max-width:520px){.hdv{padding:18px 14px;border-radius:10px}.hdv .hv-t{font-size:20px}.hdv h1{font-size:23px}.hdv .hv-tb th,.hdv .hv-tb td{padding:10px 5px;font-size:13px}.hdv .hv-g{font-size:20px}.hdv .hv-or{font-size:23px}.hdv .hv-pay{flex-direction:column;align-items:flex-start}.hdv .hv-q svg{width:140px;height:140px}}
@media print{.hdv{border:0;padding:0;max-width:none;border-radius:0}}
.smft{display:flex;flex-direction:column;align-items:center;gap:2px;text-align:center;color:#8a94a3;font-size:12px;line-height:1.5;padding:18px 12px 0}.smft b{letter-spacing:3px;font-size:13px;color:#5b6675}#smft{padding:0 0 84px}#smft .smft{padding-top:0}.auth .box .smft{margin-top:22px;padding-top:14px;border-top:1px solid var(--line)}@media(min-width:900px){#smft{padding-bottom:26px}}@media print{#smft,.auth .box .smft{display:none}}.hlp a.btn{text-decoration:none}.hlp ol{margin:8px 0 0;padding-left:20px;line-height:1.7}
.tabs{display:flex;gap:6px;margin:0 0 14px;overflow-x:auto}.tabs button{flex:none;padding:8px 16px;border-radius:99px;border:1px solid var(--line);background:#fff;font-weight:650;color:var(--mut);cursor:pointer}.tabs button.on{background:var(--p);color:#fff;border-color:var(--p)}
.bar2{height:8px;background:var(--line);border-radius:99px;overflow:hidden;margin-top:6px}.bar2 i{display:block;height:100%;background:var(--p)}
.rm{border-left:5px solid #cbd5e1}.rm.o{border-left-color:var(--p)}.rm.c{border-left-color:var(--amb)}
.bx{background:#f8fafc;border:1px solid var(--line);border-radius:12px;padding:10px 12px;margin-top:12px}
.fl{display:flex;justify-content:space-between;align-items:center;margin:18px 0 8px}
.hlp ol{padding-left:20px;line-height:1.7}
.btn.px{width:36px;height:40px;padding:0}
textarea{width:100%;border:1px solid var(--line);border-radius:10px;padding:10px;font:inherit}
</style>
</head>
<body>
<body>
<svg width="0" height="0" style="position:absolute"><defs>
<symbol id="i-home" viewBox="0 0 24 24"><path d="M3 11l9-8 9 8M5 10v10h5v-6h4v6h5V10"/></symbol>
<symbol id="i-tag" viewBox="0 0 24 24"><path d="M3 12V4h8l10 10-8 8L3 12z"/><circle cx="7.5" cy="8.5" r="1.2"/></symbol>
<symbol id="i-box" viewBox="0 0 24 24"><path d="M21 8l-9-5-9 5v8l9 5 9-5V8zM3 8l9 5 9-5M12 13v8"/></symbol>
<symbol id="i-users" viewBox="0 0 24 24"><circle cx="9" cy="8" r="3.5"/><path d="M2 20c0-3.5 3-6 7-6s7 2.5 7 6M16 4.5a3.5 3.5 0 010 7M18 14.3c2.3.7 4 2.5 4 5.7"/></symbol>
<symbol id="i-cart" viewBox="0 0 24 24"><path d="M3 4h2l2.4 11h11l2-8H6"/><circle cx="9" cy="20" r="1.4"/><circle cx="17" cy="20" r="1.4"/></symbol>
<symbol id="i-hand" viewBox="0 0 24 24"><path d="M12 3v11M8 7l4-4 4 4M4 14v5a2 2 0 002 2h12a2 2 0 002-2v-5"/></symbol>
<symbol id="i-in" viewBox="0 0 24 24"><path d="M12 3v12M7 10l5 5 5-5M4 20h16"/></symbol>
<symbol id="i-ret" viewBox="0 0 24 24"><path d="M9 14L4 9l5-5M4 9h10a6 6 0 010 12h-3"/></symbol>
<symbol id="i-doc" viewBox="0 0 24 24"><path d="M14 3H7a2 2 0 00-2 2v14a2 2 0 002 2h10a2 2 0 002-2V8l-5-5zM14 3v5h5M9 13h6M9 17h6"/></symbol>
<symbol id="i-cog" viewBox="0 0 24 24"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 00.3 1.8l.1.1a2 2 0 11-2.8 2.8l-.1-.1a1.7 1.7 0 00-1.8-.3 1.7 1.7 0 00-1 1.5V21a2 2 0 11-4 0v-.1a1.7 1.7 0 00-1-1.5 1.7 1.7 0 00-1.8.3l-.1.1a2 2 0 11-2.8-2.8l.1-.1a1.7 1.7 0 00.3-1.8 1.7 1.7 0 00-1.5-1H3a2 2 0 110-4h.1a1.7 1.7 0 001.5-1 1.7 1.7 0 00-.3-1.8l-.1-.1a2 2 0 112.8-2.8l.1.1a1.7 1.7 0 001.8.3h0a1.7 1.7 0 001-1.5V3a2 2 0 114 0v.1a1.7 1.7 0 001 1.5h0a1.7 1.7 0 001.8-.3l.1-.1a2 2 0 112.8 2.8l-.1.1a1.7 1.7 0 00-.3 1.8v0a1.7 1.7 0 001.5 1H21a2 2 0 110 4h-.1a1.7 1.7 0 00-1.5 1z"/></symbol>
<symbol id="i-more" viewBox="0 0 24 24"><circle cx="5" cy="12" r="1.5"/><circle cx="12" cy="12" r="1.5"/><circle cx="19" cy="12" r="1.5"/></symbol>
<symbol id="i-plus" viewBox="0 0 24 24"><path d="M12 5v14M5 12h14"/></symbol>
<symbol id="i-search" viewBox="0 0 24 24"><circle cx="11" cy="11" r="7"/><path d="M20 20l-4-4"/></symbol>
<symbol id="i-x" viewBox="0 0 24 24"><path d="M6 6l12 12M18 6L6 18"/></symbol>
<symbol id="i-print" viewBox="0 0 24 24"><path d="M6 9V3h12v6M6 18H4v-7h16v7h-2M7 14h10v7H7z"/></symbol>
<symbol id="i-out" viewBox="0 0 24 24"><path d="M9 21H5a2 2 0 01-2-2V5a2 2 0 012-2h4M16 17l5-5-5-5M21 12H9"/></symbol>
<symbol id="i-eye" viewBox="0 0 24 24"><path d="M1 12s4-7 11-7 11 7 11 7-4 7-11 7S1 12 1 12z"/><circle cx="12" cy="12" r="3"/></symbol>
<symbol id="i-back" viewBox="0 0 24 24"><path d="M15 18l-6-6 6-6"/></symbol>
<symbol id="i-wallet" viewBox="0 0 24 24"><path d="M3 7a2 2 0 012-2h13v4M3 7v11a2 2 0 002 2h15V9H5a2 2 0 01-2-2zM16 14.5h2"/></symbol>
<symbol id="i-truck" viewBox="0 0 24 24"><path d="M2 6h11v10H2zM13 9h4l4 4v3h-8M6 19a1.7 1.7 0 100-.01M17 19a1.7 1.7 0 100-.01"/></symbol>
<symbol id="i-cash" viewBox="0 0 24 24"><rect x="2" y="6" width="20" height="12" rx="2"/><circle cx="12" cy="12" r="2.6"/></symbol>
<symbol id="i-chart" viewBox="0 0 24 24"><path d="M4 20V4M4 20h16M8 16v-5M12 16V8M16 16v-3"/></symbol>
<symbol id="i-cog2" viewBox="0 0 24 24"><path d="M12 2v4M12 18v4M4.9 4.9l2.8 2.8M16.3 16.3l2.8 2.8M2 12h4M18 12h4M4.9 19.1l2.8-2.8M16.3 7.7l2.8-2.8"/></symbol>
<symbol id="i-receipt" viewBox="0 0 24 24"><path d="M6 3h12v18l-3-2-3 2-3-2-3 2zM9 8h6M9 12h6"/></symbol><symbol id="i-help" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M9.5 9.3a2.6 2.6 0 015 .9c0 1.7-2.5 2.1-2.5 3.6M12 17h.01"/></symbol><symbol id="i-edit" viewBox="0 0 24 24"><path d="M4 20h4L19 9l-4-4L4 16zM13.5 6.5l4 4"/></symbol><symbol id="i-bld" viewBox="0 0 24 24"><path d="M4 21V4a1 1 0 011-1h9a1 1 0 011 1v17M15 9h4a1 1 0 011 1v11M3 21h18M8 7h3M8 11h3M8 15h3"/></symbol><symbol id="i-file" viewBox="0 0 24 24"><path d="M14 3H7a2 2 0 00-2 2v14a2 2 0 002 2h10a2 2 0 002-2V8l-5-5zM14 3v5h5M9 13h6M9 17h4"/></symbol><symbol id="i-key" viewBox="0 0 24 24"><circle cx="8" cy="15" r="4"/><path d="M11 12l9-9M17 6l3 3M14 9l2 2"/></symbol></defs></svg>

<div id="login" class="auth hidden">
 <div class="hero"><h1>RENTFLOW<br><small style="font-size:.5em;font-weight:600">Rental Management</small></h1><p>Quản lý phòng, người ở, điện nước, phiếu thu tiền hàng tháng và tiền đặt cọc trên một nơi duy nhất, dùng được cả trên điện thoại và máy tính.</p>
  <ul><li>✓ Quản lý theo tầng và từng phòng</li><li>✓ Phiếu thu tiền có mã QR, gửi ảnh cho khách</li><li>✓ Phân quyền quản trị / nhân viên</li></ul></div>
 <div class="form"><div class="box">
  <div class="logo"><span class="m"><svg class="i"><use href="#i-box"/></svg></span>RENTFLOW</div>
  <h2 class="pt">Đăng nhập</h2><p class="sub">Nhập tài khoản được cấp để tiếp tục.</p>
  <label>Tên đăng nhập</label><input id="lu" autocomplete="username" autocapitalize="none" spellcheck="false">
  <label>Mật khẩu</label><div class="pw"><input id="lp" type="password" autocomplete="current-password"><button type="button" id="lpe" aria-label="Hiện mật khẩu"><svg class="i"><use href="#i-eye"/></svg></button></div>
  <div id="lmsg" class="err"></div>
  <button id="lbtn" class="btn block">Đăng nhập</button>
 <div class="smft"><b>SONMATE</b><span>Designed &amp; Developed by Sonmate</span><span>© 2026 Sonmate. All rights reserved.</span></div>
 </div></div>
</div>

<div id="chpw" class="auth hidden"><div class="form"><div class="box">
  <div class="logo"><span class="m"><svg class="i"><use href="#i-box"/></svg></span>RENTFLOW</div>
  <h2 class="pt">Đổi mật khẩu</h2><p class="sub" id="chnote">Lần đăng nhập đầu tiên cần đặt mật khẩu mới, tối thiểu 8 ký tự.</p>
  <label>Mật khẩu hiện tại</label><input id="po" type="password" autocomplete="current-password">
  <label>Mật khẩu mới</label><input id="pn" type="password" autocomplete="new-password">
  <label>Nhập lại mật khẩu mới</label><input id="pn2" type="password" autocomplete="new-password">
  <div id="pmsg" class="err"></div>
  <button id="pbtn" class="btn block">Lưu mật khẩu</button>
  <button id="pcancel" class="btn sec block hidden" style="margin-top:10px">Hủy</button>
<div class="smft"><b>SONMATE</b><span>Designed &amp; Developed by Sonmate</span><span>© 2026 Sonmate. All rights reserved.</span></div>
</div></div></div>

<div id="app" class="hidden">
 <aside id="side"><div class="brand"><span class="logo"><span class="m"><svg class="i"><use href="#i-box"/></svg></span></span>RENTFLOW</div><nav id="snav"></nav><div class="me"><b id="meN"></b><div class="mut" id="meR"></div><button class="btn sec sm block" id="sout" style="margin-top:10px"><svg class="i"><use href="#i-out"/></svg>Đăng xuất</button></div></aside>
 <div id="wrap"><header id="top"><div style="display:flex;align-items:center"><button class="btn sec sm hidden" id="thome">‹ Trang chủ</button><b id="ttl">RENTFLOW</b></div><button class="btn sec sm" id="tout"><svg class="i"><use href="#i-out"/></svg></button></header><main id="main"></main><footer id="smft"><div class="smft"><b>SONMATE</b><span>Designed &amp; Developed by Sonmate</span><span>© 2026 Sonmate. All rights reserved.</span></div></footer></div>
 <nav id="bn"></nav>
</div>
<div id="toast" class="hidden"></div>
<div id="ovl" class="ov hidden"></div>

<script>
var S = {token: null, name: '', role: '', cfg: {}, rooms: [], view: ''};
var $ = function (id) { return document.getElementById(id); };
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return {'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]; }); }
function fmt(n) { return Number(n || 0).toLocaleString('vi-VN'); }
function ic(n) { return '<svg class="i"><use href="#i-' + n + '"/></svg>'; }
function today() { var d = new Date(); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
var tt;
function toast(m, err) { var t = $('toast'); t.textContent = m; t.className = err ? 'err' : ''; clearTimeout(tt); tt = setTimeout(function () { t.className = 'hidden'; }, err ? 6000 : 2600); }
function run(fn, a) { return new Promise(function (ok, no) { var r = google.script.run.withSuccessHandler(ok).withFailureHandler(no); r[fn].apply(r, a); }); }
function call(action, p) {
  return run('api', [S.token, action, p || {}]).catch(function (e) {
    var m = String(e && e.message || e);
    if (m.indexOf('HET_PHIEN') >= 0) { toLogin('Phiên đã hết hạn, vui lòng đăng nhập lại.'); throw new Error('Hết phiên'); }
    throw new Error(m.replace(/^Error:\s*/, ''));
  });
}
function guard(btn, fn) { if (btn) btn.disabled = true; return fn().catch(function (e) { toast(e.message, true); }).then(function () { if (btn) btn.disabled = false; }); }
function save(k, v) { try { sessionStorage.setItem(k, v); } catch (e) {} }
function load(k) { try { return sessionStorage.getItem(k); } catch (e) { return null; } }
function sheet(html) { var o = $('ovl'); o.innerHTML = '<div class="sheet">' + html + '</div>'; o.classList.remove('hidden'); o.onclick = function (e) { if (e.target === o) closeSheet(); }; }
function closeSheet() { $('ovl').classList.add('hidden'); $('ovl').innerHTML = ''; }
function confirmBox(msg, label) {
  return new Promise(function (ok) {
    sheet('<h3>Xác nhận</h3><p style="margin:10px 0 18px">' + esc(msg) + '</p><div class="row"><button class="btn sec" id="cn">Hủy</button><button class="btn red" id="cy">' + esc(label || 'Đồng ý') + '</button></div>');
    $('cn').onclick = function () { closeSheet(); ok(false); }; $('cy').onclick = function () { closeSheet(); ok(true); };
  });
}
function empty(icon, text) { return '<div class="empty">' + ic(icon) + '<div>' + text + '</div></div>'; }
function skel() { return '<div class="sk"></div><div class="sk"></div><div class="sk"></div>'; }

/* ----- đăng nhập ----- */
function toLogin(msg) {
  S.token = null; save('tk', ''); closeSheet();
  $('app').classList.add('hidden'); $('chpw').classList.add('hidden'); $('login').classList.remove('hidden');
  $('lmsg').textContent = msg || ''; $('lp').value = '';
}
$('lbtn').onclick = doLogin;
$('lp').onkeydown = function (e) { if (e.key === 'Enter') doLogin(); };
$('lpe').onclick = function () { $('lp').type = $('lp').type === 'password' ? 'text' : 'password'; };
function doLogin() {
  var b = $('lbtn'); b.disabled = true; $('lmsg').textContent = '';
  run('login', [$('lu').value, $('lp').value]).then(function (r) {
    b.disabled = false;
    if (!r.ok) { $('lmsg').textContent = r.msg; return; }
    S.token = r.token; S.name = r.name; S.role = r.role; save('tk', r.token);
    $('login').classList.add('hidden');
    if (r.must) { $('chpw').classList.remove('hidden'); $('po').value = $('lp').value; $('pcancel').classList.add('hidden'); } else startApp();
  }).catch(function (e) { b.disabled = false; $('lmsg').textContent = e.message; });
}
$('pbtn').onclick = function () {
  var n = $('pn').value, m = $('pmsg'); m.textContent = '';
  if (n.length < 8) { m.textContent = 'Mật khẩu mới tối thiểu 8 ký tự.'; return; }
  if (n !== $('pn2').value) { m.textContent = 'Hai lần nhập chưa giống nhau.'; return; }
  var b = $('pbtn'); b.disabled = true;
  run('changePassword', [S.token, $('po').value, n]).then(function () {
    b.disabled = false; $('chpw').classList.add('hidden'); $('po').value = $('pn').value = $('pn2').value = ''; toast('Đã đổi mật khẩu.'); startApp();
  }).catch(function (e) { b.disabled = false; m.textContent = String(e.message).replace(/^Error:\s*/, ''); });
};
$('pcancel').onclick = function () { $('chpw').classList.add('hidden'); $('app').classList.remove('hidden'); };
function doOut() { run('logout', [S.token]).then(function () { toLogin('Đã đăng xuất.'); }); }
$('sout').onclick = doOut; $('tout').onclick = doOut;
/* ----- lịch âm (thuật toán Hồ Ngọc Đức, múi giờ +7) ----- */
var LUNAR = (function () {
  var PI = Math.PI;
  function INT(d) { return Math.floor(d); }
  function jdFromDate(dd, mm, yy) {
    var a = INT((14 - mm) / 12), y = yy + 4800 - a, m = mm + 12 * a - 3;
    var jd = dd + INT((153 * m + 2) / 5) + 365 * y + INT(y / 4) - INT(y / 100) + INT(y / 400) - 32045;
    if (jd < 2299161) jd = dd + INT((153 * m + 2) / 5) + 365 * y + INT(y / 4) - 32083;
    return jd;
  }
  function newMoon(k) {
    var T = k / 1236.85, T2 = T * T, T3 = T2 * T, dr = PI / 180;
    var Jd1 = 2415020.75933 + 29.53058868 * k + 0.0001178 * T2 - 0.000000155 * T3;
    Jd1 = Jd1 + 0.00033 * Math.sin((166.56 + 132.87 * T - 0.009173 * T2) * dr);
    var M = 359.2242 + 29.10535608 * k - 0.0000333 * T2 - 0.00000347 * T3;
    var Mpr = 306.0253 + 385.81691806 * k + 0.0107306 * T2 + 0.00001236 * T3;
    var F = 21.2964 + 390.67050646 * k - 0.0016528 * T2 - 0.00000239 * T3;
    var C1 = (0.1734 - 0.000393 * T) * Math.sin(M * dr) + 0.0021 * Math.sin(2 * dr * M);
    C1 = C1 - 0.4068 * Math.sin(Mpr * dr) + 0.0161 * Math.sin(dr * 2 * Mpr);
    C1 = C1 - 0.0004 * Math.sin(dr * 3 * Mpr);
    C1 = C1 + 0.0104 * Math.sin(dr * 2 * F) - 0.0051 * Math.sin(dr * (M + Mpr));
    C1 = C1 - 0.0074 * Math.sin(dr * (M - Mpr)) + 0.0004 * Math.sin(dr * (2 * F + M));
    C1 = C1 - 0.0004 * Math.sin(dr * (2 * F - M)) - 0.0006 * Math.sin(dr * (2 * F + Mpr));
    C1 = C1 + 0.0010 * Math.sin(dr * (2 * F - Mpr)) + 0.0005 * Math.sin(dr * (2 * Mpr + M));
    var dt = T < -11 ? 0.001 + 0.000839 * T + 0.0002261 * T2 - 0.00000845 * T3 - 0.000000081 * T * T3 : -0.000278 + 0.000265 * T + 0.000262 * T2;
    return Jd1 + C1 - dt;
  }
  function sunLong(jdn) {
    var T = (jdn - 2451545.0) / 36525, T2 = T * T, dr = PI / 180;
    var M = 357.52910 + 35999.05030 * T - 0.0001559 * T2 - 0.00000048 * T * T2;
    var L0 = 280.46645 + 36000.76983 * T + 0.0003032 * T2;
    var DL = (1.914600 - 0.004817 * T - 0.000014 * T2) * Math.sin(dr * M);
    DL = DL + (0.019993 - 0.000101 * T) * Math.sin(dr * 2 * M) + 0.000290 * Math.sin(dr * 3 * M);
    var L = (L0 + DL) * dr; L = L - PI * 2 * INT(L / (PI * 2)); return L;
  }
  function sl(d, tz) { return INT(sunLong(d - 0.5 - tz / 24.0) / PI * 6); }
  function nm(k, tz) { return INT(newMoon(k) + 0.5 + tz / 24.0); }
  function m11(yy, tz) {
    var off = jdFromDate(31, 12, yy) - 2415021, k = INT(off / 29.530588853), n = nm(k, tz);
    if (sl(n, tz) >= 9) n = nm(k - 1, tz); return n;
  }
  function leapOff(a11, tz) {
    var k = INT((a11 - 2415021.076998695) / 29.530588853 + 0.5), last = 0, i = 1, arc = sl(nm(k + i, tz), tz);
    do { last = arc; i++; arc = sl(nm(k + i, tz), tz); } while (arc !== last && i < 14);
    return i - 1;
  }
  function conv(dd, mm, yy) {
    var tz = 7, dn = jdFromDate(dd, mm, yy), k = INT((dn - 2415021.076998695) / 29.530588853), ms = nm(k + 1, tz);
    if (ms > dn) ms = nm(k, tz);
    var a11 = m11(yy, tz), b11 = a11, ly;
    if (a11 >= ms) { ly = yy; a11 = m11(yy - 1, tz); } else { ly = yy + 1; b11 = m11(yy + 1, tz); }
    var ld = dn - ms + 1, diff = INT((ms - a11) / 29), leap = 0, lm = diff + 11;
    if (b11 - a11 > 365) { var lo = leapOff(a11, tz); if (diff >= lo) { lm = diff + 10; if (diff === lo) leap = 1; } }
    if (lm > 12) lm -= 12; if (lm >= 11 && diff < 4) ly -= 1;
    return { d: ld, m: lm, y: ly, leap: leap };
  }
  var CAN = ['Canh', 'Tân', 'Nhâm', 'Quý', 'Giáp', 'Ất', 'Bính', 'Đinh', 'Mậu', 'Kỷ'], CHI = ['Thân', 'Dậu', 'Tuất', 'Hợi', 'Tý', 'Sửu', 'Dần', 'Mão', 'Thìn', 'Tỵ', 'Ngọ', 'Mùi'];
  function canChi(y) { return CAN[y % 10] + ' ' + CHI[y % 12]; }
  return { conv: conv, canChi: canChi };
})();
var THU = ['Chủ nhật', 'Thứ Hai', 'Thứ Ba', 'Thứ Tư', 'Thứ Năm', 'Thứ Sáu', 'Thứ Bảy'];
function nextLunarDay(n){var t=new Date();t.setHours(12,0,0,0);for(var i=0;i<40;i++){var x=new Date(t.getTime()+i*86400000),l=LUNAR.conv(x.getDate(),x.getMonth()+1,x.getFullYear());if(l.d===n)return {n:i,date:x,m:l.m,leap:l.leap};}return null;}

var XL = (function () {
  var T = null;
  function crc(b) { if (!T) { T = []; for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; T[n] = c >>> 0; } } var r = -1; for (var i = 0; i < b.length; i++) r = T[(r ^ b[i]) & 255] ^ (r >>> 8); return (r ^ -1) >>> 0; }
  function u8(s) { return new TextEncoder().encode(s); }
  function x(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function col(i) { var s = ''; i++; while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
  function zip(files) {
    var parts = [], cen = [], off = 0;
    function w16(a, v) { a.push(v & 255, (v >> 8) & 255); } function w32(a, v) { a.push(v & 255, (v >> 8) & 255, (v >> 16) & 255, (v >>> 24) & 255); }
    files.forEach(function (f) {
      var nm = u8(f[0]), d = u8(f[1]), cr = crc(d), h = [];
      w32(h, 0x04034b50); w16(h, 20); w16(h, 0x0800); w16(h, 0); w16(h, 0); w16(h, 0x21); w32(h, cr); w32(h, d.length); w32(h, d.length); w16(h, nm.length); w16(h, 0);
      parts.push(new Uint8Array(h), nm, d);
      var c = []; w32(c, 0x02014b50); w16(c, 20); w16(c, 20); w16(c, 0x0800); w16(c, 0); w16(c, 0); w16(c, 0x21); w32(c, cr); w32(c, d.length); w32(c, d.length); w16(c, nm.length); w16(c, 0); w16(c, 0); w16(c, 0); w16(c, 0); w32(c, 0); w32(c, off);
      cen.push(new Uint8Array(c), nm); off += h.length + nm.length + d.length;
    });
    var cs = 0; cen.forEach(function (a) { cs += a.length; }); parts = parts.concat(cen);
    var e = []; w32(e, 0x06054b50); w16(e, 0); w16(e, 0); w16(e, files.length); w16(e, files.length); w32(e, cs); w32(e, off); w16(e, 0); parts.push(new Uint8Array(e));
    return new Blob(parts, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  /* ô: giá trị | {v, s, f}. kiểu s: 0 thường, 1 đậm, 2 tiêu đề, 3 tiêu đề cột, 4 ô chữ viền, 5 ô số viền, 6 số đậm viền, 7 chữ đậm viền, 8 nghiêng, 9 đậm giữa */
  function sheetXml(sh) {
    var o = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews><cols>'];
    sh.cols.forEach(function (w, i) { o.push('<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'); });
    o.push('</cols><sheetData>');
    sh.rows.forEach(function (r, ri) {
      o.push('<row r="' + (ri + 1) + '"' + (r.h ? ' ht="' + r.h + '" customHeight="1"' : '') + '>');
      (r.c || r).forEach(function (c, ci) {
        if (c === null || c === undefined) return;
        var cc = typeof c === 'object' ? c : { v: c }, ref = col(ci) + (ri + 1), s = cc.s || 0;
        if (cc.f !== undefined) o.push('<c r="' + ref + '" s="' + s + '"><f>' + x(cc.f) + '</f><v>' + (cc.v || 0) + '</v></c>');
        else if (typeof cc.v === 'number') o.push('<c r="' + ref + '" s="' + s + '"><v>' + cc.v + '</v></c>');
        else if (cc.v === '' || cc.v === undefined) o.push('<c r="' + ref + '" s="' + s + '"/>');
        else o.push('<c r="' + ref + '" s="' + s + '" t="inlineStr"><is><t xml:space="preserve">' + x(cc.v) + '</t></is></c>');
      });
      o.push('</row>');
    });
    o.push('</sheetData>');
    if (sh.merges && sh.merges.length) { o.push('<mergeCells count="' + sh.merges.length + '">'); sh.merges.forEach(function (m) { o.push('<mergeCell ref="' + m + '"/>'); }); o.push('</mergeCells>'); }
    o.push('<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="' + (sh.land ? 'landscape' : 'portrait') + '" fitToWidth="1" fitToHeight="0"/></worksheet>');
    return o.join('');
  }
  var STY = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0"/></numFmts>' +
    '<fonts count="4"><font><sz val="11"/><name val="Times New Roman"/></font><font><b/><sz val="11"/><name val="Times New Roman"/></font><font><b/><sz val="15"/><name val="Times New Roman"/></font><font><i/><sz val="11"/><name val="Times New Roman"/></font></fonts>' +
    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEDEDED"/></patternFill></fill></fills>' +
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="10">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>' +
    '<xf numFmtId="164" fontId="1" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"/>' +
    '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center"/></xf></cellXfs></styleSheet>';
  function build(sheets) {
    var f = [['[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + sheets.map(function (s, i) { return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'; }).join('') + '</Types>'],
      ['_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
      ['xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' + sheets.map(function (s, i) { return '<sheet name="' + x(s.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>'; }).join('') + '</sheets></workbook>'],
      ['xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + sheets.map(function (s, i) { return '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>'; }).join('') + '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
      ['xl/styles.xml', STY]];
    sheets.forEach(function (s, i) { f.push(['xl/worksheets/sheet' + (i + 1) + '.xml', sheetXml(s)]); });
    return zip(f);
  }
  return { build: build };
})();
function dlXlsx(sheets, name) {
  var blob = XL.build(sheets), file = null;
  try { file = new File([blob], name, { type: blob.type }); } catch (e) {}
  if (file && navigator.canShare && navigator.canShare({files: [file]}) && /Android|iPhone|iPad/i.test(navigator.userAgent)) { navigator.share({files: [file], title: name}).catch(function () {}); return; }
  var u = URL.createObjectURL(blob), a = document.createElement('a'); a.href = u; a.download = name; document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(u); a.remove(); }, 1500);
}
/* ----- mã QR (byte, mức sửa lỗi M, phiên bản 1-10) + VietQR ----- */
var QR_ = (function () {
  var EC = [null, [26, 10, 1, 16, 0, 0], [44, 16, 1, 28, 0, 0], [70, 26, 1, 44, 0, 0], [100, 18, 2, 32, 0, 0], [134, 24, 2, 43, 0, 0], [172, 16, 4, 27, 0, 0], [196, 18, 4, 31, 0, 0], [242, 22, 2, 38, 2, 39], [292, 22, 3, 36, 2, 37], [346, 26, 4, 43, 1, 44]];
  var AL = [null, [], [6, 18], [6, 22], [6, 26], [6, 30], [6, 34], [6, 22, 38], [6, 24, 42], [6, 26, 46], [6, 28, 50]];
  var EXP = [], LOG = [], i, v = 1;
  for (i = 0; i < 255; i++) { EXP[i] = v; LOG[v] = i; v <<= 1; if (v & 256) v ^= 285; }
  for (i = 255; i < 512; i++) EXP[i] = EXP[i - 255];
  function mul(a, b) { return a && b ? EXP[LOG[a] + LOG[b]] : 0; }
  function rsGen(n) { var g = [1], k, j; for (k = 0; k < n; k++) { var ng = new Array(g.length + 1).fill(0); for (j = 0; j < g.length; j++) { ng[j] ^= g[j]; ng[j + 1] ^= mul(g[j], EXP[k]); } g = ng; } return g; }
  function rsEnc(data, n) { var g = rsGen(n), r = new Array(n).fill(0), k, j; data.forEach(function (b) { var f = b ^ r[0]; r.shift(); r.push(0); for (j = 0; j < n; j++) r[j] ^= mul(g[j + 1], f); }); return r; }
  function bch(v, poly, deg) { var r = v << deg, t; var pb = 0; for (t = poly; t > 0; t >>= 1) pb++; while (true) { var l = 0; for (t = r; t > 0; t >>= 1) l++; if (l < pb) break; r ^= poly << (l - pb); } return r; }
  function toBytes(s) { return unescape(encodeURIComponent(s)).split('').map(function (c) { return c.charCodeAt(0); }); }
  var memo = {};
  function make(text) { return memo[text] || (memo = {}, memo[text] = build(text)); }
  function build(text) {
    var by = toBytes(text), ver, cap;
    for (ver = 1; ver <= 9; ver++) { var e = EC[ver]; cap = e[2] * e[3] + e[4] * e[5]; if (by.length + 2 <= cap) break; }
    if (ver > 9) throw new Error('Nội dung QR quá dài');
    var e = EC[ver], bits = [];
    function put(val, n) { for (var k = n - 1; k >= 0; k--) bits.push((val >> k) & 1); }
    put(4, 4); put(by.length, 8); by.forEach(function (b) { put(b, 8); });
    var tot = cap * 8; put(0, Math.min(4, tot - bits.length)); while (bits.length % 8) bits.push(0);
    for (var pad = 0xEC; bits.length < tot; pad ^= 0xEC ^ 0x11) put(pad, 8);
    var cw = [], k, j; for (k = 0; k < bits.length; k += 8) { var b = 0; for (j = 0; j < 8; j++) b = b << 1 | bits[k + j]; cw.push(b); }
    var blocks = [], pos = 0, ecs = [];
    for (k = 0; k < e[2] + e[4]; k++) { var len = k < e[2] ? e[3] : e[5], d = cw.slice(pos, pos + len); pos += len; blocks.push(d); ecs.push(rsEnc(d, e[1])); }
    var out = [], maxd = Math.max(e[3], e[5]);
    for (k = 0; k < maxd; k++) blocks.forEach(function (d) { if (k < d.length) out.push(d[k]); });
    for (k = 0; k < e[1]; k++) ecs.forEach(function (d) { out.push(d[k]); });
    var N = ver * 4 + 17, M = [], F = [];
    for (k = 0; k < N; k++) { M.push(new Array(N).fill(0)); F.push(new Array(N).fill(false)); }
    function set(r, c, v, f) { if (r >= 0 && r < N && c >= 0 && c < N) { M[r][c] = v ? 1 : 0; if (f !== false) F[r][c] = true; } }
    function finder(r, c) { for (var a = -1; a <= 7; a++) for (var b = -1; b <= 7; b++) { var on = a >= 0 && a <= 6 && b >= 0 && b <= 6 && (a == 0 || a == 6 || b == 0 || b == 6 || (a >= 2 && a <= 4 && b >= 2 && b <= 4)); set(r + a, c + b, on); } }
    finder(0, 0); finder(0, N - 7); finder(N - 7, 0);
    for (k = 8; k < N - 8; k++) { set(6, k, k % 2 == 0); set(k, 6, k % 2 == 0); }
    var ap = AL[ver]; ap.forEach(function (r) { ap.forEach(function (c) { if ((r == 6 && c == 6) || (r == 6 && c == ap[ap.length - 1]) || (c == 6 && r == ap[ap.length - 1])) return; for (var a = -2; a <= 2; a++) for (var b = -2; b <= 2; b++) set(r + a, c + b, Math.max(Math.abs(a), Math.abs(b)) != 1); }); });
    for (k = 0; k < 9; k++) { F[8][k] = F[k][8] = true; } for (k = 0; k < 8; k++) { F[8][N - 1 - k] = F[N - 1 - k][8] = true; } set(N - 8, 8, 1);
    if (ver >= 7) { var vi = ver << 12 | bch(ver, 0x1F25, 12); for (k = 0; k < 18; k++) { var bt = (vi >> k) & 1, a = N - 11 + k % 3, b = Math.floor(k / 3); set(a, b, bt); set(b, a, bt); } }
    var bi = [], up = true, col, row;
    out.forEach(function (b) { for (var q = 7; q >= 0; q--) bi.push((b >> q) & 1); });
    var idx = 0;
    for (col = N - 1; col > 0; col -= 2) {
      if (col == 6) col--;
      for (var t = 0; t < N; t++) { row = up ? N - 1 - t : t; for (j = 0; j < 2; j++) { var cc = col - j; if (!F[row][cc]) { M[row][cc] = idx < bi.length ? bi[idx] : 0; idx++; } } }
      up = !up;
    }
    function mask(m, r, c) { switch (m) { case 0: return (r + c) % 2 == 0; case 1: return r % 2 == 0; case 2: return c % 3 == 0; case 3: return (r + c) % 3 == 0; case 4: return (Math.floor(r / 2) + Math.floor(c / 3)) % 2 == 0; case 5: return r * c % 2 + r * c % 3 == 0; case 6: return (r * c % 2 + r * c % 3) % 2 == 0; default: return ((r + c) % 2 + r * c % 3) % 2 == 0; } }
    function fmtBits(m, G) {
      var f = m, d = (f << 10 | bch(f, 0x537, 10)) ^ 0x5412, q;
      function bit(q) { return (d >> q) & 1; }
      for (q = 0; q <= 5; q++) G[q][8] = bit(q);
      G[7][8] = bit(6); G[8][8] = bit(7); G[8][7] = bit(8);
      for (q = 9; q < 15; q++) G[8][14 - q] = bit(q);
      for (q = 0; q < 8; q++) G[8][N - 1 - q] = bit(q);
      for (q = 8; q < 15; q++) G[N - 15 + q][8] = bit(q);
      G[N - 8][8] = 1;
    }
    function penalty(G) {
      var p = 0, r, c, run, s;
      for (r = 0; r < N; r++) { run = 1; for (c = 1; c < N; c++) { if (G[r][c] == G[r][c - 1]) { run++; if (run == 5) p += 3; else if (run > 5) p++; } else run = 1; } }
      for (c = 0; c < N; c++) { run = 1; for (r = 1; r < N; r++) { if (G[r][c] == G[r - 1][c]) { run++; if (run == 5) p += 3; else if (run > 5) p++; } else run = 1; } }
      for (r = 0; r < N - 1; r++) for (c = 0; c < N - 1; c++) { s = G[r][c]; if (s == G[r][c + 1] && s == G[r + 1][c] && s == G[r + 1][c + 1]) p += 3; }
      var pat = [1, 0, 1, 1, 1, 0, 1, 0, 0, 0, 0], pat2 = pat.slice().reverse();
      function chk(get) { for (var a = 0; a < N; a++) for (var b = 0; b + 11 <= N; b++) { var m1 = true, m2 = true; for (var z = 0; z < 11; z++) { var x = get(a, b + z); if (x != pat[z]) m1 = false; if (x != pat2[z]) m2 = false; if (!m1 && !m2) break; } if (m1) p += 40; if (m2) p += 40; } }
      chk(function (a, b) { return G[a][b]; }); chk(function (a, b) { return G[b][a]; });
      var dark = 0; for (r = 0; r < N; r++) for (c = 0; c < N; c++) dark += G[r][c];
      p += Math.floor(Math.abs(dark * 20 - N * N * 10) / (N * N)) * 10;
      return p;
    }
    var best = null, bp = 1e9, m, r2, c2;
    for (m = 0; m < 8; m++) {
      var G = M.map(function (rw) { return rw.slice(); });
      for (r2 = 0; r2 < N; r2++) for (c2 = 0; c2 < N; c2++) if (!F[r2][c2] && mask(m, r2, c2)) G[r2][c2] ^= 1;
      fmtBits(m, G); var pn = penalty(G); if (pn < bp) { bp = pn; best = G; }
    }
    return best;
  }
  /* SVG: một đường vẽ duy nhất nên nhẹ và nhanh */
  function svg(text, px) {
    var G = make(text), N = G.length, d = '', r, c, s;
    for (r = 0; r < N; r++) { c = 0; while (c < N) { if (G[r][c]) { s = c; while (c < N && G[r][c]) c++; d += 'M' + (s + 4) + ' ' + (r + 4) + 'h' + (c - s) + 'v1h-' + (c - s) + 'z'; } else c++; } }
    return '<svg class="qr" viewBox="0 0 ' + (N + 8) + ' ' + (N + 8) + '" width="' + px + '" height="' + px + '" shape-rendering="crispEdges"><rect width="100%" height="100%" fill="#fff"/><path d="' + d + '"/></svg>';
  }
  function draw(x, text, px, py, size) {
    var G = make(text), N = G.length, u = size / (N + 8), r, c;
    x.fillStyle = '#fff'; x.fillRect(px, py, size, size); x.fillStyle = '#000';
    for (r = 0; r < N; r++) for (c = 0; c < N; c++) if (G[r][c]) x.fillRect(px + (c + 4) * u, py + (r + 4) * u, Math.ceil(u), Math.ceil(u));
  }
  return { make: make, svg: svg, draw: draw };
})();
var BANKS_ = [['techcombank', '970407'], ['vietcombank', '970436'], ['vcb', '970436'], ['vietinbank', '970415'], ['bidv', '970418'], ['agribank', '970405'], ['mbbank', '970422'], ['mb bank', '970422'], ['quan doi', '970422'], ['acb', '970416'], ['sacombank', '970403'], ['tpbank', '970423'], ['vpbank', '970432'], ['shb', '970443'], ['hdbank', '970437'], ['vib', '970441'], ['ocb', '970448'], ['msb', '970426'], ['maritime', '970426'], ['seabank', '970440'], ['eximbank', '970431'], ['lpbank', '970449'], ['lienvietpostbank', '970449'], ['nam a', '970428'], ['bac a', '970409'], ['vietbank', '970433'], ['scb', '970429'], ['abbank', '970425'], ['ncb', '970419'], ['pvcombank', '970412'], ['pgbank', '970430'], ['kienlongbank', '970452'], ['bao viet', '970438'], ['baovietbank', '970438'], ['saigonbank', '970400'], ['vietcapitalbank', '970454'], ['ocean', '970414'], ['gpbank', '970408'], ['dongabank', '970406'], ['cake', '546034'], ['ubank', '546035'], ['timo', '963388'], ['vikki', '970406']];
function noDau(s) { return String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D'); }
/* tách "Techcombank - 1234567890 - NGUYEN VAN A" (thứ tự nào cũng được) thành ngân hàng, số tài khoản, chủ tài khoản */
function parseBank(t) {
  var o = {nh: '', stk: '', chu: '', bin: ''}, parts = String(t || '').split(/\s+-\s+|\s*[;|\n]\s*/).map(function (s) { return s.trim(); }).filter(Boolean), rest = [];
  parts.forEach(function (p) {
    var q = p.replace(/^(stk|số tk|so tk|số tài khoản|tk)\s*[:.]?\s*/i, '').replace(/^(chủ tk|chu tk|chủ tài khoản|ctk)\s*[:.]?\s*/i, '');
    if (!o.stk && /^[\d\s.]{6,24}$/.test(q) && q.replace(/\D/g, '').length >= 6) { o.stk = q.replace(/\D/g, ''); return; }
    var low = noDau(q).toLowerCase().replace(/^ngan hang\s+/, '');
    if (!o.bin) for (var i = 0; i < BANKS_.length; i++) if (low.indexOf(BANKS_[i][0]) >= 0 && low.length < 40) { o.bin = BANKS_[i][1]; o.nh = q.replace(/^ngân hàng\s+/i, ''); return; }
    rest.push(q);
  });
  if (!o.nh && rest.length > 1) o.nh = rest.shift();
  o.chu = rest.join(' ').replace(/^(chủ tk|chu tk|chủ tài khoản)\s*[:.]?\s*/i, '');
  return o;
}
function crc16(s) { var c = 0xFFFF, i, k; for (i = 0; i < s.length; i++) { c ^= s.charCodeAt(i) << 8; for (k = 0; k < 8; k++) c = c & 0x8000 ? ((c << 1) ^ 0x1021) & 0xFFFF : (c << 1) & 0xFFFF; } return ('0000' + c.toString(16).toUpperCase()).slice(-4); }
function tlv(id, v) { v = String(v); return id + ('0' + v.length).slice(-2) + v; }
/* nội dung VietQR (chuẩn NAPAS 247), trả về '' nếu thiếu ngân hàng hoặc số tài khoản */
function vietQR(bk, amount, note) {
  if (!bk.bin || !bk.stk) return '';
  var acc = tlv('00', 'A000000727') + tlv('01', tlv('00', bk.bin) + tlv('01', bk.stk)) + tlv('02', 'QRIBFTTA');
  var s = tlv('00', '01') + tlv('01', amount > 0 ? '12' : '11') + tlv('38', acc) + tlv('53', '704') + (amount > 0 ? tlv('54', String(Math.round(amount))) : '') + tlv('58', 'VN') + (note ? tlv('62', tlv('08', noDau(note).replace(/[^A-Za-z0-9 ]/g, '').slice(0, 25))) : '') + '6304';
  return s + crc16(s);
}

function shareInvoice(d, mk) {
  var c = (mk || invoiceCanvas)(d), url = c.toDataURL('image/png'), fn = d.id + ' - ' + d.kh.ten.replace(/[^\w\u00C0-\u1EF9 ]/g, '').trim() + '.png';
  sheet('<h3>Ảnh phiếu ' + esc(d.id) + '</h3><p class="mut" style="margin:0 0 10px">Gửi cho khách qua Zalo, Messenger... Trên điện thoại bấm "Chia sẻ"; trên máy tính bấm "Tải ảnh" hoặc "Sao chép ảnh" rồi dán vào khung chat.</p><div style="max-height:46vh;overflow:auto;border:1px solid var(--line);border-radius:10px"><img id="si" src="' + url + '" style="width:100%;display:block"></div><div class="row" style="margin-top:14px"><button class="btn" id="s_sh">Chia sẻ</button><button class="btn soft" id="s_dl">Tải ảnh</button><button class="btn soft" id="s_cp">Sao chép ảnh</button><button class="btn sec" id="s_x">Đóng</button></div>');
  $('s_x').onclick = closeSheet;
  function blob() { return new Promise(function (ok) { c.toBlob(ok, 'image/png'); }); }
  $('s_dl').onclick = function () { var a = document.createElement('a'); a.href = url; a.download = fn; document.body.appendChild(a); a.click(); a.remove(); toast('Đã tải ảnh về máy.'); };
  $('s_sh').onclick = function () {
    blob().then(function (b) {
      var f = new File([b], fn, {type: 'image/png'});
      if (navigator.canShare && navigator.canShare({files: [f]})) return navigator.share({files: [f], title: d.id}).catch(function (e) { if (e && e.name !== 'AbortError') toast('Không chia sẻ được, hãy bấm "Tải ảnh" rồi gửi thủ công.', true); });
      toast('Thiết bị này không hỗ trợ chia sẻ trực tiếp. Hãy bấm "Tải ảnh" hoặc "Sao chép ảnh".', true);
    });
  };
  $('s_cp').onclick = function () {
    blob().then(function (b) { return navigator.clipboard.write([new ClipboardItem({'image/png': b})]); }).then(function () { toast('Đã sao chép ảnh, dán vào khung chat.'); }).catch(function () { toast('Không sao chép được, hãy dùng "Tải ảnh".', true); });
  };
}


/* ----- điều hướng ----- */
var NAV = [['home', 'Tổng quan', 'home', 0], ['nha', 'Nhà và phòng', 'bld', 0], ['nguoi', 'Người ở', 'users', 0], ['phieu', 'Phiếu thu tiền', 'receipt', 0], ['coc', 'Đặt cọc', 'wallet', 0], ['hd', 'Hợp đồng', 'file', 0], ['nq', 'Nội quy', 'help', 0], ['nk', 'Nhật ký', 'doc', 0], ['users', 'Người dùng', 'key', 1], ['cai', 'Cài đặt', 'cog', 1], ['help', 'Trợ giúp', 'doc', 0]];
var MAIN = ['home', 'nha', 'phieu', 'hd'];
function isAdm() { return S.role === 'admin'; }
function navList() { return NAV.filter(function (n) { return !n[3] || isAdm(); }); }
function title(v) { if (v === 'bill') return 'Phiếu thu tiền'; if (v === 'hdv') return 'Hợp đồng'; for (var i = 0; i < NAV.length; i++) if (NAV[i][0] === v) return NAV[i][1]; return ''; }
function applyBrand() {
  var n = (S.cfg && S.cfg.ngan) || 'RENTFLOW', b = document.querySelector('#side .brand');
  if (b && b.lastChild) b.lastChild.nodeValue = n;
  document.title = n;
}
function buildNav() {
  applyBrand();
  var L = navList();
  $('snav').innerHTML = L.map(function (n) { return '<a data-v="' + n[0] + '">' + ic(n[2]) + n[1] + '</a>'; }).join('');
  $('bn').innerHTML = L.filter(function (n) { return MAIN.indexOf(n[0]) >= 0; }).map(function (n) { return '<a data-v="' + n[0] + '">' + ic(n[2]) + n[1] + '</a>'; }).join('') + '<a id="more">' + ic('more') + 'Thêm</a>';
  Array.prototype.forEach.call(document.querySelectorAll('#snav a,#bn a[data-v]'), function (a) { a.onclick = function () { go(a.getAttribute('data-v')); }; });
  $('more').onclick = function () {
    sheet('<h3 style="margin-bottom:6px">Chức năng khác</h3>' + L.filter(function (n) { return MAIN.indexOf(n[0]) < 0; }).map(function (n) { return '<div class="mi" data-v="' + n[0] + '">' + ic(n[2]) + n[1] + '</div>'; }).join(''));
    Array.prototype.forEach.call($('ovl').querySelectorAll('.mi'), function (a) { a.onclick = function () { closeSheet(); go(a.getAttribute('data-v')); }; });
  };
}
var V = {};
function go(v, arg) {
  S.view = v; $('ttl').textContent = title(v);
  Array.prototype.forEach.call(document.querySelectorAll('#snav a,#bn a[data-v]'), function (a) { a.classList.toggle('on', a.getAttribute('data-v') === (v === 'bill' ? 'phieu' : v)); });
  $('more').classList.toggle('on', MAIN.indexOf(v === 'bill' ? 'phieu' : v) < 0);
  $('main').innerHTML = skel(); window.scrollTo(0, 0);
  Promise.resolve(V[v](arg)).catch(function (e) { $('main').innerHTML = '<div class="card">' + esc(e.message) + '</div>'; });
}
function head(t, s, extra) { return '<div class="bar"><div><h2 class="pt">' + t + '</h2>' + (s ? '<p class="sub">' + s + '</p>' : '') + '</div>' + (extra || '') + '</div>'; }
function startApp() {
  call('me').then(function (me) {
    S.name = me.name; S.role = me.role; S.cfg = me.cfg;
    $('meN').textContent = me.name; $('meR').textContent = me.role === 'admin' ? 'Quản trị viên' : 'Nhân viên';
    $('app').classList.remove('hidden');
    buildNav(); go('home');
  }).catch(function (e) { toast(e.message, true); });
}
function money(n) { return fmt(Math.round(n)) + ' đ'; }
function thisMonth() { return today().slice(0, 7); }
function mLabel(m) { return 'Tháng ' + m.slice(5) + '/' + m.slice(0, 4); }
function dmyS(k) { return k ? k.slice(8, 10) + '/' + k.slice(5, 7) + '/' + k.slice(0, 4) : ''; }
function tabsBar(items, cur, id) { return '<div class="tabs" id="' + id + '">' + items.map(function (t) { return '<button type="button" data-t="' + t[0] + '" class="' + (t[0] === cur ? 'on' : '') + '">' + t[1] + '</button>'; }).join('') + '</div>'; }
function loadRooms() { return call('rooms').then(function (r) { S.rooms = r; return r; }); }
function roomOf(ma) { for (var i = 0; i < (S.rooms || []).length; i++) if (S.rooms[i].ma === ma) return S.rooms[i]; return null; }
function roomOpts(sel, only) { return (S.rooms || []).filter(function (r) { return r.on || r.ma === sel; }).map(function (r) { return '<option value="' + esc(r.ma) + '"' + (r.ma === sel ? ' selected' : '') + '>Tầng ' + r.tang + ' · ' + esc(r.ten) + '</option>'; }).join(''); }
function stTag(t) { return '<span class="tag ' + (t === 'Đang ở' ? 'ok' : t === 'Đã cọc' ? 'low' : '') + '">' + t + '</span>'; }
function noop() {}

/* ----- tổng quan ----- */
function lichHTML(ngayThu) {
  var n = new Date(), l = LUNAR.conv(n.getDate(), n.getMonth() + 1, n.getFullYear()), rm = '';
  function lunarOf(x) { return LUNAR.conv(x.getDate(), x.getMonth() + 1, x.getFullYear()); }
  var m1 = nextLunarDay(1), r15 = nextLunarDay(15);
  function nh(num, x) { if (!x) return ''; return '<div class="hm-nh"><i>' + num + '</i><div><b>Ngày ' + (num === 1 ? 'mùng 1' : 'rằm 15') + ' Âm lịch</b><span>' + esc(('0' + x.date.getDate()).slice(-2) + '/' + ('0' + (x.date.getMonth() + 1)).slice(-2)) + '</span></div><em>' + (x.n === 0 ? 'Hôm nay' : 'Còn ' + x.n + ' ngày') + '</em></div>'; }
  return '<div class="hm-cal"><div class="hm-ch">LỊCH VẠN NIÊN</div><div class="hm-cb"><div><small>' + THU[n.getDay()] + '</small><b class="big">' + n.getDate() + '</b><span>Tháng ' + (n.getMonth() + 1) + '/' + n.getFullYear() + '</span></div>' +
    '<div class="am"><small>Âm lịch</small><b>Ngày ' + l.d + '</b><span>Tháng ' + l.m + (l.leap ? ' (nhuận)' : '') + ' năm ' + LUNAR.canChi(l.y) + '</span></div></div></div>' +
    '<div class="hm-nhac" style="margin-top:10px">' + nh(1, m1) + nh(15, r15) + '</div>';
}
/* nhắc ngày thu tiền hàng tháng */
function thuNhacHTML(d) {
  var ng = (S.cfg && S.cfg.ngay_thu) || 5, n = new Date(), hd = n.getDate(), y = n.getFullYear(), m = n.getMonth();
  var nx = new Date(y, m, ng); if (hd > ng) nx = new Date(y, m + 1, ng);
  var con = Math.round((new Date(nx.getFullYear(), nx.getMonth(), nx.getDate()) - new Date(y, m, hd)) / 86400000);
  var tt, col = '#fff6dc', bd = '#f5dc93';
  if (con === 0) { tt = 'Hôm nay là ngày thu tiền (ngày ' + ng + ')'; col = '#fde2c8'; bd = '#f3b783'; }
  else if (hd > ng && (d.tongNo > 0 || d.chuaLap > 0)) { tt = 'Đã qua ngày thu tiền (ngày ' + ng + ')'; col = '#fee2e2'; bd = '#fca5a5'; }
  else if (con > 0 && con <= 5) tt = 'Còn ' + con + ' ngày tới ngày thu tiền (ngày ' + ng + ')';
  else tt = 'Ngày thu tiền hàng tháng: ngày ' + ng + (con > 0 ? ' · còn ' + con + ' ngày' : '');
  var sub = [];
  if (d.chuaLap > 0) sub.push(d.chuaLap + ' phòng chưa lập phiếu tháng này');
  if (d.conThang > 0) sub.push('còn thu ' + money(d.conThang) + ' của tháng này');
  if (d.tongNo > d.conThang) sub.push('nợ các tháng trước ' + money(d.tongNo - d.conThang));
  return '<div class="card click" data-go="phieu" style="background:' + col + ';border:1px solid ' + bd + ';margin:0 0 12px"><b>' + tt + '</b>' + (sub.length ? '<div class="mut" style="margin-top:4px;color:#7c4a03">' + sub.join(' · ') + '</div>' : '<div class="mut" style="margin-top:4px">Không có khoản nào cần nhắc.</div>') + '</div>';
}
function hdHetHTML(d) {
  if (!d.hdHet || !d.hdHet.length) return '';
  return '<div class="card click" data-go="hd" style="background:#eef2ff;border:1px solid #c7d2fe;margin:0 0 12px"><b>Hợp đồng sắp hết hạn</b>' + d.hdHet.map(function (x) { return '<div class="li" style="margin-top:6px"><span>' + esc(x.ten) + ' · phòng ' + esc(x.phong) + '</span><b style="color:' + (x.het ? 'var(--red)' : '#4338ca') + '">' + (x.het ? 'Đã hết hạn ' : 'Hết ') + dmyS(x.den) + '</b></div>'; }).join('') + '</div>';
}
V.home = function () {
  var th = S.hm || thisMonth();
  return call('dash', {thang: th}).then(function (d) {
    var L = d.ds.map(function (x) { return '<div class="card click li" data-b="' + esc(x.id) + '" style="margin:0 0 8px"><div class="l"><b>Phòng ' + esc(x.phong) + ' · ' + esc(x.nguoi) + '</b><span class="mut">' + mLabel(x.thang) + '</span></div><div class="r"><b style="color:var(--red)">' + money(x.con) + '</b></div></div>'; }).join('');
    var T = d.tang.map(function (t) { var pc = t.tong ? Math.round(t.co / t.tong * 100) : 0; return '<div style="margin:8px 0"><div class="li"><b>Tầng ' + t.tang + '</b><span class="mut">' + t.co + '/' + t.tong + ' phòng có người</span></div><div class="bar2"><i style="width:' + pc + '%"></i></div></div>'; }).join('');
    $('main').innerHTML = head('Tổng quan', esc((S.cfg && S.cfg.ten) || ''), '<input type="month" id="hm" value="' + th + '" style="width:auto">') +
      '<div class="kpis"><div class="kpi"><small>Tổng số phòng</small><b>' + d.phong + '</b></div><div class="kpi b"><small>Phòng trống</small><b>' + d.trong + '</b>' + (d.coc ? '<span>' + d.coc + ' phòng đã cọc</span>' : '') + '</div><div class="kpi g"><small>Phòng Full (có người)</small><b>' + d.full + '</b><span>' + d.daDu + ' phòng ở đủ người</span></div><div class="kpi a"><small>Số người đang ở</small><b>' + d.nguoi + '</b><span>không tính kios, văn phòng</span></div></div>' +
      thuNhacHTML(d) + hdHetHTML(d) + lichHTML() +
      '<div class="card" style="margin-top:12px"><h3 style="margin-bottom:10px">Thu tiền ' + mLabel(d.thang) + '</h3><div class="kpis" style="margin:0"><div class="kpi"><small>Phải thu</small><b>' + money(d.phai) + '</b><span>' + d.soPhieu + ' phiếu</span></div><div class="kpi g"><small>Đã thu</small><b>' + money(d.thu) + '</b></div><div class="kpi a"><small>Còn thu tháng này</small><b>' + money(d.conThang) + '</b></div><div class="kpi"><small>Tổng còn nợ mọi tháng</small><b style="color:var(--red)">' + money(d.tongNo) + '</b></div></div></div>' +
      '<div class="card"><h3>Theo tầng</h3>' + (T || '<p class="mut">Chưa có phòng nào.</p>') + '</div>' +
      '<div class="card"><h3 style="margin-bottom:10px">Phiếu còn nợ</h3>' + (L || '<p class="mut" style="margin:0">Không có phiếu nào còn nợ.</p>') + '</div>' +
      '<div class="card"><h3>Tiền đặt cọc đang giữ</h3><div style="font-size:22px;font-weight:750;margin-top:4px">' + money(d.giu) + '</div>' +
      d.sapVao.map(function (x) { return '<div class="li" style="margin-top:8px"><span>' + esc(x.ten) + ' · phòng ' + esc(x.phong) + (x.vao ? ' · dự kiến vào ' + dmyS(x.vao) : '') + '</span><b>' + money(x.tien) + '</b></div>'; }).join('') + '</div>';
    $('hm').onchange = function () { if ($('hm').value) { S.hm = $('hm').value; go('home'); } };
    Array.prototype.forEach.call($('main').querySelectorAll('[data-b]'), function (e) { e.onclick = function () { go('bill', {id: e.getAttribute('data-b')}); }; });
    Array.prototype.forEach.call($('main').querySelectorAll('[data-go]'), function (e) { e.onclick = function () { S.pm = th; go(e.getAttribute('data-go')); }; });
  });
};

/* ----- nhà và phòng ----- */
V.nha = function () {
  return loadRooms().then(function (R) {
    var a = isAdm(), tang = {};
    R.forEach(function (r) { (tang[r.tang] = tang[r.tang] || []).push(r); });
    var html = Object.keys(tang).sort(function (x, y) { return x - y; }).map(function (t) {
      var l = tang[t], co = l.filter(function (r) { return r.soNguoi > 0; }).length;
      return '<div class="fl"><h3>Tầng ' + t + '</h3><span class="mut">' + co + '/' + l.length + ' phòng có người</span></div><div class="grid">' + l.map(function (r) {
        return '<div class="card click rm ' + (r.tt === 'Đang ở' ? 'o' : r.tt === 'Đã cọc' ? 'c' : '') + '" data-ma="' + esc(r.ma) + '" style="margin:0;' + (r.on ? '' : 'opacity:.5') + '"><div class="li"><b style="font-size:17px">Phòng ' + esc(r.ten) + '</b>' + stTag(r.tt) + '</div>' +
          '<div class="mut" style="margin-top:4px">' + (r.loai === 'kios' ? '<span class="tag">Kios / VP</span> ' + (r.rep ? esc(r.rep) : 'Chưa có người thuê') : (r.soNguoi ? r.soNguoi + '/' + r.max + ' người' + (r.rep ? ' · ' + esc(r.rep) : '') : 'Tối đa ' + r.max + ' người')) + '</div>' +
          '<div class="li" style="margin-top:8px;font-size:13px"><span>Giá ' + fmt(r.gia) + '</span><span class="mut">Điện ' + fmt(r.dien) + ' · Nước ' + fmt(r.nuoc) + '</span></div></div>';
      }).join('') + '</div>';
    }).join('');
    $('main').innerHTML = head('Nhà và phòng', R.length + ' phòng', a ? '<button class="btn" id="addr">' + ic('plus') + 'Thêm phòng</button>' : '') + (html || empty('bld', 'Chưa có phòng nào.' + (a ? ' Bấm "Thêm phòng" để bắt đầu.' : '')));
    if (a) $('addr').onclick = function () { roomForm(null); };
    Array.prototype.forEach.call($('main').querySelectorAll('.rm'), function (c) { c.onclick = function () { roomSheet(roomOf(c.getAttribute('data-ma'))); }; });
  });
};
function roomSheet(r) {
  call('tenants', {ph: r.ma}).then(function (T) {
    var kios = r.loai === 'kios', cap = kios || r.soNguoi < r.max;
    sheet('<div class="li"><h3>Phòng ' + esc(r.ten) + ' · Tầng ' + r.tang + '</h3>' + stTag(r.tt) + '</div>' +
      '<div class="kpis" style="margin:12px 0"><div class="kpi"><small>Giá thuê</small><b>' + money(r.gia) + '</b></div>' + (kios ? '<div class="kpi"><small>Loại phòng</small><b>Kios / VP</b></div>' : '<div class="kpi"><small>Người ở</small><b>' + r.soNguoi + '/' + r.max + '</b></div>') + '<div class="kpi b"><small>Số điện mới nhất</small><b>' + fmt(r.dien) + '</b></div><div class="kpi b"><small>Số nước mới nhất</small><b>' + fmt(r.nuoc) + '</b></div></div>' +
      (r.coc ? '<p class="mut">Đang giữ tiền cọc ' + money(r.coc) + ' cho phòng này.</p>' : '') + (r.gc ? '<p class="mut">' + esc(r.gc) + '</p>' : '') +
      '<h3 style="margin:14px 0 8px">' + (kios ? 'Người thuê' : 'Người đang ở') + '</h3>' + (T.map(function (t) {
        return '<div class="card flat li" style="margin:0 0 8px" data-t="' + esc(t.id) + '"><div class="l"><b>' + esc(t.ten) + (t.dd ? ' <span class="tag ok">Đại diện</span>' : '') + '</b><span class="mut">' + esc(t.sdt || 'Chưa có SĐT') + (t.bs ? ' · ' + esc(t.xe) + ' ' + esc(t.bs) : '') + '</span></div><button class="btn sm sec" data-out="' + esc(t.id) + '">Trả phòng</button></div>';
      }).join('') || '<p class="mut">Phòng chưa có người ở.</p>') +
      '<div class="row" style="margin-top:12px">' + (cap ? '<button class="btn" id="rs_add">' + ic('plus') + 'Thêm người ở</button>' : '<button class="btn" disabled>Phòng đã đủ người</button>') + '<button class="btn soft" id="rs_bill">Lập phiếu tháng này</button></div>' +
      '<div class="row" style="margin-top:8px"><button class="btn sec" id="rs_log">Nhật ký phòng</button><button class="btn sec" id="rs_xl">Xuất Excel phòng</button></div>' +
      '<div class="row" style="margin-top:8px">' + (isAdm() ? '<button class="btn sec" id="rs_edit">Sửa thông tin phòng</button>' : '') + '<button class="btn sec" id="rs_x">Đóng</button></div>');
    $('rs_x').onclick = closeSheet;
    if (cap) $('rs_add').onclick = function () { tenantForm(null, r.ma); };
    $('rs_bill').onclick = function () { closeSheet(); S.pm = thisMonth(); go('phieu'); };
    if (isAdm()) $('rs_edit').onclick = function () { roomForm(r); };
    $('rs_log').onclick = function () { roomLog(r); };
    $('rs_xl').onclick = function () { roomExport(r); };
    Array.prototype.forEach.call($('ovl').querySelectorAll('[data-t]'), function (e) { e.onclick = function (ev) { if (ev.target.getAttribute('data-out')) return; var t = T.filter(function (x) { return x.id === e.getAttribute('data-t'); })[0]; tenantForm(t, r.ma); }; });
    Array.prototype.forEach.call($('ovl').querySelectorAll('[data-out]'), function (b) { b.onclick = function () { moveOutForm(T.filter(function (x) { return x.id === b.getAttribute('data-out'); })[0]); }; });
  }).catch(function (e) { toast(e.message, true); });
}
function roomForm(r) {
  var e = !!r; r = r || {ma: '', tang: 1, ten: '', gia: '', loai: 'nha', max: 2, dien0: 0, nuoc0: 0, gc: '', on: true};
  sheet('<h3>' + (e ? 'Sửa phòng ' + esc(r.ten) : 'Thêm phòng') + '</h3><div class="row"><div><label>Tầng</label><input id="r_t" type="number" inputmode="numeric" value="' + esc(r.tang) + '"></div><div><label>Tên hoặc số phòng</label><input id="r_n" value="' + esc(r.ten) + '" placeholder="vd: 101"></div>' +
    '<div><label>Giá thuê mỗi tháng</label><input id="r_g" type="number" inputmode="numeric" value="' + esc(r.gia) + '"></div><div><label>Loại phòng</label><select id="r_l"><option value="nha">Nhà ở (tính số người)</option><option value="kios"' + (r.loai === 'kios' ? ' selected' : '') + '>Kios / Văn phòng (không tính số người)</option></select></div>' +
    '<div id="r_mw"><label>Số người tối đa</label><input id="r_m" type="number" inputmode="numeric" value="' + esc(r.loai === 'kios' ? 2 : r.max) + '"></div><div><label>Hoạt động</label><select id="r_o"><option value="1">Đang cho thuê</option><option value="0"' + (r.on ? '' : ' selected') + '>Tạm ngưng</option></select></div>' +
    '<div><label>Số điện ban đầu</label><input id="r_e" type="number" inputmode="decimal" value="' + esc(r.dien0) + '"></div><div><label>Số nước ban đầu</label><input id="r_w" type="number" inputmode="decimal" value="' + esc(r.nuoc0) + '"></div></div>' +
    '<label>Ghi chú</label><input id="r_c" value="' + esc(r.gc) + '"><p class="mut">Số điện, nước ban đầu chỉ dùng cho phiếu đầu tiên của phòng. Các phiếu sau tự lấy số cuối của phiếu trước.</p>' +
    '<div class="row" style="margin-top:14px"><button class="btn sec" id="r_x">Đóng</button><button class="btn" id="r_s">Lưu</button></div>' + (e ? '<button class="btn block" id="r_del" style="margin-top:10px;background:#fff;color:#c92a2a;border:1px solid #f1b4b4">Xóa phòng này</button>' : ''));
  $('r_x').onclick = closeSheet;
  function lz() { $('r_mw').style.display = $('r_l').value === 'kios' ? 'none' : ''; }
  $('r_l').onchange = lz; lz();
  $('r_s').onclick = function () {
    guard($('r_s'), function () {
      return call('saveRoom', {ma: r.ma, tang: $('r_t').value, ten: $('r_n').value, gia: $('r_g').value, loai: $('r_l').value, max: $('r_m').value, dien0: $('r_e').value, nuoc0: $('r_w').value, gc: $('r_c').value, on: $('r_o').value === '1'}).then(function () { closeSheet(); toast('Đã lưu phòng.'); go('nha'); });
    });
  };
  if (e) $('r_del').onclick = function () {
    confirmBox('Xóa phòng ' + r.ten + '? Chỉ xóa được khi phòng chưa có người ở, phiếu thu hay đặt cọc.', 'Xóa').then(function (y) {
      if (!y) { roomForm(r); return; }
      call('delRoom', {ma: r.ma}).then(function () { toast('Đã xóa phòng.'); go('nha'); }, function (er) { toast(er.message, true); });
    });
  };
}
function moveOutForm(t) {
  sheet('<h3>Trả phòng: ' + esc(t.ten) + '</h3><p class="mut" style="margin:6px 0 0">Người này sẽ không còn tính vào số người ở. Hồ sơ vẫn được giữ lại.</p><label>Ngày trả phòng</label><input id="mo_d" type="date" value="' + today() + '">' +
    '<div class="row" style="margin-top:14px"><button class="btn sec" id="mo_x">Hủy</button><button class="btn" id="mo_s">Xác nhận trả phòng</button></div>');
  $('mo_x').onclick = closeSheet;
  $('mo_s').onclick = function () {
    guard($('mo_s'), function () {
      return call('moveOut', {id: t.id, ngay: $('mo_d').value}).then(function (r) {
        closeSheet(); toast('Đã trả phòng.' + (r.conNo > 0 ? ' Phòng còn nợ ' + money(r.conNo) + ', nhớ thu và xử lý tiền cọc.' : ''), r.conNo > 0);
        go(S.view === 'nguoi' ? 'nguoi' : 'nha');
      });
    });
  };
}

/* ----- người ở ----- */
var XE = ['', 'Xe máy', 'Xe điện', 'Khác'];
function tenantForm(t, ph, o) {
  o = o || {}; var e = !!t; t = t || {id: '', ph: ph || '', ten: o.ten || '', cccd: '', sdt: o.sdt || '', xe: '', bs: '', vao: today(), gc: '', dd: false};
  var masked = !isAdm() && e && t.cccd;
  sheet('<h3>' + (e ? 'Sửa thông tin người ở' : 'Thêm người ở') + '</h3><div class="row"><div><label>Phòng</label><select id="t_p">' + roomOpts(t.ph) + '</select></div><div><label>Họ tên</label><input id="t_n" value="' + esc(t.ten) + '"></div>' +
    '<div><label>CCCD (12 số)</label><input id="t_c" inputmode="numeric" autocomplete="off" value="' + esc(masked ? '' : t.cccd) + '" placeholder="' + esc(masked ? 'Đã lưu: ' + t.cccd + ' (bỏ trống để giữ nguyên)' : '') + '"></div><div><label>Số điện thoại</label><input id="t_s" inputmode="tel" value="' + esc(t.sdt) + '"></div>' +
    '<div><label>Loại xe</label><select id="t_x">' + XE.map(function (x) { return '<option value="' + x + '"' + (x === t.xe ? ' selected' : '') + '>' + (x || 'Không có xe') + '</option>'; }).join('') + '</select></div><div><label>Biển số</label><input id="t_b" value="' + esc(t.bs) + '" autocapitalize="characters"></div>' +
    '<div><label>Ngày vào ở</label><input id="t_v" type="date" value="' + esc(t.vao) + '"></div><div><label>Người đại diện thuê phòng</label><select id="t_d"><option value="0">Không</option><option value="1"' + (t.dd ? ' selected' : '') + '>Là người đại diện</option></select></div></div>' +
    '<label>Ghi chú</label><input id="t_g" value="' + esc(t.gc) + '"><h3 style="margin:14px 0 6px">Ảnh CCCD 2 mặt</h3><div class="row"><div id="ph_truoc"></div><div id="ph_sau"></div></div><p class="mut">CCCD và thông tin cá nhân được lưu trong trang tính ẩn. Ảnh lưu trong thư mục riêng trên Google Drive của chủ file. Nhân viên chỉ thấy 3 số cuối CCCD và không xem được ảnh.</p>' +
    '<div class="row" style="margin-top:14px"><button class="btn sec" id="t_x2">Đóng</button><button class="btn" id="t_s2">Lưu</button></div>' +
    (e && isAdm() ? '<button class="btn block" id="t_del" style="margin-top:10px;background:#fff;color:#c92a2a;border:1px solid #f1b4b4">Xóa hồ sơ</button>' : ''));
  $('t_x2').onclick = closeSheet;
  var pend = {truoc: null, sau: null}, has = {truoc: !!t.anhT, sau: !!t.anhS};
  ['truoc', 'sau'].forEach(function (sd) { photoBox(sd, t, pend, has); });
  $('t_s2').onclick = function () {
    guard($('t_s2'), function () {
      return call('saveTenant', {id: t.id, ph: $('t_p').value, ten: $('t_n').value, cccd: $('t_c').value, sdt: $('t_s').value, xe: $('t_x').value, bs: $('t_b').value, vao: $('t_v').value, gc: $('t_g').value, dd: $('t_d').value === '1'}).then(function (rs) {
        return ['truoc', 'sau'].reduce(function (pr, sd) { return pr.then(function () { return pend[sd] ? call('cccdUp', {id: rs.id, side: sd, data: pend[sd]}) : null; }); }, Promise.resolve());
      }).then(function () {
        closeSheet(); toast('Đã lưu thông tin người ở.');
        if (o.done) o.done(); else go(S.view === 'nguoi' ? 'nguoi' : 'nha');
      });
    });
  };
  if (e && isAdm()) $('t_del').onclick = function () {
    confirmBox('Xóa hồ sơ của ' + t.ten + '? Nên dùng "Trả phòng" nếu người này chỉ chuyển đi. Việc xóa không hoàn lại được.', 'Xóa').then(function (y) {
      if (!y) { tenantForm(t, ph, o); return; }
      call('delTenant', {id: t.id}).then(function () { toast('Đã xóa hồ sơ.'); go(S.view === 'nguoi' ? 'nguoi' : 'nha'); }, function (er) { toast(er.message, true); });
    });
  };
}
V.nguoi = function () {
  var tab = S.nt || 'o';
  return Promise.all([loadRooms(), call('tenants', {tatca: true})]).then(function (r) {
    var all = r[1];
    $('main').innerHTML = head('Người ở', all.filter(function (x) { return !x.ra; }).length + ' người đang ở', '<button class="btn" id="addt">' + ic('plus') + 'Thêm người ở</button>') + tabsBar([['o', 'Đang ở'], ['ra', 'Đã trả phòng']], tab, 'tb') +
      '<div class="search" style="margin-bottom:14px">' + ic('search') + '<input id="q" placeholder="Tìm tên, số điện thoại, biển số, phòng"></div><div id="pl" class="grid"></div>';
    function draw() {
      var q = $('q').value.toLowerCase().trim();
      var l = all.filter(function (x) { return (tab === 'o' ? !x.ra : !!x.ra) && (!q || (x.ten + ' ' + x.sdt + ' ' + x.bs + ' ' + x.phong).toLowerCase().indexOf(q) >= 0); });
      $('pl').innerHTML = l.map(function (x) {
        return '<div class="card click" data-id="' + esc(x.id) + '" style="margin:0"><div class="li"><b>' + esc(x.ten) + (x.dd ? ' <span class="tag ok">Đại diện</span>' : '') + '</b><span class="tag">Phòng ' + esc(x.phong) + '</span></div>' +
          '<div class="mut" style="margin-top:4px">' + esc(x.sdt || 'Chưa có SĐT') + (x.cccd ? ' · CCCD ' + esc(x.cccd) : '') + '</div>' + (x.bs ? '<div class="mut">' + esc(x.xe) + ' · ' + esc(x.bs) + '</div>' : '') +
          '<div class="mut">Vào ' + dmyS(x.vao) + (x.ra ? ' · ra ' + dmyS(x.ra) : '') + '</div></div>';
      }).join('') || '<div style="grid-column:1/-1">' + empty('users', 'Không có ai.') + '</div>';
      Array.prototype.forEach.call($('pl').querySelectorAll('.card'), function (c) { c.onclick = function () { var t = all.filter(function (x) { return x.id === c.getAttribute('data-id'); })[0]; if (t.ra) { toast('Người này đã trả phòng từ ' + dmyS(t.ra) + '.'); return; } tenantForm(t, t.ph); }; });
    }
    $('q').oninput = draw; $('addt').onclick = function () { tenantForm(null, ''); };
    Array.prototype.forEach.call($('tb').querySelectorAll('button'), function (b) { b.onclick = function () { S.nt = b.getAttribute('data-t'); go('nguoi'); }; });
    draw();
  });
};

/* ----- đặt cọc ----- */
V.coc = function () {
  var tab = S.ct || 'giu';
  return Promise.all([loadRooms(), call('deposits')]).then(function (r) {
    var all = r[1], G = {giu: ['Đang giữ'], vao: ['Đã vào ở'], xong: ['Đã hoàn', 'Mất cọc']};
    $('main').innerHTML = head('Đặt cọc thuê phòng', 'Theo dõi tiền cọc giữ chỗ và hoàn cọc', '<button class="btn" id="addc">' + ic('plus') + 'Nhận đặt cọc</button>') + tabsBar([['giu', 'Đang giữ chỗ'], ['vao', 'Đã vào ở'], ['xong', 'Đã xử lý']], tab, 'tb') + '<div id="pl" class="grid"></div>';
    var l = all.filter(function (x) { return G[tab].indexOf(x.tt) >= 0; });
    $('pl').innerHTML = l.map(function (x) {
      return '<div class="card click" data-id="' + esc(x.id) + '" style="margin:0"><div class="li"><b>' + esc(x.ten) + '</b><b>' + money(x.tien) + '</b></div><div class="mut">Phòng ' + esc(x.phong) + ' · Tầng ' + x.tang + (x.sdt ? ' · ' + esc(x.sdt) : '') + '</div>' +
        '<div class="mut">Cọc ngày ' + dmyS(x.ngay) + (x.vao ? ' · dự kiến vào ' + dmyS(x.vao) : '') + '</div>' + (x.tt === 'Đã hoàn' ? '<div class="mut">Đã hoàn ' + money(x.hoan) + ' ngày ' + dmyS(x.kt) + '</div>' : x.tt === 'Mất cọc' ? '<div class="mut" style="color:var(--red)">Mất cọc ngày ' + dmyS(x.kt) + '</div>' : '') + (x.gc ? '<div class="mut">' + esc(x.gc) + '</div>' : '') + '</div>';
    }).join('') || '<div style="grid-column:1/-1">' + empty('wallet', 'Không có khoản cọc nào.') + '</div>';
    $('addc').onclick = function () { cocForm(null); };
    Array.prototype.forEach.call($('tb').querySelectorAll('button'), function (b) { b.onclick = function () { S.ct = b.getAttribute('data-t'); go('coc'); }; });
    Array.prototype.forEach.call($('pl').querySelectorAll('.card'), function (c) { c.onclick = function () { cocSheet(all.filter(function (x) { return x.id === c.getAttribute('data-id'); })[0]); }; });
  });
};
function cocForm(c) {
  var e = !!c; c = c || {id: '', ph: '', ten: '', sdt: '', ngay: today(), tien: '', vao: '', gc: ''};
  sheet('<h3>' + (e ? 'Sửa khoản cọc' : 'Nhận đặt cọc') + '</h3><div class="row"><div><label>Phòng</label><select id="c_p">' + roomOpts(c.ph) + '</select></div><div><label>Họ tên người đặt cọc</label><input id="c_n" value="' + esc(c.ten) + '"></div>' +
    '<div><label>Số điện thoại</label><input id="c_s" inputmode="tel" value="' + esc(c.sdt) + '"></div><div><label>Số tiền cọc</label><input id="c_t" type="number" inputmode="numeric" value="' + esc(c.tien) + '"></div>' +
    '<div><label>Ngày nhận cọc</label><input id="c_d" type="date" value="' + esc(c.ngay) + '"></div><div><label>Ngày dự kiến vào ở</label><input id="c_v" type="date" value="' + esc(c.vao) + '"></div></div><label>Ghi chú</label><input id="c_g" value="' + esc(c.gc) + '">' +
    '<div class="row" style="margin-top:14px"><button class="btn sec" id="c_x">Đóng</button><button class="btn" id="c_s2">Lưu</button></div>');
  $('c_x').onclick = closeSheet;
  $('c_s2').onclick = function () {
    guard($('c_s2'), function () {
      return call('saveDeposit', {id: c.id, ph: $('c_p').value, ten: $('c_n').value, sdt: $('c_s').value, tien: $('c_t').value, ngay: $('c_d').value, vao: $('c_v').value, gc: $('c_g').value}).then(function () { closeSheet(); toast('Đã lưu khoản cọc.'); go('coc'); });
    });
  };
}
function cocSheet(c) {
  var open = c.tt === 'Đang giữ', done = c.tt === 'Đã hoàn' || c.tt === 'Mất cọc';
  sheet('<div class="li"><h3>' + esc(c.ten) + '</h3><span class="tag ' + (open ? 'low' : c.tt === 'Đã vào ở' ? 'ok' : '') + '">' + c.tt + '</span></div><p class="mut" style="margin:6px 0 0">Phòng ' + esc(c.phong) + ' · cọc ' + money(c.tien) + ' ngày ' + dmyS(c.ngay) + '</p>' +
    '<div style="display:grid;gap:8px;margin-top:14px">' + (open ? '<button class="btn" id="k_in">Khách vào ở (thêm người ở)</button>' : '') +
    (isAdm() && !done ? '<button class="btn soft" id="k_ref">Hoàn cọc</button><button class="btn sec" id="k_lost">Mất cọc (không hoàn)</button>' : '') +
    (!done || isAdm() ? '<button class="btn sec" id="k_ed">Sửa thông tin</button>' : '') + (isAdm() ? '<button class="btn sec" id="k_del" style="color:#c92a2a">Xóa khoản cọc</button>' : '') + '<button class="btn sec" id="k_x">Đóng</button></div>');
  $('k_x').onclick = closeSheet;
  if ($('k_ed')) $('k_ed').onclick = function () { cocForm(c); };
  if ($('k_in')) $('k_in').onclick = function () {
    tenantForm(null, c.ph, {ten: c.ten, sdt: c.sdt, done: function () { call('depositAct', {id: c.id, act: 'vao'}).then(function () { toast('Đã chuyển cọc sang "Đã vào ở".'); go('coc'); }, function (er) { toast(er.message, true); }); }});
  };
  if ($('k_ref')) $('k_ref').onclick = function () {
    sheet('<h3>Hoàn cọc cho ' + esc(c.ten) + '</h3><p class="mut" style="margin:6px 0 0">Tiền cọc ' + money(c.tien) + '. Nhập số tiền thực hoàn sau khi trừ nợ, hư hỏng (nếu có).</p><label>Số tiền hoàn</label><input id="h_t" type="number" inputmode="numeric" value="' + c.tien + '"><label>Ghi chú (lý do trừ)</label><input id="h_g">' +
      '<div class="row" style="margin-top:14px"><button class="btn sec" id="h_x">Hủy</button><button class="btn" id="h_s">Xác nhận hoàn cọc</button></div>');
    $('h_x').onclick = closeSheet;
    $('h_s').onclick = function () { guard($('h_s'), function () { return call('depositAct', {id: c.id, act: 'hoan', tien: $('h_t').value, gc: $('h_g').value}).then(function () { closeSheet(); toast('Đã hoàn cọc.'); go('coc'); }); }); };
  };
  if ($('k_lost')) $('k_lost').onclick = function () {
    confirmBox('Ghi nhận ' + c.ten + ' mất cọc ' + money(c.tien) + ' (không hoàn lại)?', 'Mất cọc').then(function (y) { if (y) call('depositAct', {id: c.id, act: 'mat'}).then(function () { toast('Đã ghi nhận mất cọc.'); go('coc'); }, function (er) { toast(er.message, true); }); else cocSheet(c); });
  };
  if ($('k_del')) $('k_del').onclick = function () {
    confirmBox('Xóa khoản cọc của ' + c.ten + '? Việc này không hoàn lại được.', 'Xóa').then(function (y) { if (y) call('delDeposit', {id: c.id}).then(function () { toast('Đã xóa.'); go('coc'); }, function (er) { toast(er.message, true); }); else cocSheet(c); });
  };
}

/* ----- phiếu thu tiền hàng tháng ----- */
V.phieu = function () {
  var th = S.pm || thisMonth();
  return call('billMonth', {thang: th}).then(function (L) {
    var phai = 0, thu = 0; L.forEach(function (x) { if (x.bill) { phai += x.bill.tong; thu += x.bill.thu; } });
    $('main').innerHTML = head('Phiếu thu tiền', mLabel(th) + ' · ' + L.length + ' phòng', '<input type="month" id="pm" value="' + th + '" style="width:auto">') +
      '<div class="kpis"><div class="kpi"><small>Đã lập</small><b>' + L.filter(function (x) { return x.bill; }).length + '/' + L.length + '</b></div><div class="kpi"><small>Phải thu</small><b>' + money(phai) + '</b></div><div class="kpi g"><small>Đã thu</small><b>' + money(thu) + '</b></div><div class="kpi a"><small>Còn lại</small><b>' + money(phai - thu) + '</b></div></div><div id="pl" class="grid"></div>';
    $('pl').innerHTML = L.map(function (x) {
      var b = x.bill, tg = !b ? '<span class="tag">Chưa lập</span>' : b.tong - b.thu <= 0 ? '<span class="tag ok">Đã thu đủ</span>' : b.thu > 0 ? '<span class="tag low">Thu một phần</span>' : '<span class="tag out">Chưa thu</span>';
      return '<div class="card click" data-ph="' + esc(x.ph) + '" style="margin:0"><div class="li"><b>Phòng ' + esc(x.ten) + ' · Tầng ' + x.tang + '</b>' + tg + '</div><div class="mut">' + esc(x.nguoi || 'Chưa có người đại diện') + (x.loai === 'kios' ? ' · Kios / VP' : ' · ' + x.soNguoi + ' người') + '</div>' +
        (b ? '<div class="li" style="margin-top:6px"><span>Tổng ' + money(b.tong) + '</span><b style="color:' + (b.tong - b.thu > 0 ? 'var(--red)' : 'var(--p)') + '">Còn ' + money(b.tong - b.thu) + '</b></div>' : '<div class="mut" style="margin-top:6px">Điện đầu ' + fmt(x.d0) + ' · Nước đầu ' + fmt(x.n0) + ' · Chạm để nhập số mới</div>') + '</div>';
    }).join('') || '<div style="grid-column:1/-1">' + empty('receipt', 'Chưa có phòng nào có người ở trong tháng này.') + '</div>';
    $('pm').onchange = function () { if ($('pm').value) { S.pm = $('pm').value; go('phieu'); } };
    Array.prototype.forEach.call($('pl').querySelectorAll('.card'), function (c) {
      c.onclick = function () { var x = L.filter(function (y) { return y.ph === c.getAttribute('data-ph'); })[0]; if (x.bill) go('bill', {id: x.bill.id}); else billForm(x, th); };
    });
  });
};
function billForm(x, th) {
  var b = x.bill, nm = x.nm || 'so', gd = b ? b.gd : x.gd, gn = b ? b.gn : x.gn, d0 = b ? b.d0 : x.d0, n0 = b ? b.n0 : x.n0, phi = b ? b.phi : x.phiMD;
  function phiRow(p) { return '<div class="pr" style="display:grid;grid-template-columns:1fr 110px 36px;gap:8px;margin-bottom:8px"><input class="pn" placeholder="Tên khoản (rác, wifi...)" value="' + esc(p.ten) + '"><input class="pt2" type="number" inputmode="numeric" placeholder="Số tiền" value="' + esc(p.tien) + '"><button type="button" class="btn sec sm px" style="padding:0">' + ic('x') + '</button></div>'; }
  sheet('<h3>Phiếu ' + mLabel(th).toLowerCase() + ' · Phòng ' + esc(x.ten) + '</h3><p class="mut" style="margin:4px 0 0">' + esc(x.nguoi || '') + '</p>' +
    '<label>Tiền thuê phòng</label><input id="b_g" type="number" inputmode="numeric" value="' + (b ? b.gia : x.gia) + '">' +
    '<div class="bx"><b>Điện</b> <span class="mut">đơn giá ' + fmt(gd) + ' đ/số</span><div class="row"><div><label>Số đầu</label><input id="b_d0" type="number" inputmode="decimal" value="' + d0 + '" ' + (isAdm() ? '' : 'readonly') + '></div><div><label>Số cuối</label><input id="b_d1" type="number" inputmode="decimal" value="' + (b ? b.d1 : '') + '" placeholder="Nhập số mới"></div></div><div class="mut" id="b_dt"></div></div>' +
    '<div class="bx"><b>Nước</b> <select id="b_nm" style="width:auto;margin-left:8px"><option value="so">Tính theo số nước</option><option value="tien"' + (nm === 'tien' ? ' selected' : '') + '>Nhập số tiền (không tính số)</option></select><div id="b_nso"><span class="mut">đơn giá ' + fmt(gn) + ' đ/khối</span><div class="row"><div><label>Số đầu</label><input id="b_n0" type="number" inputmode="decimal" value="' + n0 + '" ' + (isAdm() ? '' : 'readonly') + '></div><div><label>Số cuối</label><input id="b_n1" type="number" inputmode="decimal" value="' + (b && b.nm !== 'tien' ? b.n1 : '') + '" placeholder="Nhập số mới"></div></div><div class="mut" id="b_nt"></div></div><div id="b_ntien"><label>Tiền nước tháng này</label><input id="b_tn" type="number" inputmode="numeric" value="' + (b && b.nm === 'tien' ? b.tnuoc : (x.tnuocGoiY || '')) + '" placeholder="Nhập số tiền"></div></div>' +
    '<label>Phí khác (rác, wifi, giữ xe...)</label><div id="b_phi">' + phi.map(phiRow).join('') + '</div><button type="button" class="btn sec sm" id="b_addp">' + ic('plus') + 'Thêm khoản phí</button>' +
    '<label>Ghi chú</label><input id="b_gc" value="' + esc(b ? b.gc : '') + '">' +
    '<div class="tot"><span>Tổng cộng</span><b id="b_tot">0 đ</b></div>' +
    '<div class="row" style="margin-top:12px"><button class="btn sec" id="b_x">Đóng</button><button class="btn" id="b_s">Lưu phiếu</button></div>');
  function readPhi() { return Array.prototype.map.call($('b_phi').querySelectorAll('.pr'), function (r) { return {ten: r.querySelector('.pn').value, tien: r.querySelector('.pt2').value}; }); }
  function calc() {
    var tien = $('b_nm').value === 'tien';
    $('b_nso').style.display = tien ? 'none' : ''; $('b_ntien').style.display = tien ? '' : 'none';
    var a0 = +$('b_d0').value || 0, a1 = $('b_d1').value === '' ? a0 : +$('b_d1').value, w0 = +$('b_n0').value || 0, w1 = $('b_n1').value === '' ? w0 : +$('b_n1').value;
    var td = Math.round((a1 - a0) * gd), tn = tien ? Math.round(+$('b_tn').value || 0) : Math.round((w1 - w0) * gn), kh = readPhi().reduce(function (s, p) { return s + (+p.tien || 0); }, 0), tong = (+$('b_g').value || 0) + td + tn + kh;
    $('b_dt').innerHTML = a1 < a0 ? '<span style="color:var(--red)">Số cuối nhỏ hơn số đầu</span>' : fmt(a1 - a0) + ' số × ' + fmt(gd) + ' = <b>' + money(td) + '</b>';
    $('b_nt').innerHTML = w1 < w0 ? '<span style="color:var(--red)">Số cuối nhỏ hơn số đầu</span>' : fmt(w1 - w0) + ' khối × ' + fmt(gn) + ' = <b>' + money(tn) + '</b>';
    $('b_tot').textContent = money(tong);
  }
  function bindPhi() { Array.prototype.forEach.call($('b_phi').querySelectorAll('.pr'), function (r) { r.querySelector('.px').onclick = function () { r.remove(); calc(); }; r.querySelector('.pt2').oninput = calc; }); }
  $('b_addp').onclick = function () { $('b_phi').insertAdjacentHTML('beforeend', phiRow({ten: '', tien: ''})); bindPhi(); };
  ['b_g', 'b_d0', 'b_d1', 'b_n0', 'b_n1', 'b_tn'].forEach(function (id) { $(id).oninput = calc; });
  $('b_nm').onchange = calc;
  bindPhi(); calc(); $('b_x').onclick = closeSheet;
  $('b_s').onclick = function () {
    guard($('b_s'), function () {
      return call('saveBill', {thang: th, ph: x.ph, gia: $('b_g').value, d0: $('b_d0').value, d1: $('b_d1').value, n0: $('b_n0').value, n1: $('b_n1').value, nm: $('b_nm').value, tnuoc: $('b_tn').value, phi: readPhi(), gc: $('b_gc').value}).then(function (r) { closeSheet(); toast('Đã lưu phiếu, tổng ' + money(r.tong) + '.'); go('bill', {id: r.id}); });
    });
  };
}
function billRows(d) {
  var R = [['Tiền thuê phòng', '', fmt(d.gia)], ['Tiền điện', fmt(d.d0) + ' → ' + fmt(d.d1) + ' = ' + fmt(d.d1 - d.d0) + ' số × ' + fmt(d.gd), fmt(d.tdien)], ['Tiền nước', d.nm === 'tien' ? '' : fmt(d.n0) + ' → ' + fmt(d.n1) + ' = ' + fmt(d.n1 - d.n0) + ' khối × ' + fmt(d.gn), fmt(d.tnuoc)]];
  d.phi.forEach(function (p) { R.push([p.ten, '', fmt(p.tien)]); });
  return R;
}
function billHTML(d) {
  var c = d.cfg || {}, con = d.tong - d.thu, rows = billRows(d);
  return '<div class="hdv"><div class="hv-t">' + esc(c.ten || '') + '</div>' + (c.diachi ? '<div class="hv-s">Địa chỉ: ' + esc(c.diachi) + '</div>' : '') + (c.sdt ? '<div class="hv-s">Zalo: ' + esc(c.sdt) + '</div>' : '') + '<hr class="hv-o">' +
    '<h1>PHIẾU THU TIỀN PHÒNG</h1><div class="hv-m">' + mLabel(d.thang) + ' &nbsp;·&nbsp; Số: ' + esc(d.id) + '</div>' +
    '<div class="hv-k"><b>Phòng ' + esc(d.phong) + ' · Tầng ' + d.tang + '</b><div class="hv-s">Người thuê: ' + esc(d.nguoi) + (d.sdt ? ' · ' + esc(d.sdt) : '') + '</div></div>' +
    '<table class="hv-th" style="width:100%;border-collapse:collapse;margin-top:8px">' + rows.map(function (r) { return '<tr style="border-bottom:1px solid #eee"><td style="padding:9px 6px"><b>' + esc(r[0]) + '</b>' + (r[1] ? '<div class="hv-s">' + esc(r[1]) + '</div>' : '') + '</td><td style="text-align:right;padding:9px 6px;white-space:nowrap">' + r[2] + '</td></tr>'; }).join('') + '</table>' +
    '<div class="hv-tot"><div class="hv-g"><span>TỔNG CỘNG</span><span class="hv-or">' + fmt(d.tong) + ' đ</span></div>' + (d.thu ? '<div class="hv-l"><span>Đã thu</span><b>' + fmt(d.thu) + ' đ</b></div>' : '') + (d.noCu > 0 ? '<div class="hv-l"><span>Nợ các tháng trước</span><b>' + fmt(d.noCu) + ' đ</b></div>' : '') +
    '<div class="hv-g"><span>' + (con > 0 ? 'CÒN PHẢI THU' : 'ĐÃ THANH TOÁN ĐỦ') + '</span><span class="hv-or">' + (con > 0 ? fmt(con) + ' đ' : '✓') + '</span></div></div>' + (d.gc ? '<div class="hv-s" style="margin-top:8px">Ghi chú: ' + esc(d.gc) + '</div>' : '') + '</div>';
}
/* ảnh phiếu để gửi qua Zalo */
var HD_OR = '#e0590d';
function paintBill(x, d, W) {
  var c = d.cfg || {}, bk = parseBank(c.nganhang || ''), con = d.tong - d.thu, P = 36, IW = W - 2 * P, y = P, F = 'system-ui,-apple-system,"Segoe UI",Roboto,Arial,sans-serif', qr = '';
  if (con > 0) { try { qr = vietQR(bk, con, d.id); } catch (e) { qr = ''; } }
  function font(sz, b, it) { x.font = (it ? 'italic ' : '') + (b ? '700 ' : '400 ') + sz + 'px ' + F; }
  function wrap(t, mw) { var out = []; String(t == null ? '' : t).split('\n').forEach(function (p) { var cur = ''; p.split(' ').forEach(function (w) { var tr = cur ? cur + ' ' + w : w; if (x.measureText(tr).width > mw && cur) { out.push(cur); cur = w; } else cur = tr; }); out.push(cur); }); return out; }
  function text(t, px, py, al, col) { x.textAlign = al || 'left'; x.fillStyle = col || '#1a1a1a'; x.fillText(t, px, py); }
  function para(t, sz, b, lh, col, al) { font(sz, b); wrap(t, IW).forEach(function (l) { y += lh; text(l, al === 'center' ? W / 2 : P, y, al || 'left', col); }); }
  function line(yy, h, col) { x.fillStyle = col; x.fillRect(P, yy, IW, h); }
  x.fillStyle = '#fff'; x.fillRect(0, 0, W, 5000);
  if (c.ten) para(c.ten, 30, true, 38, HD_OR);
  if (c.diachi) para('Địa chỉ: ' + c.diachi, 19, false, 29, '#555');
  if (c.sdt) para('Zalo: ' + c.sdt, 19, false, 29, '#555');
  y += 16; line(y, 3, HD_OR); y += 22;
  para('PHIẾU THU TIỀN PHÒNG', 36, true, 46, '#1a1a1a', 'center');
  y += 2; para(mLabel(d.thang) + '   ·   Số: ' + d.id, 19, false, 30, '#666', 'center');
  y += 14; para('Phòng ' + d.phong + ' · Tầng ' + d.tang, 24, true, 34);
  para('Người thuê: ' + d.nguoi + (d.sdt ? ' · ' + d.sdt : ''), 19, false, 29, '#555');
  y += 14; var R = billRows(d), rx = P + IW - 14, lx = P + 14;
  R.forEach(function (r) {
    font(22, true); y += 38; text(r[0], lx, y, 'left'); text(r[2], rx, y, 'right');
    if (r[1]) { font(18, false); wrap(r[1], IW - 40).forEach(function (l) { y += 26; text(l, lx, y, 'left', '#777'); }); }
    y += 12; line(y, 1, '#eee');
  });
  y += 12; line(y, 3, '#1a1a1a'); y += 6;
  function lr(l, r, sz, b, col, rcol, lh) { y += lh; font(sz, b); text(l, lx, y, 'left', col); text(r, rx, y, 'right', rcol || col); }
  y += 8; font(32, true); y += 46; text('TỔNG CỘNG', lx, y, 'left'); font(38, true); text(fmt(d.tong) + ' đ', rx, y, 'right', HD_OR);
  if (d.thu) lr('Đã thu', fmt(d.thu) + ' đ', 21, false, '#555', null, 38);
  if (d.noCu > 0) lr('Nợ các tháng trước', fmt(d.noCu) + ' đ', 21, false, '#c92a2a', null, 36);
  lr(con > 0 ? 'Còn phải thu' : 'Đã thanh toán đủ', con > 0 ? fmt(con) + ' đ' : '✓', 24, true, '#1a1a1a', con > 0 ? HD_OR : '#047857', 44);
  if (d.gc) { y += 8; para('Ghi chú: ' + d.gc, 18, false, 28, '#666'); }
  y += 20; line(y, 1, '#ddd'); y += 8;
  if (bk.stk || c.nganhang) {
    var top = y + 14, qs = qr ? 190 : 0, ly = top;
    font(24, true); ly += 28; text('Thanh toán chuyển khoản', P, ly, 'left'); font(20, false);
    var lines = bk.stk ? ['STK: ' + bk.stk + (bk.nh ? ' - ' + bk.nh : '')].concat(bk.chu ? ['Chủ TK: ' + bk.chu] : []) : wrap(c.nganhang, IW - qs - 20);
    if (qr) lines.push('Nội dung: ' + d.id);
    lines.forEach(function (l) { ly += 30; text(l, P, ly, 'left'); });
    if (qr) { font(16, false); ly += 26; text('Quét mã để chuyển đúng số tiền', P, ly, 'left', '#888'); QR_.draw(x, qr, P + IW - qs, top - 4, qs); }
    y = Math.max(ly, top + qs) + 14;
  }
  y += 18; font(21, false, true); text('Cảm ơn quý khách!', W / 2, y + 20, 'center', '#777');
  return y + 20 + P;
}
function billCanvas(d) {
  var W = 720, sc = document.createElement('canvas').getContext('2d'), h = Math.ceil(paintBill(sc, d, W));
  var c = document.createElement('canvas'), K = 2; c.width = W * K; c.height = h * K;
  var x = c.getContext('2d'); x.scale(K, K); paintBill(x, d, W);
  return c;
}
V.bill = function (arg) {
  return call('getBill', {id: arg.id}).then(function (d) {
    var con = d.tong - d.thu;
    $('main').innerHTML = '<div class="noprint"><div style="display:flex;gap:10px;margin-bottom:14px;flex-wrap:wrap"><button class="btn" id="shr">' + ic('in') + 'Gửi ảnh cho khách</button><button class="btn soft" id="pr">' + ic('print') + 'In / Lưu PDF</button>' + (con > 0 ? '<button class="btn soft" id="pay">' + ic('cash') + 'Ghi nhận thu tiền</button>' : '') + '<button class="btn sec" id="ed">Sửa phiếu</button>' + (isAdm() ? '<button class="btn sec" id="dl" style="color:#c92a2a">Xóa phiếu</button>' : '') + '<button class="btn sec" id="bk">' + ic('back') + 'Quay lại</button></div></div>' + billHTML(d) +
      (d.pay.length ? '<div class="card noprint" style="margin-top:14px"><h3 style="margin-bottom:8px">Các lần thu tiền</h3>' + d.pay.map(function (p) { return '<div class="li" style="padding:6px 0;border-top:1px solid var(--line)"><span>' + esc(p.ngay) + ' · ' + esc(p.ht) + (p.gc ? ' · ' + esc(p.gc) : '') + '</span><span><b>' + money(p.tien) + '</b>' + (isAdm() ? ' <button class="btn sm sec" data-del="' + p.row + '" style="color:#c92a2a">Xóa</button>' : '') + '</span></div>'; }).join('') + '</div>' : '');
    $('pr').onclick = function () { window.print(); };
    $('shr').onclick = function () {
      d.kh = {ten: d.nguoi || d.phong}; shareInvoice(d, billCanvas);
      var xb = $('s_x'); if (!xb) return;
      var msg = 'Chào ' + (d.nguoi || 'bạn') + ', phiếu thu tiền phòng ' + d.phong + ' ' + mLabel(d.thang).toLowerCase() + ': tổng ' + fmt(d.tong) + ' đ' + (con > 0 ? ', còn phải thu ' + fmt(con) + ' đ' : ', đã thanh toán đủ') + '. Cảm ơn bạn!';
      var box = document.createElement('div'); box.style.cssText = 'display:grid;gap:8px;margin-top:10px';
      box.innerHTML = (d.sdt ? '<button type="button" class="btn soft" id="s_zl">Mở Zalo của ' + esc(d.nguoi || '') + ' (' + esc(d.sdt) + ')</button>' : '<p class="mut" style="margin:0">Người thuê chưa có số điện thoại, hãy thêm ở mục Người ở để mở nhanh Zalo.</p>') + '<button type="button" class="btn sec" id="s_msg">Sao chép lời nhắn</button>';
      xb.parentNode.insertBefore(box, xb);
      $('s_msg').onclick = function () { (navigator.clipboard ? navigator.clipboard.writeText(msg) : Promise.reject()).then(function () { toast('Đã sao chép lời nhắn.'); }, function () { toast('Không sao chép được.', true); }); };
      if ($('s_zl')) $('s_zl').onclick = function () { var ph = String(d.sdt).replace(/\D/g, ''); toast('Hãy bấm "Sao chép ảnh" hoặc "Chia sẻ" trước, rồi dán ảnh vào khung chat Zalo.'); window.open('https://zalo.me/' + ph, '_blank'); };
    };
    $('bk').onclick = function () { S.pm = d.thang; go('phieu'); };
    $('ed').onclick = function () {
      call('billMonth', {thang: d.thang}).then(function (L) { var x = L.filter(function (y) { return y.ph === d.ph; })[0]; if (x) billForm(x, d.thang); else toast('Không mở được phiếu để sửa.', true); }).catch(function (e) { toast(e.message, true); });
    };
    if ($('pay')) $('pay').onclick = function () {
      sheet('<h3>Ghi nhận thu tiền · Phòng ' + esc(d.phong) + '</h3><p class="mut" style="margin:6px 0 0">Còn phải thu ' + money(con) + '</p><label>Số tiền thu</label><input id="p_t" type="number" inputmode="numeric" value="' + con + '"><div class="row"><div><label>Hình thức</label><select id="p_h"><option>Tiền mặt</option><option>Chuyển khoản</option></select></div><div><label>Ngày thu</label><input id="p_d" type="date" value="' + today() + '"></div></div><label>Ghi chú</label><input id="p_g">' +
        '<div class="row" style="margin-top:14px"><button class="btn sec" id="p_x">Hủy</button><button class="btn" id="p_s">Ghi nhận</button></div>');
      $('p_x').onclick = closeSheet;
      $('p_s').onclick = function () { guard($('p_s'), function () { return call('payBill', {id: d.id, tien: $('p_t').value, ht: $('p_h').value, ngay: $('p_d').value, gc: $('p_g').value}).then(function (r) { closeSheet(); toast(r.con > 0 ? 'Đã ghi nhận. Còn lại ' + money(r.con) + '.' : 'Đã thu đủ phiếu này.'); go('bill', {id: d.id}); }); }); };
    };
    if ($('dl')) $('dl').onclick = function () {
      confirmBox('Xóa phiếu ' + d.id + ' (' + mLabel(d.thang) + ', phòng ' + d.phong + ')? Các khoản thu của phiếu cũng bị xóa. Không hoàn lại được.', 'Xóa phiếu').then(function (y) { if (y) call('delBill', {id: d.id}).then(function () { toast('Đã xóa phiếu.'); S.pm = d.thang; go('phieu'); }, function (e) { toast(e.message, true); }); });
    };
    Array.prototype.forEach.call($('main').querySelectorAll('[data-del]'), function (b) { b.onclick = function () { confirmBox('Xóa khoản thu này?', 'Xóa').then(function (y) { if (y) call('delPay', {row: b.getAttribute('data-del')}).then(function () { toast('Đã xóa khoản thu.'); go('bill', {id: d.id}); }, function (e) { toast(e.message, true); }); }); }; });
  });
};

/* ----- người dùng ----- */
V.users = function () {
  return call('users').then(function (L) {
    $('main').innerHTML = head('Người dùng', L.length + ' tài khoản', '<button class="btn" id="addu">' + ic('plus') + 'Tạo tài khoản</button>') + '<div class="grid">' + L.map(function (u) {
      return '<div class="card click" data-u="' + esc(u.u) + '" style="margin:0;' + (u.active ? '' : 'opacity:.55') + '"><div class="li"><b>' + esc(u.name) + '</b><span class="tag ' + (u.role === 'admin' ? 'ok' : '') + '">' + (u.role === 'admin' ? 'Quản trị' : 'Nhân viên') + '</span></div><div class="mut">Tên đăng nhập: ' + esc(u.u) + (u.active ? '' : ' · đã khóa') + (u.must ? ' · chưa đổi mật khẩu tạm' : '') + '</div></div>';
    }).join('') + '</div>';
    $('addu').onclick = function () {
      sheet('<h3>Tạo tài khoản</h3><label>Tên đăng nhập (chữ thường, không dấu)</label><input id="u_u" autocapitalize="none" autocomplete="off"><label>Họ tên</label><input id="u_n"><label>Vai trò</label><select id="u_r"><option value="staff">Nhân viên (xem, lập phiếu, thu tiền)</option><option value="admin">Quản trị viên (toàn quyền)</option></select><label>Mật khẩu tạm (bỏ trống để app tự tạo)</label><input id="u_p" autocomplete="off"><p class="mut">Người dùng phải đổi mật khẩu ở lần đăng nhập đầu tiên.</p><div class="row" style="margin-top:14px"><button class="btn sec" id="u_x">Hủy</button><button class="btn" id="u_s">Tạo</button></div>');
      $('u_x').onclick = closeSheet;
      $('u_s').onclick = function () { guard($('u_s'), function () { return call('addUser', {u: $('u_u').value, name: $('u_n').value, role: $('u_r').value, pass: $('u_p').value}).then(function (r) { passBox('Đã tạo tài khoản ' + r.u, r); }); }); };
    };
    Array.prototype.forEach.call($('main').querySelectorAll('[data-u]'), function (c) {
      c.onclick = function () {
        var u = L.filter(function (x) { return x.u === c.getAttribute('data-u'); })[0];
        sheet('<h3>' + esc(u.name) + '</h3><p class="mut" style="margin:4px 0 12px">' + esc(u.u) + '</p><div style="display:grid;gap:8px"><button class="btn soft" id="a_rs">Đặt lại mật khẩu</button><button class="btn sec" id="a_ac">' + (u.active ? 'Khóa tài khoản' : 'Mở khóa tài khoản') + '</button><button class="btn sec" id="a_ro">' + (u.role === 'admin' ? 'Hạ xuống nhân viên' : 'Nâng lên quản trị viên') + '</button><button class="btn sec" id="a_x">Đóng</button></div>');
        $('a_x').onclick = closeSheet;
        $('a_rs').onclick = function () { confirmBox('Đặt lại mật khẩu của ' + u.u + '? Mật khẩu cũ sẽ không dùng được nữa.', 'Đặt lại').then(function (y) { if (y) call('resetUser', {u: u.u}).then(function (r) { passBox('Đã đặt lại mật khẩu ' + r.u, r); }, function (e) { toast(e.message, true); }); }); };
        $('a_ac').onclick = function () { call('setUser', {u: u.u, active: !u.active}).then(function () { closeSheet(); toast('Đã cập nhật.'); go('users'); }, function (e) { toast(e.message, true); }); };
        $('a_ro').onclick = function () { call('setUser', {u: u.u, role: u.role === 'admin' ? 'staff' : 'admin'}).then(function () { closeSheet(); toast('Đã cập nhật quyền.'); go('users'); }, function (e) { toast(e.message, true); }); };
      };
    });
  });
};
function passBox(t, r) {
  sheet('<h3>' + esc(t) + '</h3><p style="margin:10px 0 4px">Tên đăng nhập: <b>' + esc(r.u) + '</b></p><p style="margin:0 0 4px">Mật khẩu tạm: <b style="font-size:20px;letter-spacing:.04em;user-select:all">' + esc(r.pass) + '</b></p><p class="mut">Hãy gửi riêng cho người dùng, không gửi vào nhóm chat. Mật khẩu này chỉ hiện một lần.</p><button class="btn block" id="pb_x">Đã ghi lại</button>');
  $('pb_x').onclick = function () { closeSheet(); go('users'); };
}

/* ----- cài đặt, trợ giúp ----- */
V.cai = function () {
  return call('me').then(function (me) {
    var c = me.cfg;
    $('main').innerHTML = head('Cài đặt', 'Thông tin in trên phiếu thu và đơn giá điện, nước') +
      '<div class="card"><h3>Thông tin nhà trọ</h3><label>Tên nhà trọ (in trên phiếu)</label><input id="c_ten" value="' + esc(c.ten) + '"><label>Tên hiển thị trong app</label><input id="c_ngan" value="' + esc(c.ngan) + '"><label>Địa chỉ</label><input id="c_dc" value="' + esc(c.diachi) + '"><label>Điện thoại / Zalo</label><input id="c_sdt" value="' + esc(c.sdt) + '"><label>Ngày thu tiền hàng tháng (ngày 1 đến 28)</label><input id="c_nt" type="number" inputmode="numeric" min="1" max="28" value="' + esc(c.ngay_thu || 5) + '"><p class="mut">Trang tổng quan sẽ nhắc trước ngày này và nhắc tiếp khi quá hạn mà còn phòng chưa thu.</p>' +
      '<label>Ngân hàng nhận tiền</label><input id="c_nh" value="' + esc(c.nganhang) + '" placeholder="Techcombank - 1234567890 - NGUYEN VAN A"><p class="mut">Có ngân hàng và số tài khoản thì phiếu tự có mã QR chuyển khoản đúng số tiền còn thiếu.</p></div>' +
      '<div class="card"><h3>Đơn giá</h3><div class="row"><div><label>Giá điện (đồng mỗi số)</label><input id="c_gd" type="number" inputmode="numeric" value="' + esc(c.gia_dien) + '"></div><div><label>Giá nước (đồng mỗi khối)</label><input id="c_gn" type="number" inputmode="numeric" value="' + esc(c.gia_nuoc) + '"></div></div><label>Cách tính nước mặc định cho phiếu mới</label><select id="c_nm"><option value="so"' + (c.nuoc_mode !== 'tien' ? ' selected' : '') + '>Theo số nước (đầu, cuối)</option><option value="tien"' + (c.nuoc_mode === 'tien' ? ' selected' : '') + '>Nhập số tiền trực tiếp</option></select><label>Phí khác mặc định, mỗi dòng một khoản (Tên: số tiền)</label><textarea id="c_phi" rows="3" placeholder="Rác: 20000&#10;Wifi: 50000">' + esc(c.phi) + '</textarea><p class="mut">Đổi đơn giá chỉ áp dụng cho các phiếu lập sau này. Phiếu đã lập giữ nguyên đơn giá cũ.</p></div>' +
      '<button class="btn block" id="c_s">Lưu cài đặt</button><div class="row" style="margin-top:12px"><button class="btn sec" id="c_pw">Đổi mật khẩu của tôi</button><button class="btn sec" id="c_out">Đăng xuất</button></div>';
    $('c_s').onclick = function () {
      guard($('c_s'), function () {
        return call('setCfg', {ten: $('c_ten').value, ngan: $('c_ngan').value, diachi: $('c_dc').value, sdt: $('c_sdt').value, ngay_thu: $('c_nt').value, nganhang: $('c_nh').value, gia_dien: $('c_gd').value, gia_nuoc: $('c_gn').value, nuoc_mode: $('c_nm').value, phi: $('c_phi').value}).then(function (cf) { S.cfg = cf; applyBrand(); toast('Đã lưu cài đặt.'); });
      });
    };
    $('c_out').onclick = doOut;
    $('c_pw').onclick = function () { $('app').classList.add('hidden'); $('chpw').classList.remove('hidden'); $('po').value = ''; $('pn').value = ''; $('pn2').value = ''; $('pmsg').textContent = ''; $('chnote').textContent = 'Nhập mật khẩu hiện tại và mật khẩu mới (tối thiểu 8 ký tự).'; $('pcancel').classList.remove('hidden'); };
  });
};
V.help = function () {
  var Z = '0786319499';
  $('main').innerHTML = head('Trợ giúp', 'Cần hỗ trợ hoặc góp ý, liên hệ trực tiếp qua Zalo') + '<div class="card hlp"><h3>Liên hệ hỗ trợ</h3><p class="mut">Zalo: <b>' + Z + '</b></p></div>' +
    '<div class="card hlp"><h3>Hướng dẫn nhanh</h3><ol><li><b>Nhà và phòng:</b> thêm phòng theo từng tầng, nhập giá thuê và số điện nước ban đầu.</li><li><b>Người ở:</b> thêm người vào phòng, nhập CCCD, số điện thoại, loại xe và biển số.</li><li><b>Đặt cọc:</b> nhận cọc giữ chỗ, khi khách vào ở bấm "Khách vào ở", khi trả phòng bấm "Hoàn cọc".</li><li><b>Phiếu thu tiền:</b> chọn tháng, chạm vào phòng, nhập số điện nước cuối kỳ, lưu rồi gửi ảnh phiếu cho khách.</li><li><b>Thu tiền:</b> mở phiếu, bấm "Ghi nhận thu tiền". Khách trả nhiều lần cũng được.</li></ol></div>';
};

/* ----- nhật ký và xuất file của từng phòng ----- */
function roomLog(r) {
  call('roomHist', {ph: r.ma}).then(function (h) {
    sheet('<h3>Nhật ký phòng ' + esc(r.ten) + '</h3><p class="mut" style="margin:4px 0 10px">Người vào ra, đặt cọc, phiếu thu và các lần thu tiền của phòng này.</p><div style="max-height:55vh;overflow:auto">' +
      (h.ev.map(function (e) { return '<div class="li" style="padding:8px 0;border-top:1px solid var(--line);align-items:flex-start"><div class="l" style="white-space:normal"><b style="white-space:normal">' + esc(e.nd) + '</b><span class="mut">' + dmyS(e.k) + ' · ' + esc(e.loai) + '</span></div>' + (e.tien ? '<div class="r"><b style="color:' + (e.tien < 0 ? 'var(--red)' : 'var(--p)') + '">' + money(e.tien) + '</b></div>' : '') + '</div>'; }).join('') || '<p class="mut">Phòng chưa có hoạt động nào.</p>') +
      '</div><div class="row" style="margin-top:12px"><button class="btn sec" id="l_x">Đóng</button><button class="btn" id="l_xl">Xuất Excel phòng</button></div>');
    $('l_x').onclick = closeSheet; $('l_xl').onclick = function () { roomExport(r); };
  }).catch(function (e) { toast(e.message, true); });
}
function roomExport(r) {
  call('roomHist', {ph: r.ma}).then(function (h) {
    var c = S.cfg || {}, hd = function (t, sub) { return [[{v: c.ten || '', s: 1}], [{v: c.diachi || '', s: 0}], [''], [{v: t, s: 2}], [{v: sub, s: 9}], ['']]; };
    var sub = 'Phòng ' + h.room.ten + ' · Tầng ' + h.room.tang + ' · ' + (h.room.loai === 'kios' ? 'Kios / VP' : 'Nhà ở') + ' · xuất ngày ' + dmyS(today());
    var A = hd('THÔNG TIN PHÒNG ' + h.room.ten.toUpperCase(), sub);
    A.push([{v: 'Họ tên', s: 3}, {v: 'Số điện thoại', s: 3}, {v: 'CCCD', s: 3}, {v: 'Xe', s: 3}, {v: 'Biển số', s: 3}, {v: 'Ngày vào', s: 3}, {v: 'Ngày ra', s: 3}, {v: 'Đại diện', s: 3}]);
    h.people.forEach(function (x) { A.push([{v: x.ten, s: 4}, {v: x.sdt, s: 4}, {v: x.cccd, s: 4}, {v: x.xe, s: 4}, {v: x.bs, s: 4}, {v: dmyS(x.vao), s: 4}, {v: dmyS(x.ra), s: 4}, {v: x.dd ? 'Có' : '', s: 4}]); });
    A.push(['']); A.push([{v: 'Đặt cọc', s: 7}]);
    h.cocs.forEach(function (x) { A.push([{v: x.ten, s: 4}, {v: dmyS(x.ngay), s: 4}, {v: x.tien, s: 5}, {v: x.tt, s: 4}, {v: x.tt === 'Đã hoàn' ? x.hoan : '', s: 5}]); });
    var Bs = hd('PHIẾU THU TIỀN PHÒNG ' + h.room.ten.toUpperCase(), sub);
    Bs.push([{v: 'Tháng', s: 3}, {v: 'Tiền thuê', s: 3}, {v: 'Điện đầu', s: 3}, {v: 'Điện cuối', s: 3}, {v: 'Tiền điện', s: 3}, {v: 'Nước đầu', s: 3}, {v: 'Nước cuối', s: 3}, {v: 'Tiền nước', s: 3}, {v: 'Phí khác', s: 3}, {v: 'Tổng cộng', s: 3}, {v: 'Đã thu', s: 3}, {v: 'Còn lại', s: 3}]);
    var r0 = Bs.length + 1;
    h.bills.forEach(function (b, i) { var n = r0 + i; Bs.push([{v: b.thang, s: 4}, {v: b.gia, s: 5}, {v: b.d0, s: 5}, {v: b.d1, s: 5}, {v: b.tdien, s: 5}, {v: b.n0, s: 5}, {v: b.n1, s: 5}, {v: b.tnuoc, s: 5}, {v: b.khac, s: 5}, {v: b.tong, s: 5}, {v: b.thu, s: 5}, {v: b.tong - b.thu, s: 5, f: 'J' + n + '-K' + n}]); });
    var rl = Bs.length + 1;
    if (h.bills.length) Bs.push([{v: 'Cộng', s: 7}, {v: '', s: 7}, '', '', {v: h.bills.reduce(function (s, b) { return s + b.tdien; }, 0), s: 6, f: 'SUM(E' + r0 + ':E' + (rl - 1) + ')'}, '', '', {v: h.bills.reduce(function (s, b) { return s + b.tnuoc; }, 0), s: 6, f: 'SUM(H' + r0 + ':H' + (rl - 1) + ')'}, {v: h.bills.reduce(function (s, b) { return s + b.khac; }, 0), s: 6, f: 'SUM(I' + r0 + ':I' + (rl - 1) + ')'}, {v: h.bills.reduce(function (s, b) { return s + b.tong; }, 0), s: 6, f: 'SUM(J' + r0 + ':J' + (rl - 1) + ')'}, {v: h.bills.reduce(function (s, b) { return s + b.thu; }, 0), s: 6, f: 'SUM(K' + r0 + ':K' + (rl - 1) + ')'}, {v: h.bills.reduce(function (s, b) { return s + b.tong - b.thu; }, 0), s: 6, f: 'SUM(L' + r0 + ':L' + (rl - 1) + ')'}]);
    var N = hd('NHẬT KÝ PHÒNG ' + h.room.ten.toUpperCase(), sub);
    N.push([{v: 'Ngày', s: 3}, {v: 'Loại', s: 3}, {v: 'Nội dung', s: 3}, {v: 'Số tiền', s: 3}]);
    h.ev.forEach(function (e) { N.push([{v: dmyS(e.k), s: 4}, {v: e.loai, s: 4}, {v: e.nd, s: 4}, {v: e.tien || '', s: 5}]); });
    dlXlsx([{name: 'Thông tin', cols: [24, 16, 16, 12, 14, 12, 12, 10], rows: A, merges: ['A4:H4', 'A5:H5']}, {name: 'Phiếu thu', cols: [10, 14, 10, 10, 14, 10, 10, 14, 12, 14, 14, 14], rows: Bs, merges: ['A4:L4', 'A5:L5'], land: true}, {name: 'Nhật ký', cols: [12, 12, 60, 16], rows: N, merges: ['A4:D4', 'A5:D5']}], 'Phong-' + fnTxt(h.room.ten) + '-' + today() + '.xlsx');
  }).catch(function (e) { toast(e.message, true); });
}
function fnTxt(s) { return String(s).replace(/[^0-9A-Za-zÀ-ỹ]+/g, '-').replace(/^-|-$/g, ''); }

/* ----- nhật ký chung: lọc theo phòng, khoảng ngày, xuất Excel ----- */
V.nk = function () {
  var f = S.nkf || {ph: '', tu: today().slice(0, 8) + '01', den: today()};
  S.nkf = f;
  return Promise.all([loadRooms(), call('roomHist', {ph: f.ph})]).then(function (r) {
    var h = r[1], ev = h.ev.filter(function (e) { return e.k >= f.tu && e.k <= f.den; });
    $('main').innerHTML = head('Nhật ký', 'Người vào ra, đặt cọc, phiếu thu và thu tiền', '<button class="btn" id="nkx">' + ic('in') + 'Xuất Excel</button>') +
      '<div class="card"><div class="row"><div><label>Phòng</label><select id="nk_p"><option value="">Tất cả phòng</option>' + (S.rooms || []).map(function (x) { return '<option value="' + esc(x.ma) + '"' + (x.ma === f.ph ? ' selected' : '') + '>Tầng ' + x.tang + ' · ' + esc(x.ten) + '</option>'; }).join('') + '</select></div><div><label>Từ ngày</label><input id="nk_t" type="date" value="' + f.tu + '"></div><div><label>Đến ngày</label><input id="nk_d" type="date" value="' + f.den + '"></div></div></div>' +
      '<div class="card">' + (ev.map(function (e) { return '<div class="li" style="padding:8px 0;border-top:1px solid var(--line);align-items:flex-start"><div class="l" style="white-space:normal"><b style="white-space:normal">' + (f.ph ? '' : esc(e.ph) + ': ') + esc(e.nd) + '</b><span class="mut">' + dmyS(e.k) + ' · ' + esc(e.loai) + '</span></div>' + (e.tien ? '<div class="r"><b style="color:' + (e.tien < 0 ? 'var(--red)' : 'var(--p)') + '">' + money(e.tien) + '</b></div>' : '') + '</div>'; }).join('') || '<p class="mut" style="margin:0">Không có hoạt động trong khoảng này.</p>') + '</div>';
    function chg() { if (!$('nk_t').value || !$('nk_d').value) return; S.nkf = {ph: $('nk_p').value, tu: $('nk_t').value, den: $('nk_d').value}; go('nk'); }
    $('nk_p').onchange = chg; $('nk_t').onchange = chg; $('nk_d').onchange = chg;
    $('nkx').onclick = function () {
      var c = S.cfg || {}, N = [[{v: c.ten || '', s: 1}], [{v: c.diachi || '', s: 0}], [''], [{v: 'NHẬT KÝ ' + (f.ph ? h.room.ten.toUpperCase() : 'TẤT CẢ PHÒNG'), s: 2}], [{v: 'Từ ngày ' + dmyS(f.tu) + ' đến ngày ' + dmyS(f.den), s: 9}], [''], [{v: 'Ngày', s: 3}, {v: 'Phòng', s: 3}, {v: 'Loại', s: 3}, {v: 'Nội dung', s: 3}, {v: 'Số tiền', s: 3}]];
      ev.forEach(function (e) { N.push([{v: dmyS(e.k), s: 4}, {v: e.ph, s: 4}, {v: e.loai, s: 4}, {v: e.nd, s: 4}, {v: e.tien || '', s: 5}]); });
      dlXlsx([{name: 'Nhật ký', cols: [12, 16, 12, 60, 16], rows: N, merges: ['A4:E4', 'A5:E5']}], 'Nhat-ky-' + (f.ph ? fnTxt(h.room.ten) : 'tat-ca') + '-' + f.tu + '-den-' + f.den + '.xlsx');
    };
  });
};

/* ----- ảnh CCCD: chọn hoặc chụp, thu nhỏ trước khi gửi ----- */
function shrinkImg(file, cb, er) {
  var fr = new FileReader();
  fr.onload = function () {
    var im = new Image();
    im.onload = function () {
      var m = 1400, k = Math.min(1, m / Math.max(im.width, im.height)), c = document.createElement('canvas');
      c.width = Math.round(im.width * k); c.height = Math.round(im.height * k);
      c.getContext('2d').drawImage(im, 0, 0, c.width, c.height); cb(c.toDataURL('image/jpeg', 0.82));
    };
    im.onerror = function () { er('Không đọc được ảnh này.'); };
    im.src = fr.result;
  };
  fr.onerror = function () { er('Không đọc được ảnh này.'); };
  fr.readAsDataURL(file);
}
function photoBox(sd, t, pend, has) {
  var box = $('ph_' + sd), lb = sd === 'truoc' ? 'Mặt trước' : 'Mặt sau';
  function draw() {
    box.innerHTML = '<label>' + lb + '</label>' + (pend[sd] ? '<img src="' + pend[sd] + '" style="width:100%;border-radius:10px;border:1px solid var(--line);margin-bottom:6px">' : '') +
      '<div class="mut" style="margin-bottom:6px">' + (pend[sd] ? 'Ảnh mới, sẽ lưu khi bấm Lưu' : has[sd] ? 'Đã có ảnh' : 'Chưa có ảnh') + '</div>' +
      '<label class="btn sec sm" style="display:inline-block;cursor:pointer;margin:0">' + (has[sd] || pend[sd] ? 'Đổi ảnh' : 'Chụp hoặc chọn ảnh') + '<input type="file" accept="image/*" style="display:none"></label>' +
      (has[sd] && t.id && isAdm() ? ' <button type="button" class="btn sec sm" data-a="v">Xem</button> <button type="button" class="btn sec sm" data-a="d" style="color:#c92a2a">Xóa</button>' : '');
    box.querySelector('input').onchange = function (e) {
      var f = e.target.files[0]; if (!f) return;
      shrinkImg(f, function (d) { pend[sd] = d; draw(); }, function (m) { toast(m, true); });
    };
    var v = box.querySelector('[data-a="v"]'), d = box.querySelector('[data-a="d"]');
    if (v) v.onclick = function () {
      call('cccdGet', {id: t.id, side: sd}).then(function (r) { pend['_v' + sd] = r.data; var w = window.open('', '_blank'); if (w) { w.document.write('<img src="' + r.data + '" style="max-width:100%">'); } else toast('Trình duyệt chặn cửa sổ mới. Hãy cho phép cửa sổ bật lên rồi thử lại.', true); }).catch(function (e) { toast(e.message, true); });
    };
    if (d) d.onclick = function () {
      call('cccdDel', {id: t.id, side: sd}).then(function () { has[sd] = false; toast('Đã xóa ảnh.'); draw(); }).catch(function (e) { toast(e.message, true); });
    };
  }
  draw();
}

/* ----- nội quy ----- */
V.nq = function () {
  return call('me').then(function (me) {
    S.cfg = me.cfg; var L = String(me.cfg.noi_quy || '').split('\n').filter(function (x) { return x.trim(); });
    $('main').innerHTML = head('Nội quy', 'Nội quy nhà trọ, tự động ghi vào hợp đồng', '<div style="display:flex;gap:8px"><button class="btn soft" id="nqp">' + ic('print') + 'In nội quy</button>' + (isAdm() ? '<button class="btn" id="nqe">' + ic('edit') + 'Sửa</button>' : '') + '</div>') +
      '<div class="hdv" style="max-width:800px"><div class="hv-t">' + esc(me.cfg.ten || '') + '</div><hr class="hv-o"><h1>NỘI QUY NHÀ TRỌ</h1>' +
      (L.length ? '<ol style="line-height:1.8;padding-left:22px;margin:14px 0">' + L.map(function (x) { return '<li>' + esc(x.replace(/^\s*\d+[.)]\s*/, '')) + '</li>'; }).join('') + '</ol>' : '<p class="mut">Chưa có nội quy.</p>') +
      '<div class="hv-s" style="margin-top:14px">Người thuê đã đọc, hiểu và cam kết thực hiện đầy đủ nội quy này.</div></div>';
    $('nqp').onclick = function () { window.print(); };
    if ($('nqe')) $('nqe').onclick = function () {
      sheet('<h3>Sửa nội quy</h3><p class="mut" style="margin:4px 0 8px">Mỗi dòng là một điều. Không cần gõ số thứ tự.</p><textarea id="nq_t" rows="12">' + esc(L.map(function (x) { return x.replace(/^\s*\d+[.)]\s*/, ''); }).join('\n')) + '</textarea><div class="row" style="margin-top:12px"><button class="btn sec" id="nq_x">Hủy</button><button class="btn" id="nq_s">Lưu nội quy</button></div>');
      $('nq_x').onclick = closeSheet;
      $('nq_s').onclick = function () { guard($('nq_s'), function () { return call('setCfg', {noi_quy: $('nq_t').value}).then(function (cf) { S.cfg = cf; closeSheet(); toast('Đã lưu nội quy.'); go('nq'); }); }); };
    };
  });
};

/* ----- hợp đồng ----- */
function addMonths(k, n) { var p = k.split('-'), d = new Date(+p[0], +p[1] - 1 + n, +p[2] - 1); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
function monthsBetween(a, b) { var x = a.split('-'), y = b.split('-'); return Math.round((+y[0] - +x[0]) * 12 + (+y[1] - +x[1]) + (+y[2] - +x[2] + 1) / 30); }
function hdTag(t) { return '<span class="tag ' + (t === 'Hiệu lực' ? 'ok' : t === 'Hết hạn' ? 'out' : '') + '">' + t + '</span>'; }
V.hd = function () {
  var tab = S.ht || 'hl';
  return Promise.all([loadRooms(), call('contracts')]).then(function (r) {
    var all = r[1], l = all.filter(function (x) { return tab === 'hl' ? x.tt === 'Hiệu lực' : x.tt !== 'Hiệu lực'; });
    $('main').innerHTML = head('Hợp đồng thuê phòng', all.length + ' hợp đồng', '<button class="btn" id="addh">' + ic('plus') + 'Lập hợp đồng</button>') + tabsBar([['hl', 'Đang hiệu lực'], ['ht', 'Hết hạn / đã thanh lý']], tab, 'tb') + '<div class="grid" id="pl"></div>';
    $('pl').innerHTML = l.map(function (x) {
      return '<div class="card click" data-id="' + esc(x.id) + '" style="margin:0"><div class="li"><b>' + esc(x.ten) + '</b>' + hdTag(x.tt) + '</div><div class="mut">Phòng ' + esc(x.phong) + ' · Tầng ' + x.tang + ' · ' + esc(x.id) + '</div><div class="mut">' + dmyS(x.tu) + ' đến ' + dmyS(x.den) + '</div><div class="li" style="margin-top:6px"><span class="mut">Giá thuê</span><b>' + money(x.gia) + '</b></div></div>';
    }).join('') || '<div style="grid-column:1/-1">' + empty('doc', 'Chưa có hợp đồng nào.') + '</div>';
    $('addh').onclick = function () { hdForm(null); };
    Array.prototype.forEach.call($('tb').querySelectorAll('button'), function (b) { b.onclick = function () { S.ht = b.getAttribute('data-t'); go('hd'); }; });
    Array.prototype.forEach.call($('pl').querySelectorAll('.card'), function (c) { c.onclick = function () { go('hdv', {id: c.getAttribute('data-id')}); }; });
  });
};
function hdForm(h) {
  var e = !!h, t0 = today();
  h = h || {id: '', ph: '', ten: '', sdt: '', ky: t0, tu: t0, den: addMonths(t0, 12), gia: '', coc: '', gc: ''};
  sheet('<h3>' + (e ? 'Sửa hợp đồng ' + esc(h.id) : 'Lập hợp đồng') + '</h3><div class="row"><div><label>Phòng</label><select id="h_p">' + roomOpts(h.ph) + '</select></div><div><label>Bên thuê (người ở trong phòng)</label><select id="h_n"></select></div>' +
    '<div><label>Ngày ký</label><input id="h_k" type="date" value="' + esc(h.ky) + '"></div><div><label>Từ ngày</label><input id="h_t" type="date" value="' + esc(h.tu) + '"></div>' +
    '<div><label>Thời hạn (tháng)</label><input id="h_m" type="number" inputmode="numeric" value="' + monthsBetween(h.tu, h.den) + '"></div><div><label>Đến ngày</label><input id="h_d" type="date" value="' + esc(h.den) + '"></div>' +
    '<div><label>Giá thuê mỗi tháng</label><input id="h_g" type="number" inputmode="numeric" value="' + esc(h.gia) + '"></div><div><label>Tiền đặt cọc</label><input id="h_c" type="number" inputmode="numeric" value="' + esc(h.coc) + '"></div></div>' +
    '<label>Ghi chú, điều khoản thêm</label><textarea id="h_gc" rows="3">' + esc(h.gc) + '</textarea><p class="mut">Thông tin bên thuê (họ tên, CCCD, số điện thoại) lấy từ mục Người ở. Hãy nhập đủ CCCD ở mục đó trước.</p>' +
    '<div class="row" style="margin-top:12px"><button class="btn sec" id="h_x">Đóng</button><button class="btn" id="h_s">Lưu hợp đồng</button></div>');
  var people = [];
  function loadP() {
    var ph = $('h_p').value;
    call('tenants', {ph: ph}).then(function (T) {
      people = T; $('h_n').innerHTML = T.map(function (x) { return '<option value="' + esc(x.id) + '"' + (e && x.ten === h.ten ? ' selected' : '') + '>' + esc(x.ten) + (x.dd ? ' (đại diện)' : '') + '</option>'; }).join('') || '<option value="">Phòng chưa có người ở</option>';
      var r = roomOf(ph); if (!e && r) { if (!$('h_g').value) $('h_g').value = r.gia; if (!$('h_c').value && r.coc) $('h_c').value = r.coc; }
    });
  }
  $('h_p').onchange = function () { $('h_g').value = ''; $('h_c').value = ''; loadP(); }; loadP();
  function fromM() { if ($('h_t').value && +$('h_m').value > 0) $('h_d').value = addMonths($('h_t').value, +$('h_m').value); }
  $('h_m').oninput = fromM; $('h_t').onchange = fromM;
  $('h_d').onchange = function () { if ($('h_t').value && $('h_d').value) $('h_m').value = monthsBetween($('h_t').value, $('h_d').value); };
  $('h_x').onclick = closeSheet;
  $('h_s').onclick = function () {
    guard($('h_s'), function () {
      return call('saveContract', {id: h.id, ph: $('h_p').value, nguoi: $('h_n').value, ten: e && !$('h_n').value ? h.ten : '', ky: $('h_k').value, tu: $('h_t').value, den: $('h_d').value, gia: $('h_g').value, coc: $('h_c').value, gc: $('h_gc').value}).then(function (r) { closeSheet(); toast('Đã lưu hợp đồng.'); go('hdv', {id: r.id}); });
    });
  };
}
function hdHTML(d) {
  var c = d.cfg || {}, noiQuy = String(c.noi_quy || '').split('\n').filter(function (x) { return x.trim(); }), n = monthsBetween(d.tu, d.den);
  function dd(k) { return k ? 'ngày ' + k.slice(8, 10) + ' tháng ' + k.slice(5, 7) + ' năm ' + k.slice(0, 4) : '...'; }
  var kios = d.loai === 'kios', phi = (c.phi || []).map(function (p) { return esc(p.ten) + ' ' + fmt(p.tien) + ' đồng/tháng'; }).join('; ');
  function dieu(t, body) { return '<p style="margin:14px 0 4px"><b>' + t + '</b></p>' + body; }
  var A = '<p style="margin:3px 0">Bên A (Bên cho thuê): <b>' + esc(c.chu_nha || c.ten || '........') + '</b>' + (c.ten && c.chu_nha ? ' (' + esc(c.ten) + ')' : '') + '</p>' + (c.diachi ? '<p style="margin:3px 0">Địa chỉ: ' + esc(c.diachi) + '</p>' : '') + (c.sdt ? '<p style="margin:3px 0">Điện thoại: ' + esc(c.sdt) + '</p>' : '');
  var B = '<p style="margin:3px 0">Bên B (Bên thuê): <b>' + esc(d.ten) + '</b></p><p style="margin:3px 0">CCCD số: ' + esc(d.cccd) + '</p>' + (d.sdt ? '<p style="margin:3px 0">Điện thoại: ' + esc(d.sdt) + '</p>' : '');
  return '<div class="hdv" style="max-width:820px;text-align:left"><div style="text-align:center"><b>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b><br>Độc lập - Tự do - Hạnh phúc<hr class="hv-o" style="width:120px;margin:8px auto"></div>' +
    '<h1 style="text-align:center;margin:14px 0 4px">HỢP ĐỒNG THUÊ ' + (kios ? 'MẶT BẰNG / PHÒNG' : 'PHÒNG TRỌ') + '</h1><div style="text-align:center" class="hv-s">Số: ' + esc(d.id) + '</div>' +
    '<p style="margin:12px 0">Hôm nay, ' + dd(d.ky) + ', hai bên gồm:</p>' + A + '<div style="height:6px"></div>' + B +
    dieu('Điều 1. Phòng cho thuê', '<p style="margin:3px 0">Bên A cho Bên B thuê phòng <b>' + esc(d.phong) + '</b>, tầng ' + d.tang + (d.loai === 'kios' ? ' (kios / văn phòng)' : '') + ' tại ' + esc(c.diachi || '........') + (kios ? '' : ', số người ở theo hợp đồng: ' + (d.soNguoi || '........') + ' người') + '.</p>') +
    dieu('Điều 2. Thời hạn thuê', '<p style="margin:3px 0">Thời hạn ' + n + ' tháng, từ ' + dd(d.tu) + ' đến hết ' + dd(d.den) + '. Muốn gia hạn, hai bên thỏa thuận lại trước khi hết hạn ít nhất 30 ngày.</p>') +
    dieu('Điều 3. Giá thuê và thanh toán', '<p style="margin:3px 0">Giá thuê: <b>' + fmt(d.gia) + ' đồng/tháng</b>. Điện: ' + fmt(d.gd) + ' đồng/số. Nước: ' + fmt(d.gn) + ' đồng/khối.' + (phi ? ' Phí khác: ' + phi + '.' : '') + '</p><p style="margin:3px 0">Bên B thanh toán tiền phòng và điện nước vào ngày <b>' + (d.ngayThu || 5) + '</b> hàng tháng, bằng tiền mặt hoặc chuyển khoản. Chậm thanh toán quá 7 ngày, Bên A có quyền nhắc nhở và đơn phương chấm dứt hợp đồng theo Điều 6.</p>') +
    dieu('Điều 4. Tiền đặt cọc', '<p style="margin:3px 0">Bên B đặt cọc <b>' + fmt(d.coc) + ' đồng</b> cho Bên A. Tiền cọc được hoàn lại khi Bên B trả phòng đúng hạn, báo trước theo quy định, thanh toán đủ các khoản và phòng không hư hỏng ngoài hao mòn thông thường. Bên B tự ý bỏ đi hoặc vi phạm hợp đồng thì mất cọc.</p>') +
    dieu('Điều 5. Trách nhiệm của hai bên', '<p style="margin:3px 0"><b>Bên A:</b> giao phòng đúng hiện trạng, đảm bảo quyền sử dụng ổn định trong thời hạn hợp đồng, sửa chữa các hư hỏng không do Bên B gây ra, thực hiện đăng ký tạm trú cho Bên B theo quy định.</p><p style="margin:3px 0"><b>Bên B:</b> sử dụng phòng đúng mục đích, giữ gìn tài sản, thanh toán đúng hạn, bồi thường hư hỏng do mình gây ra, cung cấp giấy tờ tùy thân để đăng ký tạm trú, không cho thuê lại khi chưa được Bên A đồng ý, chấp hành nội quy và pháp luật.</p>') +
    dieu('Điều 6. Chấm dứt hợp đồng', '<p style="margin:3px 0">Mỗi bên muốn chấm dứt trước hạn phải báo trước ít nhất 30 ngày. Bên vi phạm nghiêm trọng nghĩa vụ (không trả tiền, gây mất an ninh trật tự, vi phạm nội quy nhiều lần) thì bên kia có quyền chấm dứt ngay.</p>') +
    dieu('Điều 7. Nội quy', noiQuy.length ? '<ol style="margin:3px 0;padding-left:22px;line-height:1.6">' + noiQuy.map(function (x) { return '<li>' + esc(x.replace(/^\s*\d+[.)]\s*/, '')) + '</li>'; }).join('') + '</ol>' : '<p style="margin:3px 0">Bên B thực hiện nội quy do Bên A ban hành.</p>') +
    (d.gc ? dieu('Điều 8. Thỏa thuận thêm', '<p style="margin:3px 0;white-space:pre-wrap">' + esc(d.gc) + '</p>') : '') +
    dieu('Điều ' + (d.gc ? 9 : 8) + '. Điều khoản chung', '<p style="margin:3px 0">Hai bên cam kết thực hiện đúng hợp đồng. Tranh chấp được giải quyết bằng thương lượng, nếu không được thì đưa ra Tòa án có thẩm quyền. Hợp đồng lập thành 02 bản, mỗi bên giữ 01 bản có giá trị như nhau.</p>') +
    '<div style="display:flex;justify-content:space-around;text-align:center;margin-top:26px"><div><b>ĐẠI DIỆN BÊN A</b><div class="hv-s">(Ký, ghi rõ họ tên)</div><div style="height:80px"></div>' + esc(c.chu_nha || '') + '</div><div><b>ĐẠI DIỆN BÊN B</b><div class="hv-s">(Ký, ghi rõ họ tên)</div><div style="height:80px"></div>' + esc(d.ten) + '</div></div></div>';
}
V.hdv = function (arg) {
  return call('getContract', {id: arg.id}).then(function (d) {
    var a = isAdm();
    $('main').innerHTML = '<div class="noprint"><div style="display:flex;gap:10px;margin-bottom:14px;flex-wrap:wrap"><button class="btn" id="hp">' + ic('print') + 'In / Lưu PDF</button>' + (a ? '<button class="btn sec" id="he">Sửa</button>' : '') + (a && d.tt !== 'Đã thanh lý' ? '<button class="btn sec" id="hl">Thanh lý</button>' : '') + (a ? '<button class="btn sec" id="hx" style="color:#c92a2a">Xóa</button>' : '') + '<button class="btn sec" id="hb">' + ic('back') + 'Quay lại</button></div>' +
      (!a ? '<p class="mut">Nhân viên xem CCCD đã che. Quản trị viên in hợp đồng sẽ có đủ số CCCD.</p>' : '') + '<p class="mut">Trạng thái: ' + hdTag(d.tt) + ' · Mẫu hợp đồng tham khảo, bạn nên kiểm tra lại các điều khoản cho phù hợp trước khi ký.</p></div>' + hdHTML(d);
    $('hp').onclick = function () { window.print(); }; $('hb').onclick = function () { go('hd'); };
    if (a) {
      $('he').onclick = function () { hdForm(d); };
      if ($('hl')) $('hl').onclick = function () { confirmBox('Thanh lý hợp đồng ' + d.id + '? Hợp đồng chuyển sang "Đã thanh lý".', 'Thanh lý').then(function (y) { if (y) call('endContract', {id: d.id}).then(function () { toast('Đã thanh lý.'); go('hdv', {id: d.id}); }, function (e) { toast(e.message, true); }); }); };
      $('hx').onclick = function () { confirmBox('Xóa hợp đồng ' + d.id + '? Không hoàn lại được.', 'Xóa').then(function (y) { if (y) call('delContract', {id: d.id}).then(function () { toast('Đã xóa.'); go('hd'); }, function (e) { toast(e.message, true); }); }); };
    }
  });
};

/* ----- khởi động ----- */
(function () {
  var t = load('tk');
  if (t) { S.token = t; call('me').then(function () { startApp(); }).catch(function () { toLogin(''); }); }
  else toLogin('');
})();
/* ----- thiết lập lần đầu: chưa có tài khoản thì tự tạo quản trị ----- */
run('setupStatus', []).then(function (need) {
  if (!need) return;
  var box = document.querySelector('#login .box'), lb = box.querySelectorAll('label');
  box.querySelector('h2').textContent = 'Thiết lập lần đầu';
  box.querySelector('.sub').textContent = 'Chưa có tài khoản nào. Tạo tài khoản quản trị để bắt đầu.';
  lb[0].textContent = 'Tên đăng nhập quản trị (viết thường, không dấu)';
  lb[1].textContent = 'Mật khẩu (tối thiểu 8 ký tự)';
  $('lu').value = 'admin'; $('lp').autocomplete = 'new-password'; $('lp').onkeydown = null;
  var d = document.createElement('div');
  d.innerHTML = '<label>Nhập lại mật khẩu</label><input id="lp2" type="password" autocomplete="new-password">';
  $('lmsg').parentNode.insertBefore(d, $('lmsg'));
  var b = $('lbtn'); b.textContent = 'Tạo tài khoản và bắt đầu';
  b.onclick = function () {
    var m = $('lmsg'); m.textContent = '';
    if ($('lp').value.length < 8) { m.textContent = 'Mật khẩu tối thiểu 8 ký tự.'; return; }
    if ($('lp').value !== $('lp2').value) { m.textContent = 'Hai lần nhập chưa giống nhau.'; return; }
    b.disabled = true;
    run('firstSetup', [$('lu').value, $('lp').value]).then(function (r) {
      b.disabled = false;
      if (!r.ok) { m.textContent = r.msg; return; }
      S.token = r.token; S.name = r.name; S.role = r.role; save('tk', r.token);
      $('login').classList.add('hidden'); startApp();
    }).catch(function (e) { b.disabled = false; m.textContent = e.message; });
  };
}).catch(function () {});
</script>
</body>
</html>
`;

/**
 * BỘ NHÂN BẢN - tạo nhanh file cho từng khách từ file mẫu sạch.
 * Dán vào Apps Script của file Google Sheets "Bộ nhân bản" (Tiện ích mở rộng > Apps Script).
 *
 * Sheet "Mẫu":      A = Loại, B = Link hoặc ID file mẫu, C = Tiền tố tên file
 * Sheet "Nhân bản": A = Loại, B = Tên khách, C = Email khách (có thể bỏ trống),
 *                   D = Link file (tự điền), E = Trạng thái (tự điền)
 *
 * Mỗi lần bấm "Nhân bản" sẽ tạo file cho các dòng chưa có link. Dòng đã có link thì bỏ qua.
 */
var NB_MAX = 15; // số file tối đa mỗi lần chạy, tránh vượt giới hạn thời gian của Apps Script

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Bộ nhân bản')
    .addItem('Nhân bản cho các dòng chưa có file', 'nhanBan')
    .addItem('Chia sẻ lại cho email ở các dòng đã có file', 'chiaSeLai')
    .addItem('Thiết lập hai sheet (lần đầu)', 'thietLap')
    .addToUi();
}

function thietLap() {
  var ss = SpreadsheetApp.getActive();
  var m = ss.getSheetByName('Mẫu') || ss.insertSheet('Mẫu');
  if (m.getLastRow() < 1) m.getRange(1, 1, 1, 3).setValues([['Loại', 'Link hoặc ID file mẫu', 'Tiền tố tên file']]);
  var n = ss.getSheetByName('Nhân bản') || ss.insertSheet('Nhân bản');
  if (n.getLastRow() < 1) n.getRange(1, 1, 1, 5).setValues([['Loại', 'Tên khách', 'Email khách (tùy chọn)', 'Link file', 'Trạng thái']]);
  [m, n].forEach(function (s) { s.setFrozenRows(1); s.getRange(1, 1, 1, s.getLastColumn()).setFontWeight('bold').setBackground('#e6f4ea'); });
  n.getRange(2, 1, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(m.getRange('A2:A50'), true).setAllowInvalid(false).build());
  SpreadsheetApp.getUi().alert('Đã tạo sheet "Mẫu" và "Nhân bản". Điền link file mẫu vào sheet Mẫu, danh sách khách vào sheet Nhân bản.');
}

function idOf_(s) {
  s = String(s || '').trim();
  var m = s.match(/\/d\/([A-Za-z0-9_-]{20,})/);
  if (m) return m[1];
  return /^[A-Za-z0-9_-]{20,}$/.test(s) ? s : '';
}

function mau_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('Mẫu');
  if (!sh) throw new Error('Chưa có sheet "Mẫu". Chọn menu Bộ nhân bản > Thiết lập hai sheet.');
  var o = {};
  sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 3).getValues().forEach(function (r) {
    var loai = String(r[0]).trim(), id = idOf_(r[1]);
    if (loai && id) o[loai] = { id: id, tienTo: String(r[2]).trim() || loai };
  });
  return o;
}

function nhanBan() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) { SpreadsheetApp.getUi().alert('Đang có lần nhân bản khác chạy, hãy thử lại sau ít phút.'); return; }
  try {
    var M = mau_(), sh = SpreadsheetApp.getActive().getSheetByName('Nhân bản');
    if (!sh) throw new Error('Chưa có sheet "Nhân bản".');
    var n = sh.getLastRow() - 1;
    if (n < 1) { SpreadsheetApp.getUi().alert('Chưa có khách nào trong sheet "Nhân bản".'); return; }
    var rows = sh.getRange(2, 1, n, 5).getValues(), done = 0, skipped = 0;
    for (var i = 0; i < rows.length && done < NB_MAX; i++) {
      var loai = String(rows[i][0]).trim(), ten = String(rows[i][1]).trim(), mail = String(rows[i][2]).trim(), link = String(rows[i][3]).trim();
      if (link || (!loai && !ten)) continue;
      var r = i + 2;
      if (!loai || !ten) { sh.getRange(r, 5).setValue('Thiếu loại hoặc tên khách'); skipped++; continue; }
      var m = M[loai];
      if (!m) { sh.getRange(r, 5).setValue('Không có file mẫu cho loại "' + loai + '"'); skipped++; continue; }
      try {
        var f = DriveApp.getFileById(m.id).makeCopy(m.tienTo + ' - ' + ten);
        var nid = f.getId();
        SpreadsheetApp.flush();
        var cs = SpreadsheetApp.openById(nid);
        var dem = cs.createTextFinder(m.id).matchFormulaText(true).matchCase(true).replaceAllWith(nid);
        var st = 'Đã tạo, thay ' + dem + ' link PDF';
        if (mail) {
          try { f.addEditor(mail); st += ', đã chia sẻ cho ' + mail; } catch (e) { st += ', chưa chia sẻ được (' + e.message + ')'; }
        }
        sh.getRange(r, 4, 1, 2).setValues([[f.getUrl(), st + ' - ' + Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm')]]);
        done++;
      } catch (e) {
        sh.getRange(r, 5).setValue('Lỗi: ' + e.message); skipped++;
      }
    }
    SpreadsheetApp.getUi().alert('Đã tạo ' + done + ' file' + (skipped ? ', ' + skipped + ' dòng lỗi (xem cột Trạng thái)' : '') + '.' + (done >= NB_MAX ? ' Còn dòng chưa làm, hãy bấm nhân bản lần nữa.' : ''));
  } finally { lock.releaseLock(); }
}

function chiaSeLai() {
  var sh = SpreadsheetApp.getActive().getSheetByName('Nhân bản'), n = sh.getLastRow() - 1, ok = 0;
  if (n < 1) return;
  sh.getRange(2, 1, n, 5).getValues().forEach(function (r, i) {
    var mail = String(r[2]).trim(), id = idOf_(r[3]);
    if (!mail || !id) return;
    try { DriveApp.getFileById(id).addEditor(mail); sh.getRange(i + 2, 5).setValue('Đã chia sẻ cho ' + mail); ok++; } catch (e) { sh.getRange(i + 2, 5).setValue('Chưa chia sẻ được: ' + e.message); }
  });
  SpreadsheetApp.getUi().alert('Đã chia sẻ ' + ok + ' file.');
}

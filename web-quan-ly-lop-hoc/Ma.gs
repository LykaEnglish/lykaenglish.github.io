/**
 * WEB ĐIỂM DANH - NHẬN XÉT BUỔI HỌC, Tiếng Anh cô Tú Lyka.
 * GV, TA tick trên web. Mỗi thông tin chỉ lưu 1 nơi (cô chốt 29/12/2026):
 *   điểm danh, BTVN, nhận xét từng HS: sheet SỔ BUỔI HỌC của file lớp (web tự tạo, tự ghi);
 *   nội dung dạy, BTVN giao: sheet BÁO CÁO; cột HS nghỉ và KHÔNG HOÀN THÀNH BT ở đó là công thức lấy từ SỔ BUỔI HỌC;
 *   điểm: BẢNG ĐIỂM; kết quả bài web: Thống kê BTVN. Tin báo cáo gửi nhóm Zalo: web tự soạn, không lưu lại.
 * 1 link chung cho cả trung tâm. Mỗi người 1 mã, chỉ mở được lớp mình; Quản lý mở cả 8 lớp và tạo mã ở mục Người dùng.
 * Chạy caiDat() một lần để tạo mã Quản lý đầu tiên và file giữ nội dung cũ.
 */
// ct: chương trình theo thứ (0 = Chủ nhật); k = cách giao BTVN: 'web' (bài web, có thể kèm phiếu), 'sach' (theo trang sách), 'phonics'.
// gio: giờ vào học của lớp có bài web, để chốt kết quả BTVN.
var GS = function (n, gio) { return { ten: 'Global Success ' + n, k: 'web', gio: gio }; }, KB = function (n, gio) { return { ten: "Kid's Box " + n, k: 'sach', gio: gio }; }, GFK = { ten: 'Grammar for Kids 2', k: 'web', gio: '19:40' }, JP = { ten: 'Jolly Phonics', k: 'phonics' };
var LOP = [
  { ma: 'S1K', cs: 'Lạc Trung', web: 'S1K', khoi: 'G5', ct: { 4: GS(5, '19:30'), 6: GS(5, '15:00') } },
  { ma: 'S1F', cs: 'Lạc Trung', web: 'S1F', khoi: 'G6', ct: { 2: GS(6, '18:00'), 6: GS(6, '18:00') } },
  { ma: 'S1D', cs: 'Lạc Trung', web: 'S1D', khoi: 'G7', ct: { 4: GS(7, '18:00'), 6: GS(7, '19:30') } },
  { ma: 'S2C', cs: 'Lạc Trung', khoi: 'G9', ct: { 3: GS(9), 0: GS(9) } },
  { ma: 'S1H', cs: 'Dương Văn Bé', web: 'S1H', khoi: 'G4', ct: { 2: GS(4, '18:00'), 4: GS(4, '18:00') } },
  { ma: 'Movers G3', cs: 'Dương Văn Bé', web: 'MOVERS G3', khoi: 'G3', ct: { 4: GFK, 0: KB(3, '18:00') } },
  { ma: 'Starters G23', cs: 'Dương Văn Bé', web: 'G23', khoi: 'G3', ct: { 1: KB(2, '19:30'), 5: KB(2, '18:00') } },
  { ma: 'Phonics G1', cs: 'Dương Văn Bé', ct: { 3: JP, 0: JP } }
];
// Trợ giảng được ghi các mục này; buổi có GV cover thì ghi thêm nhận xét học tập (ht) như Quy định trợ giảng.
// btw, buW: kết quả bài web và bài cũ máy đã điền lần gần nhất, để biết chỗ nào người dùng tự sửa.
var TA_CHUNG = ['bai', 'buCu', 'buW', 'khongBT', 'daKT', 'daDD'], TA_HS = ['dd', 'phut', 'ld', 'lyDo', 'bt', 'btw', 'thieu', 'bs', 'gc', 'yt', 'quen'];
// Tên GV, TA và ID các file để ở Google Sheet Profile GV, không ghi trong mã. ID của sheet này do dung.py điền khi dựng.
// Sheet "GV, TA": Tên, Vai trò, Lớp. "FILE LỚP": Lớp, Cơ sở, Link. "FILE CHUNG": Tên, File, Link (WEB: thống kê BTVN; LICH_GV, LICH_TA: lịch dạy, chỉ đọc; TAI_LIEU: danh mục tài liệu từng buổi).
var FILE_PROFILE = '';
var HO_SO = null;
function docHoSo() {
  var f = SpreadsheetApp.openById(FILE_PROFILE), doc = function (ten) { var s = f.getSheetByName(ten), n = s ? s.getLastRow() : 0, ra = {}; if (n > 1) s.getRange(2, 1, n - 1, 3).getValues().forEach(function (x) { var m = /[-\w]{25,}/.exec(String(x[2])); if (m) ra[String(x[0]).trim()] = m[0]; }); return ra; };
  var h = { lop: doc('FILE LỚP'), chung: doc('FILE CHUNG') };
  LOP.forEach(function (l) { if (!h.lop[l.ma]) throw new Error('Profile GV thiếu link file lớp ' + l.ma); });
  ['WEB', 'LICH_GV', 'LICH_TA', 'TAI_LIEU'].forEach(function (t) { if (!h.chung[t]) throw new Error('Profile GV thiếu link ' + t); });
  return h;
}
// Đọc 1 lần mỗi giờ. Sheet hỏng hoặc thiếu link thì dùng bản đọc được gần nhất, để GV vẫn vào được lớp.
function hoSo() {
  if (HO_SO) return HO_SO;
  var b = CacheService.getScriptCache(), p = PropertiesService.getScriptProperties(), c = b.get('PROFILE'); if (c) return HO_SO = JSON.parse(c);
  try { HO_SO = docHoSo(); c = JSON.stringify(HO_SO); if (!BAN_THU && p.getProperty('PROFILE') !== c) p.setProperty('PROFILE', c); }
  catch (e) { c = p.getProperty('PROFILE'); if (!c) throw e; console.error(e); HO_SO = JSON.parse(c); }
  b.put('PROFILE', c, 3600); return HO_SO;
}
function tep(ten) { return hoSo().chung[ten]; }
LOP.forEach(function (l) { Object.defineProperty(l, 'id', { get: function () { return hoSo().lop[l.ma]; } }); });
var VAI = { gv: 'Giáo viên', ta: 'Trợ giảng', ad: 'Admin' };
function nhanSu() {
  var s = SpreadsheetApp.openById(FILE_PROFILE).getSheetByName('GV, TA'), n = s ? s.getLastRow() : 0;
  return n < 2 ? [] : s.getRange(2, 1, n - 1, 3).getValues().map(function (x) { return [String(x[0]).trim(), Object.keys(VAI).filter(function (v) { return VAI[v] === x[1]; })[0] || '', String(x[2]).split(',').map(function (m) { return m.trim(); }).filter(Boolean)]; }).filter(function (x) { return x[0] && x[1]; });
}
// Thêm, sửa, xóa người ở mục Người dùng thì sheet "GV, TA" tự đổi theo (không ghi mã truy cập). Cột D, E là email, SĐT; web để trống thì giữ chữ đang có. Người đã xóa: vai trò thành "Đã nghỉ". Các cột từ F trở đi giữ nguyên.
function ghiNhanSu(cu, moi) {
  try {
    var s = SpreadsheetApp.openById(FILE_PROFILE).getSheetByName('GV, TA'), n = s.getLastRow(), v = n < 2 ? [] : s.getRange(2, 1, n - 1, 5).getValues().map(function (x) { return x.map(function (y) { return String(y).trim(); }); }), ten = v.map(function (x) { return x[0]; }), dong = function (t) { var i = ten.indexOf(t); return i < 0 ? 0 : i + 2; };
    if (String(s.getRange(1, 4).getValues()[0][0]) !== 'Email') s.getRange(1, 4, 1, 2).setValues([['Email', 'SĐT']]);
    moi.forEach(function (x) {
      if (!VAI[x.vt]) return; var c = cu.filter(function (y) { return y.id === x.id; })[0], r = (c && dong(c.ten)) || dong(x.ten), g = r ? v[r - 2] : [], o = [x.ten, VAI[x.vt], x.lop.join(', '), x.email || g[3] || '', x.sdt || g[4] || ''], ghi = o.slice(0, 4).concat(o[4] && "'" + o[4]);
      if (!r) s.appendRow(ghi); else if (g.join('|') !== o.join('|')) s.getRange(r, 1, 1, 5).setValues([ghi]);
    });
    cu.forEach(function (y) { var r = dong(y.ten); if (r && !moi.some(function (x) { return x.id === y.id; })) s.getRange(r, 2).setValue('Đã nghỉ'); });
  } catch (e) { console.error(e); }
}
var BAN_THU = false; // true: bản thử của cô, hiện đúng dữ liệu đang có của web thật nhưng KHÔNG lưu bất cứ gì (cô dặn 29/12 18h07)
var CO_TK = true; // mục BTVN web ở trang chủ. Cô dặn 29/12 19h37: thay đổi cập nhật song song bản thử và bản thật
var CO_NOTE = true; // ô lưu ý NOTED / DONE / NOT DONE
var VAO_THANG = false; // true: vào thẳng bằng quyền Quản lý, CHỈ dùng cho link Only myself; link mở cho GV, TA phải là false
var LINK_NGAN = 'https://lykaenglish.github.io/lop';
var DO = '#DB342E', XANH = '#15A85F', DEN = '#000000';
var THU = ['Chủ nhật', 'Thứ hai', 'Thứ ba', 'Thứ tư', 'Thứ năm', 'Thứ sáu', 'Thứ bảy'];

/* ===== Cài đặt, link ===== */
function caiDat() {
  var p = PropertiesService.getScriptProperties(), n = docNguoi();
  if (!n.some(function (x) { return x.vt === 'ql'; })) { n.push({ id: 'n' + Date.now(), ten: 'Ms. Tú', vt: 'ql', lop: [], ma: taoMa() }); nhanSu().forEach(function (x, i) { n.push({ id: 'n' + (Date.now() + i + 1), ten: x[0], vt: x[1], lop: x[2], ma: taoMa() }); }); ghiNguoi(n); }
  if (!p.getProperty('NHAT_KY')) {
    var f = SpreadsheetApp.create('NHẬT KÝ ĐIỂM DANH - NHẬN XÉT'), s = f.getSheets()[0].setName('NỘI DUNG CŨ');
    s.appendRow(['Lúc', 'Lớp', 'Ngày', 'Ô', 'Nội dung trước khi web ghi', 'Người ghi']); s.setFrozenRows(1);
    p.setProperty('NHAT_KY', f.getId());
  }
  Logger.log(ScriptApp.getService().getUrl() + '?k=' + n.filter(function (x) { return x.vt === 'ql'; })[0].ma);
}
// Bản thử nằm cùng dự án mã, chỉ đọc: mọi hàm ghi đều dừng ở chiXem(). Bộ nhớ tạm để riêng vì bản thử có phần web thật chưa có.
function ngan(x) { return x + (BAN_THU ? '_THU' : ''); }
function chanAdmin(k) { if (canMa(k).vt === 'ad') throw new Error('Admin chỉ xem, không sửa được trên web.'); }
function chiXem() { if (BAN_THU) throw new Error('Bản thử không lưu, nên thao tác này chưa ghi vào đâu.'); }
function nhatKy() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('NHAT_KY'); if (id) return SpreadsheetApp.openById(id);
  throw new Error('Chưa cài đặt file nhật ký, cần Claude cài lại.');
}
function docNguoi() { var p = PropertiesService.getScriptProperties(); return JSON.parse(p.getProperty('NGUOI') || '[]'); }
function ghiNguoi(n) { var cu = docNguoi(); PropertiesService.getScriptProperties().setProperty('NGUOI', JSON.stringify(n)); ghiNhanSu(cu, n); }
function idMoi(n) { var i = Date.now(); while (n.some(function (x) { return x.id === 'n' + i; })) i++; return 'n' + i; }
function taoMa() { var c = 'abcdefghjkmnpqrstuvwxyz23456789', h = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''), m = ''; for (var i = 0; i < 8; i++) m += c.charAt(parseInt(h.substr(i * 4 + (i > 2 ? 4 : 0), 4), 16) % c.length); return m; }
function nguoiCuaMa(k) {
  var n = docNguoi(), m = String(k || '').trim().toLowerCase();
  if (!m) return VAO_THANG ? n.filter(function (x) { return x.vt === 'ql'; })[0] : null;
  var u = n.filter(function (x) { return x.ma === m; })[0];
  if (!u) Utilities.sleep(1000);
  return u || null;
}
function canMa(k) { var u = nguoiCuaMa(k); if (!u) throw new Error('Mã chưa đúng hoặc đã đổi. Liên hệ Ms. Tú để lấy mã mới.'); return u; }
// Dạy cover: [{ ng: id người, lop, iso, vt }]. Chỉ có hiệu lực đúng ngày iso, chỉ mở đúng buổi đó.
function docCover() { return JSON.parse(PropertiesService.getScriptProperties().getProperty('COVER') || '[]'); }
function coverNay(u) { var hn = homNay(); return docCover().filter(function (c) { return c.ng === u.id && c.iso === hn; }); }
function lopCuaNguoi(u) { return LOP.filter(function (l) { return u.vt === 'ql' || u.vt === 'ad' || u.lop.indexOf(l.ma) >= 0; }); }
// Quyền của người có mã k ở lớp ma, buổi iso: { l, u, vt, cover: iso hoặc '' }. iso trống thì người dạy cover được đưa về buổi hôm nay.
function quyen(k, ma, iso) {
  var u = canMa(k), l = LOP.filter(function (x) { return x.ma === ma; })[0], cv = coverNay(u).filter(function (c) { return c.lop === ma; }), co = !!l && lopCuaNguoi(u).indexOf(l) >= 0;
  if (co && (u.vt !== 'ta' || !cv.some(function (c) { return c.vt === 'gv' && c.iso === iso; }))) return { l: l, u: u, vt: u.vt, cover: '' };
  if (co) return { l: l, u: u, vt: 'gv', cover: '' };
  if (l && cv.length && (!iso || iso === cv[0].iso)) return { l: l, u: u, vt: cv.some(function (c) { return c.vt === 'gv'; }) ? 'gv' : 'ta', cover: cv[0].iso };
  throw new Error(l && docCover().some(function (c) { return c.ng === u.id && c.lop === ma; }) ? 'Người dạy cover chỉ mở được đúng buổi cover, trong ngày hôm đó.' : 'Mã này không mở được lớp này. Liên hệ Ms. Tú để được cấp quyền.');
}
function layLop(k, ma) { var q = quyen(k, ma, ''); if (q.cover) throw new Error('Người dạy cover chỉ mở được buổi hôm nay.'); return q.l; }
function coGVCover(ma, iso) { return docCover().some(function (c) { return c.lop === ma && c.iso === iso && c.vt === 'gv'; }); }
// Các mục được ghi; null là ghi được hết.
// Admin (ad): xem cả 8 lớp, không ghi được mục nào (cô dặn 29/12 23h19).
function mucGhi(q, iso) { return q.vt === 'ad' ? { chung: [], hs: [] } : q.vt === 'ta' ? { chung: TA_CHUNG, hs: TA_HS.concat(coGVCover(q.l.ma, iso) ? ['ht', 'tu', 'kh'] : []) } : null; }
function locGhi(d, m) {
  if (!m) return d;
  var r = { hs: {} }; m.chung.forEach(function (x) { if (d[x] !== undefined) r[x] = d[x]; });
  Object.keys(d.hs || {}).forEach(function (n) { var o = {}; m.hs.forEach(function (x) { if (d.hs[n][x] !== undefined) o[x] = d.hs[n][x]; }); if (Object.keys(o).length) r.hs[n] = o; });
  return r;
}
function doGet(e) {
  var t = HtmlService.createTemplateFromFile('Trang');
  t.khoa = JSON.stringify(String((e && e.parameter && e.parameter.k) || '')).replace(/</g, '\\u003c');
  t.chung = CHUNG.map(String).join('\n');
  return t.evaluate().setTitle('Quản lý học sinh - Tiếng Anh cô Tú Lyka').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function moDau(k) {
  var u = nguoiCuaMa(k);
  if (!u) return { sai: !!String(k || '').trim() };
  return { ten: u.ten, vt: u.vt, homNay: homNay(), lop: dsLop(u), thu: BAN_THU, tk: CO_TK };
}

function chuongTrinh(l) { var r = []; Object.keys(l.ct || {}).forEach(function (t) { if (r.indexOf(l.ct[t].ten) < 0) r.push(l.ct[t].ten); }); return r.concat(l.them || []).join(', '); }
function dsLop(u) {
  var cua = lopCuaNguoi(u), cv = coverNay(u).filter(function (c, i, a) { return !cua.some(function (l) { return l.ma === c.lop; }) && a.map(function (y) { return y.lop; }).indexOf(c.lop) === i; });
  return cv.map(function (c) { var l = LOP.filter(function (x) { return x.ma === c.lop; })[0]; return { ma: l.ma, cs: 'Dạy cover hôm nay', ct: chuongTrinh(l), cover: c.iso }; }).concat(cua.map(function (l) { return { ma: l.ma, cs: l.cs, ct: chuongTrinh(l), web: !!l.web }; }));
}

/* ===== Người dùng (chỉ Quản lý) ===== */
function quanLy(k) { var u = canMa(k); if (u.vt !== 'ql') throw new Error('Mục này chỉ dành cho Quản lý.'); return u; }
// Admin xem được tên, lớp, email, SĐT; không nhận mã truy cập của ai.
function dsNguoi(k) { var a = canMa(k); if (a.vt === 'ad') return { toi: a.id, nguoi: docNguoi().map(function (x) { return { id: x.id, ten: x.ten, vt: x.vt, lop: x.lop, email: x.email || '', sdt: x.sdt || '' }; }), homNay: homNay(), cover: [] }; var u = quanLy(k); return { toi: u.id, link: LINK_NGAN, nguoi: docNguoi(), homNay: homNay(), cover: docCover().filter(function (c) { return c.iso >= homNay(); }).sort(function (a, b) { return a.iso < b.iso ? -1 : 1; }) }; }
function timNguoi(ten) {
  var g = function (x) { return boDau(tenGon(x)).replace(/^(ms|mr|mrs|co|thay|chi|anh|em|ta|gv)\.?\s+(?=\S)/, ''); }, t = g(ten), n = docNguoi(), dung = n.filter(function (x) { return boDau(tenGon(x.ten)) === boDau(tenGon(ten)) || g(x.ten) === t; });
  return dung.length ? dung : n.filter(function (x) { return cungTen(g(x.ten), t); });
}
// Giao cover: chỉ cần tên, lớp, ngày. Người chưa có trong danh sách thì tạo luôn mã, không có lớp cố định.
function giaoCover(k, o) { chiXem();
  quanLy(k);
  var ten = String(o.ten || '').trim().slice(0, 60), l = LOP.filter(function (x) { return x.ma === o.lop; })[0], iso = String(o.iso || ''), vt = o.vt === 'ta' ? 'ta' : 'gv';
  if (!ten || !l || !/^\d{4}-\d\d-\d\d$/.test(iso)) throw new Error('Cần ghi tên người dạy cover, chọn lớp và ngày.');
  if (iso < homNay()) throw new Error('Ngày này đã qua rồi.');
  var tim = timNguoi(ten); if (tim.length > 1) throw new Error('Có ' + tim.length + ' người trùng tên này: ' + tim.map(function (x) { return x.ten; }).join(', ') + '. Cần ghi rõ họ tên.');
  var ds = cacBuoi(SpreadsheetApp.openById(l.id));
  if (!ds.some(function (b) { return b.iso === iso; })) { var g = ds.filter(function (b) { return b.iso >= homNay(); }).slice(0, 3).map(function (b) { return THU[thuCua(b.iso)] + ' ' + b.iso.slice(8) + '/' + b.iso.slice(5, 7); }); throw new Error('Lớp ' + l.ma + ' không có buổi học ngày này. Buổi sắp tới: ' + g.join(', ') + '.'); }
  var khoa = LockService.getScriptLock(); if (!khoa.tryLock(15000)) throw new Error('Đang có người khác sửa, thử lại sau vài giây.');
  var bao = '';
  try {
    var n = docNguoi(), x = tim[0];
    if (!x) { x = { id: idMoi(n), ten: ten, vt: vt, lop: [], ma: taoMa() }; n.push(x); ghiNguoi(n); bao = x.ten + ' là người mới, web đã tạo mã. Bấm “Sao chép link và mã” để gửi.'; }
    else if (x.vt === 'ql') throw new Error(x.ten + ' là Quản lý, đã mở được mọi lớp.');
    else if (x.vt === 'ad') throw new Error(x.ten + ' là Admin, chỉ xem nên không nhận dạy cover được.');
    else if (x.lop.indexOf(l.ma) >= 0 && (x.vt === vt || vt === 'ta')) throw new Error(x.ten + ' đã có quyền ở lớp ' + l.ma + ' rồi.');
    else bao = x.ten + ' dùng mã đang có, không cần gửi mã mới.';
    var c = docCover().filter(function (y) { return y.iso >= homNay() && !(y.ng === x.id && y.lop === l.ma && y.iso === iso); });
    c.push({ ng: x.id, lop: l.ma, iso: iso, vt: vt }); PropertiesService.getScriptProperties().setProperty('COVER', JSON.stringify(c));
  } finally { khoa.releaseLock(); }
  var r = dsNguoi(k); r.bao = bao; return r;
}
function boCover(k, o) { chiXem();
  quanLy(k); var khoa = LockService.getScriptLock(); if (!khoa.tryLock(15000)) throw new Error('Đang có người khác sửa, thử lại sau vài giây.');
  try { PropertiesService.getScriptProperties().setProperty('COVER', JSON.stringify(docCover().filter(function (y) { return !(y.ng === o.ng && y.lop === o.lop && y.iso === o.iso); }))); } finally { khoa.releaseLock(); }
  return dsNguoi(k);
}
// viec: 'luu' (thêm hoặc sửa), 'doima', 'xoa'
function suaNguoi(k, viec, o) { chiXem();
  var u = quanLy(k), khoa = LockService.getScriptLock();
  if (!khoa.tryLock(15000)) throw new Error('Đang có người khác sửa, thử lại sau vài giây.');
  try {
    var n = docNguoi(), x = n.filter(function (y) { return y.id === o.id; })[0];
    if (viec === 'luu') {
      var ten = String(o.ten || '').trim().slice(0, 60), vt = { ql: 'ql', ad: 'ad', gv: 'gv', ta: 'ta' }[o.vt], lop = LOP.map(function (l) { return l.ma; }).filter(function (m) { return (o.lop || []).indexOf(m) >= 0; });
      if (!ten || !vt) throw new Error('Cần ghi tên và chọn vai trò.');
      if (x && x.id === u.id && vt !== 'ql') throw new Error('Không tự bỏ quyền Quản lý của mình được.');
      if (!x) { x = { id: idMoi(n), ma: taoMa() }; n.push(x); }
      // Email, SĐT: chỉ trả về qua dsNguoi(), hàm này đã chặn mọi mã không phải Quản lý.
      var em = String(o.email || '').trim().slice(0, 80), dt = String(o.sdt || '').replace(/[\s.\-]/g, '').replace(/^\+84/, '0');
      if (em && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(em)) throw new Error('Email chưa đúng, cần kiểm tra lại.');
      if (dt && !/^0\d{9}$/.test(dt)) throw new Error('SĐT cần đủ 10 số, bắt đầu bằng số 0.');
      x.email = em; x.sdt = dt;
      x.ten = ten; x.vt = vt; x.lop = vt === 'ql' || vt === 'ad' ? [] : lop;
    } else {
      if (!x) throw new Error('Không thấy người này nữa, cần tải lại trang.');
      if (viec === 'doima') x.ma = taoMa();
      if (viec === 'xoa') { if (x.id === u.id) throw new Error('Không tự xóa mã của mình được.'); n = n.filter(function (y) { return y !== x; }); PropertiesService.getScriptProperties().setProperty('COVER', JSON.stringify(docCover().filter(function (c) { return c.ng !== x.id; }))); }
    }
    ghiNguoi(n);
  } finally { khoa.releaseLock(); }
  return dsNguoi(k);
}

/* ===== Điểm danh GV, TA: giờ quy định GV trước giờ học 20 phút, TA trước 30 phút, tính lỗi GV từ mốc 20 phút, TA từ mốc 25 phút (20h42); báo khẩn cho cô chỉ khi còn 15 phút (GV), 25 phút (TA) mà chưa có mặt (cô dặn 29/12 20h38) ===== */
var TRUOC = { gv: 20, ta: 30 }, LOI = { gv: 20, ta: 25 }, KHAN = { gv: 15, ta: 25 }, TU_MOC = '2026-12-30', MOC_CU = { gv: 15, ta: 30 }, TEN_DDNS = 'ĐIỂM DANH GV, TA';
function gioNay() { return Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'HH:mm'); }
function phutCua(g) { var p = String(g).split(':'); return p[0] * 60 + +p[1]; }
function gioCua(p) { return ('0' + Math.floor(p / 60)).slice(-2) + ':' + ('0' + p % 60).slice(-2); }
// Lịch tháng của GV (sheet THÁNG 12) và TA (sheet LƯƠNG TRỢ GIẢNG T12) cùng khung: TUẦN n (ngày đầu-ngày cuối), cột C là ca, D đến J là thứ 2 đến Chủ nhật. Chỉ đọc 10 cột đầu, không đọc phần lương.
function docLich(vt, iso) {
  var th = +iso.slice(5, 7), ng = +iso.slice(8), re = vt === 'gv' ? new RegExp('^\\s*THÁNG ' + th + '\\s*$', 'i') : new RegExp('TRỢ GIẢNG T' + th + '\\s*$', 'i');
  var s = SpreadsheetApp.openById(tep(vt === 'ta' ? 'LICH_TA' : 'LICH_GV')).getSheets().filter(function (x) { return !x.isSheetHidden() && re.test(x.getName()); })[0]; if (!s) return null;
  var v = s.getRange(1, 1, Math.min(130, s.getMaxRows()), 10).getDisplayValues(), cot = (thuCua(iso) || 7) + 2, trong = false, cs = '', ra = null;
  v.forEach(function (x) {
    var a = String(x[0]).trim(), t = a.match(/^TUẦN\s*\d+(.*)$/i);
    if (t) { var m = t[1].match(/(\d+)(?:\/\d+)?\s*-\s*(\d+)/) || t[1].match(/()(\d+)/), d = m && +(m[1] || m[2]), c = m && +m[2]; trong = !!m && (d <= c ? ng >= d && ng <= c : ng >= d || ng <= c); cs = ''; if (trong) ra = ra || []; return; }
    if (!trong) return; if (a) cs = boDau(a);
    var g = String(x[2]).match(/(\d{1,2})\.\d\d/), ten = String(x[cot]).split(/[\/,+&\n]/).map(function (y) { return y.trim(); }).filter(function (y) { return /[a-z]/.test(boDau(y)) && !/^(off|nghi)/.test(boDau(y)); });
    if (g && ten.length) ra.push({ cs: cs, h: +g[1] + 12, ten: ten });
  });
  return ra;
}
// Các ca hôm nay theo lịch, có tính cover: [{ ma, cs, gio, ng: [{ id, ten, vt, han, noi }] }]. noi: dạy nối từ ca trước nên không đến sớm được, không tính muộn.
// Mốc giờ mới tính từ buổi 30/12; ngày 29/12 giữ mốc cũ (cô dặn 29/12 21h01).
function moc(m) { return homNay() < TU_MOC ? MOC_CU : m; }
function caHomNay() {
  var iso = homNay(), c = CacheService.getScriptCache(), cu = c.get('ca|' + iso), lich = cu ? JSON.parse(cu) : null;
  if (!lich) { lich = { gv: docLich('gv', iso), ta: docLich('ta', iso) }; if (lich.gv && lich.ta) c.put('ca|' + iso, JSON.stringify(lich), 600); }
  var n = docNguoi(), cv = docCover().filter(function (x) { return x.iso === iso; }), thu = thuCua(iso), ra = [];
  LOP.forEach(function (l) {
    var ct = l.ct[thu], gio = ct && (ct.gio || (GIO[l.ma] || {})[thu]); if (!gio) return;
    var ng = [];
    ['gv', 'ta'].forEach(function (vt) {
      var thay = cv.filter(function (x) { return x.lop === l.ma && x.vt === vt; }).map(function (x) { return n.filter(function (y) { return y.id === x.ng; })[0]; }).filter(Boolean), ds = thay;
      if (!thay.length) { var ten = []; (lich[vt] || []).forEach(function (x) { if (x.h === +gio.slice(0, 2) && x.cs === boDau(l.cs)) ten = ten.concat(x.ten); });
        ds = ten.map(function (t) { var g = function (y) { return boDau(tenGon(y.ten)).replace(/^(ms|mr|co|thay|ta|gv)\.?\s+(?=\S)/, '') === boDau(tenGon(t)); }; return n.filter(function (y) { return y.vt === 'ql' && g(y); })[0] || n.filter(function (y) { return y.vt === vt && g(y); })[0] || n.filter(g)[0] || { id: '', ten: t }; }); }
      ds.forEach(function (u) { if (u.vt !== 'ql') ng.push({ id: u.id, ten: u.ten, vt: vt, han: gioCua(phutCua(gio) - moc(TRUOC)[vt]), hl: gioCua(phutCua(gio) - moc(LOI)[vt]), hk: gioCua(phutCua(gio) - moc(KHAN)[vt]) }); });
    });
    if (ng.length) ra.push({ ma: l.ma, cs: l.cs, gio: gio, ng: ng });
  });
  ra.sort(function (a, b) { return a.gio < b.gio ? -1 : a.gio > b.gio ? 1 : 0; });
  ra.forEach(function (x, i) { x.ng.forEach(function (p) { p.noi = ra.slice(0, i).some(function (y) { return y.gio < x.gio && phutCua(y.gio) + 90 > phutCua(p.han) && y.ng.some(function (q) { return q.ten === p.ten; }); }); }); });
  return { ca: ra, thieu: ['gv', 'ta'].filter(function (vt) { return !lich[vt]; }) };
}
// Nơi lưu duy nhất: sheet ĐIỂM DANH GV, TA trong file NHẬT KÝ. Mỗi người mỗi ca 1 dòng.
var COT_NS = ['Ngày', 'Giờ vào học', 'Lớp', 'Tên', 'Vai trò', 'Cần có mặt', 'Giờ đến', 'Kết quả', 'Người ghi', 'Cô duyệt đến lúc'];
function soNS(tao) { var f = nhatKy(), s = f.getSheetByName(TEN_DDNS); if (!s && tao) { s = f.insertSheet(TEN_DDNS, f.getSheets().length); s.appendRow(COT_NS); s.setFrozenRows(1); } if (s && tao && !s.getRange(1, 10).getDisplayValue()) s.getRange(1, 10).setValue(COT_NS[9]); return s; }
function dongNS(s) { var n = s ? s.getLastRow() : 1; return n < 2 ? [] : s.getRange(2, 1, n - 1, 10).getDisplayValues(); }
// Cô Tú đã duyệt cho đến muộn (cô dặn 29/12): đến trước giờ đã duyệt thì không tính lỗi, đến sau thì tính muộn từ giờ đã duyệt.
// Duyệt mà chưa hẹn giờ thì ghi KO_HEN: đến lúc nào cũng không tính lỗi.
var KO_HEN = 'không hẹn giờ';
function treNS(p, den, duyet) { return p.noi || duyet === KO_HEN ? 0 : Math.max(0, phutCua(den) - Math.max(phutCua(p.hl), duyet ? phutCua(duyet) : 0)); }
// Phải báo khẩn cho cô không: quá mốc báo khẩn (hoặc giờ cô đã duyệt).
function khanNS(p, den, duyet) { return treNS(p, den, duyet) > 0 && phutCua(den) > phutCua(p.hk); }
function kqNS(p, den, duyet) {
  if (p.noi) return 'Dạy nối ca trước, không tính muộn';
  if (!den) return 'Đã duyệt đến muộn, chưa đến';
  var t = treNS(p, den, duyet), that = phutCua(den) - phutCua(p.han);
  return t ? 'Muộn ' + t + ' phút' + (duyet ? ' so với giờ đã duyệt' : '') : that > 0 ? (phutCua(den) <= phutCua(p.hl) ? 'Đến sau giờ quy định ' + that + ' phút, không tính lỗi' : 'Đến muộn đã duyệt, không tính lỗi') : 'Đúng giờ';
}
function ngayVN(iso) { return iso.split('-').reverse().join('/'); }
function ganDen(ca) {
  var d = dongNS(soNS()).filter(function (x) { return x[0] === ngayVN(homNay()); }), now = gioNay();
  ca.forEach(function (c) { c.ng.forEach(function (p) {
    var x = d.filter(function (y) { return y[2] === c.ma && y[3] === p.ten && y[4] === VT_NS[p.vt]; })[0]; p.den = x ? x[6] : ''; p.ghi = x && x[6] && x[8] !== p.ten ? x[8] : ''; p.duyet = x ? x[9] : '';
    p.tre = treNS(p, p.den || now, p.duyet); p.khan = khanNS(p, p.den || now, p.duyet); p.mo = phutCua(now) >= phutCua(c.gio) - 90 && phutCua(now) <= phutCua(c.gio) + 90;
  }); });
}
var VT_NS = { gv: 'Giáo viên', ta: 'Trợ giảng' };
// Hạn chốt điểm danh HS: 15 phút sau giờ vào học (cô dặn 29/12 21h13). c.chot: lớp đã bấm "Đã điểm danh cả lớp" chưa, c.qua: số phút quá hạn, -1 là chưa tới giờ học.
var HAN_DD = 15;
function hanDD(l, iso) { var t = thuCua(iso), g = ((l.ct || {})[t] || {}).gio || (GIO[l.ma] || {})[t]; return g ? gioCua(phutCua(g) + HAN_DD) : ''; }
function ganChot(ca) {
  var s = ca.length ? nhatKy().getSheetByName(TEN_TIN) : null, n = s ? s.getLastRow() : 1, v = n < 2 ? [] : s.getRange(2, 1, n - 1, 6).getValues(), now = phutCua(gioNay());
  ca.forEach(function (c) { var g = phutCua(c.gio); c.hanDD = gioCua(g + HAN_DD); c.chot = v.some(function (x) { return x[1] === c.ma && x[2] === 'ngày ' + homNay() && laTinDD(x); }); c.qua = c.chot ? 0 : now < g ? -1 : Math.max(0, now - g - HAN_DD); if (!BAN_THU && c.qua > 0 && now <= g + 90) luuTinCham(c); });
}
// Quá hạn mà lớp chưa chốt: lưu 1 tin gửi cô mỗi lớp mỗi ngày; lớp chốt trước khi tin được gửi thì bỏ tin (luuTinDD).
var LOAI_CHAM = 'Chưa chốt điểm danh';
function laTinDD(x) { return x[5] !== LOAI_MUON && x[5] !== LOAI_CHAM; }
function luuTinCham(c) {
  var b = CacheService.getScriptCache(), o = 'cham|' + homNay() + '|' + c.ma, k = LockService.getScriptLock(); if (b.get(o) || !k.tryLock(3000)) return;
  try {
    var s = soTin(), n = s.getLastRow(), ngay = 'ngày ' + homNay(), v = n < 2 ? [] : s.getRange(2, 1, n - 1, 6).getValues();
    if (!v.some(function (x) { return x[1] === c.ma && x[2] === ngay && x[5] !== LOAI_MUON; })) s.appendRow([new Date(), c.ma, ngay, '⚠️ Lớp ' + c.ma + ' (' + c.gio + ') chưa chốt điểm danh, đã quá hạn ' + c.hanDD + '. GV, TA: ' + c.ng.map(function (p) { return p.ten; }).join(', ') + '.', 'Chờ gửi', LOAI_CHAM, '']);
    b.put(o, '1', 14400);
  } catch (e) { console.error(e); } finally { k.releaseLock(); }
}
// Quản lý thấy mọi người, GV và TA chỉ thấy dòng của mình.
function nhanSuNay(k) {
  var u = canMa(k), r = caHomNay(); ganDen(r.ca); quetMuon(r.ca); ganChot(r.ca);
  if (u.vt !== 'ql') { r.ca.forEach(function (c) { c.ng = c.ng.filter(function (p) { return p.id === u.id; }); }); r.ca = r.ca.filter(function (c) { return c.ng.length; }); }
  r.gio = gioNay(); return r;
}
// Tin báo cô GV, TA đến muộn (cô dặn 29/12 19h43): lưu chung sheet TIN ĐIỂM DANH, cột Loại = LOAI_MUON. Mỗi người mỗi ca tối đa 2 tin: quá giờ chưa bấm, và lúc đến.
var LOAI_MUON = 'GV/TA đến muộn', COT_TIN = ['Lúc chốt', 'Lớp', 'Ngày', 'Tin gửi Ms. Tú', 'Trạng thái', 'Loại', 'Người'];
function soTin() {
  var nk = nhatKy(), s = nk.getSheetByName(TEN_TIN); if (!s) { s = nk.insertSheet(TEN_TIN); s.appendRow(COT_TIN); s.setFrozenRows(1); }
  if (!s.getRange(1, 7).getDisplayValue()) s.getRange(1, 1, 1, 7).setValues([COT_TIN]); return s;
}
function luuTinMuon(c, p, vt) {
  var s = soTin(), n = s.getLastRow(), ngay = 'ngày ' + homNay(), ai = p.ten + '|' + c.gio + '|' + (p.den ? 'đến' : 'chưa đến');
  if (n > 1 && s.getRange(2, 1, n - 1, 7).getValues().some(function (x) { return x[1] === c.ma && x[2] === ngay && x[6] === ai; })) return;
  s.appendRow([new Date(), c.ma, ngay, '⚠️ ' + (vt === 'gv' ? 'GV ' : 'TA ') + p.ten + ' - lớp ' + c.ma + ' (' + c.gio + '): ' + (p.den ? 'đến lúc ' + p.den + ', muộn ' + p.tre + ' phút' : 'quá ' + p.tre + ' phút chưa điểm danh đến lớp') + '. Giờ quy định ' + p.han + (p.hl && p.hl !== p.han ? ', tính muộn từ ' + p.hl : '') + '.', 'Chờ gửi', LOAI_MUON, ai]);
}
// Cô đã duyệt đến muộn: tin chưa gửi thì thôi không gửi nữa.
function boTinMuon(ma, ten) {
  var s = nhatKy().getSheetByName(TEN_TIN), n = s ? s.getLastRow() : 1; if (n < 2) return;
  s.getRange(2, 1, n - 1, 7).getValues().forEach(function (x, i) { if (x[1] === ma && x[2] === 'ngày ' + homNay() && x[5] === LOAI_MUON && String(x[6]).indexOf(ten + '|') === 0 && /^chờ gửi/i.test(x[4])) s.getRange(i + 2, 5).setValue('Không gửi, cô đã duyệt'); });
}
// Có người mở web lúc đã quá giờ mà GV, TA chưa bấm đến lớp thì lưu tin.
function quetMuon(ca) {
  if (BAN_THU) return; var b = CacheService.getScriptCache(), now = phutCua(gioNay());
  ca.forEach(function (c) { c.ng.forEach(function (p) {
    var o = 'muon|' + homNay() + '|' + c.ma + '|' + c.gio + '|' + p.ten; if (p.den || p.duyet || !p.khan || now > phutCua(c.gio) + 90 || b.get(o)) return;
    var k = LockService.getScriptLock(); if (!k.tryLock(3000)) return;
    try { luuTinMuon(c, p, p.vt); b.put(o, '1', 14400); } catch (e) { console.error(e); } finally { k.releaseLock(); }
  }); });
}
// gio trống: GV, TA tự bấm, lấy giờ máy chủ. Có gio (hoặc 'xoa'): Quản lý ghi, sửa thay cho người khác. 'duyet 18:10', 'duyet xoa': Quản lý ghi giờ cô Tú duyệt cho đến muộn.
function baoDen(k, ma, vt, ten, gio) { chiXem(); chanAdmin(k);
  var u = gio ? quanLy(k) : canMa(k), khoa = LockService.getScriptLock(); if (!khoa.tryLock(15000)) throw new Error('Đang có người khác lưu, bấm lại sau vài giây.');
  try {
    var dv = /^duyet /.test(gio || '') ? String(gio).slice(6) : '';
    var r = caHomNay(), c = r.ca.filter(function (x) { return x.ma === ma; })[0], p = c && c.ng.filter(function (x) { return x.vt === vt && (gio ? x.ten === ten : x.id && x.id === u.id); })[0];
    if (!p) throw new Error('Lịch hôm nay không có ' + (gio ? ten : u.ten) + ' ở lớp ' + ma + '. ' + (gio ? 'Cần xem lại file lịch.' : 'Liên hệ Ms. Tú để sửa lịch.'));
    if (gio && dv !== KO_HEN && (dv || gio) !== 'xoa' && !/^([01]\d|2[0-3]):[0-5]\d$/.test(dv || gio)) throw new Error('Giờ cần ghi dạng 17:45.');
    if (dv && dv !== 'xoa' && dv !== KO_HEN && phutCua(dv) <= phutCua(p.han)) throw new Error('Giờ duyệt phải sau ' + p.han + ' (giờ cần có mặt).');
    var now = gioNay(), s = soNS(true), ng = ngayVN(homNay()), ds = dongNS(s), i = ds.map(function (y) { return y[0] === ng && y[2] === ma && y[3] === p.ten && y[4] === VT_NS[vt]; }).indexOf(true);
    if (!gio && phutCua(now) < phutCua(c.gio) - 90) throw new Error('Nút mở từ ' + gioCua(phutCua(c.gio) - 90) + '. Đến lớp rồi mới bấm.');
    if (!gio && phutCua(now) > phutCua(c.gio) + 90) throw new Error('Ca học đã xong. Liên hệ Ms. Tú để ghi giờ đến.');
    var cu = i >= 0 ? ds[i] : [], den = cu[6] || '', duyet = cu[9] || '', ghi = cu[8] || '';
    if (dv) duyet = dv === 'xoa' ? '' : dv;
    else if (gio === 'xoa') den = ghi = '';
    else if (gio || !den) { den = gio || now; ghi = u.ten; }
    if (!den && !duyet) { if (i >= 0) s.deleteRow(i + 2); }
    else s.getRange(i >= 0 ? i + 2 : Math.max(1, s.getLastRow()) + 1, 1, 1, 10).setNumberFormat('@').setValues([[ng, c.gio, ma, p.ten, VT_NS[vt], p.han, den, kqNS(p, den, duyet), ghi, duyet]]);
    if (dv && dv !== 'xoa') boTinMuon(ma, p.ten);
    if (!gio && khanNS(p, den, duyet)) try { luuTinMuon(c, { ten: p.ten, den: den, tre: treNS(p, den, duyet), han: p.han, hl: p.hl }, vt); } catch (e) { console.error(e); }
    SpreadsheetApp.flush();
  } finally { khoa.releaseLock(); }
  return nhanSuNay(k);
}

/* ===== Tài liệu buổi dạy: file DANH MỤC TÀI LIỆU BUỔI DẠY, mỗi buổi 1 dòng. Quyền mở folder chia trên Drive cho đúng GV, TA của buổi ===== */
function taiLieu(ma, iso) {
  try {
    var c = CacheService.getScriptCache(), cu = c.get('tl'), v = cu ? JSON.parse(cu) : null;
    if (!v) { var f = SpreadsheetApp.openById(tep('TAI_LIEU')), s = f.getSheets()[0]; v = s.getRange(1, 1, Math.max(1, s.getLastRow()), 5).getValues().slice(1).map(function (x) { return [x[0] instanceof Date ? ngayISO(x[0], f) : String(x[0]), String(x[1]).trim(), String(x[3]), String(x[4]).trim()]; }).slice(-60); c.put('tl', JSON.stringify(v), 300); }
    var x = v.filter(function (y) { return y[0] === iso && y[1] === ma && /^https:\/\/drive\.google\.com\//.test(y[3]); }).pop();
    return x ? { ten: x[2].split('\n').map(function (t) { return t.trim(); }).filter(Boolean), link: x[3] } : null;
  } catch (e) { return null; }
}

/* ===== Tổng hợp 1 lớp: buổi tới, từng HS nghỉ, đi muộn, thiếu BTVN trong khóa hiện tại ===== */
function tongHop(k, ma, moi) {
  var l = layLop(k, ma), c = CacheService.getScriptCache(), key = ngan('th4') + '|' + ma + '|' + homNay(), cu = moi ? null : c.get(key);
  if (!cu) chuyen(l);
  var ra = cu ? JSON.parse(cu) : demLop(SpreadsheetApp.openById(l.id), l);
  if (!cu) try { c.put(key, JSON.stringify(ra), 1800); } catch (e) { }
  if (canMa(k).vt === 'ql') ra.tin.forEach(function (x) { ganTin(ma, x); }); else delete ra.tin;
  return ra;
}
/* ===== Tin riêng gửi PH: HS 2 buổi liền chưa làm bài, 3 buổi liền thiếu bài, 2 buổi liền nghỉ học (cô dặn 29/12) ===== */
// Mỗi HS giữ 1 bản ghi PH|lớp|HS trong Script Properties: { key, tt: 'duyet' | 'gui' | 'bo', chu, luc, truoc }. key có ngày buổi cuối: HS bị thêm buổi nữa thì tin hiện lại. Web không tự gửi.
function ganTin(ma, x) {
  var d = JSON.parse(PropertiesService.getScriptProperties().getProperty('PH' + '|' + ma + '|' + x.ten) || 'null'); if (!d) return;
  if (d.key === x.key) { x.tt = d.tt; x.chu = d.chu || x.chu; x.luc = d.luc; x.truoc = d.truoc || ''; } else x.truoc = d.tt === 'gui' ? d.luc : d.truoc || '';
}
function ghiTin(k, ma, ten, key, tt, chu) { chiXem();
  quanLy(k); if (!LOP.some(function (l) { return l.ma === ma; }) || ['duyet', 'gui', 'bo', ''].indexOf(tt) < 0) throw new Error('Không ghi được tin này, cần tải lại trang.');
  var p = PropertiesService.getScriptProperties(), o = 'PH' + '|' + ma + '|' + ten, cu = JSON.parse(p.getProperty(o) || 'null'), truoc = !cu ? '' : cu.key !== key && cu.tt === 'gui' ? cu.luc : cu.truoc || '';
  var d = { key: key, tt: tt, chu: String(chu || '').slice(0, 2500), luc: homNay(), truoc: truoc };
  p.setProperty(o, JSON.stringify(d)); return d;
}
// Giờ vào học của lớp không có bài web (lớp có bài web: xem gio ở LOP). Vào từ 19h30: ở lại sau giờ; sớm hơn: đến sớm.
var GIO = { S2C: { 3: '19:30', 0: '14:00' }, 'Phonics G1': { 3: '19:30', 0: '19:30' } };
// Dòng GV ghi tự do -> { loai: 'chua' | 'thieu' | '', bs, gi: việc còn thiếu }. Chỉ quên sách, vở thì không tính. gi không bao giờ có tên HS khác.
function loaiThieu(d, ten, ds) {
  var phan = String(d).split(/[,;](?![^(]*\))/).filter(function (x) { return coTen(x, ten, [ten]); })[0] || d, bs = /bổ sung|hoàn th|đã làm đủ/i.test(phan) || /(->|=>|→).*(bổ sung|hoàn th)/i.test(d), chu = /thiếu|chưa|không làm/i.test(phan) ? phan : d;
  if (/quên|không mang/i.test(phan) && !/thiếu|chưa|không làm/i.test(phan)) return { loai: '' };
  var m = chu.replace(/\s*(->|=>|→).*$/, '').match(/(thiếu|chưa|không làm).*$/i), gi = m ? m[0].replace(/:.*$|[.;,\s]+$/, '') : '';
  if (!m || /^(chưa|không) (làm|nộp)(\s*$|\s+(btvn|bt|bài( tập)?( về nhà)?)\s*$)/i.test(gi)) return { loai: 'chua', bs: bs };
  return { loai: 'thieu', bs: bs, gi: ds.some(function (n) { return coTen(gi, n, ds); }) ? '' : gi };
}
// lich: các buổi đã học { iso, dd: đã có điểm danh, co: cột BTVN đã ghi, giao: buổi trước có giao bài, bai: bài giao từ buổi trước, giaoMoi: bài giao trong buổi, nd: nội dung đã dạy }.
// Đếm ngược từ buổi gần nhất HS có lịch học. BTVN: bỏ qua buổi không giao bài, buổi HS nghỉ; buổi đã học mà cột còn trống thì bỏ qua và báo (trong). Bài đã bổ sung tại lớp coi như đã làm, không tính vào chuỗi (cô dặn 29/12).
function timChuoi(h, lich, hn) {
  var ds = lich.filter(function (x) { return coLich(h.note, x.iso); }), nghi = [], chua = [], thieu = [], hetC = false, trong = [], tr2 = [], i, x, y, o;
  for (i = ds.length - 1; i >= 0; i--) { x = ds[i]; if (!x.dd) { if (x.iso !== hn) tr2.push(x.iso); continue; } if (!h.nghi.some(function (n) { return n.iso === x.iso; })) break; nghi.unshift(x); }
  for (i = ds.length - 1; i >= 0; i--) {
    x = ds[i]; y = h.bt.filter(function (n) { return n.iso === x.iso; })[0];
    if (!x.giao || !y && h.nghi.some(function (n) { return n.iso === x.iso; })) continue;
    if (!x.co) { if (x.iso !== hn) trong.push(x.iso); continue; }
    if (!y || !y.loai || y.bs) break;
    o = { iso: x.iso, loai: y.loai, bai: y.thieu && y.thieu.length ? y.thieu : y.loai === 'chua' ? x.bai : [], gi: y.gi || '', link: x.link };
    if (y.loai !== 'chua') hetC = true; if (!hetC) chua.unshift(o); thieu.unshift(o);
  }
  var ra = [], them = function (k, b, tr) { ra.push({ k: k, b: b, trong: tr.filter(function (t) { return t > b[0].iso; }) }); };
  if (nghi.length >= 2) them('nghi', nghi, tr2); if (chua.length >= 2) them('chua', chua, trong); else if (thieu.length >= 3) them('thieu', thieu, trong);
  return ra;
}
// Dòng có tên bài web thì chỉ giữ tên bài, bỏ lời dặn "Sao chép và dán gửi nhóm".
function tenGonBai(a, web) {
  var ten = web ? Object.keys(web).reduce(function (r, k) { return r.concat(web[k]); }, []).sort(function (x, y) { return y.length - x.length; }) : [], ra = [];
  a.forEach(function (x) {
    if (/^(sao chép|gửi kết quả|chụp màn hình)/i.test(x)) return; var con = x, co = [];
    ten.forEach(function (t) { var i = con.toLowerCase().indexOf(t.toLowerCase()); if (i >= 0 && !/\d/.test(con.charAt(i + t.length))) { co.push([i, x.substr(i, t.length)]); con = con.slice(0, i) + t.replace(/./g, '~') + con.slice(i + t.length); } });
    ra = ra.concat(co.length ? co.sort(function (p, q) { return p[0] - q[0]; }).map(function (c) { return c[1]; }) : [x]);
  });
  return ra;
}
function gomBai(b, o) { var ra = [], goc = function (x) { return boDau(x.replace(/^Làm lại /i, '')); }; b.forEach(function (x) { (x[o] || []).forEach(function (t) { if (!ra.some(function (y) { return goc(y) === goc(t); })) ra.push(t.replace(/^Làm lại /i, '')); }); }); return ra.slice(-6); }
function dsNgay(b) { var a = b.map(function (x) { return THU[thuCua(x.iso)].toLowerCase() + ' (' + ngayGonTin(x.iso) + ')'; }); return a.length < 2 ? a.join('') : a.slice(0, -1).join(', ') + ' và ' + a[a.length - 1]; }
function ngayGonTin(iso) { return +iso.slice(8) + '/' + +iso.slice(5, 7); }
// Câu chữ theo 3 mẫu ở file Tin nhắn Zalo PH chờ duyệt (luồng Duyệt việc hằng ngày soạn); cô sửa mẫu thì sửa ở đây.
function soanPH(l, ten, ly, sap) {
  var SO = { 2: 'Hai', 3: 'Ba', 4: 'Bốn', 5: 'Năm' }, so = function (n) { return SO[n] || String(n); }, hen = sap ? 'buổi học ' + dsNgay([sap]) : 'buổi học tới';
  var ra = ['Tiếng Anh cô Tú Lyka chào ba/mẹ con ' + ten + ' (lớp ' + l.ma + ').'], khoBai = false;
  ly.forEach(function (y) {
    var n = y.b.length;
    if (y.k === 'nghi') {
      var g = sap && (((l.ct || {})[thuCua(sap.iso)] || {}).gio || (GIO[l.ma] || {})[thuCua(sap.iso)]) || '', p = g ? +g.slice(0, 2) * 60 + +g.slice(3) : 0, som = p - 15, nd = gomBai(y.b, 'nd'), bai = gomBai(y.b, 'giaoMoi'), lk = y.b.map(function (x) { return x.linkMoi; }).filter(Boolean).pop();
      ra.push(so(n) + ' buổi học gần đây, ' + dsNgay(y.b) + ', con nghỉ học ạ.' + (nd.length ? ' Lớp đã học: ' + nd.join('; ') + '.' : ''));
      ra.push('Con xem lại nội dung các buổi này' + (bai.length ? ' và làm bài tập về nhà: ' + bai.join('; ') + (lk ? ' (' + lk + ')' : '') : '') + ' giúp cô nhé.');
      ra.push(p >= 1170 ? 'Cuối giờ ' + hen + ', con ở lại 15 phút để được cô giáo hỗ trợ kiến thức các buổi con nghỉ. Ba/mẹ đón con muộn 15 phút giúp cô.' : hen.charAt(0).toUpperCase() + hen.slice(1) + ', con đi học sớm 15 phút' + (p ? ' (lúc ' + Math.floor(som / 60) + 'h' + ('0' + som % 60).slice(-2) + ')' : '') + ' để được cô giáo hỗ trợ kiến thức các buổi con nghỉ ạ.');
      ra.push('Nếu con chưa đi học lại được, ba/mẹ nhắn cô biết nhé.');
      return;
    }
    var bu = gomBai(y.b, 'bai'), link = y.b.map(function (x) { return x.link; }).filter(Boolean).pop();
    if (y.k === 'chua') ra.push(so(n) + ' buổi học gần đây, ' + dsNgay(y.b) + ', con chưa làm bài tập về nhà ạ.');
    else ra = ra.concat([so(n) + ' buổi học gần đây con chưa hoàn thành đủ bài tập về nhà ạ:'], y.b.map(function (x) { return '- ' + dsNgay([x]).replace(/^./, function (c) { return c.toUpperCase(); }) + ': ' + (x.loai === 'chua' ? 'chưa làm bài tập về nhà' : x.bai.length ? 'thiếu ' + x.bai.join(', ') : x.gi || 'chưa đủ bài'); }));
    if (bu.length) ra.push('Các bài con cần làm bù: ' + bu.join('; ') + '.');
    if (link) ra.push('Ba/mẹ nhắc con làm bài trên web tại ' + link + ' rồi gửi kết quả vào nhóm Zalo lớp trước ' + hen + ' giúp cô nhé. Con nhớ bấm học "Kiến thức cần nắm" trước khi làm bài ạ.' + (bu.some(function (t) { return /trang|sách|phiếu|book/i.test(t); }) ? ' Bài trong sách/ phiếu con mang đến lớp ạ.' : ''));
    else ra.push('Ba/mẹ nhắc con làm bù và mang đến lớp ' + hen + ' giúp cô nhé.');
    khoBai = true;
  });
  if (khoBai) ra.push('Nếu con gặp khó khăn với bài nào, ba/mẹ nhắn lại để các cô hỗ trợ con ạ.');
  return ra.concat('Ba/mẹ đọc tin bấm LIKE giúp cô nhé. Cô cám ơn ạ!').join('\n');
}
function coTen(dong, ten, ds) {
  var a = ' ' + boDau(dong).replace(/[^a-z0-9]+/g, ' ') + ' ', t = boDau(tenGon(ten)), ngan = t.split(' ').slice(-2).join(' ');
  return a.indexOf(' ' + t + ' ') >= 0 || (ngan !== t && a.indexOf(' ' + ngan + ' ') >= 0 && ds.filter(function (x) { return boDau(tenGon(x)).split(' ').slice(-2).join(' ') === ngan; }).length === 1);
}
function demLop(f, l) {
  var ds = cacBuoi(f), b = chonBuoi(ds), hn = homNay(), dl = docDanhSach(f), ten = dl.map(function (d) { return d.ten; });
  if (!b) throw new Error('Không thấy buổi học trong sheet BÁO CÁO.');
  var khoa = ds.filter(function (x) { return x.s.getName() === b.s.getName(); }), qua = khoa.filter(function (x) { return x.iso <= hn; }), sap = ds.filter(function (x) { return x.iso >= hn; })[0];
  var hs = dl.map(function (d) { return { ten: d.ten, anh: d.anh, note: d.note, nghi: [], muon: [], bt: [] }; }), tim = function (t) { return hs.filter(function (h) { return cungTen(h.ten, t); })[0]; };
  var so = docSo(f), luu = {}; Object.keys(so.buoi).forEach(function (i) { luu[i] = so.buoi[i].tt; });
  var lyDo = function (iso, t) { var s = luu[iso], n = s && Object.keys(s.hs).filter(function (y) { return cungTen(y, t); })[0]; return n && vang(s.hs[n]) && s.hs[n].ld ? chuDD(s.hs[n]).replace(/^Vắng \((.*?)\)/, '$1') : ''; };
  qua.forEach(function (x) {
    var c = x.c, m = { iso: x.iso, buoi: x.buoi };
    String(x.v[c.nghi - 1]).split(/[,;\n]/).forEach(function (t) { var h = tim(t); if (h && !h.nghi.some(function (y) { return y.iso === x.iso; })) h.nghi.push({ iso: m.iso, buoi: m.buoi, chu: lyDo(x.iso, h.ten) }); });
    if (luu[x.iso]) Object.keys(luu[x.iso].hs).forEach(function (n) { var t = luu[x.iso].hs[n], h = muonTinh(t) && tim(n); if (h) h.muon.push({ iso: m.iso, buoi: m.buoi, chu: parseInt(t.phut, 10) + "'" }); });
    else String(c.note ? x.v[c.note - 1] : '').split('\n').forEach(function (d) { var k = d.match(/^\s*-\s*Đi muộn:(.*)$/i); if (k) k[1].split(',').forEach(function (t) { var h = tim(t); if (h) h.muon.push({ iso: m.iso, buoi: m.buoi, chu: (t.match(/\(([^)]*)\)/) || ['', ''])[1] }); }); });
    var chu = String(c.thieu ? x.v[c.thieu - 1] : ''), kq = docCotThieu(chu, ten), bu = false, them = {};
    chu.split('\n').forEach(function (d) {
      if (/CẦN LÀM BÙ/i.test(d)) bu = true; else if (/^\s*-/.test(d)) bu = false;
      if (bu || /^\s*\+\s*Bù bài cũ/i.test(d) || /\.\.\.|khen|làm đủ|đủ bài/i.test(d)) return;
      hs.forEach(function (h) { if (!kq.hs[h.ten] && coTen(d, h.ten, ten)) (them[h.ten] = them[h.ten] || []).push(d.replace(/^[\s\-+]+/, '').slice(0, 160)); });
    });
    hs.forEach(function (h) {
      var y = kq.hs[h.ten];
      if (y) h.bt.push({ iso: m.iso, buoi: m.buoi, loai: y.bt, bs: !!y.bs, thieu: y.thieu, chu: (y.bt === 'chua' ? 'Chưa làm bài' : 'Làm thiếu' + (y.thieu.length ? ': ' + y.thieu.join(', ') : '')) + (y.bs ? ' (đã bổ sung tại lớp)' : '') });
      else if (them[h.ten]) h.bt.push(Object.assign({ iso: m.iso, buoi: m.buoi, chu: them[h.ten].join('; ') }, them[h.ten].map(function (d) { return loaiThieu(d, h.ten, ten); }).sort(function (a, b) { return b.loai.length - a.loai.length; })[0]));
    });
  });
  var dsWeb = null, bai = function (x) { if (!x || !x.c.bt) return []; var t = String(x.v[x.c.bt - 1]); if (/\bweb|https?:|online/i.test(t)) { dsWeb = dsWeb || dsTenWeb(l.khoi); t = chuanTen(t, l.khoi, dsWeb).chu; } return tenGonBai(tachBai(t), dsWeb); }, lk = function (x) { return x && x.c.bt ? (String(x.v[x.c.bt - 1]).match(/https:\/\/lykaenglish\.github\.io\/[^\s"),;]+/) || [''])[0].replace(/\.$/, '') : ''; };
  var co = function (x) { x = String(x == null ? '' : x).trim(); return !!x && !conCho(x); };
  var lich = qua.map(function (x) {
    var tr = ds[ds.indexOf(x) - 1], b0 = bai(tr), so1 = luu[x.iso], hnay = x.iso === hn;
    return { iso: x.iso, dd: so1 ? !hnay || !!so1.daDD : !hnay && co(x.v[x.c.nghi - 1]), co: so1 ? !hnay || !!so1.daDD : !hnay && co(x.v[x.c.thieu - 1]), giao: !(so1 && so1.khongBT) && (b0.length > 0 || !tr), bai: b0, link: lk(tr), giaoMoi: bai(x), linkMoi: lk(x), nd: [String(x.v[x.c.nd - 1]).split('\n').map(function (t) { return t.replace(/^[\s\-–+]+/, '').trim(); }).filter(function (t) { return t && !conCho(t) && !/https?:/.test(t); })[0]].filter(Boolean) };
  }), tin = [];
  hs.forEach(function (h) {
    var ly = timChuoi(h, lich, hn); if (!ly.length) return;
    var toi = ds.filter(function (x) { return (x.iso > hn || x.iso === hn && !(luu[hn] && luu[hn].daDD)) && coLich(h.note, x.iso); })[0];
    tin.push({ ten: h.ten, key: ly.map(function (y) { return y.k + y.b[y.b.length - 1].iso; }).join('|'), ly: ly.map(function (y) { return { k: y.k, trong: y.trong, b: y.b.map(function (x) { return x.iso; }) }; }), chu: soanPH(l, h.ten, ly, toi) });
  });
  var ra = { tin: tin, ma: l.ma, link: f.getUrl(), buoi: khoa.length ? khoa[khoa.length - 1].buoi : 0, daHoc: qua.length, hs: hs, sap: sap ? { iso: sap.iso, buoi: sap.buoi, thu: THU[thuCua(sap.iso)] } : null, nay: null };
  // Lưu ý ở cột NOTE của 7 ngày gần nhất chưa xong hoặc NOT DONE, để Quản lý theo dõi. Buổi cũ chưa dùng web thì bỏ qua.
  ra.luuY = CO_NOTE ? qua.filter(function (x) { return x.c.note && (x.iso === hn || luu[x.iso] && luu[x.iso].note) && (new Date(hn) - new Date(x.iso)) / 864e5 <= 7; }).reduce(function (a, x) {
    var n = (luu[x.iso] || {}).note; return a.concat(tachNote(x.v[x.c.note - 1]).filter(function (y) { return !y.khen; }).map(function (y) { var z = ttNote(y, n); return { iso: x.iso, nd: (y.nhom ? y.nhom + ': ' : '') + y.nd, t: z.t || '', ly: z.ly || '' }; }).filter(function (y) { return y.t !== 'd'; }));
  }, []) : [];
  ra.traSau = []; qua.forEach(function (x) {
    var t = luu[x.iso], p = t && t.diemPhieu || {}; Object.keys(p).forEach(function (n) { if (p[n] !== 's' || (new Date(hn) - new Date(x.iso)) / 864e5 > 45) return;
      var ten = Object.keys(t.hs), b = bangDiem(f, x.iso, ten), con = thieuDiem(b, n, ten, t.hs), cot = b.gv.filter(function (y) { return soUnit(y.ten) === soUnit(n); })[0], sau = ds.filter(function (y) { return y.iso > x.iso; })[0];
      if (!con && (t.cotDiem || []).indexOf(cot.ten) >= 0) return; ra.traSau.push({ iso: x.iso, ten: n, du: !con, con: con && con[0] ? con : null, han: sau ? sau.iso : '' }); });
  });
  if (sap && sap.iso === hn) {
    var t = luu[hn], v = t ? Object.keys(t.hs).map(function (n) { return t.hs[n]; }) : [], hoc = v.filter(function (h) { return !vang(h); });
    ra.nay = { dd: v.filter(function (h) { return h.dd; }).length, daDD: !!(t && t.daDD), bt: t && t.khongBT ? -1 : hoc.filter(function (h) { return h.bt; }).length, nx: hoc.filter(coNX).length };
  }
  return ra;
}

/* ===== Hàm dùng chung cho mã và trang web ===== */
function boDau(x) { return String(x).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').toLowerCase(); }
function tenGon(x) { return String(x).replace(/\([^)]*\)/g, ' ').replace(/^\s*[-–]+/, '').replace(/\s+/g, ' ').trim(); }
function cungTen(a, b) { a = boDau(tenGon(a)); b = boDau(tenGon(b)); return !!a && !!b && (a === b || a.slice(-b.length - 1) === ' ' + b || b.slice(-a.length - 1) === ' ' + a); }
function vang(h) { return h.dd === 'vang'; }
// Đi muộn dưới 20 phút (hoặc không ghi số phút) vẫn tính là có mặt, không ghi vào file lớp, tin điểm danh (cô chốt lại 29/12 19h30).
function muonTinh(h) { return h.dd === 'muon' && parseInt(h.phut, 10) >= 20; }
// Tin trợ giảng gửi Ms. Tú sau khi điểm danh. Lý do vắng chỉ có ở tin này, không ghi vào file lớp.
function tinDD(st, ds, dau) {
  var H = st.hs, loc = function (f) { return ds.filter(function (n) { return f(H[n] || {}); }); }, ra = [dau], them = function (chu, a, g) { if (a.length) ra.push('- ' + chu + ': ' + a.map(function (n) { var x = g ? g(H[n]) : ''; return n + (x ? ' (' + x + ')' : ''); }).join(', ')); };
  var di = loc(function (h) { return h.dd === 'co' || h.dd === 'muon'; }).length, lyDo = function (h) { return String(h.lyDo || '').trim(); };
  ra.push(di === ds.length ? '- Đủ ' + di + '/' + ds.length + ' HS' : '- Có mặt: ' + di + '/' + ds.length + ' HS');
  them('Vắng (P)', loc(function (h) { return vang(h) && h.ld === 'p'; }), lyDo);
  them('Vắng (không rõ nguyên nhân)', loc(function (h) { return vang(h) && h.ld !== 'p' && h.ld !== 'kll'; }));
  them('Vắng (không liên lạc được)', loc(function (h) { return vang(h) && h.ld === 'kll'; }));
  them('Đi muộn', loc(muonTinh), function (h) { return parseInt(h.phut, 10) + "'"; });
  them('Chưa điểm danh', loc(function (h) { return !h.dd; }));
  return ra.join('\n');
}
function chenChu(cau, them, hoi) {
  if (!them) return cau;
  var c = /âm gì/.test(hoi || '') ? ' "' + them + '"' : /note thêm/.test(hoi || '') ? ' (' + them + ')' : ' ' + them;
  return cau.replace(/([.!])/, c + '$1');
}
// Nhận xét của 1 HS, mảng dòng: mỗi ý 1 dòng có gạch đầu dòng, chung 1 ô (cô chốt 29/12). GV ghi 1 mục là đủ.
// h.yt, h.ht: câu chọn bằng nút; h.tu: điểm bài; h.kh: nhận xét khác.
// Tự thêm ở cuối: HS chưa làm hoặc làm thiếu BTVN mà chưa bổ sung tại lớp, HS quên đồ (h.quen: 'sách, vở'; '1' là chưa chọn món). GV đã sửa câu thì giữ chữ GV.
function cauQuen(q) { return q ? 'Con chú ý mang đủ ' + (q === '1' ? 'sách, vở, đồ dùng' : q) + ' ở buổi học tới nhé!' : ''; }
function coNX(h) { return !!(h.sua || (h.yt || []).length || (h.ht || []).length || String(h.tu || '').trim() || String(h.kh || '').trim()); }
function soanNX(h, haiDong) {
  var cat = function (x) { x = String(x || '').replace(/^[\s\-–]+/, '').replace(/\s+/g, ' ').trim(); return x && !/[.!?…)]$/.test(x) ? x + '.' : x; };
  var dong = function (x) { return String(x || '').split('\n').map(cat).filter(Boolean); }, gach = function (a) { return a.map(function (x) { return '- ' + x; }); };
  if (h.sua) return gach(dong(h.nx));
  if (vang(h)) return haiDong ? ['- Nghỉ học.', '- Con xem lại nội dung bài học ở nhà nhé.'] : ['- Con nghỉ học, con xem lại nội dung và chữa bù bài ở nhà nhé.'];
  var noi = function (a) { return (a || []).map(function (c) { return cat(chenChu(c.c, c.t, c.h)); }).filter(Boolean); };
  return gach(noi(h.yt).concat(noi(h.ht), dong(h.tu), dong(h.kh), dong(h.bs ? '' : h.bt === 'chua' ? 'Con cần chăm chỉ làm bài tập về nhà nhé!' : h.bt === 'thieu' ? 'Con làm bù bài tập còn thiếu nhé!' : ''), dong(cauQuen(h.quen))));
}
// Tình hình BTVN: k = 'zalo' (mục 5) hoặc 'noibo' (cột KHÔNG HOÀN THÀNH BT). Mục không có HS thì bỏ hẳn dòng; buổi trước không giao bài thì chỉ ghi 0, không khen.
// Mẫu cô chốt 28/12/2026, dùng cho cả file nội bộ và báo cáo Zalo (Zalo thêm dòng khen): CHƯA LÀM BÀI / LÀM THIẾU: + [bài] (web), + Bù bài cũ [bài] (web), + Bài trong sách/ phiếu.
// st.web: tên các bài web của buổi trước. Buổi không có bài web (Phonics, sách) thì ghi thẳng tên bài.
function soanBT(st, ds, k) {
  var z = k === 'zalo', bai = st.bai || [], web = st.web || [], ra = [], H = st.hs || {};
  var khac = z ? [] : String(st.btKhac || '').split('\n').filter(Boolean);
  if (st.khongBT) return khac.length ? khac : ['0'];
  var ten = function (n, them) {
    var h = H[n], g = []; if (typeof them === 'string') g.push(them); if (h.gc) g.push(h.gc); if (h.bs) g.push('đã bổ sung tại lớp');
    return n + (g.length ? ' (' + g.join(', ') + ')' : '');
  };
  var loc = function (f) { return ds.filter(function (n) { return H[n] && f(H[n]); }); };
  var chua = loc(function (h) { return h.bt === 'chua'; });
  if (chua.length) ra.push('- CHƯA LÀM BÀI: ' + chua.map(function (n) { return ten(n); }).join(', '));
  var thieu = loc(function (h) { return h.bt === 'thieu'; }), coBai = function (n) { return (H[n].thieu || []).filter(function (b) { return bai.indexOf(b) >= 0; }); };
  var tron = thieu.filter(function (n) { return !coBai(n).length; }).map(function (n) { return ten(n); }).join(', '), dong = [], sach = bai.filter(function (b) { return web.indexOf(b) < 0; });
  var bu = String(st.buCu || '').split('\n').map(function (x) { return x.trim().replace(/^\+\s*/, ''); }).filter(Boolean);
  var theoBai = function (b, chu) { var t = thieu.filter(function (n) { return coBai(n).indexOf(b) >= 0; }); if (t.length) dong.push([chu, t.map(function (n) { return ten(n); }).join(', ')]); };
  web.forEach(function (b) { if (bai.indexOf(b) >= 0) theoBai(b, b + ' (web)'); });
  bu.forEach(function (x) { var p = x.indexOf(':'); dong.push(['Bù bài cũ ' + (p < 0 ? x : x.slice(0, p).trim()), p < 0 ? '' : x.slice(p + 1).trim()]); });
  if (!web.length) sach.forEach(function (b) { theoBai(b, b); });
  else {
    var no = thieu.filter(function (n) { return coBai(n).some(function (b) { return sach.indexOf(b) >= 0; }); });
    if (no.length) dong.push(['Bài trong sách/ phiếu', no.map(function (n) { return ten(n, sach.length > 1 ? coBai(n).filter(function (b) { return sach.indexOf(b) >= 0; }).join('; ') : undefined); }).join(', ')]);
  }
  if (tron || dong.length) ra.push('- LÀM THIẾU:' + (tron ? ' ' + tron : ''));
  dong.forEach(function (d) { ra.push('+ ' + d[0] + (d[1] ? ': ' + d[1] : '')); });
  if (z) { var du = loc(function (h) { return h.bt === 'du'; }); if (du.length) ra.push('🌟 Cô khen bạn làm bài BTVN đầy đủ: ' + du.join(', ')); return ra.length ? ra : ['']; }
  ra = ra.concat(khac);
  return ra.length ? ra : ['0'];
}
function tenVang(st, ds) {
  return ds.filter(function (n) { return st.hs[n] && vang(st.hs[n]); }).concat(st.nghiKhac || []).join(', ');
}
// Dòng khung mẫu GV chưa điền (Chữa bài ..., Học kiến thức: ..., [Tên phiếu]).
function conCho(x) { return /(:|bài|phiếu|quả|unit|hs)\s*(\.\.\.|…)|\[Tên/i.test(x); }
// Khung nội dung dạy cô chốt 28/12 cho Global Success, Grammar for Kids: tiêu đề, Chữa bài, Học kiến thức, Luyện bài. Kid's Box, Phonics không theo khung này.
function loaiDong(d) { d = String(d).replace(/^[\s\-–]+/, ''); return /^(chữa|sửa)/i.test(d) ? 0 : /^(học|ôn tập|kiến thức)/i.test(d) ? 1 : /^(luyện|làm|thực hành)/i.test(d) ? 2 : -1; }
function dongTrong(d) { return /^[\s\-–]*(chữa bài|học kiến thức|luyện bài|làm)\s*:?\s*$/i.test(d); }
// Buổi test, ôn tập: mục Học kiến thức để trống được, không tính thiếu, bỏ dòng khỏi nội dung và tin (cô chốt 29/12 18h14).
function buoiOn(nd) {
  return String(nd || '').split('\n').some(function (x, i) { return !i && !/^\s*[-–]/.test(x) ? /ôn tập|ôn thi|kiểm tra|review|\btests?\b/i.test(x) : /^[\s\-–]*(làm|kiểm tra)(?![\p{L}]).*(\btest\b|kiểm tra)|^[\s\-–]*kiểm tra/iu.test(x); });
}
// Bài đã chữa, đã luyện trong buổi (cô dặn 29/12 18h18): mặc định hiểu là chữa hết; bài luyện tại lớp cũng là đã làm, đã chữa.
// Chưa chữa hết thì sau tên bài có ": câu 1-20"; GV chưa ghi rõ thì là ": ...". Chỉ lưu ngay trong dòng nội dung. Trả về [{ i, ten, phan, cho }], i: số dòng.
function soUnit(x){var m=/units?\s*(\d[\d\s,&và–-]*)/i.exec(String(x));return m?(m[1].match(/\d+/g)||[]).join('-'):''}
function mucChua(nd) {
  var D = String(nd || '').split('\n'), k = -1, ra = [];
  D.forEach(function (x, i) {
    if (!i && !/^\s*[-–]/.test(x) || !x.trim()) return; var con = /^\s*\+/.test(x); if (!con) k = loaiDong(x);
    if (k !== 0 && k !== 2 || !con && /^\s*\+/.test(D[i + 1] || '')) return;
    var m = /^[\s\-–+]*((luyện bài|luyện tập|làm bài|chữa bài|sửa bài|thực hành|luyện|làm|chữa|sửa)(?![\p{L}])\s*((và|rồi)\s+(luyện|làm|chữa|sửa)(?![\p{L}])\s*(bài(?![\p{L}]))?\s*)?:?\s*)?/iu.exec(x), con2 = x.slice(m[0].length), j = con2.search(/:(\s|$)/), ten = (j < 0 ? con2 : con2.slice(0, j)).trim(), phan = j < 0 ? '' : con2.slice(j + 1).trim();
    if (!ten || /\.\.\.|…/.test(ten)) return;
    ra.push({ i: i, ten: ten.charAt(0).toUpperCase() + ten.slice(1), dau: j < 0 ? x.replace(/\s+$/, '') : x.slice(0, m[0].length + j), phan: /^(\.\.\.|…)$/.test(phan) ? '' : phan, het: j < 0, luyen: k === 2 });
  });
  return ra;
}
function chuaRo(nd) { return mucChua(nd).filter(function (x) { return !x.het && !x.phan; }); }
function boChuaRo(nd) { var D = String(nd || '').split('\n'); chuaRo(nd).forEach(function (x) { D[x.i] = x.dau; }); return D.join('\n'); }
function boKT(nd) {
  if (!buoiOn(nd)) return nd;
  return String(nd).split('\n').filter(function (x, i, a) { return !(/^[\s\-–]*học kiến thức\s*:?\s*(\.\.\.|…)?\s*$/i.test(x) && !/^\s*\+/.test(a[i + 1] || '')); }).join('\n');
}
function thieuKhung(nd) {
  nd = boChuaRo(nd);
  var D = String(nd || '').split('\n').filter(function (x) { return x.trim(); }), ra = [], co = [0, 0, 0];
  if (!D.length || /^\s*[-–]/.test(D[0]) || /\.\.\.|…/.test(D[0])) ra.push('Tên bài học (Unit)');
  D.forEach(function (x, i) { var k = loaiDong(x); if (k < 0 || !i && !/^\s*[-–]/.test(x)) return; co[k] = Math.max(co[k], 1); if (!/\.\.\.|…/.test(x) && !(dongTrong(x) && !/^\s*\+/.test(D[i + 1] || ''))) co[k] = 2; });
  ['Chữa bài', 'Học kiến thức', 'Luyện bài'].forEach(function (t, k) { if (co[k] < 2 && !(k === 1 && buoiOn(nd))) ra.push(t); });
  return ra;
}
// Xếp chữ GV đã ghi vào đúng khung, thêm dòng còn thiếu, không bỏ dòng nào. cu: BTVN buổi trước để ghi sẵn dòng Chữa bài.
function dungKhung(nd, ct, cu) {
  var D = String(nd || '').split('\n').map(function (x) { return x.trim(); }).filter(Boolean), dau = D.length && !/^[-–+]/.test(D[0]) && loaiDong(D[0]) < 0 ? D.shift() : '', K = [[], [], []], k = 0;
  if (!dau) dau = ct.toUpperCase() + ': UNIT ...'; else if (!/global success|grammar for kids/i.test(dau)) dau = ct.toUpperCase() + ': ' + dau;
  D.forEach(function (x, i) { if (/^\+/.test(x)) { K[k].push(x); return; } var l = loaiDong(x); if (l >= 0) k = l; if (dongTrong(x) && !/^\+/.test(D[i + 1] || '')) return; x = x.replace(/^[-–]\s*/, ''); K[k].push('- ' + x.charAt(0).toUpperCase() + x.slice(1)); });
  var mau = ['- Chữa bài ' + (cu || '...'), '- Học kiến thức: ...', '- Luyện bài: ... ' + (/ôn tập học k/i.test(dau) ? '(sách/ phiếu/ web)' : /grammar/i.test(dau) ? '(phiếu/ web)' : '(sách/ phiếu)')];
  K.forEach(function (a, i) { var j = a.findIndex(function (x) { return i !== 1 && /^- (Chữa bài|Luyện bài:) (\.\.\.|…)( \([^)]*\))?$/i.test(x); }); if (j >= 0) a[j] = mau[i]; else if (!a.some(function (x) { return loaiDong(x) === i; })) a.push(mau[i]); });
  return [dau].concat(K[0], K[1], K[2]).join('\n');
}
function btConCho(bt) { return String(bt || '').split('\n').some(function (x) { return !/^[\s\-–]*HS (\.\.\.|…)/.test(x) && conCho(x); }); }
// Cột NOTE của file nội bộ tách thành từng lưu ý để GV tick (cô dặn 29/12 18h04). Nội dung vẫn ở cột NOTE; trạng thái chỉ lưu ở SỔ BUỔI HỌC (tt.note).
// t: '' chưa tick, 'n' NOTED, 'd' DONE, 'k' NOT DONE (ly: lý do). Dòng mẫu còn "..." và dòng đi muộn không tính.
// khen: câu khen HS, câu báo tin, chỉ để đọc, không cần tick, không tính chưa NOTED (cô dặn 29/12 18h25).
function laTin(x) { x = x.replace(/^(ms\.?|cô|thầy)\s+\S+\s+cover[\s.,:]*/i, ''); return !x || /tự động.*cập nhật|cập nhật.*tự động|nghỉ hẳn[\s.]*$|^đã(?![\p{L}])|^lớp chưa bạn nào làm/iu.test(x); }
function tachNote(chu) {
  var ra = [], nhom = '', dau = 0, coGach = false;
  String(chu || '').split('\n').forEach(function (d) {
    var g = /^\s*-/.test(d), x = d.replace(/^[\s\-–•]+/, '').trim(); if (!x) { nhom = ''; return; }
    var m = x.match(/^(.*?)[\s.\-–>→:(]*\b(noted|not done|done)\b[\s.)!]*$/i), t = m ? { noted: 'n', done: 'd', 'not done': 'k' }[m[2].toLowerCase()] : '';
    if (m) x = m[1].trim();
    if (!x) { for (var i = dau; i < ra.length; i++) if (!ra[i].t) ra[i].t = t; dau = ra.length; nhom = ''; return; }
    if (/\.\.\.|…/.test(x) || /^Đi muộn:/i.test(x)) return;
    if (!g && /:$/.test(x)) { nhom = x.replace(/:$/, ''); return; }
    if (!g) nhom = '';
    ra.push({ k: boDau((nhom ? nhom + ' ' : '') + x).replace(/[^a-z0-9]+/g, ' ').trim().slice(0, 120), nhom: nhom, nd: x, t: t, khen: /^(🌟\s*)?((ms\.? tú|cô|gv)\s+)?khen(?![\p{L}])(?!\s+thưởng)/iu.test(nhom || x) || laTin(x) });
  });
  return ra.filter(function (x, i) { return x.k && ra.every(function (y, j) { return j >= i || y.k !== x.k; }); });
}
function ttNote(x, luu) { return (luu || {})[x.k] || { t: x.t }; }
function noteCho(ds, luu) { return (ds || []).filter(function (x) { if (x.khen) return false; var y = ttNote(x, luu); return !y.t || y.t === 'n' || y.t === 'k' && !String(y.ly || '').trim(); }); }
var CHUNG = [tachTin, timHSTin, buoiOn, boKT, soUnit, mucChua, chuaRo, boChuaRo, ttNote, noteCho, loaiDong, dongTrong, thieuKhung, dungKhung, btConCho, conCho, chuanTen, chuanND, boDau, chuDiem, tenGon, cungTen, vang, chenChu, cauQuen, coNX, soanNX, soanBT, tenVang, tinDD, sangZalo, nhacSau, soanTin];

/* ===== Đọc file nội bộ ===== */
function ngayISO(d, f) { return Utilities.formatDate(d, f.getSpreadsheetTimeZone(), 'yyyy-MM-dd'); }
function homNay() { return Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd'); }
function thuCua(iso) { var p = iso.split('-').map(Number); return new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay(); }
function cotTheoTen(h) {
  var c = {}, tim = function (re) { for (var i = 0; i < h.length; i++) if (re.test(String(h[i]).trim())) return i + 1; return 0; };
  c.buoi = 1; c.ngay = tim(/^ngày$/i); c.nd = tim(/^nội dung/i); c.bt = tim(/^(bt|bài tập) về nhà/i); c.thieu = tim(/hoàn thành bt/i);
  c.nghi = tim(/nghỉ học$/i); c.note = tim(/^note \(ghi chú\)/i);
  return c;
}
function cacBuoi(f) {
  var ra = [];
  f.getSheets().forEach(function (s) {
    if (s.isSheetHidden() || !/^\s*BÁO CÁO \(/i.test(s.getName())) return;
    var v = s.getRange(1, 1, Math.min(60, s.getMaxRows()), Math.min(16, s.getMaxColumns())).getValues(), c = cotTheoTen(v[0]);
    if (!c.ngay || !c.nd) return;
    v.forEach(function (x, r) {
      if (!r || !(x[c.ngay - 1] instanceof Date) || /^\s*nghỉ/i.test(x[c.nd - 1]) || !Number(x[0])) return;
      ra.push({ s: s, r: r + 1, c: c, iso: ngayISO(x[c.ngay - 1], f), buoi: Number(x[0]), v: x });
    });
  });
  return ra.sort(function (a, b) { return a.iso < b.iso ? -1 : 1; });
}
function sheetTen(f, re) { return f.getSheets().filter(function (s) { return !s.isSheetHidden() && re.test(s.getName()); })[0]; }
function banDoGop(s) { var g = {}; s.getDataRange().getMergedRanges().forEach(function (m) { g[m.getRow() + ',' + m.getColumn()] = [m.getNumRows(), m.getNumColumns()]; }); return g; }
function docMau(f) {
  var s = sheetTen(f, /nhận xét \(mẫu\)/i), ra = { yt: [], ht: [] }; if (!s) return ra;
  var v = s.getRange(1, 1, 60, 5).getDisplayValues(), o = '', nhan = '', nhom = '';
  v.forEach(function (h) {
    if (/KỶ LUẬT|KỈ LUẬT/i.test(h[0])) { o = 'yt'; nhan = nhom = ''; } else if (/^HỌC LỰC/i.test(h[0])) { o = 'ht'; nhan = nhom = ''; } else if (h[0].trim()) nhan = h[0].trim();
    if (h[2].trim()) nhom = h[2].trim();
    if (!o || !/^\s*-/.test(h[1])) return;
    var hoi = [h[4], h[3]].filter(function (x) { return /\?/.test(x); })[0] || '';
    ra[o].push({ c: h[1].trim(), n: /khen/i.test(nhom) ? 'khen' : /chê/i.test(nhom) ? 'nhac' : 'dv', m: h[3] && !/\?|nêu rõ/.test(h[3]) ? h[3].trim() : nhan, g: nhan, h: hoi.trim() });
  });
  return ra;
}
// Ghi chú về ngày thi ở trường: vẫn để trong sheet DANH SÁCH, web không hiện (cô dặn 29/12). Ghi chú về lịch học của HS thì giữ.
function laLichThi(x) {
  return !/chỉ học|học (?:lại )?từ|nghỉ hẳn/i.test(x) && /(^|\s)thi(?=$|[\s:.,;])|(biết|có) lịch|^(khoảng\s+)?\d{1,2}\/\d{1,2}/i.test(x);
}
function docDanhSach(f) {
  var s = sheetTen(f, /danh sách/i), ra = []; if (!s) return ra;
  var v = s.getRange(1, 1, Math.min(40, s.getMaxRows()), Math.min(8, s.getMaxColumns())).getValues(), d = -1, t = -1, e = -1, n = [];
  v.forEach(function (h, r) {
    if (t < 0) { h.forEach(function (x, i) { x = String(x).trim(); if (/^điểm danh/i.test(x)) d = i; if (/^vietnamese name/i.test(x)) t = i; if (/^english name/i.test(x)) e = i; if (/^note/i.test(x)) n.push(i); }); return; }
    if (!String(h[t]).trim() || !Number(h[1])) return;
    ra.push({ ten: tenGon(h[t]), anh: String(e < 0 ? '' : h[e]).trim(), note: n.map(function (i) { return String(h[i]).trim(); }).filter(function (x) { return x && !laLichThi(x); }).join('; '), r: r + 1, c: d + 1, tick: typeof h[d] === 'boolean' });
  });
  ra.s = s;
  return ra;
}
// Cột KHÔNG HOÀN THÀNH BT đang có sẵn (Claude, admin đã chốt sổ) -> trạng thái từng HS.
function docCotThieu(chu, ds) {
  var kq = { hs: {}, bai: [], bu: [], khac: [], co: false }, muc = ''; chu = String(chu);
  if (/\.\.\./.test(chu.replace(/[^\n]*\.\.\.[^\n]*/g, '')) || !/[a-zà-ỹ]/i.test(chu)) return kq;
  var ghi = function (x, bt, bai) {
    x.split(/,(?![^(]*\))/).forEach(function (t) {
      var n = ds.filter(function (d) { return cungTen(d, t.replace(/(=>|->|→).*$/, '')); })[0]; if (!n) return;
      var h = kq.hs[n] = kq.hs[n] || { bt: bt, thieu: [] }; kq.co = true; if (bai && h.thieu.indexOf(bai) < 0) h.thieu.push(bai);
      if (/bổ sung|hoàn thành/i.test(t)) h.bs = true;
    });
  };
  chu.split('\n').forEach(function (d) {
    if (/\.\.\./.test(d)) return;
    var m;
    if ((m = d.match(/^\s*-?\s*CHƯA LÀM[^:]*:(.*)$/i))) { muc = ''; ghi(m[1], 'chua'); }
    else if ((m = d.match(/^\s*-?\s*LÀM THIẾU BÀI ([^:]+):(.*)$/i))) { muc = ''; kq.bai.push(m[1].trim()); ghi(m[2], 'thieu', m[1].trim()); }
    else if ((m = d.match(/^\s*-?\s*LÀM THIẾU[^:]*:(.*)$/i))) { muc = 'thieu'; if (m[1].trim()) ghi(m[1], 'thieu'); }
    else if (/CẦN LÀM BÙ/i.test(d)) muc = 'bu';
    else if ((m = d.match(/^\s*\+\s*([^:]+):(.*)$/))) { var b = m[1].trim(), cu = b.match(/^Bù bài cũ\s+(.+)$/i); if (muc === 'bu' || cu) kq.bu.push((cu ? cu[1] : b) + ': ' + m[2].trim()); else { b = b.replace(/\s*\(web\)$/i, ''); kq.bai.push(b); ghi(m[2], 'thieu', b); } }
    else if (/[a-zà-ỹ]/i.test(d)) {
      // GV ghi tự do ("- Tên HS thiếu bài -> Con đã bổ sung tại lớp."): nhận đúng tên đầu dòng; dòng không hiểu thì giữ nguyên, không xóa.
      m = d.match(/^\s*[-–+]?\s*(?:Con |Bạn )?(.+?)\s+(?:còn |làm )?(thiếu|chưa làm|không làm|chưa nộp)(?:\s+(?:đủ|bài|BTVN|bài tập|về nhà|bài tập về nhà))*\s*(?:\.|$|(?:->|=>|→|,|\().*$)/i);
      var ts = m ? m[1].split(/,| và /) : [], hop = ts.length && ts.every(function (t) { return ds.filter(function (n) { return cungTen(n, t); }).length === 1; });
      if (hop) ts.forEach(function (t) { ghi(t.trim() + (/bổ sung|hoàn thành/i.test(d) ? ' (đã bổ sung)' : ''), /thiếu/i.test(m[2]) ? 'thieu' : 'chua'); });
      else kq.khac.push(d.trim());
    }
  });
  return kq;
}
// Bài giao buổi trước, để TA chọn bài còn thiếu (lớp không giao bài web).
function tachBai(chu) {
  return String(chu).replace(/^"|"$/g, '').replace(/""/g, '"').replace(/ và làm (lại )?bài /gi, function (m, l) { return '\n' + (l ? 'Làm lại ' : ''); }).split(/\n|\.\s+(?=[A-ZĐ])|(?:,|\s+và)\s+(?=bài\s*\d)(?![^(]*\))/).map(function (x) { return x.replace(/^[\s\-–+☘️]+/, '').replace(/https?:\S+|\(web\)/gi, '').replace(/\s*(rồi|Làm xong|Nhớ bấm|qua web|trong website|trong web|qua link).*$/i, '').replace(/^Làm (lại )?(bài )?/i, function (m, l) { return l ? 'Làm lại ' : ''; }).trim().replace(/[.,;]$/, '').replace(/^(?=\d)(?!\d+ bài)/i, 'Bài ').replace(/^bài/, 'Bài'); })
    .filter(function (x) { return x && x !== 'Bài 0' && x.length < 90 && !/\.\.|…|^HS /.test(x); }).slice(0, 6);
}
// Tên bài đúng như trên web học tập (GitHub), theo khối; "1-6" là từ bài 1 đến bài 6. Bài mới có trong sheet CÂU HỎI của file Thống kê thì tự thêm. GFK: Grammar for kids.
var TEN_WEB = {
  G3: 'Quiz 1-3|First term test 1-3', G4: 'Quiz Unit 1-10|Review Test 1-2', G5: 'Review Test 1-2|Grammar Review', G6: 'Quiz Unit 1-6|First Term Test 1-4|KT học kì 1_Test 1-6|Grammar Review',
  G7: 'Quiz Unit 1-6|KT học kì 1_Test 1-6|Grammar Review', G9: 'Quiz Unit 1-12|Full-test Unit 1-12', GFK: 'Review Test 1-12'
};
function dsTenWeb(khoi) {
  var ra = {}; Object.keys(TEN_WEB).forEach(function (k) { ra[k] = []; TEN_WEB[k].split('|').forEach(function (x) { var m = x.match(/^(.*?)(\d+)-(\d+)$/); if (!m) ra[k].push(x); else for (var i = +m[2]; i <= +m[3]; i++) ra[k].push(m[1] + i); }); });
  if (!khoi || khoi === 'G9') return ra;
  try {
    var kho = CacheService.getScriptCache(), c = kho.get('tenweb'), a = c && JSON.parse(c);
    if (!a) { a = []; var s = SpreadsheetApp.openById(tep('WEB')).getSheetByName('CÂU HỎI'); s.getRange(5, 1, Math.max(1, s.getLastRow() - 4), 1).getDisplayValues().forEach(function (r) { if (/^G\w*\|./.test(r[0]) && a.indexOf(r[0]) < 0) a.push(r[0]); }); kho.put('tenweb', JSON.stringify(a), 3600); }
    a.forEach(function (x) { var k = x.split('|'), d = ra[k[0]] = ra[k[0]] || []; if (!d.some(function (y) { return tenCot(y) === tenCot(k[1]); })) d.push(k[1].toLowerCase().replace(/(^|[\s_\-])(\S)/g, function (y) { return y.toUpperCase(); }).replace(/Học K([ìỳ])/g, 'học k$1').replace(/^Kt /, 'KT ')); });
  } catch (e) {}
  return ra;
}
// Đổi tên bài GV gõ (viết hoa khác, thiếu chữ, "Ôn tập học kì 1. Test 6") thành tên đúng trên web, chỉ ở dòng có nhắc web. moi: mọi dòng. Trả về { chu, la }, la: tên bài web lớp chưa có.
function chuanTen(chu, khoi, ds, moi) {
  var la = [];
  var ra = String(chu || '').split('\n').map(function (d) {
    if (!moi && !/\bweb|https?:|online/i.test(d) || /\.\.\.|…/.test(d)) return d;
    var m = d.match(/github\.io\/([\w-]+)\//i), k = m ? /^grammar/i.test(m[1]) ? 'GFK' : m[1].toUpperCase() : khoi, a = ((ds || {})[k] || (ds || {})[khoi] || []).slice().sort(function (x, y) { return y.length - x.length; }), url = [];
    if (!a.length) return d;
    d = d.replace(/https?:\S+/g, function (u) { url.push(u); return '\u0003' + (url.length - 1) + '\u0004'; });
    a.forEach(function (t, i) {
      var hk = t.match(/^KT học kì (\d)_Test (\d+)$/i), so = function (n) { return '0?' + n + '(?!\\d)'; }, S = '[\\s\\-–_.,:]*';
      var r = hk ? '(?:(?:ôn tập|ôn thi|ôn|kiểm tra|đề thi|thi|kt)\\s*)?(?:cuối\\s*)?(?:học\\s*k[ìỳ]|hk)\\s*' + so(hk[1]) + S + '(?:bài\\s*|đề\\s*)?test' + S + so(hk[2])
        : t.split(/[\s\-–_]+/).map(function (w) { return /^\d+$/.test(w) ? so(w) : w.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }).join(S);
      d = d.replace(new RegExp('(^|[^a-zà-ỹ0-9])' + r, 'gi'), function (x, dau) { return dau + '\u0001' + i + '\u0002'; });
    });
    // "First Term Test 02, 03": số đứng sau cũng là tên bài.
    for (var cu = ''; cu !== d;) { cu = d; d = d.replace(/\u0001(\d+)\u0002(\s*(?:,|và)\s*)0?(\d+)(?![\d\/]|\s*(?:câu|bài|trang|phút))/i, function (x, i, noi, n) { var j = a.indexOf(a[i].replace(/\d+$/, n)); return j < 0 || !/\d$/.test(a[i]) ? x : '\u0001' + i + '\u0002' + noi + '\u0001' + j + '\u0002'; }); }
    (d.match(/(?:học\s*k[ìỳ]\s*\d[\s.,_\-–]*|(?:review|term|full)[\s\-]*)?(?:test|quiz)[\s_\-]*(?:unit\s*)?\d+/gi) || []).forEach(function (x) { if (la.indexOf(x) < 0) la.push(x); });
    return d.replace(/\u0001(\d+)\u0002/g, function (x, i) { return a[i]; }).replace(/\u0003(\d+)\u0004/g, function (x, i) { return url[i]; });
  }).join('\n');
  return { chu: ra, la: la };
}
// Nội dung dạy: đổi tên bài GV ghi tắt thành đúng tên trên web khi chắc chắn (cô chốt 29/12 18h20). "Test 5" chỉ đổi khi trong BTVN buổi trước (cu) và BTVN buổi này có đúng 1 bài tên "... Test 5".
// Không chắc thì giữ nguyên chữ GV, la: tên cần hỏi lại GV. Dòng bài phiếu, sách không cần có trên web.
function chuanND(nd, btvn, khoi, ds, cu) {
  var kho = [], la = [], bo = ((ds || {})[khoi] || []).slice().sort(function (x, y) { return y.length - x.length; }), them = function (x) { if (kho.indexOf(x) < 0) kho.push(x); };
  if (!bo.length) return { chu: nd, la: [] };
  var tim = function (c) { c = String(c); bo.forEach(function (t) { var i; while ((i = c.toLowerCase().indexOf(t.toLowerCase())) >= 0) { var sau = c.charAt(i + t.length); if (!/\d/.test(sau)) them(t); c = c.slice(0, i) + c.slice(i + t.length).replace(/^\d/, ' '); } }); };
  tim((cu || []).join('\n')); tim(chuanTen(btvn, khoi, ds).chu);
  var ra = String(nd || '').split('\n').map(function (d, i) {
    if (!i && !/^\s*[-–]/.test(d) || /\.\.\.|…|https?:/.test(d)) return d;
    var r = chuanTen(d, khoi, ds, true), con = r.chu, phieu = /phiếu|sách/i.test(d);
    if (!phieu) con = con.replace(/(^|[^a-zà-ỹ0-9_])test\s*0?(\d+)(?![\d]|\s*[-–,]\s*\d)/gi, function (x, dau, n, vt) {
      if (/(review|term|unit|full|kì 1|kì 2)[\s\-–_]*$/i.test(con.slice(0, vt + dau.length))) return x;
      var a = kho.filter(function (t) { return new RegExp('test ' + n + '$', 'i').test(t); }); return a.length === 1 ? dau + a[0] : x;
    });
    if (!phieu) { var trong = con; bo.forEach(function (t) { trong = trong.split(t).join('~'); }); (trong.match(/(?:(?:review|term|full)[\s\-]*)?(?:test|quiz)[\s_\-]*(?:unit\s*)?\d+(?:\s*[-–]\s*\d+)?/gi) || []).forEach(function (x) { if (la.indexOf(x) < 0) la.push(x); }); }
    return con;
  }).join('\n');
  return { chu: ra, la: la };
}
var SACH = 'Bài trong sách/ phiếu';
// Tên bài giao qua web trong ô BTVN buổi trước, cho lớp chưa có trong file Thống kê.
function baiWebChu(chu) { var ra = []; String(chu).split('\n').forEach(function (d) { if (/\bweb|https?:|online/i.test(d) && !/^[\s\-–+]*(PH |HS )/.test(d)) tachBai(d).forEach(function (t) { if (!/trang|phiếu|sách|vở/i.test(t)) ra.push(t); }); }); return ra; }
// Bài giao trên phiếu, trong sách ở buổi có cả bài web: thống kê không biết, GV và TA tick tay.
function baiPhieu(chu, web) {
  var ra = [];
  String(chu).split('\n').forEach(function (d) {
    d.split(/;| và (?=[^,]*(?:phiếu|sách|vở))/i).forEach(function (x) {
      if (/\bweb|website|link|https?:|online/i.test(x) || /^[\s\-–+]*(PH |HS )|nhắc con/.test(x)) return;
      if (web.some(function (w) { return boDau(x).indexOf(boDau(w).replace(/^lam lai /, '')) >= 0; })) return;
      tachBai(x).forEach(function (t) { if (ra.indexOf(t) < 0) ra.push(t); });
    });
  });
  return ra;
}
// File Thống kê BTVN (WEB), sheet BÀI ĐÃ GIAO: bài chữa ở buổi này, ai chưa nộp; bài cũ còn nợ.
// Bài HS đã bổ sung tại lớp ở buổi chữa bài: không còn là bài cũ phải bù. Xem sổ trước, buổi chưa có sổ thì xem cột BTVN.
function daBoSung(so, buoi, ten) {
  return function (iso, bai, n) {
    var x = so.buoi[iso], b, h; if (x) h = (x.tt.hs || {})[n];
    else if ((b = buoi.filter(function (y) { return y.iso === iso; })[0])) h = docCotThieu(b.v[b.c.thieu - 1], ten).hs[n];
    return !!(h && h.bs) && (h.bt === 'chua' || !(h.thieu || []).length || h.thieu.some(function (t) { return boDau(t) === boDau(bai); }));
  };
}
function docThongKe(maWeb, iso, ds, daBu) {
  var f = SpreadsheetApp.openById(tep('WEB')), v = f.getSheetByName('BÀI ĐÃ GIAO').getRange(5, 1, 150, 7).getValues(), ra = { bai: [], bu: [] };
  var tu = Utilities.formatDate(new Date(new Date(iso + 'T12:00:00+07:00').getTime() - 21 * 864e5), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd'), dm = iso.slice(8) * 1 + '/' + iso.slice(5, 7) * 1;
  v.forEach(function (x) {
    if (x[0] !== maWeb || !(x[2] instanceof Date) || !x[3] || /làm thêm/i.test(String(x[4]))) return;
    var d = ngayISO(x[2], f), coTin = /\d+\s*\/\s*\d+/.test(String(x[5])) || x[5] instanceof Date, chua = String(x[6]).split(',').map(function (t) { return ds.filter(function (n) { return cungTen(n, t); })[0]; }).filter(Boolean);
    var lai = new RegExp('giao làm lại, chữa 0?' + dm.replace('/', '/0?') + '(\\D|$)').test(String(x[4]));
    if (d === iso) ra.bai.push({ ten: String(x[3]).trim(), coTin: coTin, chua: coTin ? chua : ds.slice() });
    else if (lai) { var da = daLamLai(f, maWeb, String(x[3]).trim(), ds); ra.bai.push({ ten: 'Làm lại ' + String(x[3]).trim(), coTin: da.length > 0, chua: ds.filter(function (n) { return da.indexOf(n) < 0; }) }); }
    else if (d < iso && d >= tu && (chua = chua.filter(function (n) { return !(daBu && daBu(d, String(x[3]).trim(), n)); })).length) ra.bu.push(String(x[3]).trim() + ' (web): ' + chua.join(', '));
  });
  // Lớp chỉ học Kid's Box (G23): buổi không chữa bài web, tức ngoài đợt ôn thi, thì không hiện thống kê bài web cũ (cô dặn 29/12).
  var ct = (LOP.filter(function (l) { return l.web === maWeb; })[0] || {}).ct || {};
  if (!ra.bai.length && Object.keys(ct).length && Object.keys(ct).every(function (t) { return ct[t].k === 'sach'; })) ra.bu = [];
  return ra;
}

/* ===== Mục BTVN web ở trang chủ (cô dặn 29/12 18h00). Số liệu chỉ lưu ở file Thống kê BTVN, web đọc và dán thêm tin ===== */
// Tách tin kết quả HS gửi Zalo, dán nhiều tin 1 lần cũng được. Trả về [{ bai, ten, d1, m1, phut, sai, d2, m2, lai, con, chu }].
function tachTin(chu) {
  var t = String(chu || '').normalize('NFC').replace(/\r/g, '').replace(/\s*(Họ (?:và )?tên|Làm lần \d|Sai câu|Làm lại câu sai|Số câu sai còn lại[^:\n]*)\s*:/gi, '\n$1:');
  return t.split(/KẾT QUẢ BÀI\s*:/i).slice(1).map(function (x) {
    var D = x.split('\n').map(function (y) { return y.trim(); }), lay = function (re) { var m = null; D.forEach(function (y) { m = m || re.exec(y); }); return m; };
    var so = function (y) { return Number(String(y).replace(',', '.')); }, a = lay(/^Làm lần 1:\s*(\d+(?:[.,]\d+)?)\s*\/\s*(\d+)(?:.*?(\d+)\s*phút)?/i), b = lay(/^Làm lần 2:\s*(\d+(?:[.,]\d+)?)\s*\/\s*(\d+)/i), s = lay(/^Sai câu:(.*)/i), l = lay(/^Làm lại câu sai:\s*(.*)/i), c = lay(/^Số câu sai còn lại[^:]*:\s*(\d+)/i), n = lay(/^Họ (?:và )?tên:\s*(.*)/i);
    return { bai: D[0], ten: n ? n[1] : '', d1: a ? so(a[1]) : null, m1: a ? +a[2] : 100, phut: a && a[3] || '', sai: s ? (s[1].match(/\d+(\.\d+)?/g) || []).filter(function (y, i, z) { return z.indexOf(y) === i; }) : [], d2: b ? so(b[1]) : null, m2: b ? +b[2] : 100, lai: l ? l[1] : '', con: c ? +c[1] : null,
      chu: D.slice(1).filter(function (y) { return /^(Làm lần \d|Sai câu|Làm lại câu sai|Số câu sai còn lại)/i.test(y); }).join('\n') };
  });
}
// HS nào nộp tin này: so tên thật rồi tên khác. Không chắc (không ai hoặc nhiều người khớp) thì trả về '' để người dùng chọn.
function timHSTin(ten, hs) {
  var P = [ten].concat(String(ten).split(/[\/|]/)).map(function (x) { return x.replace(/[._,]+/g, ' ').replace(/\s+/g, ' ').trim(); }).filter(Boolean), g = function (f) { var a = hs.filter(function (h) { return P.some(function (p) { return f(h, p); }); }); return a.length === 1 ? a[0].ten : ''; };
  return g(function (h, p) { return boDau(h.ten) === boDau(p); }) || g(function (h, p) { return cungTen(h.ten, p); }) || g(function (h, p) { return String(h.khac || '').split(',').some(function (k) { return k.trim() && boDau(k.trim()) === boDau(p); }); });
}
function thongKeLop(k, ma) {
  var l = layLop(k, ma); if (!l.web) throw new Error('Lớp này không có bài trên web.');
  var f = SpreadsheetApp.openById(tep('WEB')), ten = f.getSheetByName(l.web).getRange(8, 2, 14, 1).getDisplayValues().map(function (x) { return x[0].trim(); }).filter(Boolean), khac = {}, H = f.getSheetByName('DANH SÁCH'), KQ = {}, ch = {}, chu = {};
  if (H) H.getRange(5, 1, Math.max(1, H.getLastRow() - 4), 4).getDisplayValues().forEach(function (x) { if (x[0] === l.web) khac[x[2].trim()] = x[3]; });
  dongTin(f, l.web, ten).forEach(function (x) { var i = tenCot(x.bai) + '|' + x.hs; chu[i] = (chu[i] || '') + x.tin + '\n'; });
  // Nộp nhiều lần: lấy tin mới nhất, như file Thống kê BTVN; tin mới không có lần 2 thì giữ lần 2 của tin trước.
  Object.keys(chu).forEach(function (i) {
    var a = tachTin(tachLan(chu[i])), r = null;
    a.forEach(function (x) { if (x.d1 === null) return; if (r) { if (x.d2 === null) { x.d2 = r.d2; x.m2 = r.m2; } x.lai = x.lai || r.lai; if (x.con === null) x.con = r.con; } r = x; });
    if (r) { delete r.chu; delete r.bai; delete r.ten; KQ[i] = r; }
  });
  var s = f.getSheetByName('CÂU HỎI'); if (l.khoi) s.getRange(5, 1, Math.max(1, s.getLastRow() - 4), 7).getDisplayValues().forEach(function (r) { var q = r[0].split('|'); if (q[0] === l.khoi) (ch[tenCot(q[1])] = ch[tenCot(q[1])] || {})[r[2].trim()] = r; });
  var bai = f.getSheetByName('BÀI ĐÃ GIAO').getRange(5, 1, 150, 7).getValues().filter(function (x) { return x[0] === l.web && x[3]; }).map(function (x, i) {
    var t = String(x[3]).trim(), c = tenCot(t), kq = {}, dem = {}, q = ch[c] || {}, d = function (y) { return y instanceof Date ? ngayISO(y, f) : ''; };
    ten.forEach(function (n) { var r = KQ[c + '|' + n]; if (!r) return; kq[n] = r; r.sai.forEach(function (y) { (dem[y] = dem[y] || []).push(n); }); });
    var hoi = {}; Object.keys(q).forEach(function (y) { hoi[y] = { dang: q[y][3], hoi: q[y][4], dap: q[y][5], kt: q[y][6] }; });
    var cau = {}; Object.keys(dem).forEach(function (y) { var z = hoi[y] || hoi[Object.keys(hoi).filter(function (w) { return w.indexOf(y + '.') === 0; })[0]]; if (z) cau[y] = z; });
    return { i: i, ten: t, giao: d(x[1]), chua: d(x[2]), ghi: String(x[4] || ''), them: /làm thêm/i.test(String(x[4])), kq: kq, cau: cau };
  }).sort(function (a, b) { return a.giao < b.giao ? 1 : a.giao > b.giao ? -1 : b.i - a.i; });
  return { lop: ma, thu: BAN_THU, hs: ten.map(function (n) { return { ten: n, khac: khac[n] || '' }; }), bai: bai };
}
// Mỗi lần có "Làm lần 1" là 1 tin nộp khác của cùng HS, cùng bài.
function tachLan(chu) { return chu.replace(/[^\n]*KẾT QUẢ BÀI\s*:[^\n]*/gi, '').replace(/Làm lần 1\s*:/gi, '\nKẾT QUẢ BÀI: x\nLàm lần 1:'); }
// Ghi tin đã dán vào sheet DÁN KẾT QUẢ, mỗi tin 1 ô, dưới tin cuối của lớp; tin y hệt đã có thì bỏ qua. a: [{ bai, ten (tên thật), chu }].
function ghiTinWeb(k, ma, a) { chiXem(); chanAdmin(k);
  var l = layLop(k, ma), khoa = LockService.getScriptLock(); if (!l.web) throw new Error('Lớp này không có bài trên web.');
  if (!khoa.tryLock(25000)) throw new Error('Đang có người khác lưu, bấm lại sau vài giây.');
  try {
    var f = SpreadsheetApp.openById(tep('WEB')), s = f.getSheetByName('DÁN KẾT QUẢ'), cot = s.getRange(5, 1, 1, s.getLastColumn()).getDisplayValues()[0].map(function (x) { return x.trim(); }).indexOf('Lớp ' + l.web) + 1; if (!cot) throw new Error('Chưa thấy cột của lớp trong sheet DÁN KẾT QUẢ, cần báo Ms. Tú.');
    var ten = f.getSheetByName(l.web).getRange(8, 2, 14, 1).getDisplayValues().map(function (x) { return x[0].trim(); }), v = s.getRange(8, cot, 1000, 1).getDisplayValues().map(function (x) { return x[0]; }), cuoi = 0, gon = function (x) { return boDau(x).replace(/\s+/g, ''); }; v.forEach(function (x, i) { if (x.trim()) cuoi = i + 1; });
    var co = gon(v.join('\n')), them = a.filter(function (x) { return ten.indexOf(String(x.ten)) >= 0 && x.chu; }).map(function (x) { return 'KẾT QUẢ BÀI: ' + String(x.bai).replace(/\s+/g, ' ').trim() + '\nHọ tên: ' + x.ten + '\n' + String(x.chu); }).filter(function (x) { return co.indexOf(gon(x)) < 0; });
    if (cuoi + them.length > 1000) throw new Error('Cột của lớp trong sheet DÁN KẾT QUẢ đã đầy, cần báo Ms. Tú.');
    if (them.length) { s.getRange(8 + cuoi, cot, them.length, 1).setValues(them.map(function (x) { return [x]; })); SpreadsheetApp.flush(); }
  } finally { khoa.releaseLock(); }
  return thongKeLop(k, ma);
}

// Bài giao làm lại: HS nào có dòng "Làm lần 2: ... điểm" trong tin kết quả đã dán.
// Các dòng tin nộp bài của 1 lớp: { bai, hs, tin }. ĐỌC TIN mỗi lớp 4 cột, TIN CHUẨN mỗi lớp 1 cột, cùng thứ tự lớp.
function dongTin(f, maWeb, ds) {
  var s = f.getSheetByName('ĐỌC TIN'), dau = s.getRange(6, 1, 1, s.getLastColumn()).getValues()[0], cot = [];
  dau.forEach(function (x, i) { if (/: bài$/.test(String(x))) cot.push(i); });
  var t = cot.map(function (i) { return dau[i]; }).indexOf(maWeb + ': bài'); if (t < 0) return [];
  var doc = s.getRange(8, cot[t] + 1, 1000, 3).getValues(), tin = f.getSheetByName('TIN CHUẨN').getRange(8, t + 1, 1000, 1).getValues(), so = f.getSheetByName(maWeb).getRange(8, 2, 14, 1).getValues(), ra = [];
  tin.forEach(function (x, i) {
    var d = doc[i], h = d[2] && so[d[2] - 1]; if (!h || !d[0]) return;
    var n = ds.filter(function (y) { return cungTen(y, h[0]); })[0]; if (n) ra.push({ bai: String(d[0]).trim().toUpperCase(), hs: n, tin: String(x[0]) });
  });
  return ra;
}
function daLamLai(f, maWeb, bai, ds) {
  var ra = []; dongTin(f, maWeb, ds).forEach(function (x) { if (/Làm lần 2:\s*\d/i.test(x.tin) && x.bai === bai.toUpperCase() && ra.indexOf(x.hs) < 0) ra.push(x.hs); });
  return ra;
}
// Trang đang mở hỏi lại kết quả mới nhất.
function xemThongKe(k, ma, iso, ten) { var l = quyen(k, ma, iso).l; if (!l.web) return null; ten = ten.map(String); var f = SpreadsheetApp.openById(l.id); return docThongKe(l.web, iso, ten, daBoSung(docSo(f), cacBuoi(f), ten)); }

/* ===== Điểm từng bài, sheet BẢNG ĐIỂM ===== */
function tenCot(x) { return boDau(x).replace(/\(web\)/g, '').replace(/^lam lai (bai )?/, '').replace(/\s+/g, ' ').trim(); }
// gv: cột GV ghi tay (chỉ lấy cột đã có điểm); web: khối "BTVN web" ở bên phải. Có 2 bảng (khóa cũ, khóa mới) thì lấy bảng có ngày của buổi.
function bangDiem(f, iso, ten) {
  var ds = f.getSheets().filter(function (s) { return !s.isSheetHidden() && /^\s*bang diem/.test(boDau(s.getName())); }).map(function (s) {
    var g = s.getRange(1, 1, Math.min(40, s.getMaxRows()), Math.min(34, s.getMaxColumns())), v = g.getDisplayValues(), n = g.getValues().slice(0, 1).concat(g.getValues().slice(1, 3)), ngay = [];
    n.forEach(function (h) { h.forEach(function (x) { if (x instanceof Date && ngay.length < 2) ngay.push(ngayISO(x, f)); }); });
    return { s: s, v: v, tu: ngay[0] || '', den: ngay[1] || '' };
  }), b = ds.filter(function (x) { return x.den && x.tu <= iso && iso <= x.den; })[0] || ds.filter(function (x) { return !x.den; })[0] || ds[0], ra = { gv: [], web: [] };
  if (!b) return ra; try { ra.gid = b.s.getSheetId(); } catch (e) {}
  var v = b.v, gop = banDoGop(b.s), rT = -1, cT = -1;
  v.slice(0, 4).forEach(function (h, r) { h.forEach(function (x, c) { if (rT < 0 && /^name$/i.test(x.trim())) { rT = r; cT = c; } }); }); if (rT < 0) return ra;
  var hang = {}; v.forEach(function (h, r) { if (r <= rT || !h[cT].trim()) return; var n = ten.filter(function (t) { return cungTen(t, h[cT]); })[0]; if (n && hang[n] === undefined) hang[n] = r; });
  var dau = Math.min.apply(null, Object.keys(hang).map(function (n) { return hang[n]; })), W = v[rT].length, cN = W, cW = -1;
  if (dau === Infinity) return ra;
  for (var c = cT + 1; c < W; c++) for (var r = 0; r < dau; r++) { if (/^nhận xét/i.test(v[r][c]) && cN === W) cN = c; if (/^BTVN web/i.test(v[r][c]) && cW < 0) cW = c; }
  var lay = function (c) { var d = {}; Object.keys(hang).forEach(function (n) { var x = v[hang[n]][c].trim(); if (/^\d+([.,]\d+)?$/.test(x)) d[n] = String(Math.round(Number(x.replace(',', '.')) * 100) / 100); }); return d; };
  for (c = cT + 1; c < Math.min(cN, cW < 0 ? W : cW); c++) {
    var t = '';
    for (r = rT + 1; r < dau && !t; r++) if (v[r][c].trim() && !((gop[(r + 1) + ',' + (c + 1)] || [1, 1])[1] > 1)) t = v[r][c].split('\n')[0].trim();
    if (!t || /\(web\)|\.\.\.|…|^link|(^|\s)TB(\s|$)/i.test(t)) continue;
    var d = lay(c); if (Object.keys(d).length && !ra.gv.some(function (x) { return x.ten === t; })) ra.gv.push({ ten: t, d: d });
  }
  if (cW >= 0) for (r = 0; r < dau; r++) if (/^TB BTVN/i.test(v[r][cW])) { for (c = cW + 1; c < W; c++) if (v[r][c].trim() && !/^#/.test(v[r][c])) ra.web.push({ ten: v[r][c].trim(), d: lay(c) }); break; }
  return ra;
}
// Các cột điểm của buổi: bài web đã giao buổi trước, rồi cột GV chọn (tt.cotDiem). Cột GV vừa ghi thêm sau lần lưu gần nhất thì tự chọn.
// biet: tên các cột đã có ở những lần lưu trước (null: lớp chưa lưu buổi nào).
function cotDiem(f, l, iso, ten, tt, biet) {
  var b = bangDiem(f, iso, ten), cach = (new Date(homNay()) - new Date(iso)) / 864e5;
  if (BAN_THU && l.that) try { b.web = bangDiem(SpreadsheetApp.openById(l.that), iso, ten).web; } catch (e) {}
  var chon = (tt.cotDiem || []).filter(function (x) { return b.gv.some(function (y) { return y.ten === x; }); });
  if (biet && cach >= 0 && cach <= 3) b.gv.forEach(function (x) { if (biet.indexOf(x.ten) < 0 && chon.indexOf(x.ten) < 0) chon.push(x.ten); });
  // Bài test phiếu GV chọn Trả điểm buổi sau: chưa đủ điểm thì cột đó chưa vào bảng nhận xét.
  Object.keys(tt.diemPhieu || {}).forEach(function (t) { if (tt.diemPhieu[t] === 's') chon = chon.filter(function (x) { return soUnit(x) !== soUnit(t) || !thieuDiem(b, t, ten, tt.hs); }); });
  tt.cotDiem = chon;
  var web = []; if (!tt.khongBT) (tt.web || []).forEach(function (x) { var y = b.web.filter(function (z) { return tenCot(z.ten) === tenCot(x); })[0]; if (y && web.indexOf(y) < 0) { y.lai = /^Làm lại/i.test(x); web.push(y); } });
  var nx = {}; if (web.length) try { nx = nxDiem(l, web, ten); } catch (e) { nx = {}; }
  return { gv: b.gv, web: web, nx: nx, gid: b.gid };
}
// Bài t còn thiếu điểm của ai (bỏ HS vắng): mảng tên, 0 là đủ, null là chưa có cột.
function thieuDiem(b, t, ten, hs) {
  var c = b.gv.filter(function (y) { return soUnit(y.ten) === soUnit(t); })[0]; if (!c) return [null];
  var con = ten.filter(function (n) { return !vang((hs || {})[n] || {}) && c.d[n] === undefined; }); return con.length ? con : 0;
}
// Đọc lại điểm khi trang đang mở: GV vừa thêm cột bài phiếu, test ở sheet BẢNG ĐIỂM thì bảng, ảnh nhận xét tự có cột đó (cô dặn 29/12).
function xemDiem(k, ma, iso, ten, web, chon) {
  var l = quyen(k, ma, iso).l, f = SpreadsheetApp.openById(l.id), tt = { web: (web || []).map(String), cotDiem: (chon || []).map(String) };
  return cotDiem(f, l, iso, ten.map(String), tt, null);
}
// Điểm của 1 HS theo từng cột; chưa có thì "–".
/* ===== Nhận xét điểm bài web ===== */
// Dưới 9: nêu nội dung con sai nhiều (câu sai lần 1 đối chiếu sheet CÂU HỎI); dưới 8: thêm câu nhắc xem lại Kiến thức cần nắm; từ 9: khen chung. Bài giao làm lại đã nhận xét ở buổi chữa lần đầu nên không nhắc lại.
var NHAC_KT = 'Con nhớ xem lại "Kiến thức cần nắm" trên web lớp nhé!';
function nxDiem(l, bai, ten) {
  var moi = bai.filter(function (b) { return !b.lai; }), ra = {}; if (!moi.length || !l.khoi) return ra;
  var f = SpreadsheetApp.openById(tep('WEB')), sai = {}, ch = {}, s = f.getSheetByName('CÂU HỎI');
  dongTin(f, l.web, ten).forEach(function (x) { var m = /Sai câu\s*:([^\n]*)/i.exec(x.tin); if (m) sai[x.bai + '|' + x.hs] = m[1].match(/\d+(\.\d+)?/g) || []; });
  s.getRange(5, 1, Math.max(1, s.getLastRow() - 4), 7).getDisplayValues().forEach(function (r) { var k = r[0].split('|'); if (k[0] === l.khoi) (ch[tenCot(k[1])] = ch[tenCot(k[1])] || {})[r[2].trim()] = r; });
  ten.forEach(function (n) {
    var d = [], gioi = [], het = true, nhac = -1;
    moi.forEach(function (b) {
      if (b.d[n] === undefined) return;
      var diem = Number(b.d[n]), t = tenCot(b.ten), goc = 'Bài ' + b.ten.replace(/\s*\(web\)/i, '') + ': ', cau = [], k = Object.keys(sai).filter(function (y) { return y.split('|')[1] === n && tenCot(y.split('|')[0]) === t; })[0];
      if (diem >= 9) { gioi.push(goc.slice(4, -2)); if (diem < 10) het = false; return; }
      (k ? sai[k] : []).forEach(function (c) { var q = ch[t] || {}, r = q[c] || q[Object.keys(q).filter(function (y) { return y.indexOf(c + '.') === 0; })[0]]; if (r && cau.indexOf(r) < 0) cau.push(r); });
      var y = noiDungSai(cau); if (y) d.push(goc + 'con cần rút kinh nghiệm phần ' + y + '.');
      if (diem < 8) { if (!y) d.push(goc + 'con cần ôn lại kiến thức của bài.'); nhac = d.length - 1; }
    });
    if (nhac >= 0) d[nhac] += ' ' + NHAC_KT;
    if (gioi.length) d.unshift('Bài ' + gioi.join(', ') + ': ' + (het ? 'con làm đúng tất cả các câu, nắm rất chắc kiến thức.' : 'con làm bài rất tốt, nắm chắc kiến thức.'));
    if (d.length) ra[n] = d.join('\n');
  });
  return ra;
}
// Tối đa 2 nội dung sai nhiều nhất; bằng nhau thì ưu tiên nội dung cụ thể hơn "từ vựng", "đọc hiểu". Từ vựng kèm vài từ con sai.
function noiDungSai(cau) {
  var dem = {}, thu = [], chung = ['đọc hiểu', 'nghe hiểu', 'từ vựng'];
  cau.forEach(function (r) { var k = noiDungCau(r[3], r[4], r[5], r[6]); if (!dem[k]) { dem[k] = []; thu.push(k); } dem[k].push(r); });
  var chon = thu.slice().sort(function (a, b) { return dem[b].length - dem[a].length || chung.indexOf(a) - chung.indexOf(b) || thu.indexOf(a) - thu.indexOf(b); }).slice(0, 2);
  return chon.map(function (k) {
    var tu = k === 'từ vựng' ? dem[k].map(function (r) { return r[5].replace(/[.?!]+$/, '').trim(); }).filter(function (x) { return /^[a-z’' -]+$/i.test(x) && !/^(no|yes|it|he|she|i|they|we|you)\b/i.test(x) && x.split(' ').length < 4; }).slice(0, 3) : [];
    return k + (tu.length ? ' (' + tu.join(', ') + ')' : '');
  }).join(' và ');
}
// Nội dung kiến thức của 1 câu, lấy từ sheet CÂU HỎI (dạng bài, câu hỏi, đáp án, kiến thức cần chữa).
function noiDungCau(dang, hoi, dap, kt) {
  dang = String(dang || ''); hoi = String(hoi || ''); dap = String(dap || ''); kt = String(kt || '').replace(/’/g, "'");
  if (/phát âm/i.test(dang)) return /-ed\b|(^|[^a-z])ed đọc/i.test(kt) ? 'cách đọc đuôi -ed' : /(^|[\s–,;.(])-?e?s( |\/-?e?s )đọc/i.test(kt) ? 'cách đọc đuôi -s, -es' : 'phát âm';
  if (/trọng âm/i.test(dang)) return 'trọng âm';
  if (/đọc hiểu/i.test(dang)) return 'đọc hiểu';
  if (/^nghe/i.test(dang)) return 'nghe hiểu';
  var L = [
    ['câu so sánh', /so sánh|than\b|\bas \.\.\. as|as … as/i],
    ['thì hiện tại hoàn thành', /hiện tại hoàn thành/i], ['thì hiện tại tiếp diễn', /tiếp diễn|đang diễn ra|be \+ V-?ing|(am|is|are) \+ V-?ing/i],
    ['thì quá khứ đơn', /quá khứ|\bdid(n't)?\b/i], ['thì tương lai đơn', /tương lai đơn|will \+|\bwill\b|won't/i],
    ['thì hiện tại đơn', /hiện tại đơn|thói quen|sự thật hiển nhiên|(\bs?he|\bit|số ít|chủ ngữ [^→.]*?)\)? *→[^.]*(thêm -?e?s\b|\bhas\b|\bdoes\b)|thêm -?e?s\b|\bdo(es)?n't \+|sau (do|does|doesn't|don't) /i],
    ['trạng từ chỉ tần suất', /tần suất|\b(always|usually|often|rarely|never) (\(|đứng|=)/i],
    ['câu điều kiện', /điều kiện loại|câu điều kiện/i],
    ['động từ khuyết thiếu (can, should, must…)', /khuyết thiếu|(should|must|can|could|may|might|have to|need to|ought to)(n't|not)? *(\/ *\w+(n't)? *)?\+|lời khuyên|cấm đoán|bắt buộc|sau (can|should|must)/i],
    ['dạng động từ (V-ing, to V)', /\+ *(sb )?(to V|V-?ing)|V-?ing|\+ to \+? ?V/i],
    ['giới từ', /giới từ|dùng (in|on|at|from|to|by) |^(in|on|at|by|from|next to|behind|between|under|near|opposite|in front of)\b/i],
    ['từ chỉ số lượng (some, any, much, many…)', /\b(some|any|much|many|a lot of|lots of|(a )?few|(a )?little|how (much|many))\b|đếm được/i],
    ['mạo từ a, an, the', /mạo từ|\b(an?|the) \+|dùng (an?|the) /i],
    ['There is, There are', /\bthere (is|are|isn't|aren't)|\b(is|are) there\b/i],
    ['đại từ, tính từ sở hữu', /đại từ|sở hữu/i],
    ['từ loại (danh từ, động từ, tính từ, trạng từ)', /cần (một )?(danh|động|tính|trạng) từ|(danh|tính|trạng) từ (bổ nghĩa|của|đứng)|từ loại|tính từ sau|cụm danh từ|(danh|động|tính|trạng) từ:/i],
    ['từ nối (and, but, because, so…)', /từ nối|liên từ|chỉ (nguyên nhân|lí do|lý do|kết quả)|đối lập|\b(because|although|however|but|so) \(/i],
    ['*cn', /chủ ngữ|→ (dùng )?(am|is|are)\b/i],
    ['câu hỏi, câu trả lời', /^hỏi |hỏi (về|giờ|thời gian|tên|nơi|nghề|thứ|khả năng|số|ngày|giá|cách|người|đồ)|câu hỏi|từ để hỏi|trả lời/i]
  ], tot = null, vi = 1e9;
  if (/correct form of the word|word in brackets/i.test(hoi)) return 'từ loại (danh từ, động từ, tính từ, trạng từ)';
  if (/\b(sign|notice)\b/i.test(hoi) && !/____/.test(hoi) || /^biển báo/i.test(kt)) return 'đọc hiểu biển báo, thông báo';
  if (/same meaning|rewrite/i.test(hoi)) return 'viết lại câu';
  var D = dap.trim().toLowerCase().replace(/’/g, "'"), K = [
    [/^(in|on|at|from|to|by|with|for|of|about|into|under|behind|near|next to|between|opposite|in front of|after|before|up|out)$/, 'giới từ'],
    [/^(and|but|or|so|because|although|though|however|so that|such as)$/, 'từ nối (and, but, because, so…)'],
    [/^(what|where|when|who|which|why|how|how (often|far|long|old|much|many)|what time)$/, 'từ để hỏi (What, When, Where, How…)'],
    [/^(some|any|much|many|a lot of|lots of|few|little|a few|a little)$/, 'từ chỉ số lượng (some, any, much, many…)'], [/^(a|an|the)$/, 'mạo từ a, an, the'],
    [/^(always|usually|often|sometimes|rarely|never|hardly ever)$/, 'trạng từ chỉ tần suất'],
    [/^(can|can't|cannot|could|should|shouldn't|must|mustn't|may|might|have to|has to|need to|don't need to)$/, 'động từ khuyết thiếu (can, should, must…)']
  ];
  if (/sentences in the correct order|^[a-f]( – [a-f])+$/i.test(hoi + '\n' + dap) || /^[a-f]( – [a-f])+$/i.test(D)) return 'sắp xếp câu thành đoạn, hội thoại';
  if (/thiếu chữ/i.test(kt)) return 'chính tả';
  if (/used to \+/i.test(kt)) return 'cấu trúc used to';
  if (/^if \+/i.test(kt)) return 'câu điều kiện';
  if (/\bthan\b|\bas \S+ as\b|\bthe (most \w+|\w{2,}est)\b/.test(D)) return 'câu so sánh';
  if (/^(there (is|are|isn't|aren't)|(is|are) there)\b/.test(D)) return 'There is, There are';
  if (/^(am|is|are|isn't|aren't) (not )?\w+ing\b/.test(D)) return 'thì hiện tại tiếp diễn';
  if (/^(do|does|don't|doesn't)$/.test(D)) return 'thì hiện tại đơn';
  for (var j = 0; j < K.length; j++) if (K[j][0].test(D)) return K[j][1];
  L.forEach(function (x) { var i = kt.search(x[1]); if (i >= 0 && i < vi) { vi = i; tot = x[0]; } });
  if (tot === '*cn') return /^(am|is|are|isn't|aren't|am not)$/.test(D) ? 'động từ to be (am, is, are)' : /ing$/.test(D) ? 'dạng động từ (V-ing, to V)' : 'thì hiện tại đơn';
  if (tot) return tot;
  if (/sắp xếp|xếp câu/i.test(dang)) return 'sắp xếp từ thành câu';
  if (/____/.test(hoi) && /\+ (V|N|O|adj|danh từ|tính từ)\b/.test(kt)) return 'cấu trúc câu';
  if (/viết/i.test(dang)) return D.split(/\s+/).length < 4 ? 'viết từ vựng' : / \/ /.test(hoi) ? 'viết câu từ gợi ý' : 'viết lại câu';
  return 'từ vựng';
}
function chuDiem(diem, chon, ten) {
  var cot = diem.web.concat(diem.gv.filter(function (x) { return (chon || []).indexOf(x.ten) >= 0; })), a = cot.map(function (x) { return x.d[ten] || '–'; });
  return { ten: cot.map(function (x) { return x.ten; }), a: a };
}

/* ===== Sổ buổi học: nơi lưu duy nhất của điểm danh, BTVN, nhận xét ===== */
var TEN_SO = 'SỔ BUỔI HỌC', CA_LOP = 'CẢ LỚP', COT_SO = ['Ngày', 'Buổi', 'Học sinh', 'Điểm danh', 'BTVN', 'Nhận xét', 'Người ghi', 'Lưu lúc', 'Dữ liệu web'];
// Mỗi buổi: 1 dòng CẢ LỚP (HS nghỉ, HS thiếu bài; sheet BÁO CÁO lấy bằng công thức) và mỗi HS 1 dòng. Cột cuối (ẩn) là các nút đã chọn.
function moSo(f) {
  var s = f.getSheetByName(TEN_SO); if (s) return s;
  s = f.insertSheet(TEN_SO, f.getSheets().length); s.appendRow(COT_SO); s.setFrozenRows(1);
  s.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#0F4C81').setFontColor('#FFFFFF');
  [90, 50, 160, 160, 300, 460, 100, 130].forEach(function (w, i) { s.setColumnWidth(i + 1, w); }); s.hideColumns(9);
  s.protect().setDescription('Web quản lý lớp học tự ghi, sửa trên web').setWarningOnly(true);
  return s;
}
// { s, cuoi: dòng cuối, buoi: { iso: { r: dòng CẢ LỚP, hang: { tên HS: dòng }, tt } }, cot: các cột điểm đã biết hoặc null }
function docSo(f) {
  var s = f.getSheetByName(TEN_SO), n = s ? s.getLastRow() : 1, ra = { s: s, cuoi: n, buoi: {}, cot: null }; if (n < 2) return ra;
  s.getRange(2, 1, n - 1, 9).getValues().forEach(function (x, i) {
    if (!(x[0] instanceof Date) || !x[8]) return;
    var iso = ngayISO(x[0], f), b = ra.buoi[iso] = ra.buoi[iso] || { r: 0, hang: {}, tt: { hs: {}, bai: [], buCu: '' } }, d = JSON.parse(x[8]);
    if (x[2] !== CA_LOP) { b.hang[x[2]] = i + 2; b.tt.hs[x[2]] = d; return; }
    b.r = i + 2; Object.keys(d).forEach(function (k) { b.tt[k] = d[k]; }); ra.cot = (ra.cot || []).concat(d.cotCo || []);
  });
  Object.keys(ra.buoi).forEach(function (i) { if (!ra.buoi[i].r) delete ra.buoi[i]; });
  return ra;
}
// Lý do vắng không ghi thành chữ trong sổ, chỉ có trong tin báo Ms. Tú.
function dongHS(t, o, tt) {
  return [vang(t) ? 'Vắng' : muonTinh(t) ? 'Đi muộn ' + parseInt(t.phut, 10) + "'" : t.dd ? 'Có mặt' : '',
    tt.khongBT || !t.bt ? '' : { du: 'Đủ', thieu: 'Làm thiếu', chua: 'Chưa làm' }[t.bt] + (t.bt === 'thieu' && (t.thieu || []).length ? ': ' + t.thieu.join(', ') : '') + (t.bs ? ' (đã bổ sung tại lớp)' : ''), soanNX(t, o.haiDong).join('\n')];
}
// Ghi cả buổi vào sổ, trả về số dòng CẢ LỚP.
function ghiSo(f, o, tt, ngay, nguoi) {
  var so = docSo(f), s = moSo(f), b = so.buoi[o.iso] || { r: 0, hang: {} }, n = Math.max(so.cuoi, 1), ten = o.hs.map(function (h) { return h.ten; }), luc = new Date(), chung = {};
  Object.keys(tt).forEach(function (k) { if (k !== 'hs') chung[k] = tt[k]; }); chung.cotCo = o.diem.gv.map(function (x) { return x.ten; });
  var so0 = function (x) { return x === '0' ? 0 : x; };
  var dong = [[b.r || ++n, [ngay, o.buoi, CA_LOP, so0(tenVang(tt, ten) || '0'), so0(soanBT(tt, ten, 'noibo').join('\n')), '', nguoi, luc, JSON.stringify(chung)]]].concat(ten.map(function (t) { return [b.hang[t] || ++n, [ngay, o.buoi, t].concat(dongHS(tt.hs[t] || {}, o, tt), [nguoi, luc, JSON.stringify(tt.hs[t] || {})])]; }));
  // Các dòng của 1 buổi thường nằm liền nhau: ghi 1 lần cho nhanh.
  var lien = dong.every(function (x, i) { return x[0] === dong[0][0] + i; }), dai = function (x) { return x[1]; };
  (lien ? [[dong[0][0], dong.map(dai)]] : dong.map(function (x) { return [x[0], [x[1]]]; })).forEach(function (k) {
    s.getRange(k[0], 4, k[1].length, 3).setNumberFormat('@'); s.getRange(k[0], 1, k[1].length, 1).setNumberFormat('dd/mm/yyyy'); s.getRange(k[0], 1, k[1].length, 9).setValues(k[1]).setVerticalAlignment('top').setWrap(true);
  });
  s.getRange(dong[0][0], 1, 1, 8).setBackground('#E3EDF7').setFontWeight('bold');
  return dong[0][0];
}
function giuCu(sao) { if (!sao.length) return; var s = nhatKy().getSheetByName('NỘI DUNG CŨ'); s.getRange(s.getLastRow() + 1, 1, sao.length, 6).setValues(sao); }

/* ===== Mở 1 buổi ===== */
function moBuoi(k, ma, iso) { var q = quyen(k, ma, iso); if (q.cover) iso = q.cover; chuyen(q.l); return ganQuyen(docBuoi(SpreadsheetApp.openById(q.l.id), q.l, iso), k, ma); }
function ganQuyen(b, k, ma) {
  var q = quyen(k, ma, b.iso); if (q.cover && b.iso !== q.cover) throw new Error('Lớp ' + ma + ' không có buổi học hôm nay.');
  b.taiLieu = taiLieu(ma, b.iso); b.thu = BAN_THU; b.vt = q.vt; b.ghi = mucGhi(q, b.iso);
  if (q.cover) { b.cover = true; b.link = ''; b.cacBuoi = b.cacBuoi.filter(function (x) { return x.iso === b.iso; }); }
  return b;
}
function chonBuoi(ds, iso) {
  var hn = homNay(), cu = ds.filter(function (b) { return b.iso <= hn; }).pop(), cach = function (b) { return Math.round((new Date(hn) - new Date(b.iso)) / 864e5); };
  return (iso && ds.filter(function (b) { return b.iso === iso; })[0]) || (cu && cach(cu) <= 1 ? cu : ds.filter(function (b) { return b.iso > hn; })[0] || cu);
}
// Ghi chú ở DANH SÁCH: "chỉ học thứ 7", "học lại từ 27/12/2026", "nghỉ hẳn".
function coLich(note, iso) {
  note = String(note || ''); var m = note.match(/học (?:lại )?từ (?:ngày )?(\d{1,2})\/(\d{1,2})\/(\d{4})/i), hai = function (x) { return ('0' + x).slice(-2); };
  if (/nghỉ hẳn/i.test(note) || m && iso < m[3] + '-' + hai(m[2]) + '-' + hai(m[1])) return false;
  return !/chỉ học/i.test(note) || new RegExp('chỉ học[^;(]*' + ['(chủ nhật|cn)', 'thứ (hai|2)', 'thứ (ba|3)', 'thứ (tư|4)', 'thứ (năm|5)', 'thứ (sáu|6)', 'thứ (bảy|7)'][thuCua(iso)], 'i').test(note);
}
// Buổi đã giao bài để chữa ở buổi b (cô dặn 29/12 18h30). 2 buổi liền nhau cùng ôn thi học kì: lấy buổi ôn liền trước.
// Còn lại lấy buổi gần nhất cùng giáo trình (Movers G3; S1H: thứ 3 Grammar for Kids, thứ 5 Global Success tới 5/1/2027). Lớp học 1 giáo trình thì đó là buổi liền trước.
function onHK(nd) { return /(ôn tập|ôn thi|ôn luyện|kiểm tra).{0,12}(học k|hk|cuối k|giữa k|k[ìỳ] )/i.test(String(nd || '').split('\n').filter(function (x) { return x.trim(); }).slice(0, 2).join(' ')); }
function giaoTrinh(b, l) { var m = String(b.v[b.c.nd - 1]).slice(0, 80).match(/(global success)|(grammar for kids)|(kid.?s box)/i); if (m) return m[1] ? 'gs' : m[2] ? 'gfk' : 'kb'; var t = ((l.ct || {})[thuCua(b.iso)] || {}).ten || ''; return /^global/i.test(t) ? 'gs' : /^grammar/i.test(t) ? 'gfk' : /^kid/i.test(t) ? 'kb' : ''; }
function buoiGiao(ds, b, l) {
  var i = ds.indexOf(b), t = ds[i - 1], nd = function (y) { return y.v[y.c.nd - 1]; };
  if (!t || onHK(nd(b)) && onHK(nd(t))) return t;
  for (var j = i - 1; j >= 0 && (new Date(b.iso) - new Date(ds[j].iso)) / 864e5 <= 28; j--) if (giaoTrinh(ds[j], l) === giaoTrinh(b, l)) return ds[j];
}
// Bài phiếu, sách của 1 buổi gộp thành 1 nút; mỗi bài web 1 nút riêng.
function gopPhieu(a, web) { var w = a.filter(function (x) { return web.indexOf(x) >= 0; }), p = a.filter(function (x) { return web.indexOf(x) < 0; }); return w.concat(p.length > 1 ? [p.join('; ')] : p); }
function btBuoiTruoc(truoc, l) {
  if (!truoc) return '';
  var t = truoc; if (BAN_THU && l.that) try { t = cacBuoi(SpreadsheetApp.openById(l.that)).filter(function (x) { return x.iso === truoc.iso; })[0] || truoc; } catch (e) {}
  return String(t.v[t.c.bt - 1]).trim();
}
// san: kết quả docBuoi vừa đọc trong cùng lần lưu, dùng lại phần không đổi cho nhanh.
// Giờ nhắc chuyển NOTED sang DONE / NOT DONE: 75 phút sau giờ vào học (còn 15 phút là tan).
function gioCuoi(l, iso) { var t = thuCua(iso), g = ((l.ct || {})[t] || {}).gio || (GIO[l.ma] || {})[t]; if (!g) return ''; var p = phutCua(g) + 75; return ('0' + Math.floor(p / 60)).slice(-2) + ':' + ('0' + p % 60).slice(-2); }
function docBuoi(f, l, iso, san) {
  var ds = cacBuoi(f), b = chonBuoi(ds, iso);
  if (!b) throw new Error('Không thấy buổi học nào trong sheet BÁO CÁO của lớp ' + l.ma + '.');
  var truoc = buoiGiao(ds, b, l), sau = onHK(b.v[b.c.nd - 1]) ? ds.slice(ds.indexOf(b) + 1, ds.indexOf(b) + 7).filter(function (y) { return buoiGiao(ds, y, l) === b; })[0] : null, dl = docDanhSach(f), lo = [], so = docSo(f), ten = dl.filter(function (d) { return coLich(d.note, b.iso); }).map(function (d) { return d.ten; });
  if (!dl.length) lo.push('Chưa thấy sheet DANH SÁCH của lớp này.');
  var tt = so.buoi[b.iso] ? so.buoi[b.iso].tt : null, moi = !tt, x = b.v, c = b.c, goiY = null;
  if (!tt) {
    tt = { hs: {}, bai: [], buCu: '' };
    var g = docCotThieu(x[c.thieu - 1], ten);
    if (g.co) { tt.bai = g.bai.filter(function (t, i, a) { return a.indexOf(t) === i; }); tt.buCu = g.bu.join('\n'); tt.hs = g.hs; }
    String(c.note ? x[c.note - 1] : '').split('\n').forEach(function (y) { var m = y.match(/khen[^:]*BTVN[^:]*:(.*)$/i); if (m && !/\.\.\./.test(m[1])) m[1].split(',').forEach(function (t) { var n = ten.filter(function (y) { return cungTen(y, t); })[0]; if (n && !(tt.hs[n] || {}).bt) (tt.hs[n] = tt.hs[n] || {}).bt = 'du'; }); });
    if (g.khac.length) tt.btKhac = g.khac.join('\n');
    if (/[a-zà-ỹ]/i.test(String(x[c.nghi - 1]))) String(x[c.nghi - 1]).split(/[,;\n](?![^(]*\))/).forEach(function (t) { var n = ten.filter(function (y) { return cungTen(y, t); })[0]; if (n) { var h = tt.hs[n] = tt.hs[n] || {}; h.dd = 'vang'; if (/có phép|\(P\)/i.test(t)) h.ld = 'p'; } else if (/[a-zà-ỹ]/i.test(t)) (tt.nghiKhac = tt.nghiKhac || []).push(t.trim()); });
  }
  // Ô BTVN buổi trước có tên bài thì buổi này không thể là "không giao bài". l.that: bản thử đọc ô này từ file thật (chỉ đọc).
  var dsWeb = san ? san.dsWeb : dsTenWeb(l.khoi), btTruoc = san ? san.btTruoc : chuanTen(btBuoiTruoc(truoc, l), l.khoi, dsWeb).chu, coBai = !!btTruoc && btTruoc !== '0' && tachBai(btTruoc).length > 0, chot = daChot(b.iso, ((l.ct || {})[thuCua(b.iso)] || {}).gio);
  if (coBai && !chot) tt.khongBT = false;
  if (l.web && !tt.khongBT) { if (san && san.goiY) goiY = san.goiY; else try { goiY = docThongKe(l.web, b.iso, ten, daBoSung(so, ds, ten)); } catch (e) { lo.push('Chưa đọc được file Thống kê BTVN: ' + e.message); } }
  if (goiY) goiY.phieu = goiY.bai.length && truoc ? gopPhieu(baiPhieu(btTruoc, goiY.bai.map(function (x) { return x.ten; })), []) : [];
  tt.web = goiY && goiY.bai.length ? goiY.bai.map(function (x) { return x.ten; }) : baiWebChu(btTruoc);
  // Ghi sẵn mọi bài đã giao buổi trước (bài web, bài phiếu, sách), để GV và TA chỉ cần tick.
  var web = goiY ? goiY.bai.map(function (x) { return x.ten; }) : [], giao = web.length ? goiY.phieu : truoc ? gopPhieu(tachBai(btTruoc), baiWebChu(btTruoc)) : [];
  if (moi && web.length) tt.bai = web.concat(tt.bai.filter(function (x) { return !web.some(function (y) { return boDau(y) === boDau(x); }); }));
  if (!tt.bai.length) tt.bai = giao.slice();
  else if (moi) giao.forEach(function (x) { if (!tt.bai.some(function (y) { return boDau(y).indexOf(boDau(x)) >= 0 || boDau(x).indexOf(boDau(y)) >= 0; })) tt.bai.push(x); });
  // GV sửa ô BTVN buổi trước sau khi buổi này đã lưu: bài mới tự thêm, bài không còn giao tự bỏ. Bài người dùng tự thêm, tự bỏ thì giữ.
  var auto = web.concat(giao.filter(function (x) { return web.indexOf(x) < 0; })), cuA = tt.auto;
  if (!moi && !chot) {
    var bo = (cuA || []).filter(function (x) { return auto.indexOf(x) < 0; }), gan = function (x) { return tt.bai.some(function (y) { return boDau(y).indexOf(boDau(x)) >= 0 || boDau(x).indexOf(boDau(y)) >= 0; }); };
    tt.bai = tt.bai.filter(function (x) { return bo.indexOf(x) < 0; });
    auto.forEach(function (x) { if (cuA ? cuA.indexOf(x) < 0 && tt.bai.indexOf(x) < 0 : !gan(x)) tt.bai.push(x); });
    if (bo.length) Object.keys(tt.hs).forEach(function (n) { var t = tt.hs[n]; if (t.thieu) t.thieu = t.thieu.filter(function (x) { return bo.indexOf(x) < 0; }); });
  }
  tt.auto = auto;
  tt.lai = tt.bai.filter(function (x) { return !/^Làm lại/i.test(x) && new RegExp('lam lai (bai )?' + boDau(x).replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(?![0-9])').test(boDau(btTruoc)); });
  // Cột ghi chung "Bài trong sách/ phiếu": đổi về đúng tên bài đã giao.
  if (moi && tt.bai.indexOf(SACH) >= 0) {
    var ngoai = tt.bai.filter(function (x) { return x !== SACH && tt.web.indexOf(x) < 0; });
    if (ngoai.length) { tt.bai = tt.bai.filter(function (x) { return x !== SACH; }); Object.keys(tt.hs).forEach(function (n) { var t = tt.hs[n].thieu || [], j = t.indexOf(SACH); if (j >= 0) t.splice.apply(t, [j, 1].concat(ngoai.filter(function (b) { return t.indexOf(b) < 0; }))); }); }
  }
  if (moi && btTruoc === '0' && !tt.bai.length && !(goiY && goiY.bai.length)) tt.khongBT = true;
  var ct = (l.ct || {})[thuCua(b.iso)] || { ten: '', k: 'web' }, dau = String(x[c.nd - 1]).slice(0, 80), kieu = ct.k, tenCT = ct.ten;
  // Buổi xen kẽ giáo trình (S1H), buổi ôn thi (Movers G3, G23): theo tiêu đề nội dung buổi đó.
  if (kieu !== 'phonics') {
    var m = dau.match(/GLOBAL SUCCESS\s*\d*|GRAMMAR FOR KIDS\s*\d*|KID.?S BOX\s*\d*|ÔN THI HỌC K[ÌỲ]/i);
    if (m) tenCT = m[0].trim().toLowerCase().replace(/(^|\s)(?!for\b)(\S)/g, function (y) { return y.toUpperCase(); }).replace('Ôn Thi Học', 'Ôn thi học').replace(/ K([ìỳ])$/, ' k$1');
    kieu = goiY && goiY.bai.length || /https?:|\bweb/i.test(btTruoc) ? 'web' : btTruoc && btTruoc !== '0' && /trang|book/i.test(btTruoc) && ct.k === 'sach' ? 'sach' : ct.k;
  }
  var diem = { gv: [], web: [] }; try { if (san) diem = san.diem; else diem = cotDiem(f, l, b.iso, ten, tt, so.cot); } catch (e) { lo.push('Chưa đọc được sheet BẢNG ĐIỂM: ' + e.message); }
  var hs = ten.map(function (t) {
    var d = dl.filter(function (y) { return cungTen(y.ten, t); })[0] || {};
    tt.hs[t] = tt.hs[t] || {};
    return { ten: t, anh: d.anh || '', note: d.note || '' };
  });
  return {
    lop: l.ma, ct: tenCT, kieu: kieu, iso: b.iso, buoi: b.buoi, tong: Math.max.apply(null, ds.filter(function (y) { return y.s.getName() === b.s.getName(); }).map(function (y) { return y.buoi; })), diem: diem, haiDong: kieu === 'phonics', moi: moi, macDinh: (new Date(homNay()) - new Date(b.iso)) / 864e5 <= 3, chot: chot, coBai: coBai && auto.length > 0, btTruoc: btTruoc, giaoTu: truoc ? truoc.iso : '', sau: !sau ? '' : (ds.indexOf(sau) === ds.indexOf(b) + 1 ? '' : 'xa ') + sau.iso, khoi: l.khoi || '', dsWeb: dsWeb, link: f.getUrl(),
    cacBuoi: ds.map(function (y) { return { iso: y.iso, buoi: y.buoi, thu: THU[thuCua(y.iso)] }; }),
    luuY: CO_NOTE && c.note ? tachNote(x[c.note - 1]) : [], gioNhac: gioCuoi(l, b.iso), hanDD: hanDD(l, b.iso), noiDung: String(x[c.nd - 1]), btvn: String(x[c.bt - 1]), hs: hs, tt: tt, goiY: goiY, mau: san ? san.mau : docMau(f), lo: lo
  };
}

// Kết quả bài web đã lưu thì chốt từ 30 phút sau giờ vào học; HS nộp muộn hơn không làm đổi báo cáo buổi đó.
function daChot(iso, gio) { return Date.now() > new Date(iso + 'T' + (gio || '23:29') + ':00+07:00').getTime() + 18e5; }

/* ===== Lưu ===== */
// Tin điểm danh gửi Ms. Tú: TA chốt thì web lưu sẵn ở sheet này, Claude gửi từ Zalo trung tâm rồi ghi "Đã gửi" ở cột Trạng thái. Sửa điểm danh sau khi đã gửi thì thêm dòng mới.
var TEN_TIN = 'TIN ĐIỂM DANH';
function luuTinDD(ma, iso, o) {
  if (!o.tt.daDD) return;
  var s = soTin();
  var chu = tinDD(o.tt, o.hs.map(function (h) { return h.ten; }), 'Điểm danh lớp ' + ma + ', ' + THU[thuCua(iso)] + ' ' + iso.split('-').reverse().slice(0, 2).join('/') + ':'), n = s.getLastRow(), dong = 0, cu = '', tt = '';
  if (n > 1) s.getRange(2, 1, n - 1, 6).getValues().forEach(function (x, i) { if (x[1] === ma && String(x[2]) === 'ngày ' + iso && laTinDD(x)) { dong = i + 2; cu = String(x[3]); tt = String(x[4]); } });
  if (n > 1) s.getRange(2, 1, n - 1, 6).getValues().forEach(function (x, i) { if (x[1] === ma && String(x[2]) === 'ngày ' + iso && x[5] === LOAI_CHAM && /^chờ gửi/i.test(x[4])) s.getRange(i + 2, 5).setValue('Không gửi, lớp đã chốt'); });
  if (dong && cu === chu) return;
  var moi = [new Date(), ma, 'ngày ' + iso, chu, dong && /đã gửi/i.test(tt) ? 'Chờ gửi lại' : 'Chờ gửi', 'Điểm danh'];
  if (dong && !/đã gửi/i.test(tt)) s.getRange(dong, 1, 1, 6).setValues([moi]); else s.appendRow(moi);
}
// GV bấm Lưu và gửi (cô dặn 29/12 19h43): lưu tin báo cáo, nhận xét vào sheet này. Claude soạn, cô duyệt rồi mới gửi PH. GV sửa sau khi gửi thì tin chờ GV bấm Lưu và gửi lại.
var TEN_BC = 'TIN BÁO CÁO PH', COT_BC = ['Giờ ghi', 'Lớp', 'Ngày', 'Buổi', 'Tin báo cáo gửi nhóm lớp', 'Nhận xét từng HS', 'HS nghỉ', 'Phần đã chữa, luyện tại lớp', 'Người gửi', 'Trạng thái'];
function dongBC(o) {
  var ten = o.hs.map(function (h) { return h.ten; }), x = o.cacBuoi.filter(function (y) { return y.iso === o.iso; })[0];
  return ["'" + o.buoi + '/' + o.tong, soanTin({ iso: o.iso, buoi: o.buoi, tong: o.tong, thu: x ? x.thu : THU[thuCua(o.iso)], noiDung: o.noiDung, btvn: o.btvn, sau: o.sau }, o.tt, ten).join('\n'),
    ten.map(function (t) { var d = chuDiem(o.diem, o.tt.cotDiem, t); return t + (d.ten.length ? ' (' + d.ten.map(function (y, i) { return y + ': ' + d.a[i]; }).join('; ') + ')' : '') + ':\n' + soanNX(o.tt.hs[t] || {}, o.haiDong).join('\n'); }).join('\n\n'),
    tenVang(o.tt, ten), String(o.noiDung).split('\n').filter(function (y) { return /chữa|luyện|làm/i.test(y) && !conCho(y); }).join('\n')];
}
function luuTinBC(ma, o, nguoi, gui) {
  var nk = nhatKy(), s = nk.getSheetByName(TEN_BC); if (!s && !gui) return; if (!s) { s = nk.insertSheet(TEN_BC); s.appendRow(COT_BC); s.setFrozenRows(1); }
  var n = s.getLastRow(), dong = 0, tt = ''; if (n > 1) s.getRange(2, 1, n - 1, 10).getValues().forEach(function (x, i) { if (x[1] === ma && x[2] === 'ngày ' + o.iso) { dong = i + 2; tt = String(x[9]); } });
  var xong = /^(đã gửi|cô không gửi)/i.test(tt); if (!gui) { if (dong && !xong) s.getRange(dong, 10).setValue('GV đang sửa'); return; }
  var moi = [new Date(), ma, 'ngày ' + o.iso].concat(dongBC(o), [nguoi, dong && xong ? 'Chờ soạn lại' : 'Chờ soạn']);
  if (dong && !xong) s.getRange(dong, 1, 1, 10).setValues([moi]); else s.appendRow(moi);
}
// Chuyển buổi 29/12 GV, TA nhập lúc web còn ghi bản sao sang file thật, mỗi lớp 1 lần, ngay lần mở hoặc lưu đầu tiên. CHUYEN: { lớp: ID bản sao }.
var CHUYEN = {}, BUOI_CHUYEN = '2026-12-29';
function chuyen(l, daKhoa) {
  var p = PropertiesService.getScriptProperties(), o1 = 'CHUYEN|' + l.ma; if (BAN_THU || !CHUYEN[l.ma] || p.getProperty(o1)) return;
  var khoa = daKhoa ? null : LockService.getScriptLock(); if (khoa && !khoa.tryLock(25000)) throw new Error('Đang có người khác lưu, mở lại sau vài giây.');
  try {
    if (p.getProperty(o1)) return;
    var iso = BUOI_CHUYEN, cu = SpreadsheetApp.openById(CHUYEN[l.ma]), so = docSo(cu), b = so.buoi[iso], f = SpreadsheetApp.openById(l.id), sao = [], kq = 'không có dữ liệu';
    if (b && !docSo(f).buoi[iso]) {
      var o = docBuoi(f, l, iso), tt = b.tt, d = { hs: {}, bai: tt.bai, nguoi: String(so.s.getRange(b.r, 7).getValue()) }; if (o.iso !== iso) throw new Error('Không thấy buổi học trong file lớp.');
      o.hs.forEach(function (h) { d.hs[h.ten] = tt.hs[h.ten] = tt.hs[h.ten] || {}; }); o.tt = tt;
      ghiBuoi(f, o, tt, d, function (vt, x) { if (String(x).trim()) sao.push([new Date(), l.ma, iso, vt, String(x), 'chuyển từ bản sao']); }); giuCu(sao); SpreadsheetApp.flush(); kq = 'đã chép ' + o.hs.length + ' HS';
    }
    p.setProperty(o1, new Date().toISOString() + ' ' + kq); CacheService.getScriptCache().remove(ngan('th4') + '|' + l.ma + '|' + homNay());
  } finally { if (khoa) khoa.releaseLock(); }
}
function luuBuoi(k, ma, iso, d) { chiXem(); chanAdmin(k);
  var q = quyen(k, ma, iso), l = q.l, khoa = LockService.getScriptLock(); d = locGhi(d, mucGhi(q, iso)); d.nguoi = q.u.ten; var gui = !!d.gui && q.vt !== 'ta'; delete d.gui; if (d.noiDung !== undefined) d.noiDung = boKT(d.noiDung);
  if (!khoa.tryLock(25000)) throw new Error('Đang có người khác lưu, bấm Lưu lại sau vài giây.');
  try {
    chuyen(l, true); var f = SpreadsheetApp.openById(l.id), sao = [], o = docBuoi(f, l, iso); if (o.iso !== iso) throw new Error('Không thấy buổi học này trong sheet BÁO CÁO nữa, cần tải lại trang.');
    var bc = function () { return JSON.stringify(dongBC(o)); }, cu0 = o.tt.gui ? bc() : ''; gopThayDoi(o, d);
    if (d.noiDung !== undefined) o.noiDung = d.noiDung; if (d.btvn !== undefined) o.btvn = d.btvn;
    if (gui) o.tt.gui = { luc: gioNay() + ' ' + homNay().split('-').reverse().slice(0, 2).join('/'), nguoi: q.u.ten }; var sua = !gui && o.tt.gui && bc() !== cu0; if (sua) delete o.tt.gui;
    ghiBuoi(f, o, o.tt, d, function (vt, cu) { if (String(cu).trim()) sao.push([new Date(), l.ma, iso, vt, String(cu), d.nguoi]); }); giuCu(sao); if (iso === homNay()) try { luuTinDD(l.ma, iso, o); } catch (e) { console.error(e); }
    SpreadsheetApp.flush(); CacheService.getScriptCache().remove(ngan('th4') + '|' + l.ma + '|' + homNay());
    var b = docBuoi(f, l, iso, o); if (gui || sua) luuTinBC(l.ma, b, q.u.ten, gui); return ganQuyen(b, k, ma);
  } finally { khoa.releaseLock(); }
}
// Chép từ sheet g sang sheet s những ô khác nhau (chữ, công thức, định dạng chữ).
function traSheet(g, s) {
  var R = Math.min(200, Math.max(g.getLastRow(), s.getLastRow())), C = Math.min(26, Math.max(g.getLastColumn(), s.getLastColumn())), n = 0;
  [g, s].forEach(function (x) { if (x === s) { if (x.getMaxRows() < R) x.insertRowsAfter(x.getMaxRows(), R - x.getMaxRows()); if (x.getMaxColumns() < C) x.insertColumnsAfter(x.getMaxColumns(), C - x.getMaxColumns()); } });
  var Rg = Math.min(R, g.getMaxRows()), Cg = Math.min(C, g.getMaxColumns()), a = g.getRange(1, 1, Rg, Cg), b = s.getRange(1, 1, R, C), va = a.getValues(), fa = a.getFormulas(), da = a.getDisplayValues(), fb = b.getFormulas(), db = b.getDisplayValues();
  if (JSON.stringify(banDoGop(g)) !== JSON.stringify(banDoGop(s))) { b.breakApart(); var m = banDoGop(g); Object.keys(m).forEach(function (x) { var p = x.split(',').map(Number); if (p[0] + m[x][0] - 1 <= R && p[1] + m[x][1] - 1 <= C) s.getRange(p[0], p[1], m[x][0], m[x][1]).merge(); }); }
  for (var r = 0; r < R; r++) for (var c = 0; c < C; c++) {
    var f = (fa[r] || [])[c] || '', d = (da[r] || [])[c] || '';
    if (f ? f === fb[r][c] : !fb[r][c] && d === db[r][c]) continue;
    var o = s.getRange(r + 1, c + 1), t = f || !d ? null : g.getRange(r + 1, c + 1).getRichTextValue(); n++;
    if (f) o.setNumberFormat('General').setFormula(f); else if (!d) o.clearContent(); else if (t && t.getText() === d && typeof va[r][c] === 'string') o.setRichTextValue(t); else { o.setNumberFormat(g.getRange(r + 1, c + 1).getNumberFormat()); o.setValue(va[r][c]); }
  }
  return n;
}
function gopThayDoi(o, d) {
  var tt = o.tt;
  ['bai', 'buCu', 'buW', 'khongBT', 'daKT', 'daDD', 'cotDiem', 'diemPhieu', 'note'].forEach(function (x) { if (d[x] !== undefined) tt[x] = d[x]; });
  Object.keys(d.hs || {}).forEach(function (n) { if (!o.hs.some(function (h) { return h.ten === n; })) return; var h = tt.hs[n] = tt.hs[n] || {}; if (d.hs[n].dd !== undefined) { if (d.hs[n].dd !== 'vang') { delete h.ld; delete h.lyDo; } } Object.assign(h, d.hs[n]); });
  return tt;
}
function chuDD(t) {
  if (vang(t)) return t.ld === 'p' ? 'Vắng (P)' + (t.lyDo ? ': ' + t.lyDo : '') : t.ld === 'kll' ? 'Vắng (không liên lạc được)' : t.ld ? 'Vắng (không rõ nguyên nhân)' : 'Vắng';
  if (t.dd === 'muon') return muonTinh(t) ? 'Đi muộn ' + parseInt(t.phut, 10) + "'" : 'Có mặt';
  return t.dd === 'co' ? 'Có mặt' : '';
}
// Sheet BÁO CÁO chỉ nhận nội dung dạy, BTVN giao; 2 cột HS nghỉ, KHÔNG HOÀN THÀNH BT là công thức trỏ vào sổ, đặt khi lưu phần đó lần đầu.
function ghiBuoi(f, o, tt, d, luuCu) {
  var b = cacBuoi(f).filter(function (x) { return x.iso === o.iso; })[0], s = b.s, c = b.c, hd = d.hs || {};
  var doi = function (ks) { return Object.keys(hd).some(function (n) { return ks.some(function (k) { return hd[n][k] !== undefined; }); }); };
  var dBT = d.bai !== undefined || d.buCu !== undefined || d.khongBT !== undefined || doi(['bt', 'thieu', 'bs', 'gc']);
  var ghi = function (cot, chu) { if (!cot) return; var o1 = s.getRange(b.r, cot), cu = o1.getDisplayValue(); if (cu === chu) return; luuCu(s.getName() + '!' + o1.getA1Notation(), cu); ghiO(o1, chu); };
  if (d.noiDung !== undefined) ghi(c.nd, d.noiDung);
  if (d.btvn !== undefined) ghi(c.bt, d.btvn);
  // Tên bài không chắc là bài nào trên web: lưu ở sổ (tenLa) để Claude hỏi lại GV.
  if (o.khoi && o.kieu === 'web' && (d.noiDung !== undefined || d.btvn !== undefined)) { var nd1 = d.noiDung !== undefined ? d.noiDung : o.noiDung, bt1 = d.btvn !== undefined ? d.btvn : o.btvn; tt.tenLa = chuanND(nd1, bt1, o.khoi, o.dsWeb, tt.auto).la.concat(chuanTen(bt1, o.khoi, o.dsWeb).la).filter(function (x, i, a) { return a.indexOf(x) === i; }); }
  var r = ghiSo(f, o, tt, b.v[c.ngay - 1], d.nguoi), noi = function (cot, chu) {
    if (!cot) return; var o1 = s.getRange(b.r, cot), ct = "='" + TEN_SO + "'!" + chu + r, cu = o1.getDisplayValue(); if (o1.getFormula() === ct) return;
    luuCu(s.getName() + '!' + o1.getA1Notation(), cu); o1.setNumberFormat('General').setFormula(ct).setWrap(true);
  };
  if (doi(['dd'])) noi(c.nghi, 'D');
  if (dBT || tt.khongBT && c.thieu && !s.getRange(b.r, c.thieu).getDisplayValue().trim()) noi(c.thieu, 'E');
}
function sangZalo(chu) {
  var D = String(boChuaRo(boKT(chu))).split('\n').map(function (x) { return x.replace(/\s+$/, ''); }).filter(function (x) { return x.trim() && x.trim() !== '0' && !conCho(x); }).filter(function (x, i, a) { return !(dongTrong(x) && !/^\s*\+/.test(a[i + 1] || '')); }), ra = [''];
  D.forEach(function (x, i) { if (!i && !/^\s*[-–]/.test(x)) ra[0] = x.trim(); else ra.push(x.replace(/^\s*[-–]\s*/, '☘️ ')); });
  return ra;
}
// Đợt ôn thi học kì: nhắc HS làm bài cho buổi học liền tiếp theo (cô dặn 29/12 18h30). sau: ngày buổi chữa bài, chỉ có khi buổi này ôn học kì; có chữ "xa " khi buổi đó không liền sau.
function nhacSau(a, sau) {
  if (!sau || !a.some(function (x) { return x; })) return a;
  var xa = /^xa /.test(sau), p = sau.replace('xa ', '').split('-').map(Number); return a.concat(['⏰ HS cần làm bài tập này cho buổi học ' + (xa ? '' : 'liền tiếp theo: ') + ['Chủ nhật', 'thứ hai', 'thứ ba', 'thứ tư', 'thứ năm', 'thứ sáu', 'thứ bảy'][new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay()] + ', ' + p[2] + '/' + p[1] + '/' + p[0] + '.']);
}
// Tin báo cáo buổi học gửi nhóm Zalo lớp, mảng dòng. o: { iso, buoi, tong, thu, noiDung, btvn }.
function soanTin(o, tt, ten) {
  var p = o.iso.split('-'), ngay = ', ngày ' + p[2] + '/' + p[1] + '/' + p[0], ra = ['📌 BÁO CÁO BUỔI HỌC ' + (o.thu === 'Chủ nhật' ? o.thu : o.thu.toLowerCase()) + ngay], muc = function (dau, a) { if (ra.length > 1) ra.push(''); ra.push(dau + (a[0] ? ' ' + a[0] : '')); ra = ra.concat(a.slice(1)); };
  muc('📅 1. THỜI GIAN:', [o.thu + ngay + ' (buổi ' + ('0' + o.buoi).slice(-2) + '/' + o.tong + ')']);
  muc('✳️ 2. NGHỈ HỌC:', [tenVang(tt, ten) || '0']);
  muc('✳️ 3. NỘI DUNG:', sangZalo(o.noiDung));
  muc('✳️ 4. BÀI TẬP VỀ NHÀ:', String(o.btvn).trim() === '0' ? ['0'] : nhacSau(sangZalo(o.btvn), o.sau));
  muc('✳️ 5. TÌNH HÌNH LÀM BÀI VỀ NHÀ:', tt.khongBT ? ['0'] : [''].concat(soanBT(tt, ten, 'zalo').filter(Boolean)));
  muc('✳️ 6. NHẬN XÉT:', ['(xem ảnh)']);
  return ra;
}
// Ghi ô nhiều dòng: dòng không đổi giữ nguyên định dạng cũ, dòng mới in đậm phần đầu.
function ghiO(o, chu) {
  if (chu === '0' || !chu) { o.setValue(chu === '0' ? 0 : ''); return; }
  var cu = o.getRichTextValue(), dong = [], doan = [];
  if (cu) { var x = []; cu.getRuns().forEach(function (r) { r.getText().split('\n').forEach(function (t, i) { if (i) { dong.push(x); x = []; } if (t) x.push({ t: t, s: r.getTextStyle(), l: r.getLinkUrl() }); }); }); dong.push(x); }
  var tim = {}; dong.forEach(function (x) { tim[x.map(function (y) { return y.t; }).join('')] = x; });
  var kieu = function (mau, dam) { return SpreadsheetApp.newTextStyle().setBold(dam).setForegroundColor(mau).build(); }, vt = 0;
  chu.split('\n').forEach(function (t) {
    if (t && tim[t]) { var a = vt; tim[t].forEach(function (y) { doan.push([a, a + y.t.length, y.s, y.l]); a += y.t.length; }); }
    else if (t) {
      doan.push([vt, vt + t.length, kieu(DEN, false)]);
      var m = t.match(/^-\s*(CHƯA LÀM|LÀM THIẾU|CẦN LÀM BÙ|Đi muộn|Cô khen)[^:]*:/); if (m) doan.push([vt, vt + m[0].length, kieu(/khen/.test(m[1]) ? XANH : DO, true)]);
      var u = t.match(/https?:\/\/\S+/); if (u) { var w = u[0].replace(/[.,;)]+$/, ''); doan.push([vt + u.index, vt + u.index + w.length, null, w]); }
    }
    vt += t.length + 1;
  });
  var b = SpreadsheetApp.newRichTextValue().setText(chu);
  doan.forEach(function (x) { if (x[2]) b.setTextStyle(x[0], x[1], x[2]); if (x[3]) b.setLinkUrl(x[0], x[1], x[3]); });
  o.setRichTextValue(b.build()).setWrap(true);
}

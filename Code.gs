// THI ONLINE — Google Apps Script. Dán vào Tiện ích mở rộng > Apps Script của MỘT Google Sheet.
const OPEN = 'Đang mở', CLOSED = 'Đã đóng', GRACE = 90, CHUNK = 45000;

function sheet_(name, head, seed) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); if (seed) s.appendRow(seed); s.setFrozenRows(1); }
  return s;
}
const T_ = () => sheet_('GiaoVien', ['Tên giáo viên', 'Mã đăng nhập'], ['Giáo viên 1', Utilities.getUuid().slice(0, 8)]);
const E_ = () => sheet_('DeThi', ['Mã đề', 'Tiêu đề', 'Giáo viên', 'Ngày tạo', 'Trạng thái', 'Số phút', 'Dữ liệu 1', 'Dữ liệu 2', 'Dữ liệu 3', 'Dữ liệu 4', 'Dữ liệu 5', 'Dữ liệu 6']);
const R_ = () => sheet_('KetQua', ['Nộp lúc', 'Mã đề', 'Họ tên', 'Lớp', 'Tổng điểm', 'Phần I', 'Phần II', 'Phần III', 'Giây làm bài', 'Lần rời tab', 'Nộp trễ', 'Bài làm (JSON)']);

function doGet(e) {
  T_(); E_(); R_();
  const t = HtmlService.createTemplateFromFile('index');
  t.code = String((e && e.parameter && e.parameter.de) || '').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 20);
  return t.evaluate().setTitle('Phòng thi online')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------- tiện ích nội bộ (tên có dấu _ ở cuối thì trình duyệt không gọi trực tiếp được) ----------
function teacher_(key) {
  const k = String(key || '').trim();
  if (!k) throw new Error('Chưa nhập mã giáo viên.');
  const r = T_().getDataRange().getValues().slice(1).find(x => String(x[1]).trim() === k);
  if (!r) throw new Error('Mã giáo viên không đúng.');
  return String(r[0]);
}
function find_(code) {
  const v = E_().getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === code) return { i: i + 1, r: v[i] };
  return null;
}
function load_(row) { return JSON.parse(row.slice(6).filter(String).map(x => String(x).slice(1)).join('')); }
function pub_(c) { // bản gửi cho học sinh: KHÔNG có đáp án
  return {
    title: c.title, subtitle: c.subtitle || '', durationMinutes: c.durationMinutes,
    part1: c.part1.map(q => ({ q: q.q, options: q.options })),
    part2: c.part2.map(q => ({ stem: q.stem, items: q.items.map(x => ({ text: x.text })) })),
    part3: c.part3.map(q => ({ q: q.q, unit: q.unit || '' }))
  };
}
function check_(c) {
  const num = x => typeof x === 'number' && isFinite(x);
  if (!c || typeof c !== 'object' || Array.isArray(c)) throw new Error('Đề phải là JSON dạng { ... }.');
  if (!c.title) throw new Error('Thiếu "title".');
  ['part1', 'part2', 'part3'].forEach(k => { if (!Array.isArray(c[k])) throw new Error('Thiếu mảng "' + k + '".'); });
  if (!c.part1.length && !c.part2.length && !c.part3.length) throw new Error('Đề chưa có câu hỏi nào.');
  c.durationMinutes = num(c.durationMinutes) && c.durationMinutes > 0 ? c.durationMinutes : 45;
  c.part1.forEach((q, i) => {
    if (!q || !q.q || !Array.isArray(q.options) || q.options.length < 2 || q.options.length > 4 || !(q.ans >= 0 && q.ans < q.options.length && q.ans % 1 === 0))
      throw new Error('Phần I câu ' + (i + 1) + ': cần q, options (2–4 đáp án) và ans (0=A, 1=B, 2=C, 3=D).');
  });
  c.part2.forEach((q, i) => {
    if (!q || !q.stem || !Array.isArray(q.items) || q.items.length !== 4 || !q.items.every(x => x && x.text && typeof x.ans === 'boolean'))
      throw new Error('Phần II câu ' + (i + 1) + ': cần stem và đúng 4 ý {text, ans: true/false}.');
  });
  c.part3.forEach((q, i) => {
    if (!q || !q.q || !num(q.ans)) throw new Error('Phần III câu ' + (i + 1) + ': cần q và ans là SỐ (dấu chấm, ví dụ 108.2).');
  });
  c.reveal = c.reveal !== false; // "reveal": false => học sinh không xem được đáp án sau khi nộp
  return c;
}
function num_(raw) { // đọc đáp số HS nhập: 108,2 | 108.2 | -1/2 | "5 nghiệm" | "108,2 m"
  const s = String(raw == null ? '' : raw).normalize('NFC').trim().replace(/,/g, '.').replace(/[−–—]/g, '-');
  const t = s.replace(/\s+/g, '');
  if (!t) return NaN;
  if (/^[+-]?\d*\.?\d+$/.test(t)) return Number(t);
  const L = 'A-Za-z\\u00C0-\\u024F\\u1E00-\\u1EFF';
  const m = s.match(new RegExp('^([+-]?\\d+(?:\\.\\d+)?|[+-]?\\.\\d+)(?:\\s*/\\s*([+-]?\\d+(?:\\.\\d+)?))?\\s*([' + L + '°%][' + L + '°%²³/\\s.·]*)?$'));
  if (!m) return NaN;
  const a = Number(m[1]);
  return m[2] !== undefined ? (Number(m[2]) ? a / Number(m[2]) : NaN) : a;
}
function grade_(c, a) { // CHẤM ĐIỂM Ở SERVER
  const W2 = [0, 0.1, 0.25, 0.5, 1];
  let p1 = 0, p2 = 0, p3 = 0;
  const d1 = c.part1.map((q, i) => { const ok = !!a.p1 && a.p1[i] === q.ans; if (ok) p1 += 0.25; return { ok, ans: q.ans, exp: q.exp || '' }; });
  const d2 = c.part2.map((q, i) => { const u = (a.p2 && a.p2[i]) || {}; const n = q.items.filter((x, k) => u[k] === x.ans).length; p2 += W2[n]; return { n, ans: q.items.map(x => x.ans), exp: q.exp || '' }; });
  const d3 = c.part3.map((q, i) => { const v = num_(a.p3 && a.p3[i]); const ok = isFinite(v) && Math.abs(v - q.ans) <= (typeof q.tol === 'number' ? q.tol : 0.02); if (ok) p3 += 0.5; return { ok, ans: q.ans, unit: q.unit || '', exp: q.exp || '' }; });
  const r = x => Math.round(x * 100) / 100;
  return { p1: r(p1), p2: r(p2), p3: r(p3), total: r(p1 + p2 + p3), max: r(c.part1.length * 0.25 + c.part2.length + c.part3.length * 0.5), detail: { d1, d2, d3 } };
}
function newCode_() {
  const A = 'ABCDEFGHJKLMNPQRSTUVWXYZ', B = A + '23456789';
  for (;;) {
    let s = A[Math.floor(Math.random() * A.length)];
    for (let i = 0; i < 5; i++) s += B[Math.floor(Math.random() * B.length)];
    if (!find_(s)) return s;
  }
}

// ---------- API cho học sinh ----------
function api_info(code) {
  const f = find_(String(code || '').trim().toUpperCase());
  if (!f) throw new Error('Không tìm thấy đề. Hãy kiểm tra lại mã.');
  if (f.r[4] !== OPEN) throw new Error('Đề này đã đóng.');
  const c = load_(f.r);
  return { code: String(f.r[0]), title: c.title, subtitle: c.subtitle || '', minutes: c.durationMinutes, n: c.part1.length + c.part2.length + c.part3.length };
}
function api_start(code, name, cls) {
  code = String(code || '').trim().toUpperCase();
  const f = find_(code);
  if (!f || f.r[4] !== OPEN) throw new Error('Đề không khả dụng.');
  name = String(name || '').trim().slice(0, 60); cls = String(cls || '').trim().slice(0, 20);
  if (!name || !cls) throw new Error('Vui lòng nhập họ tên và lớp.');
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('s:' + token, JSON.stringify({ code, name, cls, t: Date.now() }), 21000);
  return { token, exam: pub_(load_(f.r)) };
}
function api_submit(token, ans, leaves) {
  const cache = CacheService.getScriptCache(), key = 's:' + token;
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  let raw; try { raw = cache.get(key); if (raw) cache.remove(key); } finally { lock.releaseLock(); }
  if (!raw) throw new Error('Phiên làm bài đã hết hạn hoặc bài đã được nộp rồi.');
  try {
    const s = JSON.parse(raw), c = load_(find_(s.code).r), a = ans || {};
    const used = Math.round((Date.now() - s.t) / 1000), late = used > c.durationMinutes * 60 + GRACE, g = grade_(c, a);
    R_().appendRow([new Date(), s.code, s.name, s.cls, g.total, g.p1, g.p2, g.p3, used, Number(leaves) || 0, late ? 'Trễ' : '', JSON.stringify(a).slice(0, 45000)]);
    return { total: g.total, max: g.max, p1: g.p1, p2: g.p2, p3: g.p3, used, late, detail: c.reveal ? g.detail : null };
  } catch (e) { cache.put(key, raw, 21000); throw e; }
}

// ---------- API cho giáo viên ----------
function api_login(key) { return teacher_(key); }
function api_publish(key, json) {
  const owner = teacher_(key);
  let c; try { c = JSON.parse(json); } catch (e) { throw new Error('JSON chưa đúng cú pháp: ' + e.message); }
  c = check_(c);
  const parts = JSON.stringify(c).match(new RegExp('[\\s\\S]{1,' + CHUNK + '}', 'g'));
  if (parts.length > 6) throw new Error('Đề quá dài (tối đa khoảng 250 nghìn ký tự).');
  const code = newCode_();
  const row = [code, c.title, owner, new Date(), OPEN, c.durationMinutes].concat(parts.map(p => '~' + p));
  while (row.length < 12) row.push('');
  E_().appendRow(row);
  return { code, url: ScriptApp.getService().getUrl() + '?de=' + code };
}
function api_myExams(key) {
  const owner = teacher_(key), base = ScriptApp.getService().getUrl(), tz = Session.getScriptTimeZone();
  return E_().getDataRange().getValues().slice(1).filter(r => r[2] === owner).reverse().map(r => ({
    code: String(r[0]), title: r[1], status: r[4], url: base + '?de=' + r[0],
    date: Utilities.formatDate(new Date(r[3]), tz, 'dd/MM/yyyy HH:mm')
  }));
}
function api_results(key, code) {
  const owner = teacher_(key), f = find_(String(code || '').toUpperCase()), tz = Session.getScriptTimeZone();
  if (!f || f.r[2] !== owner) throw new Error('Bạn không có quyền xem đề này.');
  return R_().getDataRange().getValues().slice(1).filter(r => String(r[1]) === String(f.r[0])).map(r => ({
    time: Utilities.formatDate(new Date(r[0]), tz, 'dd/MM HH:mm'), name: r[2], cls: r[3],
    total: r[4], p1: r[5], p2: r[6], p3: r[7], used: r[8], leaves: r[9], late: r[10]
  }));
}
function api_setStatus(key, code, open) {
  const owner = teacher_(key), f = find_(String(code || '').toUpperCase());
  if (!f || f.r[2] !== owner) throw new Error('Bạn không có quyền sửa đề này.');
  E_().getRange(f.i, 5).setValue(open ? OPEN : CLOSED);
  return true;
}

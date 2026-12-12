// Máy chủ bảng xếp hạng: dán vào Google Sheet → Tiện ích mở rộng → Apps Script.
// Triển khai → Ứng dụng web; Thực thi: Tôi; Ai có quyền truy cập: Bất kỳ ai.
// Mã của Google Sheet chứa bảng xếp hạng
const SHEET_ID = '1YzVaXkmAsF4aBmj4tnMUfXzsZyuBlZiC2aeujuEKv8U';
const MAX = { streak: 300 }; // chuỗi đúng liên tiếp dài nhất

// Bấm Run hàm này một lần để cấp quyền cho máy chủ ghi vào Sheet
function capQuyen() {
  scores();
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    // Đọc bảng không cần xếp hàng; giữ kết quả 10 giây cho nhanh
    if (d.action === 'top') {
      const c = CacheService.getScriptCache(), k = 'top:' + d.mode;
      let j = c.get(k);
      if (!j) { j = JSON.stringify({ ok: true, rows: top(d.mode), feed: feed(), duels: duelList() }); try { c.put(k, j, 10); } catch (x) {} }
      return ContentService.createTextOutput(j).setMimeType(ContentService.MimeType.JSON);
    }
    if (d.action === 'chat') return out({ ok: true, msgs: chatList(d.since) });
    lock.waitLock(10000);
    const user = auth(d.name, d.pin, d.action === 'login', d.av);
    if (d.action === 'login') { if (NEW_USER) welcome(user, d.ref); return out({ ok: true, name: user }); }
    if (d.action === 'inbox') return out(Object.assign({ ok: true }, inbox(user)));
    if (d.action === 'challenge') return out(Object.assign({ ok: true }, challenge(user, d.to)));
    if (d.action === 'duel') return out(Object.assign({ ok: true }, duelResult(user, d)));
    if (d.action === 'decline') { decline(user, d.id); return out({ ok: true }); }
    if (d.action === 'gift') return out(Object.assign({ ok: true }, gift(user, d.to, d.msg)));
    if (d.action === 'say') { chatSay(user, d.text); return out({ ok: true, msgs: chatList(d.since) }); }
    if (d.action === 'submit') { submit(user, d); return out({ ok: true }); }
    if (d.action === 'time') { addTime(user, d.add, d.pts, d.off); return out({ ok: true }); }
    throw new Error('Yêu cầu không hợp lệ');
  } catch (err) {
    return out({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet(name, head) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange('A:B').setNumberFormat('@');
    s.appendRow(head);
  }
  return s;
}

let NEW_USER = false;

function auth(name, pin, create, av) {
  name = String(name || '').normalize('NFC').trim().replace(/\s+/g, ' ');
  if (!/^[\p{L}\p{N}][\p{L}\p{N} ._-]{1,19}$/u.test(name)) throw new Error('Biệt danh không hợp lệ');
  pin = String(pin || '');
  if (pin.length < 4 || pin.length > 30) throw new Error('Mật khẩu từ 4 đến 30 ký tự');
  const cache = CacheService.getScriptCache(), key = 'sai:' + name.toLowerCase();
  const fails = Number(cache.get(key) || 0);
  if (fails >= 5) throw new Error('Sai mật khẩu nhiều quá, 30 phút nữa thử lại');
  const s = sheet('nguoi_choi', ['ten', 'ma_pin']);
  const row = s.getDataRange().getValues().slice(1).find(r => String(r[0]).toLowerCase() === name.toLowerCase());
  const salted = (row ? String(row[0]) : name).toLowerCase() + ':' + pin;
  const hash = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salted, Utilities.Charset.UTF_8));
  if (row) {
    if (String(row[1]) !== hash) {
      cache.put(key, String(fails + 1), 1800);
      throw new Error('Biệt danh này đã có người dùng, hoặc sai mật khẩu');
    }
    return String(row[0]);
  }
  if (!create) throw new Error('Chưa đăng nhập');
  if (s.getLastRow() > 500) throw new Error('Đã đủ người chơi');
  s.appendRow([name, hash, Math.min(63, Math.max(0, Math.floor(Number(av)) || 0))]);
  NEW_USER = true;
  return name;
}

function scores() {
  return sheet('diem', ['ten', 'man', 'streak', 'dung_ngay', 'tong', 'giay', 'luc', 'mat_thu']);
}

function submit(name, d) {
  const score = Math.floor(Number(d.score)), first = Math.floor(Number(d.first));
  const total = Math.floor(Number(d.total)), secs = Math.floor(Number(d.secs));
  const av = Math.min(63, Math.max(0, Math.floor(Number(d.av)) || 0));
  if (!MAX[d.mode] || !(score >= 0 && score <= MAX[d.mode]) || !(first >= 0 && first <= total && total <= 300) || !(secs >= 0)) {
    throw new Error('Điểm không hợp lệ');
  }
  const s = scores(), values = s.getDataRange().getValues();
  const i = values.findIndex((r, k) => k > 0 && r[0] === name && r[1] === d.mode);
  const row = [name, d.mode, score, first, total, secs, new Date(), av];
  const old = i < 0 ? 0 : Number(values[i][2]) || 0;
  if (i < 0) s.appendRow(row);
  else if (better([score, first, secs], [values[i][2], values[i][3], values[i][5]])) {
    s.getRange(i + 1, 1, 1, row.length).setValues([row]);
  }
  if (score > old && score >= 5 && Math.floor(score / 5) > Math.floor(old / 5)) news('🔥 ' + name + ' vừa đạt streak ' + score + ' câu đúng liên tiếp!');
}

function times() {
  return sheet('thoi_gian', ['ten', 'giay', 'diem_cao', 'online_luc']);
}

function addTime(name, add, pts, off) {
  add = Math.min(Math.max(Math.floor(Number(add)) || 0, 0), 3600);
  pts = Math.min(Math.max(Math.floor(Number(pts)) || 0, 0), 100000);
  const s = times(), v = s.getDataRange().getValues();
  const i = v.findIndex((r, k) => k > 0 && r[0] === name);
  const seen = off ? 0 : Date.now();
  if (i < 0) { s.appendRow([name, add, pts, seen]); return; }
  const before = Number(v[i][1]) || 0, after = before + add;
  s.getRange(i + 1, 2, 1, 3).setValues([[after, Math.max(Number(v[i][2]) || 0, pts), seen]]);
  if (Math.floor(after / 900) > Math.floor(before / 900)) news('📚 ' + name + ' đã luyện ' + Math.floor(after / 60) + ' phút, chăm quá!');
}

function better(a, b) {
  return (a[0] - b[0] || a[1] - b[1] || b[2] - a[2]) > 0;
}

function top(mode) {
  const t = {}, p = {}, on = {}, now = Date.now(), c = chauMap();
  times().getDataRange().getValues().slice(1).forEach(r => { t[r[0]] = Number(r[1]) || 0; p[r[0]] = Number(r[2]) || 0; on[r[0]] = now - (Number(r[3]) || 0) < 75000; });
  const rows = scores().getDataRange().getValues().slice(1).filter(r => r[1] === mode);
  const has = {};
  rows.forEach(r => { has[r[0]] = 1; });
  // Người mới vào chưa có streak vẫn hiện, xếp cuối
  sheet('nguoi_choi', ['ten', 'ma_pin', 'mat_thu']).getDataRange().getValues().slice(1).forEach(u => {
    if (!has[u[0]]) rows.push([u[0], mode, 0, 0, 0, 0, '', Number(u[2]) || 0]);
  });
  return rows
    .sort((a, b) => b[2] - a[2] || b[3] - a[3] || a[5] - b[5])
    .slice(0, 100)
    .map(r => ({ name: String(r[0]), score: r[2], first: r[3], total: r[4], secs: r[5], av: r[7], time: t[r[0]] || 0, pts: p[r[0]] || 0, online: !!on[r[0]], chau: c[r[0]] || 0 }));
}

// ===== Châu, thông báo, tin chạy, thách đấu =====
function exists(name) {
  name = String(name || '');
  return sheet('nguoi_choi', ['ten', 'ma_pin']).getDataRange().getValues().slice(1).some(r => r[0] === name);
}

function chauSheet() { return sheet('chau', ['ten', 'so', 'da_tang']); }

// Mỗi 5 phút học được 5 châu để tặng
function giftLeft(user) {
  const t = times().getDataRange().getValues().slice(1).find(r => r[0] === user);
  const c = chauSheet().getDataRange().getValues().slice(1).find(r => r[0] === user);
  return Math.floor((t ? Number(t[1]) || 0 : 0) / 300) * 5 - (c ? Number(c[2]) || 0 : 0);
}

function addGiven(user) {
  const s = chauSheet(), v = s.getDataRange().getValues();
  const i = v.findIndex((r, k) => k > 0 && r[0] === user);
  if (i < 0) s.appendRow([user, 0, 1]);
  else s.getRange(i + 1, 3).setValue((Number(v[i][2]) || 0) + 1);
}

function chauMap() {
  const m = {};
  chauSheet().getDataRange().getValues().slice(1).forEach(r => { m[r[0]] = Number(r[1]) || 0; });
  return m;
}

function addChau(name, n) {
  const s = chauSheet(), v = s.getDataRange().getValues();
  const i = v.findIndex((r, k) => k > 0 && r[0] === name);
  if (i < 0) s.appendRow([name, n, 0]);
  else s.getRange(i + 1, 2).setValue((Number(v[i][1]) || 0) + n);
}

function notify(to, type, text, tid) {
  sheet('thong_bao', ['id', 'den', 'luc', 'loai', 'noi_dung', 'da_xem', 'thach_id'])
    .appendRow([Utilities.getUuid().slice(0, 8), to, Date.now(), type, text, 0, tid || '']);
}

function news(text) {
  const s = sheet('tin', ['luc', 'noi_dung']);
  s.appendRow([Date.now(), text]);
  const extra = s.getLastRow() - 101;
  if (extra > 0) s.deleteRows(2, extra);
}

function feed() {
  const v = sheet('tin', ['luc', 'noi_dung']).getDataRange().getValues().slice(1);
  return v.slice(-15).reverse().map(r => String(r[1]));
}

function daily(key, max) {
  const c = CacheService.getScriptCache(), k = key + ':' + Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyyMMdd');
  const n = Number(c.get(k) || 0);
  if (n >= max) return -1;
  c.put(k, String(n + 1), 21600);
  return max - n - 1;
}

function welcome(name, ref) {
  news('👋 ' + name + ' vừa tham gia luyện thi!');
  ref = String(ref || '');
  if (ref && ref !== name && exists(ref)) {
    addChau(ref, 2);
    notify(ref, 'qua', name + ' vào chơi nhờ lời rủ của bạn. Bạn được tặng 2 quả châu!');
    news('📨 ' + ref + ' rủ được ' + name + ' cùng học, nhận 2 châu');
  }
}

function clean(t, n) { return String(t || '').replace(/[\u0000-\u001f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, n); }

function gift(user, to, msg) {
  to = String(to || '');
  if (to === user || !exists(to)) throw new Error('Không tặng được cho người này');
  const left = giftLeft(user);
  if (left <= 0) throw new Error('Bạn hết châu để tặng rồi. Cứ học 5 phút là có thêm 5 châu nha!');
  addGiven(user);
  addChau(to, 1);
  msg = clean(msg, 100);
  notify(to, 'qua', user + ' vừa tặng bạn 1 quả châu! 🎁' + (msg ? ' Lời nhắn: “' + msg + '”' : ''));
  news('🎁 ' + user + ' tặng châu cho ' + to);
  return { left: left - 1 };
}

function duels() {
  return sheet('thach', ['id', 'tu', 'den', 'seed', 'so_cau', 'luc', 'dung_tu', 'giay_tu', 'dung_den', 'giay_den', 'trang_thai']);
}

function duelList() {
  const v = duels().getDataRange().getValues(), list = [];
  for (let k = v.length - 1; k > 0 && list.length < 20; k--) {
    const r = v[k];
    if (r[6] !== '' && r[8] !== '') list.push({ a: String(r[1]), b: String(r[2]), n: Number(r[4]) || 10, sa: Number(r[6]), ta: Number(r[7]), sb: Number(r[8]), tb: Number(r[9]), t: Number(r[5]) });
  }
  return list;
}

function challenge(user, to) {
  to = String(to || '');
  if (to === user || !exists(to)) throw new Error('Không thách được người này');
  if (daily('thach:' + user, 15) < 0) throw new Error('Hôm nay bạn đã thách 15 lần rồi');
  const id = Utilities.getUuid().slice(0, 8), seed = Math.floor(Math.random() * 1e9), n = 10;
  duels().appendRow([id, user, to, seed, n, Date.now(), '', '', '', '', 'cho']);
  notify(to, 'thach', user + ' thách bạn ' + n + ' câu Giáng Sinh!', id);
  news('⚔️ ' + user + ' vừa thách đấu ' + to);
  return { id: id, seed: seed, n: n };
}

function fmt(sec) { sec = Number(sec) || 0; return Math.floor(sec / 60) + ':' + ('0' + (sec % 60)).slice(-2); }

function duelResult(user, d) {
  const s = duels(), v = s.getDataRange().getValues();
  const i = v.findIndex((r, k) => k > 0 && r[0] === String(d.id));
  if (i < 0) throw new Error('Không tìm thấy trận thách đấu');
  const row = v[i], n = Number(row[4]) || 10;
  const side = user === row[1] ? 6 : user === row[2] ? 8 : -1;
  if (side < 0) throw new Error('Bạn không ở trong trận này');
  const score = Math.min(Math.max(Math.floor(Number(d.score)) || 0, 0), n);
  const secs = Math.min(Math.max(Math.floor(Number(d.secs)) || 1, 1), 36000);
  if (row[side] === '') {
    row[side] = score; row[side + 1] = secs;
    s.getRange(i + 1, side + 1, 1, 2).setValues([[score, secs]]);
    if (side === 8) {
      addChau(row[1], 1);
      notify(row[1], 'qua', row[2] + ' đã nhận lời thách của bạn. Bạn được tặng 1 quả châu vì rủ bạn học!');
    }
  }
  const other = side === 6 ? 8 : 6, opp = side === 6 ? row[2] : row[1];
  const res = { opp: opp, n: n, me: [row[side], row[side + 1]], other: row[other] === '' ? null : [row[other], row[other + 1]] };
  if (res.other && row[10] !== 'xong') {
    s.getRange(i + 1, 11).setValue('xong');
    const a = [Number(row[6]), Number(row[7])], b = [Number(row[8]), Number(row[9])];
    const w = a[0] !== b[0] ? (a[0] > b[0] ? row[1] : row[2]) : a[1] !== b[1] ? (a[1] < b[1] ? row[1] : row[2]) : '';
    const line = row[1] + ' ' + a[0] + '/' + n + ' (' + fmt(a[1]) + ') – ' + row[2] + ' ' + b[0] + '/' + n + ' (' + fmt(b[1]) + ')';
    news(w ? '🏆 ' + w + ' thắng thách đấu: ' + line : '🤝 Hòa! ' + line);
    notify(opp, 'ketqua', (w ? (w === opp ? 'Bạn thắng! ' : w + ' thắng. ') : 'Hòa! ') + line, row[0]);
  }
  return res;
}

function decline(user, id) {
  const s = duels(), v = s.getDataRange().getValues();
  const i = v.findIndex((r, k) => k > 0 && r[0] === String(id));
  if (i < 0 || v[i][2] !== user || v[i][10] !== 'cho' || v[i][8] !== '') return;
  s.getRange(i + 1, 11).setValue('tu_choi');
  notify(v[i][1], 'tin', user + ' chưa nhận lời thách lần này.');
}

function inbox(user) {
  const s = sheet('thong_bao', ['id', 'den', 'luc', 'loai', 'noi_dung', 'da_xem', 'thach_id']);
  const v = s.getDataRange().getValues(), list = [];
  for (let k = 1; k < v.length && list.length < 10; k++) {
    if (v[k][1] === user && !v[k][5]) {
      list.push({ id: v[k][0], type: v[k][3], text: String(v[k][4]), tid: v[k][6] });
      s.getRange(k + 1, 6).setValue(1);
    }
  }
  const now = Date.now();
  const pending = duels().getDataRange().getValues().slice(1)
    .filter(r => r[2] === user && r[10] === 'cho' && r[8] === '' && now - Number(r[5]) < 3 * 86400000)
    .map(r => ({ id: r[0], from: r[1], seed: r[3], n: r[4] }));
  return { notes: list, pending: pending, chau: chauMap()[user] || 0, giftLeft: Math.max(0, giftLeft(user)), chatLast: chatLast() };
}

function xoaTest() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  ss.getSheets().forEach(s => {
    const v = s.getDataRange().getValues();
    for (let i = v.length - 1; i > 0; i--) {
      if (v[i].slice(0, 3).some(x => /em test|thu test/i.test(String(x)))) s.deleteRow(i + 1);
    }
  });
}

// ===== Trò chuyện trong game =====
function chatSheet() { return sheet('tro_chuyen', ['luc', 'ten', 'noi_dung']); }

function chatSay(user, text) {
  text = clean(text, 200);
  if (!text) throw new Error('Tin nhắn trống');
  const c = CacheService.getScriptCache(), k = 'say:' + user;
  if (c.get(k)) throw new Error('Gửi chậm lại xíu nha');
  c.put(k, '1', 3);
  const s = chatSheet();
  s.appendRow([Date.now(), user, text]);
  const extra = s.getLastRow() - 301;
  if (extra > 0) s.deleteRows(2, extra);
  c.remove('chat');
}

function chatAll() {
  const c = CacheService.getScriptCache();
  let j = c.get('chat');
  if (!j) {
    j = JSON.stringify(chatSheet().getDataRange().getValues().slice(1).slice(-60).map(r => ({ t: Number(r[0]), n: String(r[1]), m: String(r[2]) })));
    try { c.put('chat', j, 5); } catch (x) {}
  }
  return JSON.parse(j);
}

function chatList(since) {
  since = Number(since) || 0;
  return chatAll().filter(m => m.t > since).slice(-60);
}

function chatLast() {
  const a = chatAll();
  return a.length ? a[a.length - 1].t : 0;
}

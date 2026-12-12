// Máy chủ bảng xếp hạng: dán vào Google Sheet → Tiện ích mở rộng → Apps Script.
// Triển khai → Ứng dụng web; Thực thi: Tôi; Ai có quyền truy cập: Bất kỳ ai.
// Mã của Google Sheet chứa bảng xếp hạng
const SHEET_ID = '1YzVaXkmAsF4aBmj4tnMUfXzsZyuBlZiC2aeujuEKv8U';
const MAX = { quick: 30, all: 105 }; // chuỗi đúng liên tiếp dài nhất

// Bấm Run hàm này một lần để cấp quyền cho máy chủ ghi vào Sheet
function capQuyen() {
  scores();
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    lock.waitLock(20000);
    if (d.action === 'top') return out({ ok: true, rows: top(d.mode) });
    const user = auth(d.name, d.pin, d.action === 'login');
    if (d.action === 'login') return out({ ok: true, name: user });
    if (d.action === 'submit') { submit(user, d); return out({ ok: true }); }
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

function auth(name, pin, create) {
  name = String(name || '').normalize('NFC').trim().replace(/\s+/g, ' ');
  if (!/^[\p{L}\p{N}][\p{L}\p{N} ._-]{1,19}$/u.test(name)) throw new Error('Biệt danh không hợp lệ');
  if (!/^\d{4}$/.test(String(pin))) throw new Error('PIN phải là 4 số');
  const cache = CacheService.getScriptCache(), key = 'sai:' + name.toLowerCase();
  const fails = Number(cache.get(key) || 0);
  if (fails >= 5) throw new Error('Sai PIN nhiều quá, 30 phút nữa thử lại');
  const s = sheet('nguoi_choi', ['ten', 'ma_pin']);
  const row = s.getDataRange().getValues().slice(1).find(r => String(r[0]).toLowerCase() === name.toLowerCase());
  const salted = (row ? String(row[0]) : name).toLowerCase() + ':' + pin;
  const hash = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salted, Utilities.Charset.UTF_8));
  if (row) {
    if (String(row[1]) !== hash) {
      cache.put(key, String(fails + 1), 1800);
      throw new Error('Biệt danh này đã có người dùng, hoặc sai PIN');
    }
    return String(row[0]);
  }
  if (!create) throw new Error('Chưa đăng nhập');
  if (s.getLastRow() > 500) throw new Error('Đã đủ người chơi');
  s.appendRow([name, hash]);
  return name;
}

function scores() {
  return sheet('diem', ['ten', 'man', 'streak', 'dung_ngay', 'tong', 'giay', 'luc', 'mat_thu']);
}

function submit(name, d) {
  const score = Math.floor(Number(d.score)), first = Math.floor(Number(d.first));
  const total = Math.floor(Number(d.total)), secs = Math.floor(Number(d.secs));
  const av = Math.min(7, Math.max(0, Math.floor(Number(d.av)) || 0));
  if (!MAX[d.mode] || !(score >= 0 && score <= MAX[d.mode]) || !(first >= 0 && first <= total && total <= 105) || !(secs >= 0)) {
    throw new Error('Điểm không hợp lệ');
  }
  const s = scores(), values = s.getDataRange().getValues();
  const i = values.findIndex((r, k) => k > 0 && r[0] === name && r[1] === d.mode);
  const row = [name, d.mode, score, first, total, secs, new Date(), av];
  if (i < 0) s.appendRow(row);
  else if (better([score, first, secs], [values[i][2], values[i][3], values[i][5]])) {
    s.getRange(i + 1, 1, 1, row.length).setValues([row]);
  }
}

function better(a, b) {
  return (a[0] - b[0] || a[1] - b[1] || b[2] - a[2]) > 0;
}

function top(mode) {
  return scores().getDataRange().getValues().slice(1)
    .filter(r => r[1] === mode)
    .sort((a, b) => b[2] - a[2] || b[3] - a[3] || a[5] - b[5])
    .slice(0, 50)
    .map(r => ({ name: String(r[0]), score: r[2], first: r[3], total: r[4], secs: r[5], av: r[7] }));
}

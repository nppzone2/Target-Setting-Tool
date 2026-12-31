/**
 * Target Setting Tool – máy chủ đăng nhập & đồng bộ Adjust (Google Apps Script + Google Sheet)
 * Developed by Ta Thi Thu Minh
 *
 * Cài đặt: xem server/HUONG_DAN.md
 * Sheet:
 *   Users     : Username | Password | Role (ADMIN/RCM/ASM) | Area (ASM: Area phụ trách, nhiều Area cách nhau dấu phẩy) | Name | Active (TRUE/FALSE)
 *   Snapshots : Month | Part | Data | PublishedBy | PublishedAt   (bản phát hành, chia nhỏ JSON)
 *   Adjust    : Month | Level (AREA/NPP/OUTLET) | Area | NPP | SKU (OUTLET: SKU@OutletCode) | Value | UpdatedBy | UpdatedAt
 *   Log       : Time | User | Role | Month | Level | Area | NPP | SKU | Old | New
 */

const SH = { users: 'Users', snap: 'Snapshots', adj: 'Adjust', log: 'Log' };
const HEAD = {
  Users: ['Username', 'Password', 'Role', 'Area', 'Name', 'Active'],
  Snapshots: ['Month', 'Part', 'Data', 'PublishedBy', 'PublishedAt'],
  Adjust: ['Month', 'Level', 'Area', 'NPP', 'SKU', 'Value', 'UpdatedBy', 'UpdatedAt'],
  Log: ['Time', 'User', 'Role', 'Month', 'Level', 'Area', 'NPP', 'SKU', 'Old', 'New'],
};
const CHUNK = 45000;
const TOKEN_HOURS = 12;

/** Chạy 1 lần sau khi dán code: tạo các sheet + tài khoản admin mẫu */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HEAD).forEach((name) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) { sh.appendRow(HEAD[name]); sh.setFrozenRows(1); sh.getRange(1, 1, 1, HEAD[name].length).setFontWeight('bold'); }
  });
  const u = ss.getSheetByName(SH.users);
  if (u.getLastRow() === 1) {
    u.appendRow(['admin', 'DoiMatKhau@2027', 'ADMIN', '', 'Admin', true]);
    u.appendRow(['rcm.zone2', 'DoiMatKhau@2027', 'RCM', '', 'RCM HCM Zone 2', true]);
    u.appendRow(['asm.hcm3', 'DoiMatKhau@2027', 'ASM', 'HCM 3', 'ASM HCM 3', true]);
  }
  secret_();
}

/* ---------------- web app ---------------- */
function doGet() { return json_({ ok: true, app: 'Target Setting Tool server' }); }

function doPost(e) {
  let req = {};
  try { req = JSON.parse(e.postData.contents || '{}'); } catch (err) { return json_({ ok: false, error: 'Yêu cầu không hợp lệ' }); }
  try {
    switch (req.action) {
      case 'login': return json_(login_(req));
      case 'months': return json_(months_(auth_(req)));
      case 'get': return json_(get_(auth_(req), req));
      case 'sync': return json_(sync_(auth_(req), req));
      case 'publish': return json_(publish_(auth_(req, 'ADMIN'), req));
      case 'log': return json_(log_(auth_(req, 'ADMIN'), req));
      default: return json_({ ok: false, error: 'Thao tác không hỗ trợ' });
    }
  } catch (err) { return json_({ ok: false, error: String(err.message || err) }); }
}

/* ---------------- auth ---------------- */
function secret_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('TOKEN_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('TOKEN_SECRET', s); }
  return s;
}
function sign_(payload) {
  const raw = Utilities.computeHmacSha256Signature(payload, secret_());
  return Utilities.base64EncodeWebSafe(raw);
}
function login_(req) {
  const u = String(req.username || '').trim().toLowerCase(); const p = String(req.password || '');
  const rows = sheet_(SH.users).getDataRange().getValues().slice(1);
  const r = rows.find((x) => String(x[0]).trim().toLowerCase() === u && String(x[1]) === p && String(x[5]).toUpperCase() !== 'FALSE');
  if (!r) { Utilities.sleep(800); return { ok: false, error: 'Sai tên đăng nhập hoặc mật khẩu' }; }
  const user = { u: String(r[0]).trim(), role: String(r[2]).trim().toUpperCase(), areas: String(r[3] || '').split(',').map((x) => x.trim()).filter(String), name: String(r[4] || r[0]), exp: Date.now() + TOKEN_HOURS * 3600e3 };
  const payload = Utilities.base64EncodeWebSafe(JSON.stringify(user), Utilities.Charset.UTF_8);
  return { ok: true, token: payload + '.' + sign_(payload), user };
}
function auth_(req, needRole) {
  const t = String(req.token || ''); const i = t.lastIndexOf('.');
  if (i < 0 || sign_(t.slice(0, i)) !== t.slice(i + 1)) throw new Error('Phiên đăng nhập không hợp lệ, vui lòng đăng nhập lại');
  const user = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(t.slice(0, i))).getDataAsString('UTF-8'));
  if (Date.now() > user.exp) throw new Error('Phiên đăng nhập đã hết hạn, vui lòng đăng nhập lại');
  if (needRole && user.role !== needRole) throw new Error('Tài khoản không có quyền thực hiện thao tác này');
  return user;
}
const inScope_ = (user, area) => user.role !== 'ASM' || user.areas.indexOf(area) >= 0;

/* ---------------- snapshots ---------------- */
function publish_(user, req) {
  const month = Number(req.month); if (!month || !req.snapshot) throw new Error('Thiếu tháng hoặc dữ liệu');
  const data = JSON.stringify(req.snapshot);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet_(SH.snap); const vals = sh.getDataRange().getValues();
    for (let i = vals.length - 1; i >= 1; i--) if (Number(vals[i][0]) === month) sh.deleteRow(i + 1);
    const now = new Date(); const rows = [];
    for (let i = 0, part = 0; i < data.length; i += CHUNK, part++) rows.push([month, part, data.slice(i, i + CHUNK), user.u, now]);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, 5).setValues(rows);
  } finally { lock.releaseLock(); }
  return { ok: true, month, size: data.length };
}
function readSnap_(month) {
  const vals = sheet_(SH.snap).getDataRange().getValues().slice(1).filter((r) => Number(r[0]) === month).sort((a, b) => a[1] - b[1]);
  if (!vals.length) return null;
  return { snap: JSON.parse(vals.map((r) => r[2]).join('')), by: vals[0][3], at: vals[0][4] };
}
function months_(user) {
  const vals = sheet_(SH.snap).getDataRange().getValues().slice(1);
  const m = {}; vals.forEach((r) => { m[Number(r[0])] = { month: Number(r[0]), by: r[3], at: r[4] }; });
  return { ok: true, user, months: Object.keys(m).map((k) => m[k]).sort((a, b) => b.month - a.month) };
}

/* lọc bản phát hành theo phạm vi ASM */
/* dữ liệu outlet: chỉ giữ NPP thuộc Area của ASM */
function scopeOut_(out, npps) {
  if (!out || !out.base) return out;
  const b = out.base; const keep = {}; npps.forEach((n) => (keep[n] = 1));
  const oMap = {}, nMap = {}, sMap = {}; const o = [], np = [], sk = [];
  const oi = (i) => { if (oMap[i] == null) { oMap[i] = o.length; o.push(b.o[i]); } return oMap[i]; };
  const ni = (n) => { if (nMap[n] == null) { nMap[n] = np.length; np.push(n); } return nMap[n]; };
  const si = (x) => { if (sMap[x] == null) { sMap[x] = sk.length; sk.push(x); } return sMap[x]; };
  const bb = []; (b.b || []).forEach((r) => { const n = b.npps[r[1]]; if (keep[n]) bb.push([oi(r[0]), ni(n), si(b.skus[r[2]]), r[3], r[4]]); });
  const mw = []; (b.mw || []).forEach((r) => { const n = b.npps[r[1]]; if (keep[n]) mw.push([oi(r[0]), ni(n), si(b.skus[r[2]]), r[3]]); });
  const hist = {}; Object.keys(b.hist || {}).forEach((k) => { if (keep[b.hist[k]]) hist[k] = b.hist[k]; });
  return Object.assign({}, out, { base: Object.assign({}, b, { o, npps: np, skus: sk, b: bb, mw, hist }) });
}
function scopeSnap_(user, s) {
  if (user.role !== 'ASM') return s;
  const ok = (r) => user.areas.indexOf(r.area) >= 0;
  return Object.assign({}, s, { areaRows: (s.areaRows || []).filter(ok), plan: (s.plan || []).filter(ok), co: (s.co || []).filter(ok), areaFile: s.areaFile ? Object.keys(s.areaFile).filter((k) => user.areas.indexOf(k.split('\t')[0]) >= 0).reduce((o, k) => { o[k] = s.areaFile[k]; return o; }, {}) : s.areaFile, areas: (s.areas || []).filter((a) => user.areas.indexOf(a) >= 0), out: scopeOut_(s.out && Object.assign({}, s.out, { tip: Object.keys((s.out && s.out.tip) || {}).filter((o) => user.areas.indexOf((s.out.tipArea || {})[o]) >= 0).reduce((x, o) => { x[o] = s.out.tip[o]; return x; }, {}) }), (s.plan || []).filter(ok).reduce((a, p) => a.concat((p.npps || []).map((x) => x.npp)), [])) });
}
function adjRows_(month) {
  return sheet_(SH.adj).getDataRange().getValues().slice(1).filter((r) => Number(r[0]) === month)
    .map((r) => ({ level: r[1], area: r[2], npp: r[3], sku: r[4], value: Number(r[5]) || 0, by: r[6], at: r[7] }));
}
function get_(user, req) {
  const month = Number(req.month); const s = readSnap_(month);
  if (!s) return { ok: false, error: 'Tháng ' + month + ' chưa được phát hành' };
  const adj = adjRows_(month).filter((a) => inScope_(user, a.area));
  return { ok: true, user, month, publishedBy: s.by, publishedAt: s.at, snapshot: scopeSnap_(user, s.snap), adjust: adj };
}

/* ---------------- sync: chỉ ghi các ô đã đổi, trong phạm vi quyền ---------------- */
function sync_(user, req) {
  const month = Number(req.month); const changes = req.changes || [];
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  const now = new Date(); let applied = 0; const rejected = [];
  try {
    const sh = sheet_(SH.adj); const vals = sh.getDataRange().getValues();
    const idx = {}; for (let i = 1; i < vals.length; i++) if (Number(vals[i][0]) === month) idx[[vals[i][1], vals[i][2], vals[i][3], vals[i][4]].join('|')] = i;
    const logs = []; const appendRows = []; const del = [];
    changes.forEach((c) => {
      const level = c.level === 'AREA' ? 'AREA' : c.level === 'OUTLET' ? 'OUTLET' : 'NPP';
      const okRole = user.role === 'ADMIN' || user.role === 'RCM' || (user.role === 'ASM' && level !== 'AREA' && inScope_(user, c.area));
      if (!okRole) { rejected.push(c); return; }
      const key = [level, c.area, level !== 'AREA' ? c.npp : '', c.sku].join('|'); const v = Math.round(Number(c.value) || 0);
      const i = idx[key]; const old = i != null ? Number(vals[i][5]) || 0 : 0;
      if (old === v) return;
      if (i != null) { if (v) sh.getRange(i + 1, 6, 1, 3).setValues([[v, user.u, now]]); else del.push(i + 1); }
      else if (v) appendRows.push([month, level, c.area, level !== 'AREA' ? c.npp : '', c.sku, v, user.u, now]);
      logs.push([now, user.u, user.role, month, level, c.area, level !== 'AREA' ? c.npp : '', c.sku, old, v]); applied++;
    });
    if (appendRows.length) sh.getRange(sh.getLastRow() + 1, 1, appendRows.length, 8).setValues(appendRows);
    del.sort((a, b) => b - a).forEach((r) => sh.deleteRow(r));
    if (logs.length) { const lg = sheet_(SH.log); lg.getRange(lg.getLastRow() + 1, 1, logs.length, 10).setValues(logs); }
  } finally { lock.releaseLock(); }
  const adj = adjRows_(month).filter((a) => inScope_(user, a.area));
  return { ok: true, applied, rejected: rejected.length, adjust: adj };
}
function log_(user, req) {
  const month = Number(req.month);
  const rows = sheet_(SH.log).getDataRange().getValues().slice(1).filter((r) => !month || Number(r[3]) === month).slice(-300).reverse()
    .map((r) => ({ time: r[0], user: r[1], role: r[2], month: r[3], level: r[4], area: r[5], npp: r[6], sku: r[7], old: r[8], value: r[9] }));
  return { ok: true, log: rows };
}

/* ---------------- helpers ---------------- */
function sheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('Thiếu sheet ' + name + ': hãy chạy hàm setup() một lần');
  return sh;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

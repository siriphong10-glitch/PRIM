/**
 * PRIM — Project & Resource Integrated Management
 * ฐานข้อมูลบน Google Sheets + ระบบเข้าสู่ระบบ (Apps Script Web App)
 *
 * วิธีติดตั้ง (ทำครั้งเดียว):
 *  1) เปิด Google Sheet "PRIM Database" → เมนู ส่วนขยาย (Extensions) → Apps Script
 *  2) ลบโค้ดเดิมทั้งหมด แล้ววางโค้ดไฟล์นี้ → กดบันทึก (รูปแผ่นดิสก์)
 *  3) กด "การทำให้ใช้งานได้ (Deploy)" → "การทำให้ใช้งานได้รายการใหม่ (New deployment)"
 *     → เลือกประเภท "เว็บแอป (Web app)"
 *     → Execute as: "ฉัน (Me)" / Who has access: "ทุกคน (Anyone)"
 *     → กด Deploy → อนุญาตสิทธิ์ (Authorize) → คัดลอก URL ที่ลงท้ายด้วย /exec
 *  4) เปิดเว็บ PRIM → วาง URL ในหน้าตั้งค่าการเชื่อมต่อ → ผู้ที่เข้าสู่ระบบคนแรกจะเป็นผู้ดูแลระบบ (admin)
 *
 * แผ่นงานที่ใช้: data (ข้อมูลโครงการ/บุคลากร), users (ผู้ใช้งาน), log (ประวัติการแก้ไข)
 * อัปเดตโค้ด: วางโค้ดใหม่ → บันทึก → การทำให้ใช้งานได้ → จัดการการทำให้ใช้งานได้ → ✏️ แก้ไข → เวอร์ชัน "เวอร์ชันใหม่" → การทำให้ใช้งานได้ (URL เดิมใช้ต่อได้)
 */
const SHEET_ID = '';  // ว่างไว้ = สร้าง Google Sheet "PRIM Database" ให้อัตโนมัติในบัญชีที่ติดตั้งสคริปต์
const CHUNK = 45000;                       // ขนาดข้อความต่อเซลล์ (เซลล์รับได้ไม่เกิน 50,000 ตัวอักษร)
const TOKEN_DAYS = 14;                     // อายุการเข้าสู่ระบบ (วัน)

function ss_() {
  const p = PropertiesService.getScriptProperties(); const id = p.getProperty('sheetId') || SHEET_ID;
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const act = SpreadsheetApp.getActiveSpreadsheet(); if (act) { p.setProperty('sheetId', act.getId()); return act; }
  const ss = SpreadsheetApp.create('PRIM Database — Project & Resource Integrated Management'); p.setProperty('sheetId', ss.getId()); return ss;
}
function sheet_(name, header) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh && name === 'data') { const f = ss.getSheets()[0]; if (f && String(f.getRange(1, 1).getValue()) === 'key') { f.setName('data'); sh = f; } }
  if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold'); sh.setFrozenRows(1); }
  else if (sh.getLastColumn() < header.length) sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  return sh;
}
const DATA_H = ['key', 'updatedAt', 'updatedBy', 'deleted', 'json'];
const USER_H = ['username', 'displayName', 'role', 'salt', 'passHash', 'active', 'createdAt', 'lastLogin', 'status', 'note', 'memberId'];
const LOG_H = ['time', 'user', 'action', 'key'];

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet(e) { return out_({ ok: true, app: 'PRIM', time: Date.now(), hint: 'POST only' }); }
function doPost(e) {
  let req = {};
  try { req = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: 'bad_json' }); }
  try { return out_(route_(req)); } catch (err) { return out_({ ok: false, error: String(err && err.message || err) }); }
}

function hash_(salt, pass) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pass, Utilities.Charset.UTF_8);
  return d.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
// สิทธิ์: admin = ผู้ดูแลระบบ · manager = ทุกโครงการ · member = เฉพาะโครงการที่อยู่ในทีม · viewer = ดูอย่างเดียว (เฉพาะโครงการที่อยู่ในทีม)
const ROLES = ['admin', 'manager', 'member', 'viewer'];
const PW_MIN = 8;                          // ความยาวขั้นต่ำของรหัสผ่านที่ตั้งใหม่
function role_(r) { r = String(r || ''); return r === 'editor' || !r ? 'member' : ROLES.indexOf(r) >= 0 ? r : 'viewer'; }   // 'editor' (รุ่นเดิม) → member
function users_() {
  const sh = sheet_('users', USER_H); const v = sh.getDataRange().getValues(); const out = [];
  for (let i = 1; i < v.length; i++) if (v[i][0]) out.push({ row: i + 1, username: String(v[i][0]), displayName: String(v[i][1]), role: role_(v[i][2]), salt: String(v[i][3]), passHash: String(v[i][4]), active: v[i][5] !== false && String(v[i][5]).toUpperCase() !== 'FALSE', createdAt: v[i][6], lastLogin: v[i][7], status: String(v[i][8] || ''), note: String(v[i][9] || ''), memberId: String(v[i][10] || '') });
  return out;
}
function tokGet_(tok) { const v = PropertiesService.getScriptProperties().getProperty('tk_' + tok); try { return v ? JSON.parse(v) : null; } catch (e) { return null; } }
function tokPut_(tok, u) {
  const p = PropertiesService.getScriptProperties(); const now = Date.now(); const all = p.getProperties();
  Object.keys(all).forEach(k => { if (k.indexOf('tk_') === 0) { try { if (JSON.parse(all[k]).exp < now) p.deleteProperty(k); } catch (e) { p.deleteProperty(k); } } });
  p.setProperty('tk_' + tok, JSON.stringify({ u: u, exp: now + TOKEN_DAYS * 864e5 }));
}
function auth_(token) {
  if (!token) throw new Error('not_logged_in');
  const t = tokGet_(String(token)); if (!t || t.exp < Date.now()) throw new Error('not_logged_in');
  const u = users_().find(x => x.username === t.u && x.active); if (!u) throw new Error('not_logged_in');
  return u;
}
function log_(user, action, key) { try { sheet_('log', LOG_H).appendRow([new Date(), user, action, key || '']); } catch (e) {} }
function pub_(u) { return { username: u.username, displayName: u.displayName, role: u.role, active: u.active, lastLogin: u.lastLogin, status: u.status || '', note: u.note || '', createdAt: u.createdAt, memberId: u.memberId || '' }; }

function readAll_(since) {
  const sh = sheet_('data', DATA_H); const v = sh.getDataRange().getValues(); const docs = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i]; if (!r[0]) continue; const ts = Number(r[1]) || 0;
    if (since && ts <= since) continue;
    let json = ''; for (let c = 4; c < r.length; c++) json += String(r[c] || '');
    docs.push({ key: String(r[0]), updatedAt: ts, updatedBy: String(r[2] || ''), deleted: r[3] === true || String(r[3]).toUpperCase() === 'TRUE', data: json && !(r[3] === true) ? JSON.parse(json) : null });
  }
  return docs;
}
function write_(key, data, by, del) {
  const sh = sheet_('data', DATA_H); const keys = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), 1).getValues().map(r => String(r[0]));
  let row = keys.indexOf(key) + 1; if (row < 1) row = sh.getLastRow() + 1;
  const json = del ? '' : JSON.stringify(data); const parts = [];
  for (let i = 0; i < json.length; i += CHUNK) parts.push(json.slice(i, i + CHUNK));
  const ts = Date.now();
  const width = Math.max(sh.getLastColumn(), 4 + Math.max(1, parts.length));
  const vals = [key, ts, by, !!del].concat(parts.length ? parts : ['']); while (vals.length < width) vals.push('');
  sh.getRange(row, 1, 1, width).setNumberFormat('@').setValues([vals.map(String)]);
  sh.getRange(row, 2).setNumberFormat('0').setValue(ts); sh.getRange(row, 4).setValue(!!del);
  return ts;
}

/* ═══════ สิทธิ์เข้าถึงข้อมูล (กรองที่ฝั่งฐานข้อมูล ไม่ใช่แค่ซ่อนหน้าจอ) ═══════ */
const full_ = u => u.role === 'admin' || u.role === 'manager';
const pid_ = key => String(key).replace(/^projects\//, '');
const arr_ = a => Array.isArray(a) ? a : [];
function assigned_(t, mid) { return !!mid && (arr_(t.assignees).indexOf(mid) >= 0 || Object.keys(t.daily || {}).some(d => arr_(t.daily[d]).indexOf(mid) >= 0)); }
function inProject_(p, mid) { return !!mid && (arr_(p.team).some(x => x && x.id === mid) || arr_(p.tasks).some(t => assigned_(t, mid))); }
function leads_(u, p) { return u.role === 'member' && !!u.memberId && arr_(p.team).some(x => x && x.id === u.memberId && x.lead === true); }
function canPlan_(u, p) { return full_(u) || leads_(u, p); }
function doc_(key) { return readAll_(0).find(d => d.key === key) || null; }
function members_() { const d = doc_('team/main'); return d && d.data ? arr_(d.data.members) : []; }

// โครงการที่ผู้ใช้ไม่มีสิทธิ์เห็น → ส่งเฉพาะข้อมูลวันเวลาเพื่อคำนวณ "ไม่ว่าง" (ไม่มีชื่อโครงการ ชื่องาน หรือ % ใด ๆ ที่ระบุตัวโครงการได้)
function shadow_(p) {
  return { id: 'x_' + hash_('shadow', String(p.id)).slice(0, 12), shadow: true, name: 'โครงการอื่น', code: '', color: '#98a1b2', startDate: p.startDate, workdays: p.workdays, holidays: p.holidays, status: p.status, updatedAt: p.updatedAt, createdAt: 0, team: [],
    tasks: arr_(p.tasks).map(t => ({ id: t.id, type: t.type, parent: t.parent, name: 'ไม่ว่าง', dur: t.dur, plannedStart: t.plannedStart, actualStart: t.actualStart, actualFinish: t.actualFinish, pct: t.pct, dp: t.dp, preds: t.preds, assignees: t.assignees, daily: t.daily, slots: t.slots, pslots: t.pslots })) };
}
function sync_(u, since, scope) {
  const time = Date.now(); const links = {};
  if (full_(u)) {
    users_().forEach(x => { if (x.memberId) links[x.memberId] = x.username; });
    const sc = u.role + '|' + u.memberId; const isFull = !since || (scope !== undefined && scope !== sc);
    return { ok: true, time: time, full: isFull, scope: sc, docs: readAll_(isFull ? 0 : since), user: pub_(u), links: links };
  }
  const all = readAll_(0); const team = all.find(d => d.key === 'team/main'); const members = team && team.data ? arr_(team.data.members) : [];
  const mid = members.some(m => m.id === u.memberId) ? u.memberId : '';
  const P = all.filter(d => d.key.indexOf('projects/') === 0 && !d.deleted && d.data);
  const vis = P.filter(d => inProject_(d.data, mid)); const led = vis.filter(d => leads_(u, d.data)); const hid = P.filter(d => vis.indexOf(d) < 0);
  const sc = hash_('scope', [u.role, mid, vis.map(d => d.key).join(','), led.map(d => d.key).join(',')].join('|'));
  const isFull = !since || scope !== sc;
  const docs = vis.filter(d => isFull || d.updatedAt > since);
  const teamCh = !!team && team.updatedAt > since;
  if (team && (isFull || docs.length || teamCh)) {
    const near = {}, mine = {}; if (mid) { near[mid] = 1; mine[mid] = 1; }
    vis.forEach(d => { const L = led.indexOf(d) >= 0; const add = id => { near[id] = 1; if (L) mine[id] = 1; };
      arr_(d.data.team).forEach(x => add(x.id)); arr_(d.data.tasks).forEach(t => { arr_(t.assignees).forEach(add); Object.keys(t.daily || {}).forEach(k => arr_(t.daily[k]).forEach(add)); }); });
    // เบอร์โทร/อีเมล เห็นเฉพาะของตัวเอง หรือคนในโครงการที่ตัวเองเป็นหัวหน้า
    const list = members.filter(m => near[m.id] || (led.length && m.active !== false)).map(m => { const o = Object.assign({}, m); if (!mine[m.id]) { delete o.phone; delete o.email; } return o; });
    docs.push({ key: 'team/main', updatedAt: team.updatedAt, updatedBy: '', deleted: false, data: { members: list } });
  }
  const out = { ok: true, time: time, full: isFull, scope: sc, docs: docs, user: Object.assign(pub_(u), { memberId: mid }) };
  if (isFull || hid.some(d => d.updatedAt > since)) out.shadow = led.length ? hid.filter(d => d.data.status !== 'closed').map(d => shadow_(d.data)) : [];
  return out;
}

/* ═══════ % ความก้าวหน้า + ประวัติการแก้ไข ═══════ */
const LOG_MAX = 40;
const isDate_ = s => typeof s === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(s);
function dpKeys_(t) { return Object.keys(t && t.dp || {}).filter(isDate_).sort(); }
function pctOf_(t) { const k = dpKeys_(t); return k.length ? Math.min(100, Math.round(k.reduce((s, d) => s + (+t.dp[d] || 0), 0) * 10) / 10) : (+(t && t.pct) || 0); }
function plog_(t, u, from, to, date, note) { t.plog = arr_(t.plog).concat([{ at: Date.now(), by: u.displayName || u.username, d: date || '', from: from, to: to, note: note || '' }]).slice(-LOG_MAX); }
function progress_(u, q) {
  if (u.role === 'viewer') return { ok: false, error: 'read_only' };
  const key = String(q.key); const ex = /^projects\//.test(key) ? doc_(key) : null; if (!ex || !ex.data) return { ok: false, error: 'forbidden' };
  const p = ex.data; const t = arr_(p.tasks).find(x => +x.id === +q.taskId && x.type !== 'summary');
  if (!t || !(canPlan_(u, p) || (assigned_(t, u.memberId) && members_().some(m => m.id === u.memberId)))) return { ok: false, error: 'forbidden' };
  const d = String(q.date), v0 = Number(q.value); const max = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  if (!isDate_(d) || d > max || !isFinite(v0) || v0 < 0 || v0 > 100) return { ok: false, error: 'วันที่หรือ % ไม่ถูกต้อง' };
  const from = pctOf_(t);
  if (!dpKeys_(t).length) { t.dp = {}; const est = q.est || {}; if (from > 0) Object.keys(est).filter(isDate_).forEach(k => { const n = +est[k]; if (isFinite(n) && n >= 0) t.dp[k] = n; });
    if (from > 0 && Math.abs(dpKeys_(t).reduce((s, k) => s + t.dp[k], 0) - from) > 0.5) { t.dp = {}; t.dp[isDate_(t.actualStart) && t.actualStart <= d ? t.actualStart : d] = from; } }
  const other = dpKeys_(t).reduce((s, k) => k === d ? s : s + (+t.dp[k] || 0), 0);
  t.dp[d] = Math.round(Math.max(0, Math.min(v0, 100 - other)) * 100) / 100;
  let c = 0, hit = ''; const ks = dpKeys_(t); ks.forEach(k => { c += +t.dp[k] || 0; if (!hit && c >= 99.995) hit = k; });
  t.pct = Math.min(100, Math.round(c * 10) / 10); const first = ks.find(k => +t.dp[k] > 0);
  if (first && (!t.actualStart || first < t.actualStart)) t.actualStart = first; t.actualFinish = hit || '';
  plog_(t, u, from, t.pct, d, String(q.note || '').trim().slice(0, 500)); p.updatedAt = Date.now();
  const ts = write_(key, p, u.username, false); log_(u.username, 'progress', key + '#' + t.id + ' ' + from + '→' + t.pct);
  return { ok: true, doc: { key: key, updatedAt: ts, updatedBy: u.username, deleted: false, data: p } };
}
function set_(u, q) {
  const key = String(q.key), del = q.action === 'delete', isP = key.indexOf('projects/') === 0; const ex = doc_(key); const old = ex && !ex.deleted ? ex.data : null;
  if (!full_(u) && !(isP && !del && old && leads_(u, old))) return { ok: false, error: 'forbidden' };
  if (del) { const ts = write_(key, null, u.username, true); log_(u.username, 'delete', key); return { ok: true, updatedAt: ts }; }
  if (!q.data || typeof q.data !== 'object') return { ok: false, error: 'bad_data' };
  // กันบันทึกทับ: ถ้ามีคนอื่นบันทึกหลังจากที่เครื่องนี้โหลดไป ให้ส่งข้อมูลล่าสุดกลับไปรวมก่อน
  if (ex && q.base === undefined) return { ok: false, error: 'โปรแกรมเป็นรุ่นเก่า กรุณารีเฟรชหน้าเว็บ (Ctrl+F5)' };
  if (ex && Number(q.base) !== ex.updatedAt) return { ok: true, conflict: true, doc: ex };
  const data = q.data;
  if (isP) {
    const was = {}; arr_(old && old.tasks).forEach(t => { was[t.id] = t; });
    arr_(data.tasks).forEach(t => { const o = was[t.id]; if (o && o.plog) t.plog = o.plog; else delete t.plog; const a = pctOf_(o), b = pctOf_(t); if (t.type !== 'summary' && a !== b) plog_(t, u, a, b); });
    if (!full_(u)) { const L = {}; arr_(old.team).forEach(x => { if (x.lead === true) L[x.id] = 1; }); // หัวหน้าโครงการแต่งตั้งหัวหน้าเพิ่มเองไม่ได้
      data.team = arr_(data.team).map(x => { const o = Object.assign({}, x); if (L[x.id]) o.lead = true; else delete o.lead; return o; }); }
  }
  const ts = write_(key, data, u.username, false); log_(u.username, 'set', key); return { ok: true, updatedAt: ts };
}

/* ═══════ เชื่อมบัญชีผู้ใช้ ↔ บุคลากร ═══════ */
function saveMembers_(list, by) { return write_('team/main', { members: list, updatedAt: Date.now() }, by, false); }
function resolveLink_(q, username, by) { // คืนค่า undefined = ไม่เปลี่ยน, '' = ไม่เชื่อม, id = เชื่อม
  if (q.newMember) {
    const n = q.newMember, name = String(n.name || '').trim().slice(0, 80); if (!name) throw new Error('กรุณาระบุชื่อบุคลากร');
    const list = members_(); const id = 'm_' + Utilities.getUuid().replace(/-/g, '').slice(0, 14);
    list.push({ id: id, name: name, abbr: '', role: String(n.role || '').slice(0, 80), dept: String(n.dept || '').slice(0, 80), phone: '', email: '', active: true, color: /^#[0-9a-f]{6}$/i.test(n.color) ? n.color : '#2f6fed', leaves: [] });
    saveMembers_(list, by); return id;
  }
  if (q.memberId === undefined) return undefined; const id = String(q.memberId || ''); if (!id) return '';
  if (!members_().some(m => m.id === id)) throw new Error('ไม่พบบุคลากรที่เลือก');
  const other = users_().find(x => x.memberId === id && x.username !== username); if (other) throw new Error('บุคลากรคนนี้เชื่อมกับผู้ใช้ ' + other.username + ' อยู่แล้ว');
  return id;
}
function mergeMembers_(u, from, to) {
  const list = members_(), a = list.find(m => m.id === from), b = list.find(m => m.id === to); if (!a || !b || from === to) return { ok: false, error: 'ไม่พบบุคลากรที่เลือก' };
  const us = users_(), ua = us.find(x => x.memberId === from), ub = us.find(x => x.memberId === to);
  if (ua && ub) return { ok: false, error: 'ทั้งสองชื่อเชื่อมกับบัญชีผู้ใช้อยู่ (' + ua.username + ', ' + ub.username + ') — ยกเลิกการเชื่อมหนึ่งบัญชีก่อน' };
  const sw = ids => { const o = []; arr_(ids).forEach(x => { const y = x === from ? to : x; if (o.indexOf(y) < 0) o.push(y); }); return o; }; let n = 0;
  readAll_(0).forEach(d => {
    if (d.key.indexOf('projects/') !== 0 || d.deleted || !d.data || !(inProject_(d.data, from) || JSON.stringify(d.data).indexOf(from) >= 0)) return; const p = d.data;
    const ta = arr_(p.team).find(x => x.id === from), tb = arr_(p.team).find(x => x.id === to);
    if (ta && tb) { if (ta.lead) tb.lead = true; if (!tb.role) tb.role = ta.role; p.team = p.team.filter(x => x !== ta); } else if (ta) ta.id = to;
    arr_(p.tasks).forEach(t => { t.assignees = sw(t.assignees); Object.keys(t.daily || {}).forEach(k => { t.daily[k] = sw(t.daily[k]); });
      Object.keys(t.pslots || {}).forEach(k => { const i = k.indexOf('|'); if (k.slice(i + 1) !== from) return; const nk = k.slice(0, i + 1) + to; if (!t.pslots[nk]) t.pslots[nk] = t.pslots[k]; delete t.pslots[k]; }); });
    p.updatedAt = Date.now(); write_(d.key, p, u.username, false); n++;
  });
  ['abbr', 'role', 'dept', 'phone', 'email'].forEach(k => { if (!b[k] && a[k]) b[k] = a[k]; });
  b.leaves = arr_(b.leaves).concat(arr_(a.leaves)).filter((x, i, z) => z.indexOf(x) === i).sort();
  if (ua) sheet_('users', USER_H).getRange(ua.row, 11).setValue(to);
  saveMembers_(list.filter(m => m.id !== from), u.username); log_(u.username, 'merge_member', a.name + ' → ' + b.name);
  return { ok: true, projects: n };
}

/* ═══════ ปฏิทิน Google (ลงนัดเมื่อผู้ใช้กดสั่งเท่านั้น) ═══════ */
const CAL_H = ['key', 'eventId', 'hash', 'batch', 'createdBy', 'updatedAt', 'title', 'start'];
// ลงในปฏิทินหลักของบัญชีที่ติดตั้งสคริปต์ (performaxteam@gmail.com) สี Flamingo — ตั้ง Script Property "calendarId" เพื่อใช้ปฏิทินอื่น
const CAL_NAME = 'ปฏิทินหลัก performaxteam@gmail.com';
function authorizeCalendar() { const c = primCal_(); return c.getName(); }   // กด "เรียกใช้" ฟังก์ชันนี้ 1 ครั้งเพื่ออนุญาตสิทธิ์ปฏิทิน
function primCal_() {
  const id = PropertiesService.getScriptProperties().getProperty('calendarId');
  if (id) { const c = CalendarApp.getCalendarById(id); if (c) return c; }
  return CalendarApp.getDefaultCalendar();
}
function calRows_() {
  const sh = sheet_('calendar', CAL_H); const v = sh.getDataRange().getValues(); const out = {};
  for (let i = 1; i < v.length; i++) if (v[i][0]) out[String(v[i][0])] = { row: i + 1, key: String(v[i][0]), eventId: String(v[i][1]), hash: String(v[i][2]), batch: String(v[i][3]), title: String(v[i][6]), start: String(v[i][7]) };
  return out;
}
function calStatus_(prefix) { const r = calRows_(); return Object.values(r).filter(x => x.key.indexOf(prefix) === 0).map(x => ({ key: x.key, hash: x.hash, batch: x.batch, title: x.title, start: x.start })); }
function setGuests_(ev, emails) {
  const want = new Set((emails || []).map(e => String(e).toLowerCase())); const have = ev.getGuestList().map(g => g.getEmail().toLowerCase());
  have.forEach(e => { if (!want.has(e)) ev.removeGuest(e); }); want.forEach(e => { if (have.indexOf(e) < 0) ev.addGuest(e); });
}
function calPush_(q, user) {
  const c = primCal_(); const sh = sheet_('calendar', CAL_H); const rows = calRows_(); const batch = 'b' + Date.now();
  const res = { created: 0, updated: 0, deleted: 0, batch: batch, errors: [] };
  (q.deletes || []).forEach(key => {
    const r = rows[key]; if (!r) return;
    try { const ev = c.getEventById(r.eventId); if (ev) ev.deleteEvent(); } catch (e) {}
    sh.getRange(r.row, 1, 1, CAL_H.length).clearContent(); res.deleted++;
  });
  (q.events || []).slice(0, 300).forEach(e => {
    try {
      const st = new Date(e.start), en = new Date(e.end); const r = rows[e.key];
      let ev = null; if (r && r.eventId) { try { ev = c.getEventById(r.eventId); } catch (x) { ev = null; } }
      if (ev) {
        ev.setTitle(e.title); ev.setTime(st, en); ev.setDescription(e.description || ''); if (q.invite) setGuests_(ev, e.guests);
        sh.getRange(r.row, 1, 1, CAL_H.length).setValues([[e.key, ev.getId(), e.hash, r.batch, user, new Date(), e.title, e.start]]); res.updated++;
      } else {
        const opt = { description: e.description || '' }; if (q.invite && e.guests && e.guests.length) { opt.guests = e.guests.join(','); opt.sendInvites = true; }
        ev = c.createEvent(e.title, st, en, opt); try { ev.setColor(CalendarApp.EventColor.PALE_RED); ev.setTag('pmisKey', e.key); } catch (x) {}
        const vals = [[e.key, ev.getId(), e.hash, batch, user, new Date(), e.title, e.start]];
        if (r) sh.getRange(r.row, 1, 1, CAL_H.length).setValues(vals); else sh.appendRow(vals[0]);
        res.created++;
      }
    } catch (err) { res.errors.push(e.key + ': ' + err.message); }
  });
  return res;
}
function calUndo_(batch) {
  const c = primCal_(); const sh = sheet_('calendar', CAL_H); let n = 0;
  Object.values(calRows_()).filter(r => r.batch === batch).forEach(r => { try { const ev = c.getEventById(r.eventId); if (ev) ev.deleteEvent(); } catch (e) {} sh.getRange(r.row, 1, 1, CAL_H.length).clearContent(); n++; });
  return n;
}

function route_(q) {
  const a = q.action;
  if (a === 'ping') return { ok: true, time: Date.now(), needSetup: users_().length === 0 };
  if (a === 'login') {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      const us = users_(); const name = String(q.username || '').trim().toLowerCase(); const pass = String(q.password || '');
      if (!name || !pass) return { ok: false, error: 'กรอกชื่อผู้ใช้และรหัสผ่าน' };
      const cache = CacheService.getScriptCache(), fk = 'fail_' + hash_('f', name).slice(0, 24), fails = Number(cache.get(fk)) || 0;
      if (fails >= 8) return { ok: false, error: 'ใส่รหัสผ่านผิดหลายครั้ง กรุณารอ 10 นาทีแล้วลองใหม่' };
      let u = us.find(x => x.username.toLowerCase() === name);
      if (!us.length) { // first user becomes admin
        if (pass.length < PW_MIN) return { ok: false, error: 'รหัสผ่านต้องมีอย่างน้อย ' + PW_MIN + ' ตัวอักษร' };
        const salt = Utilities.getUuid(); sheet_('users', USER_H).appendRow([name, q.displayName || name, 'admin', salt, hash_(salt, pass), true, new Date(), new Date()]);
        u = users_()[0]; log_(name, 'create_admin');
      } else if (!u || hash_(u.salt, pass) !== u.passHash) { cache.put(fk, String(fails + 1), 600); return { ok: false, error: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง' }; }
      else if (u.status === 'pending') return { ok: false, error: 'บัญชีนี้ส่งคำขอแล้ว กำลังรอผู้ดูแลระบบอนุมัติ' };
      else if (u.status === 'rejected') return { ok: false, error: 'คำขอสมัครใช้งานนี้ไม่ได้รับอนุมัติ — ติดต่อผู้ดูแลระบบ' };
      else if (!u.active) return { ok: false, error: 'บัญชีนี้ถูกปิดการใช้งาน — ติดต่อผู้ดูแลระบบ' };
      cache.remove(fk);
      const tok = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); tokPut_(tok, u.username);
      sheet_('users', USER_H).getRange(u.row, 8).setValue(new Date()); log_(u.username, 'login');
      return { ok: true, token: tok, user: pub_(u) };
    } finally { lock.releaseLock(); }
  }
  if (a === 'register') {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      const us = users_(); if (!us.length) return { ok: false, error: 'ระบบยังไม่มีผู้ดูแล — กรุณาสร้างบัญชีผู้ดูแลระบบจากหน้าเข้าสู่ระบบก่อน' };
      const name = String(q.username || '').trim().toLowerCase(); const dn = String(q.displayName || '').trim().slice(0, 80);
      if (!/^[a-z0-9._-]{2,40}$/.test(name)) return { ok: false, error: 'ชื่อผู้ใช้ใช้ได้เฉพาะ a-z 0-9 . _ - (2–40 ตัว)' };
      if (!dn) return { ok: false, error: 'กรุณากรอกชื่อ-นามสกุล' };
      if (String(q.password || '').length < PW_MIN) return { ok: false, error: 'รหัสผ่านต้องมีอย่างน้อย ' + PW_MIN + ' ตัวอักษร' };
      if (us.some(x => x.username.toLowerCase() === name)) return { ok: false, error: 'ชื่อผู้ใช้นี้มีผู้ใช้แล้ว กรุณาเลือกชื่ออื่น' };
      if (us.filter(x => x.status === 'pending').length >= 50) return { ok: false, error: 'มีคำขอรออนุมัติจำนวนมาก กรุณาติดต่อผู้ดูแลระบบ' };
      const salt = Utilities.getUuid();
      sheet_('users', USER_H).appendRow([name, dn, 'viewer', salt, hash_(salt, String(q.password)), false, new Date(), '', 'pending', String(q.note || '').slice(0, 200)]);
      log_(name, 'register'); return { ok: true };
    } finally { lock.releaseLock(); }
  }
  const u = auth_(q.token);
  if (a === 'me') return { ok: true, user: pub_(u) };
  if (a === 'pendingCount') return { ok: true, count: u.role === 'admin' ? users_().filter(x => x.status === 'pending').length : 0 };
  if (a === 'logout') { PropertiesService.getScriptProperties().deleteProperty('tk_' + q.token); return { ok: true }; }
  if (a === 'all') return sync_(u, 0);
  if (a === 'since') return sync_(u, Number(q.since) || 0, q.scope);
  if (a === 'changePassword') {
    if (hash_(u.salt, String(q.oldPassword || '')) !== u.passHash) return { ok: false, error: 'รหัสผ่านเดิมไม่ถูกต้อง' };
    if (String(q.newPassword || '').length < PW_MIN) return { ok: false, error: 'รหัสผ่านใหม่ต้องมีอย่างน้อย ' + PW_MIN + ' ตัวอักษร' };
    const salt = Utilities.getUuid(); sheet_('users', USER_H).getRange(u.row, 4, 1, 2).setValues([[salt, hash_(salt, String(q.newPassword))]]); log_(u.username, 'change_password');
    return { ok: true };
  }
  if (a === 'set' || a === 'delete' || a === 'progress') {
    if (u.role === 'viewer') return { ok: false, error: 'read_only' };
    if (!/^(projects\/[\w.:@+~-]+|team\/main)$/.test(String(q.key))) return { ok: false, error: 'bad_key' };
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try { return a === 'progress' ? progress_(u, q) : set_(u, q); } finally { lock.releaseLock(); }
  }
  if (a === 'calStatus' || a === 'calPush' || a === 'calUndo') {
    const okP = {}; // โครงการที่ผู้ใช้มีสิทธิ์กับปฏิทิน: ดูสถานะ = อยู่ในทีม, ลง/ลบนัด = วางแผนได้
    const may = key => { if (full_(u)) return true; const id = String(key).split('|')[0]; if (!(id in okP)) { const d = doc_('projects/' + id); okP[id] = !!(d && d.data && (a === 'calStatus' ? inProject_(d.data, u.memberId) : leads_(u, d.data))); } return okP[id]; };
    if (a === 'calStatus') return may(q.prefix || '') ? { ok: true, items: calStatus_(String(q.prefix || '')), calendar: CAL_NAME } : { ok: false, error: 'forbidden' };
    const lock = LockService.getScriptLock(); lock.waitLock(25000);
    try {
      if (a === 'calPush') { if (!(q.events || []).every(e => may(e.key)) || !(q.deletes || []).every(may)) return { ok: false, error: 'forbidden' };
        const r = calPush_(q, u.username); log_(u.username, 'calendar_push', (q.events || []).length + ' events / ' + (q.deletes || []).length + ' deletes'); return Object.assign({ ok: true, calendar: CAL_NAME }, r); }
      if (!Object.values(calRows_()).filter(r => r.batch === String(q.batch || '')).every(r => may(r.key))) return { ok: false, error: 'forbidden' };
      const n = calUndo_(String(q.batch || '')); log_(u.username, 'calendar_undo', q.batch); return { ok: true, deleted: n };
    } finally { lock.releaseLock(); }
  }
  if (a === 'users') { if (u.role !== 'admin') return { ok: false, error: 'admin_only' }; return { ok: true, users: users_().map(pub_) }; }
  if (a === 'saveUser' || a === 'mergeMembers') {
    if (u.role !== 'admin') return { ok: false, error: 'admin_only' };
    const lock = LockService.getScriptLock(); lock.waitLock(25000);
    try { return a === 'mergeMembers' ? mergeMembers_(u, String(q.from), String(q.to)) : saveUser_(u, q); } finally { lock.releaseLock(); }
  }
  return { ok: false, error: 'unknown_action' };
}
function saveUser_(u, q) {
    const short = p => String(p || '').length < PW_MIN;
    const name = String(q.username || '').trim().toLowerCase(); if (!/^[a-z0-9._-]{2,40}$/.test(name)) return { ok: false, error: 'ชื่อผู้ใช้ใช้ได้เฉพาะ a-z 0-9 . _ - (2–40 ตัว)' };
    const role = role_(q.role);
    const sh = sheet_('users', USER_H); const ex = users_().find(x => x.username === name);
    if (ex) {
      if (ex.username === u.username && (role !== 'admin' || q.active === false)) return { ok: false, error: 'เปลี่ยนสิทธิ์หรือปิดบัญชีของตัวเองไม่ได้' };
      if (q.password && short(q.password)) return { ok: false, error: 'รหัสผ่านต้องมีอย่างน้อย ' + PW_MIN + ' ตัวอักษร' };
      const mid = q.decision === 'reject' ? undefined : resolveLink_(q, name, u.username); if (mid !== undefined) sh.getRange(ex.row, 11).setValue(mid);
      sh.getRange(ex.row, 2, 1, 2).setValues([[q.displayName || name, role]]); sh.getRange(ex.row, 6).setValue(q.active !== false);
      if (q.decision === 'approve') { sh.getRange(ex.row, 6).setValue(true); sh.getRange(ex.row, 9).setValue(''); }
      else if (q.decision === 'reject') { sh.getRange(ex.row, 6).setValue(false); sh.getRange(ex.row, 9).setValue('rejected'); }
      else if (ex.status === 'pending') sh.getRange(ex.row, 6).setValue(false);
      if (q.password) { const salt = Utilities.getUuid(); sh.getRange(ex.row, 4, 1, 2).setValues([[salt, hash_(salt, String(q.password))]]); }
    } else {
      if (short(q.password)) return { ok: false, error: 'ต้องกำหนดรหัสผ่านเริ่มต้น (อย่างน้อย ' + PW_MIN + ' ตัวอักษร)' };
      const mid = resolveLink_(q, name, u.username) || '';
      const salt = Utilities.getUuid(); sh.appendRow([name, q.displayName || name, role, salt, hash_(salt, String(q.password)), true, new Date(), '', '', '', mid]);
    }
    log_(u.username, q.decision ? q.decision + '_user' : 'save_user', name); return { ok: true, users: users_().map(pub_) };
}

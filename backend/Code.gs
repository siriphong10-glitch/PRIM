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
// บุคคลภายนอก (งานควบคุมงาน): contractor = ผู้รับจ้าง · owner = เจ้าของงาน — เห็นเฉพาะโครงการควบคุมงานที่ถูกเพิ่มชื่อ และไม่เห็นบุคลากรของบริษัท
const ROLES = ['admin', 'manager', 'member', 'viewer', 'contractor', 'owner'];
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
const isSite_ = p => !!p && p.kind === 'site';
const ext_ = u => u.role === 'contractor' || u.role === 'owner';
const guest_ = (u, p) => ext_(u) && isSite_(p) && arr_(p.guests).some(g => g && g.u === u.username);
const planOpen_ = p => !isSite_(p) || !p.sv || p.sv.state === 'draft';   // งานควบคุมงาน: แก้แผนได้เฉพาะตอนเป็นร่าง
function leads_(u, p) { return planOpen_(p) && u.role === 'member' && !!u.memberId && arr_(p.team).some(x => x && x.id === u.memberId && x.lead === true); }
function conPlan_(u, p) { return u.role === 'contractor' && guest_(u, p) && planOpen_(p); }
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
  if (ext_(u)) return syncExt_(u, since, scope);
  if (full_(u)) {
    const guests = []; users_().forEach(x => { if (x.memberId) links[x.memberId] = x.username; if (ext_(x) && x.active) guests.push({ u: x.username, name: x.displayName, role: x.role }); });
    const sc = u.role + '|' + u.memberId; const isFull = !since || (scope !== undefined && scope !== sc);
    return { ok: true, time: time, full: isFull, scope: sc, docs: readAll_(isFull ? 0 : since), user: pub_(u), links: links, guests: guests };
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
  if (isFull || hid.some(d => d.updatedAt > since)) out.shadow = led.length ? hid.filter(d => d.data.status !== 'closed' && !isSite_(d.data)).map(d => shadow_(d.data)) : [];
  return out;
}

/* ═══════ % ความก้าวหน้า + ประวัติการแก้ไข ═══════ */
const LOG_MAX = 40;
const isDate_ = s => typeof s === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(s);
function dpKeys_(t) { return Object.keys(t && t.dp || {}).filter(isDate_).sort(); }
function pctOf_(t) { const k = dpKeys_(t); return k.length ? Math.min(100, Math.round(k.reduce((s, d) => s + (+t.dp[d] || 0), 0) * 10) / 10) : (+(t && t.pct) || 0); }
function plog_(t, u, from, to, date, note) { t.plog = arr_(t.plog).concat([{ at: Date.now(), by: u.displayName || u.username, d: date || '', from: from, to: to, note: note || '' }]).slice(-LOG_MAX); }
function dpInit_(t, est, d) { // งานเดิมที่มีแค่ % สะสม → ใช้ค่ากระจายรายวันที่โปรแกรมคำนวณมา (ตรวจผลรวมก่อนใช้)
  if (dpKeys_(t).length) return; const from = pctOf_(t); t.dp = {}; if (!(from > 0)) return;
  Object.keys(est || {}).filter(isDate_).forEach(k => { const n = +est[k]; if (isFinite(n) && n >= 0) t.dp[k] = n; });
  if (Math.abs(dpKeys_(t).reduce((s, k) => s + t.dp[k], 0) - from) > 0.5) { t.dp = {}; t.dp[isDate_(t.actualStart) && t.actualStart <= d ? t.actualStart : d] = from; }
}
function dpSync_(t) {
  let c = 0, hit = ''; const ks = dpKeys_(t); ks.forEach(k => { c += +t.dp[k] || 0; if (!hit && c >= 99.995) hit = k; });
  t.pct = Math.min(100, Math.round(c * 10) / 10); const first = ks.find(k => +t.dp[k] > 0);
  if (first && (!t.actualStart || first < t.actualStart)) t.actualStart = first; t.actualFinish = hit || '';
}
function progress_(u, q) {
  if (u.role === 'viewer' || ext_(u)) return { ok: false, error: 'read_only' };
  const key = String(q.key); const ex = /^projects\//.test(key) ? doc_(key) : null; if (!ex || !ex.data) return { ok: false, error: 'forbidden' };
  const p = ex.data; if (isSite_(p)) return { ok: false, error: 'โครงการนี้เป็นงานควบคุมงาน — บันทึก % ผ่านหน้าตรวจความก้าวหน้า' };
  const t = arr_(p.tasks).find(x => +x.id === +q.taskId && x.type !== 'summary');
  if (!t || !(canPlan_(u, p) || (assigned_(t, u.memberId) && members_().some(m => m.id === u.memberId)))) return { ok: false, error: 'forbidden' };
  const d = String(q.date), v0 = Number(q.value); const max = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  if (!isDate_(d) || d > max || !isFinite(v0) || v0 < 0 || v0 > 100) return { ok: false, error: 'วันที่หรือ % ไม่ถูกต้อง' };
  const from = pctOf_(t);
  dpInit_(t, q.est, d);
  const other = dpKeys_(t).reduce((s, k) => k === d ? s : s + (+t.dp[k] || 0), 0);
  t.dp[d] = Math.round(Math.max(0, Math.min(v0, 100 - other)) * 100) / 100;
  dpSync_(t);
  plog_(t, u, from, t.pct, d, String(q.note || '').trim().slice(0, 500)); p.updatedAt = Date.now();
  const ts = write_(key, p, u.username, false); log_(u.username, 'progress', key + '#' + t.id + ' ' + from + '→' + t.pct);
  return { ok: true, doc: { key: key, updatedAt: ts, updatedBy: u.username, deleted: false, data: p } };
}
function set_(u, q) {
  const key = String(q.key), del = q.action === 'delete', isP = key.indexOf('projects/') === 0; const ex = doc_(key); const old = ex && !ex.deleted ? ex.data : null;
  const con = !!old && conPlan_(u, old) && isP && !del;
  if (!full_(u) && !con && !(isP && !del && old && leads_(u, old))) return { ok: false, error: 'forbidden' };
  if (del) { const ts = write_(key, null, u.username, true); log_(u.username, 'delete', key); return { ok: true, updatedAt: ts }; }
  if (!q.data || typeof q.data !== 'object') return { ok: false, error: 'bad_data' };
  // กันบันทึกทับ: ถ้ามีคนอื่นบันทึกหลังจากที่เครื่องนี้โหลดไป ให้ส่งข้อมูลล่าสุดกลับไปรวมก่อน
  if (ex && q.base === undefined) return { ok: false, error: 'โปรแกรมเป็นรุ่นเก่า กรุณารีเฟรชหน้าเว็บ (Ctrl+F5)' };
  if (ex && Number(q.base) !== ex.updatedAt) return { ok: true, conflict: true, doc: view_(u, ex) };
  const data = con ? conMerge_(old, q.data) : q.data;
  if (isP) {
    siteKeep_(u, old, data);
    const was = {}; arr_(old && old.tasks).forEach(t => { was[t.id] = t; });
    arr_(data.tasks).forEach(t => { const o = was[t.id]; if (o && o.plog) t.plog = o.plog; else delete t.plog; const a = pctOf_(o), b = pctOf_(t); if (t.type !== 'summary' && a !== b) plog_(t, u, a, b); });
    if (!full_(u) && !con) { const L = {}; arr_(old.team).forEach(x => { if (x.lead === true) L[x.id] = 1; }); // หัวหน้าโครงการแต่งตั้งหัวหน้าเพิ่มเองไม่ได้
      data.team = arr_(data.team).map(x => { const o = Object.assign({}, x); if (L[x.id]) o.lead = true; else delete o.lead; return o; }); }
  }
  const ts = write_(key, data, u.username, false); log_(u.username, 'set', key); return { ok: true, updatedAt: ts };
}

/* ═══════ งานควบคุมงานก่อสร้าง (kind = 'site') ═══════
 * sv.state: draft = ร่างแผน · sent = รออนุมัติ · ok = อนุมัติแล้ว (ล็อก)
 * sv.base[]: แผนที่อนุมัติแต่ละ Rev. {rev, at, by, reason, plan: {taskId: [วันเริ่ม, วันเสร็จ, น้ำหนัก]}}
 * sv.rounds[]: รอบรายสัปดาห์ {id: วันตัดรอบ, items: {taskId: {c: % เสนอ, q: ปริมาณ, n: หมายเหตุ, s: d|s|ok|adj|ret, v: % รับรอง, rn: เหตุผล, p: ครั้งก่อน}}}
 * sv.amend (ในร่าง): สัญญาแก้ไขเพิ่มเติม {no, date, days: เพิ่ม/ลดวัน, value: มูลค่าสัญญาใหม่} → เมื่ออนุมัติจะต่อท้าย contract.ext[]
 * base[k].end: ภาพของแผนเดิม ณ วันที่เลิกใช้ {at, date, ver, con, cal, t[]} ใช้เปิดดูย้อนหลัง · base[k].from = [% ก่อนเปลี่ยน, % หลังคิดใหม่] · base[k].carry = {taskId: [% เดิม, % ใหม่]}
 * % ในแผนงาน (dp/pct) = ค่าที่รับรองแล้วเท่านั้น และเปลี่ยนได้เฉพาะตอนปิดรอบโดยผู้ดูแลระบบ/ผู้จัดการ */
const today_ = () => Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
const addDay_ = (d, n) => new Date(Date.parse(d + 'T00:00:00Z') + n * 864e5).toISOString().slice(0, 10);
function nextCut_(sv) {
  const last = arr_(sv.rounds).filter(x => x.closedAt).map(x => x.id).sort().pop() || ''; let d = today_(); if (last >= d) d = addDay_(last, 1);
  const cut = isFinite(+sv.cut) ? +sv.cut : 6; for (let i = 0; i < 7; i++) { if (new Date(d + 'T00:00:00Z').getUTCDay() === cut) break; d = addDay_(d, 1); } return d;
}
const w_ = t => t.weight !== '' && t.weight != null && isFinite(+t.weight) ? +t.weight : Math.max(1, +t.dur || 0);
const leaf_ = p => arr_(p.tasks).filter(t => t.type !== 'summary');
function total_(p, fn) { let w = 0, a = 0; leaf_(p).forEach(t => { const k = w_(t); w += k; a += k * fn(t) / 100; }); return w ? Math.round(a / w * 10000) / 100 : 0; }
const PLAN_F = ['id', 'type', 'parent', 'name', 'abbr', 'wbs', 'dur', 'plannedStart', 'weight', 'note', 'preds', 'qty', 'unit'];
const num_ = v => v !== '' && v != null && isFinite(+v) && +v > 0 ? +v : 0;
// % ของงานเดิมเมื่อเนื้องานเปลี่ยน: มีปริมาณ → ปริมาณที่ทำแล้ว/ปริมาณใหม่ · ไม่มีปริมาณแต่มูลค่าเปลี่ยน → มูลค่างานที่ทำแล้ว/มูลค่าใหม่ · นอกนั้นคง % เดิม
function carry_(o, n) {
  const pct = pctOf_(o), q0 = num_(o.qty), q1 = num_(n.qty), w0 = num_(o.weight), w1 = num_(n.weight);
  if (q0 && q1 && String(o.unit || '') === String(n.unit || '')) { if (q0 === q1) return { pct: pct, same: true }; const done = pct * q0 / 100; return { pct: Math.min(100, Math.round(done / q1 * 10000) / 100), over: done > q1 * 1.002, done: done }; }
  if (w0 && w1 && w0 !== w1) return { pct: Math.min(100, Math.round(pct * w0 / w1 * 100) / 100) };
  return { pct: pct, same: q0 === q1 };
}
function rescale_(t, v) { // ปรับ % สะสมรายวันให้รวมเท่าค่าใหม่ โดยคงวันที่ทำงานเดิม
  const ks = dpKeys_(t), from = ks.reduce((s, k) => s + (+t.dp[k] || 0), 0); if (!(v > 0)) { delete t.dp; t.pct = 0; t.actualFinish = ''; return; }
  if (!ks.length || !(from > 0)) { t.pct = Math.round(v * 10) / 10; if (v < 99.995) t.actualFinish = ''; return; }
  let sum = 0; ks.forEach(k => { t.dp[k] = Math.round(t.dp[k] * v / from * 100) / 100; sum += t.dp[k]; }); const z = ks[ks.length - 1]; t.dp[z] = Math.round((t.dp[z] + v - sum) * 100) / 100; dpSync_(t);
}
function snapEnd_(p, now, ver) {
  const keep = ['id', 'type', 'parent', 'name', 'wbs', 'dur', 'plannedStart', 'weight', 'qty', 'unit', 'preds', 'pct', 'dp', 'actualStart', 'actualFinish'];
  return JSON.parse(JSON.stringify({ at: now, date: today_(), ver: ver, con: p.contract || {}, cal: { startDate: p.startDate, workdays: p.workdays, holidays: p.holidays }, t: arr_(p.tasks).map(t => { const o = {}; keep.forEach(k => { const v = t[k]; if (v !== undefined && v !== '' && v !== null && !(Array.isArray(v) && !v.length)) o[k] = v; }); return o; }) }));
}
function amend_(a) { // ตรวจข้อมูลสัญญาแก้ไขเพิ่มเติม; คืนค่า null = ไม่แก้สัญญา, ข้อความ = ไม่ถูกต้อง
  if (!a) return null; const days = a.days === '' || a.days == null ? 0 : Number(a.days), value = a.value === '' || a.value == null ? '' : Number(a.value);
  if (!isFinite(days) || Math.round(days) !== days || Math.abs(days) > 3650) return 'จำนวนวันที่ขยายไม่ถูกต้อง'; if (value !== '' && !(isFinite(value) && value > 0)) return 'มูลค่าสัญญาใหม่ไม่ถูกต้อง';
  if (a.date && !isDate_(a.date)) return 'วันที่แก้ไขสัญญาไม่ถูกต้อง'; return { no: String(a.no || '').trim().slice(0, 60), date: a.date || '', days: days, value: value };
}
function conMerge_(old, inp) { // ผู้รับจ้างแก้ได้เฉพาะข้อมูลแผน ส่วนอื่นใช้ค่าในฐานข้อมูล
  const d = JSON.parse(JSON.stringify(old)); const was = {}; arr_(old.tasks).forEach(t => { was[t.id] = t; });
  d.tasks = arr_(inp.tasks).map(t => { const o = Object.assign({ actualStart: '', actualFinish: '', pct: 0, assignees: [], daily: {}, slots: ['AM', 'PM'], pslots: {} }, was[t.id] ? JSON.parse(JSON.stringify(was[t.id])) : {}); PLAN_F.forEach(k => { if (t[k] !== undefined) o[k] = t[k]; }); return o; });
  ['startDate', 'workdays', 'holidays', 'nextTask'].forEach(k => { if (inp[k] !== undefined) d[k] = inp[k]; }); d.updatedAt = Date.now(); return d;
}
function siteKeep_(u, old, data) { // สิ่งที่เปลี่ยนผ่านการบันทึกแผนปกติไม่ได้
  if (!isSite_(old)) { if (isSite_(data)) data.sv = Object.assign({ mode: 'portal', cut: 6 }, data.sv || {}, { state: 'draft', base: [], rounds: [] }); return; }
  if (data.kind !== 'site' && !(full_(u) && data.kind === 'team' && !arr_(old.sv && old.sv.base).length)) data.kind = 'site';
  if (data.kind !== 'site') return;
  const n = data.sv || {}; data.sv = JSON.parse(JSON.stringify(old.sv || { state: 'draft', base: [], rounds: [] }));
  if (full_(u)) { if (n.mode === 'portal' || n.mode === 'self') data.sv.mode = n.mode; if (n.cut !== undefined && +n.cut >= 0 && +n.cut <= 6) data.sv.cut = +n.cut; }
  ['contract', 'guests', 'draftOf'].forEach(k => { if (k === 'draftOf' || !full_(u) || data[k] === undefined) { if (old[k] === undefined) delete data[k]; else data[k] = old[k]; } });
  if (arr_(old.sv && old.sv.base).length) { // อนุมัติแผนแล้ว: เนื้องาน เวลา และการแก้ไขสัญญา เปลี่ยนได้ผ่านการออก Rev. ใหม่เท่านั้น
    data.tasks = JSON.parse(JSON.stringify(arr_(old.tasks))); ['startDate', 'workdays', 'holidays', 'nextTask'].forEach(k => { data[k] = old[k]; });
    if (data.contract) data.contract = Object.assign({}, data.contract, { ext: arr_(old.contract && old.contract.ext) });
  }
  if (data.sv.state === 'ok' || !full_(u)) { const was = {}; arr_(old.tasks).forEach(t => { was[t.id] = t; });
    arr_(data.tasks).forEach(t => { const o = was[t.id] || {}; ['pct', 'actualStart', 'actualFinish'].forEach(k => { t[k] = o[k] === undefined ? (k === 'pct' ? 0 : '') : o[k]; }); if (o.dp) t.dp = o.dp; else delete t.dp; }); }
}
function view_(u, d) { // ข้อมูลที่บุคคลภายนอกเห็น
  if (!d || !d.data || !ext_(u)) return d; const p = JSON.parse(JSON.stringify(d.data)); const own = u.role === 'owner';
  p.team = []; p.owner = ''; p.guests = arr_(p.guests).filter(g => g.u === u.username);
  arr_(p.tasks).forEach(t => { t.assignees = []; t.daily = {}; t.pslots = {}; delete t.plog; });
  const sv = p.sv || {}; arr_(sv.base).forEach(b => { delete b.by; });
  sv.rounds = arr_(sv.rounds).filter(x => !own || x.closedAt).map(x => { delete x.prev; delete x.closedBy;
    if (own) { delete x.claim; delete x.sentBy; delete x.sentAt; delete x.log; Object.keys(x.items || {}).forEach(k => { const i = x.items[k]; if (i.s === 'ret' || i.v === undefined) delete x.items[k]; else x.items[k] = { v: i.v, p: i.p, s: 'ok' }; }); }
    else Object.keys(x.items || {}).forEach(k => { const i = x.items[k]; if (i.s === 'ok' || i.s === 'adj') { if (!x.closedAt && i.c === undefined) delete x.items[k]; } });
    return x; });
  if (own) { delete sv.note; delete sv.sentBy; } p.sv = sv;
  return { key: d.key, updatedAt: d.updatedAt, updatedBy: '', deleted: false, data: p };
}
function syncExt_(u, since, scope) {
  const time = Date.now(); const vis = readAll_(0).filter(d => d.key.indexOf('projects/') === 0 && !d.deleted && d.data && guest_(u, d.data) && !(u.role === 'owner' && d.data.draftOf));
  const sc = hash_('scope', u.role + '|' + vis.map(d => d.key).join(',')); const isFull = !since || scope !== sc;
  return { ok: true, time: time, full: isFull, scope: sc, docs: vis.filter(d => isFull || d.updatedAt > since).map(d => view_(u, d)).concat(isFull ? [{ key: 'team/main', updatedAt: 1, updatedBy: '', deleted: false, data: { members: [] } }] : []), user: Object.assign(pub_(u), { memberId: '' }), shadow: [] };
}
function site_(u, q) {
  const bad = m => ({ ok: false, error: m }); const key = String(q.key), op = String(q.op); const ex = doc_(key); const p = ex && !ex.deleted && ex.data;
  if (!isSite_(p) || !(full_(u) || guest_(u, p))) return bad('forbidden');
  const sv = p.sv = p.sv || { state: 'draft' }; sv.base = arr_(sv.base); sv.rounds = arr_(sv.rounds);
  const full = full_(u), con = u.role === 'contractor', who = u.displayName || u.username, now = Date.now(), byId = {}; leaf_(p).forEach(t => { byId[t.id] = t; });
  const txt = (x, n) => String(x || '').trim().slice(0, n || 500);
  const done = extra => { p.updatedAt = now; const ts = write_(key, p, u.username, false); log_(u.username, 'site_' + op, key + (extra ? ' ' + extra : '')); return { ok: true, doc: view_(u, { key: key, updatedAt: ts, updatedBy: u.username, deleted: false, data: p }) }; };
  // ── แผน ──
  if (op === 'planSend') { if (!con && !full) return bad('forbidden'); if (sv.state !== 'draft') return bad('แผนนี้ส่งไปแล้ว'); if (!leaf_(p).length) return bad('ยังไม่มีงานในแผน');
    sv.state = 'sent'; sv.sentAt = now; sv.sentBy = who; sv.note = txt(q.note); delete sv.ret; return done(); }
  if (op === 'planReturn') { if (!full) return bad('forbidden'); if (sv.state !== 'sent') return bad('ไม่มีแผนรออนุมัติ'); if (!txt(q.reason)) return bad('กรุณาระบุเหตุผล'); sv.state = 'draft'; sv.ret = { at: now, by: who, reason: txt(q.reason) }; return done(); }
  if (op === 'planApprove') {
    if (!full) return bad('forbidden'); if (Number(q.base) !== ex.updatedAt) return bad('แผนมีการแก้ไขระหว่างนี้ — ตรวจแผนล่าสุดแล้วอนุมัติอีกครั้ง');
    const snap = {}; for (const id in byId) { const a = (q.plan || {})[id]; if (!Array.isArray(a) || !isDate_(a[0]) || !isDate_(a[1]) || a[1] < a[0]) return bad('คำนวณวันของงาน "' + byId[id].name + '" ไม่ได้ — ตรวจงานก่อนหน้าที่วนซ้ำ'); snap[id] = [a[0], a[1], w_(byId[id])]; }
    if (!Object.keys(snap).length) return bad('ยังไม่มีงานในแผน');
    if (!p.draftOf) { const rev = sv.base.length; if (rev) return bad('แผนนี้อนุมัติแล้ว ใช้ "ปรับแผน / แก้สัญญา" เพื่อออก Rev. ใหม่'); sv.base.push({ rev: rev, at: now, by: who, reason: txt(q.reason) || 'แผนเริ่มต้น', plan: snap }); sv.state = 'ok'; delete sv.ret; delete sv.note; return done('Rev.' + rev); }
    const pk = 'projects/' + p.draftOf, pex = doc_(pk), par = pex && !pex.deleted && pex.data; if (!isSite_(par)) return bad('ไม่พบโครงการหลัก');
    const has = {}; arr_(p.tasks).forEach(t => { has[t.id] = t; }); const lost = leaf_(par).filter(t => pctOf_(t) > 0 && (!has[t.id] || has[t.id].type === 'summary')); if (lost.length) return bad('แผนใหม่ไม่มีงานที่รับรองความก้าวหน้าไปแล้ว: ' + lost.slice(0, 3).map(t => t.name).join(', ') + ' — ให้คงงานไว้แล้วลดปริมาณหรือมูลค่าเท่าที่ทำจริง');
    const cv = {}, chg = {}; for (const o of leaf_(par)) { const n = byId[o.id]; if (!n) { chg[o.id] = 1; continue; } const c = carry_(o, n); if (!c.same) chg[o.id] = 1; if (!(pctOf_(o) > 0) || c.same) continue;
      if (c.over) return bad('ปริมาณใหม่ของ "' + o.name + '" น้อยกว่าที่รับรองไปแล้ว (' + Math.round(c.done * 100) / 100 + ' ' + (o.unit || '') + ')'); let v = c.pct; const m = (q.carry || {})[o.id]; if (m !== undefined && m !== '') { v = Number(m); if (!isFinite(v) || v < 0 || v > 100) return bad('% คิดใหม่ของ "' + o.name + '" ต้องอยู่ระหว่าง 0–100'); v = Math.round(v * 100) / 100; } cv[o.id] = [pctOf_(o), v]; }
    const ord = arr_(par.sv && par.sv.rounds).find(x => !x.closedAt); if (ord) for (const k of Object.keys(ord.items || {})) { if (!chg[k]) continue; const i = ord.items[k], n = byId[k]; if (i.s === 's' || i.s === 'ok' || i.s === 'adj') return bad('รอบปัจจุบันมีรายการของงานที่เนื้องานเปลี่ยน ให้ตรวจและปิดรอบก่อน แล้วค่อยอนุมัติ Rev. ใหม่');
      const nq = n ? num_(n.qty) : 0; if (n && i.q !== undefined && nq && i.q <= nq) i.c = Math.round(i.q / nq * 1000) / 10; else delete ord.items[k]; }
    const raw = () => { let w = 0, a = 0; leaf_(par).forEach(t => { const k = w_(t); w += k; a += k * pctOf_(t); }); return w ? Math.round(a / w * 1e4) / 1e4 : 0; }, vOld = raw(), endSnap = snapEnd_(par, now, vOld), was = {}; arr_(par.tasks).forEach(t => { was[t.id] = t; });
    par.tasks = arr_(p.tasks).map(t => { const o = was[t.id], n = Object.assign({}, t); ['pct', 'actualStart', 'actualFinish', 'dp', 'plog', 'assignees', 'daily', 'pslots', 'slots'].forEach(k => { if (o && o[k] !== undefined) n[k] = o[k]; else if (k === 'dp' || k === 'plog') delete n[k]; else if (k === 'pct') n[k] = 0; else if (k === 'actualStart' || k === 'actualFinish') n[k] = ''; }); return n; });
    ['startDate', 'workdays', 'holidays', 'nextTask'].forEach(k => { par[k] = p[k]; }); par.sv.base = arr_(par.sv.base); const rev = par.sv.base.length;
    leaf_(par).forEach(t => { const c = cv[t.id]; if (!c || c[0] === c[1]) return; rescale_(t, c[1]); plog_(t, u, c[0], pctOf_(t), today_(), 'คิดใหม่ตามเนื้องาน Rev.' + rev); });
    const why = txt(q.reason) || sv.reason || '', nb = { rev: rev, at: now, by: who, reason: why, plan: snap, from: [vOld, raw()] }; if (Object.keys(cv).length) nb.carry = cv;
    if (rev) par.sv.base[rev - 1].end = endSnap;
    if (sv.amend) { const am = Object.assign({}, sv.amend, { reason: why, rev: rev }); if (am.value === '') delete am.value; par.contract = Object.assign({}, par.contract || {}); par.contract.ext = arr_(par.contract.ext).concat([am]); }
    par.sv.base.push(nb); par.updatedAt = now;
    const ts = write_(pk, par, u.username, false); write_(key, null, u.username, true); log_(u.username, 'site_planApprove', pk + ' Rev.' + rev);
    return { ok: true, doc: { key: pk, updatedAt: ts, updatedBy: u.username, deleted: false, data: par }, gone: key };
  }
  if (op === 'revise') {
    if (!con && !full) return bad('forbidden'); if (p.draftOf || sv.state !== 'ok') return bad('ปรับแผนได้หลังจากแผนเดิมอนุมัติแล้ว'); if (!txt(q.reason)) return bad('กรุณาระบุเหตุผลที่ขอปรับแผน');
    const am = full ? amend_(q.amend) : null; if (typeof am === 'string') return bad(am);
    const id = String(p.id) + '-r' + sv.base.length, dk = 'projects/' + id, dx = doc_(dk); if (dx && !dx.deleted) return bad('มีแผนที่กำลังปรับอยู่แล้ว');
    const d = JSON.parse(JSON.stringify(p)); d.id = id; d.draftOf = p.id; d.createdAt = now; d.updatedAt = now; d.sv = { state: 'draft', mode: sv.mode, cut: sv.cut, reason: txt(q.reason), rev: sv.base.length, base: [], rounds: [] }; if (am) d.sv.amend = am;
    const ts = write_(dk, d, u.username, false); log_(u.username, 'site_revise', dk); return { ok: true, doc: view_(u, { key: dk, updatedAt: ts, updatedBy: u.username, deleted: false, data: d }) };
  }
  if (op === 'amend') { if (!full) return bad('forbidden'); if (!p.draftOf) return bad('แก้ข้อมูลสัญญาได้เฉพาะในร่าง Rev. ใหม่'); const am = amend_(q.amend); if (typeof am === 'string') return bad(am); if (!txt(q.reason)) return bad('กรุณาระบุเหตุผล'); sv.reason = txt(q.reason); if (am) sv.amend = am; else delete sv.amend; return done(); }
  if (op === 'discard') { if (!p.draftOf || !(full || (con && sv.state === 'draft'))) return bad('forbidden'); write_(key, null, u.username, true); log_(u.username, 'site_discard', key); return { ok: true, gone: key }; }
  // ── รอบรายสัปดาห์ ──
  if (p.draftOf || sv.state !== 'ok') return bad('ต้องอนุมัติแผนก่อนจึงบันทึกความก้าวหน้าได้');
  let rd = sv.rounds.find(x => !x.closedAt); const open = () => { if (!rd) { rd = { id: nextCut_(sv), items: {} }; sv.rounds.push(rd); } rd.items = rd.items || {}; return rd; };
  if (q.round && rd && rd.id !== q.round) return bad('รอบนี้ปิดแล้ว — โหลดข้อมูลล่าสุด');
  if (op === 'claim') {
    if (!con) return bad('forbidden'); if (sv.mode === 'self') return bad('โครงการนี้ผู้ควบคุมงานเป็นผู้กรอก'); open();
    for (const id in q.items || {}) { const t = byId[id], x = q.items[id]; if (!t) continue; const i = rd.items[id] || {}; if (i.s && i.s !== 'd' && i.s !== 'ret') return bad('"' + t.name + '" ส่งให้ตรวจแล้ว แก้ไม่ได้');
      if (x === null) { if (i.s === 'd') delete rd.items[id]; continue; } let c = Number(x.c); const qn = x.q === '' || x.q == null ? null : Number(x.q);
      if (qn !== null) { if (!isFinite(qn) || qn < 0 || !(+t.qty > 0) || qn > +t.qty) return bad('ปริมาณของ "' + t.name + '" ไม่ถูกต้อง'); c = Math.round(qn / +t.qty * 1000) / 10; }
      if (!isFinite(c) || c < 0 || c > 100) return bad('% ของ "' + t.name + '" ต้องอยู่ระหว่าง 0–100'); const o = { c: c, n: txt(x.n), s: 'd' }; if (qn !== null) o.q = qn; if (i.rn) o.rn = i.rn; rd.items[id] = o; }
    let n = 0; if (q.send) { Object.keys(rd.items).forEach(k => { if (rd.items[k].s === 'd') { rd.items[k].s = 's'; n++; } }); if (!n) return bad('ยังไม่มีรายการที่จะส่ง'); rd.sentAt = now; rd.sentBy = who; }
    return done(rd.id + (q.send ? ' ส่ง ' + n : '')); }
  if (!full) return bad('forbidden');   // ตรวจ/รับรอง/ปิดรอบ: เฉพาะผู้ดูแลระบบและผู้จัดการ
  if (op === 'verify') {
    open();
    for (const id in q.items || {}) { const t = byId[id], x = q.items[id]; if (!t) continue; const i = rd.items[id] || {};
      if (x === null) { if (i.c === undefined) delete rd.items[id]; else { delete i.v; i.s = 's'; delete i.rn; } continue; }
      if (x.s === 'ret') { if (i.c === undefined) return bad('รายการนี้ผู้รับจ้างยังไม่ได้ส่ง'); if (!txt(x.rn)) return bad('กรุณาระบุเหตุผลที่ส่งกลับ'); i.s = 'ret'; i.rn = txt(x.rn); delete i.v; continue; }
      const v = Number(x.v); if (!isFinite(v) || v < 0 || v > 100) return bad('% ของ "' + t.name + '" ต้องอยู่ระหว่าง 0–100'); const adj = i.c !== undefined && i.s !== 'd' && Math.abs(v - i.c) > 0.01;
      if (i.s === 'd') { delete i.c; delete i.q; delete i.n; } if ((adj || v < pctOf_(t) - 0.01) && !txt(x.rn)) return bad('กรุณาระบุเหตุผลที่ปรับ % ของ "' + t.name + '"');
      i.v = Math.round(v * 100) / 100; i.s = adj ? 'adj' : 'ok'; if (txt(x.rn)) i.rn = txt(x.rn); else delete i.rn; rd.items[id] = i; }
    return done(rd.id); }
  if (op === 'close') {
    if (!rd) { open(); } const I = rd.items; if (Object.keys(I).some(k => I[k].s === 's')) return bad('ยังมีรายการรอตรวจ'); const at = rd.id < today_() ? rd.id : today_();
    rd.claim = total_(p, t => { const i = I[t.id]; return i && i.c !== undefined && i.s !== 'd' ? i.c : i && i.v !== undefined ? i.v : pctOf_(t); }); rd.prev = {}; const carry = {};
    Object.keys(I).forEach(k => { const t = byId[k], i = I[k]; if (!t) { delete I[k]; return; } i.p = pctOf_(t); if (i.s === 'd') { carry[k] = i; delete I[k]; return; } if (i.s === 'ret') { carry[k] = { c: i.c, n: i.n, s: 'ret', rn: i.rn }; if (i.q !== undefined) carry[k].q = i.q; return; }
      rd.prev[k] = [t.dp || null, t.pct || 0, t.actualStart || '', t.actualFinish || '']; dpInit_(t, (q.est || {})[k], at); let sum = dpKeys_(t).reduce((s, d) => s + (+t.dp[d] || 0), 0); const from = pctOf_(t);
      if (i.v >= sum) t.dp[at] = Math.round(((+t.dp[at] || 0) + i.v - sum) * 100) / 100; else { let cut = sum - i.v; dpKeys_(t).reverse().forEach(d => { const x = Math.min(cut, +t.dp[d] || 0); t.dp[d] = Math.round((t.dp[d] - x) * 100) / 100; cut -= x; if (!t.dp[d]) delete t.dp[d]; }); }
      if (!dpKeys_(t).length) { delete t.dp; t.pct = 0; t.actualFinish = ''; } else dpSync_(t); if (from !== pctOf_(t)) plog_(t, u, from, pctOf_(t), at, 'ปิดรอบ ' + rd.id + (i.rn ? ' — ' + i.rn : '')); });
    rd.ver = total_(p, pctOf_); rd.closedAt = now; rd.closedBy = who; rd.at = at; rd.remark = txt(q.remark, 2000);
    if (Object.keys(carry).length) sv.rounds.push({ id: nextCut_(sv), items: carry }); return done(rd.id + ' ' + rd.ver + '%'); }
  if (op === 'reopen') {
    if (!txt(q.reason)) return bad('กรุณาระบุเหตุผลที่เปิดรอบใหม่'); const L = sv.rounds.filter(x => x.closedAt), last = L[L.length - 1]; if (!last) return bad('ยังไม่มีรอบที่ปิด'); if (sv.base.length > 1 && last.closedAt <= sv.base[sv.base.length - 1].at) return bad('รอบนี้ปิดก่อนเปลี่ยนเป็น Rev.' + (sv.base.length - 1) + ' เปิดแก้ไขไม่ได้ ให้ปรับ % ในรอบปัจจุบันแทน');
    if (rd && Object.keys(rd.items || {}).some(k => rd.items[k].s !== 'ret' && rd.items[k].s !== 'd')) return bad('รอบถัดไปมีรายการส่งหรือตรวจแล้ว เปิดรอบก่อนหน้าไม่ได้');
    Object.keys(last.prev || {}).forEach(k => { const t = byId[k], a = last.prev[k]; if (!t) return; const from = pctOf_(t); if (a[0]) t.dp = a[0]; else delete t.dp; t.pct = a[1]; t.actualStart = a[2]; t.actualFinish = a[3]; plog_(t, u, from, pctOf_(t), last.at, 'เปิดรอบ ' + last.id + ' ใหม่ — ' + txt(q.reason)); });
    if (rd) { Object.keys(rd.items || {}).forEach(k => { if (rd.items[k].s === 'd' && !last.items[k]) last.items[k] = rd.items[k]; }); sv.rounds = sv.rounds.filter(x => x !== rd); }
    last.log = arr_(last.log).concat([{ at: now, by: who, reason: txt(q.reason), ver: last.ver }]); ['closedAt', 'closedBy', 'prev', 'claim', 'ver', 'at'].forEach(k => { delete last[k]; }); return done(last.id); }
  return bad('unknown_action');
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
  if (a === 'set' || a === 'delete' || a === 'progress' || a === 'site') {
    if (u.role === 'viewer') return { ok: false, error: 'read_only' };
    if (!/^(projects\/[\w.:@+~-]+|team\/main)$/.test(String(q.key))) return { ok: false, error: 'bad_key' };
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try { return a === 'progress' ? progress_(u, q) : a === 'site' ? site_(u, q) : set_(u, q); } finally { lock.releaseLock(); }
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
      const mid = q.decision === 'reject' ? undefined : role === 'contractor' || role === 'owner' ? '' : resolveLink_(q, name, u.username); if (mid !== undefined) sh.getRange(ex.row, 11).setValue(mid);
      sh.getRange(ex.row, 2, 1, 2).setValues([[q.displayName || name, role]]); sh.getRange(ex.row, 6).setValue(q.active !== false);
      if (q.decision === 'approve') { sh.getRange(ex.row, 6).setValue(true); sh.getRange(ex.row, 9).setValue(''); }
      else if (q.decision === 'reject') { sh.getRange(ex.row, 6).setValue(false); sh.getRange(ex.row, 9).setValue('rejected'); }
      else if (ex.status === 'pending') sh.getRange(ex.row, 6).setValue(false);
      if (q.password) { const salt = Utilities.getUuid(); sh.getRange(ex.row, 4, 1, 2).setValues([[salt, hash_(salt, String(q.password))]]); }
    } else {
      if (short(q.password)) return { ok: false, error: 'ต้องกำหนดรหัสผ่านเริ่มต้น (อย่างน้อย ' + PW_MIN + ' ตัวอักษร)' };
      const mid = role === 'contractor' || role === 'owner' ? '' : resolveLink_(q, name, u.username) || '';
      const salt = Utilities.getUuid(); sh.appendRow([name, q.displayName || name, role, salt, hash_(salt, String(q.password)), true, new Date(), '', '', '', mid]);
    }
    log_(u.username, q.decision ? q.decision + '_user' : 'save_user', name); return { ok: true, users: users_().map(pub_) };
}

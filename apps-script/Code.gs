/**
 * Shahan reservations — Google Apps Script backend.
 * Bookings live in the "Bookings" sheet of the spreadsheet this script is bound to.
 * Settings (branches, hours, tables) and the staff PIN live in Script Properties.
 *
 * Setup: paste this file into an Apps Script project, set SHEET_ID (or bind it to the sheet), run setup() once,
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * WhatsApp (optional): add WA_TOKEN and WA_PHONE_ID in Script Properties, then run installTriggers() once.
 */

const TZ = 'Asia/Riyadh';
// The bookings spreadsheet. Leave empty when this script is bound to the spreadsheet (Extensions > Apps Script).
const SHEET_ID = '1TvtR5t8U55qsHA6UmzbOM6UF5L-Fiy6tB48o3KZOcaA';
const book_ = () => SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive();
const SHEET = 'Bookings';
const HEAD = ['code', 'token', 'created', 'branch', 'date', 'time', 'seat', 'guests', 'name', 'phone', 'notes', 'status', 'lang', 'reminded', 'whatsapp'];
const STATUSES = ['pending', 'confirmed', 'ready', 'seated', 'done', 'noshow', 'cancelled'];
// WhatsApp message templates, created in Meta WhatsApp Manager in ar, en and ur (see WHATSAPP.md).
const TPL = { confirmed: 'shahan_booking_confirmed', reminder: 'shahan_reminder_10min', ready: 'shahan_table_ready' };
const REMIND_MIN = 10;

const DEFAULT_CFG = {
  name: { ar: 'شاهان', en: 'Shahan', ur: 'شاہان' },
  step: 30,
  dur: 90,
  branches: [{
    id: 'b1',
    name: { ar: 'الواحة سكوير', en: 'Al Waha Square', ur: 'الواحہ اسکوائر' },
    addr: { ar: 'حي الواحة، شارع عثمان بن عفان', en: 'Al Waha District, Othman Bin Affan St', ur: 'حی الواحہ، شارع عثمان بن عفان' },
    open: '13:00', close: '00:00',
    cap: { indoor: 20, outdoor: 10 },
    hours: [0, 1, 2, 3, 4, 5, 6].map(d => ({ open: '13:00', close: d >= 4 ? '01:00' : '00:00' }))
  }]
};

/* ---------- one-time setup ---------- */
function setup() {
  const ss = book_();
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:O').setNumberFormat('@');
    sh.hideColumns(2); // token column: only the guest who booked knows it
  }
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('PIN')) p.setProperty('PIN', String(Math.floor(10000000 + Math.random() * 90000000)));
  if (!p.getProperty('CFG')) p.setProperty('CFG', JSON.stringify(DEFAULT_CFG));
  Logger.log('Staff PIN: ' + p.getProperty('PIN') + '  (change it in Project Settings > Script Properties)');
}

/* ---------- helpers ---------- */
const json = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const pad = n => String(n).padStart(2, '0');
const toM = hm => { const [h, m] = String(hm).split(':').map(Number); return h * 60 + m; };
const dow = d => { const [a, b, c] = d.split('-').map(Number); return new Date(a, b - 1, c).getDay(); };
const hrs = (b, d) => { const h = b.hours && b.hours[dow(d)]; return h && h.open ? h : { open: b.open, close: b.close }; };
const mAbs = (b, d, tm) => { let m = toM(tm); if (m < toM(hrs(b, d).open)) m += 1440; return m; };
const capOf = (b, se) => b.cap && typeof b.cap === 'object' ? (+b.cap[se] || 0) : (se === 'indoor' ? +b.cap || 0 : 0);
const clean = (s, n) => { s = String(s == null ? '' : s).trim().slice(0, n); return /^[=+\-@]/.test(s) ? "'" + s : s; };
const today = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
const nowM = () => toM(Utilities.formatDate(new Date(), TZ, 'HH:mm'));

function times(c, b, d) {
  const H = hrs(b, d); const o = toM(H.open); let e = toM(H.close); if (e <= o) e += 1440;
  const out = []; for (let m = o; m <= e - 60; m += (+c.step || 30)) out.push(pad(Math.floor(m / 60) % 24) + ':' + pad(m % 60));
  return out;
}
function cfg() {
  const s = PropertiesService.getScriptProperties().getProperty('CFG');
  return s ? JSON.parse(s) : DEFAULT_CFG;
}
function sheet() {
  const sh = book_().getSheetByName(SHEET);
  if (!sh) throw new Error('Run setup() first');
  if (sh.getLastColumn() < HEAD.length) sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
  return sh;
}
function rows() {
  const v = sheet().getDataRange().getDisplayValues();
  return v.slice(1).map((r, i) => { const o = { _row: i + 2 }; HEAD.forEach((h, j) => o[h] = r[j]); o.guests = +o.guests || 0; return o; });
}
const pub = r => ({ code: r.code, branch: r.branch, date: r.date, time: r.time, seat: r.seat, guests: r.guests, status: r.status });
const pinOk = p => p && String(p) === PropertiesService.getScriptProperties().getProperty('PIN');

/* ---------- reads ---------- */
function doGet(e) {
  try {
    const q = e.parameter || {};
    if (q.a === 'config') return json({ ok: true, cfg: cfg() });
    if (q.a === 'avail') {
      // tables in use per seat@time for one branch and date: counts only, no names or numbers
      const tb = {};
      rows().filter(r => r.branch === q.branch && r.date === q.date && r.status !== 'cancelled')
        .forEach(r => { const k = (r.seat || 'indoor') + '@' + r.time; tb[k] = (tb[k] || 0) + 1; });
      return json({ ok: true, tb });
    }
    if (q.a === 'mine') {
      const want = {}; String(q.codes || '').split(',').slice(0, 50).forEach(p => { const [c, t] = p.split(':'); if (c && t) want[c] = t; });
      return json({ ok: true, items: rows().filter(r => want[r.code] && want[r.code] === r.token).map(pub) });
    }
    if (q.a === 'admin') {
      if (!pinOk(q.pin)) return json({ ok: false, err: 'pin' });
      return json({ ok: true, rows: rows().filter(r => r.date === q.date).map(r => Object.assign(pub(r), { name: r.name, phone: r.phone, notes: r.notes, created: r.created })) });
    }
    return json({ ok: false, err: 'action' });
  } catch (err) { return json({ ok: false, err: String(err.message || err) }); }
}

/* ---------- writes ---------- */
function doPost(e) {
  let q;
  try { q = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, err: 'body' }); }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (q.a === 'book') return json(book(q));
    if (q.a === 'cancel') {
      const r = rows().find(x => x.code === q.code && x.token === q.token);
      if (!r) return json({ ok: false, err: 'notfound' });
      sheet().getRange(r._row, HEAD.indexOf('status') + 1).setValue('cancelled');
      return json({ ok: true });
    }
    if (q.a === 'login') return json({ ok: pinOk(q.pin), err: pinOk(q.pin) ? '' : 'pin' });
    if (!pinOk(q.pin)) return json({ ok: false, err: 'pin' });
    if (q.a === 'status') {
      if (STATUSES.indexOf(q.status) < 0) return json({ ok: false, err: 'status' });
      const r = rows().find(x => x.code === q.code);
      if (!r) return json({ ok: false, err: 'notfound' });
      sheet().getRange(r._row, HEAD.indexOf('status') + 1).setValue(q.status);
      if (q.status === 'ready' && r.status !== 'ready') notify(Object.assign(r, { status: 'ready' }), 'ready');
      return json({ ok: true });
    }
    if (q.a === 'config') {
      const s = JSON.stringify(q.cfg || {});
      if (!q.cfg || !Array.isArray(q.cfg.branches) || s.length > 8500) return json({ ok: false, err: 'config' });
      PropertiesService.getScriptProperties().setProperty('CFG', s);
      return json({ ok: true });
    }
    return json({ ok: false, err: 'action' });
  } catch (err) {
    return json({ ok: false, err: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function book(q) {
  const c = cfg();
  const b = c.branches.find(x => x.id === q.branch);
  if (!b) return { ok: false, err: 'branch' };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(q.date || '')) return { ok: false, err: 'date' };
  const t0 = today();
  const max = Utilities.formatDate(new Date(Date.now() + 60 * 864e5), TZ, 'yyyy-MM-dd');
  if (q.date < t0 || q.date > max) return { ok: false, err: 'date' };
  if (times(c, b, q.date).indexOf(q.time) < 0) return { ok: false, err: 'time' };
  if (q.date === t0 && mAbs(b, q.date, q.time) < nowM() + 30) return { ok: false, err: 'past' };
  const seat = q.seat === 'outdoor' ? 'outdoor' : 'indoor';
  if (capOf(b, seat) <= 0) return { ok: false, err: 'seat' };
  const guests = Math.max(1, Math.min(30, Math.floor(+q.guests || 1)));
  const name = clean(q.name, 80), phone = clean(q.phone, 24);
  if (!name || String(phone).replace(/\D/g, '').length < 8) return { ok: false, err: 'fill' };

  const all = rows();
  const D = +c.dur || 90; const x = mAbs(b, q.date, q.time);
  const used = all.filter(r => r.branch === b.id && r.date === q.date && (r.seat || 'indoor') === seat && r.status !== 'cancelled'
    && Math.abs(mAbs(b, q.date, r.time) - x) < D).length;
  if (used >= capOf(b, seat)) return { ok: false, err: 'full' };

  let code;
  do { code = 'S' + Utilities.getUuid().replace(/-/g, '').slice(0, 5).toUpperCase(); } while (all.some(r => r.code === code));
  const token = Utilities.getUuid();
  const created = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  const lang = ['ar', 'en', 'ur'].indexOf(q.lang) >= 0 ? q.lang : 'ar';
  const row = [code, token, created, b.id, q.date, q.time, seat, String(guests), name, phone, clean(q.notes, 400), 'confirmed', lang, '', ''];
  const sh = sheet(); const at = sh.getLastRow() + 1;
  sh.getRange(at, 1, 1, HEAD.length).setNumberFormat('@').setValues([row]);
  notify({ _row: at, code, branch: b.id, date: q.date, time: q.time, seat, guests, name, phone, lang }, 'confirmed');
  return { ok: true, booking: { code, token, branch: b.id, date: q.date, time: q.time, seat, guests, status: 'confirmed' } };
}

/* ---------- WhatsApp (Meta Cloud API) ---------- */
const WD = { ar: ['الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'], en: ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], ur: ['اتوار', 'پیر', 'منگل', 'بدھ', 'جمعرات', 'جمعہ', 'ہفتہ'] };
const MO = { ar: ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'], en: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], ur: ['جنوری', 'فروری', 'مارچ', 'اپریل', 'مئی', 'جون', 'جولائی', 'اگست', 'ستمبر', 'اکتوبر', 'نومبر', 'دسمبر'] };
const AMPM = { ar: ['ص', 'م'], en: ['AM', 'PM'], ur: ['قبل دوپہر', 'بعد دوپہر'] };
function fmtDate(d, l) { const [y, m, dd] = d.split('-').map(Number); return WD[l][dow(d)] + ' ' + dd + ' ' + MO[l][m - 1]; }
function fmtTime(t, l) { const [h, m] = t.split(':').map(Number); return ((h % 12) || 12) + ':' + pad(m) + ' ' + AMPM[l][h < 12 ? 0 : 1]; }
function waPhone(p) {
  let d = String(p).replace(/\D/g, '');
  if (d.indexOf('00') === 0) d = d.slice(2);
  if (/^05\d{8}$/.test(d)) d = '966' + d.slice(1);
  else if (/^5\d{8}$/.test(d)) d = '966' + d;
  return d;
}
function waSend(to, name, lang, params) {
  const p = PropertiesService.getScriptProperties();
  const token = p.getProperty('WA_TOKEN'), id = p.getProperty('WA_PHONE_ID');
  if (!token || !id) return 'off';
  const res = UrlFetchApp.fetch('https://graph.facebook.com/v21.0/' + id + '/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({
      messaging_product: 'whatsapp', to, type: 'template',
      template: { name, language: { code: lang }, components: [{ type: 'body', parameters: params.map(t => ({ type: 'text', text: String(t) })) }] }
    })
  });
  const c = res.getResponseCode();
  if (c >= 200 && c < 300) return 'sent';
  let m = ''; try { const e = JSON.parse(res.getContentText()).error; m = [e.code, e.error_subcode, e.message, e.error_data && e.error_data.details].filter(Boolean).join(' | '); } catch (e) { m = res.getContentText().slice(0, 200); }
  return 'error ' + c + ': ' + m;
}
// kind: confirmed | reminder | ready. Writes the result in the whatsapp column; never throws.
function notify(r, kind) {
  try {
    const c = cfg(); const b = c.branches.find(x => x.id === r.branch) || { name: {} };
    const l = ['ar', 'en', 'ur'].indexOf(r.lang) >= 0 ? r.lang : 'ar';
    const nm = String(r.name).replace(/^'/, '');
    const br = b.name[l] || b.name.ar || '';
    const params = (L, B) => kind === 'confirmed' ? [nm, B, fmtDate(r.date, L), fmtTime(r.time, L), String(r.guests), r.code]
      : kind === 'reminder' ? [nm, fmtTime(r.time, L), B]
      : [nm, B];
    let out = waSend(waPhone(r.phone), TPL[kind], l, params(l, br));
    // No approved translation in this language yet: fall back to the Arabic template.
    if (l !== 'ar' && /^error/.test(out)) out = waSend(waPhone(r.phone), TPL[kind], 'ar', params('ar', b.name.ar || br)) + ' (ar)';
    if (out !== 'off' && r._row) sheet().getRange(r._row, HEAD.indexOf('whatsapp') + 1).setValue(kind + ': ' + out);
    return out;
  } catch (err) { return 'error: ' + err; }
}
// Booking start as a real time: times after midnight belong to the night of the booking date.
function startOf(b, r) {
  const t = Utilities.parseDate(r.date + ' ' + r.time, TZ, 'yyyy-MM-dd HH:mm');
  return mAbs(b, r.date, r.time) >= 1440 ? new Date(t.getTime() + 864e5) : t;
}
// Runs every minute (installTriggers): reminds confirmed bookings starting within REMIND_MIN minutes.
function sendReminders() {
  const lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return;
  try {
    const c = cfg(); const now = Date.now(); const col = HEAD.indexOf('reminded') + 1;
    rows().forEach(r => {
      if (r.reminded || ['confirmed', 'pending'].indexOf(r.status) < 0) return;
      const b = c.branches.find(x => x.id === r.branch); if (!b) return;
      const left = (startOf(b, r).getTime() - now) / 60000;
      if (left > REMIND_MIN || left < 0) return;
      sheet().getRange(r._row, col).setValue('yes');
      notify(r, 'reminder');
    });
  } finally { lock.releaseLock(); }
}
function installTriggers() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sendReminders').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendReminders').timeBased().everyMinutes(1).create();
  Logger.log('Reminder trigger installed (every minute).');
}
// Manual check: sends the confirmed template to a number you choose, e.g. testWhatsApp('05xxxxxxxx').
function testWhatsApp(phone) {
  Logger.log(notify({ code: 'TEST', branch: 'b1', date: today(), time: '20:00', guests: 2, name: 'Test', phone: phone || '', lang: 'ar' }, 'confirmed'));
}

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
const HEAD = ['code', 'token', 'created', 'branch', 'date', 'time', 'seat', 'guests', 'name', 'phone', 'notes', 'status', 'lang', 'reminded', 'whatsapp', 'ready_at', 'offer_sent'];
const STATUSES = ['pending', 'confirmed', 'ready', 'seated', 'done', 'noshow', 'cancelled'];
// WhatsApp message templates, created in Meta WhatsApp Manager in ar, en and ur (see WHATSAPP.md).
const TPL = { ticket: 'shahan_booking_ticket', confirmed: 'shahan_booking_confirmed', reminder: 'shahan_reminder_15min', ready: 'shahan_table_ready', staff: 'shahan_new_booking', ticketMap: 'shahan_ticket_map', reminderMap: 'shahan_reminder_map', offer: 'shahan_offer' };
// WhatsApp conversation log for the dashboard chat tab (one row per message, in or out).
const MSHEET = 'Messages';
const MHEAD = ['time', 'phone', 'code', 'dir', 'kind', 'text', 'status', 'wamid', 'name'];
const LEAD_MIN = 15;     // the soonest a guest can book from now (also LEAD in index.html)
const REMIND_MIN = 15;   // reminder this many minutes before the booking

const DEFAULT_CFG = {
  name: { ar: 'شاهان', en: 'Shahan', ur: 'شاہان' },
  step: 15,
  dur: 90,
  branches: [{
    id: 'b1',
    name: { ar: 'الواحة سكوير', en: 'Al Waha Square', ur: 'الواحہ اسکوائر' },
    addr: { ar: 'حي الواحة، شارع عثمان بن عفان', en: 'Al Waha District, Othman Bin Affan St', ur: 'حی الواحہ، شارع عثمان بن عفان' },
    open: '12:00', close: '00:30',
    cap: { indoor: 20, outdoor: 10 },
    hours: [0, 1, 2, 3, 4, 5, 6].map(d => ({ open: '12:00', close: d >= 4 ? '01:00' : '00:30' }))
  }]
};

/* ---------- one-time setup ---------- */
function setup() {
  const ss = book_();
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:P').setNumberFormat('@');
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
// Cancelled guests and no-shows give their table back.
const holdsTable = r => r.status !== 'cancelled' && r.status !== 'noshow';
const pinOk = p => p && String(p) === PropertiesService.getScriptProperties().getProperty('PIN');

// Booking codes whose "table ready" message really reached the phone. "sent" only means Meta accepted it; delivery comes later through the webhook.
function readyDelivered() {
  const sh = msheet(), out = {}; if (sh.getLastRow() < 2) return out;
  const c = h => MHEAD.indexOf(h);
  sh.getRange(2, 1, sh.getLastRow() - 1, MHEAD.length).getDisplayValues()
    .forEach(v => { if (/^shahan_table_ready/.test(v[c('kind')]) && /^(delivered|read)$/.test(v[c('status')])) out[v[c('code')]] = 1; });
  return out;
}

/* ---------- change marker ---------- */
// Open dashboards ask every 3 seconds whether anything changed. The marker lives in the cache, so asking reads neither the sheet
// nor the script properties (Google caps property reads per day, and bookings need them). It is a random id with no guest data.
function rev() { const c = CacheService.getScriptCache(); let v = c.get('REV'); if (!v) { v = Utilities.getUuid(); c.put('REV', v, 21600); } return v; }
function bump() { try { CacheService.getScriptCache().put('REV', Utilities.getUuid(), 21600); } catch (err) { console.error('bump: ' + err); } } // dashboards still reload fully every minute

/* ---------- reads ---------- */
function doGet(e) {
  try {
    const q = e.parameter || {};
    if (q.a === 'rev') return json({ ok: true, rev: rev() });
    if (q.a === 'config') { const b = bannerMeta(); return json({ ok: true, cfg: cfg(), banner: bannerLive(b) ? b : null, closed: isClosed() }); }
    if (q.a === 'banner') {
      // Guests get the picture only while the banner is showing; staff get it any time, to edit it.
      if (q.pin && !pinOk(q.pin)) return json({ ok: false, err: 'pin' });
      const b = bannerMeta();
      if (!q.pin && !bannerLive(b)) return json({ ok: true, banner: null, img: '' });
      return json({ ok: true, banner: b, img: bannerImg(b) });
    }
    if (q.a === 'avail') {
      // tables in use per seat@time for one branch and date: counts only, no names or numbers
      const tb = {};
      rows().filter(r => r.branch === q.branch && r.date === q.date && holdsTable(r))
        .forEach(r => { const k = (r.seat || 'indoor') + '@' + r.time; tb[k] = (tb[k] || 0) + 1; });
      return json({ ok: true, tb, closed: isClosed() });
    }
    if (q.a === 'offer') {
      if (!pinOk(q.pin)) return json({ ok: false, err: 'pin' });
      const o = bannerMeta('offer');
      return json({ ok: true, banner: o, img: bannerImg(o, 'offer'), ready: offerReady(), sent: o ? rows().filter(r => String(r.offer_sent).indexOf(o.id + ' ') === 0).length : 0 });
    }
    if (q.a === 'mine') {
      const want = {}; String(q.codes || '').split(',').slice(0, 50).forEach(p => { const [c, t] = p.split(':'); if (c && t) want[c] = t; });
      return json({ ok: true, items: rows().filter(r => want[r.code] && want[r.code] === r.token).map(pub) });
    }
    if (q.a === 'admin') {
      if (!pinOk(q.pin)) return json({ ok: false, err: 'pin' });
      const got = readyDelivered();
      return json({ ok: true, closed: isClosed(), staff: staffPhones().join(', '), rows: rows().filter(r => r.date === q.date).map(r => Object.assign(pub(r), { name: r.name, phone: r.phone, notes: r.notes, created: r.created, ready_at: r.ready_at, ready_sent: !!got[r.code] })) });
    }
    if (q.a === 'chats') {
      if (!pinOk(q.pin)) return json({ ok: false, err: 'pin' });
      return json({ ok: true, chats: chats() });
    }
    return json({ ok: false, err: 'action' });
  } catch (err) { return json({ ok: false, err: String(err.message || err) }); }
}

/* ---------- writes ---------- */
function doPost(e) {
  let q;
  try { q = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, err: 'body' }); }
  // Webhook traffic never takes the booking lock, so a slow report from Meta cannot block guests from booking.
  if (q.a === 'wa_in') {
    try {
      const key = PropertiesService.getScriptProperties().getProperty('WH_KEY');
      if (!key || q.key !== key) return json({ ok: false, err: 'key' });
      return json(waInbound(q.body || {}));
    } catch (err) { return json({ ok: false, err: String(err.message || err) }); }
  }
  const lock = LockService.getScriptLock(), later = [];
  let out;
  try {
    lock.waitLock(20000);
    out = write(q, later);
    SpreadsheetApp.flush();
    if (['book', 'cancel', 'status', 'closed'].indexOf(q.a) >= 0) bump();
  } catch (err) {
    return json({ ok: false, err: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
  later.forEach(f => { try { f(); } catch (err) { console.error('after save: ' + err); } }); // WhatsApp goes out after the change is saved and the lock is free
  return out;
}
// Everything that changes data, under the lock. Messages to send are added to `later`.
function write(q, later) {
  if (q.a === 'book') return json(book(q, later));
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
    if (q.status === 'ready' && r.status !== 'ready') {
      sheet().getRange(r._row, HEAD.indexOf('ready_at') + 1).setValue(new Date().toISOString());
      later.push(() => notify(Object.assign(r, { status: 'ready' }), 'ready'));
      return json({ ok: true, sent: false }); // not delivered yet; the dashboard picks up delivery on its next refresh
    }
    return json({ ok: true });
  }
  if (q.a === 'closed') {
    PropertiesService.getScriptProperties().setProperty('CLOSED', q.on === true ? '1' : '');
    return json({ ok: true, closed: isClosed() });
  }
  if (q.a === 'staff') {
    // Numbers that get a WhatsApp message for every new booking (up to STAFF_MAX). Kept out of the public config.
    const list = String(q.phones || '').split(/[,،;\n]+/).map(waPhone).filter(Boolean);
    if (list.length > STAFF_MAX || list.some(p => !/^\d{11,15}$/.test(p))) return json({ ok: false, err: 'phone' });
    PropertiesService.getScriptProperties().setProperty('STAFF_PHONES', list.join(','));
    return json({ ok: true, staff: list.join(', ') });
  }
  if (q.a === 'reply') {
    const to = waPhone(q.phone || ''); const text = String(q.text || '').trim().slice(0, 1500);
    if (to.length < 8 || !text) return json({ ok: false, err: 'fill' });
    const out = waText(to, text);
    logMsg({ phone: to, code: q.code || '', dir: 'out', kind: 'reply', text, status: out.status, wamid: out.id });
    return json({ ok: /^sent/.test(out.status), err: out.window ? 'window' : (/^sent/.test(out.status) ? '' : out.status) });
  }
  if (q.a === 'banner' || q.a === 'offer') return json(saveBanner(q.banner || {}, q.a));
  if (q.a === 'config') {
    const s = JSON.stringify(q.cfg || {});
    if (!q.cfg || !Array.isArray(q.cfg.branches) || s.length > 8500) return json({ ok: false, err: 'config' });
    PropertiesService.getScriptProperties().setProperty('CFG', s);
    return json({ ok: true });
  }
  return json({ ok: false, err: 'action' });
}

/* ---------- promo banner on the booking page, and the WhatsApp offer (same shape) ---------- */
// Texts, dates and link live in a property; the picture (a data URL) is split over the cells of its own sheet.
const PROMO = { banner: ['BANNER', 'Banner'], offer: ['OFFER', 'Offer'] }, BIMG_MAX = 400000, BCELL = 45000;
function bannerMeta(k) { const s = PropertiesService.getScriptProperties().getProperty(PROMO[k || 'banner'][0]); return s ? JSON.parse(s) : null; }
function bannerLive(b) { const d = today(); return !!b && !!b.on && (!b.from || b.from <= d) && (!b.until || d <= b.until); }
function bannerImg(b, k) {
  if (!b || !b.v) return '';
  const sh = book_().getSheetByName(PROMO[k || 'banner'][1]); if (!sh || sh.getLastRow() < 2) return '';
  const c = sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues().map(r => r[0]);
  return c[0] === b.v ? c.slice(1).map(x => x.slice(1)).join('') : '';
}
// img: left out = keep the current picture, '' = remove it, a data URL = replace it.
function saveBanner(n, k) {
  const old = bannerMeta(k) || {}, L = ['ar', 'en', 'ur'];
  const txt = (o, max) => L.reduce((a, l) => { a[l] = String((o || {})[l] || '').trim().slice(0, max); return a; }, {});
  const day = d => /^\d{4}-\d{2}-\d{2}$/.test(d || '') ? d : '';
  const b = { on: !!n.on, title: txt(n.title, 80), text: txt(n.text, k === 'offer' ? 300 : 200), link: String(n.link || '').trim(), from: day(n.from), until: day(n.until), v: old.v || '', w: old.w || 0, h: old.h || 0 };
  if (b.link && (b.link.length > 500 || !/^https?:\/\/[^\s"'<>]+$/i.test(b.link))) return { ok: false, err: 'link' };
  if (b.from && b.until && b.until < b.from) return { ok: false, err: 'dates' };
  const img = n.img;
  if (img) {
    if (typeof img !== 'string' || img.length > BIMG_MAX || !/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/=]+$/.test(img)) return { ok: false, err: 'img' };
    b.w = Math.min(5000, Math.floor(+n.w || 0)); b.h = Math.min(5000, Math.floor(+n.h || 0));
    if (b.w < 1 || b.h < 1) return { ok: false, err: 'img' };
    b.v = Utilities.getUuid().slice(0, 8) + 'v';
  } else if (img === '') { b.v = ''; b.w = b.h = 0; }
  if (k === 'offer') {
    if (b.on && (!b.v || !b.title.ar || !b.text.ar)) return { ok: false, err: 'need' };
    b.id = old.id && (old.title || {}).ar === b.title.ar ? old.id : 'o' + Utilities.getUuid().slice(0, 8); // a new title is a new offer, counted on its own
  } else if (b.on && !b.v && !b.title.ar && !b.text.ar) return { ok: false, err: 'empty' };
  if (img) {
    const ss = book_(), sh = ss.getSheetByName(PROMO[k][1]) || ss.insertSheet(PROMO[k][1]), cells = [[b.v]];
    for (let i = 0; i < img.length; i += BCELL) cells.push(['.' + img.slice(i, i + BCELL)]); // the dot keeps a cell from being read as a formula
    sh.clearContents();
    sh.getRange(1, 1, cells.length, 1).setNumberFormat('@').setValues(cells);
  }
  PropertiesService.getScriptProperties().setProperty(PROMO[k][0], JSON.stringify(b));
  return { ok: true, banner: b };
}

// The "busy" switch: no bookings from the site until staff turn it off. Bookings already made are not touched.
function isClosed() { return PropertiesService.getScriptProperties().getProperty('CLOSED') === '1'; }
function book(q, later) {
  if (isClosed()) return { ok: false, err: 'closed' };
  const c = cfg();
  const b = c.branches.find(x => x.id === q.branch);
  if (!b) return { ok: false, err: 'branch' };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(q.date || '')) return { ok: false, err: 'date' };
  const t0 = today();
  const max = Utilities.formatDate(new Date(Date.now() + 60 * 864e5), TZ, 'yyyy-MM-dd');
  if (q.date < t0 || q.date > max) return { ok: false, err: 'date' };
  if (times(c, b, q.date).indexOf(q.time) < 0) return { ok: false, err: 'time' };
  if (q.date === t0 && mAbs(b, q.date, q.time) < nowM() + LEAD_MIN) return { ok: false, err: 'past' };
  const seat = q.seat === 'outdoor' ? 'outdoor' : 'indoor';
  if (capOf(b, seat) <= 0) return { ok: false, err: 'seat' };
  const guests = Math.max(1, Math.min(30, Math.floor(+q.guests || 1)));
  const name = clean(q.name, 80), phone = clean(q.phone, 24);
  if (!name || String(phone).replace(/\D/g, '').length < 8) return { ok: false, err: 'fill' };

  const all = rows();
  const D = +c.dur || 90; const x = mAbs(b, q.date, q.time);
  const used = all.filter(r => r.branch === b.id && r.date === q.date && (r.seat || 'indoor') === seat && holdsTable(r)
    && Math.abs(mAbs(b, q.date, r.time) - x) < D).length;
  if (used >= capOf(b, seat)) return { ok: false, err: 'full' };

  let code;
  do { code = 'S' + Utilities.getUuid().replace(/-/g, '').slice(0, 5).toUpperCase(); } while (all.some(r => r.code === code));
  const token = Utilities.getUuid();
  const created = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  const lang = ['ar', 'en', 'ur'].indexOf(q.lang) >= 0 ? q.lang : 'ar';
  // Built from HEAD, so the row always has as many cells as the sheet has columns.
  const cell = { code, token, created, branch: b.id, date: q.date, time: q.time, seat, guests: String(guests), name, phone, notes: clean(q.notes, 400), status: 'confirmed', lang };
  const row = HEAD.map(h => cell[h] == null ? '' : cell[h]);
  const sh = sheet(); const at = sh.getLastRow() + 1;
  sh.getRange(at, 1, 1, HEAD.length).setNumberFormat('@').setValues([row]);
  later.push(() => notify({ _row: at, code, branch: b.id, date: q.date, time: q.time, seat, guests, name, phone, lang }, 'confirmed'));
  later.push(() => notifyStaff({ code, date: q.date, time: q.time, seat, guests, name, phone }));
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
let WA_LAST = '';   // id of the last message waSend sent, for delivery/read updates
// Uploads the picture to WhatsApp and returns its media id. A link that Meta cannot open fails silently after "sent"; an upload fails here, where we can fall back to text.
function waMedia(url) {
  if (!url || !PropertiesService.getScriptProperties().getProperty('WA_PHONE_ID')) return null;
  return waUpload(UrlFetchApp.fetch(url).getBlob().setContentType('image/png').setName('ticket.png'), 'image/png');
}
function waUpload(blob, type) {
  const p = PropertiesService.getScriptProperties(); const id = p.getProperty('WA_PHONE_ID');
  const res = UrlFetchApp.fetch('https://graph.facebook.com/v21.0/' + id + '/media', {
    method: 'post', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + p.getProperty('WA_TOKEN') },
    payload: { messaging_product: 'whatsapp', type, file: blob }
  });
  const d = JSON.parse(res.getContentText());
  if (!d.id) throw new Error('media: ' + res.getContentText().slice(0, 300));
  return d.id;
}
function waSend(to, name, lang, params, imageId) {
  const p = PropertiesService.getScriptProperties();
  const token = p.getProperty('WA_TOKEN'), id = p.getProperty('WA_PHONE_ID');
  if (!token || !id) return 'off';
  const res = UrlFetchApp.fetch('https://graph.facebook.com/v21.0/' + id + '/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({
      messaging_product: 'whatsapp', to, type: 'template',
      template: { name, language: { code: lang }, components: (imageId ? [{ type: 'header', parameters: [{ type: 'image', image: { id: imageId } }] }] : []).concat([{ type: 'body', parameters: params.map(t => ({ type: 'text', text: String(t) })) }]) }
    })
  });
  const c = res.getResponseCode();
  WA_LAST = '';
  if (c >= 200 && c < 300) { try { WA_LAST = JSON.parse(res.getContentText()).messages[0].id; } catch (e) {} return 'sent'; }
  let m = ''; try { const e = JSON.parse(res.getContentText()).error; m = [e.code, e.error_subcode, e.message, e.error_data && e.error_data.details].filter(Boolean).join(' | '); } catch (e) { m = res.getContentText().slice(0, 200); }
  return 'error ' + c + ': ' + m;
}
// kind: confirmed | reminder | ready. Writes the result in the whatsapp column; never throws.
function notify(r, kind) {
  try {
    const c = cfg(); const b = c.branches.find(x => x.id === r.branch) || { name: {} };
    const l = ['ar', 'en', 'ur'].indexOf(r.lang) >= 0 ? r.lang : 'ar';
    const nm = String(r.name).replace(/^'/, '');
    const to = waPhone(r.phone);
    const br = L => b.name[L] || b.name.ar || '';
    const send = (tpl, P, img) => {
      let out = waSend(to, tpl, l, P(l), img);
      // No approved translation in this language yet: fall back to the Arabic template.
      if (l !== 'ar' && /^error/.test(out)) out = waSend(to, tpl, 'ar', P('ar'), img) + ' (ar)';
      if (out !== 'off') logMsg({ phone: to, code: r.code, dir: 'out', kind: tpl, text: tplText(tpl, P('ar')) + (img ? '\n[🎟]' : ''), status: /^sent/.test(out) ? 'sent' : out, wamid: /^sent/.test(out) ? WA_LAST : '', name: nm });
      return out;
    };
    // Versions with the map button, once useMapTemplates() has seen Meta approve them.
    const map = PropertiesService.getScriptProperties().getProperty('WA_MAP') === '1';
    let out;
    if (kind === 'confirmed') {
      // Ticket image + short text; if the ticket template or image is not available, send the text-only confirmation.
      let img = null; try { if (PropertiesService.getScriptProperties().getProperty('WA_PHONE_ID')) img = waMedia(ticketImage(r, nm)); } catch (e) { console.error('ticket image: ' + e); }
      out = img && map ? send(TPL.ticketMap, L => [nm, br(L), r.code], img) : 'no-image';
      if (img && !/^sent/.test(out)) out = send(TPL.ticket, L => [nm, br(L), r.code], img);
      if (!/^sent/.test(out)) out = send(TPL.confirmed, L => [nm, br(L), fmtDate(r.date, L), fmtTime(r.time, L), String(r.guests), r.code]) + (img ? ' (text)' : ' (text, no image)');
    } else if (kind === 'reminder') {
      out = map ? send(TPL.reminderMap, L => [nm, fmtTime(r.time, L), br(L)]) : '';
      if (!/^sent/.test(out)) out = send(TPL.reminder, L => [nm, fmtTime(r.time, L), br(L)]);
    } else {
      // Not the "5min" template: its text promises an automatic cancellation, which no longer happens.
      out = send(TPL.ready, L => [nm, br(L)]);
    }
    if (out !== 'off' && r._row) sheet().getRange(r._row, HEAD.indexOf('whatsapp') + 1).setValue(kind + ': ' + out);
    return out;
  } catch (err) { return 'error: ' + err; }
}
const STAFF_MAX = 5;
const staffPhones = () => String(PropertiesService.getScriptProperties().getProperty('STAFF_PHONES') || '').split(',').filter(Boolean);
// New-booking alert to the staff numbers. Never throws, so it cannot break a booking; failures show in the execution log.
function notifyStaff(r) {
  try {
    const one = s => String(s).replace(/^'/, '').replace(/\s+/g, ' ').trim();
    const P = [r.code, one(r.name), '+' + waPhone(r.phone), fmtDate(r.date, 'ar') + ' ' + fmtTime(r.time, 'ar'), String(r.guests), r.seat === 'outdoor' ? 'خارجية' : 'داخلية'];
    const p = PropertiesService.getScriptProperties(), id = p.getProperty('WA_PHONE_ID'), token = p.getProperty('WA_TOKEN');
    const list = staffPhones(); if (!id || !token || !list.length) return;
    // All at once, so more numbers do not make the guest wait longer.
    UrlFetchApp.fetchAll(list.map(to => ({
      url: 'https://graph.facebook.com/v21.0/' + id + '/messages', method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify({ messaging_product: 'whatsapp', to, type: 'template', template: { name: TPL.staff, language: { code: 'ar' }, components: [{ type: 'body', parameters: P.map(t => ({ type: 'text', text: String(t) })) }] } })
    }))).forEach((res, i) => {
      // Logged so delivery shows in the Messages sheet; chats() leaves these rows out.
      const ok = res.getResponseCode() < 300; let d = {}; try { d = JSON.parse(res.getContentText()); } catch (e) {}
      logMsg({ phone: list[i], code: r.code, dir: 'out', kind: TPL.staff, text: 'إشعار موظف', status: ok ? 'sent' : 'error: ' + res.getContentText().slice(0, 300), wamid: ok && d.messages ? d.messages[0].id : '' });
    });
  } catch (err) { console.error('staff alert: ' + err); }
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
      // Booked at the last minute: the ticket has just arrived, so a reminder would only repeat it.
      const made = r.created ? Utilities.parseDate(r.created, TZ, 'yyyy-MM-dd HH:mm').getTime() : 0;
      const late = made && startOf(b, r).getTime() - made < (REMIND_MIN + 10) * 60000;
      sheet().getRange(r._row, col).setValue(late ? 'skip' : 'yes');
      if (late) return;
      notify(r, 'reminder');
    });
  } finally { lock.releaseLock(); }
  // After the lock, so waiting on Meta never holds up a booking: every 10 minutes until the map button is on.
  if (new Date().getMinutes() % 10 === 0 && PropertiesService.getScriptProperties().getProperty('WA_MAP') !== '1') {
    try { useMapTemplates(); } catch (e) { console.error('map templates: ' + e); }
  }
  try { if (new Date().getMinutes() % 10 === 5 && !offerReady() && bannerMeta('offer')) useOfferTemplate(); sendOffers(); } catch (e) { console.error('offers: ' + e); }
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

/* ---------- booking ticket image (Google Slides) ---------- */
const LOGO_URL = 'https://raw.githubusercontent.com/brandkuzama-droid/shahan-reservations/main/img/logo-cream.png';
const C_NAVY = '#173540', C_CREAM = '#F7F4EE', C_SKY = '#76A9B7', C_GOLD = '#C6A15B', C_TEXT = '#3E4F55';
const TICKET_LABELS = { name: 'الاسم', phone: 'الجوال', date: 'التاريخ', time: 'الوقت', guests: 'عدد الأشخاص', seat: 'الجلسة' };

// Run once: builds the ticket design in a Slides file and remembers it in Script Properties.
function setupTicket() {
  const p = PropertiesService.getScriptProperties();
  const deck = SlidesApp.create('Shahan booking tickets');
  const slide = deck.getSlides()[0];
  slide.getPageElements().forEach(e => e.remove());
  slide.getBackground().setSolidFill(C_CREAM);
  const W = deck.getPageWidth(), H = deck.getPageHeight();   // 720 x 405
  const side = 250;
  slide.insertShape(SlidesApp.ShapeType.RECTANGLE, W - side, 0, side, H).getFill().setSolidFill(C_NAVY);
  slide.getShapes().forEach(s => s.getBorder().setTransparent());
  try { const img = slide.insertImage(LOGO_URL); const w = 170, h = w * img.getHeight() / img.getWidth(); img.setWidth(w).setHeight(h).setLeft(W - side + (side - w) / 2).setTop(60); } catch (e) {}
  const txt = (str, x, y, w, h, size, color, bold, align) => {
    const t = slide.insertTextBox(str, x, y, w, h); const r = t.getText();
    r.getTextStyle().setFontFamily('Tajawal').setFontSize(size).setForegroundColor(color).setBold(!!bold);
    r.getParagraphStyle().setParagraphAlignment(align || SlidesApp.ParagraphAlignment.END).setTextDirection(SlidesApp.TextDirection.RIGHT_TO_LEFT);
    t.setContentAlignment(SlidesApp.ContentAlignment.MIDDLE); return t;
  };
  txt('تذكرة حجز', W - side, 215, side, 30, 16, C_SKY, false, SlidesApp.ParagraphAlignment.CENTER);
  txt('{{code}}', W - side, 245, side, 50, 34, C_CREAM, true, SlidesApp.ParagraphAlignment.CENTER);
  txt('{{branch}}', W - side, 300, side, 30, 13, C_SKY, false, SlidesApp.ParagraphAlignment.CENTER);
  const keys = ['name', 'phone', 'date', 'time', 'guests', 'seat'];
  const left = 30, colW = (W - side - 60) / 2, rowH = 100, top = 45;
  keys.forEach((k, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const x = left + (1 - col) * colW, y = top + row * rowH;
    txt(TICKET_LABELS[k], x, y, colW - 10, 24, 13, C_SKY);
    txt('{{' + k + '}}', x, y + 24, colW - 10, 40, 21, C_NAVY, true);
  });
  slide.insertLine(SlidesApp.LineCategory.STRAIGHT, left, H - 30, W - side - 30, H - 30).getLineFill().setSolidFill(C_GOLD);
  deck.saveAndClose();
  p.setProperty('TICKET_DECK', deck.getId());
  p.setProperty('TICKET_SLIDE', slide.getObjectId());
  Logger.log('Ticket design: https://docs.google.com/presentation/d/' + deck.getId() + '/edit');
}

// Makes a PNG of the ticket for one booking and returns a temporary public link to it (for the WhatsApp header).
function ticketImage(r, name) {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('TICKET_DECK'), tpl = p.getProperty('TICKET_SLIDE');
  if (!id || !tpl) return null;
  const deck = SlidesApp.openById(id);
  const base = deck.getSlideById(tpl); if (!base) return null;
  const s = base.duplicate();
  const c = cfg(); const b = c.branches.find(x => x.id === r.branch) || { name: {} };
  const seats = { indoor: 'جلسات داخلية', outdoor: 'جلسات خارجية' };
  const v = { code: r.code, branch: 'شاهان – ' + (b.name.ar || ''), name: name, phone: '\u202A+' + waPhone(r.phone) + '\u202C', date: fmtDate(r.date, 'ar'), time: fmtTime(r.time, 'ar'), guests: String(r.guests), seat: seats[r.seat] || r.seat };
  Object.keys(v).forEach(k => s.replaceAllText('{{' + k + '}}', v[k]));
  deck.saveAndClose();
  // Needs the Google Slides API advanced service (Services > Google Slides API, identifier "Slides").
  let url = null;
  try { url = Slides.Presentations.Pages.getThumbnail(id, s.getObjectId(), { 'thumbnailProperties.mimeType': 'PNG', 'thumbnailProperties.thumbnailSize': 'LARGE' }).contentUrl; }
  finally { try { SlidesApp.openById(id).getSlideById(s.getObjectId()).remove(); } catch (e) {} }
  return url;
}
function testTicket() { Logger.log(ticketImage({ code: 'S1A2B3', branch: 'b1', date: today(), time: '20:00', guests: 4, seat: 'indoor', phone: '0500000000' }, 'محمد')); }

// Shows which WhatsApp accounts the saved token can use (never logs the token itself).
function checkToken() {
  const t = PropertiesService.getScriptProperties().getProperty('WA_TOKEN');
  const r = UrlFetchApp.fetch('https://graph.facebook.com/v21.0/debug_token?input_token=' + encodeURIComponent(t) + '&access_token=' + encodeURIComponent(t), { muteHttpExceptions: true });
  const d = (JSON.parse(r.getContentText()).data) || {};
  Logger.log(JSON.stringify({ valid: d.is_valid, app: d.app_id, type: d.type, expires: d.expires_at, scopes: d.scopes }));
}


/* ---------- WhatsApp chat log (dashboard chat tab) ---------- */
// The Arabic text of each template, filled in, as it appears in the chat log.
function tplText(tpl, P) {
  const f = {
    shahan_booking_ticket: p => `أهلًا ${p[0]}، تم تأكيد حجزك في شاهان – ${p[1]}.\nرقم الحجز: ${p[2]}\nتذكرتك مرفقة، نتشرف بزيارتك.`,
    shahan_booking_confirmed: p => `تم تأكيد حجزك يا ${p[0]} في شاهان – ${p[1]}\n${p[2]} · ${p[3]} · ${p[4]} أشخاص\nرقم الحجز: ${p[5]}`,
    shahan_reminder_15min: p => `تذكير يا ${p[0]}: موعد حجزك الساعة ${p[1]} في شاهان – ${p[2]}، بعد 15 دقيقة. بانتظارك!`,
    shahan_table_ready_5min: p => `يا هلا ${p[0]}، طاولتك جاهزة في شاهان – ${p[1]}.\nرقم الحجز: ${p[2]}\nنرجو الحضور خلال 5 دقائق، وبعدها يُلغى الحجز تلقائيًا.`,
    shahan_offer: p => OFFER_TEXT.replace(/{{(\d)}}/g, (_, i) => p[i - 1]) + '\n[' + OFFER_BTN + ']',
    shahan_ticket_map: p => MAP_TEXT.ticket.replace(/{{(\d)}}/g, (_, i) => p[i - 1]) + '\n[' + MAP_BTN + ']',
    shahan_reminder_map: p => MAP_TEXT.reminder.replace(/{{(\d)}}/g, (_, i) => p[i - 1]) + '\n[' + MAP_BTN + ']',
    shahan_table_ready: p => `يا هلا ${p[0]}، طاولتك جاهزة في شاهان – ${p[1]}.`
  }[tpl];
  return f ? f(P) : tpl + ': ' + P.join(' · ');
}
function msheet() {
  const ss = book_(); let sh = ss.getSheetByName(MSHEET);
  if (!sh) {
    sh = ss.insertSheet(MSHEET);
    sh.getRange(1, 1, 1, MHEAD.length).setValues([MHEAD]).setFontWeight('bold');
    sh.setFrozenRows(1); sh.getRange('A:I').setNumberFormat('@');
  }
  return sh;
}
function logMsg(m) {
  try {
    const row = MHEAD.map(h => h === 'time' ? (m.time || new Date().toISOString()) : String(m[h] == null ? '' : m[h]));
    row[MHEAD.indexOf('text')] = clean(row[MHEAD.indexOf('text')], 2000).replace(/^'/, '\u200B');
    msheet().appendRow(row); // atomic, so parallel webhooks cannot overwrite each other
  } catch (e) {}
}
// Free-form text reply. WhatsApp only allows it within 24 hours of the customer's last message.
function waText(to, body) {
  const p = PropertiesService.getScriptProperties();
  const token = p.getProperty('WA_TOKEN'), id = p.getProperty('WA_PHONE_ID');
  if (!token || !id) return { status: 'off' };
  const res = UrlFetchApp.fetch('https://graph.facebook.com/v21.0/' + id + '/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({ messaging_product: 'whatsapp', to, type: 'text', text: { body } })
  });
  const c = res.getResponseCode(); let d = {}; try { d = JSON.parse(res.getContentText()); } catch (e) {}
  if (c >= 200 && c < 300) return { status: 'sent', id: (d.messages && d.messages[0] && d.messages[0].id) || '' };
  const e = d.error || {};
  return { status: 'error ' + c + ': ' + [e.code, e.message].filter(Boolean).join(' | '), window: e.code === 131047 };
}
// Meta webhook body (forwarded by the webhook relay): incoming messages and delivery/read receipts.
function waInbound(body) {
  const mine = PropertiesService.getScriptProperties().getProperty('WA_PHONE_ID');
  let n = 0;
  (body.entry || []).forEach(en => (en.changes || []).forEach(ch => {
    const v = ch.value || {};
    if (!mine || !v.metadata || v.metadata.phone_number_id !== mine) return; // another number in the same account, or no sender number set
    const names = {}; (v.contacts || []).forEach(c => names[c.wa_id] = c.profile && c.profile.name);
    (v.messages || []).forEach(m => {
      const text = m.text ? m.text.body : m.button ? m.button.text : m.interactive ? JSON.stringify(m.interactive).slice(0, 200) : '[' + m.type + ']';
      const at = m.timestamp ? new Date(+m.timestamp * 1000).toISOString() : '';
      logMsg({ time: at, phone: m.from, code: lastCode(m.from), dir: 'in', kind: m.type, text, status: 'received', wamid: m.id, name: names[m.from] || '' });
      if (OPTOUT.test(text)) optOut(m.from);
      n++;
    });
    (v.statuses || []).forEach(st => {
      const rank = { sent: 1, delivered: 2, read: 3, failed: 4 };
      // The report can arrive before our own row is written: look again for a few seconds.
      const find = () => msheet().getRange('H:H').createTextFinder(st.id).matchEntireCell(true).findNext();
      let cell = find(); for (let i = 0; !cell && i < 2; i++) { Utilities.sleep(2000); cell = find(); }
      if (!cell) return;
      const sc = msheet().getRange(cell.getRow(), MHEAD.indexOf('status') + 1);
      const cur = sc.getValue();
      if ((rank[st.status] || 0) > (rank[cur] || 0)) sc.setValue(st.status === 'failed' && st.errors ? 'failed: ' + [st.errors[0].code, st.errors[0].title, st.errors[0].error_data && st.errors[0].error_data.details].filter(Boolean).join(' | ') : st.status);
      if (st.status === 'delivered' && /^shahan_table_ready/.test(msheet().getRange(cell.getRow(), MHEAD.indexOf('kind') + 1).getValue())) { SpreadsheetApp.flush(); bump(); } // the waiting card shows whether it arrived
    });
  }));
  return { ok: true, n };
}
function lastCode(phone) {
  const r = rows().filter(x => waPhone(x.phone) === phone).sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time)).pop();
  return r ? r.code : '';
}
// Conversations for the dashboard: one per customer number, with their bookings and the last 60 messages.
function chats() {
  const since = new Date(Date.now() - 30 * 864e5).toISOString();
  const from = Utilities.formatDate(new Date(Date.now() - 864e5), TZ, 'yyyy-MM-dd');
  const C = {};
  const conv = ph => C[ph] = C[ph] || { phone: ph, name: '', bookings: [], msgs: [], last: '' };
  rows().forEach(r => {
    const ph = waPhone(r.phone); if (!ph) return;
    if (r.date < from && !(r.created && r.created >= since.slice(0, 10))) return;
    const c = conv(ph); c.name = String(r.name).replace(/^'/, '');
    c.bookings.push({ code: r.code, date: r.date, time: r.time, guests: r.guests, seat: r.seat, status: r.status, branch: r.branch });
    let t = ''; try { t = Utilities.parseDate(r.created, TZ, 'yyyy-MM-dd HH:mm').toISOString(); } catch (e) {} if (t > c.last) c.last = t;
  });
  const sh = msheet();
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, MHEAD.length).getDisplayValues().forEach(v => {
    const m = {}; MHEAD.forEach((h, i) => m[h] = v[i]);
    if (m.time < since || !m.phone || m.kind === TPL.staff) return;
    const c = conv(m.phone); if (!c.name && m.name) c.name = m.name;
    c.msgs.push({ time: m.time, dir: m.dir, kind: m.kind, text: m.text, status: m.status, code: m.code });
    if (m.time > c.last) c.last = m.time;
  });
  return Object.keys(C).map(k => { const c = C[k]; c.msgs = c.msgs.slice(-60); c.bookings = c.bookings.sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time)).slice(-5); return c; })
    .sort((a, b) => b.last.localeCompare(a.last)).slice(0, 150);
}
// Run once: creates the shared key the webhook relay uses (shown in the log; also set it in the relay).
function setupChat() {
  msheet();
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('WH_KEY')) p.setProperty('WH_KEY', Utilities.getUuid().replace(/-/g, ''));
  Logger.log('Messages sheet ready. Webhook relay key (WH_KEY) is in Project Settings > Script Properties.');
}
function testChats() { const c = chats(); Logger.log(c.length + ' conversations; first: ' + JSON.stringify(c[0] || {}).slice(0, 1500)); }
// Stops all WhatsApp sending: removes the sender number (kept as WA_PHONE_ID_OLD). To resume, set WA_PHONE_ID to the new number's ID.
function stopWhatsApp() {
  const p = PropertiesService.getScriptProperties(); const id = p.getProperty('WA_PHONE_ID');
  if (id) { p.setProperty('WA_PHONE_ID_OLD', id); p.deleteProperty('WA_PHONE_ID'); }
  Logger.log('WA_PHONE_ID now: ' + (p.getProperty('WA_PHONE_ID') || 'none') + ' | old: ' + p.getProperty('WA_PHONE_ID_OLD'));
}

/* ---------- WhatsApp sender number ---------- */
// Messaging account "مطعم كرزة" (holds Shahan's number and the templates). The system user needs it assigned under Messaging accounts > Linked accounts.
const WABA_ID = '861362143321841';
function waApi(method, path, body) {
  const t = PropertiesService.getScriptProperties().getProperty('WA_TOKEN');
  const o = { method, muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + t } };
  if (body) { o.contentType = 'application/json'; o.payload = JSON.stringify(body); }
  return JSON.parse(UrlFetchApp.fetch('https://graph.facebook.com/v21.0/' + path, o).getContentText());
}
// Read-only: what the saved token can reach, and the state of each number there (never logs the token).
function checkNumbers() {
  const t = encodeURIComponent(PropertiesService.getScriptProperties().getProperty('WA_TOKEN'));
  const d = waApi('get', 'debug_token?input_token=' + t).data || {};
  const g = d.granular_scopes || [];
  Logger.log(JSON.stringify({ valid: d.is_valid, app: d.app_id, expires: d.expires_at, scopes: d.scopes, access: g }));
  const ids = { [WABA_ID]: 1 }; g.filter(x => /^whatsapp/.test(x.scope)).forEach(x => (x.target_ids || []).forEach(id => ids[id] = 1));
  let out = [];
  Object.keys(ids).forEach(id => {
    const w = waApi('get', id + '?fields=id,name');
    const r = waApi('get', id + '/phone_numbers?fields=id,display_phone_number,verified_name,status,code_verification_status,name_status,platform_type');
    Logger.log((w.name || id) + ' (' + id + '): ' + (r.error ? 'error ' + r.error.code + ' | ' + r.error.message : JSON.stringify(r.data, null, 1)));
    out = out.concat(r.data || []);
  });
  return out;
}
// Turns on the one verified number that is not connected yet, and makes it Shahan's sender.
// Registering sets the number's two-step PIN: taken from the WA_PIN script property, or made here and saved there (never logged).
function connectNumber() {
  const all = checkNumbers();
  // Already registered with Meta: only point the system at it.
  const on = all.filter(x => x.status === 'CONNECTED' && x.verified_name === 'شاهان');
  if (on.length === 1) {
    PropertiesService.getScriptProperties().setProperty('WA_PHONE_ID', on[0].id);
    Logger.log('Already connected ' + on[0].display_phone_number + '; WA_PHONE_ID = ' + on[0].id); return;
  }
  const n = all.filter(x => x.status !== 'CONNECTED' && x.code_verification_status === 'VERIFIED');
  if (n.length !== 1) { Logger.log('Nothing done: expected one verified, unconnected number, found ' + n.length); return; }
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('WA_PIN')) p.setProperty('WA_PIN', String(100000 + parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 900000));
  const r = waApi('post', n[0].id + '/register', { messaging_product: 'whatsapp', pin: p.getProperty('WA_PIN') });
  if (!r.success) { Logger.log('register failed: ' + JSON.stringify(r.error || r)); return; }
  p.setProperty('WA_PHONE_ID', n[0].id);
  Logger.log('Connected ' + n[0].display_phone_number + '; WA_PHONE_ID = ' + n[0].id);
}
/* ---------- Messages with the map button ---------- */
const MAP_URL = 'https://www.google.com/maps?q=Shahan&ftid=0x3e2f0300405a76f7:0xdac337058f1367ca';
const MAP_BTN = 'التوجه للموقع';
const MAP_TEXT = {
  ticket: 'أهلًا {{1}}، تم تأكيد حجزك في شاهان – {{2}}.\nرقم الحجز: {{3}}\nالعنوان: حي الواحة، شارع عثمان بن عفان\n\nتذكرتك مرفقة، والموقع في الزر تحت. نتشرف بزيارتك.',
  reminder: 'تذكير يا {{1}}: موعد حجزك الساعة {{2}} في شاهان – {{3}}، بعد 15 دقيقة. بانتظارك!'
};
// Uploads a sample picture for a template under review and returns Meta's handle for it.
function sampleHandle(blob) {
  const t = PropertiesService.getScriptProperties().getProperty('WA_TOKEN');
  const app = waApi('get', 'debug_token?input_token=' + encodeURIComponent(t)).data.app_id;
  const up = waApi('post', app + '/uploads?file_name=sample.png&file_type=image/png&file_length=' + blob.getBytes().length);
  if (!up.id) { Logger.log('upload start: ' + JSON.stringify(up)); return ''; }
  const h = JSON.parse(UrlFetchApp.fetch('https://graph.facebook.com/v21.0/' + up.id, { method: 'post', muteHttpExceptions: true, contentType: 'image/png', headers: { Authorization: 'OAuth ' + t, file_offset: '0' }, payload: blob.getBytes() }).getContentText()).h;
  if (!h) Logger.log('upload failed');
  return h || '';
}
// Run once: sends the two templates to Meta for approval. The sample ticket holds made-up details.
function createMapTemplates() {
  const h = sampleHandle(UrlFetchApp.fetch(ticketImage({ code: 'S1A2B3', branch: 'b1', date: today(), time: '20:00', guests: 4, seat: 'indoor', phone: '0500000000' }, 'محمد')).getBlob());
  if (!h) return;
  const btn = { type: 'BUTTONS', buttons: [{ type: 'URL', text: MAP_BTN, url: MAP_URL }] };
  const add = (name, comps) => Logger.log(name + ': ' + JSON.stringify(waApi('post', WABA_ID + '/message_templates', { name, language: 'ar', category: 'UTILITY', components: comps })));
  add(TPL.ticketMap, [{ type: 'HEADER', format: 'IMAGE', example: { header_handle: [h] } }, { type: 'BODY', text: MAP_TEXT.ticket, example: { body_text: [['محمد', 'الواحة سكوير', 'S1A2B3']] } }, btn]);
  add(TPL.reminderMap, [{ type: 'BODY', text: MAP_TEXT.reminder, example: { body_text: [['محمد', '8:00 م', 'الواحة سكوير']] } }, btn]);
}
// Run after submitting: switches bookings to the map versions only when Meta has approved both as Utility.
function useMapTemplates() {
  const d = waApi('get', WABA_ID + '/message_templates?fields=name,status,category,rejected_reason&limit=200').data || [];
  const m = [TPL.ticketMap, TPL.reminderMap].map(n => d.find(x => x.name === n) || { name: n, status: 'MISSING' });
  const ok = m.every(x => x.status === 'APPROVED' && x.category === 'UTILITY');
  if (ok) PropertiesService.getScriptProperties().setProperty('WA_MAP', '1');
  Logger.log(m.map(x => [x.name, x.status, x.category, x.rejected_reason].join(' ')).join('\n') + '\nswitched on: ' + ok);
}
/* ---------- marketing offer after every booking, except numbers that asked to stop ---------- */
const OFFER_TEXT = 'أهلًا {{1}}، شكرًا لحجزك في شاهان.\n\n*{{2}}*\n{{3}}\n\nنتشرف بزيارتك.';
const OFFER_BTN = 'احجز طاولتك';
// No stop button is shown, but a guest who writes this is taken off the list: WhatsApp's policy requires it.
const OPTOUT = /^\s*(([إا]يقاف)(\s+العروض)?|stop|unsubscribe)\s*$/i;
const OFFER_AFTER = 1, OFFER_WITHIN = 60; // minutes after booking (so the ticket arrives first), and the latest it may still go out
function offerReady() { return PropertiesService.getScriptProperties().getProperty('WA_OFFER') === '1'; }
function optSheet() {
  const ss = book_(); let sh = ss.getSheetByName('OptOut');
  if (!sh) { sh = ss.insertSheet('OptOut'); sh.getRange(1, 1, 1, 2).setValues([['phone', 'time']]); }
  return sh;
}
function optOut(phone) {
  optSheet().appendRow([String(phone), new Date().toISOString()]);
  try {
    const t = 'تم إيقاف العروض. رسائل حجوزاتك توصلك عادي.', a = waText(phone, t);
    logMsg({ phone, code: lastCode(phone), dir: 'out', kind: 'reply', text: t, status: a.status, wamid: a.id });
  } catch (e) { console.error('opt-out reply: ' + e); }
}
function optOuts() {
  const sh = optSheet(), out = {}; if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(v => { out[v[0]] = 1; });
  return out;
}
// Runs every minute. Rows are marked under the lock before anything is sent, so one booking can never get it twice.
function sendOffers() {
  const o = bannerMeta('offer');
  if (!offerReady() || !bannerLive(o) || !o.v) return;
  const lock = LockService.getScriptLock(), go = []; if (!lock.tryLock(5000)) return;
  try {
    const all = rows(), now = Date.now(); let stop = null;
    const col = HEAD.indexOf('offer_sent') + 1;
    all.forEach(r => {
      if (go.length >= 10 || r.offer_sent || ['confirmed', 'ready', 'seated'].indexOf(r.status) < 0) return;
      const at = Utilities.parseDate(r.created, TZ, 'yyyy-MM-dd HH:mm').getTime(), age = (now - at) / 60000;
      if (age < OFFER_AFTER || age > OFFER_WITHIN) return;
      const ph = waPhone(r.phone); stop = stop || optOuts();
      r.offer_sent = stop[ph] ? 'skip' : o.id + ' ' + new Date(now).toISOString();
      sheet().getRange(r._row, col).setValue(r.offer_sent);
      if (r.offer_sent !== 'skip') go.push(r);
    });
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  if (!go.length) return;
  const media = offerMedia(o), one = s => String(s).replace(/\s+/g, ' ').trim(); // template values may not hold line breaks
  go.forEach(r => {
    const nm = one(String(r.name).replace(/^'/, '')), P = [nm, one(o.title.ar), one(o.text.ar)], to = waPhone(r.phone);
    const out = waSend(to, TPL.offer, 'ar', P, media);
    logMsg({ phone: to, code: r.code, dir: 'out', kind: TPL.offer, text: tplText(TPL.offer, P), status: /^sent/.test(out) ? 'sent' : out, wamid: /^sent/.test(out) ? WA_LAST : '', name: nm });
  });
}
// The picture is uploaded to WhatsApp once and reused; Meta keeps an upload for 30 days.
function offerMedia(o) {
  const p = PropertiesService.getScriptProperties(), c = String(p.getProperty('OFFER_MEDIA') || '').split('|');
  if (c[0] === o.v && Date.now() - +c[2] < 25 * 864e5) return c[1];
  const m = bannerImg(o, 'offer').match(/^data:(image\/\w+);base64,(.+)$/); if (!m) throw new Error('offer picture missing');
  const id = waUpload(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], 'offer.' + m[1].split('/')[1]), m[1]);
  p.setProperty('OFFER_MEDIA', [o.v, id, Date.now()].join('|'));
  return id;
}
// Run once: sends the offer template to Meta for approval, with the logo as the sample picture.
function createOfferTemplate() {
  const h = sampleHandle(UrlFetchApp.fetch('https://raw.githubusercontent.com/brandkuzama-droid/shahan-reservations/main/img/whatsapp-profile.png').getBlob()); if (!h) return;
  Logger.log(TPL.offer + ': ' + JSON.stringify(waApi('post', WABA_ID + '/message_templates', { name: TPL.offer, language: 'ar', category: 'MARKETING', components: [
    { type: 'HEADER', format: 'IMAGE', example: { header_handle: [h] } },
    { type: 'BODY', text: OFFER_TEXT, example: { body_text: [['محمد', 'أمسية فارسية', 'موسيقى حية وأطباق خاصة مساء الخميس من 8 إلى 11.']] } },
    { type: 'BUTTONS', buttons: [{ type: 'URL', text: OFFER_BTN, url: 'https://bookshahan.com/' }] }
  ] })));
}
// Lets offers go out once Meta has approved the template (also checked by the every-minute job).
function useOfferTemplate() {
  const d = (waApi('get', WABA_ID + '/message_templates?fields=name,status,category,rejected_reason&name=' + TPL.offer).data || []).find(x => x.name === TPL.offer) || {};
  if (d.status === 'APPROVED') PropertiesService.getScriptProperties().setProperty('WA_OFFER', '1');
  Logger.log([TPL.offer, d.status || 'MISSING', d.category, d.rejected_reason].join(' ') + ' | switched on: ' + offerReady());
}
// Read-only: why messages may not be delivered (Meta's own health report for the sender number, and the state of each template).
function checkHealth() {
  const id = PropertiesService.getScriptProperties().getProperty('WA_PHONE_ID');
  const h = waApi('get', id + '?fields=display_phone_number,status,name_status,quality_rating,messaging_limit_tier,health_status');
  Logger.log(JSON.stringify(h, null, 1));
  const t = waApi('get', WABA_ID + '/message_templates?fields=name,status,language,rejected_reason&limit=100');
  Logger.log(t.error ? JSON.stringify(t.error) : t.data.filter(x => /^shahan/.test(x.name)).map(x => x.name + ' ' + x.language + ' ' + x.status).join('\n'));
}
// Sends the text confirmation and then the ticket to the phone of the newest booking named "اختبار…", to see which one arrives.
function testDelivery() {
  const r = rows().filter(x => /^اختبار/.test(x.name)).pop(); if (!r) { Logger.log('No test booking'); return; }
  const to = waPhone(r.phone), br = cfg().branches[0].name.ar;
  Logger.log('text: ' + waSend(to, TPL.confirmed, 'ar', [r.name, br, fmtDate(r.date, 'ar'), fmtTime(r.time, 'ar'), String(r.guests), r.code]) + ' ' + WA_LAST);
  const id = waMedia(ticketImage(r, r.name)); Logger.log('uploaded image: ' + !!id);
  Logger.log('ticket: ' + waSend(to, TPL.ticket, 'ar', [r.name, br, r.code], id) + ' ' + WA_LAST);
}
// Run once per Meta app: lets the app receive this account's messages and delivery reports, then sends one logged test message.
function linkWebhook() {
  Logger.log('subscribe: ' + JSON.stringify(waApi('post', WABA_ID + '/subscribed_apps')));
  Logger.log('apps: ' + JSON.stringify(waApi('get', WABA_ID + '/subscribed_apps')));
  const r = rows().filter(x => /^اختبار/.test(x.name)).pop(); if (!r) return;
  const to = waPhone(r.phone), P = [r.name, cfg().branches[0].name.ar, fmtDate(r.date, 'ar'), fmtTime(r.time, 'ar'), String(r.guests), r.code];
  const out = waSend(to, TPL.confirmed, 'ar', P);
  logMsg({ phone: to, code: r.code, dir: 'out', kind: TPL.confirmed, text: tplText(TPL.confirmed, P), status: /^sent/.test(out) ? 'sent' : out, wamid: WA_LAST, name: r.name });
  Logger.log('test message: ' + out);
}
// Registers the current sender number again with the saved PIN (Meta allows 10 tries per 72 hours), then sends the two test messages.
function reconnectNumber() {
  const p = PropertiesService.getScriptProperties(); const id = p.getProperty('WA_PHONE_ID');
  if (!id || !p.getProperty('WA_PIN')) { Logger.log('No number or PIN saved'); return; }
  const r = waApi('post', id + '/register', { messaging_product: 'whatsapp', pin: p.getProperty('WA_PIN') });
  Logger.log('register: ' + JSON.stringify(r.error || r));
  if (r.success) { Utilities.sleep(5000); testDelivery(); }
}
// Diagnosis: number health, then a plain reply and a template to the newest "اختبار…" booking's phone, both logged so delivery reports land in Messages.
function testBoth() {
  const id = PropertiesService.getScriptProperties().getProperty('WA_PHONE_ID');
  Logger.log(JSON.stringify(waApi('get', id + '?fields=status,name_status,platform_type,account_mode,throughput,health_status')));
  const r = rows().filter(x => /^اختبار/.test(x.name)).pop(); if (!r) return;
  const to = waPhone(r.phone), t = 'تجربة رد من شاهان';
  const a = waText(to, t); logMsg({ phone: to, code: r.code, dir: 'out', kind: 'reply', text: t, status: a.status, wamid: a.id, name: r.name });
  const P = [r.name, fmtTime(r.time, 'ar'), cfg().branches[0].name.ar];
  const b = waSend(to, TPL.reminder, 'ar', P); logMsg({ phone: to, code: r.code, dir: 'out', kind: TPL.reminder, text: tplText(TPL.reminder, P), status: b, wamid: WA_LAST, name: r.name });
  Logger.log('reply: ' + a.status + ' | template: ' + b);
}

/**
 * the gathering of women · sign-up backend
 *
 * this script lives inside ovi's google sheet (extensions → apps script).
 * - the "gatherings" tab is the list of upcoming circles shown on the website.
 * - the "signups" tab is where every sign-up lands.
 * - the website reads open seats from here, and sends sign-ups here.
 *
 * see SETUP.md for the step-by-step.
 */

const SETTINGS = {
  siteName: 'the gathering of women',
  hostName: 'ovi',
  hostEmail: 'ovitappe@gmail.com',
  venmoUrl: 'https://account.venmo.com/u/ovitappe',
  venmoHandle: '@ovitappe',
  whatsappUrl: 'https://chat.whatsapp.com/KVHeXjIJzV0EMe85EEDFXt?mode=gi_t',
  defaultCapacity: 7,
  sendConfirmationEmails: true,
};

// the google sheet this script reads and writes
const SHEET_ID = '1TRFJ74lTI1nFoDygiDdwc6L0PVqoUlnfjXwHkMzXjFA';

const GATHERINGS_SHEET = 'gatherings';
const SIGNUPS_SHEET = 'signups';
const G_HEADERS = ['id', 'date', 'time', 'type', 'title', 'description', 'capacity', 'hide from site', 'status'];
const EVENT_STATUSES = ['upcoming', 'completed', 'archived'];
const S_HEADERS = ['submitted', 'gathering id', 'gathering date', 'gathering', 'first name', 'last name', 'email', 'phone', 'status', 'notes'];
const STATUSES = ['confirmed', 'waitlist', 'cancelled'];

/* ------------------------------------------------------------------ */
/* run once: builds the two tabs and adds the first two sundays        */
/* ------------------------------------------------------------------ */
function setup() {
  const ss = book_();
  ss.rename(SETTINGS.siteName);
  const g = ensureSheet_(ss, GATHERINGS_SHEET, G_HEADERS);
  const s = ensureSheet_(ss, SIGNUPS_SHEET, S_HEADERS);

  g.getRange('A:A').setNumberFormat('@');
  g.getRange('B:B').setNumberFormat('yyyy-mm-dd');
  g.getRange('C:C').setNumberFormat('@');
  g.getRange('H2:H300').insertCheckboxes();
  g.setColumnWidth(6, 420);

  s.getRange('A:A').setNumberFormat('yyyy-mm-dd h:mm');
  s.getRange('B:B').setNumberFormat('@');
  s.getRange('H:H').setNumberFormat('@');
  s.getRange('I2:I2000').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build());

  if (g.getRange('B2').isBlank()) { // first run: add the first two sundays
    const desc = 'an intimate evening by the fire: tea, warmth, meaningful conversation, and a theme to explore together.';
    g.getRange(2, 1, 2, 7).setValues([
      ['2026-12-06', '2026-12-06', '6:30 – 8:30 pm', "women's circle", "women's circle", desc, 7],
      ['2026-12-13', '2026-12-13', '6:30 – 8:30 pm', "women's circle", "women's circle", desc, 7],
    ]);
  }
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0) ss.deleteSheet(blank);
  syncEventTabs_();
}

/* run from the editor after an update: builds a tab per event */
function authorize() {
  syncEventTabs_();
}

/* send yourself a sample confirmation (also approves gmail sending) */
function sendTestEmail() {
  const g = listGatherings_()[0] || { id: 'test', date: isoToday_(), time: '6:30 – 8:30 pm', title: "women's circle" };
  sendEmail_(g, SETTINGS.hostName, SETTINGS.hostEmail, 'confirmed');
}

/* ------------------------------------------------------------------ */
/* website endpoints                                                   */
/* ------------------------------------------------------------------ */
function doGet(e) {
  const img = e && e.parameter && e.parameter.img;
  if (img) return json_(readImage_(String(img)));
  return json_({ ok: true, gatherings: listGatherings_(), content: readContent_() });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); }
  catch (err) { return fail_('something went wrong. please try again.'); }

  if (d.action === 'login') return checkAdmin_(d.password) || json_({ ok: true });
  if (d.action === 'saveContent') return saveContent_(d);
  if (ADMIN_ACTIONS[d.action]) {
    const denied = checkAdmin_(d.password);
    if (denied) return denied;
    try { return ADMIN_ACTIONS[d.action](d); }
    catch (err) { console.error(err); return fail_('something went wrong: ' + (err && err.message || err)); }
  }

  if (d.website) return json_({ ok: true, status: 'confirmed' }); // hidden field only bots fill in

  const first = clean_(d.first, 60), last = clean_(d.last, 60);
  const email = clean_(d.email, 120).toLowerCase(), phone = clean_(d.phone, 30);
  const donation = clean_(d.donation, 60);
  if (!first || !last || !email || !phone) return fail_('please fill in every field.');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return fail_('please check your email address.');
  if (phone.replace(/\D/g, '').length < 10) return fail_('please enter a full phone number.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return fail_('lots of sign-ups at once. please try again in a moment.');

  let g, status;
  try {
    g = listGatherings_().find(x => x.id === String(d.gatheringId));
    if (!g) return fail_('that gathering is no longer open for sign-ups.');

    const sh = sheet_(SIGNUPS_SHEET);
    const rows = sh.getDataRange().getValues().slice(1);
    const already = rows.some(r => idOf_(r[1]) === g.id &&
      String(r[6]).trim().toLowerCase() === email && statusOf_(r[8]) !== 'cancelled');
    if (already) return fail_("you're already signed up for this circle 🤍 check your email for the details.");

    status = g.taken < g.capacity ? 'confirmed' : 'waitlist';
    sh.appendRow([new Date(), "'" + g.id, g.date, g.title, safe_(first), safe_(last), safe_(email), safe_(phone), status, donation ? 'donation: ' + safe_(donation) : '']);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  if (SETTINGS.sendConfirmationEmails) {
    try { sendEmail_(g, first, email, status); } catch (err) { console.error('email failed', err); }
  }
  return json_({ ok: true, status: status });
}

/* ------------------------------------------------------------------ */
/* reading the sheet                                                   */
/* ------------------------------------------------------------------ */
function readEvents_() {
  const tz = Session.getScriptTimeZone();
  const counts = signupCounts_();
  return sheet_(GATHERINGS_SHEET).getDataRange().getValues().slice(1)
    .map((r, i) => ({ r: r, row: i + 2 }))
    .filter(x => x.r[1] !== '' && x.r[1] != null)
    .map(x => {
      const r = x.r, date = toIsoDate_(r[1], tz);
      const id = r[0] === '' || r[0] == null ? date : idOf_(r[0]);
      const c = counts[id] || { confirmed: 0, waitlist: 0, cancelled: 0 };
      const st = String(r[8] || '').trim().toLowerCase();
      return {
        row: x.row,
        id: id,
        date: date,
        time: r[2] instanceof Date ? Utilities.formatDate(r[2], tz, 'h:mm a').toLowerCase() : String(r[2] || '').trim(),
        type: String(r[3] || "women's circle").trim(),
        title: String(r[4] || "women's circle").trim(),
        description: String(r[5] || '').trim(),
        capacity: Number(r[6]) || SETTINGS.defaultCapacity,
        hidden: r[7] === true || /^(true|yes|x)$/i.test(String(r[7]).trim()),
        status: EVENT_STATUSES.indexOf(st) >= 0 ? st : 'upcoming',
        taken: c.confirmed, waitlist: c.waitlist, cancelled: c.cancelled,
      };
    })
    .filter(e => e.date)
    .sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time));
}

// what the public website sees: upcoming, visible, not past
function listGatherings_() {
  const today = isoToday_();
  return readEvents_()
    .filter(g => !g.hidden && g.status === 'upcoming' && g.date >= today)
    .map(g => ({ id: g.id, date: g.date, time: g.time, type: g.type, title: g.title, description: g.description, capacity: g.capacity, taken: g.taken }));
}

function signupCounts_() {
  const counts = {};
  sheet_(SIGNUPS_SHEET).getDataRange().getValues().slice(1).forEach(r => {
    const id = idOf_(r[1]);
    if (!id) return;
    const c = counts[id] || (counts[id] = { confirmed: 0, waitlist: 0, cancelled: 0 });
    const st = statusOf_(r[8]);
    if (st in c) c[st]++;
  });
  return counts;
}

/* ------------------------------------------------------------------ */
/* back office (password protected)                                    */
/* ------------------------------------------------------------------ */
const ADMIN_ACTIONS = {
  adminData: adminData_,
  saveEvent: saveEvent_,
  deleteEvent: deleteEvent_,
  updateSignup: updateSignup_,
  uploadImage: uploadImage_,
  syncTabs: d => { syncEventTabs_(); return json_({ ok: true }); },
};

function adminData_() {
  const tz = Session.getScriptTimeZone();
  const signups = sheet_(SIGNUPS_SHEET).getDataRange().getValues().slice(1).map((r, i) => ({
    row: i + 2,
    submitted: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, "yyyy-MM-dd'T'HH:mm") : String(r[0] || ''),
    eventId: idOf_(r[1]),
    date: toIsoDate_(r[2], tz) || String(r[2] || ''),
    event: String(r[3] || ''),
    first: String(r[4] || ''), last: String(r[5] || ''),
    email: String(r[6] || ''), phone: String(r[7] || ''),
    status: statusOf_(r[8]), notes: String(r[9] || ''),
  })).filter(x => x.eventId || x.email);
  return json_({ ok: true, events: readEvents_(), signups: signups, sheetUrl: book_().getUrl(), today: isoToday_(), timeZone: tz });
}

function saveEvent_(d) {
  const e = d.event || {};
  const date = String(e.date || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return fail_('please choose a date.');
  const title = clean_(e.title, 120) || "women's circle";
  const type = clean_(e.type, 60) || "women's circle";
  const time = clean_(e.time, 60);
  const description = String(e.description == null ? '' : e.description).replace(/\r/g, '').trim().slice(0, 2000);
  const capacity = Math.max(1, Math.min(500, Math.round(Number(e.capacity) || SETTINGS.defaultCapacity)));
  const status = EVENT_STATUSES.indexOf(e.status) >= 0 ? e.status : 'upcoming';
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return fail_('busy, please try again.');
  let id = e.id ? String(e.id) : '';
  try {
    const sh = sheet_(GATHERINGS_SHEET);
    sh.getRange(1, 9).setValue('status');
    const existing = id ? readEvents_().find(x => x.id === id) : null;
    if (id && !existing) return fail_('that event no longer exists. please refresh.');
    if (!id) id = date + '-' + Utilities.getUuid().slice(0, 4);
    const row = ["'" + id, date, "'" + time, safe_(type), safe_(title), safe_(description), capacity, !!e.hidden, status];
    if (existing) sh.getRange(existing.row, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  try { syncEventTabs_(); } catch (err) { console.error('tabs', err); }
  return json_({ ok: true, id: id });
}

function deleteEvent_(d) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return fail_('busy, please try again.');
  try {
    const ev = readEvents_().find(x => x.id === String(d.id));
    if (!ev) return fail_('that event no longer exists. please refresh.');
    if (ev.taken + ev.waitlist + ev.cancelled > 0) return fail_('this event has sign-ups, so it can’t be deleted. archive it instead.');
    sheet_(GATHERINGS_SHEET).deleteRow(ev.row);
    const tab = eventTabs_()[ev.id];
    if (tab) book_().deleteSheet(tab);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}

function updateSignup_(d) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return fail_('busy, please try again.');
  try {
    const sh = sheet_(SIGNUPS_SHEET), row = Number(d.row);
    if (!(row >= 2 && row <= sh.getLastRow())) return fail_('that sign-up no longer exists. please refresh.');
    const r = sh.getRange(row, 1, 1, 10).getValues()[0];
    if (idOf_(r[1]) !== String(d.eventId) || String(r[6]).trim().toLowerCase() !== String(d.email || '').trim().toLowerCase())
      return fail_('the sheet changed since you opened this page. please refresh and try again.');
    if (d.status != null) {
      if (STATUSES.indexOf(d.status) < 0) return fail_('unknown status.');
      sh.getRange(row, 9).setValue(d.status);
    }
    if (d.notes != null) sh.getRange(row, 10).setValue(safe_(clean_(d.notes, 500)));
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}

// photos for the website, kept in a hidden "website photos" tab of the sheet
// (split into chunks, since a cell holds at most 50,000 characters)
const PHOTOS_SHEET = 'website photos';
const CHUNK = 40000;

function photosSheet_() {
  const ss = book_();
  let sh = ss.getSheetByName(PHOTOS_SHEET);
  if (!sh) { sh = ss.insertSheet(PHOTOS_SHEET); sh.hideSheet(); }
  return sh;
}

function uploadImage_(d) {
  const key = String(d.key || '');
  if (!/^[a-z0-9-]{1,40}$/.test(key)) return fail_('unexpected image slot.');
  const data = String(d.data || '').replace(/[^A-Za-z0-9+/=]/g, '');
  if (!data) return fail_('that photo could not be read.');
  if (data.length > 2400000) return fail_('that photo is too large. please try a smaller one.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return fail_('busy, please try again.');
  try {
    const sh = photosSheet_();
    const keep = sh.getLastRow() ? sh.getDataRange().getValues().filter(r => String(r[0]) !== key) : [];
    for (let i = 0; i * CHUNK < data.length; i++) keep.push([key, i, data.slice(i * CHUNK, (i + 1) * CHUNK)]);
    sh.clearContents();
    sh.getRange(1, 1, keep.length, 3).setValues(keep);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true, ref: 'sheet:' + Date.now() });
}

function readImage_(key) {
  const sh = book_().getSheetByName(PHOTOS_SHEET);
  if (!sh || !sh.getLastRow()) return { ok: false, error: 'no photo' };
  const parts = sh.getDataRange().getValues().filter(r => String(r[0]) === key).sort((a, b) => Number(a[1]) - Number(b[1]));
  if (!parts.length) return { ok: false, error: 'no photo' };
  return { ok: true, data: 'data:image/jpeg;base64,' + parts.map(r => String(r[2])).join('') };
}

/* ------------------------------------------------------------------ */
/* one tab per event in the sheet, filled automatically from signups   */
/* the event id sits in hidden cell L1 of each tab                     */
/* ------------------------------------------------------------------ */
function eventTabs_() {
  const map = {};
  book_().getSheets().forEach(sh => {
    const n = sh.getName();
    if (n === GATHERINGS_SHEET || n === SIGNUPS_SHEET) return;
    const v = String(sh.getRange('L1').getValue() || '').trim();
    if (v) map[v] = sh;
  });
  return map;
}

function tabName_(e) {
  const p = e.date.split('-').map(Number);
  const day = Utilities.formatDate(new Date(p[0], p[1] - 1, p[2], 12), Session.getScriptTimeZone(), 'MMM d');
  return (day + ' · ' + e.title).toLowerCase().replace(/[\[\]*?\/\\:]/g, ' ').slice(0, 90);
}

function syncEventTabs_() {
  const ss = book_(), tabs = eventTabs_();
  readEvents_().filter(e => e.status !== 'archived').forEach(e => {
    const name = tabName_(e);
    let sh = tabs[e.id];
    if (!sh) {
      sh = ss.getSheetByName(name) || ss.insertSheet(name);
      sh.getRange(1, 1, 1, S_HEADERS.length).setValues([S_HEADERS]).setFontWeight('bold').setBackground('#F3E2DC');
      sh.setFrozenRows(1);
      sh.getRange('L1').setValue("'" + e.id);
      sh.hideColumns(12);
    } else if (sh.getName() !== name && !ss.getSheetByName(name)) {
      sh.setName(name);
    }
    // ids can be stored as text or (older rows) as dates, so compare them as text
    const S = SIGNUPS_SHEET;
    sh.getRange('A:A').setNumberFormat('yyyy-mm-dd h:mm');
    sh.getRange('B:C').setNumberFormat('yyyy-mm-dd');
    sh.getRange('A2').setFormula('=IFERROR(SORT(FILTER(' + S + '!A2:J, IF(ISNUMBER(' + S + '!B2:B), TEXT(' + S + '!B2:B, "yyyy-mm-dd"), ' + S + '!B2:B)=$L$1), 1, TRUE), "no sign-ups yet")');
  });
}

/* ------------------------------------------------------------------ */
/* editable page text (admin panel)                                    */
/* the password lives in Project Settings → Script properties, under   */
/* ADMIN_PASSWORD, so it is never in the public website code.          */
/* ------------------------------------------------------------------ */
const CONTENT_PREFIX = 'c:';

function readContent_() {
  const all = PropertiesService.getScriptProperties().getProperties();
  const out = {};
  Object.keys(all).forEach(k => { if (k.indexOf(CONTENT_PREFIX) === 0) out[k.slice(CONTENT_PREFIX.length)] = all[k]; });
  return out;
}

// returns a failure response, or null when the password is right
function checkAdmin_(password) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('adminFails') || 0);
  if (fails >= 8) return fail_('too many tries. please wait 10 minutes and try again.');
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!real) return fail_('the admin password has not been set up yet.');
  if (String(password || '') !== real) {
    cache.put('adminFails', String(fails + 1), 600);
    return fail_('that password is not right.');
  }
  return null;
}

function saveContent_(d) {
  const denied = checkAdmin_(d.password);
  if (denied) return denied;
  const content = d.content && typeof d.content === 'object' ? d.content : null;
  if (!content) return fail_('nothing to save.');
  const keys = Object.keys(content);
  if (keys.length > 300) return fail_('too many fields.');
  const next = {};
  for (const k of keys) {
    if (!/^[a-z0-9_.-]{1,60}$/i.test(k)) return fail_('unexpected field: ' + k);
    const v = String(content[k] == null ? '' : content[k]);
    if (v.length > 3000) return fail_('"' + k + '" is too long.');
    next[CONTENT_PREFIX + k] = v;
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return fail_('busy, please try again.');
  try {
    const props = PropertiesService.getScriptProperties();
    Object.keys(props.getProperties()).forEach(k => { if (k.indexOf(CONTENT_PREFIX) === 0 && !(k in next)) props.deleteProperty(k); });
    if (Object.keys(next).length) props.setProperties(next);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true, saved: keys.length });
}

/* ------------------------------------------------------------------ */
/* confirmation email                                                  */
/* ------------------------------------------------------------------ */
// default wording; ovi can change any of it in the back office (website → confirmation emails).
// placeholders: {name} {title} {date} {time} {venmo} {group chat}
const EMAIL_DEFAULTS = {
  'email.confirmed-subject': "you're in 🤍 {title}, {date}",
  'email.confirmed-body': [
    'dear {name},',
    "thank you for signing up. i'm so glad you're coming.",
    '{title}\n{date}, {time}\nmy home in charlottesville',
    "i'll text you the address before we gather. bring cozy clothes, a journal, and a blanket. tea and snacks will be waiting for you.",
    'the circle is offered by donation, $11 – 33 suggested, and no one is turned away. you can give in person or via venmo at {venmo}.',
    'if your plans change, reply to this email or message me in the {group chat} so someone on the waitlist can take your spot.',
    '🤍 ovi',
  ].join('\n\n'),
  'email.waitlist-subject': "you're on the waitlist · {date}",
  'email.waitlist-body': [
    'dear {name},',
    "thank you for reaching out. the circle on {date} is full right now, so i've added you to the waitlist.",
    "if a spot opens, i'll reach out right away. you're also welcome to sign up for another date, or join our {group chat} to hear about new gatherings first.",
    '🤍 ovi',
  ].join('\n\n'),
  'email.venmo-link': SETTINGS.venmoUrl,
  'email.venmo-name': SETTINGS.venmoHandle,
};

function sendEmail_(g, first, email, status) {
  const c = readContent_();
  const t = k => (typeof c[k] === 'string' && c[k].trim()) ? c[k] : EMAIL_DEFAULTS[k];
  const kind = status === 'confirmed' ? 'confirmed' : 'waitlist';
  const venmoUrl = /^https:\/\//.test(t('email.venmo-link')) ? t('email.venmo-link') : SETTINGS.venmoUrl;
  const venmoName = t('email.venmo-name');
  const link = (href, label) => `<a href="${esc_(href)}" style="color:#B4705A">${esc_(label)}</a>`;
  const vars = {
    name: { text: first.toLowerCase(), html: esc_(first.toLowerCase()) },
    title: { text: g.title, html: `<span style="font-family:Georgia,serif;font-size:20px;color:#3B2C2A">${esc_(g.title)}</span>` },
    date: { text: prettyDate_(g.date), html: esc_(prettyDate_(g.date)) },
    time: { text: g.time, html: esc_(g.time) },
    venmo: { text: `${venmoName} (${venmoUrl})`, html: `${link(venmoUrl, venmoName)} (${link(venmoUrl, venmoUrl)})` },
    'group chat': { text: `group chat (${SETTINGS.whatsappUrl})`, html: link(SETTINGS.whatsappUrl, 'group chat') },
  };
  const fill = (tpl, mode) => tpl.replace(/\{([a-z ]+)\}/g, (m, k) => (k in vars ? vars[k][mode] : m));
  const subject = fill(t(`email.${kind}-subject`), 'text').replace(/\s+/g, ' ').trim();
  const paras = t(`email.${kind}-body`).replace(/\r/g, '').split(/\n\s*\n/).map(p => p.trim()).filter(Boolean);
  const htmlParas = paras.map(p => fill(esc_(p), 'html').replace(/\n/g, '<br>'));
  const htmlBody =
    `<div style="background:#F8F2EC;padding:40px 20px;font-family:Helvetica,Arial,sans-serif">
      <div style="max-width:520px;margin:0 auto;background:#FCF8F4;border-radius:18px;padding:40px 36px;color:#7D6A63;font-size:15px;line-height:1.75">
        <div style="font-family:Georgia,serif;font-style:italic;font-size:22px;color:#3B2C2A;margin-bottom:24px">${SETTINGS.siteName}</div>
        ${htmlParas.map(p => `<p style="margin:0 0 16px">${p}</p>`).join('')}
      </div>
    </div>`;
  const body = paras.map(p => fill(p, 'text')).join('\n\n');
  MailApp.sendEmail({ to: email, subject: subject, htmlBody: htmlBody, body: body, name: SETTINGS.siteName, replyTo: SETTINGS.hostEmail });
}

/* ------------------------------------------------------------------ */
/* helpers                                                             */
/* ------------------------------------------------------------------ */
function ensureSheet_(ss, name, headers) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#F3E2DC');
  sh.setFrozenRows(1);
  return sh;
}
function book_() { return SpreadsheetApp.openById(SHEET_ID); }
function sheet_(name) {
  const sh = book_().getSheetByName(name);
  if (!sh) throw new Error(`missing "${name}" tab. run setup() first.`);
  return sh;
}
// sheets can turn an id like 2026-12-06 into a date; compare ids as text either way
function idOf_(v) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v == null ? '' : v).trim(); }
function statusOf_(v) { const s = String(v || '').trim().toLowerCase(); return s || 'confirmed'; }
function isoToday_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function toIsoDate_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const d = new Date(s);
  return isNaN(d) ? '' : Utilities.formatDate(d, tz, 'yyyy-MM-dd');
}
function prettyDate_(iso) {
  const p = iso.split('-').map(Number);
  return Utilities.formatDate(new Date(p[0], p[1] - 1, p[2], 12), Session.getScriptTimeZone(), 'EEEE, MMMM d').toLowerCase();
}
function clean_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max); }
function safe_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; } // stops sheets treating input as a formula
function esc_(s) { return String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function fail_(msg) { return json_({ ok: false, error: msg }); }

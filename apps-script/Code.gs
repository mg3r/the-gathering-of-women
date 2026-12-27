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
  griefWhatsappUrl: 'https://chat.whatsapp.com/Eajrune25CSG8UwdN19FcL',
  // where the website lives; used for newsletter unsubscribe links
  siteUrl: 'https://somahome.space/',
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
  try { autoTabs_(); } catch (err) { console.error('tabs', err); }
  // the public page data is kept ready for a minute so visitors don't wait for the sheet to be read each time;
  // any sign-up or back-office change clears it (see doPost)
  const cache = CacheService.getScriptCache();
  const hit = cache.get(SITE_CACHE_KEY);
  if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
  try { fillIds_(); } catch (err) { console.error('ids', err); }
  const out = JSON.stringify({ ok: true, gatherings: listGatherings_(), content: readContent_(), posts: listPosts_(false) });
  if (out.length < 90000) try { cache.put(SITE_CACHE_KEY, out, 60); } catch (err) { console.error('cache', err); }
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}

const SITE_CACHE_KEY = 'site:v1';

function doPost(e) {
  const out = handlePost_(e);
  try {
    const action = JSON.parse(e.postData.contents).action;
    if (action !== 'login' && action !== 'request' && action !== 'unsubscribe' && action !== 'subscribe') CacheService.getScriptCache().remove(SITE_CACHE_KEY);
  } catch (err) {}
  return out;
}

function handlePost_(e) {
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
  if (d.action === 'request') return request1on1_(d);
  if (d.action === 'unsubscribe') return unsubscribe_(d);
  if (d.action === 'subscribe') return subscribe_(d);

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
    if (already) return fail_("you're already signed up for this gathering 🤍 check your email for the details.");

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
// gatherings typed straight into the sheet can leave "id" blank: it is filled in once, from the date, and then
// stays the same even if the date changes, so sign-ups never lose their gathering
function fillIds_() {
  const sh = sheet_(GATHERINGS_SHEET), last = sh.getLastRow();
  if (last < 2) return;
  const needs = r => idOf_(r[0]) === '' && r[1] !== '' && r[1] != null;
  if (!sh.getRange(2, 1, last - 1, 2).getValues().some(needs)) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    const tz = Session.getScriptTimeZone(), rows = sh.getRange(2, 1, last - 1, 2).getValues();
    const used = {};
    rows.forEach(r => { if (idOf_(r[0])) used[idOf_(r[0])] = true; });
    rows.forEach((r, i) => {
      const date = needs(r) ? toIsoDate_(r[1], tz) : '';
      if (!date) return;
      let id = date;
      for (let n = 2; used[id]; n++) id = date + '-' + n; // a second gathering on the same day
      used[id] = true;
      sh.getRange(i + 2, 1).setValue("'" + id);
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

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
  updateRequest: updateRequest_,
  savePost: savePost_,
  deletePost: deletePost_,
  newsletterInfo: d => json_({ ok: true, ...newsletterInfo_() }),
  mailingList: d => json_({ ok: true, people: mailingList_() }),
  sendNewsletter: sendNewsletter_,
  previewInfo: previewInfo_,
  savePreviewImage: savePreviewImage_,
};

function adminData_() {
  try { fillIds_(); } catch (err) { console.error('ids', err); }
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
  return json_({ ok: true, events: readEvents_(), signups: signups, requests: readRequests_(), posts: listPosts_(true),
    newsletter: newsletterInfo_(), sheetUrl: book_().getUrl(), today: isoToday_(), timeZone: tz });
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
    else {
      // directly under the last gathering. appendRow would land near row 300, because the
      // pre-filled checkboxes in "hide from site" count as used rows
      const dates = sh.getRange(1, 2, Math.max(1, sh.getLastRow()), 1).getValues();
      let at = dates.length;
      while (at > 1 && String(dates[at - 1][0]).trim() === '') at--;
      at++;
      if (at > sh.getMaxRows()) sh.insertRowAfter(sh.getMaxRows());
      sh.getRange(at, 1, 1, row.length).setValues([row]);
    }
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

/* ------------------------------------------------------------------ */
/* link previews: the picture shown when someone shares a link to the  */
/* site. each page points at one public file in ovi's google drive;    */
/* uploading in the back office replaces that file's picture in place. */
/* ------------------------------------------------------------------ */
const OG_PAGES = { home: 'ovi-portrait.jpg', circles: 'candle.jpg', grief: 'flower-altar.jpg', blog: 'ovi-shore-prayer.jpg' };
function ogFiles_() { return JSON.parse(PropertiesService.getScriptProperties().getProperty('og:files') || '{}'); }
function ogUrl_(id) { return 'https://lh3.googleusercontent.com/d/' + id; }

// run once from the editor: makes the four public preview files from the site's current pictures
function setupPreviewImages() {
  const files = ogFiles_();
  Object.keys(OG_PAGES).forEach(p => {
    if (files[p]) return;
    const blob = UrlFetchApp.fetch('https://somahome.space/img/og/' + OG_PAGES[p]).getBlob().setName('link preview - ' + p + '.jpg');
    const f = DriveApp.createFile(blob);
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    files[p] = f.getId();
  });
  PropertiesService.getScriptProperties().setProperty('og:files', JSON.stringify(files));
  Logger.log(JSON.stringify(files));
}

function previewInfo_() {
  const f = ogFiles_();
  return json_({ ok: true, pages: Object.keys(OG_PAGES).map(p => ({ page: p, url: f[p] ? ogUrl_(f[p]) : '' })) });
}

function savePreviewImage_(d) {
  const page = String(d.page || '');
  if (!OG_PAGES[page]) return fail_('unexpected page.');
  const data = String(d.data || '').replace(/[^A-Za-z0-9+/=]/g, '');
  if (!data) return fail_('that photo could not be read.');
  if (data.length > 2400000) return fail_('that photo is too large. please try a smaller one.');
  const id = ogFiles_()[page];
  if (!id) return fail_('link previews are not set up yet.');
  const blob = Utilities.newBlob(Utilities.base64Decode(data), 'image/jpeg', 'link preview - ' + page + '.jpg');
  Drive.Files.update({}, id, blob);
  return json_({ ok: true, url: ogUrl_(id) });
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

// upcoming gatherings' tabs, soonest first: these belong at the far left of the sheet
function upcomingTabs_(events, tabs) {
  const today = isoToday_();
  return events.filter(e => e.status === 'upcoming' && e.date >= today && tabs[e.id]).map(e => tabs[e.id]);
}

// called on website visits (at most every 5 minutes): adds a tab for any event that has none, including
// events typed straight into the "gatherings" tab, and fixes tabs with an old name or in the wrong place
function autoTabs_() {
  const cache = CacheService.getScriptCache();
  if (cache.get('tabsChecked')) return;
  cache.put('tabsChecked', '1', 300);
  const tabs = eventTabs_(), events = readEvents_(), order = book_().getSheets().map(sh => sh.getName());
  const off = events.some(e => e.status !== 'archived' &&
    (!tabs[e.id] || (tabs[e.id].getName() !== tabName_(e) && order.indexOf(tabName_(e)) < 0)));
  if (off || upcomingTabs_(events, tabs).some((sh, i) => order[i] !== sh.getName())) syncEventTabs_();
}

function syncEventTabs_() {
  const ss = book_(), tabs = eventTabs_(), events = readEvents_();
  events.filter(e => e.status !== 'archived').forEach(e => {
    const name = tabName_(e);
    let sh = tabs[e.id];
    if (!sh) {
      sh = ss.getSheetByName(name) || ss.insertSheet(name);
      sh.getRange(1, 1, 1, S_HEADERS.length).setValues([S_HEADERS]).setFontWeight('bold').setBackground('#F3E2DC');
      sh.setFrozenRows(1);
      sh.getRange('L1').setValue("'" + e.id);
      sh.hideColumns(12);
      tabs[e.id] = sh;
    } else if (sh.getName() !== name && !ss.getSheetByName(name)) {
      sh.setName(name);
    }
    // ids can be stored as text or (older rows) as dates, so compare them as text
    const S = SIGNUPS_SHEET;
    sh.getRange('A:A').setNumberFormat('yyyy-mm-dd h:mm');
    sh.getRange('B:C').setNumberFormat('yyyy-mm-dd');
    sh.getRange('A2').setFormula('=IFERROR(SORT(FILTER(' + S + '!A2:J, IF(ISNUMBER(' + S + '!B2:B), TEXT(' + S + '!B2:B, "yyyy-mm-dd"), ' + S + '!B2:B)=$L$1), 1, TRUE), "no sign-ups yet")');
  });
  upcomingTabs_(events, tabs).forEach((sh, i) => {
    if (sh.getIndex() === i + 1) return;
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(i + 1);
  });
}

/* ------------------------------------------------------------------ */
/* 1-1 support requests (form on the home page)                        */
/* ------------------------------------------------------------------ */
const REQUESTS_SHEET = '1-1 requests';
const R_HEADERS = ['submitted', 'first name', 'last name', 'email', 'phone', 'interested in', 'prefers', 'message', 'status', 'notes'];
const REQUEST_STATUSES = ['new', 'contacted', 'booked', 'closed'];

function request1on1_(d) {
  const first = clean_(d.first, 60), last = clean_(d.last, 60);
  const email = clean_(d.email, 120).toLowerCase(), phone = clean_(d.phone, 30);
  const interest = clean_(d.interest, 120), prefers = clean_(d.prefers, 60);
  const message = String(d.message == null ? '' : d.message).replace(/\r/g, '').trim().slice(0, 3000);
  if (!first || !email) return fail_('please add your name and email.');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return fail_('please check your email address.');
  const sh = ensureSheet_(book_(), REQUESTS_SHEET, R_HEADERS);
  sh.appendRow([new Date(), safe_(first), safe_(last), safe_(email), "'" + phone, safe_(interest), safe_(prefers), safe_(message), 'new', '']);
  try {
    const lines = [
      `${first} ${last} would like to connect about 1-1 support.`,
      `interested in: ${interest || '—'}`, `prefers: ${prefers || '—'}`,
      `email: ${email}`, `phone: ${phone || '—'}`, '', message || '(no message)', '',
      'reply to this email to answer them directly. all requests are in the back office → 1-1 requests.',
    ];
    MailApp.sendEmail({ to: SETTINGS.hostEmail, subject: `new 1-1 request · ${first} ${last}`.trim(), body: lines.join('\n'), replyTo: email, name: 'somahome website' });
  } catch (err) { console.error('request email', err); }
  return json_({ ok: true });
}

function readRequests_() {
  const sh = book_().getSheetByName(REQUESTS_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const tz = Session.getScriptTimeZone();
  return sh.getDataRange().getValues().slice(1).map((r, i) => ({
    row: i + 2,
    submitted: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, "yyyy-MM-dd'T'HH:mm") : String(r[0] || ''),
    first: String(r[1] || ''), last: String(r[2] || ''), email: String(r[3] || ''), phone: String(r[4] || ''),
    interest: String(r[5] || ''), prefers: String(r[6] || ''), message: String(r[7] || ''),
    status: REQUEST_STATUSES.indexOf(String(r[8] || '').trim()) >= 0 ? String(r[8]).trim() : 'new', notes: String(r[9] || ''),
  })).filter(x => x.email);
}

function updateRequest_(d) {
  const sh = book_().getSheetByName(REQUESTS_SHEET), row = Number(d.row);
  if (!sh || !(row >= 2 && row <= sh.getLastRow())) return fail_('that request no longer exists. please refresh.');
  if (String(sh.getRange(row, 4).getValue()).trim().toLowerCase() !== String(d.email || '').trim().toLowerCase())
    return fail_('the sheet changed since you opened this page. please refresh and try again.');
  if (d.status != null) {
    if (REQUEST_STATUSES.indexOf(d.status) < 0) return fail_('unknown status.');
    sh.getRange(row, 9).setValue(d.status);
  }
  if (d.notes != null) sh.getRange(row, 10).setValue(safe_(clean_(d.notes, 500)));
  return json_({ ok: true });
}

/* ------------------------------------------------------------------ */
/* blog                                                                */
/* ------------------------------------------------------------------ */
const BLOG_SHEET = 'blog';
const B_HEADERS = ['id', 'date', 'title', 'tags', 'body', 'photo', 'published'];

function listPosts_(includeDrafts) {
  const sh = book_().getSheetByName(BLOG_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const tz = Session.getScriptTimeZone();
  return sh.getDataRange().getValues().slice(1).map((r, i) => ({
    row: i + 2, id: idOf_(r[0]), date: toIsoDate_(r[1], tz), title: String(r[2] || ''), tags: String(r[3] || ''),
    body: String(r[4] || ''), photo: String(r[5] || ''), published: r[6] === true || /^(true|yes|x)$/i.test(String(r[6]).trim()),
  })).filter(p => p.id && p.title && (includeDrafts || p.published))
    .sort((a, b) => b.date.localeCompare(a.date));
}

function savePost_(d) {
  const p = d.post || {};
  const title = clean_(p.title, 160);
  if (!title) return fail_('please give the post a title.');
  const date = /^\d{4}-\d{2}-\d{2}$/.test(String(p.date || '')) ? p.date : isoToday_();
  const body = String(p.body == null ? '' : p.body).replace(/\r/g, '').trim().slice(0, 40000);
  const tags = clean_(p.tags, 200), photo = /^(sheet:[a-z0-9-]{1,40}|https:\/\/\S+)?$/.test(String(p.photo || '')) ? String(p.photo || '') : '';
  const sh = ensureSheet_(book_(), BLOG_SHEET, B_HEADERS);
  let id = String(p.id || '');
  const existing = id ? listPosts_(true).find(x => x.id === id) : null;
  if (id && !existing) return fail_('that post no longer exists. please refresh.');
  if (!id) {
    const base = title.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 50) || 'post';
    const taken = listPosts_(true).map(x => x.id);
    id = base; for (let n = 2; taken.indexOf(id) >= 0; n++) id = base + '-' + n;
  }
  const row = ["'" + id, date, safe_(title), safe_(tags), safe_(body), photo, !!p.published];
  if (existing) sh.getRange(existing.row, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
  return json_({ ok: true, id: id });
}

function deletePost_(d) {
  const post = listPosts_(true).find(x => x.id === String(d.id));
  if (!post) return fail_('that post no longer exists. please refresh.');
  book_().getSheetByName(BLOG_SHEET).deleteRow(post.row);
  return json_({ ok: true });
}

/* ------------------------------------------------------------------ */
/* newsletter: written in the back office, sent from ovi's gmail to    */
/* everyone who has signed up for anything, minus unsubscribes.        */
/* gmail allows ~100 emails a day, so big sends continue the next day. */
/* ------------------------------------------------------------------ */
const NEWS_SHEET = 'newsletters';
const SENDS_SHEET = 'newsletter sends';
const UNSUB_SHEET = 'unsubscribed';
const KEEP_FOR_CONFIRMATIONS = 15; // leave room in the daily quota for sign-up emails

function newsSecret_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('NEWS_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('NEWS_SECRET', s); }
  return s;
}
function unsubToken_(email) {
  const sig = Utilities.computeHmacSha256Signature(String(email).toLowerCase(), newsSecret_());
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '').slice(0, 22);
}
function unsubscribed_() {
  const sh = book_().getSheetByName(UNSUB_SHEET);
  const out = {};
  if (sh && sh.getLastRow() > 1) sh.getDataRange().getValues().slice(1).forEach(r => { out[String(r[0]).trim().toLowerCase()] = true; });
  return out;
}
function unsubscribe_(d) {
  const email = clean_(d.email, 120).toLowerCase();
  if (!email || String(d.token || '') !== unsubToken_(email)) return fail_('that unsubscribe link is not valid.');
  if (!unsubscribed_()[email]) ensureSheet_(book_(), UNSUB_SHEET, ['email', 'unsubscribed']).appendRow([email, new Date()]);
  return json_({ ok: true });
}

// newsletter only: people who just want to hear from ovi
const LIST_SHEET = 'newsletter list';
function subscribe_(d) {
  const name = clean_(d.first, 60), email = clean_(d.email, 120).toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return fail_('please check your email address.');
  const lock = LockService.getScriptLock(); lock.tryLock(10000);
  try {
    const sh = ensureSheet_(book_(), LIST_SHEET, ['name', 'email', 'joined']);
    const have = sh.getLastRow() > 1 && sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues().some(r => String(r[0]).trim().toLowerCase() === email);
    if (!have) sh.appendRow([name, email, new Date()]);
    // signing up again undoes an earlier unsubscribe
    const un = book_().getSheetByName(UNSUB_SHEET);
    if (un && un.getLastRow() > 1) {
      const vals = un.getRange(2, 1, un.getLastRow() - 1, 1).getValues();
      for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0]).trim().toLowerCase() === email) un.deleteRow(i + 2);
    }
  } finally { lock.releaseLock(); }
  return json_({ ok: true });
}

// everyone who has signed up for anything, newest name wins
function audience_() {
  const out = {}, unsub = unsubscribed_();
  const list = book_().getSheetByName(LIST_SHEET);
  if (list && list.getLastRow() > 1) list.getDataRange().getValues().slice(1).forEach(r => {
    const email = String(r[1] || '').trim().toLowerCase();
    if (email && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) && !unsub[email]) out[email] = String(r[0] || '').trim();
  });
  sheet_(SIGNUPS_SHEET).getDataRange().getValues().slice(1).forEach(r => {
    const email = String(r[6] || '').trim().toLowerCase();
    if (email && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) && !unsub[email]) out[email] = String(r[4] || '').trim();
  });
  return out;
}

// the whole mailing list for the back office: one row per email, with where they signed up
function mailingList_() {
  const tz = Session.getScriptTimeZone(), unsub = unsubscribed_(), by = {};
  const day = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v || '').slice(0, 10);
  const add = (email, name, from, when) => {
    email = String(email || '').trim().toLowerCase();
    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return;
    const p = by[email] || (by[email] = { email: email, name: '', from: [], joined: '', unsubscribed: !!unsub[email] });
    if (name) p.name = String(name).trim();
    if (from && p.from.indexOf(from) < 0) p.from.push(from);
    const d = day(when); if (d && (!p.joined || d < p.joined)) p.joined = d;
  };
  const list = book_().getSheetByName(LIST_SHEET);
  if (list && list.getLastRow() > 1) list.getDataRange().getValues().slice(1).forEach(r => add(r[1], r[0], 'newsletter sign-up', r[2]));
  sheet_(SIGNUPS_SHEET).getDataRange().getValues().slice(1).forEach(r => add(r[6], [r[4], r[5]].filter(String).join(' '), String(r[3] || 'a gathering'), r[0]));
  return Object.keys(by).map(k => by[k]).sort((a, b) => (b.joined || '').localeCompare(a.joined || ''));
}

function newsletterInfo_() {
  const tz = Session.getScriptTimeZone(), aud = audience_();
  const sh = book_().getSheetByName(NEWS_SHEET), sends = book_().getSheetByName(SENDS_SHEET);
  const sentBy = {};
  if (sends && sends.getLastRow() > 1) sends.getDataRange().getValues().slice(1).forEach(r => { (sentBy[r[0]] = sentBy[r[0]] || {})[String(r[1]).toLowerCase()] = true; });
  const issues = (sh && sh.getLastRow() > 1 ? sh.getDataRange().getValues().slice(1) : []).map(r => {
    const id = String(r[0]), s = sentBy[id] || {};
    return { id: id, created: r[1] instanceof Date ? Utilities.formatDate(r[1], tz, "yyyy-MM-dd'T'HH:mm") : String(r[1] || ''),
      subject: String(r[2] || ''), body: String(r[3] || ''), sent: Object.keys(s).length,
      remaining: Object.keys(aud).filter(e => !s[e]).length };
  }).reverse();
  let quota = 0; try { quota = MailApp.getRemainingDailyQuota(); } catch (err) {}
  const unsubCount = Object.keys(unsubscribed_()).length;
  return { audience: Object.keys(aud).length, unsubscribed: unsubCount, quota: Math.max(0, quota - KEEP_FOR_CONFIRMATIONS), issues: issues };
}

function newsletterHtml_(subject, body, unsubUrl) {
  const paras = String(body).replace(/\r/g, '').split(/\n\s*\n/).map(p => p.trim()).filter(Boolean);
  const html = paras.map(p => esc_(p).replace(/\*([^*\n]+)\*/g, '<strong>$1</strong>')
    .replace(/(https?:\/\/[^\s<]+[^\s<.,;:!?)])/g, '<a href="$1" style="color:#9A6B70">$1</a>').replace(/\n/g, '<br>'));
  return `<div style="background:#F8F2EC;padding:40px 20px;font-family:Helvetica,Arial,sans-serif">
      <div style="max-width:560px;margin:0 auto;background:#FCF8F4;border-radius:18px;padding:40px 36px;color:#5E4E48;font-size:15.5px;line-height:1.75">
        ${html.map(p => `<p style="margin:0 0 16px">${p}</p>`).join('')}
      </div>
      <p style="text-align:center;font-size:12px;color:#9A8A83;margin-top:18px">you're receiving this because you've gathered with ovi.
        <a href="${esc_(unsubUrl)}" style="color:#9A8A83">unsubscribe</a></p>
    </div>`;
}

function sendNewsletter_(d) {
  const subject = clean_(d.subject, 200), body = String(d.body == null ? '' : d.body).replace(/\r/g, '').trim();
  const book = book_();
  const sh = ensureSheet_(book, NEWS_SHEET, ['id', 'created', 'subject', 'body']);
  let id = String(d.id || ''), issue = null;
  if (id) {
    const rows = sh.getDataRange().getValues().slice(1);
    issue = rows.find(r => String(r[0]) === id);
    if (!issue) return fail_('that newsletter no longer exists. please refresh.');
  }
  const subj = issue ? String(issue[2]) : subject, text = issue ? String(issue[3]) : body;
  if (!subj || !text) return fail_('please add a subject and a message.');
  const send = (to, first) => {
    const unsubUrl = SETTINGS.siteUrl + 'unsubscribe.html?e=' + encodeURIComponent(to) + '&t=' + unsubToken_(to);
    const personal = t => t.replace(/\{name\}/g, (first || 'friend').toLowerCase());
    MailApp.sendEmail({ to: to, subject: personal(subj), htmlBody: newsletterHtml_(subj, personal(text), unsubUrl),
      body: personal(text) + '\n\n—\nunsubscribe: ' + unsubUrl, name: SETTINGS.hostName, replyTo: SETTINGS.hostEmail });
  };
  if (d.test) { send(SETTINGS.hostEmail, SETTINGS.hostName); return json_({ ok: true, test: true }); }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return fail_('busy, please try again.');
  try {
    if (!id) { id = 'n' + Date.now(); sh.appendRow([id, new Date(), safe_(subj), safe_(text)]); }
    const sends = ensureSheet_(book, SENDS_SHEET, ['newsletter', 'email', 'sent']);
    const done = {};
    if (sends.getLastRow() > 1) sends.getDataRange().getValues().slice(1).forEach(r => { if (String(r[0]) === id) done[String(r[1]).toLowerCase()] = true; });
    const aud = audience_();
    const todo = Object.keys(aud).filter(e => !done[e]);
    let quota = 0; try { quota = MailApp.getRemainingDailyQuota() - KEEP_FOR_CONFIRMATIONS; } catch (err) {}
    const batch = todo.slice(0, Math.max(0, Math.min(quota, 90)));
    const sentRows = [];
    for (const e of batch) {
      try { send(e, aud[e]); sentRows.push([id, e, new Date()]); } catch (err) { console.error('newsletter', e, err); }
    }
    if (sentRows.length) sends.getRange(sends.getLastRow() + 1, 1, sentRows.length, 3).setValues(sentRows);
    return json_({ ok: true, id: id, sent: sentRows.length, remaining: todo.length - sentRows.length });
  } finally {
    lock.releaseLock();
  }
}

/* ------------------------------------------------------------------ */
/* editable page text (admin panel)                                    */
/* the password lives in Project Settings → Script properties, under   */
/* ADMIN_PASSWORD, so it is never in the public website code.          */
/* ------------------------------------------------------------------ */
// never edit the c: texts on google's script properties page: its one-line boxes remove every line break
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
  // only the fields that changed are sent. older copies of the back office sent everything, so a page
  // left open could put old text back over newer text
  if (!d.patch) return fail_('this page is out of date. please refresh it, then make your change again.');
  const content = d.content && typeof d.content === 'object' ? d.content : null;
  if (!content) return fail_('nothing to save.');
  const remove = Array.isArray(d.remove) ? d.remove.map(String).filter(k => !(k in content)) : [];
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
    remove.forEach(k => props.deleteProperty(CONTENT_PREFIX + k));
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
// placeholders: {name} {title} {date} {time} {venmo} {whatsapp group}
const EMAIL_DEFAULTS = {
  'email.confirmed-subject': "you're in 🤍 {title}, {date}",
  'email.confirmed-body': [
    'dear {name},',
    "thank you for signing up. i'm so glad you're coming.",
    '{title}\n{date}, {time}\nmy home',
    "i'll text you the address before we gather. bring cozy clothes, a journal, and a blanket. tea and snacks will be waiting for you.",
    'the circle is offered by donation, $18 – 36 suggested, and no one is turned away. you can give in person or via venmo at {venmo}.',
    'if your plans change, reply to this email or message me in the {whatsapp group} so someone on the waitlist can take your spot.',
    '🤍 ovi',
  ].join('\n\n'),
  'email.waitlist-subject': "you're on the waitlist · {date}",
  'email.waitlist-body': [
    'dear {name},',
    "thank you for reaching out. the circle on {date} is full right now, so i've added you to the waitlist.",
    "if a spot opens, i'll reach out right away. you're also welcome to sign up for another date, or join our {whatsapp group} to hear about new gatherings first.",
    '🤍 ovi',
  ].join('\n\n'),
  'email.venmo-link': SETTINGS.venmoUrl,
  'email.venmo-name': SETTINGS.venmoHandle,
};

function isGrief_(g) { return /grief/i.test(String(g.type || '') + ' ' + String(g.title || '')); }

function sendEmail_(g, first, email, status) {
  const c = readContent_();
  const grief = isGrief_(g);
  // grief gatherings use their own wording when ovi has written it, otherwise the circle wording
  const t = k => {
    if (grief && /^email\.(confirmed|waitlist)-/.test(k)) {
      const gk = k.replace('email.', 'email.grief-');
      if (typeof c[gk] === 'string' && c[gk].trim()) return c[gk];
    }
    return (typeof c[k] === 'string' && c[k].trim()) ? c[k] : EMAIL_DEFAULTS[k];
  };
  const chatUrl = grief ? SETTINGS.griefWhatsappUrl : SETTINGS.whatsappUrl;
  const kind = status === 'confirmed' ? 'confirmed' : 'waitlist';
  const venmoUrl = /^https:\/\//.test(t('email.venmo-link')) ? t('email.venmo-link') : SETTINGS.venmoUrl;
  const venmoName = t('email.venmo-name');
  const link = (href, label) => `<a href="${esc_(href)}" style="color:#9A6B70">${esc_(label)}</a>`;
  const vars = {
    name: { text: first.toLowerCase(), html: esc_(first.toLowerCase()) },
    title: { text: g.title, html: `<span style="font-family:Georgia,serif;font-size:20px;color:#3B2C2A">${esc_(g.title)}</span>` },
    date: { text: prettyDate_(g.date), html: esc_(prettyDate_(g.date)) },
    time: { text: g.time, html: esc_(g.time) },
    venmo: { text: `${venmoName} (${venmoUrl})`, html: link(venmoUrl, venmoName) },
    'whatsapp group': { text: `whatsapp group (${chatUrl})`, html: link(chatUrl, 'whatsapp group') },
    'group chat': { text: `whatsapp group (${chatUrl})`, html: link(chatUrl, 'whatsapp group') }, // older wording
  };
  const fill = (tpl, mode) => tpl.replace(/\{([a-z ]+)\}/g, (m, k) => (k in vars ? vars[k][mode] : m));
  const subject = fill(t(`email.${kind}-subject`), 'text').replace(/\s+/g, ' ').trim();
  const paras = t(`email.${kind}-body`).replace(/\r/g, '').split(/\n\s*\n/).map(p => p.trim()).filter(Boolean);
  const htmlParas = paras.map(p => fill(esc_(p), 'html').replace(/\n/g, '<br>'));
  const htmlBody =
    `<div style="background:#F8F2EC;padding:40px 20px;font-family:Helvetica,Arial,sans-serif">
      <div style="max-width:520px;margin:0 auto;background:#FCF8F4;border-radius:18px;padding:40px 36px;color:#7D6A63;font-size:15px;line-height:1.75">
        <div style="font-family:Georgia,serif;font-size:22px;color:#3B2C2A;margin-bottom:24px">${grief ? 'grief gatherings' : SETTINGS.siteName}</div>
        ${htmlParas.map(p => `<p style="margin:0 0 16px">${p}</p>`).join('')}
      </div>
    </div>`;
  const body = paras.map(p => fill(p, 'text')).join('\n\n');
  MailApp.sendEmail({ to: email, subject: subject, htmlBody: htmlBody, body: body, name: grief ? 'grief gatherings · ovi' : SETTINGS.siteName, replyTo: SETTINGS.hostEmail });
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

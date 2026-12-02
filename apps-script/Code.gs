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
  venmoUrl: 'https://venmo.com/u/ovitappe',
  venmoHandle: '@ovitappe',
  whatsappUrl: 'https://chat.whatsapp.com/KVHeXjIJzV0EMe85EEDFXt?mode=gi_t',
  defaultCapacity: 7,
  sendConfirmationEmails: true,
};

// the google sheet this script reads and writes
const SHEET_ID = '1TRFJ74lTI1nFoDygiDdwc6L0PVqoUlnfjXwHkMzXjFA';

const GATHERINGS_SHEET = 'gatherings';
const SIGNUPS_SHEET = 'signups';
const G_HEADERS = ['id', 'date', 'time', 'type', 'title', 'description', 'capacity', 'hide from site'];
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
}

/* send yourself a sample confirmation (also approves gmail sending) */
function sendTestEmail() {
  const g = listGatherings_()[0] || { id: 'test', date: isoToday_(), time: '6:30 – 8:30 pm', title: "women's circle" };
  sendEmail_(g, SETTINGS.hostName, SETTINGS.hostEmail, 'confirmed');
}

/* ------------------------------------------------------------------ */
/* website endpoints                                                   */
/* ------------------------------------------------------------------ */
function doGet() {
  return json_({ ok: true, gatherings: listGatherings_(), content: readContent_() });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); }
  catch (err) { return fail_('something went wrong. please try again.'); }

  if (d.action === 'login') return checkAdmin_(d.password) || json_({ ok: true });
  if (d.action === 'saveContent') return saveContent_(d);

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
    sh.appendRow([new Date(), g.id, g.date, g.title, safe_(first), safe_(last), safe_(email), safe_(phone), status, donation ? 'donation: ' + safe_(donation) : '']);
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
function listGatherings_() {
  const tz = Session.getScriptTimeZone();
  const today = isoToday_();
  const counts = confirmedCounts_();
  return sheet_(GATHERINGS_SHEET).getDataRange().getValues().slice(1)
    .filter(r => r[1] !== '' && r[1] != null)
    .map(r => {
      const date = toIsoDate_(r[1], tz);
      const id = r[0] === '' || r[0] == null ? date : idOf_(r[0]);
      return {
        id: id,
        date: date,
        time: r[2] instanceof Date ? Utilities.formatDate(r[2], tz, 'h:mm a').toLowerCase() : String(r[2] || '').trim(),
        type: String(r[3] || "women's circle").trim(),
        title: String(r[4] || "women's circle").trim(),
        description: String(r[5] || '').trim(),
        capacity: Number(r[6]) || SETTINGS.defaultCapacity,
        hidden: r[7] === true || /^(true|yes|x)$/i.test(String(r[7]).trim()),
        taken: counts[id] || 0,
      };
    })
    .filter(g => g.date && !g.hidden && g.date >= today)
    .sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time))
    .map(g => { delete g.hidden; return g; });
}

function confirmedCounts_() {
  const counts = {};
  sheet_(SIGNUPS_SHEET).getDataRange().getValues().slice(1).forEach(r => {
    const id = idOf_(r[1]);
    if (id && statusOf_(r[8]) === 'confirmed') counts[id] = (counts[id] || 0) + 1;
  });
  return counts;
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
function sendEmail_(g, first, email, status) {
  const day = prettyDate_(g.date);
  const confirmed = status === 'confirmed';
  const name = esc_(first.toLowerCase());
  const subject = confirmed ? `you're in 🤍 ${g.title}, ${day}` : `you're on the waitlist · ${day}`;
  const venmo = `<a href="${SETTINGS.venmoUrl}" style="color:#B4705A">${SETTINGS.venmoHandle}</a> (<a href="${SETTINGS.venmoUrl}" style="color:#B4705A">${SETTINGS.venmoUrl}</a>)`;
  const chat = `<a href="${SETTINGS.whatsappUrl}" style="color:#B4705A">group chat</a>`;
  const paras = confirmed ? [
    `dear ${name},`,
    `thank you for signing up. i'm so glad you're coming.`,
    `<span style="font-family:Georgia,serif;font-size:20px;color:#3B2C2A">${esc_(g.title)}</span><br>${day}, ${esc_(g.time)}<br>my home in charlottesville`,
    `i'll text you the address before we gather. bring cozy clothes, a journal, and a blanket. tea and snacks will be waiting for you.`,
    `the circle is offered by donation, $11 – 33 suggested, and no one is turned away. you can give in person or via venmo at ${venmo}.`,
    `if your plans change, reply to this email or message me in the ${chat} so someone on the waitlist can take your spot.`,
    `🤍 ovi`,
  ] : [
    `dear ${name},`,
    `thank you for reaching out. the circle on ${day} is full right now, so i've added you to the waitlist.`,
    `if a spot opens, i'll reach out right away. you're also welcome to sign up for another date, or join our <a href="${SETTINGS.whatsappUrl}" style="color:#B4705A">whatsapp group</a> to hear about new gatherings first.`,
    `🤍 ovi`,
  ];
  const htmlBody =
    `<div style="background:#F8F2EC;padding:40px 20px;font-family:Helvetica,Arial,sans-serif">
      <div style="max-width:520px;margin:0 auto;background:#FCF8F4;border-radius:18px;padding:40px 36px;color:#7D6A63;font-size:15px;line-height:1.75">
        <div style="font-family:Georgia,serif;font-style:italic;font-size:22px;color:#3B2C2A;margin-bottom:24px">${SETTINGS.siteName}</div>
        ${paras.map(p => `<p style="margin:0 0 16px">${p}</p>`).join('')}
      </div>
    </div>`;
  const body = paras.join('\n\n').replace(/<br>/g, '\n').replace(/<[^>]+>/g, '');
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

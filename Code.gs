/**
 * Dhoomimal Art Centre — Private Views backend
 * Paste this into the "Dhoomimal Archives" sheet: Extensions → Apps Script.
 * It reads the "Artworks" tab and saves links in the "Private Links" tab.
 */

// ⚠️ Admin login for the website. Add more emails inside the [ ] if needed, e.g. ['a@gmail.com', 'b@gmail.com']
const ADMIN_EMAILS = ['marketingdhoomimal@gmail.com'];
const ADMIN_PASSWORD = 'dhoomimal2026';

const ARTWORKS_TAB = 'Artworks';
const LINKS_TAB = 'Private Links';
const LINK_HEADERS = ['Token', 'Name', 'Artwork Codes', 'Expiry Date', 'Created Date', 'Active', 'Views', 'Last Opened'];
const VIEWS_TAB = 'Link Views';
const VIEW_HEADERS = ['Time', 'Token', 'Name', 'Event', 'Artwork', 'Value', 'Visitor', 'Device', 'Browser', 'OS', 'Screen', 'Language', 'Came From'];
const TRACK_EVENTS = ['zoom', 'enquire_email', 'enquire_whatsapp', 'time'];
const TZ = 'Asia/Kolkata';

/* ---------- Entry points ---------- */

// Public: buyer opens a private link →  ?token=XXXX
function doGet(e) {
  const p = (e && e.parameter) || {};
  const token = String(p.token || '').trim();
  if (!token) return json({ ok: true, service: 'Dhoomimal private views' });
  const res = viewLink(token);
  // nt=1 means the gallery's own admin device: don't count it
  if (p.nt !== '1') { try { logEvent(token, res.ok ? 'open' : 'open_' + res.error, p); } catch (err) {} }
  return json(res);
}

// Admin actions (password checked on every call)
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return json({ ok: false, error: 'Bad request' }); }

  // Public: buyer activity (zoom, enquiry clicks, time on page). No password needed.
  if (body.action === 'track') {
    if (TRACK_EVENTS.indexOf(body.ev) > -1) { try { logEvent(String(body.token || ''), body.ev, body); } catch (err) {} }
    return json({ ok: true });
  }
  const email = String(body.email || '').trim().toLowerCase();
  const allowed = ADMIN_EMAILS.map(x => x.trim().toLowerCase()).indexOf(email) > -1;
  if (!allowed || String(body.password || '') !== ADMIN_PASSWORD) return json({ ok: false, error: 'Wrong email or password' });

  try {
    switch (body.action) {
      case 'login':      return json({ ok: true });
      case 'artworks':   return json({ ok: true, artworks: readArtworks() });
      case 'links':      return json({ ok: true, links: readLinks() });
      case 'createLink': return json(createLink(body));
      case 'setActive':  return json(setActive(body.token, body.active));
      case 'stats':      return json({ ok: true, events: readEvents(String(body.token || '')) });
      case 'deleteLink': return json(deleteLink(String(body.token || '')));
      default:           return json({ ok: false, error: 'Unknown action' });
    }
  } catch (err) {
    return json({ ok: false, error: String(err && err.message || err) });
  }
}

/* ---------- Artworks ---------- */

function readArtworks() {
  const sh = SpreadsheetApp.getActive().getSheetByName(ARTWORKS_TAB);
  if (!sh) throw new Error('Tab "' + ARTWORKS_TAB + '" not found');
  const values = sh.getDataRange().getDisplayValues();
  const head = values.shift().map(h => String(h).trim().toLowerCase());
  const col = name => head.indexOf(name);
  const c = {
    code: col('code'), artist: col('artist'), title: col('title'), size: col('size'),
    medium: col('medium'), year: col('year'), image: col('image url'), price: col('price')
  };
  return values
    .filter(r => c.code > -1 && String(r[c.code]).trim())
    .map(r => ({
      code: String(r[c.code]).trim(),
      artist: get(r, c.artist), title: get(r, c.title), size: get(r, c.size),
      medium: get(r, c.medium), year: get(r, c.year), price: get(r, c.price),
      image: driveImage(get(r, c.image))
    }));
}

function get(row, i) { return i > -1 ? String(row[i] || '').trim() : ''; }

// Turns a Google Drive share link into a direct image URL
function driveImage(url) {
  if (!url) return '';
  const m = url.match(/\/d\/([\w-]{20,})/) || url.match(/[?&]id=([\w-]{20,})/);
  return m ? 'https://drive.google.com/thumbnail?id=' + m[1] + '&sz=w1600' : url;
}

/* ---------- Private links ---------- */

function linksSheet() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(LINKS_TAB);
  if (!sh) sh = ss.insertSheet(LINKS_TAB);
  if (sh.getLastRow() === 0) sh.appendRow(LINK_HEADERS);
  // Older sheets: add the Views / Last Opened headers if missing
  if (!sh.getRange(1, 7).getValue()) sh.getRange(1, 7, 1, 2).setValues([['Views', 'Last Opened']]);
  return sh;
}

function readLinks() {
  const sh = linksSheet();
  const values = sh.getDataRange().getValues();
  values.shift();
  return values
    .filter(r => r[0])
    .map(r => ({
      token: String(r[0]),
      name: String(r[1] || ''),
      codes: splitCodes(r[2]),
      expiry: fmtDate(r[3]),
      created: fmtDate(r[4]),
      active: isActive(r[5]),
      expired: isExpired(r[3]),
      views: Number(r[6]) || 0,
      lastOpened: fmtDateTime(r[7])
    }))
    .reverse(); // newest first
}

function createLink(body) {
  const codes = (body.codes || []).map(String).filter(Boolean);
  if (!codes.length) return { ok: false, error: 'Select at least one artwork' };
  const name = String(body.name || '').trim() || 'Private view';
  const expiry = String(body.expiry || '').trim(); // yyyy-mm-dd or empty

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = linksSheet();
    const token = makeToken();
    // Write dates as plain text so Sheets doesn't reformat them
    sh.appendRow([token, name, codes.join(', '), expiry ? "'" + expiry : '', "'" + today(), true, 0, '']);
    return { ok: true, token: token };
  } finally {
    lock.releaseLock();
  }
}

function setActive(token, active) {
  const sh = linksSheet();
  const values = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(token)) {
      sh.getRange(i + 1, 6).setValue(!!active);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Link not found' };
}

// Removes the link row from "Private Links". Its history stays in "Link Views".
function deleteLink(token) {
  if (!token) return { ok: false, error: 'Link not found' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = linksSheet();
    const values = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
    for (let i = values.length - 1; i >= 1; i--) {
      if (String(values[i][0]) === token) { sh.deleteRow(i + 1); return { ok: true }; }
    }
    return { ok: false, error: 'Link not found' };
  } finally {
    lock.releaseLock();
  }
}

function viewLink(token) {
  const link = readLinks().find(l => l.token === token);
  if (!link || !link.active) return { ok: false, error: 'not_found' };
  if (link.expired) return { ok: false, error: 'expired' };
  const byCode = {};
  readArtworks().forEach(a => { byCode[a.code.toUpperCase()] = a; });
  const artworks = link.codes.map(c => byCode[c.toUpperCase()]).filter(Boolean);
  return { ok: true, name: link.name, expiry: link.expiry, artworks: artworks };
}

/* ---------- Analytics ---------- */

function viewsSheet() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(VIEWS_TAB);
  if (!sh) { sh = ss.insertSheet(VIEWS_TAB); sh.appendRow(VIEW_HEADERS); sh.setFrozenRows(1); }
  return sh;
}

function logEvent(token, ev, p) {
  if (!token) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = linksSheet();
    const tokens = sh.getRange(1, 1, sh.getLastRow(), 2).getValues();
    let row = -1, name = '';
    for (let i = 1; i < tokens.length; i++) {
      if (String(tokens[i][0]) === token) { row = i + 1; name = tokens[i][1]; break; }
    }
    if (row < 0) return; // unknown link: ignore
    viewsSheet().appendRow([
      new Date(), token, name, ev, clean(p.code), Number(p.val) || '', clean(p.vid),
      clean(p.d), clean(p.b), clean(p.os), clean(p.sw), clean(p.lang), clean(p.ref)
    ]);
    if (ev === 'open') {
      const c = sh.getRange(row, 7);
      c.setValue((Number(c.getValue()) || 0) + 1);
      sh.getRange(row, 8).setValue(new Date());
    }
  } finally {
    lock.releaseLock();
  }
}

function readEvents(token) {
  const sh = SpreadsheetApp.getActive().getSheetByName(VIEWS_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, VIEW_HEADERS.length).getValues();
  return values
    .filter(r => String(r[1]) === token)
    .map(r => ({ t: fmtDateTime(r[0]), ev: String(r[3]), code: String(r[4]), val: Number(r[5]) || 0,
                 vid: String(r[6]), d: String(r[7]), b: String(r[8]), os: String(r[9]), ref: String(r[12]) }))
    .reverse()
    .slice(0, 500);
}

// Keep values short and stop them being read as formulas
function clean(v) {
  let s = String(v == null ? '' : v).slice(0, 80);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

/* ---------- Helpers ---------- */

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function makeToken() {
  const chars = 'abcdefghjkmnpqrstuvwxyz23456789';
  let t = '';
  for (let i = 0; i < 10; i++) t += chars[Math.floor(Math.random() * chars.length)];
  return t;
}

function splitCodes(v) { return String(v || '').split(/[,\s]+/).map(s => s.trim()).filter(Boolean); }

function isActive(v) { return !(v === false || /^(false|no|0)$/i.test(String(v).trim())); }

function today() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }

function fmtDate(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v).trim();
}

function fmtDateTime(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm');
  return String(v).trim();
}

// A link works until the end of its expiry day (India time)
function isExpired(v) {
  const d = fmtDate(v);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return false;
  return today() > d;
}

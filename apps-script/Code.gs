/**
 * Private screening backend.
 * Checks access codes, hands out the video only to valid codes,
 * hands out signed links to the video on the Mac mini,
 * and writes every login / play / pause / progress / end to the "Log" tab.
 *
 * Deploy: Deploy > New deployment > Web app
 *   Execute as: Me    Who has access: Anyone
 * Then paste the /exec URL into watch/index.html (const API).
 */

const SHEET_ID = '1b5T44pYssLmASrEgNfD-CqDRbxG-lL4xP1dAMATIXgE';
// Shared with the video server on the Mac mini (same value in its config). Keep private.
const VIDEO_SECRET = 'PASTE_SECRET_HERE';
const TOKEN_HOURS = 6;            // a login stays valid this long, then the code is asked again
const MAX_FAILS = 25;             // wrong codes allowed (from anyone) per 15 minutes
const FAIL_WINDOW_SEC = 15 * 60;  // before logins pause for 15 minutes

function doGet() {
  return json_(status_());
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse((e.postData && e.postData.contents) || '{}'); } catch (err) {}
  try {
    if (body.action === 'login') return json_(login_(body));
    if (body.action === 'event') return json_(event_(body));
    if (body.action === 'setServer') return json_(setServer_(body));
    return json_(status_());
  } catch (err) {
    return json_({ ok: false, error: 'server' });
  }
}

/* ---------- settings ---------- */

function settings_() {
  const v = ss_().getSheetByName('Settings').getRange('B2:B6').getValues().map(r => r[0]);
  const openCell = String(v[0]).trim().toUpperCase();
  const closeAt = v[1] instanceof Date ? v[1] : null;
  return {
    switchOn: v[0] === true || openCell === 'TRUE' || openCell === 'YES',
    closeAt: closeAt,
    wording: String(v[2] || 'the meeting where we discuss it'),
    server: String(v[3] || '').trim().replace(/\/+$/, '')
  };
}

function isOpen_(s) {
  return s.switchOn && (!s.closeAt || new Date() < s.closeAt);
}

function status_() {
  const s = settings_();
  return { ok: true, open: isOpen_(s), wording: s.wording };
}

/* ---------- login ---------- */

function login_(b) {
  const s = settings_();
  if (!isOpen_(s)) return { ok: false, closed: true, wording: s.wording };

  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= MAX_FAILS) return { ok: false, error: 'busy' };

  const code = String(b.code || '').replace(/\D/g, '');
  const email = String(b.email || '').trim().toLowerCase();
  const rows = ss_().getSheetByName('Viewers').getRange('A2:C').getValues();
  const hit = rows.find(r => r[2] !== '' &&
    String(r[1]).trim().toLowerCase() === email &&
    String(r[2]).replace(/\D/g, '').padStart(4, '0') === code);

  if (!hit || code.length !== 4 || !email) {
    cache.put('fails', String(fails + 1), FAIL_WINDOW_SEC);
    log_('', email.slice(0, 80), 'wrong email or code', 0, '', b.visit, b.ua);
    return { ok: false, error: 'code' };
  }

  const viewer = { name: String(hit[0]), email: String(hit[1]) };
  const token = Utilities.getUuid();
  cache.put('t_' + token, JSON.stringify(viewer), TOKEN_HOURS * 3600);
  log_(viewer.name, viewer.email, 'login', 0, '', b.visit, b.ua);

  return { ok: true, token: token, name: viewer.name.split(' ')[0], videoUrl: videoUrl_(s, viewer), wording: s.wording };
}

/* ---------- playback events ---------- */

const EVENTS = ['play', 'pause', 'progress', 'ended', 'closed', 'resumed'];

function event_(b) {
  const s = settings_();
  const raw = CacheService.getScriptCache().get('t_' + String(b.token || ''));
  if (!raw) return { ok: false, error: 'expired' };
  const viewer = JSON.parse(raw);
  const type = EVENTS.indexOf(b.type) >= 0 ? b.type : 'progress';
  const watched = Math.max(0, Math.min(Number(b.watched) || 0, 120)); // one report never claims more than 2 min
  const pos = Math.round(Number(b.pos) || 0);
  log_(viewer.name, viewer.email, type, Math.round(watched), pos, b.visit, b.ua);
  if (!isOpen_(s)) return { ok: false, closed: true, wording: s.wording };
  return { ok: true };
}

/* ---------- video links ---------- */

// A signed link to the Mac mini's video server, valid for TOKEN_HOURS.
function videoUrl_(s, viewer) {
  if (!s.server) return '';
  const payload = Utilities.base64EncodeWebSafe(JSON.stringify({
    e: viewer.email, x: Math.floor(Date.now() / 1000) + TOKEN_HOURS * 3600
  })).replace(/=+$/, '');
  return s.server + '/video?t=' + payload + '.' + hmac_(payload);
}

// The Mac mini reports its current tunnel address here each time it starts.
function setServer_(b) {
  const url = String(b.url || '');
  if (!/^https:\/\/[a-z0-9.-]+$/i.test(url) || hmac_(url) !== String(b.sig || '')) return { ok: false };
  ss_().getSheetByName('Settings').getRange('B5').setValue(url);
  return { ok: true };
}

function hmac_(text) {
  return Utilities.computeHmacSha256Signature(text, VIDEO_SECRET)
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

/* ---------- helpers ---------- */

function log_(name, email, event, watched, pos, visit, ua) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ss_().getSheetByName('Log').appendRow([
      new Date(), name, email, event, watched, pos,
      String(visit || '').slice(0, 12), String(ua || '').slice(0, 200)
    ]);
  } finally {
    lock.releaseLock();
  }
}

function ss_() { return SpreadsheetApp.openById(SHEET_ID); }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

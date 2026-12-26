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

// Each video has its own page, listed in the "Pages" tab, and its own tab with a
// summary and a log. The "Access" tab says who may watch which page, and between
// which dates, both included. The first day starts in the sheet's time zone and the
// last day ends in LAST_ZONE, so nobody loses part of a day. Codes are in "Viewers".
const LAST_ZONE = 'America/Los_Angeles';
const PAGE_ID = /^[a-z0-9]+(-[a-z0-9]+)*$/;

function doGet(e) {
  return json_(status_(String((e && e.parameter && e.parameter.page) || '')));
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse((e.postData && e.postData.contents) || '{}'); } catch (err) {}
  try {
    if (body.action === 'login') return json_(login_(body));
    if (body.action === 'event') return json_(event_(body));
    if (body.action === 'setServer') return json_(setServer_(body));
    if (body.action === 'admin') return json_(admin_(body));
    return json_(status_(String(body.page || '')));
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

// Settings for one page. An unknown page is closed.
function screen_(id) {
  const s = settings_();
  s.page = id;
  s.tab = 'Log';
  if (id) {
    const row = pageRow_(id);
    s.switchOn = !!row && row.open;
    s.closeAt = null;
    s.tab = row ? row.tab : 'Log';
  }
  return s;
}

function status_(id) {
  const s = screen_(id);
  return { ok: true, open: isOpen_(s), wording: s.wording };
}

/* ---------- login ---------- */

function login_(b) {
  const s = screen_(String(b.page || ''));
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
    log_(s.tab, '', email.slice(0, 80), 'wrong email or code', 0, '', b.visit, b.ua);
    return { ok: false, error: 'code' };
  }

  let pass = null;
  if (s.page) {
    pass = pass_(email, s.page);
    if (pass.state !== 'ok') {
      log_(s.tab, String(hit[0]), String(hit[1]), 'refused: ' + pass.state, 0, '', b.visit, b.ua);
      return { ok: false, error: pass.state, from: pass.from, until: pass.until };
    }
  }

  const viewer = { name: String(hit[0]), email: String(hit[1]), page: s.page };
  const token = Utilities.getUuid();
  cache.put('t_' + token, JSON.stringify(viewer), TOKEN_HOURS * 3600);
  log_(s.tab, viewer.name, viewer.email, 'login', 0, '', b.visit, b.ua);

  return { ok: true, token: token, name: viewer.name.split(' ')[0], videoUrl: videoUrl_(s, viewer, pass),
    from: pass && pass.from, until: pass && pass.until, wording: s.wording };
}

/* ---------- who may watch what, and when ---------- */

function day_(v) {
  const ss = ss_();
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  const t = String(v || '').trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(t) ? t : '';
}

function accessRows_() {
  const sh = ss_().getSheetByName('Access');
  if (!sh || sh.getLastRow() < 2) return [];
  const r = sh.getRange(2, 1, sh.getLastRow() - 1, 5), shown = r.getDisplayValues();
  return r.getValues().map((v, i) => ({ row: i + 2, page: shown[i][0].trim(), name: shown[i][1].trim(),
    email: shown[i][2].trim(), from: day_(v[3]), until: day_(v[4]) }));
}

// ok, early, ended, or none. A missing or unreadable date never lets anyone in.
function pass_(email, page) {
  const mine = accessRows_().filter(a => a.page === page && a.email.toLowerCase() === String(email).toLowerCase());
  if (!mine.length) return { state: 'none' };
  const now = new Date(), today = day_(now), latest = Utilities.formatDate(now, LAST_ZONE, 'yyyy-MM-dd');
  const score = a => !a.from || !a.until ? 'none' : today < a.from ? 'early' : latest > a.until ? 'ended' : 'ok';
  const best = ['ok', 'early', 'ended', 'none'].map(st => mine.find(a => score(a) === st)).find(Boolean);
  return { state: score(best), from: best.from, until: best.until };
}

/* ---------- playback events ---------- */

const EVENTS = ['play', 'pause', 'progress', 'ended', 'closed', 'resumed'];

function event_(b) {
  const raw = CacheService.getScriptCache().get('t_' + String(b.token || ''));
  if (!raw) return { ok: false, error: 'expired' };
  const viewer = JSON.parse(raw);
  const s = screen_(viewer.page || '');
  const type = EVENTS.indexOf(b.type) >= 0 ? b.type : 'progress';
  const watched = Math.max(0, Math.min(Number(b.watched) || 0, 120)); // one report never claims more than 2 min
  const pos = Math.round(Number(b.pos) || 0);
  log_(s.tab, viewer.name, viewer.email, type, Math.round(watched), pos, b.visit, b.ua);
  if (!isOpen_(s)) return { ok: false, closed: true, wording: s.wording };
  if (s.page) {
    const pass = pass_(viewer.email, s.page);
    if (pass.state !== 'ok') return { ok: false, error: pass.state, from: pass.from, until: pass.until };
  }
  return { ok: true };
}

/* ---------- video links ---------- */

// A signed link to the Mac mini's video server, valid for TOKEN_HOURS.
function videoUrl_(s, viewer, pass) {
  if (!s.server) return '';
  let ends = Math.floor(Date.now() / 1000) + TOKEN_HOURS * 3600;
  if (pass) {   // the link itself also stops at the end of the last day
    const last = Utilities.parseDate(pass.until + ' 23:59:59', LAST_ZONE, 'yyyy-MM-dd HH:mm:ss');
    ends = Math.min(ends, Math.floor(last.getTime() / 1000));
  }
  const payload = Utilities.base64EncodeWebSafe(JSON.stringify({
    e: viewer.email, p: s.page, x: ends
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

/* ---------- pages (signed requests from the Mac mini only) ---------- */

function admin_(b) {
  const text = String(b.body || '');
  if (hmac_(text) !== String(b.sig || '')) return { ok: false, error: 'bad signature' };
  const r = JSON.parse(text);
  if (Math.abs(Date.now() / 1000 - r.ts) > 600) return { ok: false, error: 'request too old' };
  if (r.do === 'add') addPage_(r);
  if (r.do === 'close') closePage_(r.page);
  if (r.do === 'allow') allow_(r);
  return { ok: true, gate: 1, pages: pages_(), access: accessRows_(), today: day_(new Date()),
    mainOpen: isOpen_(screen_('')) };
}

function pagesSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName('Pages');
  if (!sh) {
    sh = ss.insertSheet('Pages', ss.getNumSheets());
    sh.getRange('A:B').setNumberFormat('@');
    sh.getRange('A1:E1').setValues([['Page', 'Video', 'Open', 'Length (minutes)', 'Tab']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function pages_() {
  const sh = ss_().getSheetByName('Pages');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 5).getDisplayValues().map((r, i) => ({
    row: i + 2, page: String(r[0]), title: String(r[1]),
    open: String(r[2]).toUpperCase() === 'TRUE', tab: String(r[4])
  }));
}

function pageRow_(id) { return pages_().find(p => p.page === id); }

function closePage_(id) {
  if (!id) { ss_().getSheetByName('Settings').getRange('B2').setValue(false); return; }
  const row = pageRow_(id);
  if (!row) throw new Error('no such page');
  pagesSheet_().getRange(row.row, 3).setValue(false);
}

function addPage_(r) {
  if (!PAGE_ID.test(r.page)) throw new Error('bad page');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const old = pageRow_(r.page);
    if (old) { pagesSheet_().getRange(old.row, 3).setValue(true); return; }
    const ss = ss_();
    const tab = String(r.tab || r.title || r.page).replace(/[\[\]*?:\/\\']/g, ' ').replace(/\s+/g, ' ').slice(0, 90).trim();
    if (ss.getSheetByName(tab)) throw new Error('tab exists: ' + tab);
    const sh = ss.insertSheet(tab, ss.getNumSheets());
    sh.getRange(1, 1, 1, 10).setValues([['Name', 'Email', 'Logins', 'First login', 'Last activity', 'Seconds watched',
      'Minutes watched', '% of video watched', 'Furthest point (min)', 'Watched to the end']]).setFontWeight('bold');
    sh.getRange(4, 1, 1, 8).setValues([['Time', 'Name', 'Email', 'Event', 'Seconds watched',
      'Video position (s)', 'Visit ID', 'Browser']]).setFontWeight('bold');
    const p = pagesSheet_(), n = p.getLastRow() + 1;
    p.getRange(n, 1, 1, 2).setNumberFormat('@').setValues([[r.page, String(r.title)]]);
    p.getRange(n, 3, 1, 2).setValues([[true, Math.round(r.seconds / 6) / 10]]);
    p.getRange(n, 5).setNumberFormat('@').setValue(tab);
  } finally {
    lock.releaseLock();
  }
}

// Give people access to a page between two dates, or change their dates.
function allow_(r) {
  const page = pageRow_(r.page);
  if (!page) throw new Error('no such page');
  if (!day_(r.from) || !day_(r.until) || r.from > r.until) throw new Error('bad dates');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = ss_(), viewers = ss.getSheetByName('Viewers');
    let sh = ss.getSheetByName('Access');
    if (!sh) {
      sh = ss.insertSheet('Access', 0);
      sh.getRange('A1:E1').setValues([['Page', 'Name', 'Email', 'From', 'Until']]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
    r.people.forEach(q => {
      const email = String(q.email).trim().toLowerCase();
      if (!/^[^\s@=]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('bad email');
      const known = viewers.getRange('A2:C' + Math.max(2, viewers.getLastRow())).getDisplayValues();
      const v = known.find(x => x[1].trim().toLowerCase() === email);
      const name = v ? v[0] : String(q.name || email.split('@')[0]);
      if (!v) {
        let code;
        do { code = String(1000 + parseInt(Utilities.getUuid().slice(0, 6), 16) % 9000); } while (known.some(x => x[2] === code));
        viewers.getRange(viewers.getLastRow() + 1, 1, 1, 3).setNumberFormat('@').setValues([[name, email, code]]);
      }
      const old = accessRows_().find(a => a.page === r.page && a.email.toLowerCase() === email);
      const n = old ? old.row : sh.getLastRow() + 1;
      sh.getRange(n, 1, 1, 5).setNumberFormat('@').setValues([[r.page, name, email, r.from, r.until]]);
      summaryRow_(ss.getSheetByName(page.tab), name, email, r.seconds);
    });
  } finally {
    lock.releaseLock();
  }
}

// One line per person at the top of the video's tab, above the log.
function summaryRow_(sh, name, email, seconds) {
  const top = sh.getRange(1, 1, sh.getLastRow(), 2).getDisplayValues();
  const head = top.findIndex(r => r[0] === 'Time') + 1;
  const people = top.slice(1, head - 1).filter(r => r[1]);
  if (!head || people.some(r => r[1].toLowerCase() === email)) return;
  const n = people.length + 2, a = head + 2;           // everything below moves down one row
  sh.insertRowBefore(n);
  const col = c => '$' + c + '$' + a + ':$' + c;
  const me = col('C') + ',$B' + n;
  sh.getRange(n, 1, 1, 10).setFontWeight('normal').setValues([[name, email,
    '=COUNTIFS(' + me + ',' + col('D') + ',"login")',
    '=IF(C' + n + '=0,"",MINIFS(' + col('A') + ',' + me + ',' + col('D') + ',"login"))',
    '=IF(C' + n + '=0,"",MAXIFS(' + col('A') + ',' + me + '))',
    '=SUMIFS(' + col('E') + ',' + me + ')',
    '=ROUND(F' + n + '/60,1)',
    '=F' + n + '/' + Math.max(1, Math.round(seconds)),
    '=ROUND(MAXIFS(' + col('F') + ',' + me + ')/60,1)',
    '=IF(COUNTIFS(' + me + ',' + col('D') + ',"ended")>0,"Yes","No")']]);
  sh.getRange(n, 4, 1, 2).setNumberFormat('yyyy-mm-dd hh:mm');
  sh.getRange(n, 8).setNumberFormat('0.0%');
}

/* ---------- helpers ---------- */

function log_(tab, name, email, event, watched, pos, visit, ua) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ss_().getSheetByName(tab).appendRow([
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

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

// Pages made for one video each are listed in the "Pages" tab; each has its own
// tab with a summary and a log. Requests without a page use Settings and Log.
const PAGE_ID = /^\d{4}-\d{2}-\d{2}(-\d+)?$/;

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

  const viewer = { name: String(hit[0]), email: String(hit[1]), page: s.page };
  const token = Utilities.getUuid();
  cache.put('t_' + token, JSON.stringify(viewer), TOKEN_HOURS * 3600);
  log_(s.tab, viewer.name, viewer.email, 'login', 0, '', b.visit, b.ua);

  return { ok: true, token: token, name: viewer.name.split(' ')[0], videoUrl: videoUrl_(s, viewer), wording: s.wording };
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
  return { ok: true };
}

/* ---------- video links ---------- */

// A signed link to the Mac mini's video server, valid for TOKEN_HOURS.
function videoUrl_(s, viewer) {
  if (!s.server) return '';
  const payload = Utilities.base64EncodeWebSafe(JSON.stringify({
    e: viewer.email, p: s.page, x: Math.floor(Date.now() / 1000) + TOKEN_HOURS * 3600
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
  return { ok: true, pages: pages_(), mainOpen: isOpen_(screen_('')) };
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
  return sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().map((r, i) => ({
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
    const tab = (r.page + ' ' + String(r.title).replace(/[\[\]*?:\/\\']/g, ' ').replace(/\s+/g, ' ')).slice(0, 90).trim();
    const people = ss.getSheetByName('Viewers').getRange('A2:B').getDisplayValues().filter(v => v[1]);
    const sh = ss.getSheetByName(tab) || ss.insertSheet(tab, ss.getNumSheets());
    const head = people.length + 4, a = head + 1;      // the log starts below the summary
    const col = c => '$' + c + '$' + a + ':$' + c;
    sh.getRange(1, 1, 1, 10).setValues([['Name', 'Email', 'Logins', 'First login', 'Last activity', 'Seconds watched',
      'Minutes watched', '% of video watched', 'Furthest point (min)', 'Watched to the end']]).setFontWeight('bold');
    people.forEach((v, i) => {
      const n = i + 2, me = col('C') + ',$B' + n;
      sh.getRange(n, 1, 1, 10).setValues([[v[0], v[1],
        '=COUNTIFS(' + me + ',' + col('D') + ',"login")',
        '=IF(C' + n + '=0,"",MINIFS(' + col('A') + ',' + me + ',' + col('D') + ',"login"))',
        '=IF(C' + n + '=0,"",MAXIFS(' + col('A') + ',' + me + '))',
        '=SUMIFS(' + col('E') + ',' + me + ')',
        '=ROUND(F' + n + '/60,1)',
        '=F' + n + '/' + Math.max(1, Math.round(r.seconds)),
        '=ROUND(MAXIFS(' + col('F') + ',' + me + ')/60,1)',
        '=IF(COUNTIFS(' + me + ',' + col('D') + ',"ended")>0,"Yes","No")']]);
    });
    if (people.length) {
      sh.getRange(2, 4, people.length, 2).setNumberFormat('yyyy-mm-dd hh:mm');
      sh.getRange(2, 8, people.length, 1).setNumberFormat('0.0%');
    }
    sh.getRange(head, 1, 1, 8).setValues([['Time', 'Name', 'Email', 'Event', 'Seconds watched',
      'Video position (s)', 'Visit ID', 'Browser']]).setFontWeight('bold');
    pagesSheet_().appendRow([r.page, String(r.title), true, Math.round(r.seconds / 6) / 10, tab]);
  } finally {
    lock.releaseLock();
  }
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

/**
 * Hampton | Front Street — scheduling backend (Google Apps Script).
 *
 * Lives in a Google Sheet (Extensions → Apps Script). The Sheet stores the
 * member list and everyone's answers; this script validates e-mails, keeps the
 * availability for the next five months, sends tracked reminder e-mails, and
 * serves the private dashboard at /admin.
 *
 * Tabs (created on demand):
 *   Members   — column A: one member e-mail per row
 *   Config    — HOLD_EMAIL: the address that gets the "Hampton Commitment" hold
 *   Responses — one row per member. `later` = the February–June 2027 dates that work.
 *               `dates`, `ranked`, `startOk`, `slot` and the two event ids belong to the
 *               January poll and the one-on-one drinks booking. Both are closed on the
 *               page but preserved here: nothing in this file deletes them.
 *   Events    — what is booked: month, title, date, time, location, note
 *   Emails    — every reminder sent, with opens and clicks
 *   Log       — every time availability was saved, and by whom
 *   Users     — who may sign in to the dashboard (role admin or viewer); passwords
 *               are stored as salted hashes, set by each person with an e-mailed code
 *
 * Deploy → Manage deployments → new version. Execute as: Me. Access: Anyone.
 * This folder starts with "_" so GitHub Pages does not serve it.
 */

const TZ = 'America/Toronto';
const SITE = 'https://frontstreet.shed.vc/';
const EXEC = 'https://script.google.com/macros/s/AKfycbwV9V91FZ5FjLQWfGlN_g9e1rogSBnvHF1wanFIbTKwlrpcPMpDE8YalhkXk1w3D8Fa_g/exec';
const OWNER = 'luke@shed.vc'; // always an admin
const BLACKOUT = [12, 13, 14, 15, 27]; // January 2027 (weekends are blocked too)
const HOLD_TITLE = 'Hampton Commitment';

// The months being scheduled now.
const MONTHS = [['2027-02', 'February'], ['2027-03', 'March'], ['2027-04', 'April'], ['2027-05', 'May'], ['2027-06', 'June']];
// Dates in those months that are blocked (weekends are blocked too).
const LATER_BLACKOUT = ['2027-02-23', '2027-03-30'].concat(
  [10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23].map((d) => '2027-03-' + d));

// One-on-one drinks / coffee (closed on the page; kept so existing bookings stay intact).
const SLOTS = {
  'dec14-pm': { date: '2026-12-14', shift: 'pm', what: 'Cocktails at Sammarco',         venue: 'Sammarco, 4 Front St E, Toronto, ON' },
  'dec15-am': { date: '2026-12-15', shift: 'am', what: 'Breakfast at Ace Hotel',        venue: 'Ace Hotel Toronto, 51 Camden St, Toronto, ON M5V 1V2' },
  'dec15-pm': { date: '2026-12-15', shift: 'pm', what: 'Cocktails at Royal York',       venue: 'Fairmont Royal York, 100 Front St W, Toronto, ON M5J 1E3' },
  'dec17-pm': { date: '2026-12-17', shift: 'pm', what: 'Cocktails at Sammarco',         venue: 'Sammarco, 4 Front St E, Toronto, ON' },
  'dec29-am': { date: '2026-12-29', shift: 'am', what: 'Breakfast at Royal York',       venue: 'Fairmont Royal York, 100 Front St W, Toronto, ON M5J 1E3' },
  'dec29-pm': { date: '2026-12-29', shift: 'pm', what: 'Cocktails at Canoe',            venue: 'Canoe, TD Bank Tower (54th floor), 66 Wellington St W, Toronto, ON M5K 1H6' },
  'dec30-am': { date: '2026-12-30', shift: 'am', what: 'Breakfast at Royal York',       venue: 'Fairmont Royal York, 100 Front St W, Toronto, ON M5J 1E3' },
  'dec30-pm': { date: '2026-12-30', shift: 'pm', what: 'Cocktails at Richmond Station', venue: 'Richmond Station, 1 Richmond St W, Toronto, ON M5H 3W4' },
};
const HOURS = { am: ['08:00', '09:30'], pm: ['17:30', '19:00'] };

const COLS = ['email', 'first', 'dates', 'ooo', 'slot', 'inviteEventId', 'holdEventId', 'updated', 'ranked', 'startOk', 'host', 'hostWhere', 'later', 'created'];
const EVENT_COLS = ['month', 'title', 'date', 'time', 'location', 'note'];
const EMAIL_COLS = ['id', 'to', 'kind', 'subject', 'sent', 'firstOpen', 'opens', 'firstClick', 'clicks'];
const LOG_COLS = ['ts', 'email', 'by', 'months'];
const USER_COLS = ['email', 'role', 'salt', 'hash', 'created', 'lastLogin'];
const SEED_EVENTS = [
  ['2026-12', 'Holiday dinner', '2026-12-22', '6:00pm', 'Buca Yorkville, 53 Scollard St, Toronto', 'Booked at Buca'],
  ['2027-01', 'January core group meeting', '2027-01-21', '10:15am – 1:15pm', 'Floor 5, 10 Dundas St E, Toronto', 'Hosted by Ronen'],
];

function tab_(name, header, seed) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, header.length).setValues([header]);
    sh.setFrozenRows(1);
    if (seed && seed.length) {
      sh.getRange(2, 1, seed.length, header.length).setNumberFormat('@').setValues(seed);
    }
  }
  return sh;
}

function setup() {
  tab_('Members', ['email']);
  const cfg = tab_('Config', ['key', 'value']);
  if (cfg.getLastRow() < 2) cfg.appendRow(['HOLD_EMAIL', '']);
  tab_('Responses', COLS);
  tab_('Events', EVENT_COLS, SEED_EVENTS);
  tab_('Emails', EMAIL_COLS);
  tab_('Log', LOG_COLS);
  tab_('Users', USER_COLS);
  CalendarApp.getDefaultCalendar(); // triggers the calendar permission prompt
  MailApp.getRemainingDailyQuota(); // ...and the send-mail one
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.o) { logHit_(String(p.o), 'open'); return ContentService.createTextOutput(''); } // tracking pixel
  return json({ ok: true, state: publicState(readResponses()) });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: 'bad_input' }); }
  const action = String(body.action || '');
  if (action === 'state') return json({ ok: true, state: publicState(readResponses()) });
  if (action === 'click') { logHit_(String(body.id || ''), 'click'); return json({ ok: true }); }

  // Dashboard sign-in
  if (action === 'code') return json(requestCode_(body));
  if (action === 'setpw') return json(setPassword_(body));
  if (action === 'login') return json(login_(body));

  // Dashboard (needs a session)
  if (DASH[action]) {
    const user = session_(body.token);
    if (!user) return json({ ok: false, error: 'auth' });
    if (DASH[action].admin && user.role !== 'admin') return json({ ok: false, error: 'forbidden' });
    return json(DASH[action].run(body, user));
  }

  // Member form
  const email = String(body.email || '').trim().toLowerCase();
  const first = clean(body.first, 40);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || !first) return json({ ok: false, error: 'bad_input' });
  if (!isMember(email)) return json({ ok: false, error: 'not_member' });

  if (action === 'verify') {
    const rows = readResponses();
    const mine = rows.filter((r) => r.email === email)[0];
    return json({
      ok: true, state: publicState(rows),
      me: mine ? { dates: split_(mine.dates), pref: mine.pref, startOk: mine.startOk, host: mine.host, hostWhere: mine.hostWhere,
        later: split_(mine.later), ooo: mine.ooo, slot: mine.slot } : null,
    });
  }
  if (action === 'submit') return json(submit(email, first, body, 'self'));
  return json({ ok: false, error: 'unknown' });
}

/* ---------- saving availability ---------- */

function validLater_(list) {
  const keys = MONTHS.map((m) => m[0]);
  return (Array.isArray(list) ? list : [])
    .map(String)
    .filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d) && keys.indexOf(d.slice(0, 7)) !== -1 && LATER_BLACKOUT.indexOf(d) === -1)
    .filter((d) => { const x = new Date(d + 'T12:00:00Z'); return !isNaN(x) && x.toISOString().slice(0, 10) === d && x.getUTCDay() !== 0 && x.getUTCDay() !== 6; })
    .filter((d, i, a) => a.indexOf(d) === i)
    .sort();
}

/**
 * Saves one member's answers. Only the fields present in `body` change; everything else on
 * the row (January dates, the one-on-one booking and its calendar events) is kept as it is.
 * `by` is 'self' or the admin's e-mail.
 */
function submit(email, first, body, by) {
  const has = (k) => Object.prototype.hasOwnProperty.call(body, k);
  if (has('slot') && body.slot !== 'none' && !SLOTS[String(body.slot)]) return { ok: false, error: 'bad_input' };

  const lock = LockService.getScriptLock();
  lock.waitLock(25000); // one save at a time
  try {
    const sh = tab_('Responses', COLS);
    if (String(sh.getRange(1, COLS.length).getValue()) !== 'created') sh.getRange(1, 1, 1, COLS.length).setValues([COLS]);
    const rows = readResponses();
    const prev = rows.filter((r) => r.email === email)[0];

    const slot = has('slot') ? String(body.slot) : (prev ? prev.slot : 'none');
    if (has('slot') && slot !== 'none' && rows.some((r) => r.slot === slot && r.email !== email)) {
      return { ok: false, error: 'slot_taken', state: publicState(rows) };
    }
    const dates = has('dates') ? (Array.isArray(body.dates) ? body.dates : [])
      .map(String)
      .filter((d) => /^2027-01-(0[1-9]|[12]\d|3[01])$/.test(d) && BLACKOUT.indexOf(Number(d.slice(8))) === -1)
      .filter((d) => { const w = new Date(d + 'T12:00:00Z').getUTCDay(); return w !== 0 && w !== 6; })
      .filter((d, i, a) => a.indexOf(d) === i) // kept in the order sent: the member's ranking, best first
      : (prev ? split_(prev.dates) : []);
    const later = has('later') ? validLater_(body.later) : (prev ? split_(prev.later) : []);
    const ooo = has('ooo') ? clean(body.ooo, 600) : (prev ? prev.ooo : '');
    const pref = has('pref') ? body.pref === true : (prev ? prev.pref : false);
    const startOk = has('startOk') ? body.startOk === true : (prev ? prev.startOk : false);
    const host = has('host') ? body.host === true : (prev ? prev.host : false);
    const hostWhere = has('host') ? (host ? clean(body.hostWhere, 200) : '') : (prev ? prev.hostWhere : '');

    let inviteId = prev ? prev.inviteEventId : '';
    let holdId = prev ? prev.holdEventId : '';
    if (has('slot') && (!prev || prev.slot !== slot)) {
      // Release any earlier booking, then create the new events.
      [inviteId, holdId].forEach(cancelEvent);
      inviteId = ''; holdId = '';
      if (slot !== 'none') {
        const ids = createEvents(slot, email, first);
        inviteId = ids.invite; holdId = ids.hold;
      }
    }

    const now = new Date();
    const created = prev && (prev.created || prev.updated) ? new Date(prev.created || prev.updated) : now;
    const record = [email, first, dates.join(','), ooo, slot, inviteId, holdId, now, pref ? 'yes' : 'no',
      startOk ? 'yes' : 'no', host ? 'yes' : 'no', hostWhere, later.join(','), created];
    const row = prev ? prev.row : sh.getLastRow() + 1;
    sh.getRange(row, 3).setNumberFormat('@');  // keep a lone date as text, not a Sheets date
    sh.getRange(row, 13).setNumberFormat('@');
    sh.getRange(row, 1, 1, COLS.length).setValues([record]);
    tab_('Log', LOG_COLS).appendRow([now, email, by, MONTHS.filter((m) => later.some((d) => d.indexOf(m[0]) === 0)).map((m) => m[0]).join(' ')]);
    SpreadsheetApp.flush();

    const all = readResponses();
    try { notifyIfEveryoneIn(all); } catch (err) { console.error(err); } // never fail a save over the summary mail
    return { ok: true, state: publicState(all), me: { dates: dates, pref: pref, startOk: startOk, host: host, hostWhere: hostWhere, later: later, ooo: ooo, slot: slot } };
  } finally {
    lock.releaseLock();
  }
}

function createEvents(slotId, email, first) {
  const s = SLOTS[slotId];
  const start = Utilities.parseDate(s.date + ' ' + HOURS[s.shift][0], TZ, 'yyyy-MM-dd HH:mm');
  const end = Utilities.parseDate(s.date + ' ' + HOURS[s.shift][1], TZ, 'yyyy-MM-dd HH:mm');
  const cal = CalendarApp.getDefaultCalendar();

  const invite = cal.createEvent('Hampton | Front Street — ' + s.what + ' with Luke', start, end, {
    location: s.venue,
    description: 'Hi ' + first + ' — looking forward to it. This one is on me.\n\nIf something comes up, write me at luke@shed.vc.',
    guests: email,
    sendInvites: true,
  });

  const holdEmail = config('HOLD_EMAIL');
  let hold = null;
  if (holdEmail) {
    hold = cal.createEvent(HOLD_TITLE, start, end, {
      location: s.venue,
      description: s.what + ' with ' + first + ' (' + email + ').',
      guests: holdEmail,
      sendInvites: true,
    });
  }
  return { invite: invite.getId(), hold: hold ? hold.getId() : '' };
}

function cancelEvent(id) {
  if (!id) return;
  try { const ev = CalendarApp.getDefaultCalendar().getEventById(id); if (ev) ev.deleteEvent(); } catch (err) {}
}

/* ---------- where the group stands ---------- */

function memberEmails() {
  const sh = tab_('Members', ['email']);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 1).getValues().map((v) => String(v[0]).trim().toLowerCase()).filter(String);
}

function pretty_(d) { return Utilities.formatDate(new Date(d + 'T12:00:00Z'), 'UTC', 'EEE MMM d'); }

/** Per month: who has answered, and which dates work for the most of them. */
function stats_(rows, members) {
  const mine = rows.filter((r) => members.indexOf(r.email) !== -1);
  return MONTHS.map((m) => {
    const tally = {};
    let responded = 0;
    mine.forEach((r) => {
      const ds = split_(r.later).filter((d) => d.indexOf(m[0]) === 0);
      if (ds.length) responded++;
      ds.forEach((d) => { (tally[d] = tally[d] || []).push(r.first); });
    });
    const order = Object.keys(tally).sort((a, b) => tally[b].length - tally[a].length || (a < b ? -1 : 1));
    return {
      key: m[0], name: m[1], responded: responded, total: members.length,
      pct: members.length ? Math.round(100 * responded / members.length) : 0,
      allIn: order.filter((d) => tally[d].length === responded),
      top: order.slice(0, 8).map((d) => ({ date: d, n: tally[d].length, who: tally[d] })),
    };
  });
}

let BOOKED_ = null; // month keys that already have a booked event (read once per request)
function bookedMonths_() {
  if (!BOOKED_) BOOKED_ = readEvents_().map((e) => e.month);
  return BOOKED_;
}
/** The months a member still owes dates for. A month that is already booked is never owed. */
function missingMonths_(row) {
  const later = row ? split_(row.later) : [];
  const booked = bookedMonths_();
  return MONTHS.filter((m) => booked.indexOf(m[0]) === -1 && !later.some((d) => d.indexOf(m[0]) === 0));
}

/** E-mails the summary once every member has dates in all five months. Sent once per member list. */
function notifyIfEveryoneIn(rows) {
  const members = memberEmails();
  if (!members.length) return;
  const done = members.every((m) => { const r = rows.filter((x) => x.email === m)[0]; return r && !missingMonths_(r).length; });
  if (!done) return;
  const props = PropertiesService.getScriptProperties();
  const key = members.slice().sort().join(',');
  if (props.getProperty('ALL_IN_5_SENT') === key) return;
  MailApp.sendEmail(OWNER, 'Hampton | Front Street — everyone has answered for February to June', buildSummary(rows, members));
  props.setProperty('ALL_IN_5_SENT', key);
}

/** Run this by hand from the editor any time to get the current picture by e-mail. */
function emailSummaryNow() {
  MailApp.sendEmail(OWNER, 'Hampton | Front Street — responses so far', buildSummary(readResponses(), memberEmails()));
}

function buildSummary(allRows, members) {
  const rows = allRows.filter((r) => members.indexOf(r.email) !== -1);
  const out = [];
  stats_(rows, members).forEach((s) => {
    out.push(s.name.toUpperCase() + ' — ' + s.responded + ' of ' + s.total + ' have answered (' + s.pct + '%)');
    if (!s.top.length) out.push('  No dates selected yet.');
    s.top.forEach((t) => out.push('  ' + pretty_(t.date) + ' — ' + t.n + '/' + s.responded +
      (t.n === s.responded ? '  ** works for everyone who answered **' : '')));
    out.push('');
  });
  const hosts = rows.filter((r) => r.host);
  out.push('WILLING TO HOST');
  if (!hosts.length) out.push('  Nobody yet.');
  hosts.forEach((r) => out.push('  ' + r.first + (r.hostWhere ? ' — ' + r.hostWhere : ' (no location given)')));
  out.push('', 'EACH PERSON');
  members.forEach((m) => {
    const r = rows.filter((x) => x.email === m)[0];
    if (!r) { out.push('  ' + m + ' — no answer yet'); return; }
    out.push('  ' + r.first + ' <' + r.email + '>');
    MONTHS.forEach((mm) => out.push('    ' + mm[1] + ': ' +
      (split_(r.later).filter((d) => d.indexOf(mm[0]) === 0).map(pretty_).join(', ') || 'nothing yet')));
    out.push('    Hosting: ' + (r.host ? 'yes' + (r.hostWhere ? ' — ' + r.hostWhere : '') : 'no'));
    out.push('    OOO: ' + (r.ooo || '—'));
  });
  return out.join('\n');
}

/* ---------- reminder e-mails, with opens and clicks ---------- */

function esc_(s) { return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }

/** The reminder for one member: which months they still owe, and where the group stands. */
function reminder_(email, rows, stats) {
  const row = rows.filter((r) => r.email === email)[0];
  const missing = missingMonths_(row).map((m) => m[1]);
  const list = (a) => a.length < 2 ? a.join('') : a.slice(0, -1).join(', ') + ' and ' + a[a.length - 1];
  const lines = stats.filter((s) => bookedMonths_().indexOf(s.key) === -1).map((s) => {
    if (!s.responded) return s.name + ' — nobody has answered yet, so every open date is in play.';
    const head = s.name + ' — ' + s.responded + '/' + s.total + ' folks have responded so far';
    if (s.allIn.length) {
      return head + ' and the dates that work for ' + (s.responded === 1 ? 'them' : 'all ' + s.responded) + ' so far are: ' +
        s.allIn.slice(0, 8).map(pretty_).join(', ') + (s.allIn.length > 8 ? ' (and ' + (s.allIn.length - 8) + ' more)' : '') + '.';
    }
    return head + '. No single date works for all ' + s.responded + ' yet; the closest are: ' +
      s.top.slice(0, 3).map((t) => pretty_(t.date) + ' (' + t.n + ' of ' + s.responded + ')').join(', ') + '.';
  });
  const hi = 'Hi ' + (row && row.first ? row.first.split(' ')[0] : 'there') + ',';
  const ask = 'We’re getting the next five Front Street core group meetings on the calendar — February through June 2027 — and I still need your availability for ' + list(missing) + '.';
  const where = 'Here is where the group stands:';
  const please = 'Please try to prioritize availability on one or more of these dates.';
  const cta = 'Add your dates (it takes about two minutes):';
  return {
    subject: 'Hampton | Front Street — your availability for ' + list(missing),
    missing: missing,
    text: (link) => [hi, '', ask, '', where, ''].concat(lines.map((l) => '• ' + l), ['', please, '', cta, link, '', 'Thanks,', 'Luke']).join('\n'),
    html: (link, pixel) => '<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.55;color:#1c2a2b;max-width:600px">' +
      '<p>' + esc_(hi) + '</p><p>' + esc_(ask) + '</p><p>' + esc_(where) + '</p><ul style="padding-left:20px">' +
      lines.map((l) => '<li style="margin-bottom:8px">' + esc_(l) + '</li>').join('') + '</ul>' +
      '<p><b>' + esc_(please) + '</b></p>' +
      '<p><a href="' + link + '" style="display:inline-block;background:#032528;color:#f1f2ef;text-decoration:none;padding:12px 22px;border-radius:4px">Add my dates</a></p>' +
      '<p>Thanks,<br>Luke</p>' + (pixel ? '<img src="' + pixel + '" width="1" height="1" alt="" style="display:none">' : '') + '</div>',
  };
}

function sendReminders_(emails, by) {
  const members = memberEmails();
  const rows = readResponses();
  const stats = stats_(rows, members);
  const sh = tab_('Emails', EMAIL_COLS);
  const sent = [], skipped = [];
  (Array.isArray(emails) ? emails : []).map((e) => String(e).trim().toLowerCase()).filter((e, i, a) => a.indexOf(e) === i).forEach((email) => {
    const row = rows.filter((r) => r.email === email)[0];
    if (members.indexOf(email) === -1 || !missingMonths_(row).length) { skipped.push(email); return; }
    const r = reminder_(email, rows, stats);
    const id = Utilities.getUuid().replace(/-/g, '');
    const link = SITE + '?m=' + id;
    MailApp.sendEmail({ to: email, subject: r.subject, body: r.text(link), htmlBody: r.html(link, EXEC + '?o=' + id), replyTo: OWNER });
    const at = sh.getLastRow() + 1;
    sh.getRange(at, 1).setNumberFormat('@'); // an all-digit id must stay text
    sh.getRange(at, 1, 1, EMAIL_COLS.length).setValues([[id, email, 'reminder', r.subject, new Date(), '', 0, '', 0]]);
    sent.push(email);
  });
  return { sent: sent, skipped: skipped };
}

/**
 * Sends a message Luke drafted on the dashboard (asking people to make one date work).
 * {first} becomes each person's first name and {link} their tracked link to the form.
 */
function sendAsk_(body) {
  const members = memberEmails();
  const rows = readResponses();
  const subject = clean(String(body.subject || '').replace(/[\r\n]+/g, ' '), 150);
  const draft = String(body.body || '').trim().slice(0, 4000);
  const to = (Array.isArray(body.emails) ? body.emails : []).map((e) => String(e).trim().toLowerCase())
    .filter((e, i, a) => a.indexOf(e) === i && members.indexOf(e) !== -1);
  if (!subject || !draft || !to.length) return { ok: false, error: 'bad_input' };
  const sh = tab_('Emails', EMAIL_COLS);
  to.forEach((email) => {
    const row = rows.filter((r) => r.email === email)[0];
    const id = Utilities.getUuid().replace(/-/g, '');
    const link = SITE + '?m=' + id;
    const fill = (t, l) => t.replace(/\{first\}/g, row && row.first ? row.first.split(' ')[0] : 'there').replace(/\{link\}/g, l);
    const text = fill(draft.indexOf('{link}') === -1 ? draft + '\n\n{link}' : draft, link);
    const html = '<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.55;color:#1c2a2b;max-width:600px">' +
      fill(esc_(draft.indexOf('{link}') === -1 ? draft + '\n\n{link}' : draft), '<a href="' + link + '">' + SITE + '</a>').replace(/\n/g, '<br>') +
      '<img src="' + EXEC + '?o=' + id + '" width="1" height="1" alt="" style="display:none"></div>';
    MailApp.sendEmail({ to: email, subject: subject, body: text, htmlBody: html, replyTo: OWNER });
    const at = sh.getLastRow() + 1;
    sh.getRange(at, 1).setNumberFormat('@');
    sh.getRange(at, 1, 1, EMAIL_COLS.length).setValues([[id, email, 'ask', subject, new Date(), '', 0, '', 0]]);
  });
  return { ok: true, sent: to };
}

/** Records an open (tracking pixel) or a click (the page reports the ?m= id). */
function logHit_(id, kind) {
  if (!/^[a-f0-9]{32}$/.test(id)) return;
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const sh = tab_('Emails', EMAIL_COLS);
    const last = sh.getLastRow();
    if (last < 2) return;
    const ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) !== id) continue;
      const c = kind === 'open' ? 6 : 8; // firstOpen/opens or firstClick/clicks
      const cell = sh.getRange(i + 2, c, 1, 2);
      const v = cell.getValues()[0];
      cell.setValues([[v[0] || new Date(), (Number(v[1]) || 0) + 1]]);
      return;
    }
  } catch (err) { console.error(err); } finally { try { lock.releaseLock(); } catch (err) {} }
}

function readEmails_() {
  const sh = tab_('Emails', EMAIL_COLS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, EMAIL_COLS.length).getValues().map((v) => ({
    id: String(v[0]), to: String(v[1]).trim().toLowerCase(), kind: String(v[2]), subject: String(v[3]),
    sent: time_(v[4]), firstOpen: time_(v[5]), opens: Number(v[6]) || 0, firstClick: time_(v[7]), clicks: Number(v[8]) || 0,
  })).filter((r) => r.id);
}

function readLog_() {
  const sh = tab_('Log', LOG_COLS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, LOG_COLS.length).getValues()
    .map((v) => ({ ts: time_(v[0]), email: String(v[1]).trim().toLowerCase(), by: String(v[2]) })).filter((r) => r.ts);
}

/* ---------- events (what is booked) ---------- */

function readEvents_() {
  const sh = tab_('Events', EVENT_COLS, SEED_EVENTS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, EVENT_COLS.length).getValues().map((v, i) => ({
    row: i + 2, month: str_(v[0]).slice(0, 7), title: String(v[1]), date: str_(v[2]), time: String(v[3]), location: String(v[4]), note: String(v[5]),
  })).filter((r) => r.month && r.date).sort((a, b) => (a.date < b.date ? -1 : 1));
}

function bookEvent_(body) {
  const month = String(body.month || '');
  const date = String(body.date || '');
  if (!/^\d{4}-\d{2}$/.test(month)) return { ok: false, error: 'bad_input' };
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = tab_('Events', EVENT_COLS, SEED_EVENTS);
    const prev = readEvents_().filter((e) => e.month === month)[0];
    BOOKED_ = null;
    if (!date) { if (prev) sh.deleteRow(prev.row); return { ok: true }; } // un-book
    const x = new Date(date + 'T12:00:00Z');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || isNaN(x) || x.toISOString().slice(0, 10) !== date || date.slice(0, 7) !== month) return { ok: false, error: 'bad_input' };
    const record = [month, clean(body.title, 80) || 'Core group meeting', date, clean(body.time, 40), clean(body.location, 200), clean(body.note, 200)];
    const row = prev ? prev.row : sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, EVENT_COLS.length).setNumberFormat('@').setValues([record]);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/* ---------- dashboard ---------- */

const DASH = {
  dash:    { run: (b, u) => dashboard_(u) },
  logout:  { run: (b) => { PropertiesService.getScriptProperties().deleteProperty('sess_' + sha_(String(b.token))); return { ok: true }; } },
  preview: { admin: true, run: (b) => {
    const rows = readResponses(), members = memberEmails(), email = String(b.email || '').trim().toLowerCase();
    if (members.indexOf(email) === -1) return { ok: false, error: 'bad_input' };
    const r = reminder_(email, rows, stats_(rows, members));
    return { ok: true, subject: r.subject, text: r.text(SITE), missing: r.missing };
  } },
  remind:  { admin: true, run: (b, u) => Object.assign({ ok: true }, sendReminders_(b.emails, u.email), { dash: dashboard_(u).dash }) },
  ask:     { admin: true, run: (b, u) => { const r = sendAsk_(b); return r.ok ? { ok: true, sent: r.sent, dash: dashboard_(u).dash } : r; } },
  save:    { admin: true, run: (b, u) => {
    const email = String(b.email || '').trim().toLowerCase(), first = clean(b.first, 40);
    if (memberEmails().indexOf(email) === -1 || !first) return { ok: false, error: 'bad_input' };
    const r = submit(email, first, { later: b.later, ooo: b.ooo }, u.email);
    return r.ok ? { ok: true, dash: dashboard_(u).dash } : r;
  } },
  book:    { admin: true, run: (b, u) => { const r = bookEvent_(b); return r.ok ? { ok: true, dash: dashboard_(u).dash } : r; } },
  user:    { admin: true, run: (b, u) => { const r = setUser_(b); return r.ok ? { ok: true, dash: dashboard_(u).dash } : r; } },
};

function dashboard_(user) {
  const members = memberEmails();
  const rows = readResponses();
  const stats = stats_(rows, members);
  const events = readEvents_().map((e) => ({ month: e.month, title: e.title, date: e.date, time: e.time, location: e.location, note: e.note }));
  const answered = members.filter((m) => { const r = rows.filter((x) => x.email === m)[0]; return r && !missingMonths_(r).length; }).length;
  const overall = { complete: answered, total: members.length, pct: members.length ? Math.round(100 * answered / members.length) : 0 };

  if (user.role !== 'admin') { // read-only view: events and response rates, no names or addresses
    return { ok: true, dash: {
      role: user.role, email: user.email, overall: overall, events: events,
      months: stats.map((s) => ({ key: s.key, name: s.name, responded: s.responded, total: s.total, pct: s.pct,
        allIn: s.allIn, top: s.top.map((t) => ({ date: t.date, n: t.n })) })),
    } };
  }

  const emails = readEmails_().filter((e) => e.kind === 'reminder' || e.kind === 'ask');
  const log = readLog_();
  const HOUR = 3600000;
  const people = members.map((m) => {
    const r = rows.filter((x) => x.email === m)[0];
    const mails = emails.filter((e) => e.to === m);
    const mine = log.filter((l) => l.email === m && l.by === 'self');
    // How long after each reminder did they next save their answers?
    const lags = [];
    let unanswered = 0;
    mails.forEach((e) => {
      const next = mine.filter((l) => l.ts > e.sent)[0];
      if (next) lags.push((next.ts - e.sent) / HOUR); else unanswered++;
    });
    const missing = missingMonths_(r).map((x) => x[0]);
    const avg = lags.length ? lags.reduce((a, b) => a + b, 0) / lags.length : null;
    let tag;
    if (!missing.length) tag = !mails.length ? 'Fast — no reminder needed' : avg !== null && avg <= 24 ? 'Quick after a reminder' : 'Needed ' + mails.length + ' reminder' + (mails.length === 1 ? '' : 's');
    else tag = unanswered ? 'Needs follow-up' : !r ? 'Not started' : 'Partly done';
    return {
      email: m, first: r ? r.first : '', later: r ? split_(r.later) : [], ooo: r ? r.ooo : '', host: r ? r.host : false, hostWhere: r ? r.hostWhere : '',
      created: r ? r.created || r.updated : 0, updated: r ? r.updated : 0, missing: missing,
      reminders: mails.length, unanswered: unanswered, opened: mails.filter((e) => e.firstOpen || e.firstClick).length,
      lastReminder: mails.length ? mails[mails.length - 1].sent : 0, avgHours: avg === null ? null : Math.round(avg * 10) / 10, tag: tag,
    };
  });
  const opened = emails.filter((e) => e.firstOpen || e.firstClick).length;
  const clicked = emails.filter((e) => e.firstClick).length;
  return { ok: true, dash: {
    role: 'admin', email: user.email, overall: overall, events: events, months: stats, members: people, blackout: LATER_BLACKOUT,
    mail: { sent: emails.length, opened: opened, clicked: clicked,
      openPct: emails.length ? Math.round(100 * opened / emails.length) : 0, clickPct: emails.length ? Math.round(100 * clicked / emails.length) : 0,
      recent: emails.slice(-40).reverse().map((e) => ({ to: e.to, subject: e.subject, sent: e.sent, opened: e.firstOpen || e.firstClick || 0, opens: e.opens, clicked: e.firstClick || 0 })) },
    users: users_().map((x) => ({ email: x.email, role: x.role, hasPassword: !!x.hash, lastLogin: x.lastLogin })),
    quota: MailApp.getRemainingDailyQuota(),
  } };
}

/* ---------- dashboard sign-in ---------- */

function sha_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map((b) => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function hash_(password, salt) {
  let h = sha_(salt + ':' + password);
  for (let i = 0; i < 1500; i++) h = sha_(h + salt);
  return h;
}

function users_() {
  const sh = tab_('Users', USER_COLS);
  const last = sh.getLastRow();
  const list = last < 2 ? [] : sh.getRange(2, 1, last - 1, USER_COLS.length).getValues().map((v, i) => ({
    row: i + 2, email: String(v[0]).trim().toLowerCase(), role: String(v[1]).trim().toLowerCase() === 'admin' ? 'admin' : 'viewer',
    salt: String(v[2]), hash: String(v[3]), lastLogin: time_(v[5]),
  })).filter((u) => u.email);
  const own = list.filter((u) => u.email === OWNER)[0];
  if (own) own.role = 'admin'; else list.unshift({ row: 0, email: OWNER, role: 'admin', salt: '', hash: '', lastLogin: 0 });
  return list;
}

/** Admin: add a viewer or admin (they set their own password with an e-mailed code), or remove one. */
function setUser_(body) {
  const email = String(body.email || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || email === OWNER) return { ok: false, error: 'bad_input' };
  const sh = tab_('Users', USER_COLS);
  const prev = users_().filter((u) => u.email === email)[0];
  if (body.remove === true) { if (prev && prev.row) sh.deleteRow(prev.row); return { ok: true }; }
  const role = body.role === 'admin' ? 'admin' : 'viewer';
  if (prev && prev.row) sh.getRange(prev.row, 2).setValue(role);
  else sh.appendRow([email, role, '', '', new Date(), '']);
  return { ok: true };
}

/** E-mails a six-digit code to a known dashboard user, to set or reset their password. */
function requestCode_(body) {
  const email = String(body.email || '').trim().toLowerCase();
  const cache = CacheService.getScriptCache();
  const user = users_().filter((u) => u.email === email)[0];
  if (user && !cache.get('wait_' + email)) {
    const code = ('000000' + (parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 1000000)).slice(-6);
    cache.put('code_' + email, JSON.stringify({ h: sha_(email + ':' + code), tries: 0 }), 600);
    cache.put('wait_' + email, '1', 60);
    MailApp.sendEmail(email, 'Front Street dashboard — your code is ' + code,
      'Your code is ' + code + '. It works for 10 minutes.\n\nIf you did not ask for it, ignore this e-mail.');
  }
  return { ok: true }; // the same answer either way, so the form does not reveal who has access
}

function setPassword_(body) {
  const email = String(body.email || '').trim().toLowerCase();
  const password = String(body.password || '');
  const cache = CacheService.getScriptCache();
  const raw = cache.get('code_' + email);
  const user = users_().filter((u) => u.email === email)[0];
  if (!raw || !user) return { ok: false, error: 'bad_code' };
  const c = JSON.parse(raw);
  if (c.tries >= 5) { cache.remove('code_' + email); return { ok: false, error: 'bad_code' }; }
  if (c.h !== sha_(email + ':' + String(body.code || '').trim())) {
    c.tries++; cache.put('code_' + email, JSON.stringify(c), 600);
    return { ok: false, error: 'bad_code' };
  }
  if (password.length < 10) return { ok: false, error: 'weak_password' };
  cache.remove('code_' + email);
  const salt = Utilities.getUuid();
  const sh = tab_('Users', USER_COLS);
  const record = [email, user.role, salt, hash_(password, salt), new Date(), new Date()];
  sh.getRange(user.row || sh.getLastRow() + 1, 1, 1, USER_COLS.length).setValues([record]);
  return { ok: true, token: newSession_(email), role: user.role };
}

function login_(body) {
  const email = String(body.email || '').trim().toLowerCase();
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fail_' + email)) || 0;
  if (fails >= 5) return { ok: false, error: 'locked' };
  const user = users_().filter((u) => u.email === email)[0];
  if (!user || !user.hash || hash_(String(body.password || ''), user.salt) !== user.hash) {
    cache.put('fail_' + email, String(fails + 1), 900);
    return { ok: false, error: 'bad_login' };
  }
  cache.remove('fail_' + email);
  if (user.row) tab_('Users', USER_COLS).getRange(user.row, 6).setValue(new Date());
  return { ok: true, token: newSession_(email), role: user.role };
}

function newSession_(email) {
  const props = PropertiesService.getScriptProperties();
  const now = Date.now();
  const all = props.getProperties();
  Object.keys(all).forEach((k) => { // drop expired sessions
    if (k.indexOf('sess_') === 0) { try { if (JSON.parse(all[k]).exp < now) props.deleteProperty(k); } catch (err) { props.deleteProperty(k); } }
  });
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  props.setProperty('sess_' + sha_(token), JSON.stringify({ email: email, exp: now + 30 * 86400000 }));
  return token;
}

/** The signed-in user for a token, with the role they hold right now. */
function session_(token) {
  if (!/^[a-f0-9]{64}$/.test(String(token || ''))) return null;
  const raw = PropertiesService.getScriptProperties().getProperty('sess_' + sha_(String(token)));
  if (!raw) return null;
  let s;
  try { s = JSON.parse(raw); } catch (err) { return null; }
  if (!s || s.exp < Date.now()) return null;
  const user = users_().filter((u) => u.email === s.email)[0];
  return user ? { email: user.email, role: user.role } : null;
}

/* ---------- helpers ---------- */

function split_(s) { return s ? String(s).split(',').filter(String) : []; }
/** A cell as text; a cell Sheets turned into a date comes back as yyyy-MM-dd. */
function isDate_(v) { return Object.prototype.toString.call(v) === '[object Date]'; }
function str_(v) { return isDate_(v) ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v == null ? '' : v).trim(); }
function time_(v) { if (isDate_(v)) return v.getTime(); const t = v ? new Date(v).getTime() : 0; return isNaN(t) ? 0 : t; }

function readResponses() {
  const sh = tab_('Responses', COLS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, COLS.length).getValues().map((v, i) => ({
    row: i + 2,
    email: String(v[0]).trim().toLowerCase(),
    first: String(v[1]),
    dates: str_(v[2]),
    ooo: String(v[3]),
    slot: String(v[4]),
    inviteEventId: String(v[5]),
    holdEventId: String(v[6]),
    updated: time_(v[7]),
    pref: String(v[8]).trim().toLowerCase() === 'yes',
    startOk: String(v[9]).trim().toLowerCase() === 'yes',
    host: String(v[10]).trim().toLowerCase() === 'yes',
    hostWhere: String(v[11]),
    later: str_(v[12]),
    created: time_(v[13]),
  })).filter((r) => r.email);
}

/** Only what the whole group may see: what is booked, first names on booked slots, per-date tallies. */
function publicState(rows) {
  // `answered` = how many people have picked at least one date in each month, so the form can
  // show which dates work for everyone so far. Members only, like the dashboard numbers.
  const state = { slots: {}, counts: {}, events: [], answered: {} };
  const members = memberEmails();
  rows = rows.filter((r) => members.indexOf(r.email) !== -1);
  MONTHS.forEach((m) => { state.answered[m[0]] = rows.filter((r) => split_(r.later).some((d) => d.indexOf(m[0]) === 0)).length; });
  rows.forEach((r) => {
    if (SLOTS[r.slot]) state.slots[r.slot] = r.first;
    [r.dates, r.later].forEach((list) => {
      split_(list).forEach((d) => { state.counts[d] = (state.counts[d] || 0) + 1; });
    });
  });
  try {
    state.events = readEvents_().map((e) => ({ month: e.month, title: e.title, date: e.date, time: e.time, location: e.location, note: e.note }));
  } catch (err) { console.error(err); }
  return state;
}

function isMember(email) { return memberEmails().indexOf(email) !== -1; }

function config(key) {
  const sh = tab_('Config', ['key', 'value']);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) if (String(rows[i][0]).trim() === key) return String(rows[i][1]).trim();
  return '';
}

/** Trim, cap length, and stop a value being read by Sheets as a formula. */
function clean(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

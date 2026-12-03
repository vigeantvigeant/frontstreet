/**
 * Hampton | Front Street — scheduling backend (Google Apps Script).
 *
 * Lives in a Google Sheet (Extensions → Apps Script). The Sheet stores the
 * member list and everyone's answers; this script validates e-mails, books
 * slots atomically, and sends the calendar invites from the Google account
 * that deploys it.
 *
 * Setup:
 *   1. Create a Google Sheet, open Extensions → Apps Script, paste this file.
 *   2. Run `setup` once (authorise when prompted). It creates three tabs:
 *        Members   — column A: one member e-mail per row
 *        Config    — HOLD_EMAIL: the address that gets the "Hampton Commitment" hold
 *        Responses — filled in by the script. `ranked` = yes means the dates are in the
 *                    member's order of preference, best first; no means no preference.
 *                    `startOk` = confirmed a 10:30am start; `host`/`hostWhere` = hosting offer.
 *                    `later` = the February and March 2027 dates that work.
 *
 * When every address in Members has answered, the script e-mails a summary to the
 * account that deployed it (once; it re-sends if someone new is added and answers).
 *   3. Fill in Members and Config.
 *   4. Deploy → New deployment → Web app. Execute as: Me. Access: Anyone.
 *   5. Paste the web-app URL into API_URL in index.html.
 *
 * This folder starts with "_" so GitHub Pages does not serve it.
 */

const TZ = 'America/Toronto';
const BLACKOUT = [12, 13, 14, 15, 27]; // January 2027 (weekends are blocked too)
const HOLD_TITLE = 'Hampton Commitment';
// February / March 2027 dates that are blocked (weekends are blocked too).
const LATER_BLACKOUT = ['2027-02-23', '2027-03-30'].concat(
  [10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23].map((d) => '2027-03-' + d));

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

// Responses columns
const COLS = ['email', 'first', 'dates', 'ooo', 'slot', 'inviteEventId', 'holdEventId', 'updated', 'ranked', 'startOk', 'host', 'hostWhere', 'later'];

function setup() {
  const ss = SpreadsheetApp.getActive();
  const tab = (name, header) => {
    let sh = ss.getSheetByName(name);
    if (!sh) { sh = ss.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); }
    return sh;
  };
  tab('Members', ['email']);
  const cfg = tab('Config', ['key', 'value']);
  if (cfg.getLastRow() < 2) cfg.appendRow(['HOLD_EMAIL', '']);
  tab('Responses', COLS);
  CalendarApp.getDefaultCalendar(); // triggers the calendar permission prompt
  MailApp.getRemainingDailyQuota(); // ...and the send-mail one, for the all-in summary
}

function doGet() { return json({ ok: true, state: publicState(readResponses()) }); }

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: 'bad_input' }); }
  const action = body.action;
  if (action === 'state') return json({ ok: true, state: publicState(readResponses()) });

  const email = String(body.email || '').trim().toLowerCase();
  const first = clean(body.first, 40);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || !first) return json({ ok: false, error: 'bad_input' });
  if (!isMember(email)) return json({ ok: false, error: 'not_member' });

  if (action === 'verify') {
    const rows = readResponses();
    const mine = rows.filter((r) => r.email === email)[0];
    return json({
      ok: true, state: publicState(rows),
      me: mine ? { dates: mine.dates ? mine.dates.split(',') : [], pref: mine.pref, startOk: mine.startOk, host: mine.host, hostWhere: mine.hostWhere,
        later: mine.later ? mine.later.split(',') : [], ooo: mine.ooo, slot: mine.slot } : null,
    });
  }
  if (action === 'submit') return json(submit(email, first, body));
  return json({ ok: false, error: 'unknown' });
}

function submit(email, first, body) {
  const slot = String(body.slot || '');
  if (slot !== 'none' && !SLOTS[slot]) return { ok: false, error: 'bad_input' };
  const dates = (Array.isArray(body.dates) ? body.dates : [])
    .map(String)
    .filter((d) => /^2027-01-(0[1-9]|[12]\d|3[01])$/.test(d) && BLACKOUT.indexOf(Number(d.slice(8))) === -1)
    .filter((d) => { const w = new Date(d + 'T12:00:00Z').getUTCDay(); return w !== 0 && w !== 6; }) // no weekends
    .filter((d, i, a) => a.indexOf(d) === i); // kept in the order sent: the member's ranking, best first
  // February / March 2027: real dates only, weekdays only, no duplicates.
  const later = (Array.isArray(body.later) ? body.later : [])
    .map(String)
    .filter((d) => /^2027-0[23]-(0[1-9]|[12]\d|3[01])$/.test(d) && LATER_BLACKOUT.indexOf(d) === -1)
    .filter((d) => { const x = new Date(d + 'T12:00:00Z'); return x.toISOString().slice(0, 10) === d && x.getUTCDay() !== 0 && x.getUTCDay() !== 6; })
    .filter((d, i, a) => a.indexOf(d) === i)
    .sort();
  const ooo = clean(body.ooo, 600);
  const pref = body.pref === true;
  const startOk = body.startOk === true; // confirmed a 10:30am start works on the selected dates
  const host = body.host === true;
  const hostWhere = host ? clean(body.hostWhere, 200) : '';

  const lock = LockService.getScriptLock();
  lock.waitLock(25000); // one booking at a time, so two people can't take the same slot
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName('Responses');
    const rows = readResponses();
    if (slot !== 'none' && rows.some((r) => r.slot === slot && r.email !== email)) {
      return { ok: false, error: 'slot_taken', state: publicState(rows) };
    }
    const prev = rows.filter((r) => r.email === email)[0];
    let inviteId = prev ? prev.inviteEventId : '';
    let holdId = prev ? prev.holdEventId : '';

    if (!prev || prev.slot !== slot) {
      // Release any earlier booking, then create the new events.
      [inviteId, holdId].forEach(cancelEvent);
      inviteId = ''; holdId = '';
      if (slot !== 'none') {
        const ids = createEvents(slot, email, first);
        inviteId = ids.invite; holdId = ids.hold;
      }
    }

    const record = [email, first, dates.join(','), ooo, slot, inviteId, holdId, new Date(), pref ? 'yes' : 'no',
      startOk ? 'yes' : 'no', host ? 'yes' : 'no', hostWhere, later.join(',')];
    if (prev) sh.getRange(prev.row, 1, 1, COLS.length).setValues([record]);
    else sh.appendRow(record);
    SpreadsheetApp.flush();

    const all = readResponses();
    try { notifyIfEveryoneIn(all); } catch (err) { console.error(err); } // never fail a booking over the summary mail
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

/* ---------- "everyone's in" summary ---------- */

function memberEmails() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Members');
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 1).getValues().map((v) => String(v[0]).trim().toLowerCase()).filter(String);
}

/** E-mails the summary once every member has answered. Sent once per member list. */
function notifyIfEveryoneIn(rows) {
  const members = memberEmails();
  const answered = rows.map((r) => r.email);
  if (!members.length || members.some((m) => answered.indexOf(m) === -1)) return;
  const props = PropertiesService.getScriptProperties();
  const key = members.slice().sort().join(',');
  if (props.getProperty('ALL_IN_SENT') === key) return;
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Hampton | Front Street — everyone has answered', buildSummary(rows, members));
  props.setProperty('ALL_IN_SENT', key);
}

/** Run this by hand from the editor any time to get the current picture by e-mail. */
function emailSummaryNow() {
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Hampton | Front Street — responses so far', buildSummary(readResponses(), memberEmails()));
}

function buildSummary(allRows, members) {
  const rows = allRows.filter((r) => members.indexOf(r.email) !== -1);
  const waiting = members.filter((m) => !rows.some((r) => r.email === m));
  const pretty = (d) => Utilities.formatDate(new Date(d + 'T12:00:00Z'), 'UTC', 'EEE MMM d');

  // Per date: who can make it, and a preference score (1st choice of n = n points ... last = 1).
  const dates = {};
  rows.forEach((r) => {
    const list = r.dates ? r.dates.split(',') : [];
    list.forEach((d, i) => {
      if (!dates[d]) dates[d] = { who: [], score: 0 };
      dates[d].who.push(r.first);
      if (r.pref) dates[d].score += list.length - i;
    });
  });
  const order = Object.keys(dates).sort((a, b) =>
    dates[b].who.length - dates[a].who.length || dates[b].score - dates[a].score || (a < b ? -1 : 1));

  const out = [];
  out.push(rows.length + ' of ' + members.length + ' members have answered.');
  if (waiting.length) out.push('Still waiting on: ' + waiting.join(', '));
  out.push('', 'JANUARY DATES (most people first, then by ranked preference)');
  if (!order.length) out.push('  No dates selected yet.');
  order.forEach((d) => {
    const x = dates[d];
    const missing = rows.filter((r) => x.who.indexOf(r.first) === -1).map((r) => r.first);
    out.push('  ' + pretty(d) + ' — ' + x.who.length + '/' + rows.length +
      (x.who.length === rows.length && rows.length ? '  ** works for everyone **' : '  (not: ' + missing.join(', ') + ')'));
  });
  [['2027-02', 'FEBRUARY DATES'], ['2027-03', 'MARCH DATES']].forEach((mm) => {
    const tally = {};
    rows.forEach((r) => (r.later ? r.later.split(',') : []).filter((d) => d.indexOf(mm[0]) === 0)
      .forEach((d) => { (tally[d] = tally[d] || []).push(r.first); }));
    const ds = Object.keys(tally).sort((a, b) => tally[b].length - tally[a].length || (a < b ? -1 : 1));
    out.push('', mm[1] + ' (most people first)');
    if (!ds.length) out.push('  No dates selected yet.');
    ds.forEach((d) => {
      const missing = rows.filter((r) => tally[d].indexOf(r.first) === -1).map((r) => r.first);
      out.push('  ' + pretty(d) + ' — ' + tally[d].length + '/' + rows.length +
        (tally[d].length === rows.length ? '  ** works for everyone **' : '  (not: ' + missing.join(', ') + ')'));
    });
  });
  const hosts = rows.filter((r) => r.host);
  out.push('', 'WILLING TO HOST');
  if (!hosts.length) out.push('  Nobody yet.');
  hosts.forEach((r) => out.push('  ' + r.first + (r.hostWhere ? ' — ' + r.hostWhere : ' (no location given)')));
  out.push('', 'EACH PERSON');
  rows.forEach((r) => {
    const list = (r.dates ? r.dates.split(',') : []).map(pretty);
    out.push('  ' + r.first + ' <' + r.email + '>');
    out.push('    Dates' + (r.pref ? ' (ranked, best first)' : ' (no preference)') + ': ' + (list.join(', ') || 'none'));
    if (list.length) out.push('    10:30am start confirmed: ' + (r.startOk ? 'yes' : 'NO'));
    out.push('    Feb/Mar dates: ' + ((r.later ? r.later.split(',') : []).map(pretty).join(', ') || 'none yet'));
    out.push('    Hosting: ' + (r.host ? 'yes' + (r.hostWhere ? ' — ' + r.hostWhere : '') : 'no'));
    out.push('    OOO: ' + (r.ooo || '—'));
    out.push('    Drinks/coffee: ' + (SLOTS[r.slot] ? SLOTS[r.slot].what + ', ' + pretty(SLOTS[r.slot].date) : 'none of the times work'));
  });
  return out.join('\n');
}

/* ---------- helpers ---------- */

function readResponses() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Responses');
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, COLS.length).getValues().map((v, i) => ({
    row: i + 2,
    email: String(v[0]).trim().toLowerCase(),
    first: String(v[1]),
    dates: String(v[2]),
    ooo: String(v[3]),
    slot: String(v[4]),
    inviteEventId: String(v[5]),
    holdEventId: String(v[6]),
    pref: String(v[8]).trim().toLowerCase() === 'yes',
    startOk: String(v[9]).trim().toLowerCase() === 'yes',
    host: String(v[10]).trim().toLowerCase() === 'yes',
    hostWhere: String(v[11]),
    later: String(v[12] == null ? '' : v[12]),
  })).filter((r) => r.email);
}

/** Only what the whole group may see: first names on booked slots, and per-date tallies. */
function publicState(rows) {
  const state = { slots: {}, counts: {} };
  rows.forEach((r) => {
    if (SLOTS[r.slot]) state.slots[r.slot] = r.first;
    [r.dates, r.later].forEach((list) => {
      if (list) list.split(',').forEach((d) => { state.counts[d] = (state.counts[d] || 0) + 1; });
    });
  });
  return state;
}

function isMember(email) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Members');
  const last = sh.getLastRow();
  if (last < 2) return false;
  return sh.getRange(2, 1, last - 1, 1).getValues().some((v) => String(v[0]).trim().toLowerCase() === email);
}

function config(key) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Config');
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

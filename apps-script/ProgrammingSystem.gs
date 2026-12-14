/**
 * Kansas Eta SigEp - Programming System
 *
 * Bound to the "Member Data" spreadsheet in Drive:
 *   2. VP Programming / Programming System / Restricted - Member Data (VPP only)
 *
 * What it does
 *   1. Every hour, looks in "Attendance Exports" for Flare guest-list PDFs.
 *   2. Converts each PDF to text (Drive OCR), parses names + RSVP + check-in.
 *   3. Matches names to the Roster, writes one row per person to Attendance.
 *   4. Writes counts only (no names) to the Programming Ledger's Events tab.
 *   5. Rolls up feedback-form responses and per-member attendance.
 *
 * File IDs live in the Settings tab, not in this code, so the code can be
 * shared and versioned without exposing anything.
 *
 * Requires the Drive advanced service (Services > Drive API, identifier "Drive").
 */

const TABS = {
  ROSTER: 'Roster',
  ATT: 'Attendance',
  SUMMARY: 'Member Summary',
  LOG: 'Import Log',
  RAW: 'Raw Text',
  SETTINGS: 'Settings',
};
const LEDGER_TABS = { EVENTS: 'Events', FEEDBACK: 'Feedback Responses' };

// Ledger "Events" columns (1-based). Keep in sync with tools/build_sheets.py.
const EV = {
  ID: 1, DATE: 2, NAME: 3, SERIES: 4, PILLAR: 5, OWNER: 6, STATUS: 7,
  ACTIVE: 14, RSVP: 15, MEMBERS_IN: 16, GUESTS_IN: 17, NO_SHOWS: 19,
  FB_N: 22, FB_AVG: 23, FB_RETURN: 24, FB_LINK: 26,
};
const ATT_COLS = 11;
const EVENT_ID_RE = /^(\d{4})-(\d{2})-(\d{2})-([a-z0-9][a-z0-9-]*)/i;

// ---------------------------------------------------------------- menu

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Programming')
    .addItem('Import new attendance PDFs now', 'processInbox')
    .addItem('Re-import one event', 'reimportEvent')
    .addItem('Refresh feedback and member summary', 'refreshAll')
    .addSeparator()
    .addItem('Assign missing Member IDs', 'assignMemberIds')
    .addItem('Create feedback form (one time)', 'setupFeedbackForm')
    .addItem('Fill feedback links in Ledger', 'fillFeedbackLinks')
    .addItem('Install hourly automation (one time)', 'installTriggers')
    .addToUi();
}

function installTriggers() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'processInbox')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('processInbox').timeBased().everyHours(1).create();
  toast_('Hourly import installed.');
}

// ---------------------------------------------------------------- import

function processInbox() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    const s = settings_();
    const inbox = DriveApp.getFolderById(s.INBOX_FOLDER_ID);
    const processed = DriveApp.getFolderById(s.PROCESSED_FOLDER_ID);
    const props = PropertiesService.getScriptProperties();
    const files = inbox.getFilesByType(MimeType.PDF);
    let imported = 0;
    while (files.hasNext()) {
      const f = files.next();
      try {
        importFile_(f, s);
        f.moveTo(processed);
        imported++;
      } catch (e) {
        // Log each failing file version once, not every hour.
        const key = 'err_' + f.getId() + '_' + f.getLastUpdated().getTime();
        if (!props.getProperty(key)) {
          log_([new Date(), f.getName(), f.getId(), '', '', '', '', 'ERROR', String((e && e.message) || e)]);
          props.setProperty(key, '1');
        }
      }
    }
    refreshAll();
    if (imported) toast_('Imported ' + imported + ' file(s).');
  } finally {
    lock.releaseLock();
  }
}

function reimportEvent() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('Re-import an event', 'Event ID (for example 2027-01-21-thursday-volleyball):', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const id = res.getResponseText().trim().toLowerCase();
  const s = settings_();
  const it = DriveApp.getFolderById(s.PROCESSED_FOLDER_ID).getFilesByType(MimeType.PDF);
  let latest = null;
  while (it.hasNext()) {
    const f = it.next();
    if (f.getName().toLowerCase().indexOf(id) === 0 && (!latest || f.getLastUpdated() > latest.getLastUpdated())) latest = f;
  }
  if (!latest) { ui.alert('No processed PDF starts with ' + id); return; }
  importFile_(latest, s);
  refreshAll();
  ui.alert('Re-imported ' + latest.getName());
}

function importFile_(file, s) {
  const m = file.getName().match(EVENT_ID_RE);
  if (!m) throw new Error('Rename the file so it starts with the Event ID, for example 2027-01-21-thursday-volleyball.pdf');
  const eventId = m[0].toLowerCase().replace(/-+$/, '');
  const eventDate = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));

  const text = pdfToText_(file);
  writeRaw_(file, eventId, text);
  const guests = parseGuestList_(text, s);
  if (!guests.length) throw new Error('No names found. Check the Raw Text tab; the parser may need updating for this export format.');

  const roster = rosterIndex_(s);
  const ledger = SpreadsheetApp.openById(s.LEDGER_SPREADSHEET_ID);
  const events = ledger.getSheetByName(LEDGER_TABS.EVENTS);
  const eventName = ledgerEventName_(events, eventId) || titleFromSlug_(m[4]);
  const now = new Date();

  const rows = guests.map(g => {
    const mem = roster.lookup(g.last, g.first);
    return [eventId, eventDate, eventName, mem ? mem.id : '', g.display, g.rsvp,
      g.checkedIn ? 'Yes' : 'No', g.time, mem ? 'Member' : 'Guest / unmatched', file.getName(), now];
  });
  replaceEventRows_(eventId, rows);

  const members = rows.filter(r => r[8] === 'Member');
  const stats = {
    active: roster.activeCount,
    rsvpYes: members.filter(r => r[5] === 'Yes').length,
    membersIn: members.filter(r => r[6] === 'Yes').length,
    guestsIn: rows.filter(r => r[8] !== 'Member' && r[6] === 'Yes').length,
    noShows: members.filter(r => r[5] === 'Yes' && r[6] === 'No').length,
  };
  upsertLedgerEvent_(events, eventId, eventDate, eventName, stats);
  log_([now, file.getName(), file.getId(), eventId, rows.length, members.length, rows.length - members.length, 'OK', '']);

  if (s.AUTO_EMAIL_FEEDBACK === true) emailFeedback_(s, eventId, eventDate, eventName, members, roster);
}

/** Converts a PDF to plain text by letting Drive make a temporary Google Doc. */
function pdfToText_(file) {
  const tmp = Drive.Files.create(
    { name: 'tmp-ocr-' + file.getName(), mimeType: MimeType.GOOGLE_DOCS },
    file.getBlob(),
    { ocrLanguage: 'en', fields: 'id' }
  );
  try {
    return DocumentApp.openById(tmp.id).getBody().getText();
  } finally {
    DriveApp.getFileById(tmp.id).setTrashed(true);
  }
}

// ---------------------------------------------------------------- parser
// Flare's exact layout is confirmed from a sample export before this is
// considered final. Everything format-specific is driven by Settings.

function parseGuestList_(text, s) {
  s = s || {};
  const inKw = list_(s.CHECKED_IN_KEYWORDS || 'checked in,attended,present');
  const yesKw = list_(s.RSVP_YES_KEYWORDS || 'going,yes,attending');
  const maybeKw = list_(s.RSVP_MAYBE_KEYWORDS || 'maybe');
  const noKw = list_(s.RSVP_NO_KEYWORDS || "not going,can't go,cant go,declined");
  const timeMeansIn = s.TIME_MEANS_CHECKED_IN !== false;
  const checkInOnly = /check[- ]?ins? only/i.test(text) || String(s.EXPORT_TYPE || '').toLowerCase() === 'check-ins only';
  const stop = ['checked', 'checkedin', 'going', 'maybe', 'not', 'yes', 'no', "can't", 'cant', 'attending',
    'attended', 'present', 'guest', 'rsvp', 'declined', 'check'];
  const NAME_PART = /^[A-Za-zÀ-ÿ'’.\-]+$/;
  const TIME = /\b(\d{1,2}:\d{2}\s?(?:am|pm)?)/i;
  const NOISE = /\b(page \d|total|exported|generated|guest list|check-?ins? only)\b/i;

  const lines = String(text).split(/\r?\n|\t/).map(l => l.replace(/\s+/g, ' ').trim()).filter(Boolean);
  const out = [];
  const seen = {};
  let cur = null;

  lines.forEach(line => {
    const c = line.indexOf(',');
    const head = c > 0 ? line.slice(0, c).trim() : '';
    const headWords = head.split(' ');
    if (head && headWords.length <= 3 && headWords.every(w => NAME_PART.test(w)) && !NOISE.test(line)) {
      const words = line.slice(c + 1).trim().split(' ');
      const first = [];
      for (const w of words) {
        if (first.length < 3 && NAME_PART.test(w) && stop.indexOf(w.toLowerCase()) === -1) first.push(w);
        else break;
      }
      if (first.length) {
        const display = head + ', ' + first.join(' ');
        const status = words.slice(first.length).join(' ');
        const key = display.toLowerCase();
        if (seen[key]) { cur = seen[key]; cur.status += ' ' + status; return; }
        cur = { last: head, first: first.join(' '), display: display, status: status };
        seen[key] = cur;
        out.push(cur);
        return;
      }
    }
    // Status text sometimes lands on the next line(s). Ignore page footers.
    if (cur && line.length <= 40 && !NOISE.test(line)) cur.status += ' ' + line;
  });

  return out.map(g => {
    const st = g.status.toLowerCase();
    const tm = g.status.match(TIME);
    const time = tm ? tm[1] : '';
    let rsvp = '';
    if (noKw.some(k => hasWord_(st, k))) rsvp = 'No';
    else if (maybeKw.some(k => hasWord_(st, k))) rsvp = 'Maybe';
    else if (yesKw.some(k => hasWord_(st, k))) rsvp = 'Yes';
    const saysIn = inKw.some(k => hasWord_(st, k) && !hasWord_(st, 'not ' + k));
    const checkedIn = checkInOnly || saysIn || (timeMeansIn && !!time);
    return { last: g.last, first: g.first, display: g.display, rsvp: rsvp, checkedIn: checkedIn, time: time };
  });
}

function hasWord_(haystack, word) {
  const esc = word.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return new RegExp('(^|[^a-z])' + esc + '($|[^a-z])').test(haystack);
}

// ---------------------------------------------------------------- roster

function norm_(v) {
  return String(v || '').normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toLowerCase().replace(/[^a-z ]/g, '').replace(/\s+/g, ' ').trim();
}

function rosterIndex_(s) {
  const vals = sheet_(TABS.ROSTER).getDataRange().getValues();
  vals.shift();
  return buildRosterIndex_(vals, list_(s.ACTIVE_STATUSES || 'Active,New Member'));
}

/** Roster columns: ID, Last, First, Preferred, Flare Name, Status, ..., Email (I), ..., Date Joined (K) */
function buildRosterIndex_(rows, activeStatuses) {
  const map = {};
  const byId = {};
  let activeCount = 0;
  rows.forEach(r => {
    const id = String(r[0] || '').trim();
    if (!id) return;
    const status = String(r[5] || '').trim();
    const rec = { id: id, last: r[1], first: r[2], preferred: r[3], status: status, email: r[8], joined: r[10] };
    byId[id] = rec;
    if (activeStatuses.indexOf(status.toLowerCase()) > -1) activeCount++;
    const add = (l, f) => { const k = norm_(l) + '|' + norm_(f); if (norm_(l) && norm_(f) && !map[k]) map[k] = rec; };
    add(r[1], r[2]);
    if (r[3]) add(r[1], r[3]);
    if (r[4]) {
      const p = String(r[4]).split(',');
      if (p.length > 1) add(p[0], p.slice(1).join(','));
    }
  });
  return {
    activeCount: activeCount,
    byId: byId,
    lookup: (last, first) =>
      map[norm_(last) + '|' + norm_(first)] || map[norm_(last) + '|' + norm_(String(first).split(' ')[0])] || null,
  };
}

function assignMemberIds() {
  const sh = sheet_(TABS.ROSTER);
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const vals = sh.getRange(2, 1, n, 3).getValues();
  let max = 0;
  vals.forEach(r => { const m = String(r[0]).match(/^KE-(\d+)$/); if (m) max = Math.max(max, Number(m[1])); });
  let changed = 0;
  vals.forEach(r => {
    if (!r[0] && (r[1] || r[2])) { max++; r[0] = 'KE-' + String(max).padStart(3, '0'); changed++; }
  });
  sh.getRange(2, 1, n, 1).setValues(vals.map(r => [r[0]]));
  toast_('Assigned ' + changed + ' Member ID(s).');
}

// ---------------------------------------------------------------- ledger

function findRow_(sh, eventId) {
  const ids = sh.getRange(2, EV.ID, sh.getMaxRows() - 1, 1).getValues();
  let firstBlank = -1;
  for (let i = 0; i < ids.length; i++) {
    const v = String(ids[i][0]).trim().toLowerCase();
    if (v === eventId) return { row: i + 2, exists: true };
    if (!v && firstBlank < 0) firstBlank = i + 2;
  }
  return { row: firstBlank > 0 ? firstBlank : sh.getMaxRows() + 1, exists: false };
}

function ledgerEventName_(sh, eventId) {
  const f = findRow_(sh, eventId);
  return f.exists ? String(sh.getRange(f.row, EV.NAME).getValue() || '') : '';
}

function upsertLedgerEvent_(sh, eventId, eventDate, eventName, st) {
  const f = findRow_(sh, eventId);
  if (!f.exists) {
    sh.getRange(f.row, EV.ID, 1, 3).setValues([[eventId, eventDate, eventName]]);
  }
  const status = String(sh.getRange(f.row, EV.STATUS).getValue() || '');
  if (['', 'Idea', 'Brief drafted', 'Approved', 'Scheduled'].indexOf(status) > -1) {
    sh.getRange(f.row, EV.STATUS).setValue('Done');
  }
  sh.getRange(f.row, EV.ACTIVE, 1, 4).setValues([[st.active, st.rsvpYes, st.membersIn, st.guestsIn]]);
  sh.getRange(f.row, EV.NO_SHOWS).setValue(st.noShows);
}

// ---------------------------------------------------------------- feedback

function setupFeedbackForm() {
  const s = settings_();
  if (s.FEEDBACK_FORM_ID) { toast_('Feedback form already exists.'); return; }
  const ledger = SpreadsheetApp.openById(s.LEDGER_SPREADSHEET_ID);

  const form = FormApp.create('SigEp Kansas Eta - Event Feedback');
  form.setDescription('60 seconds, anonymous. The VP of Programming reads every response and reports back what changed because of it.');
  form.setCollectEmail(false);
  form.addTextItem().setTitle('Event code').setHelpText('Filled in automatically from your link. Leave it as is.').setRequired(true);
  form.addScaleItem().setTitle('How would you rate this event?').setBounds(1, 5).setLabels('Not worth my time', 'Loved it').setRequired(true);
  form.addMultipleChoiceItem().setTitle('Would you come to this again?').setChoiceValues(['Yes', 'Maybe', 'No']).setRequired(true);
  form.addParagraphTextItem().setTitle('One thing we should keep');
  form.addParagraphTextItem().setTitle('One thing we should change');
  form.setConfirmationMessage('Thanks. Feedback is reviewed every month and the chapter hears what changed because of it.');
  try { if (form.setPublished) form.setPublished(true); } catch (e) { /* older forms are published by default */ }
  form.setAcceptingResponses(true);

  form.setDestination(FormApp.DestinationType.SPREADSHEET, ledger.getId());
  SpreadsheetApp.flush();
  Utilities.sleep(3000);
  const responseTabs = SpreadsheetApp.openById(ledger.getId()).getSheets().filter(x => /^Form Responses/.test(x.getName()));
  if (responseTabs.length) responseTabs[responseTabs.length - 1].setName(LEDGER_TABS.FEEDBACK);

  const folder = DriveApp.getFileById(ledger.getId()).getParents().next();
  DriveApp.getFileById(form.getId()).moveTo(folder);
  setSetting_('FEEDBACK_FORM_ID', form.getId());
  fillFeedbackLinks();
  toast_('Feedback form created and linked to the Ledger.');
}

function fillFeedbackLinks() {
  const s = settings_();
  if (!s.FEEDBACK_FORM_ID) throw new Error('Run "Create feedback form (one time)" first.');
  const form = FormApp.openById(s.FEEDBACK_FORM_ID);
  const item = form.getItems(FormApp.ItemType.TEXT)[0].asTextItem();
  const sh = SpreadsheetApp.openById(s.LEDGER_SPREADSHEET_ID).getSheetByName(LEDGER_TABS.EVENTS);
  const n = sh.getMaxRows() - 1;
  const ids = sh.getRange(2, EV.ID, n, 1).getValues();
  const links = sh.getRange(2, EV.FB_LINK, n, 1).getValues();
  let changed = false;
  ids.forEach((r, i) => {
    const id = String(r[0]).trim().toLowerCase();
    if (id && !links[i][0]) {
      links[i][0] = form.createResponse().withItemResponse(item.createResponse(id)).toPrefilledUrl();
      changed = true;
    }
  });
  if (changed) sh.getRange(2, EV.FB_LINK, n, 1).setValues(links);
}

function refreshFeedback_(s) {
  const ledger = SpreadsheetApp.openById(s.LEDGER_SPREADSHEET_ID);
  const fb = ledger.getSheetByName(LEDGER_TABS.FEEDBACK);
  if (!fb || fb.getLastRow() < 2) return;
  const vals = fb.getDataRange().getValues();
  const head = vals.shift().map(h => String(h).toLowerCase());
  const iId = head.findIndex(h => h.indexOf('event code') > -1);
  const iRate = head.findIndex(h => h.indexOf('rate') > -1);
  const iBack = head.findIndex(h => h.indexOf('come to this again') > -1);
  if (iId < 0 || iRate < 0) return;
  const agg = {};
  vals.forEach(r => {
    const id = String(r[iId]).trim().toLowerCase();
    if (!id) return;
    const a = agg[id] || (agg[id] = { n: 0, sum: 0, yes: 0 });
    a.n++;
    a.sum += Number(r[iRate]) || 0;
    if (iBack > -1 && String(r[iBack]) === 'Yes') a.yes++;
  });
  const ev = ledger.getSheetByName(LEDGER_TABS.EVENTS);
  const n = ev.getMaxRows() - 1;
  const ids = ev.getRange(2, EV.ID, n, 1).getValues();
  const out = ev.getRange(2, EV.FB_N, n, 3).getValues();
  ids.forEach((r, i) => {
    const a = agg[String(r[0]).trim().toLowerCase()];
    if (a) out[i] = [a.n, Math.round((a.sum / a.n) * 100) / 100, iBack > -1 ? a.yes / a.n : ''];
  });
  ev.getRange(2, EV.FB_N, n, 3).setValues(out);
}

/** Off by default. Turn on with AUTO_EMAIL_FEEDBACK = TRUE in Settings. */
function emailFeedback_(s, eventId, eventDate, eventName, memberRows, roster) {
  const props = PropertiesService.getScriptProperties();
  const key = 'emailed_' + eventId;
  if (props.getProperty(key)) return;
  const ageDays = (new Date() - eventDate) / 86400000;
  if (ageDays > 3) return; // never email about old events (backfills, re-imports)
  if (!s.FEEDBACK_FORM_ID) return;
  const form = FormApp.openById(s.FEEDBACK_FORM_ID);
  const item = form.getItems(FormApp.ItemType.TEXT)[0].asTextItem();
  const link = form.createResponse().withItemResponse(item.createResponse(eventId)).toPrefilledUrl();
  const emails = memberRows.filter(r => r[6] === 'Yes')
    .map(r => roster.byId[r[3]] && roster.byId[r[3]].email).filter(Boolean);
  if (!emails.length) return;
  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    bcc: emails.join(','),
    subject: '60 seconds on ' + eventName + '?',
    body: 'Thanks for coming to ' + eventName + '. Three quick questions, anonymous, under a minute:\n\n' + link +
      '\n\nEvery response is read, and the chapter hears what changes because of it.\n\n- VP of Programming',
  });
  props.setProperty(key, new Date().toISOString());
}

// ---------------------------------------------------------------- member summary

function refreshMemberSummary_(s) {
  const roster = sheet_(TABS.ROSTER).getDataRange().getValues();
  roster.shift();
  const att = sheet_(TABS.ATT).getDataRange().getValues();
  att.shift();
  const rows = summarize_(roster, att, list_(s.ACTIVE_STATUSES || 'Active,New Member'), Number(s.REACH_OUT_AFTER_MISSED) || 4);
  const sh = sheet_(TABS.SUMMARY);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 10).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, 10).setValues(rows);
}

/** Pure function so it can be tested outside Apps Script. */
function summarize_(roster, att, activeStatuses, missLimit) {
  const events = {};
  att.forEach(r => { if (r[0]) events[String(r[0])] = r[1] instanceof Date ? r[1] : new Date(r[1]); });
  const evList = Object.keys(events).map(id => ({ id: id, date: events[id] })).sort((a, b) => b.date - a.date);
  const byMember = {};
  att.forEach(r => {
    const mid = String(r[3] || '');
    if (!mid) return;
    const m = byMember[mid] || (byMember[mid] = { in: {}, rsvp: 0, noshow: 0 });
    if (r[6] === 'Yes') m.in[String(r[0])] = true;
    if (r[5] === 'Yes') m.rsvp++;
    if (r[5] === 'Yes' && r[6] !== 'Yes') m.noshow++;
  });
  return roster.filter(r => r[0]).map(r => {
    const id = String(r[0]);
    const joined = r[10] instanceof Date ? r[10] : (r[10] ? new Date(r[10]) : new Date(2000, 0, 1));
    const eligible = evList.filter(e => e.date >= joined);
    const m = byMember[id] || { in: {}, rsvp: 0, noshow: 0 };
    const attended = eligible.filter(e => m.in[e.id]).length;
    const last = eligible.find(e => m.in[e.id]);
    const recent = eligible.slice(0, missLimit);
    const active = activeStatuses.indexOf(String(r[5] || '').toLowerCase()) > -1;
    const flag = active && recent.length >= missLimit && !recent.some(e => m.in[e.id])
      ? 'Missed last ' + missLimit + ' tracked events' : '';
    return [id, [r[3] || r[2], r[1]].join(' ').trim(), r[5], eligible.length, attended,
      eligible.length ? attended / eligible.length : '', m.rsvp, m.noshow, last ? last.date : '', flag];
  });
}

function refreshAll() {
  const s = settings_();
  refreshFeedback_(s);
  refreshMemberSummary_(s);
  if (s.FEEDBACK_FORM_ID) fillFeedbackLinks();
}

// ---------------------------------------------------------------- helpers

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Missing tab: ' + name);
  return sh;
}

function settings_() {
  const sh = sheet_(TABS.SETTINGS);
  const vals = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 2).getValues();
  const s = {};
  vals.forEach(r => { if (r[0]) s[String(r[0]).trim()] = r[1]; });
  return s;
}

function setSetting_(key, value) {
  const sh = sheet_(TABS.SETTINGS);
  const keys = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  const i = keys.findIndex(r => String(r[0]).trim() === key);
  if (i > -1) sh.getRange(i + 2, 2).setValue(value);
  else sh.appendRow([key, value, '']);
}

function list_(v) {
  return String(v || '').split(',').map(x => x.trim().toLowerCase()).filter(Boolean);
}

function titleFromSlug_(slug) {
  return String(slug).split('-').filter(Boolean).map(w => w.charAt(0).toUpperCase() + w.slice(1)).join(' ');
}

function replaceEventRows_(eventId, rows) {
  const sh = sheet_(TABS.ATT);
  const last = sh.getLastRow();
  let keep = [];
  if (last > 1) {
    keep = sh.getRange(2, 1, last - 1, ATT_COLS).getValues().filter(r => String(r[0]).toLowerCase() !== eventId);
    sh.getRange(2, 1, last - 1, ATT_COLS).clearContent();
  }
  const all = keep.concat(rows);
  if (all.length) sh.getRange(2, 1, all.length, ATT_COLS).setValues(all);
}

function writeRaw_(file, eventId, text) {
  sheet_(TABS.RAW).appendRow([new Date(), file.getName(), eventId, String(text).slice(0, 45000)]);
}

function log_(row) {
  sheet_(TABS.LOG).appendRow(row);
}

function toast_(msg) {
  try { SpreadsheetApp.getActive().toast(msg, 'Programming'); } catch (e) { /* running from a trigger */ }
}

// Allow local tests under Node.
if (typeof module !== 'undefined') {
  module.exports = { parseGuestList_, buildRosterIndex_, summarize_, titleFromSlug_, norm_, EVENT_ID_RE };
}

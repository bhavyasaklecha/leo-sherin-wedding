// Leo & Sherin RSVP: paste into Extensions > Apps Script inside the RSVP spreadsheet.
const SHEET = 'Family RSVP Responses';
const HEAD = ['Submission timestamp', "Family representative's name", 'Number of adults', 'Number of children',
  'Total number of attendees', 'Events attending', 'Names of all attendees', 'Optional message'];

function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
// Stops guest text from being read as a spreadsheet formula
function safe(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }
function text(v, max) { return String(v || '').trim().slice(0, max); }
function whole(v) { const n = Number(v); return v !== '' && v != null && n === Math.floor(n) && n >= 0 && n <= 20 ? n : null; }

// Run once from the editor to create the sheet and grant permission
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (sh.getLastRow() === 0) { sh.appendRow(HEAD); sh.setFrozenRows(1); }
  return sh;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const p = (e && e.parameter) || {};
    const name = text(p.name, 100), id = text(p.id, 60), note = text(p.note, 1000);
    const adults = whole(p.adults), children = whole(p.children);
    if (!name || !id) return reply({ ok: false, error: "Family representative's name is required." });
    if (adults === null || children === null) return reply({ ok: false, error: 'Please enter the number of adults and children.' });
    const total = adults + children, events = [];
    let names = [];
    if (total > 0) {
      if (p.matrimony === 'yes') events.push('Holy Matrimony');
      if (p.reception === 'yes') events.push('Wedding Reception');
      if (!events.length) return reply({ ok: false, error: 'Please choose at least one event.' });
      names = text(p.names, 2500).split('\n').map(function (n) { return n.trim(); }).filter(String);
      if (names.length !== total) return reply({ ok: false, error: 'The number of names must match the number attending.' });
    }
    lock.waitLock(20000);
    const seen = PropertiesService.getScriptProperties();
    if (seen.getProperty(id)) return reply({ ok: true, duplicate: true });
    setup().appendRow([new Date(), safe(name), adults, children, total,
      events.join(', ') || 'Not attending', safe(names.join('\n')), safe(note)]);
    SpreadsheetApp.flush();
    seen.setProperty(id, '1');
    return reply({ ok: true });
  } catch (err) {
    console.error(err);
    return reply({ ok: false, error: 'The response could not be saved. Please try again.' });
  } finally {
    lock.releaseLock();
  }
}

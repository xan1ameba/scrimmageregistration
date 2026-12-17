/** Batys FIRST Scrimmage: team registration web app that writes to this spreadsheet. */

const SHEET_NAME = 'Registrations';
const HEADERS = ['Submitted', 'Team', 'Mentor', 'Mentor phone', 'Members', 'Member names'];
const MAX_PEOPLE = 15;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Batys FIRST Scrimmage registration')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#0C1D45').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, HEADERS.length, 180);
    sh.setColumnWidth(6, 420);
  }
  return sh;
}

// Keep text like "=..." or "+7..." from being read as a formula
function safe_(v) {
  const s = String(v == null ? '' : v).trim().slice(0, 120);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function submitRegistration(data) {
  if (!data) throw new Error('Empty submission.');
  const team = String(data.team || '').trim();
  const mentor = String(data.mentor || '').trim();
  const phone = String(data.phone || '').trim();
  const count = parseInt(data.count, 10);
  const names = Array.isArray(data.names) ? data.names.map(n => String(n || '').trim()) : [];

  if (!team || !mentor || !phone) throw new Error('Please fill in every field.');
  if (!(count >= 1 && count <= MAX_PEOPLE)) throw new Error('Invalid number of members.');
  if (names.length !== count || names.some(n => !n)) throw new Error('Enter every member name.');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = getSheet_();
    const last = sh.getLastRow();
    if (last > 1) {
      const teams = sh.getRange(2, 2, last - 1, 1).getValues().flat()
        .map(t => String(t).replace(/^'/, '').trim().toLowerCase());
      if (teams.includes(team.toLowerCase())) {
        throw new Error('Team "' + team + '" is already registered. Contact the organizers to make changes.');
      }
    }
    sh.appendRow([new Date(), safe_(team), safe_(mentor), "'" + phone.slice(0, 20), count, names.map(safe_).join(', ')]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

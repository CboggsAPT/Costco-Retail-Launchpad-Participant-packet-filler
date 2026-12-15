/**
 * AT&T Retail Launchpad packet — attendance log
 *
 * Receives sign-ins and "still here" pings from the HTML packet and keeps
 * ONE ROW PER PERSON PER DAY in a tab called "Attendance".
 *
 * SETUP (about 5 minutes)
 *  1. Make a new Google Sheet (name it whatever you like).
 *  2. Extensions > Apps Script. Delete what's there, paste this whole file, Save.
 *  3. Deploy > New deployment > gear icon > Web app.
 *       Execute as: Me
 *       Who has access: Anyone
 *     Deploy, approve the permissions, copy the Web app URL (ends in /exec).
 *  4. In index.html, paste that URL between the quotes on the line
 *       const SIGNIN_URL='';
 *     and push to GitHub.
 *
 * If you edit this script later: Deploy > Manage deployments > edit (pencil) >
 * Version: New version > Deploy. That keeps the same /exec URL.
 *
 * COLUMNS
 *  Opened at       when they signed in (or first opened the packet that day)
 *  How             "Signed in" or "Came back" (already signed in on that device earlier)
 *  Device          e.g. iPhone · iOS 18.2 · Safari
 *  Device ID       random tag saved on that phone/browser — same ID = same device
 *  Last seen       last time the page was open on screen (updates about once a minute)
 *  Minutes on page time the packet was actually on screen
 *  Answers filled  blanks they've filled in
 *  Furthest page   furthest packet page they scrolled to (1–3)
 *  Opens           how many times the page was loaded that day
 *  Flag            set when one device signs in more than one name on the same day
 */

const TAB = 'Attendance';
const HEAD = ['Opened at', 'First name', 'Last name', 'How', 'Device', 'Screen', 'Device ID',
  'Last seen', 'Minutes on page', 'Answers filled', 'Furthest page', 'Opens', 'Flag', 'Session ID'];
const C = Object.fromEntries(HEAD.map((h, i) => [h, i + 1])); // 1-based column numbers

function doGet() {
  return ContentService.createTextOutput('Launchpad attendance log is running.');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    if (!d.sid) return ok();
    const sh = sheet_();
    const now = new Date();
    const clip = (v, n) => String(v == null ? '' : v).slice(0, n || 80);

    const last = sh.getLastRow();
    let row = 0;
    if (last > 1) {
      const ids = sh.getRange(2, C['Session ID'], last - 1, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) if (ids[i][0] === d.sid) { row = i + 2; break; }
    }

    const filled = d.total ? `${Number(d.filled) || 0} / ${Number(d.total)}` : '';
    if (!row) {
      sh.appendRow([now, clip(d.first, 60), clip(d.last, 60), d.type === 'signin' ? 'Signed in' : 'Came back',
        clip(d.device), clip(d.screen, 20), clip(d.did, 20), now, Number(d.mins) || 0, filled,
        Number(d.page) || 1, 1, '', clip(d.sid, 20)]);
      flagDevice_(sh, clip(d.did, 20), now);
    } else {
      sh.getRange(row, C['Last seen']).setValue(now);
      const mins = Number(d.mins) || 0;
      if (mins > (Number(sh.getRange(row, C['Minutes on page']).getValue()) || 0)) sh.getRange(row, C['Minutes on page']).setValue(mins);
      if (filled) sh.getRange(row, C['Answers filled']).setValue(filled);
      const page = Number(d.page) || 1;
      if (page > (Number(sh.getRange(row, C['Furthest page']).getValue()) || 0)) sh.getRange(row, C['Furthest page']).setValue(page);
      if (d.type === 'open') { const o = sh.getRange(row, C['Opens']); o.setValue((Number(o.getValue()) || 0) + 1); }
    }
  } catch (err) {
    console.error(err);
  } finally {
    lock.releaseLock();
  }
  return ok();
}

// When one device signs in more than one name on the same day, flag every one of those rows.
function flagDevice_(sh, did, now) {
  if (!did) return;
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const tz = Session.getScriptTimeZone();
  const day = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const vals = sh.getRange(2, 1, n, HEAD.length).getValues();
  const hits = [];
  vals.forEach((r, i) => {
    if (r[C['Device ID'] - 1] === did && r[0] instanceof Date && Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') === day)
      hits.push({ row: i + 2, name: `${r[C['First name'] - 1]} ${r[C['Last name'] - 1]}`.trim() });
  });
  const names = [...new Set(hits.map(h => h.name.toLowerCase()))];
  if (names.length < 2) return;
  hits.forEach(h => {
    const others = [...new Set(hits.filter(x => x.name.toLowerCase() !== h.name.toLowerCase()).map(x => x.name))];
    sh.getRange(h.row, C['Flag']).setValue('Same device as: ' + others.join(', '));
    sh.getRange(h.row, 1, 1, HEAD.length).setBackground('#fde2e1');
  });
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TAB);
  if (!sh) {
    sh = ss.insertSheet(TAB);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#0b2d5b').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('m/d/yy h:mm AM/PM');
    sh.getRange('H:H').setNumberFormat('m/d/yy h:mm AM/PM');
    sh.setColumnWidth(C['Device'], 260);
    sh.setColumnWidth(C['Flag'], 220);
  }
  return sh;
}

function ok() {
  return ContentService.createTextOutput('ok');
}

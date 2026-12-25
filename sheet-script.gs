// Runner mileage backup.
// Paste this into Extensions > Apps Script in a new Google Sheet, save, then
// Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
// Paste the web app link into Runner > Setup > Backup. Keep that link private, like a password.

const TRIPS = 'Trips';
const HEAD = ['Date', 'Start', 'End', 'From', 'To', 'Miles', 'Business', 'Purpose', 'Note',
              'Miles measured by', 'IRS rate', 'Deduction', 'id', 'data'];

function trips_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(TRIPS);
  if (!sh) {
    sh = ss.getSheets()[0];
    sh.setName(TRIPS);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.hideColumns(13, 2); // id and data are for Runner's restore
    summary_(ss);
  }
  return sh;
}

function summary_(ss) {
  const sh = ss.insertSheet('Summary');
  const y = new Date().getFullYear();
  sh.getRange('A1:D1').setValues([['Year', 'Work miles', 'Work trips', 'Deduction']]).setFontWeight('bold');
  for (let i = 0; i < 5; i++) {
    const r = i + 2, yr = 'A' + r;
    const span = `Trips!A2:A,">="&DATE(${yr},1,1),Trips!A2:A,"<"&DATE(${yr}+1,1,1)`;
    sh.getRange(r, 1, 1, 4).setValues([[y + i,
      `=SUMIFS(Trips!F2:F,Trips!G2:G,"Yes",${span})`,
      `=COUNTIFS(Trips!G2:G,"Yes",${span})`,
      `=SUMIFS(Trips!L2:L,Trips!G2:G,"Yes",${span})`]]);
  }
  sh.getRange('D2:D6').setNumberFormat('$#,##0.00');
  sh.getRange('B2:B6').setNumberFormat('#,##0.0');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse(e.postData.contents);
    const sh = trips_();
    const last = sh.getLastRow();
    const at = {};
    if (last > 1) sh.getRange(2, 13, last - 1, 1).getValues().forEach((r, i) => at[String(r[0])] = i + 2);
    const add = [];
    body.trips.forEach(t => {
      const row = t.row.concat([Number(t.id), JSON.stringify(t.data)]);
      const where = at[String(t.id)];
      if (where) sh.getRange(where, 1, 1, row.length).setValues([row]); // relabeled: update in place
      else add.push(row);
    });
    if (add.length) {
      sh.getRange(sh.getLastRow() + 1, 1, add.length, HEAD.length).setValues(add);
      sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).sort(13); // oldest first
    }
    return json_({ ok: true, saved: body.trips.length });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  const sh = trips_();
  const last = sh.getLastRow();
  const trips = last > 1
    ? sh.getRange(2, 14, last - 1, 1).getValues().map(r => r[0]).filter(String).map(s => JSON.parse(s))
    : [];
  return json_({ ok: true, trips: trips });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

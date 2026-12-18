/**
 * Google Sheet receiver. Extensions > Apps Script > paste this > Deploy > New deployment >
 * Web app (Execute as: Me, Access: Anyone) > copy the /exec URL into SHEET_WEBHOOK in .env.
 * Contains NO portal credentials. Change TOKEN and use the same value as SHEET_TOKEN in .env.
 */
const TOKEN = 'change-me-to-a-long-random-string';
const HEADERS = ['BatchID', 'Course', 'Week', 'Planned', 'Topic', 'Covered'];

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  if (d.token !== TOKEN) return ContentService.createTextOutput('forbidden');
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // action "read": hand the Topics rows back to the script (sheet stays private, no publishing needed)
  if (d.action === 'read') {
    const rs = ss.getSheetByName('Topics');
    const vals = rs ? rs.getDataRange().getValues().slice(1) : [];
    const out = vals.filter(r => r[0] !== '').map(r => ({
      BatchID: String(r[0]), Course: r[1], Week: r[2], Planned: String(r[3]), Topic: r[4],
      Covered: r[5] === true ? 'TRUE' : ''
    }));
    return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
  }

  const sh = ss.getSheetByName('Topics') || ss.insertSheet('Topics');

  // remember ticks already given by faculties so a re-fetch doesn't wipe them
  const old = {};
  sh.getDataRange().getValues().slice(1).forEach(r => { old[[r[0], r[2], r[4]].join('|')] = r[5] === true; });

  sh.clear();
  sh.appendRow(HEADERS);
  const rows = d.rows.map(r => [r.BatchID, r.Course, r.Week, r.Planned, r.Topic,
                                old[[r.BatchID, r.Week, r.Topic].join('|')] === true]);
  if (rows.length) {
    sh.getRange(2, 1, rows.length, HEADERS.length).setValues(rows);
    sh.getRange(2, 6, rows.length, 1).insertCheckboxes();
  }
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  sh.autoResizeColumns(1, 5);
  ss.setActiveSheet(sh);
  return ContentService.createTextOutput('ok: ' + rows.length + ' rows -> tab "Topics" in "' + ss.getName() + '" ' + ss.getUrl());
}

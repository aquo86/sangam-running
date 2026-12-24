// =========================================================================
// 상암 러닝 회원명단 — Google Apps Script (5열: 이름, 10K, 하프, 풀코스, 보유 러닝화)
// =========================================================================
const DEFAULT_ROWS = [
  ['이름', '10K', '하프', '풀코스', '보유 러닝화'],
  ['이주호', "'42:58", "'1:39:00", '', ''],
  ['김민호', "'44:26", "'1:43:30", '', ''],
  ['김성훈', '', "'1:40:02", '', ''],
  ['신동혁', "'42:59", "'1:34:56", '', ''],
  ['한중현', "'49:43", "'1:48:09", "'4:30:27", ''],
  ['전승규', "'59:17", '', '', ''],
  ['최진우', "'48:26", '', '', '']
];

function getSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, DEFAULT_ROWS.length, 5).setValues(DEFAULT_ROWS);
  }
  return sheet;
}

function readMembers(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, 5).getDisplayValues();
  return values
    .filter(r => r[0] && r[0].trim() !== '')
    .map(r => ({
      name: r[0].trim(),
      k10: (r[1] || '').trim(),
      half: (r[2] || '').trim(),
      full: (r[3] || '').trim(),
      shoes: (r[4] || '').trim()
    }));
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const sheet = getSheet();
  return jsonResponse({ status: 'ok', members: readMembers(sheet) });
}

function doPost(e) {
  const sheet = getSheet();
  const body = JSON.parse(e.postData.contents);
  const m = body.member || {};
  const rowData = [
    "'" + (m.name || ''),
    m.k10 ? "'" + m.k10 : '',
    m.half ? "'" + m.half : '',
    m.full ? "'" + m.full : '',
    "'" + (m.shoes || '')
  ];

  if (typeof body.index === 'number' && body.index >= 0) {
    const targetRow = body.index + 2;
    sheet.getRange(targetRow, 1, 1, 5).setValues([rowData]);
  } else {
    sheet.appendRow(rowData);
  }

  return jsonResponse({ status: 'ok', members: readMembers(sheet) });
}

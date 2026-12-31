// =========================================================================
// 상암 러닝 통합 Google Apps Script
// - 시트1: 회원명단 (이름, 10K, 하프, 풀코스, 보유 러닝화)
// - 활동기록: finset tracker / Strava 자동 적재 (활동ID, 날짜, 이름, 거리km, 등록시각)
// - 출석현황: 화요 정기런 출석 & 정원 (월, 이름, 1주차, 2주차, 3주차, 4주차)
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

function getCurrentMonthKST() {
  return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM');
}

function getNowKST() {
  return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
}

function getMembersSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, DEFAULT_ROWS.length, 5).setValues(DEFAULT_ROWS);
  }
  return sheet;
}

function getActivitiesSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('활동기록');
  if (!sheet) {
    sheet = ss.insertSheet('활동기록');
    sheet.getRange(1, 1, 1, 5).setValues([['활동ID', '날짜', '이름', '거리(km)', '동기화시각']]);
  }
  return sheet;
}

function getAttendanceSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('출석현황');
  if (!sheet) {
    sheet = ss.insertSheet('출석현황');
    sheet.getRange(1, 1, 1, 6).setValues([['월', '이름', '1주차', '2주차', '3주차', '4주차']]);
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

function readMonthlyKm(monthStr) {
  const sheet = getActivitiesSheet();
  const lastRow = sheet.getLastRow();
  const totals = {};
  let lastSync = '';
  if (lastRow > 1) {
    const rows = sheet.getRange(2, 1, lastRow - 1, 5).getDisplayValues();
    rows.forEach(r => {
      const dateStr = (r[1] || '').trim();
      const name = (r[2] || '').trim();
      const km = parseFloat(r[3]) || 0;
      const syncedAt = (r[4] || '').trim();
      if (syncedAt && syncedAt > lastSync) lastSync = syncedAt;
      if (name && dateStr.indexOf(monthStr) === 0) {
        totals[name] = Math.round(((totals[name] || 0) + km) * 10) / 10;
      }
    });
  }
  return { totals, lastSync };
}

function readAttendance(monthStr) {
  const sheet = getAttendanceSheet();
  const lastRow = sheet.getLastRow();
  const weeks = {};
  let cap = 10;
  if (lastRow > 1) {
    const rows = sheet.getRange(2, 1, lastRow - 1, 6).getDisplayValues();
    rows.forEach(r => {
      if ((r[0] || '').trim() === 'CONFIG' && (r[1] || '').trim() === 'CAP') {
        cap = parseInt(r[2], 10) || 10;
        return;
      }
      if ((r[0] || '').trim() === monthStr) {
        const name = (r[1] || '').trim();
        if (name) {
          weeks[name] = [r[2] === 'TRUE', r[3] === 'TRUE', r[4] === 'TRUE', r[5] === 'TRUE'];
        }
      }
    });
  }
  return { cap, weeks };
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function buildFullPayload() {
  const month = getCurrentMonthKST();
  const members = readMembers(getMembersSheet());
  const kmData = readMonthlyKm(month);
  const attData = readAttendance(month);
  return {
    status: 'ok',
    month: month,
    members: members,
    monthlyKm: kmData.totals,
    lastSync: kmData.lastSync,
    attendance: attData
  };
}

function doGet() {
  return jsonResponse(buildFullPayload());
}

function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  const action = body.action || 'save';

  // 1) finset tracker -> 스트라바 활동 기록 자동 적재 (중복 ID 자동 스킵)
  if (action === 'syncActivities') {
    const sheet = getActivitiesSheet();
    const list = Array.isArray(body.activities) ? body.activities : [];
    const existingIds = {};
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().forEach(r => {
        if (r[0]) existingIds[r[0].trim()] = true;
      });
    }

    const nowStr = getNowKST();
    const toAppend = [];
    let skipped = 0;
    list.forEach(item => {
      const id = String(item.id || `${item.date}_${item.name}_${item.km}`).trim();
      if (existingIds[id]) {
        skipped += 1;
        return;
      }
      existingIds[id] = true;
      toAppend.push([
        "'" + id,
        "'" + String(item.date || '').trim(),
        "'" + String(item.name || '').trim(),
        parseFloat(item.km) || 0,
        "'" + nowStr
      ]);
    });

    if (toAppend.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, toAppend.length, 5).setValues(toAppend);
    }

    const payload = buildFullPayload();
    payload.added = toAppend.length;
    payload.skipped = skipped;
    return jsonResponse(payload);
  }

  // 2) 출석 체크 & 동호회 정원 저장
  if (action === 'saveAttendance') {
    const sheet = getAttendanceSheet();
    const month = body.month || getCurrentMonthKST();
    const cap = parseInt(body.cap, 10) || 10;
    const weeksMap = body.weeks || {};

    const lastRow = sheet.getLastRow();
    const keepRows = [['월', '이름', '1주차', '2주차', '3주차', '4주차']];
    if (lastRow > 1) {
      const rows = sheet.getRange(2, 1, lastRow - 1, 6).getDisplayValues();
      rows.forEach(r => {
        const m = (r[0] || '').trim();
        if (m !== month && m !== 'CONFIG') keepRows.push(r);
      });
    }
    keepRows.push(['CONFIG', 'CAP', String(cap), '', '', '']);
    Object.keys(weeksMap).forEach(name => {
      const w = weeksMap[name] || [false, false, false, false];
      keepRows.push([month, name, w[0] ? 'TRUE' : 'FALSE', w[1] ? 'TRUE' : 'FALSE', w[2] ? 'TRUE' : 'FALSE', w[3] ? 'TRUE' : 'FALSE']);
    });

    sheet.clearContents();
    sheet.getRange(1, 1, keepRows.length, 6).setValues(keepRows);
    return jsonResponse(buildFullPayload());
  }

  // 3) 기존 회원명단 수정 / 추가
  const sheet = getMembersSheet();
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

  return jsonResponse(buildFullPayload());
}

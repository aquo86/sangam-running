// =========================================================================
// 상암 러닝 통합 Google Apps Script (회원명단 + 출석/지원금 + Strava 직접 동기화)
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

function getTodayKST() {
  return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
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

function getStravaConfigSafe() {
  const props = PropertiesService.getScriptProperties();
  return {
    clubId: props.getProperty('STRAVA_CLUB_ID') || '',
    hasCookie: Boolean(props.getProperty('STRAVA_COOKIE')),
    nameMap: props.getProperty('STRAVA_NAME_MAP') || ''
  };
}

function extractClubId(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  const m = s.match(/strava\.com\/clubs\/([^/?#]+)/i);
  if (m) return m[1].trim();
  return s.replace(/[^a-zA-Z0-9_-]/g, '');
}

function parseNameMap(rawText) {
  const map = {};
  String(rawText || '').split(/\r?\n/).forEach(line => {
    const clean = line.trim();
    if (!clean || clean.indexOf('#') === 0) return;
    const parts = clean.split(/[=:]/);
    if (parts.length >= 2) {
      const from = parts[0].trim().toLowerCase();
      const to = parts.slice(1).join('=').trim();
      if (from && to) map[from] = to;
    }
  });
  return map;
}

function parseStravaDate(raw) {
  const s = String(raw || '').trim();
  if (!s) return getTodayKST();
  const lower = s.toLowerCase();
  if (lower.indexOf('today') >= 0 || s.indexOf('오늘') >= 0 || lower.indexOf('ago') >= 0) {
    return getTodayKST();
  }
  if (lower.indexOf('yesterday') >= 0 || s.includes('어제')) {
    const yest = new Date(Date.now() - 24 * 60 * 60 * 1000);
    return Utilities.formatDate(yest, 'Asia/Seoul', 'yyyy-MM-dd');
  }
  const iso = s.match(/(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
  if (iso) {
    return iso[1] + '-' + ('0' + iso[2]).slice(-2) + '-' + ('0' + iso[3]).slice(-2);
  }
  const kr = s.match(/(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일/);
  if (kr) {
    return kr[1] + '-' + ('0' + kr[2]).slice(-2) + '-' + ('0' + kr[3]).slice(-2);
  }
  // e.g. "December 28, 2026 at 6:13 PM" -> strip " at ..."
  const cleanEn = s.replace(/\s+at\s+.*$/i, '').trim();
  const dt = new Date(cleanEn);
  if (!isNaN(dt.getTime())) {
    return Utilities.formatDate(dt, 'Asia/Seoul', 'yyyy-MM-dd');
  }
  return getTodayKST();
}

function parseDistKm(raw) {
  if (typeof raw === 'number') {
    return raw > 200 ? Math.round((raw / 1000) * 10) / 10 : Math.round(raw * 10) / 10;
  }
  // Strip HTML tags like "6.41 <abbr class='unit'>km</abbr>"
  const s = String(raw || '').replace(/<[^>]+>/g, ' ').replace(/,/g, '').replace(/\s+/g, ' ').trim();
  const kmM = s.match(/(\d+(?:\.\d+)?)\s*km/i);
  if (kmM) return Math.round(parseFloat(kmM[1]) * 10) / 10;
  const miM = s.match(/(\d+(?:\.\d+)?)\s*mi/i);
  if (miM) return Math.round(parseFloat(miM[1]) * 1.60934 * 10) / 10;
  return 0;
}

function extractEntryFromFeed(item, nameMap, parentDate, allowedMembersSet) {
  const act = item.activity || item;
  const typeStr = String(
    act.type || act.sport_type || act.sportType || act.activity_type || item.activityType || ''
  ).toLowerCase();
  if (
    typeStr &&
    typeStr.indexOf('run') < 0 &&
    typeStr.indexOf('달리기') < 0 &&
    typeStr.indexOf('treadmill') < 0 &&
    typeStr.indexOf('트레드밀') < 0
  ) {
    return null;
  }

  const rawName = String(
    (act.athlete && (act.athlete.athleteName || act.athlete.name || act.athlete.athlete_name)) ||
    (item.athlete && (item.athlete.athleteName || item.athlete.name || item.athlete.athlete_name)) ||
    act.athleteName ||
    act.athlete_name ||
    item.athleteName ||
    item.athlete_name || ''
  ).trim();

  if (!rawName) return null;
  const mappedName = nameMap[rawName.toLowerCase()] || rawName;

  // 우리 회원명단에 등록된 회원만 포함 (팔로잉 중인 외부인 제외)
  if (allowedMembersSet && !allowedMembersSet[mappedName]) {
    return null;
  }

  // 한중현: 애플워치(Apple Watch) 기록 제외, 가민 기록만 포함
  if (mappedName === '한중현') {
    const deviceInfo = String(
      act.deviceName ||
      act.device_name ||
      item.deviceName ||
      item.device_name ||
      (act.timeAndLocation && JSON.stringify(act.timeAndLocation)) ||
      ''
    ).toLowerCase();
    const rawBlob = (deviceInfo + ' ' + JSON.stringify(act).slice(0, 1200)).toLowerCase();
    if (rawBlob.indexOf('apple watch') >= 0 || rawBlob.indexOf('애플 워치') >= 0 || rawBlob.indexOf('애플워치') >= 0) {
      return null;
    }
  }

  let rawDist = act.distance || act.distanceText || item.distance || item.distanceText || '';
  const stats = act.stats || item.stats || [];
  if (Array.isArray(stats)) {
    for (let i = 0; i < stats.length; i++) {
      const k = String(stats[i].key || '').toLowerCase();
      const val = stats[i].value || '';
      if (k.indexOf('distance') >= 0 || k === 'stat_one' || k === 'stat_two') {
        if (parseDistKm(val) > 0) {
          rawDist = val;
          break;
        }
      }
    }
  }
  const km = parseDistKm(rawDist);

  const rawDate =
    act.startDateLocal ||
    act.start_date_local ||
    act.startDate ||
    act.start_date ||
    (act.timeAndLocation && act.timeAndLocation.displayDate) ||
    (item.timeAndLocation && item.timeAndLocation.displayDate) ||
    item.displayDate ||
    item.startDate ||
    item.start_date ||
    parentDate || '';

  const date = parseStravaDate(rawDate);
  const idVal = act.id || act.entity_id || item.id || item.entity_id || (date + '_' + mappedName + '_' + km);
  const id = 'strava_' + String(idVal);

  if (km <= 0) return null;
  return { id: id, date: date, name: mappedName, km: km };
}

function fetchFeedPages(baseFeedUrl, refererUrl, cookieHeader, nameMap, allowedMembersSet, currentMonth) {
  const collected = [];
  let beforeCursor = '';

  for (let page = 0; page < 4; page++) {
    let feedUrl = baseFeedUrl + '&num_entries=50';
    if (beforeCursor) {
      feedUrl += '&before=' + encodeURIComponent(beforeCursor);
    }

    const res = UrlFetchApp.fetch(feedUrl, {
      method: 'get',
      followRedirects: true,
      muteHttpExceptions: true,
      headers: {
        Cookie: cookieHeader,
        Accept: 'application/json, text/javascript, */*; q=0.01',
        'X-Requested-With': 'XMLHttpRequest',
        Referer: refererUrl,
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36',
        'Accept-Language': 'ko-KR,ko;q=0.9,en-US;q=0.8,en;q=0.7'
      }
    });

    const code = res.getResponseCode();
    const bodyText = res.getContentText();

    if (code === 401 || code === 403 || bodyText.indexOf('Log In to Strava') >= 0) {
      throw new Error('스트라바 세션 쿠키가 만료되었거나 올바르지 않습니다. _strava4_session을 다시 복사해 저장해 주세요.');
    }
    if (code < 200 || code >= 300) {
      throw new Error('스트라바 피드 조회 실패 (HTTP ' + code + ')');
    }

    let data;
    try {
      data = JSON.parse(bodyText);
    } catch (e) {
      throw new Error('스트라바 JSON 응답 파싱 실패 (앞부분: ' + bodyText.slice(0, 120) + ')');
    }

    const entries = data.entries || [];
    if (entries.length === 0) break;

    let oldestDateOnPage = '9999-99-99';
    entries.forEach(entry => {
      const parentDate =
        (entry.rowData && (entry.rowData.start_date || entry.rowData.displayDate)) ||
        (entry.timeAndLocation && entry.timeAndLocation.displayDate) ||
        entry.displayDate || '';
      if (entry.entity === 'GroupActivity' && Array.isArray(entry.rowData && entry.rowData.activities)) {
        entry.rowData.activities.forEach(sub => {
          const parsed = extractEntryFromFeed(sub, nameMap, parentDate, allowedMembersSet);
          if (parsed) {
            collected.push(parsed);
            if (parsed.date < oldestDateOnPage) oldestDateOnPage = parsed.date;
          }
        });
      } else {
        const parsed = extractEntryFromFeed(entry, nameMap, parentDate, allowedMembersSet);
        if (parsed) {
          collected.push(parsed);
          if (parsed.date < oldestDateOnPage) oldestDateOnPage = parsed.date;
        }
      }
    });

    const lastEntry = entries[entries.length - 1];
    const nextCursor = (lastEntry && lastEntry.cursorData && lastEntry.cursorData.updated_at) || '';
    if (!nextCursor || nextCursor === beforeCursor || oldestDateOnPage < currentMonth + '-01') {
      break;
    }
    beforeCursor = String(nextCursor);
  }

  return collected;
}

function fetchStravaClubRuns() {
  const props = PropertiesService.getScriptProperties();
  const clubId = props.getProperty('STRAVA_CLUB_ID') || '';
  const cookie = props.getProperty('STRAVA_COOKIE') || '';
  const nameMap = parseNameMap(props.getProperty('STRAVA_NAME_MAP') || '');

  if (!clubId) throw new Error('스트라바 클럽 URL 또는 ID를 먼저 설정해 주세요.');
  if (!cookie) throw new Error('스트라바 세션 쿠키(_strava4_session)를 먼저 설정해 주세요.');

  const cookieHeader = cookie.indexOf('_strava4_session=') >= 0
    ? cookie.trim()
    : '_strava4_session=' + cookie.trim();

  // 우리 회원명단에 등록된 회원 Set 생성
  const allowedMembersSet = {};
  readMembers(getMembersSheet()).forEach(m => {
    if (m.name) allowedMembersSet[m.name] = true;
  });

  const currentMonth = getCurrentMonthKST();
  const clubBaseUrl = 'https://www.strava.com/dashboard/feed?feed_type=club&club_id=' + encodeURIComponent(clubId);
  const clubReferer = 'https://www.strava.com/dashboard?club_id=' + encodeURIComponent(clubId) + '&feed_type=club';
  const followingBaseUrl = 'https://www.strava.com/dashboard/feed?feed_type=following';
  const followingReferer = 'https://www.strava.com/dashboard?feed_type=following';

  // 1) 클럽 피드 + 2) 팔로잉 피드 병합 (팔로워만 공개 회원 기록 포함)
  const clubRuns = fetchFeedPages(clubBaseUrl, clubReferer, cookieHeader, nameMap, allowedMembersSet, currentMonth);
  const followingRuns = fetchFeedPages(followingBaseUrl, followingReferer, cookieHeader, nameMap, allowedMembersSet, currentMonth);

  const seen = {};
  const merged = [];
  clubRuns.concat(followingRuns).forEach(r => {
    if (!seen[r.id]) {
      seen[r.id] = true;
      merged.push(r);
    }
  });

  return merged;
}

function appendActivitiesUnique(list) {
  const sheet = getActivitiesSheet();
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
    const id = String(item.id || (item.date + '_' + item.name + '_' + item.km)).trim();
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
  return { added: toAppend.length, skipped: skipped };
}

// 시간 트리거(12시 / 24시 등)로 자동 실행할 때 선택하는 함수
function scheduledStravaSync() {
  const runs = fetchStravaClubRuns();
  return appendActivitiesUnique(runs);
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
    attendance: attData,
    stravaConfig: getStravaConfigSafe()
  };
}

function doGet() {
  return jsonResponse(buildFullPayload());
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action || 'save';

    if (action === 'saveStravaConfig') {
      const props = PropertiesService.getScriptProperties();
      if (typeof body.clubId === 'string') {
        props.setProperty('STRAVA_CLUB_ID', extractClubId(body.clubId));
      }
      if (typeof body.cookie === 'string' && body.cookie.trim()) {
        props.setProperty('STRAVA_COOKIE', body.cookie.trim());
      }
      if (typeof body.nameMap === 'string') {
        props.setProperty('STRAVA_NAME_MAP', body.nameMap);
      }
      return jsonResponse(buildFullPayload());
    }

    if (action === 'runStravaSync') {
      const runs = fetchStravaClubRuns();
      const result = appendActivitiesUnique(runs);
      const payload = buildFullPayload();
      payload.parsedCount = runs.length;
      payload.added = result.added;
      payload.skipped = result.skipped;
      return jsonResponse(payload);
    }

    if (action === 'syncActivities') {
      const list = Array.isArray(body.activities) ? body.activities : [];
      const result = appendActivitiesUnique(list);
      const payload = buildFullPayload();
      payload.added = result.added;
      payload.skipped = result.skipped;
      return jsonResponse(payload);
    }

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

    // 회원명단 수정 / 추가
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
  } catch (err) {
    return jsonResponse({ status: 'error', error: err.message || String(err) });
  }
}

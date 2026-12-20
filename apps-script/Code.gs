/**
 * 우리집 대시보드 — 일정·사진 API (Google Apps Script)
 *
 * 처음 한 번
 * 1) script.google.com → 새 프로젝트 → 이 코드 붙여넣기
 * 2) 프로젝트 설정(톱니) → 시간대: (GMT+09:00) 서울
 * 3) 아래 TOKEN을 아무도 모를 긴 문자열로 바꾸기
 * 4) 함수 선택에서 setup 실행 → 권한 승인 (사진 목록 + 1시간마다 갱신 예약 + '우리집 대시보드 메모' 시트 만들기)
 * 5) 배포 → 새 배포 → 유형: 웹 앱 / 실행 사용자: 나 / 액세스 권한: 모든 사용자
 * 6) 나온 웹앱 주소(…/exec)와 TOKEN을 아이패드 대시보드 설정에 입력
 *
 * 코드를 고친 뒤에는 배포 → 배포 관리 → 수정(연필) → 버전: 새 버전 → 배포
 * (주소는 그대로 유지됨)
 */

var TOKEN = '여기에-긴-비밀문자열-넣기';   // 아무도 모를 긴 문자열로 바꾸기 (예: 비밀번호 생성기로 32자)

// 우리 집 설정: 대시보드 화면에 그대로 반영됨
var CONFIG = {
  me: '나', family: '가족',                      // 캘린더 색 이름표 (일정 제목 앞의 '나 · '은 떼고 보여 줌)
  place: '서울', lat: 37.5665, lon: 126.9780,     // 날씨 위치 (위도·경도: 구글 지도에서 우리 동네를 길게 누르면 나옴)
  hide: ''                                       // 화면에서 숨길 일정 제목 (쉼표로 여러 개, 예: '출근, 점심')
};

// 읽을 캘린더: me(초록), family(주황). 'primary'는 내 기본 캘린더
var CALENDARS = {
  me: 'primary'
  // family: '가족 캘린더 ID@group.calendar.google.com'   // 구글 캘린더 → 설정 → 캘린더 통합 → 캘린더 ID
};

// 슬라이드쇼로 보여 줄 사진이 있는 구글 드라이브 폴더 (하위 폴더까지 모두 읽음)
var PHOTO_FOLDER_ID = '';   // 드라이브 폴더 주소 끝의 ID. 비워 두면 사진 카드는 비어 있음
var PHOTO_SIZE = 1280;   // 아이패드로 보낼 사진의 긴 변(px)

/* ───────── 웹앱 입구 ───────── */
function doGet(e) {
  var p = (e && e.parameter) || {};
  var out;
  try {
    if (p.token !== TOKEN) out = { ok: false, error: 'unauthorized' };
    else if (p.action === 'photos') out = { ok: true, updated: new Date().toISOString(), photos: getPhotoIndex_() };
    else if (p.action === 'photo') out = getPhoto_(p.id);
    else if (p.action === 'memo_add') out = { ok: true, memos: addMemo_(p.text, p.from) };
    else if (p.action === 'memo_done') out = { ok: true, memos: doneMemo_(p.id) };
    else if (p.action === 'memos') out = { ok: true, memos: getMemos_() };
    else out = { ok: true, updated: new Date().toISOString(), config: CONFIG, events: getEvents_(), memos: getMemos_() };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  var json = JSON.stringify(out);
  // JSONP: 오래된 아이패드 Safari에서도 CORS 문제 없이 읽히도록
  if (p.callback && /^[A-Za-z_$][\w$]*$/.test(p.callback)) {
    return ContentService.createTextOutput(p.callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/* ───────── 일정 ───────── */
// 어제 0시 ~ 모레 0시 일정 (자정 넘는 일정·밤 비행까지 포함)
function getEvents_() {
  var start = new Date(); start.setHours(0, 0, 0, 0); start.setDate(start.getDate() - 1);
  var end = new Date(start.getTime()); end.setDate(end.getDate() + 3);
  var list = [];
  Object.keys(CALENDARS).forEach(function (key) {
    var cal = CALENDARS[key] === 'primary' ? CalendarApp.getDefaultCalendar() : CalendarApp.getCalendarById(CALENDARS[key]);
    if (!cal) return;
    cal.getEvents(start, end).forEach(function (ev) {
      var allDay = ev.isAllDayEvent();
      list.push({
        cal: key,
        title: ev.getTitle(),
        location: ev.getLocation() || '',
        allDay: allDay,
        start: (allDay ? ev.getAllDayStartDate() : ev.getStartTime()).getTime(),
        end: (allDay ? ev.getAllDayEndDate() : ev.getEndTime()).getTime()
      });
    });
  });
  return list;
}

/* ───────── 사진 목록 ─────────
 * 폴더 전체를 매번 뒤지면 느려서, 1시간마다 목록을 만들어 캐시에 넣어 둠.
 * 사진 날짜: 파일·폴더 이름의 2026-12-18 / 20261218 / 2026_12_18 형식을 먼저 쓰고,
 * 없으면 드라이브에 올라온 날짜를 씀. */
function setup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'buildPhotoIndex') ScriptApp.deleteTrigger(t);
  });
  if (PHOTO_FOLDER_ID) {
    ScriptApp.newTrigger('buildPhotoIndex').timeBased().everyHours(1).create();
    Logger.log('사진 ' + buildPhotoIndex().length + '장 목록 완료, 1시간마다 자동 갱신 예약됨');
  } else Logger.log('사진 폴더(PHOTO_FOLDER_ID)가 비어 있어 사진은 건너뜀');
  Logger.log('메모 시트: ' + memoSheet_().getParent().getUrl());
}

function buildPhotoIndex() {
  var list = [];
  if (!PHOTO_FOLDER_ID) { saveIndex_(list); return list; }
  walk_(DriveApp.getFolderById(PHOTO_FOLDER_ID), '', list);
  list.sort(function (a, b) { return a.d < b.d ? 1 : a.d > b.d ? -1 : 0; });   // 최신순
  saveIndex_(list);
  return list;
}

function walk_(folder, path, list) {
  var files = folder.getFiles();
  while (files.hasNext()) {
    var f = files.next();
    if (String(f.getMimeType()).indexOf('image/') !== 0) continue;
    list.push({ id: f.getId(), d: dateOf_(path + '/' + f.getName(), f.getDateCreated()) });
  }
  var subs = folder.getFolders();
  while (subs.hasNext()) {
    var s = subs.next();
    walk_(s, path + '/' + s.getName(), list);
  }
}

function dateOf_(name, fallback) {
  var m = String(name).match(/(20\d\d)[-_.\/]?(0[1-9]|1[0-2])[-_.\/]?(0[1-9]|[12]\d|3[01])/g);
  if (m) {
    var last = m[m.length - 1].replace(/\D/g, '');
    return last.slice(0, 4) + '-' + last.slice(4, 6) + '-' + last.slice(6, 8);
  }
  return Utilities.formatDate(fallback, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

// 캐시는 한 칸에 100KB까지라 나눠 담음
function saveIndex_(list) {
  var json = JSON.stringify(list), size = 90000, parts = {}, n = Math.ceil(json.length / size) || 1;
  for (var i = 0; i < n; i++) parts['pidx_' + i] = json.substr(i * size, size);
  parts.pidx_n = String(n);
  CacheService.getScriptCache().putAll(parts, 21600);   // 6시간 보관 (1시간마다 새로 만듦)
}

function getPhotoIndex_() {
  var cache = CacheService.getScriptCache(), n = Number(cache.get('pidx_n'));
  if (n) {
    var keys = [];
    for (var i = 0; i < n; i++) keys.push('pidx_' + i);
    var got = cache.getAll(keys), json = '';
    for (var k = 0; k < n; k++) { if (got[keys[k]] == null) { json = null; break; } json += got[keys[k]]; }
    if (json) return JSON.parse(json);
  }
  return buildPhotoIndex();
}

/* ───────── 사진 한 장 ─────────
 * 사진은 비공개 그대로 두고, 이 스크립트가 줄인 사본을 대시보드로 넘김 */
function getPhoto_(id) {
  if (!id) return { ok: false, error: 'no id' };
  var known = getPhotoIndex_().some(function (p) { return p.id === id; });
  if (!known) return { ok: false, error: 'not in folder' };

  var auth = { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
  var blob = null;
  var meta = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '?fields=thumbnailLink', auth);
  if (meta.getResponseCode() === 200) {
    var link = JSON.parse(meta.getContentText()).thumbnailLink;
    if (link) {
      var r = UrlFetchApp.fetch(link.replace(/=s\d+$/, '') + '=s' + PHOTO_SIZE, auth);
      if (r.getResponseCode() === 200) blob = r.getBlob();
    }
  }
  if (!blob) {   // 썸네일이 아직 없으면 원본 (너무 크면 건너뜀)
    var file = DriveApp.getFileById(id);
    if (file.getSize() > 4 * 1024 * 1024) return { ok: false, error: 'too large' };
    blob = file.getBlob();
  }
  return { ok: true, id: id, type: blob.getContentType() || 'image/jpeg', data: Utilities.base64Encode(blob.getBytes()) };
}


/* ───────── 메모 ─────────
 * '우리집 대시보드 메모' 구글 시트에 저장됨 (setup이 처음 한 번 만듦).
 * 시트에서 직접 줄을 추가하거나 '완료' 칸을 체크해도 대시보드에 반영됨.
 * 다른 자동화(텔레그램 봇 등)도 ?token=…&action=memo_add&text=…&from=이름 으로 메모를 넣을 수 있음. */
var MEMO_HEAD = ['id', '내용', '쓴 곳', '쓴 시각', '완료'];

function memoSheet_() {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('MEMO_SS_ID'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('우리집 대시보드 메모');
    props.setProperty('MEMO_SS_ID', ss.getId());
    var sh = ss.getSheets()[0];
    sh.setName('메모');
    sh.getRange(1, 1, 1, MEMO_HEAD.length).setValues([MEMO_HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 90); sh.setColumnWidth(2, 420); sh.setColumnWidth(3, 90); sh.setColumnWidth(4, 140);
    sh.getRange('D2:D1000').setNumberFormat('yyyy-mm-dd hh:mm');
  }
  return ss.getSheets()[0];
}

function getMemos_() {
  var sh = memoSheet_(), n = sh.getLastRow();
  if (n < 2) return [];
  var rng = sh.getRange(2, 1, n - 1, 5), rows = rng.getValues(), changed = false, out = [], noBox = [];
  rows.forEach(function (r, i) {
    if (String(r[1]).trim() === '') return;
    if (r[4] === '') { r[4] = false; noBox.push(i + 2); changed = true; }              // 시트에 직접 쓴 줄에 체크박스 달기
    if (!r[0]) { r[0] = Utilities.getUuid().slice(0, 8); changed = true; }          // 시트에 직접 쓴 줄에 id 붙이기
    if (!(r[3] instanceof Date)) { r[3] = new Date(); changed = true; }
    if (r[4] === true || String(r[4]).toUpperCase() === 'TRUE') return;
    out.push({ id: String(r[0]), text: String(r[1]), from: String(r[2] || ''), at: r[3].getTime() });
  });
  if (changed) rng.setValues(rows);
  noBox.forEach(function (row) { sh.getRange(row, 5).insertCheckboxes(); });
  return out;
}

function addMemo_(text, from) {
  text = String(text || '').trim().slice(0, 300);
  if (!text) return getMemos_();
  if (/^[=+\-@]/.test(text)) text = "'" + text;                                       // 수식으로 해석되지 않게
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var sh = memoSheet_();
    sh.appendRow([Utilities.getUuid().slice(0, 8), text, String(from || '아이패드').slice(0, 20), new Date(), false]);
    sh.getRange(sh.getLastRow(), 5).insertCheckboxes().setValue(false);
  } finally { lock.releaseLock(); }
  return getMemos_();
}

function doneMemo_(id) {
  var sh = memoSheet_(), n = sh.getLastRow();
  if (id && n >= 2) {
    var ids = sh.getRange(2, 1, n - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) { sh.getRange(i + 2, 5).setValue(true); break; }
  }
  return getMemos_();
}

/* ───────── 편집기에서 확인용 ───────── */
function test() {
  Logger.log('일정 ' + getEvents_().length + '건, 메모 ' + getMemos_().length + '개');
  var photos = buildPhotoIndex();
  Logger.log('사진 ' + photos.length + '장, 최신: ' + JSON.stringify(photos.slice(0, 3)));
  if (photos.length) Logger.log('첫 사진 크기(base64): ' + getPhoto_(photos[0].id).data.length);
}

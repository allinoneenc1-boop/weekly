/**
 * 올인원E&C 주간 회의 — 공유 저장소 (Google Apps Script)
 *
 * 이 스크립트는 "구글 시트"에 주간 보고·안건·회의록을 저장하고,
 * GitHub Pages 페이지가 읽고 쓸 수 있게 해 줍니다.
 *
 * 설치 방법은 저장소의 README.md 를 따르세요. (시트 만들기 → 확장 프로그램 → Apps Script → 이 파일 붙여넣기 → 배포)
 */

// ★ 반드시 바꾸세요. 팀원에게만 알려 주는 비밀 코드입니다. (8자 이상 권장)
var TEAM_CODE = '여기에-팀-코드를-입력하세요';

var SHEET_WEEKS = 'weeks';
var SHEET_ITEMS = 'items';
var SHEET_LOG = 'log';
var WEEK_HEADERS = ['weekId', 'date', 'time', 'place', 'attendees', 'scribe', 'status', 'version', 'updatedAt'];
var ITEM_HEADERS = ['weekId', 'itemId', 'side', 'order', 'author', 'title', 'body', 'result', 'createdAt', 'updatedAt', 'updatedBy'];
var LOG_HEADERS = ['time', 'user', 'op', 'weekId', 'itemId', 'note'];

var LIMITS = { title: 200, author: 60, body: 20000, result: 20000, place: 100, time: 60, scribe: 100, attendees: 2000 };
var SIDES = { report: 1, agenda: 1 };

function doGet() {
  return json_({ ok: true, name: 'weekly-meeting-api' });
}

function doPost(e) {
  var res;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    res = handle_(req);
  } catch (err) {
    res = { ok: false, error: (err && err.code) || 'SERVER', message: String(err && err.message ? err.message : err) };
  }
  return json_(res);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(req) {
  if (!TEAM_CODE || TEAM_CODE.indexOf('여기에') === 0) {
    return { ok: false, error: 'NOT_CONFIGURED', message: 'Code.gs 맨 위의 TEAM_CODE 를 먼저 바꿔 주세요.' };
  }
  if (String(req.code || '') !== String(TEAM_CODE)) {
    return { ok: false, error: 'AUTH', message: '팀 코드가 맞지 않습니다.' };
  }
  var op = String(req.op || '');
  var readOnly = { ping: 1, listWeeks: 1, getWeek: 1 };
  if (readOnly[op]) return dispatch_(op, req);

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return dispatch_(op, req);
  } finally {
    lock.releaseLock();
  }
}

function dispatch_(op, req) {
  switch (op) {
    case 'ping': return { ok: true };
    case 'listWeeks': return { ok: true, weeks: listWeeks_() };
    case 'getWeek': return { ok: true, week: getWeek_(checkWeekId_(req.weekId)) };
    case 'saveMeta': return saveMeta_(req);
    case 'upsertItem': return upsertItem_(req);
    case 'deleteItem': return deleteItem_(req);
    case 'moveItem': return moveItem_(req);
    case 'setStatus': return setStatus_(req);
    case 'importWeek': return importWeek_(req);
    default: return { ok: false, error: 'BAD_OP', message: '알 수 없는 요청입니다: ' + op };
  }
}

/* ---------- 시트 입출력 ---------- */

function sheet_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sh.setFrozenRows(1);
    // 모든 칸을 '일반 텍스트'로 — 날짜가 자동 변환되거나 '='로 시작하는 글이 수식이 되는 것을 막습니다.
    sh.getRange(1, 1, sh.getMaxRows(), headers.length).setNumberFormat('@');
  }
  return sh;
}

function str_(v) {
  if (v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd');
  }
  return String(v);
}

function rows_(sh, ncols) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, ncols).getValues();
}

function checkWeekId_(id) {
  id = String(id || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(id)) throw new Error('주차 형식이 올바르지 않습니다(YYYY-MM-DD).');
  return id;
}

function clip_(v, key) {
  v = str_(v);
  var max = LIMITS[key] || 1000;
  return v.length > max ? v.slice(0, max) : v;
}

function nowIso_() {
  return Utilities.formatDate(new Date(), 'Asia/Seoul', "yyyy-MM-dd'T'HH:mm:ssXXX");
}

function log_(user, op, weekId, itemId, note) {
  try {
    var sh = sheet_(SHEET_LOG, LOG_HEADERS);
    sh.appendRow([nowIso_(), clip_(user, 'author'), op, weekId || '', itemId || '', clip_(note || '', 'title')]);
  } catch (err) { /* 로그 실패는 무시 */ }
}

function findWeekRow_(weekId) {
  var sh = sheet_(SHEET_WEEKS, WEEK_HEADERS);
  var data = rows_(sh, WEEK_HEADERS.length);
  for (var i = 0; i < data.length; i++) {
    if (str_(data[i][0]) === weekId) return { sh: sh, row: i + 2, values: data[i] };
  }
  return { sh: sh, row: 0, values: null };
}

function weekFromRow_(v) {
  var attendees = [];
  try { attendees = JSON.parse(str_(v[4]) || '[]'); } catch (e) { attendees = []; }
  return {
    weekId: str_(v[0]), date: str_(v[1]), time: str_(v[2]), place: str_(v[3]),
    attendees: attendees, scribe: str_(v[5]), status: str_(v[6]) || 'open',
    version: Number(v[7]) || 1, updatedAt: str_(v[8])
  };
}

function itemFromRow_(v) {
  return {
    weekId: str_(v[0]), id: str_(v[1]), side: str_(v[2]), order: Number(v[3]) || 0,
    author: str_(v[4]), title: str_(v[5]), body: str_(v[6]), result: str_(v[7]),
    createdAt: str_(v[8]), updatedAt: str_(v[9]), updatedBy: str_(v[10])
  };
}

function itemsOf_(weekId) {
  var sh = sheet_(SHEET_ITEMS, ITEM_HEADERS);
  var data = rows_(sh, ITEM_HEADERS.length);
  var out = [];
  for (var i = 0; i < data.length; i++) {
    if (str_(data[i][0]) === weekId) out.push(itemFromRow_(data[i]));
  }
  out.sort(function (a, b) { return a.order - b.order; });
  return out;
}

function getWeek_(weekId) {
  var f = findWeekRow_(weekId);
  if (!f.values) return null;
  var w = weekFromRow_(f.values);
  w.items = itemsOf_(weekId);
  return w;
}

function listWeeks_() {
  var weeks = rows_(sheet_(SHEET_WEEKS, WEEK_HEADERS), WEEK_HEADERS.length).map(weekFromRow_);
  var items = rows_(sheet_(SHEET_ITEMS, ITEM_HEADERS), ITEM_HEADERS.length);
  var counts = {};
  items.forEach(function (r) {
    var w = str_(r[0]);
    counts[w] = counts[w] || { report: 0, agenda: 0 };
    var side = str_(r[2]);
    if (counts[w][side] !== undefined) counts[w][side]++;
  });
  weeks.sort(function (a, b) { return a.weekId < b.weekId ? 1 : -1; });
  return weeks.map(function (w) {
    var c = counts[w.weekId] || { report: 0, agenda: 0 };
    return { weekId: w.weekId, date: w.date, status: w.status, reportCount: c.report, agendaCount: c.agenda, updatedAt: w.updatedAt };
  });
}

function writeWeekRow_(w, existing) {
  var row = [w.weekId, w.date || w.weekId, w.time || '', w.place || '', JSON.stringify(w.attendees || []),
    w.scribe || '', w.status || 'open', w.version || 1, w.updatedAt || nowIso_()];
  if (existing && existing.row) {
    existing.sh.getRange(existing.row, 1, 1, WEEK_HEADERS.length).setValues([row]);
  } else {
    sheet_(SHEET_WEEKS, WEEK_HEADERS).appendRow(row);
  }
}

// 주차가 없으면 만들어서 돌려줍니다.
function ensureWeek_(weekId) {
  var f = findWeekRow_(weekId);
  if (f.values) return { week: weekFromRow_(f.values), found: f };
  var w = { weekId: weekId, date: weekId, time: '', place: '', attendees: [], scribe: '', status: 'open', version: 1, updatedAt: nowIso_() };
  writeWeekRow_(w, null);
  return { week: w, found: findWeekRow_(weekId) };
}

function touchWeek_(weekId) {
  var f = findWeekRow_(weekId);
  if (!f.values) return;
  var w = weekFromRow_(f.values);
  w.version = (w.version || 1) + 1;
  w.updatedAt = nowIso_();
  writeWeekRow_(w, f);
}

function assertOpen_(week) {
  if (week.status === 'final') {
    var err = new Error('확정된 회의록입니다. 먼저 잠금을 해제해 주세요.');
    err.code = 'FINAL';
    throw err;
  }
}

/* ---------- 동작 ---------- */

function saveMeta_(req) {
  var weekId = checkWeekId_(req.weekId);
  var ew = ensureWeek_(weekId);
  assertOpen_(ew.week);
  var m = req.meta || {};
  var w = ew.week;
  if (m.time !== undefined) w.time = clip_(m.time, 'time');
  if (m.place !== undefined) w.place = clip_(m.place, 'place');
  if (m.scribe !== undefined) w.scribe = clip_(m.scribe, 'scribe');
  if (m.attendees !== undefined) {
    var list = (m.attendees || []).slice(0, 40).map(function (a) { return clip_(a, 'author'); });
    w.attendees = list;
  }
  w.version = (w.version || 1) + 1;
  w.updatedAt = nowIso_();
  writeWeekRow_(w, ew.found);
  log_(req.user, 'saveMeta', weekId, '', '');
  return { ok: true, week: getWeek_(weekId) };
}

function upsertItem_(req) {
  var weekId = checkWeekId_(req.weekId);
  var it = req.item || {};
  if (!SIDES[it.side]) return { ok: false, error: 'BAD_SIDE', message: '구분(side)이 올바르지 않습니다.' };
  var title = clip_(it.title, 'title').trim();
  var body = clip_(it.body, 'body');
  var result = clip_(it.result, 'result');
  if (!title && !body && !result) return { ok: false, error: 'EMPTY', message: '내용이 비어 있습니다.' };

  var ew = ensureWeek_(weekId);
  assertOpen_(ew.week);
  var sh = sheet_(SHEET_ITEMS, ITEM_HEADERS);
  var data = rows_(sh, ITEM_HEADERS.length);
  var now = nowIso_();
  var user = clip_(req.user, 'author');

  if (it.id) {
    for (var i = 0; i < data.length; i++) {
      if (str_(data[i][0]) === weekId && str_(data[i][1]) === String(it.id)) {
        var cur = itemFromRow_(data[i]);
        if (req.baseUpdatedAt && cur.updatedAt !== req.baseUpdatedAt && !req.force) {
          return { ok: false, error: 'CONFLICT', message: '다른 사람이 먼저 수정했습니다.', item: cur };
        }
        var row = [weekId, cur.id, cur.side, cur.order, clip_(it.author, 'author'), title, body, result, cur.createdAt, now, user];
        sh.getRange(i + 2, 1, 1, ITEM_HEADERS.length).setValues([row]);
        touchWeek_(weekId);
        log_(user, 'updateItem', weekId, cur.id, title);
        return { ok: true, item: itemFromRow_(row), week: getWeek_(weekId) };
      }
    }
    return { ok: false, error: 'NOT_FOUND', message: '항목을 찾을 수 없습니다(이미 삭제되었을 수 있어요).' };
  }

  var maxOrder = 0;
  for (var j = 0; j < data.length; j++) {
    if (str_(data[j][0]) === weekId) maxOrder = Math.max(maxOrder, Number(data[j][3]) || 0);
  }
  var id = Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  var newRow = [weekId, id, it.side, maxOrder + 1, clip_(it.author, 'author'), title, body, result, now, now, user];
  sh.appendRow(newRow);
  touchWeek_(weekId);
  log_(user, 'addItem', weekId, id, title);
  return { ok: true, item: itemFromRow_(newRow), week: getWeek_(weekId) };
}

function deleteItem_(req) {
  var weekId = checkWeekId_(req.weekId);
  var ew = ensureWeek_(weekId);
  assertOpen_(ew.week);
  var sh = sheet_(SHEET_ITEMS, ITEM_HEADERS);
  var data = rows_(sh, ITEM_HEADERS.length);
  for (var i = 0; i < data.length; i++) {
    if (str_(data[i][0]) === weekId && str_(data[i][1]) === String(req.itemId)) {
      sh.deleteRow(i + 2);
      touchWeek_(weekId);
      log_(req.user, 'deleteItem', weekId, req.itemId, str_(data[i][5]));
      return { ok: true, week: getWeek_(weekId) };
    }
  }
  return { ok: true, week: getWeek_(weekId) };
}

// dir: -1(위로) / 1(아래로) — 같은 쪽(주간 보고/주간 회의 안건) 안에서만 순서를 바꿉니다.
function moveItem_(req) {
  var weekId = checkWeekId_(req.weekId);
  var ew = ensureWeek_(weekId);
  assertOpen_(ew.week);
  var sh = sheet_(SHEET_ITEMS, ITEM_HEADERS);
  var data = rows_(sh, ITEM_HEADERS.length);
  var mine = [];
  for (var i = 0; i < data.length; i++) {
    if (str_(data[i][0]) === weekId) mine.push({ idx: i, id: str_(data[i][1]), side: str_(data[i][2]), order: Number(data[i][3]) || 0 });
  }
  var cur = null;
  mine.forEach(function (m) { if (m.id === String(req.itemId)) cur = m; });
  if (!cur) return { ok: true, week: getWeek_(weekId) };
  var same = mine.filter(function (m) { return m.side === cur.side; }).sort(function (a, b) { return a.order - b.order; });
  var pos = same.indexOf(cur);
  var to = pos + (Number(req.dir) < 0 ? -1 : 1);
  if (to < 0 || to >= same.length) return { ok: true, week: getWeek_(weekId) };
  var other = same[to];
  sh.getRange(cur.idx + 2, 4).setValue(other.order);
  sh.getRange(other.idx + 2, 4).setValue(cur.order);
  touchWeek_(weekId);
  log_(req.user, 'moveItem', weekId, cur.id, String(req.dir));
  return { ok: true, week: getWeek_(weekId) };
}

function setStatus_(req) {
  var weekId = checkWeekId_(req.weekId);
  var status = req.status === 'final' ? 'final' : 'open';
  var ew = ensureWeek_(weekId);
  var w = ew.week;
  w.status = status;
  w.version = (w.version || 1) + 1;
  w.updatedAt = nowIso_();
  writeWeekRow_(w, ew.found);
  log_(req.user, 'setStatus', weekId, '', status);
  return { ok: true, week: getWeek_(weekId) };
}

// 지난 회의록 가져오기(관리용): 같은 주차가 있으면 덮어씁니다.
function importWeek_(req) {
  var src = req.week || {};
  var weekId = checkWeekId_(src.weekId || src.date);
  var f = findWeekRow_(weekId);
  var w = {
    weekId: weekId, date: weekId, time: clip_(src.time, 'time'), place: clip_(src.place, 'place'),
    attendees: (src.attendees || []).slice(0, 40).map(function (a) { return clip_(a, 'author'); }),
    scribe: clip_(src.scribe, 'scribe'), status: src.status === 'open' ? 'open' : 'final',
    version: 1, updatedAt: nowIso_()
  };
  writeWeekRow_(w, f.values ? f : null);

  var sh = sheet_(SHEET_ITEMS, ITEM_HEADERS);
  var data = rows_(sh, ITEM_HEADERS.length);
  for (var i = data.length - 1; i >= 0; i--) {
    if (str_(data[i][0]) === weekId) sh.deleteRow(i + 2);
  }
  var now = nowIso_();
  var order = 0;
  (src.items || []).forEach(function (it) {
    if (!SIDES[it.side]) return;
    order++;
    var id = Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    sh.appendRow([weekId, id, it.side, order, clip_(it.author, 'author'), clip_(it.title, 'title'),
      clip_(it.body, 'body'), clip_(it.result, 'result'), now, now, clip_(req.user, 'author')]);
  });
  log_(req.user, 'importWeek', weekId, '', String((src.items || []).length) + '건');
  return { ok: true, week: getWeek_(weekId) };
}

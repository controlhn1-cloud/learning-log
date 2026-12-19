/**
 * 주간 학습일지 — Google Apps Script 서버
 *
 * 데이터: 이 스크립트가 붙어 있는 구글 시트의 탭(학생, 일지, 사진, 공지, 설정)
 * 핀 번호: 같은 시트의 "핀번호" 탭 (A열 이름, B열 핀). 원장님만 시트를 열 수 있어요.
 * 사진: 원장님 구글 드라이브의 "주간 학습일지 사진" 폴더
 *
 * 처음 한 번: 편집기 위쪽에서 setup 함수를 골라 [실행]을 누르세요.
 */

const SHEETS = { students: '학생', logs: '일지', photos: '사진', notices: '공지', settings: '설정' };
const PIN_SHEET = '핀번호';
const TOKEN_HOURS = 6;          // 로그인 유지 시간
const MAX_FAILS = 5;            // 핀을 이만큼 틀리면
const LOCK_MINUTES = 5;         // 이 시간 동안 막아요

/* ---------- 시트 찾기 ----------
 * 시트에서 [확장 프로그램 → Apps Script]로 만들었으면 그 시트를 쓰고,
 * script.google.com에서 바로 만들었으면 setup이 "주간 학습일지" 시트를 새로 만들어요. */
function ss_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (!ss) ss = SpreadsheetApp.create('주간 학습일지');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

/* ---------- 웹 앱 ---------- */
/* ---------- 화면 자동 업데이트 ----------
 * 화면(Index.html)은 GitHub 저장소에서 읽어 와요. 저장소가 바뀌면 5분 안에 반영돼요.
 * 비공개 저장소면 스크립트 속성 GH_TOKEN 에 읽기 전용 토큰을 넣어 두세요.
 * GitHub를 못 읽으면 이 프로젝트 안의 Index 파일을 대신 보여줘요. */
const UI_RAW = 'https://raw.githubusercontent.com/controlhn1-cloud/learning-log/main/gas/Index.html';
const UI_API = 'https://api.github.com/repos/controlhn1-cloud/learning-log/contents/gas/Index.html?ref=main';
const UI_TTL = 300;

function fetchUi_() {
  const tok = PropertiesService.getScriptProperties().getProperty('GH_TOKEN');
  const res = tok
    ? UrlFetchApp.fetch(UI_API, { headers: { Accept: 'application/vnd.github.raw', Authorization: 'Bearer ' + tok }, muteHttpExceptions: true })
    : UrlFetchApp.fetch(UI_RAW + '?t=' + Date.now(), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('GitHub ' + res.getResponseCode());
  const html = res.getContentText('UTF-8');
  if (html.indexOf('google.script.run') < 0) throw new Error('GitHub에서 받은 내용이 화면 파일이 아니에요');
  return html;
}

function uiHtml_() {
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get('ui_n') || 0);
  if (n) {
    const keys = Array.from({ length: n }, (_, i) => 'ui_' + i);
    const parts = cache.getAll(keys);
    if (keys.every(k => parts[k] != null)) return keys.map(k => parts[k]).join('');
  }
  const html = fetchUi_();
  try {
    const chunks = {}, size = 25000;
    for (let i = 0; i * size < html.length; i++) chunks['ui_' + i] = html.slice(i * size, (i + 1) * size);
    chunks.ui_n = String(Object.keys(chunks).length);
    cache.putAll(chunks, UI_TTL);
  } catch (e) { console.warn('화면 캐시 저장 실패: ' + e); }
  return html;
}

/** 편집기에서 실행하면 GitHub의 최신 화면을 바로 반영해요(5분 기다리지 않고). */
function updateNow() {
  CacheService.getScriptCache().remove('ui_n');
  const html = uiHtml_();
  const m = html.match(/UI_VER='([^']+)'/);
  Logger.log('최신 화면을 불러왔어요 · 화면 버전 ' + (m ? m[1] : '?') + ' (' + html.length + '자)');
}

function doGet() {
  let out;
  try { out = HtmlService.createHtmlOutput(uiHtml_()); }
  catch (e) { console.warn('GitHub 화면을 못 읽어서 내장 화면을 써요: ' + e); out = HtmlService.createHtmlOutputFromFile('Index'); }
  return out
    .setTitle('주간 학습일지')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/* ---------- 처음 설정 ---------- */
function setup() {
  const ss = ss_();
  Object.keys(SHEETS).forEach(sheet_);
  let pin = ss.getSheetByName(PIN_SHEET);
  if (!pin) {
    pin = ss.insertSheet(PIN_SHEET, 0);
    const rows = [['이름', '핀번호'], ['원장', ''],
      ['선생님1', ''], ['선생님2', '']];
    pin.getRange(1, 1, rows.length, 2).setValues(rows);
    pin.getRange('B:B').setNumberFormat('@');   // 0으로 시작하는 핀도 그대로
    pin.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#1e7a62').setFontColor('#ffffff');
    pin.setFrozenRows(1);
    pin.setColumnWidth(1, 140);
    pin.getRange('D1').setValue('A열에 "원장"과 선생님 이름, B열에 숫자 4~6자리 핀을 적어요. 고친 뒤 선생님이 다시 로그인하면 바로 반영돼요.');
  }
  const sh = sheet_('settings');
  if (!findRow_(sh, 'main')) {
    writeDoc_('settings', 'main', { academy: 'OO학원', close: '궁금하신 점은 언제든 편하게 연락 주세요. 감사합니다.' });
  }
  photoFolder_();
  SpreadsheetApp.flush();
  const url = ss.getUrl();
  Logger.log('준비 완료! 아래 주소의 시트를 열어 "핀번호" 탭에 핀을 적어 주세요.\n' + url);
  return url;
}

/* ---------- 로그인 ---------- */
function publicInfo() {
  const s = readDoc_('settings', 'main') || {};
  return { academy: s.academy || '', teachers: Object.keys(pins_().teachers) };
}

function login(who, pin) {
  who = String(who || '');
  pin = String(pin || '').trim();
  const cache = CacheService.getScriptCache();
  const fk = 'fail_' + who;
  const fails = Number(cache.get(fk) || 0);
  if (fails >= MAX_FAILS) throw new Error(LOCK_MINUTES + '분 뒤에 다시 시도해 주세요 (핀을 ' + MAX_FAILS + '번 틀렸어요)');
  const p = pins_();
  const want = who === 'owner' ? p.owner : p.teachers[who];
  if (!want || !/^\d{4,6}$/.test(want)) throw new Error('핀 번호가 등록되지 않았어요. 원장님께 문의해 주세요');
  if (pin !== want) {
    cache.put(fk, String(fails + 1), LOCK_MINUTES * 60);
    throw new Error('핀 번호가 맞지 않아요 (' + (fails + 1) + '/' + MAX_FAILS + ')');
  }
  cache.remove(fk);
  const token = Utilities.getUuid();
  cache.put('tok_' + token, who, TOKEN_HOURS * 3600);
  return { token: token, role: who };
}

function logout(token) { CacheService.getScriptCache().remove('tok_' + token); return true; }

/* ---------- 데이터 ---------- */
function apiLoad(token) {
  const role = auth_(token);
  const out = { at: new Date().toISOString(), role: role, teachers: teacherList_() };
  const mine = role === 'owner' ? null : myStudents_(role);
  ['students', 'logs', 'photos', 'notices'].forEach(function (col) {
    const o = {};
    readAll_(col).forEach(function (r) { if (r.data && visible_(col, r.id, r.data, mine)) o[r.id] = r.data; });
    out[col] = o;
  });
  out.settings = readDoc_('settings', 'main') || {};
  return out;
}

function apiChanges(token, since) {
  const role = auth_(token);
  const mine = role === 'owner' ? null : myStudents_(role);
  const at = new Date().toISOString();
  const changes = [];
  ['students', 'logs', 'photos', 'notices', 'settings'].forEach(function (col) {
    readAll_(col).forEach(function (r) {
      if (r.updated > since && (!r.data || visible_(col, r.id, r.data, mine))) changes.push({ col: col, id: r.id, data: r.data });
    });
  });
  return { at: at, changes: changes, teachers: teacherList_() };
}

function apiPut(token, col, id, data) {
  const role = auth_(token);
  if (!SHEETS[col]) throw new Error('알 수 없는 저장 위치예요');
  if (role !== 'owner') {
    if (col === 'settings' || col === 'notices' || col === 'students') throw new Error('원장님만 바꿀 수 있어요');
    const mine = myStudents_(role);
    if (!mine[data.sid]) throw new Error('담당 학생의 기록만 저장할 수 있어요');
    if (col === 'logs') {
      const old = readDoc_('logs', id);
      if ((old && old.status >= 3) || data.status >= 3) throw new Error('승인과 발송완료는 원장님만 할 수 있어요');
    }
  }
  if (col === 'settings') { delete data.teachers; id = 'main'; }
  return { updated: writeDoc_(col, id, data) };
}

function apiDel(token, col, id) {
  const role = auth_(token);
  if (!SHEETS[col]) throw new Error('알 수 없는 저장 위치예요');
  if (role !== 'owner') {
    if (col !== 'logs') throw new Error('원장님만 지울 수 있어요');
    const old = readDoc_('logs', id);
    if (!old || !myStudents_(role)[old.sid] || old.status >= 3) throw new Error('지울 수 없는 일지예요');
  }
  return { updated: writeDoc_(col, id, null) };
}

/* ---------- 사진 (구글 드라이브) ---------- */
function apiUploadPhoto(token, sid, dataUrl, name) {
  const role = auth_(token);
  if (role !== 'owner' && !myStudents_(role)[sid]) throw new Error('담당 학생의 사진만 올릴 수 있어요');
  const m = String(dataUrl).match(/^data:(image\/[a-z0-9.+-]+);base64,(.+)$/i);
  if (!m) throw new Error('사진 파일만 올릴 수 있어요');
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], (name || 'photo') + '.jpg');
  const f = photoFolder_().createFile(blob);
  return { id: f.getId() };
}

function apiGetPhoto(token, id) {
  auth_(token);
  const f = DriveApp.getFileById(id);
  if (!inFolder_(f)) throw new Error('사진을 찾을 수 없어요');
  const b = f.getBlob();
  return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
}

function apiDeletePhoto(token, id) {
  auth_(token);
  const f = DriveApp.getFileById(id);
  if (inFolder_(f)) f.setTrashed(true);
  return true;
}

/* ---------- 내부 ---------- */
function auth_(token) {
  const cache = CacheService.getScriptCache();
  const who = token && cache.get('tok_' + token);
  if (!who) throw new Error('로그인이 필요해요');
  const p = pins_();
  if (who !== 'owner' && !p.teachers[who]) throw new Error('로그인이 필요해요');
  cache.put('tok_' + token, who, TOKEN_HOURS * 3600);
  return who;
}

function pins_() {
  const sh = ss_().getSheetByName(PIN_SHEET);
  const out = { owner: '', teachers: {} };
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(function (r) {
    const name = String(r[0]).replace(/\s+/g, '').replace(/선생님$/, '');
    const pin = String(r[1]).replace(/[^0-9]/g, '');
    if (!name) return;
    if (/^원장/.test(name)) out.owner = pin;
    else if (/^\d{4,6}$/.test(pin)) out.teachers[name] = pin;
  });
  return out;
}

function teacherList_() {
  return Object.keys(pins_().teachers).map(function (n) { return { id: n, name: n, pin: true }; });
}

function myStudents_(teacher) {
  const o = {};
  readAll_('students').forEach(function (r) { if (r.data && r.data.teacher === teacher) o[r.id] = true; });
  return o;
}

function visible_(col, id, data, mine) {
  if (!mine) return true;
  if (col === 'students') return !!mine[id];
  if (col === 'logs' || col === 'photos') return !!mine[data.sid];
  return true;
}

function sheet_(col) {
  const ss = ss_();
  let sh = ss.getSheetByName(SHEETS[col]);
  if (!sh) {
    sh = ss.insertSheet(SHEETS[col]);
    sh.getRange(1, 1, 1, 3).setValues([['id', 'data', 'updated']]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:C').setNumberFormat('@');
  }
  return sh;
}

function readAll_(col) {
  const sh = sheet_(col);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 3).getValues().map(function (r) {
    let data = null;
    if (r[1]) { try { data = JSON.parse(r[1]); } catch (e) { data = null; } }
    return { id: String(r[0]), data: data, updated: String(r[2]) };
  });
}

function findRow_(sh, id) {
  const f = sh.getRange('A:A').createTextFinder(String(id)).matchEntireCell(true).findNext();
  return f ? f.getRow() : 0;
}

function readDoc_(col, id) {
  const sh = sheet_(col);
  const row = findRow_(sh, id);
  if (!row) return null;
  const v = sh.getRange(row, 2).getValue();
  try { return v ? JSON.parse(v) : null; } catch (e) { return null; }
}

function writeDoc_(col, id, data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_(col);
    const updated = new Date().toISOString();
    const row = findRow_(sh, id);
    const vals = [[String(id), data ? JSON.stringify(data) : '', updated]];
    if (row) sh.getRange(row, 1, 1, 3).setValues(vals);
    else sh.appendRow(vals[0]);
    return updated;
  } finally {
    lock.releaseLock();
  }
}

function photoFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('PHOTO_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('주간 학습일지 사진');
  props.setProperty('PHOTO_FOLDER', f.getId());
  return f;
}

function inFolder_(file) {
  const id = PropertiesService.getScriptProperties().getProperty('PHOTO_FOLDER');
  const ps = file.getParents();
  while (ps.hasNext()) if (ps.next().getId() === id) return true;
  return false;
}

/** 편집기에서 실행: 웹앱이 실제로 읽는 시트 주소와 핀번호 탭 상태를 보여줘요(핀 숫자는 안 보여줘요). */
function checkPins() {
  const ss = ss_();
  Logger.log('웹앱이 쓰는 시트: ' + ss.getName() + '\n' + ss.getUrl());
  const sh = ss.getSheetByName(PIN_SHEET);
  if (!sh) { Logger.log('이 시트에 "' + PIN_SHEET + '" 탭이 없어요. 탭 이름을 확인해 주세요.'); return; }
  const rows = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues();
  rows.forEach(function (r, i) {
    const pin = String(r[1]).replace(/[^0-9]/g, '');
    if (!String(r[0]).trim() && !pin) return;
    Logger.log((i + 2) + '번째 줄: "' + r[0] + '" · 핀 ' + pin.length + '자리' + (/^\d{4,6}$/.test(pin) ? ' (정상)' : ' (4~6자리 숫자가 아니에요)'));
  });
  const p = pins_();
  Logger.log(p.owner ? '원장 핀: 찾았어요 (' + p.owner.length + '자리)' : '원장 핀: 못 찾았어요. A열에 "원장"이라고 적어 주세요.');
  Logger.log('선생님: ' + (Object.keys(p.teachers).join(', ') || '없음'));
}

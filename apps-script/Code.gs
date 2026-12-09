/**
 * 브레인명상클래스 보고 도우미 - 온라인 저장 서버 (Google Apps Script)
 *
 * 전용 구글 계정의 구글 시트에 붙여 쓰는 코드입니다.
 *  - 기록(일보고·주보고·월보고·연보고·설정): 이 시트의 'data' 탭
 *  - 사진: 구글 드라이브 '브레인명상클래스_사진' 폴더
 *  - 사람이 보기 쉬운 일보고 표: '일보고' 탭 (자동으로 채워짐)
 *
 * ▼ 아래 PIN은 '관리자 PIN'입니다. 원하는 비밀번호로 바꾼 뒤 저장하세요. (관리자만 사용)
 *
 * 권한 나누기: 시트의 '권한' 탭(자동 생성)에서 바로 바꿀 수 있습니다. 코드를 다시 배포할 필요 없습니다.
 *  - 보고자 PIN : 입력·수정 가능. 이달 보고자에게만 알려 주고, 보고자가 바뀌면 새 번호로 바꾸세요.
 *  - 열람 PIN   : 보기만 가능(수정 불가). 모니터링하는 분께 알려 주세요.
 */
const PIN = '여기에-비밀번호-입력';
const FOLDER_NAME = '브레인명상클래스_사진';

function doGet() {
  return out_({ ok: true, msg: '브레인명상클래스 보고 도우미 서버가 동작 중입니다.' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, err: 'bad_request' }); }
  if (!PIN || PIN === '여기에-비밀번호-입력') return out_({ ok: false, err: 'pin_not_set' });
  const role = role_(req.pin);
  if (!role) return out_({ ok: false, err: 'pin' });
  const write = req.op === 'putMany' || req.op === 'putPhoto';
  if (write && role === 'viewer') return out_({ ok: false, err: 'readonly' });
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    switch (req.op) {
      case 'list': { const r = list_(); r.role = role; return out_(r); }
      case 'putMany': return out_(putMany_(req.docs || {}));
      case 'putPhoto': return out_(putPhoto_(String(req.key || ''), req.data || null, Number(req.t) || Date.now()));
      case 'getPhotos': return out_(getPhotos_(req.keys || []));
      default: return out_({ ok: false, err: 'op' });
    }
  } catch (err) {
    return out_({ ok: false, err: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

// PIN → 'admin' | 'writer' | 'viewer' | ''
function role_(pin) {
  pin = String(pin == null ? '' : pin).trim();
  if (!pin) return '';
  const v = permSheet_().getRange('B2:B3').getDisplayValues();   // '권한' 탭이 없으면 만듦
  if (pin === String(PIN).trim()) return 'admin';
  const rep = String(v[0][0]).trim(), view = String(v[1][0]).trim();
  if (rep && pin === rep) return 'writer';
  if (view && pin === view) return 'viewer';
  return '';
}

function permSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('권한');
  if (!sh) {
    sh = ss.insertSheet('권한');
    sh.getRange('B2:B3').setNumberFormat('@');
    sh.getRange(1, 1, 3, 3).setValues([
      ['구분', 'PIN', '설명'],
      ['보고자 PIN', '', '입력·수정 가능. 이달 보고자에게만 알려 주세요. 보고자가 바뀌면 새 번호로 바꾸세요.'],
      ['열람 PIN', '', '보기만 가능(수정 불가). 모니터링하는 분께 알려 주세요.']
    ]);
    sh.setFrozenRows(1); sh.setColumnWidth(3, 520);
  }
  return sh;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(name, header) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); }
  sh.getRange('A:A').setNumberFormat('@');   // 날짜 글자가 날짜 형식으로 바뀌지 않게
  return sh;
}

// 시트가 날짜로 바꿔 버린 칸도 'yyyy-MM-dd' 글자로 되돌려 읽음
function keyOf_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}

// 'photos'·'일보고' 탭: 날짜로 바뀐 칸을 글자로 고치고, 같은 날짜가 여러 줄이면 최신 1줄만 남김
function tidy_(sh, tCol, fileCol) {
  const last = sh.getLastRow();
  if (last < 2) return;
  const width = sh.getLastColumn();
  const rows = sh.getRange(2, 1, last - 1, width).getValues();
  const best = {}, drop = [];
  let fixed = false;
  rows.forEach((r, i) => {
    const k = keyOf_(r[0]);
    if (!k) return;
    if (!(typeof r[0] === 'string')) fixed = true;
    r[0] = k;
    const t = tCol ? (Number(r[tCol - 1]) || 0) : i;
    if (best[k] == null) { best[k] = i; return; }
    const j = best[k], tj = tCol ? (Number(rows[j][tCol - 1]) || 0) : j;
    if (t >= tj) { drop.push(j); best[k] = i; } else drop.push(i);
  });
  if (!fixed && !drop.length) return;
  if (fileCol) drop.forEach(i => {
    const keepId = rows[best[rows[i][0]]][fileCol - 1], id = rows[i][fileCol - 1];
    if (id && id !== keepId) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} }
  });
  const dropSet = {}; drop.forEach(i => dropSet[i] = 1);
  const keep = rows.filter((r, i) => !dropSet[i] && r[0]);
  sh.getRange(2, 1, last - 1, width).clearContent();
  if (keep.length) sh.getRange(2, 1, keep.length, width).setValues(keep);
}

function rowMap_(sh) {
  const last = sh.getLastRow();
  const map = {};
  if (last < 2) return map;
  const keys = sh.getRange(2, 1, last - 1, 1).getValues();
  keys.forEach((r, i) => { const k = keyOf_(r[0]); if (k) map[k] = i + 2; });
  return map;
}

function list_() {
  const docs = {};
  const sh = sheet_('data', ['key', 'json', 't']);
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(r => {
      if (!r[0]) return;
      let v = null;  // data 탭 키는 'd-…' 형태라 날짜로 바뀌지 않음
      if (r[1] !== '' && r[1] != null) { try { v = JSON.parse(r[1]); } catch (e) { v = null; } }
      docs[String(r[0])] = { v: v, t: Number(r[2]) || 0 };
    });
  }
  const photos = {};
  const ps = sheet_('photos', ['key', 'fileId', 't']);
  tidy_(ps, 3, 2);
  tidy_(sheet_('일보고', ['날짜', '트레이너', '프로그램', '진행 내용', '지도자', '지도자 수', '교직원', '교직원 수', '결과·반응', '특이사항', '다음 계획']), 0, 0);
  if (ps.getLastRow() > 1) {
    ps.getRange(2, 1, ps.getLastRow() - 1, 3).getValues().forEach(r => {
      const k = keyOf_(r[0]);
      if (k) photos[k] = { has: !!r[1], t: Number(r[2]) || 0 };
    });
  }
  return { ok: true, docs: docs, photos: photos };
}

function putMany_(docs) {
  const sh = sheet_('data', ['key', 'json', 't']);
  const map = rowMap_(sh);
  const tCol = sh.getLastRow() > 1 ? sh.getRange(2, 3, sh.getLastRow() - 1, 1).getValues() : [];
  const appendRows = [];
  let saved = 0, skipped = 0;
  Object.keys(docs).forEach(key => {
    const d = docs[key] || {};
    const t = Number(d.t) || Date.now();
    const json = d.v == null ? '' : JSON.stringify(d.v);
    if (json.length > 49000) throw new Error('too_large:' + key);
    const row = map[key];
    if (row) {
      const cur = Number(tCol[row - 2] && tCol[row - 2][0]) || 0;
      if (cur > t) { skipped++; return; }        // 서버 쪽이 더 최신이면 유지
      sh.getRange(row, 2, 1, 2).setValues([[json, t]]);
    } else {
      appendRows.push([key, json, t]);
    }
    if (key.indexOf('d-') === 0) entrySheet_(key.slice(2), d.v);
    saved++;
  });
  if (appendRows.length) sh.getRange(sh.getLastRow() + 1, 1, appendRows.length, 3).setValues(appendRows);
  return { ok: true, saved: saved, skipped: skipped };
}

// 사람이 보기 쉬운 '일보고' 탭
function entrySheet_(date, e) {
  const sh = sheet_('일보고', ['날짜', '트레이너', '프로그램', '진행 내용', '지도자', '지도자 수', '교직원', '교직원 수', '결과·반응', '특이사항', '다음 계획']);
  const map = rowMap_(sh);
  if (!e) { if (map[date]) sh.deleteRow(map[date]); return; }
  const leaders = (e.leaderNames || []);
  const staff = (e.staff || []);
  const row = [date, e.trainer || '', (e.programs || []).join(', '), e.detail || '', leaders.join(', '),
    leaders.length + (Number(e.leaderExtra) || 0) + (Number(e.leaders) || 0), staff.join(', '), staff.length + (Number(e.extra) || 0),
    e.good || '', e.issue || '', e.next || ''];
  if (map[date]) sh.getRange(map[date], 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

function putPhoto_(key, dataUrl, t) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(key)) return { ok: false, err: 'key' };
  const ps = sheet_('photos', ['key', 'fileId', 't']);
  const map = rowMap_(ps);
  const row = map[key];
  if (row) {
    const cur = ps.getRange(row, 2, 1, 2).getValues()[0];
    if ((Number(cur[1]) || 0) > t) return { ok: true, skipped: true };
    if (cur[0]) { try { DriveApp.getFileById(cur[0]).setTrashed(true); } catch (e) {} }
  }
  let fileId = '';
  if (dataUrl) {
    const m = String(dataUrl).match(/^data:(image\/[a-z+]+);base64,(.+)$/);
    if (!m) return { ok: false, err: 'image' };
    const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], key + '.jpg');
    fileId = folder_().createFile(blob).getId();
  }
  if (row) ps.getRange(row, 2, 1, 2).setValues([[fileId, t]]);
  else ps.appendRow([key, fileId, t]);
  return { ok: true };
}

function getPhotos_(keys) {
  const ps = sheet_('photos', ['key', 'fileId', 't']);
  const map = rowMap_(ps);
  const photos = {};
  keys.slice(0, 8).forEach(k => {
    const row = map[k]; if (!row) return;
    const fid = ps.getRange(row, 2).getValue(); if (!fid) return;
    try {
      const b = DriveApp.getFileById(fid).getBlob();
      photos[k] = 'data:' + (b.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(b.getBytes());
    } catch (e) {}
  });
  return { ok: true, photos: photos };
}

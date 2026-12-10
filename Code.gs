/**
 * 복호두 디자인 게시판 v2 - Apps Script (Code.gs)
 *
 * - /exec 주소로 열면 게시판 화면(Index.html)을 보여줍니다.
 * - GitHub Pages 화면에서는 doPost 로 데이터만 주고받습니다.
 * - 기존 '디자인게시판' / '댓글' 시트, 첨부 폴더를 그대로 사용합니다.
 * - 컬럼은 "헤더 이름"으로 찾습니다. 시트에서 열 순서를 바꿔도 됩니다.
 * - v2 추가: '제작이력' 열(명함 기존 제작 여부, Y/빈칸) — 없으면 자동으로 맨 끝에 생깁니다.
 */

const SHEET_NAME = '디자인게시판';
const DRIVE_FOLDER_NAME = '복호두_디자인게시판_첨부파일';
const COMMENT_SHEET_NAME = '댓글';
const TZ = 'Asia/Seoul';

const APPROVER_NAMES = {
  step1: '이대호 부장님',
  step2: '윤학용 본부장님',
  step3: '디자인팀',
  step4: '담당자',
  step5: '발주 담당자'
};

const COLUMNS = [
  '요청ID', '매장명', '카테고리', '내용', '수량', '확약서유무', '신청일', '작업완료일',
  '상태', '첨부파일', '1차결재', '1차일시', '2차결재', '2차일시',
  '3차확인', '3차일시', '4차확인', '4차일시', '5차완료', '5차일시', '보류사유', '작성자', '알림확인',
  '제작이력'
];

// 화면에서 수정할 수 있는 칸 (화면 필드명 → 시트 헤더)
const EDITABLE = {
  store: '매장명', category: '카테고리', content: '내용', qty: '수량',
  confirm: '확약서유무', made: '제작이력'
};

// ── 진입점 ────────────────────────────────────
function doGet(e) {
  if (e && e.parameter && e.parameter.ping) return json_({ success: true, message: '디자인 게시판 API 동작 중' });
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('디자인 게시판')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); }
  catch (err) { return json_({ success: false, error: '잘못된 요청 형식' }); }
  return json_(handle_(p));
}

// /exec 화면(google.script.run)에서 부르는 함수
function apiCall(payloadStr) {
  let p;
  try { p = JSON.parse(payloadStr); }
  catch (err) { return JSON.stringify({ success: false, error: '잘못된 요청 형식' }); }
  return JSON.stringify(handle_(p));
}

function handle_(p) {
  try {
    switch (p.action) {
      case 'list':          return { success: true, rows: getRequests_(), approvers: APPROVER_NAMES, serverTime: Date.now() };
      case 'create':        return createRequest_(p.row || {}, p.files || []);
      case 'update':        return withLock_(() => updateRequest_(p.id, p.fields || {}));
      case 'approve':       return approveStep_(p.id, Number(p.step), p.files || []);
      case 'addFiles':      return addFiles_(p.id, p.files || [], 'extra');
      case 'hold':          return withLock_(() => setHold_(p.id, p.reason));
      case 'resume':        return withLock_(() => setStatus_(p.id, '진행중'));
      case 'delete':        return withLock_(() => deleteRequest_(p.id));
      case 'dismissAlert':  return withLock_(() => dismissAlert_(p.id));
      case 'dismissAll':    return withLock_(() => dismissAll_());
      case 'addComment':    return withLock_(() => addComment_(p.requestId, p.name, p.content));
      case 'editComment':   return withLock_(() => editComment_(p.commentId, p.content));
      case 'deleteComment': return withLock_(() => deleteComment_(p.commentId));
      default:              return { success: false, error: '알 수 없는 action: ' + p.action };
    }
  } catch (err) {
    return { success: false, error: String(err && err.message || err) };
  }
}

// ── 시트 ──────────────────────────────────────
function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(COLUMNS);
    sheet.setFrozenRows(1);
    return sheet;
  }
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const header = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const missing = COLUMNS.filter(c => header.indexOf(c) === -1);
  if (missing.length) sheet.getRange(1, header.length + 1, 1, missing.length).setValues([missing]);
  return sheet;
}

function getColMap_(sheet) {
  const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const map = {};
  header.forEach((name, i) => { const k = String(name).trim(); if (k) map[k] = i + 1; });
  return map;
}

function findRow_(sheet, map, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2 || !id) return -1;
  const hit = sheet.getRange(2, map['요청ID'], lastRow - 1, 1)
    .createTextFinder(String(id)).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : -1;
}

function getFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const it = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(DRIVE_FOLDER_NAME);
  props.setProperty('FOLDER_ID', folder.getId());
  return folder;
}

function generateId_(sheet, map) {
  const prefix = 'D-' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd') + '-';
  const lastRow = sheet.getLastRow();
  let maxNum = 0;
  if (lastRow >= 2) {
    sheet.getRange(2, map['요청ID'], lastRow - 1, 1).getValues().forEach(r => {
      const s = String(r[0]);
      if (s.indexOf(prefix) === 0) {
        const n = parseInt(s.substring(prefix.length), 10);
        if (!isNaN(n) && n > maxNum) maxNum = n;
      }
    });
  }
  return prefix + String(maxNum + 1).padStart(3, '0');
}

function fmt_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm');
  return String(v);
}

function parseFiles_(v) {
  if (!v) return [];
  try { const a = JSON.parse(v); return Array.isArray(a) ? a : []; } catch (e) { return []; }
}

function rowToObj_(r, map, comments) {
  const g = h => map[h] ? r[map[h] - 1] : '';
  const id = String(g('요청ID'));
  return {
    id: id,
    store: String(g('매장명') || ''),
    category: String(g('카테고리') || ''),
    content: String(g('내용') || ''),
    qty: String(g('수량') === 0 ? '0' : (g('수량') || '')),
    confirm: String(g('확약서유무') || ''),
    made: String(g('제작이력') || '') === 'Y',
    applyDate: fmt_(g('신청일')),
    doneDate: fmt_(g('작업완료일')),
    status: String(g('상태') || '진행중'),
    files: parseFiles_(g('첨부파일')),
    step1: String(g('1차결재') || '미승인'),  step1At: fmt_(g('1차일시')),
    step2: String(g('2차결재') || '미승인'),  step2At: fmt_(g('2차일시')),
    step3: String(g('3차확인') || '미확인'),  step3At: fmt_(g('3차일시')),
    step4: String(g('4차확인') || '미확인'),  step4At: fmt_(g('4차일시')),
    step5: String(g('5차완료') || '미완료'),  step5At: fmt_(g('5차일시')),
    holdReason: String(g('보류사유') || ''),
    writer: String(g('작성자') || ''),
    alertRead: String(g('알림확인') || 'N'),
    comments: comments || []
  };
}

function getRequests_() {
  const sheet = getSheet_();
  const map = getColMap_(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  const cm = getAllCommentsGrouped_();
  const rows = [];
  data.forEach(r => {
    const id = r[map['요청ID'] - 1];
    if (!id) return;
    rows.push(rowToObj_(r, map, cm[String(id)]));
  });
  return rows.reverse();
}

function readRow_(sheet, map, rn) {
  const r = sheet.getRange(rn, 1, 1, sheet.getLastColumn()).getValues()[0];
  const id = String(r[map['요청ID'] - 1]);
  return rowToObj_(r, map, getAllCommentsGrouped_()[id]);
}

// ── 파일 저장 ─────────────────────────────────
function saveFiles_(files, stage) {
  if (!files || !files.length) return [];
  const folder = getFolder_();
  return files.map(f => {
    const blob = Utilities.newBlob(Utilities.base64Decode(f.data), f.mimeType || 'application/octet-stream', f.name || 'file');
    const file = folder.createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    const fileId = file.getId();
    const mime = file.getMimeType();
    const isImage = mime.indexOf('image/') === 0;
    const meta = {
      name: f.name, url: file.getUrl(), fileId: fileId,
      thumbUrl: isImage ? 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w400' : '',
      mimeType: mime, isImage: isImage
    };
    if (stage) meta.stage = stage;
    return meta;
  });
}

function appendFiles_(sheet, map, rn, metas) {
  if (!metas.length) return;
  const cell = sheet.getRange(rn, map['첨부파일']);
  const files = parseFiles_(cell.getValue()).concat(metas);
  cell.setValue(JSON.stringify(files));
}

// ── 등록 / 수정 ───────────────────────────────
function createRequest_(row, files) {
  if (!String(row.store || '').trim() || !String(row.content || '').trim()) throw new Error('매장명과 내용을 입력해주세요');
  const metas = saveFiles_(files, null);   // 업로드는 잠금 밖에서
  return withLock_(() => {
    const sheet = getSheet_();
    const map = getColMap_(sheet);
    const id = generateId_(sheet, map);
    const arr = new Array(sheet.getLastColumn()).fill('');
    const set = (h, v) => { if (map[h]) arr[map[h] - 1] = v; };
    set('요청ID', id);
    set('매장명', String(row.store).trim());
    set('카테고리', row.category || '');
    set('내용', String(row.content).trim());
    set('수량', row.qty || '');
    set('확약서유무', row.confirm || '');
    set('제작이력', row.made ? 'Y' : '');
    set('신청일', new Date());
    set('상태', '진행중');
    set('첨부파일', JSON.stringify(metas));
    set('1차결재', '미승인'); set('2차결재', '미승인');
    set('3차확인', '미확인'); set('4차확인', '미확인'); set('5차완료', '미완료');
    set('작성자', row.writer || '');
    set('알림확인', 'N');
    sheet.appendRow(arr);
    return { success: true, id: id, row: readRow_(sheet, map, sheet.getLastRow()) };
  });
}

function updateRequest_(id, fields) {
  const sheet = getSheet_();
  const map = getColMap_(sheet);
  const rn = findRow_(sheet, map, id);
  if (rn < 0) throw new Error('요청을 찾을 수 없습니다 (다른 사람이 삭제했을 수 있어요)');
  Object.keys(EDITABLE).forEach(k => {
    if (!Object.prototype.hasOwnProperty.call(fields, k)) return;
    let v = fields[k];
    if (k === 'made') v = v ? 'Y' : '';
    if ((k === 'store' || k === 'content') && !String(v || '').trim()) throw new Error((k === 'store' ? '매장명' : '내용') + '은 비워둘 수 없어요');
    sheet.getRange(rn, map[EDITABLE[k]]).setValue(v == null ? '' : v);
  });
  return { success: true, row: readRow_(sheet, map, rn) };
}

function addFiles_(id, files, stage) {
  if (!files.length) throw new Error('첨부할 파일이 없습니다');
  const metas = saveFiles_(files, stage);
  return withLock_(() => {
    const sheet = getSheet_();
    const map = getColMap_(sheet);
    const rn = findRow_(sheet, map, id);
    if (rn < 0) throw new Error('요청을 찾을 수 없습니다');
    appendFiles_(sheet, map, rn, metas);
    return { success: true, row: readRow_(sheet, map, rn) };
  });
}

// ── 결재 ──────────────────────────────────────
function approveStep_(id, step, files) {
  const metas = (step === 3 && files.length) ? saveFiles_(files, 'design') : [];
  return withLock_(() => {
    const sheet = getSheet_();
    const map = getColMap_(sheet);
    const rn = findRow_(sheet, map, id);
    if (rn < 0) throw new Error('요청을 찾을 수 없습니다');
    const v = h => sheet.getRange(rn, map[h]).getValue();
    if (v('상태') === '보류') throw new Error('보류 중인 요청입니다. 보류를 해제한 뒤 처리해주세요');
    if (step === 2 && v('1차결재') !== '승인') throw new Error('1차 결재가 먼저 완료되어야 합니다');
    if (step === 3 && v('2차결재') !== '승인') throw new Error('2차 결재가 먼저 완료되어야 합니다');
    if (step === 4 && v('3차확인') !== '확인완료') throw new Error('3차 확인이 먼저 완료되어야 합니다');
    if (step === 5 && v('4차확인') !== '확인완료') throw new Error('4차 확인이 먼저 완료되어야 합니다');

    appendFiles_(sheet, map, rn, metas);
    const now = new Date();
    const set = (h, val) => sheet.getRange(rn, map[h]).setValue(val);
    if (step === 1) { set('1차결재', '승인'); set('1차일시', now); }
    else if (step === 2) { set('2차결재', '승인'); set('2차일시', now); }
    else if (step === 3) { set('3차확인', '확인완료'); set('3차일시', now); }
    else if (step === 4) { set('4차확인', '확인완료'); set('4차일시', now); }
    else if (step === 5) { set('5차완료', '발주완료'); set('5차일시', now); set('상태', '완료'); set('작업완료일', now); }
    else throw new Error('잘못된 단계');
    return { success: true, row: readRow_(sheet, map, rn) };
  });
}

function setHold_(id, reason) {
  if (!String(reason || '').trim()) throw new Error('보류 사유를 입력해주세요');
  const sheet = getSheet_();
  const map = getColMap_(sheet);
  const rn = findRow_(sheet, map, id);
  if (rn < 0) throw new Error('요청을 찾을 수 없습니다');
  sheet.getRange(rn, map['상태']).setValue('보류');
  sheet.getRange(rn, map['보류사유']).setValue(String(reason).trim());
  return { success: true, row: readRow_(sheet, map, rn) };
}

function setStatus_(id, status) {
  const sheet = getSheet_();
  const map = getColMap_(sheet);
  const rn = findRow_(sheet, map, id);
  if (rn < 0) throw new Error('요청을 찾을 수 없습니다');
  sheet.getRange(rn, map['상태']).setValue(status);
  return { success: true, row: readRow_(sheet, map, rn) };
}

function deleteRequest_(id) {
  const sheet = getSheet_();
  const map = getColMap_(sheet);
  const rn = findRow_(sheet, map, id);
  if (rn < 0) return { success: true };
  parseFiles_(sheet.getRange(rn, map['첨부파일']).getValue()).forEach(f => {
    const fid = f.fileId || ((f.url || '').match(/[-\w]{25,}/) || [])[0];
    if (fid) { try { DriveApp.getFileById(fid).setTrashed(true); } catch (e) {} }
  });
  sheet.deleteRow(rn);
  return { success: true };
}

// ── 알림 ──────────────────────────────────────
function dismissAlert_(id) {
  const sheet = getSheet_();
  const map = getColMap_(sheet);
  const rn = findRow_(sheet, map, id);
  if (rn > 0) sheet.getRange(rn, map['알림확인']).setValue('Y');
  return { success: true };
}

function dismissAll_() {
  const sheet = getSheet_();
  const map = getColMap_(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: true };
  const range = sheet.getRange(2, map['알림확인'], lastRow - 1, 1);
  range.setValues(range.getValues().map(() => ['Y']));
  return { success: true };
}

// ── 댓글 (A=댓글ID, B=요청ID, C=작성자, D=내용, E=등록일시, F=수정일시) ──
function getCommentSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(COMMENT_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(COMMENT_SHEET_NAME);
    sheet.appendRow(['댓글ID', '요청ID', '작성자', '내용', '등록일시', '수정일시']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getAllCommentsGrouped_() {
  const sheet = getCommentSheet_();
  const lastRow = sheet.getLastRow();
  const grouped = {};
  if (lastRow < 2) return grouped;
  sheet.getRange(2, 1, lastRow - 1, 6).getValues().forEach(row => {
    if (!row[0]) return;
    const rid = String(row[1]);
    (grouped[rid] = grouped[rid] || []).push({
      id: String(row[0]), name: String(row[2] || ''), content: String(row[3] || ''),
      date: fmt_(row[4]), editedAt: row[5] ? fmt_(row[5]) : ''
    });
  });
  Object.keys(grouped).forEach(k => grouped[k].sort((a, b) => a.date < b.date ? -1 : 1));
  return grouped;
}

function findCommentRow_(sheet, commentId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const hit = sheet.getRange(2, 1, lastRow - 1, 1).createTextFinder(String(commentId)).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : -1;
}

function addComment_(requestId, name, content) {
  name = String(name || '').trim(); content = String(content || '').trim();
  if (!requestId || !name || !content) throw new Error('이름과 내용을 입력해주세요');
  const id = Utilities.getUuid();
  const now = new Date();
  getCommentSheet_().appendRow([id, String(requestId), name, content, now, '']);
  return { success: true, comment: { id: id, name: name, content: content, date: fmt_(now), editedAt: '' } };
}

function editComment_(commentId, content) {
  content = String(content || '').trim();
  if (!content) throw new Error('내용을 입력해주세요');
  const sheet = getCommentSheet_();
  const rn = findCommentRow_(sheet, commentId);
  if (rn < 0) throw new Error('댓글을 찾을 수 없습니다');
  sheet.getRange(rn, 4).setValue(content);
  sheet.getRange(rn, 6).setValue(new Date());
  return { success: true };
}

function deleteComment_(commentId) {
  const sheet = getCommentSheet_();
  const rn = findCommentRow_(sheet, commentId);
  if (rn > 0) sheet.deleteRow(rn);
  return { success: true };
}

// ── 헬퍼 ──────────────────────────────────────
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

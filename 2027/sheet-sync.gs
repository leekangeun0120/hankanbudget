/** 한칸한칸 2027 → 구글 시트 연결 (이 시트의 1~12 월별 시트, B~G열: 날짜·대분류·중분류·내용·금액·비고) */
const START_ROW = 10;          // 월별 시트에서 기록이 시작되는 줄
const LOG = '_앱기록';          // 앱이 넣은 줄을 기억하는 시트 (지우지 마세요)

function doGet() {
  return out({ ok: true, ping: '연결됨', sheet: SpreadsheetApp.getActive().getName() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActive();
    let log = ss.getSheetByName(LOG);
    if (!log) { log = ss.insertSheet(LOG); log.appendRow(['id', '시트', '행', '내용', '금액', '보낸 때']); log.hideSheet(); }
    const res = (body.ops || []).map(op => {
      try { return Object.assign({ id: op.id, op: op.op, ok: true }, apply(ss, log, op)); }
      catch (err) { return { id: op.id, op: op.op, ok: false, msg: String(err.message || err) }; }
    });
    return out({ ok: true, res: res });
  } finally { lock.releaseLock(); }
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function findLog(log, id) {
  const n = log.getLastRow() - 1;
  if (n < 1) return null;
  const v = log.getRange(2, 1, n, 4).getValues();
  for (let i = 0; i < n; i++) if (String(v[i][0]) === String(id)) return { at: i + 2, sheet: String(v[i][1]), row: Number(v[i][2]), memo: String(v[i][3]) };
  return null;
}

function monthSheet(ss, d) {
  const m = Number(String(d).slice(5, 7));
  const sh = ss.getSheetByName(String(m));
  if (!sh) throw new Error(m + '월 시트가 없어요');
  return sh;
}

function freeRow(sh) {
  const last = Math.max(sh.getLastRow(), START_ROW);
  const v = sh.getRange(START_ROW, 2, last - START_ROW + 1, 5).getValues();
  for (let i = 0; i < v.length; i++) {
    if (String(v[i][0]).trim() === '종료 지점') { sh.insertRowBefore(START_ROW + i); return START_ROW + i; }
    if (v[i].every(x => x === '')) return START_ROW + i;
  }
  return last + 1;
}

function write(sh, r, op) {
  const p = op.d.split('-').map(Number);
  sh.getRange(r, 2, 1, 6).setValues([[new Date(p[0], p[1] - 1, p[2]), op.t, op.c, op.m, Number(op.a), op.note || '']]);
  sh.getRange(r, 2).setNumberFormat('yyyy-mm-dd');
}

function locate(ss, hit) {
  const sh = ss.getSheetByName(hit.sheet);
  if (!sh) return null;
  if (String(sh.getRange(hit.row, 5).getValue()) === hit.memo) return { sh: sh, row: hit.row };
  // 줄이 밀렸으면 내용으로 다시 찾기
  const last = sh.getLastRow();
  if (last < START_ROW) return null;
  const v = sh.getRange(START_ROW, 5, last - START_ROW + 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === hit.memo) return { sh: sh, row: START_ROW + i };
  return null;
}

function apply(ss, log, op) {
  const hit = findLog(log, op.id);
  if (op.op === 'delete') {
    if (!hit) return { msg: '이미 없음' };
    const at = locate(ss, hit);
    if (at) at.sh.getRange(at.row, 2, 1, 6).clearContent();
    log.deleteRow(hit.at);
    return {};
  }
  if (op.op === 'add' && hit) return { msg: '이미 있음' };
  if (hit) { // update
    const at = locate(ss, hit);
    const sh = monthSheet(ss, op.d);
    if (at && at.sh.getName() === sh.getName()) {
      write(sh, at.row, op);
      log.getRange(hit.at, 3, 1, 3).setValues([[at.row, op.m, op.a]]);
      return {};
    }
    if (at) at.sh.getRange(at.row, 2, 1, 6).clearContent();
    log.deleteRow(hit.at);
  }
  const sh = monthSheet(ss, op.d);
  const r = freeRow(sh);
  write(sh, r, op);
  log.appendRow([op.id, sh.getName(), r, op.m, op.a, new Date()]);
  return { row: r };
}

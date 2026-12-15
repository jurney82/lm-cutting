/**
 * 레일 절단 · 작업 요청서 — 공유 이력 저장소 (Google Apps Script)
 * 태광베어링 | lm-cutting 앱 v9.6+
 *
 * 설치: 구글 스프레드시트 > 확장 프로그램 > Apps Script 에 이 파일 내용을 통째로 붙여넣기
 *       > 배포 > 새 배포 > 유형: 웹 앱 / 다음 사용자 인증 정보로 실행: 나 / 액세스 권한: 모든 사용자
 *       > 배포 후 나오는 "웹 앱 URL"을 앱 이력 탭의 [공유 연결]에 붙여넣기
 * 매일 백업: 편집기 위쪽 함수 목록에서 setupDailyBackup 선택 > 실행 (한 번만)
 */

// 앱 비밀번호의 해시값 (앱과 같아야 함 — 바꾸지 마세요)
const KEY = 'cb7593a6adb4b6339f9b0d794acc8903819db9e7c57624a3f0961d085b231999';
const SHEET = 'DB';
const HEAD = ['id', '작업번호', '서버시각', '삭제', '발주처', '작업요청인', '발주일자', '요청납기', '주문요약', '진행', 'data'];
const STEPS = ['절단 레일 확인', '절단', '면취', '외주가공 출고', '외주가공 입고', '조립', '포장', '출하', '잔여 재고 입출'];
const BACKUP_KEEP = 30; // 백업 사본 보관 개수

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#e0f2fe');
    s.setFrozenRows(1);
    s.getRange('A:J').setNumberFormat('@'); // 글자 그대로 저장 (날짜 자동 변환 방지)
    s.setColumnWidth(11, 120);
  }
  return s;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function ymd_(iso) { return iso ? String(iso).slice(2).replace(/-/g, '.') : ''; }
function progress_(r) {
  const pg = r.progress || {};
  const done = STEPS.filter(s => pg[s] && (pg[s].date || pg[s].skip));
  const last = STEPS.filter(s => pg[s] && pg[s].date).pop();
  return done.length + '/' + STEPS.length + (last ? ' · ' + last : '');
}

// 읽기: ?key=...&since=서버시각(ms) → 그 이후 바뀐 기록
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.key !== KEY) return out_({ ok: false, error: '인증 실패' });
  if (p.ping) return out_({ ok: true, now: Date.now(), ping: true });
  const since = Number(p.since || 0);
  const v = sheet_().getDataRange().getValues();
  const records = [];
  for (let i = 1; i < v.length; i++) {
    if ((Number(v[i][2]) || 0) <= since) continue;
    try { records.push(JSON.parse(v[i][10])); } catch (x) {}
  }
  return out_({ ok: true, now: Date.now(), records: records });
}

// 쓰기: {key, records:[...]} — 기록 단위로 최신(ts) 것이 이김
function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, error: '형식 오류' }); }
  if (body.key !== KEY) return out_({ ok: false, error: '인증 실패' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sheet_();
    const v = s.getDataRange().getValues();
    const rowOf = {}, noOwner = {};
    for (let i = 1; i < v.length; i++) { rowOf[v[i][0]] = i + 1; if (v[i][1]) noOwner[v[i][1]] = v[i][0]; }
    const saved = [], skipped = [], renumbered = {};
    (body.records || []).forEach(r => {
      if (!r || !r.id) return;
      const row = rowOf[r.id];
      if (row) {
        let cur = {};
        try { cur = JSON.parse(s.getRange(row, 11).getValue()); } catch (x) {}
        if ((Number(cur.ts) || 0) > (Number(r.ts) || 0)) { skipped.push(r.id); return; }
        if (cur.no && cur.no !== r.no) r.no = cur.no; // 번호는 처음 정해진 것 유지
      } else if (r.no && noOwner[r.no] && noOwner[r.no] !== r.id) {
        // 다른 기기에서 같은 번호를 먼저 씀 → 다음 번호로
        const pre = r.no.split('-')[0] + '-';
        let mx = 0;
        Object.keys(noOwner).forEach(n => { if (n.indexOf(pre) === 0) mx = Math.max(mx, parseInt(n.slice(pre.length), 10) || 0); });
        r.no = pre + ('0' + (mx + 1)).slice(-2);
        renumbered[r.id] = r.no;
      }
      const info = r.info || {};
      const vals = [r.id, r.no || '', String(Date.now()), r.deleted ? 'Y' : '', info.customer || '', info.requester || '',
        ymd_(info.orderDate), ymd_(info.dueDate), r.sum || '', progress_(r), JSON.stringify(r)];
      if (row) s.getRange(row, 1, 1, HEAD.length).setValues([vals]);
      else { s.appendRow(vals); rowOf[r.id] = s.getLastRow(); }
      if (r.no) noOwner[r.no] = r.id;
      saved.push(r.id);
    });
    return out_({ ok: true, now: Date.now(), saved: saved, skipped: skipped, renumbered: renumbered });
  } finally {
    lock.releaseLock();
  }
}

// ── 매일 백업 (스프레드시트 사본, 최근 30개 보관) ──
function backupDaily() {
  const ss = SpreadsheetApp.getActive();
  const file = DriveApp.getFileById(ss.getId());
  const parents = file.getParents();
  const folder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const prefix = ss.getName() + '_백업_';
  file.makeCopy(prefix + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyMMdd'), folder);
  const olds = [];
  const it = folder.getFiles();
  while (it.hasNext()) { const f = it.next(); if (f.getName().indexOf(prefix) === 0) olds.push(f); }
  olds.sort((a, b) => b.getDateCreated() - a.getDateCreated());
  olds.slice(BACKUP_KEEP).forEach(f => f.setTrashed(true));
}
function setupDailyBackup() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'backupDaily').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('backupDaily').timeBased().everyDays(1).atHour(19).inTimezone('Asia/Seoul').create();
  backupDaily();
}

/**
 * 컬러링 코드 — 응답 모으기 + 강사 관리자 조회용 Google Apps Script
 *
 * 설치 방법 (한 번만)
 *  1. 구글 스프레드시트를 새로 만듭니다. (이름 예: 컬러링 코드 응답)
 *  2. 메뉴 [확장 프로그램] → [Apps Script] 를 엽니다.
 *  3. 편집기에 있던 내용을 모두 지우고, 이 파일 내용을 통째로 붙여 넣습니다.
 *  4. 아래 ADMIN_KEY 의 '여기에-관리자-비밀번호' 를 원하는 비밀번호로 바꾸고 저장(💾)합니다.
 *     (8자 이상, 다른 곳에서 쓰지 않는 것으로)
 *  5. 오른쪽 위 [배포] → [새 배포] → 유형 선택(⚙) 에서 [웹 앱]
 *       - 다음 사용자 인증 정보로 실행: 나
 *       - 액세스 권한이 있는 사용자: 모든 사용자
 *     → [배포] → 권한 허용 → 나오는 "웹 앱 URL"(…/exec) 을 복사합니다.
 *  6. 그 URL 을 index.html 과 admin.html 의 HUB_URL 에 넣습니다.
 *
 * 코드를 고친 뒤에는 [배포] → [배포 관리] → ✏️ → 버전: 새 버전 → [배포] 해야 반영됩니다.
 * (URL 은 그대로 유지됩니다)
 */

const ADMIN_KEY = '여기에-관리자-비밀번호';   // ← 꼭 바꿔 주세요
const SHEET_NAME = '응답';
const HEADERS = ['저장시각', '반코드', '이름', '섹션', '단어와 색', '사용자ID', '항목(JSON)'];
// 열 번호 (1부터)
const COL = { time: 1, classCode: 2, name: 3, section: 4, summary: 5, userId: 6, items: 7 };

/* ---------- 참여자 페이지(index.html) 에서 저장할 때 ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const userId = clean(d.userId, 80);
    const section = clean(d.section, 5);
    if (!userId || ['1', '2', '3'].indexOf(section) < 0) return json({ ok: false, error: 'bad request' });

    const classCode = clean(d.classCode, 40);
    const items = (Array.isArray(d.items) ? d.items : []).slice(0, 20).map(function (it) {
      it = it || {};
      return { word: clean(it.word, 30), color: clean(it.color, 7), colorName: clean(it.colorName, 10) };
    });
    const summary = items
      .filter(function (it) { return it.word || it.color; })
      .map(function (it) { return (it.word || '(빈칸)') + (it.colorName ? '(' + it.colorName + ')' : ''); })
      .join(', ');

    const row = [new Date(), asText(classCode), asText(clean(d.name, 30)), asText(section),
                 asText(summary), asText(userId), asText(JSON.stringify(items))];

    // 같은 사람·같은 반·같은 섹션이면 덮어쓰기, 아니면 새 줄
    const sh = getSheet();
    const last = sh.getLastRow();
    let target = 0;
    if (last > 1) {
      const keys = sh.getRange(2, COL.classCode, last - 1, COL.userId - COL.classCode + 1).getValues();
      for (let i = keys.length - 1; i >= 0; i--) {
        const k = keys[i];
        if (str(k[COL.userId - COL.classCode]) === userId &&
            str(k[COL.section - COL.classCode]) === section &&
            str(k[0]) === classCode) { target = i + 2; break; }
      }
    }
    if (target) sh.getRange(target, 1, 1, row.length).setValues([row]);
    else sh.getRange(last + 1, 1, 1, row.length).setValues([row]);
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 강사 관리자 페이지(admin.html) 에서 불러올 때 ---------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (ADMIN_KEY === '여기에-관리자-비밀번호' || !ADMIN_KEY) {
    return json({ ok: false, error: 'Apps Script 의 ADMIN_KEY(관리자 비밀번호)를 먼저 바꿔 주세요' });
  }
  if (p.key !== ADMIN_KEY) return json({ ok: false, error: '비밀번호가 맞지 않습니다' });

  const sh = getSheet();
  const last = sh.getLastRow();
  const values = last > 1 ? sh.getRange(2, 1, last - 1, HEADERS.length).getValues() : [];
  const rows = values.map(function (r) {
    let items = [];
    try { items = JSON.parse(str(r[COL.items - 1]) || '[]'); } catch (err) {}
    return {
      savedAt: r[COL.time - 1] instanceof Date ? r[COL.time - 1].toISOString() : str(r[COL.time - 1]),
      classCode: str(r[COL.classCode - 1]),
      name: str(r[COL.name - 1]),
      section: str(r[COL.section - 1]),
      userId: str(r[COL.userId - 1]),
      items: Array.isArray(items) ? items : []
    };
  }).filter(function (r) { return r.userId; });
  return json({ ok: true, rows: rows, serverTime: new Date().toISOString() });
}

/* ---------- 도우미 ---------- */
function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function clean(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max); }
// 앞에 ' 를 붙이면 시트가 숫자·수식으로 바꾸지 않고 글자 그대로 저장합니다 (예: 반코드 0123, =로 시작하는 단어)
function asText(v) { return v ? "'" + v : ''; }
function str(v) { return String(v == null ? '' : v).replace(/^'/, ''); }
function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

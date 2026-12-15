/**
 * 마이크로비트 3차시 제출 받기 (구글 시트 Apps Script)
 * 학생 사이트에서 보낸 캡처는 내 드라이브의 '마이크로비트 3차시 캡처' 폴더에,
 * 학번·이름·미션·설명은 이 시트의 '제출' 탭에 한 줄씩 쌓입니다.
 */
const FOLDER_NAME = '마이크로비트 3차시 캡처';
const SHEET_NAME = '제출';
const HEADER = ['제출 시각', '학번', '이름', '미션', '캡처', '어떻게 동작하나요?', '배운 점, 어려웠던 점'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const sid = String(d.sid || '').replace(/\D/g, '').slice(0, 4);
    if (sid.length !== 4) return out({ ok: false, error: 'bad sid' });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADER);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEADER.length).setFontWeight('bold');
    }

    let link = '';
    const m = String(d.image || '').match(/^data:(image\/(?:jpeg|png));base64,(.+)$/);
    if (m) {
      const stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'MMdd_HHmmss');
      const fileName = `${sid}_${clean(d.name)}_${clean(d.mission)}_${stamp}.jpg`;
      const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], fileName);
      link = getFolder().createFile(blob).getUrl();
    }

    sh.appendRow([
      new Date(),
      "'" + sid,
      safe(d.name),
      safe(d.mission),
      link ? '=HYPERLINK("' + link + '","캡처 보기")' : '',
      safe(d.how),
      safe(d.learn),
    ]);
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/**
 * 선생님 화면(teacher.html)에서 제출 목록과 캡처를 불러올 때 쓰입니다.
 * 비밀번호는 코드에 적지 않고, Apps Script 왼쪽 톱니바퀴(프로젝트 설정)
 * → 스크립트 속성 → 속성 'TEACHER_KEY', 값에 원하는 비밀번호를 넣어 둡니다.
 */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.check) return out(checkMine(p.sid, p.name));
  const key = PropertiesService.getScriptProperties().getProperty('TEACHER_KEY');
  if (!key) return out({ ok: false, error: 'nokey' });
  if (String(p.key || '') !== key) return out({ ok: false, error: 'key' });
  try {
    if (p.img) return out({ ok: true, data: imageData(p.img) });
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sh || sh.getLastRow() < 2) return out({ ok: true, rows: [] });
    const range = sh.getRange(2, 1, sh.getLastRow() - 1, HEADER.length);
    const vals = range.getValues();
    const forms = range.getFormulas();
    const rows = vals.map((r, i) => {
      const id = (String(forms[i][4] || r[4] || '').match(/\/d\/([\w-]+)/) || [])[1] || '';
      return {
        row: i + 2,
        time: r[0] instanceof Date ? r[0].getTime() : String(r[0]),
        sid: String(r[1]).replace(/^'/, ''),
        name: String(r[2]),
        mission: String(r[3]),
        img: id,
        how: String(r[5]),
        learn: String(r[6]),
      };
    });
    return out({ ok: true, rows: rows });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  }
}

// 학생이 자기 제출이 도착했는지 확인할 때 (비밀번호 없이).
// 학번과 이름이 모두 같은 줄만 찾고, 미션 이름·제출 횟수·마지막 시각만 돌려줍니다.
function checkMine(sidIn, nameIn) {
  const sid = String(sidIn || '').replace(/\D/g, '');
  const name = normName(nameIn);
  if (sid.length !== 4 || !name) return { ok: false, error: 'bad' };
  const sent = {};
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (sh && sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(r => {
      if (String(r[1]).replace(/\D/g, '') !== sid || normName(r[2]) !== name) return;
      const t = r[0] instanceof Date ? r[0].getTime() : 0;
      const m = String(r[3]);
      const s = sent[m] || (sent[m] = { n: 0, last: 0 });
      s.n++;
      if (t > s.last) s.last = t;
    });
  }
  return { ok: true, sent: sent };
}
function normName(v) {
  return String(v == null ? '' : v).replace(/^'/, '').trim().replace(/\s+/g, ' ');
}

// 캡처 폴더 안의 사진만 돌려줍니다.
function imageData(id) {
  const f = DriveApp.getFileById(id);
  const parents = f.getParents();
  let inFolder = false;
  while (parents.hasNext()) if (parents.next().getName() === FOLDER_NAME) inFolder = true;
  if (!inFolder) throw new Error('not allowed');
  const b = f.getBlob();
  return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
}

function getFolder() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

// 학생이 쓴 글이 수식으로 실행되지 않게 막기
function safe(v) {
  const s = String(v == null ? '' : v).slice(0, 2000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function clean(v) {
  return String(v || '').replace(/[\\/:*?"<>|\s]+/g, '').slice(0, 20);
}
function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

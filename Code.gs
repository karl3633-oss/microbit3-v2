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

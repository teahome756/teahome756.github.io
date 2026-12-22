/**
 * 김시원 축구일지 — Google Sheets 자동 동기화 백엔드 (Google Apps Script)
 *
 * 설치 방법 (1분):
 * 1. 새 구글 스프레드시트 생성 (예: "시원이 축구일지")
 * 2. 상단 메뉴 [확장 프로그램] → [Apps Script]
 * 3. 기존 내용을 모두 지우고 이 파일 내용을 그대로 붙여넣기 → 저장
 * 4. 우측 상단 [배포] → [새 배포] → 유형: [웹 앱]
 *    - 실행 주체: 나(본인)
 *    - 액세스 권한: 모든 사용자 (Anyone)
 * 5. 배포 완료 후 나오는 웹 앱 URL(https://script.google.com/macros/s/.../exec)을
 *    시원이 축구일지 앱 [설정] 탭에 붙여넣으면 자동 동기화 완료!
 */

const SHEET_NAME = 'records';
const SPREADSHEET_ID = '1fdjV-yOmMHAnROczmrRaIFinbQDA0fa_vxbEfkfwwCM';
const HEADERS = [
  'id',
  'date',
  'type',
  'opponent',
  'position',
  'goals',
  'assists',
  'condition',
  'good',
  'improve',
  'nextGoal',
  'updatedAt',
  'deleted',
  'formation',
  'formationSpot',
  'trainingContent',
  'rating',
  'result',
  'movement'
];

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  ensureHeaders_(sheet);
  return sheet;
}

// 기존 시트(A:R)는 건드리지 않고, 뒤에 새로 추가된 헤더(S열 movement 등)만 이어서 채운다.
function ensureHeaders_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const head = sheet.getRange(1, 1, 1, lastCol).getValues()[0] || [];
  for (let i = 0; i < HEADERS.length; i++) {
    const cur = String(head[i] == null ? '' : head[i]).trim();
    if (cur !== '') continue;
    const cell = sheet.getRange(1, i + 1);
    cell.setNumberFormat('@');
    cell.setValue(HEADERS[i]);
  }
  // '3-2-2' 포메이션·movement JSON이 날짜·숫자로 바뀌지 않도록 N~S열을 텍스트 서식으로 유지
  const textCol = HEADERS.indexOf('formation') + 1;
  const maxRows = sheet.getMaxRows();
  if (textCol > 0 && maxRows > 1) {
    const probe = sheet.getRange(2, textCol).getNumberFormat();
    if (probe !== '@') {
      sheet.getRange(2, textCol, maxRows - 1, HEADERS.length - textCol + 1).setNumberFormat('@');
    }
  }
}

function readAll_() {
  const sheet = getSheet_();
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  const header = values[0];
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (!row[0]) continue;
    const obj = {};
    header.forEach((key, idx) => {
      let val = row[idx];
      if (key === 'date' && val && Object.prototype.toString.call(val) === '[object Date]') {
        val = Utilities.formatDate(val, 'Asia/Seoul', 'yyyy-MM-dd');
      } else if (key === 'goals' || key === 'assists' || key === 'condition' || key === 'rating') {
        val = Number(val) || 0;
      } else if (key === 'deleted') {
        val = val === true || String(val).toLowerCase() === 'true';
      } else {
        val = val == null ? '' : String(val);
      }
      obj[key] = val;
    });
    rows.push(obj);
  }
  return rows;
}

function upsertRow_(item) {
  const sheet = getSheet_();
  const values = sheet.getDataRange().getValues();
  const idStr = String(item.id || '');
  if (!idStr) return;

  const rowValues = HEADERS.map((h) => {
    if (h === 'deleted') return Boolean(item.deleted);
    if (h === 'goals' || h === 'assists' || h === 'condition' || h === 'rating') return Number(item[h]) || 0;
    return item[h] == null ? '' : String(item[h]);
  });

  // '3-2-2' 포메이션이나 '3:1 승' 결과가 시트에서 날짜·비율로 자동 변환되지 않도록 N:R열을 텍스트 서식으로 씁니다.
  const formCol = HEADERS.indexOf('formation') + 1;
  const formColCount = HEADERS.length - formCol + 1;

  let targetRow = 0;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === idStr) {
      targetRow = i + 1;
      break;
    }
  }
  if (!targetRow) targetRow = sheet.getLastRow() + 1;

  if (formCol > 0 && formColCount > 0) {
    sheet.getRange(targetRow, formCol, 1, formColCount).setNumberFormat('@');
  }
  sheet.getRange(targetRow, 1, 1, HEADERS.length).setValues([rowValues]);
}

function jsonOutput_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const records = readAll_().filter((r) => !r.deleted);
  return jsonOutput_({ ok: true, records: records, serverTime: new Date().toISOString() });
}

function doPost(e) {
  try {
    const body = JSON.parse((e.postData && e.postData.contents) || '{}');
    const action = body.action || 'upsert';

    if (action === 'sync' && Array.isArray(body.records)) {
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        body.records.forEach((rec) => upsertRow_(rec));
      } finally {
        lock.releaseLock();
      }
      const records = readAll_().filter((r) => !r.deleted);
      return jsonOutput_({ ok: true, records: records, serverTime: new Date().toISOString() });
    }

    if (action === 'delete' && body.id) {
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        upsertRow_({
          id: body.id,
          date: '',
          type: '',
          opponent: '',
          position: '',
          goals: 0,
          assists: 0,
          condition: 0,
          good: '',
          improve: '',
          nextGoal: '',
          updatedAt: new Date().toISOString(),
          deleted: true,
          formation: '',
          formationSpot: '',
          trainingContent: '',
          rating: 0,
          result: '',
          movement: ''
        });
      } finally {
        lock.releaseLock();
      }
      return jsonOutput_({ ok: true, serverTime: new Date().toISOString() });
    }

    if (body.record && body.record.id) {
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        upsertRow_(body.record);
      } finally {
        lock.releaseLock();
      }
      const records = readAll_().filter((r) => !r.deleted);
      return jsonOutput_({ ok: true, records: records, serverTime: new Date().toISOString() });
    }

    return jsonOutput_({ ok: false, error: 'invalid_request' });
  } catch (err) {
    return jsonOutput_({ ok: false, error: String(err) });
  }
}

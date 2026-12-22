/**
 * 시원이의 축구일지 — Google Sheets 자동 동기화 백엔드 (Google Apps Script)
 *
 * 설치 방법 (1분):
 * 1. 새 구글 스프레드시트 생성 (예: "시원이의 축구일지")
 * 2. 상단 메뉴 [확장 프로그램] → [Apps Script]
 * 3. 기존 내용을 모두 지우고 이 파일 내용을 그대로 붙여넣기 → 저장
 * 4. 우측 상단 [배포] → [새 배포] → 유형: [웹 앱]
 *    - 실행 주체: 나(본인)
 *    - 액세스 권한: 모든 사용자 (Anyone)
 * 5. 배포 완료 후 나오는 웹 앱 URL(https://script.google.com/macros/s/.../exec)을
 *    시원이의 축구일지 앱 [설정] 탭에 붙여넣으면 자동 동기화 완료!
 *
 * v1.1: 축구일지(records)와 완전히 분리된 개인운동(personal) 시트 탭을 추가.
 *       - personal 헤더: id | date | kind | count | minutes | updatedAt
 *       - 기존 GET/POST(records) 응답에 personal·personalDeletedIds를 함께 담아 준다.
 */

const SHEET_NAME = 'records';
const PERSONAL_SHEET_NAME = 'personal';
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
const PERSONAL_HEADERS = ['id', 'date', 'kind', 'count', 'minutes', 'updatedAt'];
const PERSONAL_DELETED_PROP = 'PERSONAL_DELETED_IDS';
const PERSONAL_DELETED_MAX = 300;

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

/* ===================== 개인운동 (personal 시트 탭) ===================== */

function getPersonalSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(PERSONAL_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(PERSONAL_SHEET_NAME);
    sheet.getRange(1, 1, 1, PERSONAL_HEADERS.length).setNumberFormat('@');
    sheet.getRange(1, 1, 1, PERSONAL_HEADERS.length).setValues([PERSONAL_HEADERS]);
    sheet.setFrozenRows(1);
  }
  ensurePersonalHeaders_(sheet);
  return sheet;
}

function ensurePersonalHeaders_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const head = sheet.getRange(1, 1, 1, Math.max(lastCol, PERSONAL_HEADERS.length)).getValues()[0] || [];
  let filled = false;
  for (let i = 0; i < PERSONAL_HEADERS.length; i++) {
    const cur = String(head[i] == null ? '' : head[i]).trim();
    if (cur === PERSONAL_HEADERS[i]) continue;
    const cell = sheet.getRange(1, i + 1);
    cell.setNumberFormat('@');
    cell.setValue(PERSONAL_HEADERS[i]);
    filled = true;
  }
  if (filled) sheet.setFrozenRows(1);

  // 날짜(date)·id·updatedAt 이 날짜/숫자로 자동 변환되지 않도록 텍스트 서식 유지
  const maxRows = sheet.getMaxRows();
  if (maxRows > 1) {
    if (sheet.getRange(2, 1).getNumberFormat() !== '@') {
      sheet.getRange(2, 1, maxRows - 1, 3).setNumberFormat('@');
    }
    if (sheet.getRange(2, 6).getNumberFormat() !== '@') {
      sheet.getRange(2, 6, maxRows - 1, 1).setNumberFormat('@');
    }
  }
}

function readPersonal_() {
  const sheet = getPersonalSheet_();
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  const header = values[0].map((h) => String(h == null ? '' : h).trim());
  const col = (name) => header.indexOf(name);
  const iId = col('id') >= 0 ? col('id') : 0;
  const iDate = col('date') >= 0 ? col('date') : 1;
  const iKind = col('kind') >= 0 ? col('kind') : 2;
  const iCount = col('count') >= 0 ? col('count') : 3;
  const iMin = col('minutes') >= 0 ? col('minutes') : 4;
  const iUpd = col('updatedAt') >= 0 ? col('updatedAt') : 5;
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (!row[iId]) continue;
    let date = row[iDate];
    if (date && Object.prototype.toString.call(date) === '[object Date]') {
      date = Utilities.formatDate(date, 'Asia/Seoul', 'yyyy-MM-dd');
    }
    let updatedAt = row[iUpd];
    if (updatedAt && Object.prototype.toString.call(updatedAt) === '[object Date]') {
      updatedAt = updatedAt.toISOString();
    }
    rows.push({
      id: String(row[iId]),
      date: String(date == null ? '' : date),
      kind: String(row[iKind] == null ? '' : row[iKind]),
      count: Number(row[iCount]) || 0,
      minutes: Number(row[iMin]) || 0,
      updatedAt: String(updatedAt == null ? '' : updatedAt)
    });
  }
  return rows;
}

// 개인운동 삭제 기록(tombstone)은 시트 모양(id|date|kind|count|minutes|updatedAt)을 유지하기 위해
// 스크립트 속성에 id 목록으로 보관한다.
function getPersonalDeleted_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(PERSONAL_DELETED_PROP);
    if (!raw) return [];
    const arr = JSON.parse(raw);
    return Array.isArray(arr) ? arr.map((x) => String(x)).filter((x) => x) : [];
  } catch (err) {
    return [];
  }
}

function setPersonalDeleted_(ids) {
  const unique = [];
  ids.forEach((id) => {
    const s = String(id || '');
    if (s && unique.indexOf(s) < 0) unique.push(s);
  });
  const capped = unique.slice(-PERSONAL_DELETED_MAX);
  PropertiesService.getScriptProperties().setProperty(PERSONAL_DELETED_PROP, JSON.stringify(capped));
}

function addPersonalDeleted_(id) {
  const s = String(id || '');
  if (!s) return;
  const list = getPersonalDeleted_();
  if (list.indexOf(s) < 0) {
    list.push(s);
    setPersonalDeleted_(list);
  }
}

function removePersonalDeleted_(id) {
  const s = String(id || '');
  const list = getPersonalDeleted_();
  const next = list.filter((x) => x !== s);
  if (next.length !== list.length) setPersonalDeleted_(next);
}

// 같은 id가 있으면 updatedAt이 더 최신일 때만 덮어쓴다(오래된 기기 값이 새 값을 되돌리지 않게).
function upsertPersonalRow_(item) {
  const idStr = String((item && item.id) || '');
  if (!idStr) return;
  const sheet = getPersonalSheet_();
  const values = sheet.getDataRange().getValues();
  const incomingUpdated = String(item.updatedAt == null ? '' : item.updatedAt);

  let targetRow = 0;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === idStr) {
      targetRow = i + 1;
      const prevUpdated = Object.prototype.toString.call(values[i][5]) === '[object Date]'
        ? values[i][5].toISOString()
        : String(values[i][5] == null ? '' : values[i][5]);
      if (prevUpdated && incomingUpdated && incomingUpdated < prevUpdated) {
        return; // 시트의 값이 더 최신
      }
      break;
    }
  }
  if (!targetRow) targetRow = sheet.getLastRow() + 1;

  const rowValues = [
    idStr,
    item.date == null ? '' : String(item.date),
    item.kind == null ? '' : String(item.kind),
    Number(item.count) || 0,
    Number(item.minutes) || 0,
    incomingUpdated
  ];
  sheet.getRange(targetRow, 1, 1, 3).setNumberFormat('@');
  sheet.getRange(targetRow, 6, 1, 1).setNumberFormat('@');
  sheet.getRange(targetRow, 1, 1, PERSONAL_HEADERS.length).setValues([rowValues]);
  removePersonalDeleted_(idStr);
}

function deletePersonalRow_(id) {
  const idStr = String(id || '');
  if (!idStr) return;
  const sheet = getPersonalSheet_();
  const values = sheet.getDataRange().getValues();
  for (let i = values.length - 1; i >= 1; i--) {
    if (String(values[i][0]) === idStr) {
      sheet.deleteRow(i + 1);
    }
  }
  addPersonalDeleted_(idStr);
}

function personalPayload_() {
  const deleted = getPersonalDeleted_();
  const delSet = {};
  deleted.forEach((id) => { delSet[id] = true; });
  const personal = readPersonal_().filter((p) => !delSet[p.id]);
  return { personal: personal, personalDeletedIds: deleted };
}

function jsonOutput_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const records = readAll_().filter((r) => !r.deleted);
  const p = personalPayload_();
  return jsonOutput_({
    ok: true,
    records: records,
    personal: p.personal,
    personalDeletedIds: p.personalDeletedIds,
    serverTime: new Date().toISOString()
  });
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
        if (Array.isArray(body.personal)) {
          body.personal.forEach((p) => upsertPersonalRow_(p));
        }
        if (Array.isArray(body.personalDeletedIds)) {
          body.personalDeletedIds.forEach((id) => deletePersonalRow_(id));
        }
      } finally {
        lock.releaseLock();
      }
      const records = readAll_().filter((r) => !r.deleted);
      const p = personalPayload_();
      return jsonOutput_({
        ok: true,
        records: records,
        personal: p.personal,
        personalDeletedIds: p.personalDeletedIds,
        serverTime: new Date().toISOString()
      });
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

    if (action === 'personalUpsert' && (body.record || body.personal || body.item)) {
      const rec = body.record || body.personal || body.item;
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        upsertPersonalRow_(rec);
      } finally {
        lock.releaseLock();
      }
      const p = personalPayload_();
      return jsonOutput_({ ok: true, personal: p.personal, personalDeletedIds: p.personalDeletedIds, serverTime: new Date().toISOString() });
    }

    if (action === 'personalDelete' && body.id) {
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        deletePersonalRow_(body.id);
      } finally {
        lock.releaseLock();
      }
      const p = personalPayload_();
      return jsonOutput_({ ok: true, personal: p.personal, personalDeletedIds: p.personalDeletedIds, serverTime: new Date().toISOString() });
    }

    if (action === 'personalSync') {
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        if (Array.isArray(body.personal)) {
          body.personal.forEach((p) => upsertPersonalRow_(p));
        }
        if (Array.isArray(body.personalDeletedIds)) {
          body.personalDeletedIds.forEach((id) => deletePersonalRow_(id));
        }
      } finally {
        lock.releaseLock();
      }
      const p = personalPayload_();
      return jsonOutput_({ ok: true, personal: p.personal, personalDeletedIds: p.personalDeletedIds, serverTime: new Date().toISOString() });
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
      const p = personalPayload_();
      return jsonOutput_({
        ok: true,
        records: records,
        personal: p.personal,
        personalDeletedIds: p.personalDeletedIds,
        serverTime: new Date().toISOString()
      });
    }

    return jsonOutput_({ ok: false, error: 'invalid_request' });
  } catch (err) {
    return jsonOutput_({ ok: false, error: String(err) });
  }
}

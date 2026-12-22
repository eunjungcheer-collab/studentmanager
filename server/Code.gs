/**
 * (자동 배포: server/Code.gs가 main에 올라오면 GitHub Actions가 앱스크립트에 새 버전으로 배포)
 * 학생 알림장 도우미 - 백엔드 (Google Apps Script)
 * 시트 구성
 *  - 학생DB : 이름 | 학교학년 | 시험범위 | 시험날짜 | 교과서 | 시험기간
 *    (시험기간 열이 없다면 F열에 헤더를 "시험기간"으로 추가해주세요 — 전체 시험기간을 담습니다. 시험날짜는 과학시험날짜로 사용합니다)
 *  - 과제DB : 교재명 | 진도단원 | 과제 | 공통알림장
 *  - 수업기록 : 이 스크립트가 자동 생성/관리 (기존 데이터가 있어도 헤더 이름으로 열을 찾으므로 안전합니다)
 *
 *  - 일정 : 날짜 | 시간 | 종료시간 | 제목 | 메모 | 구글캘린더ID
 *  - 설정 / 시간표추가 / 시간표변경 : 앱이 자동으로 만들고 관리합니다 (손대지 않아도 됩니다)
 *
 * 구글 캘린더: 결석·보강·기타일정만 이 스크립트가 (주간 일정표에서 추가한 수업·테스트, 옮긴 수업은 올리지 않음) "배포한 계정의 기본 캘린더"에 직접 등록/수정/삭제합니다.
 *   처음 한 번, 편집기 위쪽 함수 목록에서 "캘린더권한허용"을 골라 ▶실행 → 권한 허용을 해주세요.
 *
 * 보안: 앱 비밀번호를 서버에서도 확인합니다. 새 버전 배포 후 앱에서 처음 입력한 비밀번호가 서버 비밀번호가 됩니다.
 *   비밀번호를 잊으면 편집기에서 "비밀번호초기화" 함수를 ▶실행한 뒤, 앱에서 새 비밀번호로 로그인하세요.
 *
 * 배포 방법: 배포 > 배포 관리 > 편집(연필) > 새 버전으로 배포
 *  (기존 배포 URL을 그대로 쓰려면 "새 배포"가 아니라 "편집 > 새 버전"으로 올려야 URL이 안 바뀝니다)
 */

function doGet(e) {
  try {
    const p = e.parameter || {};
    const action = (p.action || 'getData');
    if (action === 'checkKey') return respond(checkKey(p));
    const authErr = checkAuth(p);
    if (authErr) return respond(authErr);
    if (action === 'getData') {
      return respond(getAllData(p.all === '1'));
    }
    if (action === 'calendarInfo') {
      try {
        const cal = getCal();
        return respond({ result: 'success', name: cal.getName(), id: cal.getId() });
      } catch (err) {
        return respond({ error: '캘린더에 접근할 수 없습니다. Apps Script에서 "캘린더권한허용"을 한 번 실행해주세요 (' + err.message + ')' });
      }
    }
    if (action === 'getTimetable') {
      return respond(getTimetableData(e.parameter.sheetId));
    }
    return respond({ error: '알 수 없는 action: ' + action });
  } catch (err) {
    return respond({ error: err.toString() });
  }
}

function getTimetableData(sheetId) {
  if (!sheetId) return { error: '시간표 시트 링크가 설정되지 않았습니다' };
  try {
    const ss = SpreadsheetApp.openById(sheetId);
    const sheet = ss.getSheets()[0];
    const range = sheet.getDataRange();
    const numRows = range.getNumRows();
    const numCols = range.getNumColumns();
    const values = range.getDisplayValues();
    const mergedRanges = range.getMergedRanges();
    const merges = mergedRanges.map(r => ({
      row: r.getRow(), col: r.getColumn(),
      numRows: r.getNumRows(), numCols: r.getNumColumns()
    }));
    const colors = range.getBackgrounds();
    return { result: 'success', values: values, merges: merges, colors: colors, numRows: numRows, numCols: numCols, sheetName: sheet.getName() };
  } catch (err) {
    return { error: '시간표 시트를 열 수 없습니다: ' + err.toString() };
  }
}

function updateTimetableCell(p) {
  if (!p.sheetId) return { error: '시간표 시트 링크가 설정되지 않았습니다' };
  const row = parseInt(p.row, 10);
  const col = parseInt(p.col, 10);
  if (!row || !col) return { error: '수정할 칸을 특정할 수 없습니다' };
  try {
    const ss = SpreadsheetApp.openById(p.sheetId);
    const sheet = ss.getSheets()[0];
    const targetCell = sheet.getRange(row, col);
    // 병합된 셀이면 병합의 기준(맨 왼쪽 위) 셀에 써야 화면에 반영됩니다
    const merged = targetCell.getMergedRanges();
    const writeRange = merged.length > 0 ? merged[0] : targetCell;
    writeRange.setValue(p.value || '');
    return { result: 'success' };
  } catch (err) {
    return { error: '저장 실패: ' + err.toString() };
  }
}

function doPost(e) {
  // 두 요청이 동시에 들어와 행 번호가 꼬이지 않도록 잠금
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return respond({ error: '다른 저장 작업이 진행 중입니다. 잠시 후 다시 시도해주세요' }); }
  try {
    const p = e.parameter || {};
    const authErr = checkAuth(p);
    if (authErr) return respond(authErr);
    // 같은 요청이 (인터넷 끊김 후 재시도로) 두 번 들어와도 한 번만 처리
    const cache = CacheService.getScriptCache();
    const reqKey = p.reqId ? 'req_' + String(p.reqId).slice(0, 60) : '';
    if (reqKey) {
      const prev = cache.get(reqKey);
      if (prev) return ContentService.createTextOutput(prev).setMimeType(ContentService.MimeType.JSON);
    }
    const action = p.action || 'addRecord';
    let result;
    switch (action) {
      case 'changePassword':
        result = changePassword(p);
        break;
      case 'backupNow':
        result = backupSpreadsheet();
        break;
      case 'purgeRecords':
        result = purgeOldRecords(Math.max(1, Number(p.keepDays) || 7), RECORD_ABSENCE_KEEP_DAYS);
        break;
      case 'saveSettings':
        result = saveSettings(p);
        break;
      case 'waiveAbsence':
        result = waiveAbsence(p);
        break;
      case 'setAttendance':
        result = setAttendance(e.parameter);
        break;
      case 'addStudent':
        result = addStudent(e.parameter);
        break;
      case 'updateStudent':
        result = updateStudent(e.parameter);
        break;
      case 'deleteStudent':
        result = deleteStudent(e.parameter);
        break;
      case 'addCurriculumBatch':
        result = addCurriculumBatch(JSON.parse(e.parameter.items || '[]'));
        break;
      case 'updateCurriculum':
        result = updateCurriculum(e.parameter);
        break;
      case 'deleteCurriculum':
        result = deleteCurriculum(e.parameter);
        break;
      case 'deleteRecord':
        result = deleteRecord(e.parameter);
        break;
      case 'updateRecord':
        result = updateRecord(e.parameter);
        break;
      case 'updateRecordField':
        result = updateRecordField(e.parameter);
        break;
      case 'updateRecordFields':
        result = updateRecordFields(e.parameter);
        break;
      case 'addGeneralEvent':
        result = addGeneralEvent(e.parameter);
        break;
      case 'updateGeneralEventFields':
        result = updateGeneralEventFields(e.parameter);
        break;
      case 'saveTtAdd':
        result = saveTtAdd(e.parameter);
        break;
      case 'deleteTtAdd':
        result = deleteTtAdd(e.parameter);
        break;
      case 'saveTtOverride':
        result = saveTtOverride(e.parameter);
        break;
      case 'deleteTtOverride':
        result = deleteTtOverride(e.parameter);
        break;
      case 'deleteGeneralEvent':
        result = deleteGeneralEvent(e.parameter);
        break;
      case 'syncGeneralEvent':
        result = syncGeneralEventAction(e.parameter);
        break;
      case 'syncMissingCalendar':
        result = syncMissingCalendar(e.parameter);
        break;
      case 'updateTimetableCell':
        result = updateTimetableCell(e.parameter);
        break;
      case 'addRecord':
        result = addRecord(e.parameter);
        break;
      default:
        result = { error: '알 수 없는 action: ' + action };
        break;
    }
    const out = JSON.stringify(result);
    if (reqKey && result && !result.error) { try { cache.put(reqKey, out, 600); } catch (e3) {} }
    return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return respond({ error: err.toString() });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

// ================= 버전 · 비밀번호 · 설정 =================
const SERVER_VERSION = '2026-12-25';
function getAppPw() { return PropertiesService.getScriptProperties().getProperty('APP_PASSWORD') || ''; }
function checkAuth(p) {
  const pw = getAppPw();
  if (!pw) return null; // 아직 비밀번호가 정해지지 않음 (처음 로그인 전)
  if (String(p.authKey || '') === pw) return null;
  return { error: '비밀번호가 맞지 않습니다. 앱을 다시 잠금 해제해주세요', auth: true };
}
function checkKey(p) {
  // 비밀번호는 authKey로 받음 (key는 시간표 변경의 수업키로 쓰임)
  const key = String(p.authKey || '').trim();
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('pwfail') || 0);
  if (fails >= 20) return { error: '비밀번호를 너무 많이 틀렸습니다. 10분 뒤 다시 시도해주세요', auth: true };
  const pw = getAppPw();
  if (!pw) {
    if (key.length < 4) return { error: '비밀번호는 4자리 이상이어야 합니다', auth: true };
    PropertiesService.getScriptProperties().setProperty('APP_PASSWORD', key);
    return { result: 'success', created: true, version: SERVER_VERSION };
  }
  if (key === pw) return { result: 'success', version: SERVER_VERSION };
  cache.put('pwfail', String(fails + 1), 600);
  return { error: '비밀번호가 맞지 않습니다', auth: true };
}
function changePassword(p) {
  const nk = String(p.newKey || '').trim();
  if (nk.length < 4) return { error: '새 비밀번호는 4자리 이상이어야 합니다' };
  PropertiesService.getScriptProperties().setProperty('APP_PASSWORD', nk);
  return { result: 'success' };
}
// 비밀번호를 잊었을 때 편집기에서 ▶실행 → 앱에서 처음 입력하는 비밀번호가 새 비밀번호가 됨
function 비밀번호초기화() {
  PropertiesService.getScriptProperties().deleteProperty('APP_PASSWORD');
  Logger.log('비밀번호를 초기화했습니다. 앱에서 새로 입력하는 비밀번호가 서버 비밀번호가 됩니다.');
}

const SETTING_KEYS = ['timetableSheetId', 'ttTeacherName', 'ttExcludeWords', 'noticeTemplates', 'academyHolidays', 'studentAliases'];
function getSettings(ss) {
  const sh = ss.getSheetByName('설정');
  if (!sh || sh.getLastRow() < 2) return {};
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  const o = {};
  v.forEach(r => { if (r[0] !== '' && SETTING_KEYS.indexOf(String(r[0])) !== -1) o[String(r[0])] = String(r[1]); });
  return o;
}
function saveSettings(p) {
  let obj;
  try { obj = JSON.parse(p.settings || '{}'); } catch (e) { return { error: '잘못된 요청입니다' }; }
  const ss = getSS();
  let sh = ss.getSheetByName('설정');
  if (!sh) {
    sh = ss.insertSheet('설정');
    sh.appendRow(['항목', '값']);
    sh.getRange('A:B').setNumberFormat('@');
  }
  const data = sh.getDataRange().getValues();
  Object.keys(obj).forEach(k => {
    if (SETTING_KEYS.indexOf(k) === -1) return;
    let rowNum = -1;
    for (let i = 1; i < data.length; i++) if (String(data[i][0]) === k) { rowNum = i + 1; break; }
    if (rowNum === -1) { sh.appendRow([k, String(obj[k] || '')]); data.push([k, '']); }
    else sh.getRange(rowNum, 2).setValue(String(obj[k] || ''));
  });
  return { result: 'success' };
}

function respond(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSS() { return SpreadsheetApp.getActiveSpreadsheet(); }

// 시트에서 읽은 날짜/시간은 "스프레드시트 시간대" 기준이므로, 같은 시간대로 문자열을 만들어야
// 스크립트 시간대와 시트 시간대가 다를 때 날짜가 하루 밀리거나 시간이 틀어지지 않습니다.
let _tzCache = null;
function getTZ() {
  if (!_tzCache) {
    try { _tzCache = getSS().getSpreadsheetTimeZone(); } catch (e) { _tzCache = Session.getScriptTimeZone(); }
  }
  return _tzCache;
}

function normHeader(h) { return String(h || '').replace(/\s+/g, '').toLowerCase(); }
function findHeader(headers, name) {
  const target = normHeader(name);
  for (let i = 0; i < headers.length; i++) if (normHeader(headers[i]) === target) return i;
  return -1;
}
function colLetter(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

function getHeaderIndex(headers, names) {
  for (const n of names) {
    const idx = headers.indexOf(n);
    if (idx !== -1) return idx;
  }
  return -1;
}

function getStudentSheet(ss) {
  return ss.getSheetByName('학생DB') || ss.getSheetByName('학생목록') || ss.getSheets()[0];
}

function getCurriSheet(ss) {
  return ss.getSheetByName('과제DB') || ss.getSheetByName('커리큘럼') || ss.getSheetByName('진도표');
}

// ---- 출결: 「출결」 시트 [날짜, 학생, 상태(출석/결석), 작성일시] — 수업기록처럼 정리되지 않고 계속 쌓임 ----
function getAttSheet_(ss) {
  let sh = ss.getSheetByName('출결');
  if (!sh) { sh = ss.insertSheet('출결'); sh.getRange(1, 1, 1, 5).setValues([['날짜', '학생', '상태', '작성일시', '특이사항']]); }
  else if (String(sh.getRange(1, 5).getValue() || '').trim() !== '특이사항') sh.getRange(1, 5).setValue('특이사항');
  return sh;
}
function setAttendance(p) {
  const date = (p.date || '').toString().trim(), name = (p.name || '').toString().trim(), status = (p.status || '').toString().trim();
  if (!date || !name) return { error: '날짜와 학생 이름이 필요합니다' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = getAttSheet_(getSS());
    const data = sh.getRange(1, 1, sh.getLastRow(), 5).getValues();
    let memo = p.memo !== undefined ? String(p.memo || '').trim() : '';
    let oldStatus = '';
    for (let i = data.length - 1; i >= 1; i--) {
      if (toDateStr(data[i][0]) === date && String(data[i][1]).trim() === name) {
        if (p.memo === undefined && !memo) memo = String(data[i][4] || '').trim();
        if (!oldStatus) oldStatus = String(data[i][2] || '').trim();
        sh.deleteRow(i + 1);
      }
    }
    const st = p.status !== undefined ? status : oldStatus;   // 특이사항만 바꿀 때는 상태 유지
    if (st === '출석' || st === '결석' || memo) {
      sh.appendRow([date, name, (st === '출석' || st === '결석') ? st : '', Utilities.formatDate(new Date(), getTZ(), 'yyyy-MM-dd HH:mm:ss'), memo]);
      sh.getRange(sh.getLastRow(), 1).setNumberFormat('@').setValue(date);
    }
    return { result: 'success' };
  } finally { lock.releaseLock(); }
}
function getAttendance_(ss, sinceDays) {
  const sh = ss.getSheetByName('출결');
  if (!sh || sh.getLastRow() < 2) return [];
  const since = formatDate(new Date(Date.now() - sinceDays * 86400000));
  return sh.getDataRange().getValues().slice(1)
    .map(r => ({ date: toDateStr(r[0]), name: String(r[1] || '').trim(), status: String(r[2] || '').trim(), memo: String(r[4] || '').trim() }))
    .filter(x => x.date && x.name && x.date >= since);
}

// ---- 새해 학년 자동 올리기 (1월에 한 번) ----
// 불암초5 → 불암초6, 상계중1 → 상계중2, 용동초6 → 미정중1, 중계중3 → 미정고1, ○○고3 → 졸업
function promoteGradeStr_(v) {
  const s = (v || '').toString().trim();
  const m = s.match(/^(.*?)(초|중|고)\s*(\d)\s*$/);
  if (!m) return s;
  const school = m[1], lv = m[2], g = Number(m[3]);
  if (lv === '초') return g >= 6 ? '미정중1' : school + '초' + (g + 1);
  if (lv === '중') return g >= 3 ? '미정고1' : school + '중' + (g + 1);
  return g >= 3 ? '졸업' : school + '고' + (g + 1);
}
function autoPromoteGrades_(ss) {
  const props = PropertiesService.getScriptProperties();
  const year = Number(Utilities.formatDate(new Date(), getTZ(), 'yyyy'));
  const last = Number(props.getProperty('gradeYear') || 0);
  if (!last) { props.setProperty('gradeYear', String(year)); return null; }   // 처음엔 올해로 표시만
  if (year <= last) return null;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return null;
  try {
    if (Number(props.getProperty('gradeYear') || 0) >= year) return null;
    const sheet = getStudentSheet(ss);
    const changes = [];
    if (sheet) {
      const data = sheet.getDataRange().getValues();
      const headers = data[0] || [];
      const nameIdx = getHeaderIndex(headers, ['이름']);
      const schoolIdx = getHeaderIndex(headers, ['학교학년']);
      if (schoolIdx !== -1) {
        const times = year - last;
        for (let i = 1; i < data.length; i++) {
          const before = (data[i][schoolIdx] || '').toString().trim();
          if (!before) continue;
          let after = before;
          for (let t = 0; t < times; t++) after = promoteGradeStr_(after);
          if (after !== before) {
            sheet.getRange(i + 1, schoolIdx + 1).setValue(after);
            changes.push({ name: (nameIdx !== -1 ? data[i][nameIdx] : data[i][0]).toString(), before: before, after: after });
          }
        }
      }
    }
    props.setProperty('gradeYear', String(year));
    const info = { year: year, at: Utilities.formatDate(new Date(), getTZ(), 'yyyy-MM-dd HH:mm'), changes: changes };
    props.setProperty('gradePromoted', JSON.stringify(info));
    return info;
  } finally { lock.releaseLock(); }
}

function getAllData(allRecords) {
  const ss = getSS();
  autoPurgeRecords(); // 하루 한 번: 한 달 지난 수업기록 정리
  try { autoPromoteGrades_(ss); } catch (err) {}
  try { autoClearPastExams_(ss); } catch (err) {}

  // 1. 학생 목록
  let students = [];
  const studentSheet = getStudentSheet(ss);
  if (studentSheet) {
    const data = studentSheet.getDataRange().getValues();
    if (data.length > 1) {
      const headers = data[0];
      const nameIdx = getHeaderIndex(headers, ['이름']);
      const schoolIdx = getHeaderIndex(headers, ['학교학년']);
      const rangeIdx = getHeaderIndex(headers, ['시험범위']);
      const dateIdx = getHeaderIndex(headers, ['시험날짜']);
      const periodIdx = getHeaderIndex(headers, ['시험기간']);
      const bookIdx = getHeaderIndex(headers, ['교과서']);
      for (let i = 1; i < data.length; i++) {
        const row = data[i];
        const name = nameIdx !== -1 ? row[nameIdx] : row[0];
        if (name && name.toString().trim() !== '') {
          students.push({
            이름: name.toString().trim(),
            학교학년: schoolIdx !== -1 && row[schoolIdx] ? row[schoolIdx].toString().trim() : '',
            시험범위: rangeIdx !== -1 && row[rangeIdx] ? row[rangeIdx].toString().trim() : '',
            시험날짜: dateIdx !== -1 && row[dateIdx] ? formatDate(row[dateIdx]) : '',
            시험기간: periodIdx !== -1 && row[periodIdx] ? row[periodIdx].toString().trim() : '',
            교과서: bookIdx !== -1 && row[bookIdx] ? row[bookIdx].toString().trim() : ''
          });
        }
      }
    }
  }

  // 2. 커리큘럼(교재/진도/과제/공통알림장)
  let curriculum = {};
  const curriSheet = getCurriSheet(ss);
  if (curriSheet) {
    const data = curriSheet.getDataRange().getValues();
    if (data.length > 1) {
      let currentBook = '';
      for (let i = 1; i < data.length; i++) {
        const row = data[i];
        let book = row[0] ? row[0].toString().trim() : '';
        let lesson = row[1] ? row[1].toString().trim() : '';
        let homework = row[2] ? row[2].toString().trim() : '';
        let commonNotice = row[3] ? row[3].toString().trim() : '';
        if (book !== '') currentBook = book; else book = currentBook;
        if (book && lesson) {
          if (!curriculum[book]) curriculum[book] = [];
          curriculum[book].push({ lesson: lesson, homework: homework, commonNotice: commonNotice });
        }
      }
    }
  }

  // 3. 수업기록 (최근 과제/시험점수/결석·보강 조회용)
  let records = [];
  let skippedOld = 0;
  // 기본은 최근 180일 기록만 (결석·보강 날짜가 최근이거나 앞으로인 기록은 포함) — 기록이 쌓여도 빠르게
  const cutoff = Utilities.formatDate(new Date(Date.now() - 200 * 24 * 3600 * 1000), getTZ(), 'yyyy-MM-dd');
  const recordSheet = ss.getSheetByName('수업기록');
  if (recordSheet) {
    const data = recordSheet.getDataRange().getValues();
    if (data.length > 1) {
      const headers = data[0];
      for (let i = 1; i < data.length; i++) {
        const row = data[i];
        let obj = {};
        headers.forEach((h, idx) => {
          if (row[idx] instanceof Date) {
            if (h === '작성일시') obj[h] = formatDateTime(row[idx]);
            else if (['보강시간', '보강종료시간', '결석시간', '결석종료시간', '보강수업시간', '보강수업종료시간'].indexOf(String(h).trim()) !== -1) obj[h] = formatTimeOnly(row[idx]);
            else obj[h] = formatDate(row[idx]);
          } else {
            obj[h] = row[idx];
          }
        });
        obj._rowNum = i + 1;
        if (!allRecords) {
          const w = String(obj['작성일시'] || '').slice(0, 10);
          const a = toDateStr(obj['결석일자']), m = toDateStr(obj['보강일자']);
          if (w && w < cutoff && !(a && a >= cutoff) && !(m && m >= cutoff)) { skippedOld++; continue; }
        }
        records.push(obj);
      }
    }
  }

  return { students: students, curriculum: curriculum, records: records, generalEvents: getGeneralEvents(ss), ttOverrides: getTtOverrides(ss), ttAdds: getTtAdds(ss),
    settings: getSettings(ss), version: SERVER_VERSION, attendance: getAttendance_(ss, 400), gradePromoted: (function(){ try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('gradePromoted') || 'null'); } catch (e) { return null; } })(), lastBackup: PropertiesService.getScriptProperties().getProperty('LAST_BACKUP') || '', recordsLimited: skippedOld > 0, recordsCutoff: cutoff,
    sheets: ss.getSheets().map(sh => sh.getName()) };
}

function getGeneralSheet(ss) {
  let sheet = ss.getSheetByName('일정');
  if (!sheet) {
    sheet = ss.insertSheet('일정');
    sheet.appendRow(['날짜', '시간', '종료시간', '제목', '메모', '구글캘린더ID']);
  } else {
    // 예전에 만든 '일정' 시트에 없는 열은 자동으로 추가
    ensureHeader(sheet, '구글캘린더ID');
    ensureHeader(sheet, '종료시간');
  }
  return sheet;
}

// ================= 주간 일정표에서 바꾼 정규 수업 시간 =================
// 공유 시간표 시트는 건드리지 않고, 이 앱의 시트('시간표변경')에만 기록합니다.
// 한 줄 = 특정 날짜 하루의 변경 (그 주에만 적용, 다음 주는 원래 시간표 그대로)
const TT_OV_HEADERS = ['수업키', '원래날짜', '바꾼날짜', '시작', '종료', '빼기', '수업이름', '작성일시'];
function getTtOverrideSheet(ss) {
  let sheet = ss.getSheetByName('시간표변경');
  if (!sheet) {
    sheet = ss.insertSheet('시간표변경');
    sheet.appendRow(TT_OV_HEADERS);
    sheet.getRange('A:F').setNumberFormat('@'); // 날짜·시간이 자동 변환되지 않게 글자로 저장
  }
  ensureHeader(sheet, '구글캘린더ID');
  ensureHeader(sheet, '반복');      // Y면 원래날짜부터 매주 같은 요일에 계속 적용
  ensureHeader(sheet, '반복끝날짜'); // 비어 있으면 끝 없이 계속
  return sheet;
}
function getTtOverrides(ss) {
  const sheet = ss.getSheetByName('시간표변경');
  if (!sheet || sheet.getLastRow() < 2) return [];
  const data = sheet.getDataRange().getValues();
  const h = data[0];
  const col = n => findHeader(h, n);
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    const key = String(r[col('수업키')] || '');
    const date = toDateStr(r[col('원래날짜')]);
    if (!key || !date) continue;
    out.push({
      _rowNum: i + 1, key: key, date: date,
      newDate: toDateStr(r[col('바꾼날짜')]) || date,
      start: toTimeStr(r[col('시작')]), end: toTimeStr(r[col('종료')]),
      cancel: String(r[col('빼기')] || '').trim() === 'Y',
      label: String(r[col('수업이름')] || ''),
      repeat: col('반복') !== -1 && String(r[col('반복')] || '').trim() === 'Y',
      repeatTo: col('반복끝날짜') !== -1 ? toDateStr(r[col('반복끝날짜')]) : ''
    });
  }
  return out;
}
function findTtOverrideRow(sheet, key, date) {
  const data = sheet.getDataRange().getValues();
  const h = data[0];
  const kI = findHeader(h, '수업키'), dI = findHeader(h, '원래날짜');
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][kI]) === key && toDateStr(data[i][dI]) === date) return i + 1;
  }
  return -1;
}
function saveTtOverride(p) {
  const key = String(p.key || ''), date = toDateStr(p.date || '');
  if (!key || !date) return { error: '바꿀 수업을 특정할 수 없습니다' };
  const sheet = getTtOverrideSheet(getSS());
  const now = Utilities.formatDate(new Date(), getTZ(), 'yyyy-MM-dd HH:mm:ss');
  const row = [key, date, toDateStr(p.newDate || '') || date, p.start || '', p.end || '', p.cancel === 'Y' ? 'Y' : '', p.label || '', now];
  // 공유 시간표 칸 글자가 바뀌어 수업키가 달라진 경우, 예전 키로 저장된 줄을 덮어씀
  let rowNum = p.replaceKey ? findTtOverrideRow(sheet, String(p.replaceKey), date) : -1;
  if (rowNum === -1) rowNum = findTtOverrideRow(sheet, key, date);
  if (rowNum === -1) {
    sheet.appendRow(row);
    rowNum = sheet.getLastRow();
  } else {
    sheet.getRange(rowNum, 1, 1, row.length).setValues([row]);
  }
  // 기간: 반복(Y) + 반복끝날짜 (열 위치는 머리글로 찾음)
  const hh = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const rI = findHeader(hh, '반복'), tI = findHeader(hh, '반복끝날짜');
  if (rI !== -1) sheet.getRange(rowNum, rI + 1).setValue(p.repeat === 'Y' ? 'Y' : '');
  if (tI !== -1) sheet.getRange(rowNum, tI + 1).setNumberFormat('@').setValue(p.repeat === 'Y' ? toDateStr(p.repeatTo || '') : '');
  return withCal({ result: 'success' }, () => syncTtOverrideCalendar(sheet, rowNum));
}
function deleteTtOverride(p) {
  const key = String(p.key || ''), date = toDateStr(p.date || '');
  const sheet = getSS().getSheetByName('시간표변경');
  if (!sheet) return { result: 'success' };
  const rowNum = findTtOverrideRow(sheet, key, date);
  const out = { result: 'success' };
  if (rowNum !== -1) {
    try {
      const h = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      const i = findHeader(h, '구글캘린더ID');
      if (i !== -1) { const id = String(sheet.getRange(rowNum, i + 1).getValue() || ''); if (id) deleteCalSeries(getCal(), id); }
    } catch (e) { out.calendarError = e.message; }
    sheet.deleteRow(rowNum);
  }
  return out;
}

// ================= 주간 일정표에서 직접 추가한 학생 (수업/테스트) =================
// 공유 시간표 시트는 건드리지 않고 이 앱의 '시간표추가' 시트에만 저장합니다.
// 시작날짜~종료날짜 사이의 같은 요일마다 반복 (종료날짜가 비어 있으면 계속 유지)
const TT_ADD_HEADERS = ['ID', '학생', '종류', '요일', '시작', '종료', '시작날짜', '종료날짜', '제외날짜', '메모', '작성일시'];
function getTtAddSheet(ss) {
  let sheet = ss.getSheetByName('시간표추가');
  if (!sheet) {
    sheet = ss.insertSheet('시간표추가');
    sheet.appendRow(TT_ADD_HEADERS);
    sheet.getRange('A:J').setNumberFormat('@'); // 날짜·시간이 자동 변환되지 않게 글자로 저장
  }
  ensureHeader(sheet, '구글캘린더ID');
  return sheet;
}
function getTtAdds(ss) {
  const sheet = ss.getSheetByName('시간표추가');
  if (!sheet || sheet.getLastRow() < 2) return [];
  const data = sheet.getDataRange().getValues();
  const h = data[0];
  const col = n => findHeader(h, n);
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    const id = String(r[col('ID')] || '');
    if (!id) continue;
    out.push({
      id: id,
      name: String(r[col('학생')] || ''),
      kind: String(r[col('종류')] || '') === '테스트' ? 'test' : 'class',
      dow: parseInt(r[col('요일')], 10),
      start: toTimeStr(r[col('시작')]), end: toTimeStr(r[col('종료')]),
      from: toDateStr(r[col('시작날짜')]), to: toDateStr(r[col('종료날짜')]),
      skip: String(r[col('제외날짜')] || '').split(',').map(x => toDateStr(x.trim())).filter(Boolean),
      memo: String(r[col('메모')] || '')
    });
  }
  return out;
}
function findTtAddRow(sheet, id) {
  const data = sheet.getDataRange().getValues();
  const iI = findHeader(data[0], 'ID');
  for (let i = 1; i < data.length; i++) if (String(data[i][iI]) === String(id)) return i + 1;
  return -1;
}
function saveTtAdd(p) {
  const name = String(p.name || '').trim();
  const from = toDateStr(p.from || '');
  if (!name || !from || !p.start || !p.end) return { error: '학생 이름·날짜·시간이 필요합니다' };
  const sheet = getTtAddSheet(getSS());
  const now = Utilities.formatDate(new Date(), getTZ(), 'yyyy-MM-dd HH:mm:ss');
  const id = p.id || Utilities.getUuid().slice(0, 8);
  const row = [id, name, p.kind === 'test' ? '테스트' : '수업', String(parseInt(p.dow, 10)), p.start, p.end,
    from, toDateStr(p.to || ''), String(p.skip || ''), p.memo || '', now];
  let rowNum = p.id ? findTtAddRow(sheet, p.id) : -1;
  if (rowNum === -1) { sheet.appendRow(row); rowNum = sheet.getLastRow(); }
  else sheet.getRange(rowNum, 1, 1, row.length).setValues([row]);
  return withCal({ result: 'success', id: id }, () => syncTtAddCalendar(sheet, rowNum));
}
function deleteTtAdd(p) {
  const sheet = getSS().getSheetByName('시간표추가');
  if (!sheet) return { result: 'success' };
  const rowNum = findTtAddRow(sheet, p.id);
  const out = { result: 'success' };
  if (rowNum !== -1) {
    try {
      const h = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      const i = findHeader(h, '구글캘린더ID');
      if (i !== -1) { const id = String(sheet.getRange(rowNum, i + 1).getValue() || ''); if (id) deleteCalSeries(getCal(), id); }
    } catch (e) { out.calendarError = e.message; }
    sheet.deleteRow(rowNum);
  }
  return out;
}

function getGeneralEvents(ss) {
  const sheet = getGeneralSheet(ss);
  const data = sheet.getDataRange().getValues();
  const events = [];
  if (data.length > 1) {
    const headers = data[0];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      let obj = {};
      headers.forEach((rawH, idx) => {
        let h = String(rawH).trim();
        ['날짜', '시간', '종료시간', '제목', '메모', '구글캘린더ID'].forEach(std => { if (normHeader(h) === normHeader(std)) h = std; });
        if (row[idx] instanceof Date) {
          obj[h] = (h === '시간' || h === '종료시간') ? formatTimeOnly(row[idx]) : formatDate(row[idx]);
        } else {
          obj[h] = row[idx];
        }
      });
      obj._rowNum = i + 1;
      if (obj['날짜']) events.push(obj);
    }
  }
  return events;
}

function addGeneralEvent(p) {
  const ss = getSS();
  const sheet = getGeneralSheet(ss);
  if (!p.date || !p.title) return { error: '날짜와 제목이 필요합니다' };
  const headers = sheet.getDataRange().getValues()[0];
  const row = new Array(headers.length).fill('');
  const set = (name, val) => { const idx = findHeader(headers, name); if (idx !== -1) row[idx] = val || ''; };
  set('날짜', p.date);
  set('시간', p.time);
  set('종료시간', p.time ? p.endTime : '');
  set('제목', p.title);
  set('메모', p.memo);
  sheet.appendRow(row);
  const rowNum = sheet.getLastRow();
  return withCal({ result: 'success', rowNum: rowNum }, () => syncGeneralEventCalendar(sheet, rowNum));
}

function updateGeneralEventFields(p) {
  const ss = getSS();
  const sheet = getGeneralSheet(ss);
  const rowNum = parseInt(p.rowNum, 10);
  if (!rowNum || rowNum < 2) return { error: '수정할 일정을 특정할 수 없습니다' };
  const data = sheet.getDataRange().getValues();
  if (rowNum > data.length) return { error: '해당 일정을 찾을 수 없습니다 (새로고침 후 다시 시도해주세요)' };
  let headers = data[0];
  const fieldMap = { date: '날짜', time: '시간', endTime: '종료시간', title: '제목', memo: '메모', eventId: '구글캘린더ID' };
  let fields;
  try { fields = JSON.parse(p.fields || '{}'); } catch (e) { return { error: '잘못된 요청입니다' }; }
  let missing = [];
  let savedTo = [];
  Object.keys(fields).forEach(key => {
    const headerName = fieldMap[key];
    if (!headerName) return;
    if (key === 'eventId') headers = ensureHeader(sheet, headerName);
    const idx = findHeader(headers, headerName);
    if (idx === -1) { missing.push(headerName); return; }
    sheet.getRange(rowNum, idx + 1).setValue(fields[key] || '');
    savedTo.push("'" + sheet.getName() + "' " + colLetter(idx + 1) + rowNum);
  });
  SpreadsheetApp.flush();
  if (missing.length) return { error: "'일정' 시트에 " + missing.join(', ') + ' 열이 없습니다' };
  const result = { result: 'success', savedTo: savedTo.join(', ') };
  if (fields.eventId !== undefined) return result;  // ID만 직접 바꾸는 경우엔 캘린더를 건드리지 않음
  return withCal(result, () => syncGeneralEventCalendar(sheet, rowNum));
}

function deleteGeneralEvent(p) {
  const ss = getSS();
  const sheet = getGeneralSheet(ss);
  const rowNum = parseInt(p.rowNum, 10);
  if (!rowNum || rowNum < 2) return { error: '삭제할 일정을 특정할 수 없습니다' };
  const data = sheet.getDataRange().getValues();
  if (rowNum > data.length) return { error: '해당 일정을 찾을 수 없습니다 (새로고침 후 다시 시도해주세요)' };
  const out = { result: 'success' };
  try {
    const h = data[0], row = data[rowNum - 1];
    const idIdx = findHeader(h, '구글캘린더ID');
    const oldId = idIdx === -1 ? '' : String(row[idIdx] || '').trim();
    if (oldId) {
      const hint = { date: toDateStr(row[findHeader(h, '날짜')]), title: String(row[findHeader(h, '제목')] || '').trim() };
      const res = syncCalEvent(oldId, null, hint);
      if (res.deleted) out.calendarDeleted = true;
      if (res.notFound) out.calendarNotFound = true;
    }
  } catch (e) { out.calendarError = e.message; }
  sheet.deleteRow(rowNum);
  return out;
}

function addStudent(p) {
  const ss = getSS();
  const sheet = getStudentSheet(ss);
  if (!sheet) return { error: '학생DB 시트를 찾을 수 없습니다' };
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const nameIdx = getHeaderIndex(headers, ['이름']);
  const name = (p.name || '').toString().trim();
  if (!name) return { error: '이름이 없습니다' };
  for (let i = 1; i < data.length; i++) {
    if (data[i][nameIdx] && data[i][nameIdx].toString().trim() === name) {
      return { error: '이미 존재하는 학생입니다', duplicate: true };
    }
  }
  const row = new Array(headers.length).fill('');
  const set = (names, val) => {
    const idx = getHeaderIndex(headers, names);
    if (idx !== -1) row[idx] = val || '';
  };
  set(['이름'], name);
  set(['학교학년'], p.schoolGrade);
  set(['시험범위'], p.examRange);
  set(['시험날짜'], p.examDate);
  set(['시험기간'], p.examPeriod);
  set(['교과서'], p.textbook);
  sheet.appendRow(row);
  return { result: 'success' };
}

function updateStudent(p) {
  const ss = getSS();
  const sheet = getStudentSheet(ss);
  if (!sheet) return { error: '학생DB 시트를 찾을 수 없습니다' };
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const nameIdx = getHeaderIndex(headers, ['이름']);
  const name = (p.name || '').toString().trim();
  if (!name) return { error: '이름이 없습니다' };
  for (let i = 1; i < data.length; i++) {
    if (data[i][nameIdx] && data[i][nameIdx].toString().trim() === name) {
      const rowNum = i + 1;
      const blankOk = String(p.allowBlank || '') === '1';
      const examNames = ['시험범위', '시험날짜', '시험기간'];
      const setCell = (names, val) => {
        if (val === undefined || val === null) return;
        if (val === '' && !(blankOk && examNames.indexOf(names[0]) !== -1)) return;
        const idx = getHeaderIndex(headers, names);
        if (idx !== -1) sheet.getRange(rowNum, idx + 1).setValue(val);
      };
      setCell(['학교학년'], p.schoolGrade);
      setCell(['시험범위'], p.examRange);
      setCell(['시험날짜'], p.examDate);
      setCell(['시험기간'], p.examPeriod);
      setCell(['교과서'], p.textbook);
      return { result: 'success' };
    }
  }
  return { error: '학생을 찾을 수 없습니다' };
}

// 하루 한 번: 학교 시험이 끝난(마지막 시험 날짜 다음 날부터) 학생의 시험기간·시험날짜·시험범위를 비워서 다음 시험을 새로 넣게 함
function examEndDate_(dateVal, periodVal) {
  const tz = getTZ();
  let best = null;
  const consider = d => { if (d && !isNaN(d) && (!best || d > best)) best = d; };
  let baseYear = Number(Utilities.formatDate(new Date(), tz, 'yyyy'));
  if (dateVal instanceof Date) { consider(dateVal); baseYear = dateVal.getFullYear(); }
  else if (dateVal) {
    const m = String(dateVal).match(/(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) { const d = new Date(+m[1], +m[2] - 1, +m[3]); consider(d); baseYear = +m[1]; }
  }
  const per = String(periodVal || '');
  const re = /(?:(\d{4})[.\-\/]\s*)?(\d{1,2})\s*[\/.월]\s*(\d{1,2})/g;
  let mm, last = null;
  while ((mm = re.exec(per))) last = mm;
  if (last) {
    let y = last[1] ? +last[1] : baseYear;
    let d = new Date(y, +last[2] - 1, +last[3]);
    if (!last[1] && best && d < best && (best - d) > 180 * 864e5) d = new Date(y + 1, +last[2] - 1, +last[3]);
    consider(d);
  }
  return best;
}
function autoClearPastExams_(ss) {
  const props = PropertiesService.getScriptProperties();
  const today = Utilities.formatDate(new Date(), getTZ(), 'yyyy-MM-dd');
  if (props.getProperty('examClearedOn') === today) return;
  props.setProperty('examClearedOn', today);
  const sheet = getStudentSheet(ss);
  if (!sheet) return;
  const data = sheet.getDataRange().getValues();
  const h = data[0];
  const iD = getHeaderIndex(h, ['시험날짜']), iP = getHeaderIndex(h, ['시험기간']), iR = getHeaderIndex(h, ['시험범위']);
  if (iD === -1 && iP === -1) return;
  const todayD = new Date(today + 'T00:00:00');
  for (let i = 1; i < data.length; i++) {
    const end = examEndDate_(iD !== -1 ? data[i][iD] : '', iP !== -1 ? data[i][iP] : '');
    if (!end) continue;
    const endKey = Utilities.formatDate(end, getTZ(), 'yyyy-MM-dd');
    if (endKey >= today) continue;
    [iD, iP, iR].forEach(c => { if (c !== -1) sheet.getRange(i + 1, c + 1).setValue(''); });
  }
}

function deleteStudent(p) {
  const ss = getSS();
  // 삭제는 되돌릴 수 없으므로, 이름이 정확한 학생 시트에서만 지웁니다 (첫 번째 시트로 대신하지 않음)
  const sheet = ss.getSheetByName('학생DB') || ss.getSheetByName('학생목록');
  if (!sheet) return { error: '학생DB 시트를 찾을 수 없습니다' };
  const name = (p.name || '').toString().trim();
  if (!name) return { error: '삭제할 학생 이름이 없습니다' };
  const data = sheet.getDataRange().getValues();
  const nameIdx = getHeaderIndex(data[0], ['이름']);
  if (nameIdx === -1) return { error: '학생DB에 "이름" 열이 없습니다' };
  let deleted = 0;
  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][nameIdx] && data[i][nameIdx].toString().trim() === name) {
      sheet.deleteRow(i + 1);
      deleted++;
    }
  }
  if (!deleted) return { error: name + ' 학생을 찾을 수 없습니다' };
  return { result: 'success', deleted: deleted };
}

// 결석을 "보강 안 함"으로 표시하거나 되돌림 (그 학생의 그 날짜 결석 기록 모두)
function waiveAbsence(p) {
  const sh = getSS().getSheetByName('수업기록');
  if (!sh) return { error: '수업기록 시트를 찾을 수 없습니다' };
  const name = String(p.studentName || '').trim(), date = toDateStr(p.date || '');
  if (!name || !date) return { error: '학생과 결석 날짜가 필요합니다' };
  const headers = ensureHeader(sh, '보강면제');
  const data = sh.getDataRange().getValues();
  const nI = findHeader(headers, '학생이름'), aI = findHeader(headers, '결석일자'), wI = findHeader(headers, '보강면제');
  let n = 0;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][nI] || '').trim() === name && toDateStr(data[i][aI]) === date) {
      sh.getRange(i + 1, wI + 1).setValue(p.waived === 'Y' ? 'Y' : '');
      n++;
    }
  }
  if (!n) return { error: '해당 결석 기록을 찾지 못했습니다' };
  return { result: 'success', updated: n };
}

function addCurriculumBatch(items) {
  const ss = getSS();
  const sheet = getCurriSheet(ss);
  if (!sheet) return { error: '과제DB 시트를 찾을 수 없습니다' };
  const data = sheet.getDataRange().getValues();
  let currentBook = '';
  const existingKeys = new Set();
  for (let i = 1; i < data.length; i++) {
    let book = data[i][0] ? data[i][0].toString().trim() : '';
    let lesson = data[i][1] ? data[i][1].toString().trim() : '';
    if (book !== '') currentBook = book; else book = currentBook;
    if (book && lesson) existingKeys.add(book + '|||' + lesson);
  }
  let added = 0;
  (items || []).forEach(item => {
    const book = (item.book || '').toString().trim();
    const lesson = (item.lesson || '').toString().trim();
    if (!book || !lesson) return;
    const key = book + '|||' + lesson;
    if (existingKeys.has(key)) return;
    sheet.appendRow([book, lesson, item.homework || '', item.commonNotice || '']);
    existingKeys.add(key);
    added++;
  });
  return { result: 'success', added: added, skipped: (items || []).length - added };
}

function updateCurriculum(p) {
  const ss = getSS();
  const sheet = getCurriSheet(ss);
  if (!sheet) return { error: '과제DB 시트를 찾을 수 없습니다' };
  const book = (p.book || '').toString().trim();
  const lesson = (p.lesson || '').toString().trim();
  if (!book || !lesson) return { error: '교재명과 진도단원이 필요합니다' };
  const data = sheet.getDataRange().getValues();
  let currentBook = '';
  for (let i = 1; i < data.length; i++) {
    let rowBook = data[i][0] ? data[i][0].toString().trim() : '';
    let rowLesson = data[i][1] ? data[i][1].toString().trim() : '';
    if (rowBook !== '') currentBook = rowBook; else rowBook = currentBook;
    if (rowBook === book && rowLesson === lesson) {
      const rowNum = i + 1;
      if (p.newLesson !== undefined && p.newLesson !== '') sheet.getRange(rowNum, 2).setValue(p.newLesson);
      if (p.homework !== undefined) sheet.getRange(rowNum, 3).setValue(p.homework);
      if (p.commonNotice !== undefined) sheet.getRange(rowNum, 4).setValue(p.commonNotice);
      return { result: 'success' };
    }
  }
  return { error: '해당 교재/진도를 찾을 수 없습니다' };
}

// 과제DB 줄 지우기 (lessons: JSON 배열 또는 lesson 하나). 교재명이 적힌 첫 줄을 지우면 아래 줄로 교재명을 옮김
function deleteCurriculum(p) {
  const ss = getSS();
  const sheet = getCurriSheet(ss);
  if (!sheet) return { error: '과제DB 시트를 찾을 수 없습니다' };
  const book = (p.book || '').toString().trim();
  let lessons = [];
  try { lessons = p.lessons ? JSON.parse(p.lessons) : []; } catch (err) { lessons = []; }
  if (p.lesson) lessons.push(p.lesson);
  lessons = lessons.map(x => String(x).trim()).filter(Boolean);
  if (!book || !lessons.length) return { error: '교재명과 진도단원이 필요합니다' };
  const want = new Set(lessons);
  const data = sheet.getDataRange().getValues();
  let currentBook = '';
  const rows = [];
  for (let i = 1; i < data.length; i++) {
    let rowBook = data[i][0] ? data[i][0].toString().trim() : '';
    const rowLesson = data[i][1] ? data[i][1].toString().trim() : '';
    const hasBook = rowBook !== '';
    if (hasBook) currentBook = rowBook; else rowBook = currentBook;
    if (rowBook === book && want.has(rowLesson)) rows.push({ i: i, hasBook: hasBook });
  }
  // 아래에서부터 지워야 줄 번호가 안 밀림
  for (let k = rows.length - 1; k >= 0; k--) {
    const r = rows[k];
    const nextRow = r.i + 2; // 시트 줄 번호로 바로 아래 (아래쪽 지울 줄은 이미 지워짐)
    if (r.hasBook && nextRow <= sheet.getLastRow()) {
      const nb = sheet.getRange(nextRow, 1).getValue();
      if (!(nb && nb.toString().trim())) sheet.getRange(nextRow, 1).setValue(book);
    }
    sheet.deleteRow(r.i + 1);
  }
  return { result: 'success', deleted: rows.length };
}

function ensureHeader(sheet, headerName) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  let headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0] || [];
  if (findHeader(headers, headerName) !== -1) return headers;
  const newCol = headers.length + 1;
  sheet.getRange(1, newCol).setValue(headerName);
  headers = headers.concat([headerName]);
  return headers;
}

// 결석·보강 시간 열 (없으면 자동 추가)
function ensureRecordTimeHeaders(sheet) {
  let headers = null;
  ['결석시간', '결석종료시간', '보강종료시간', '보강수업시간', '보강수업종료시간', '구분', '보강대상결석', '보강면제', '과제확인'].forEach(h => { headers = ensureHeader(sheet, h); });
  return headers;
}

function addRecord(p) {
  const ss = getSS();
  let recordSheet = ss.getSheetByName('수업기록');
  const wantedHeaders = ['작성일시', '학생이름', '교재명', '오늘진도', '오늘과제', '알림장내용', '개념암기결과', '객관식점수', '결석일자', '보강일자', '보강시간', '선생님전달사항'];
  if (!recordSheet) {
    recordSheet = ss.insertSheet('수업기록');
    recordSheet.appendRow(wantedHeaders);
  }
  ensureHeader(recordSheet, '알림장내용');
  const headers = ensureRecordTimeHeaders(recordSheet);
  const now = Utilities.formatDate(new Date(), getTZ(), 'yyyy-MM-dd HH:mm:ss');
  const row = new Array(headers.length).fill('');
  const set = (names, val) => {
    const idx = getHeaderIndex(headers, names);
    if (idx !== -1) row[idx] = val || '';
  };
  set(['작성일시'], now);
  set(['학생이름'], p.studentName);
  set(['교재명'], p.textbook);
  set(['오늘진도'], p.progress);
  set(['오늘과제'], p.homework);
  set(['알림장내용'], p.noticeContent);
  set(['개념암기결과'], p.conceptResult);
  set(['객관식점수'], p.quizScore);
  set(['결석일자'], p.absentDate);
  set(['보강일자'], p.makeupDate);
  set(['보강시간'], p.makeupTime);
  set(['결석시간'], p.absentDate ? p.absentTime : '');
  set(['결석종료시간'], p.absentDate && p.absentTime ? p.absentEndTime : '');
  set(['보강종료시간'], p.makeupDate && p.makeupTime ? p.makeupEndTime : '');
  // 1시간 수업 기준 보강: 수업 보강 시간 (나머지는 테스트 보강). 비어 있으면 전체가 수업 보강
  set(['보강수업시간'], p.makeupDate && p.makeupTime ? p.makeupClassTime : '');
  set(['보강수업종료시간'], p.makeupDate && p.makeupTime && p.makeupClassTime ? p.makeupClassEndTime : '');
  set(['선생님전달사항'], p.memo);
  set(['과제확인'], p.hwCheck); // 지난 시간 과제: ○ 해옴 / △ 일부 / ✕ 안 해옴
  set(['구분'], p.kind === 'schedule' ? '일정' : '');
  // 이 보강으로 채운 결석 날짜들 (쉼표로 구분, 여러 개면 보강 한 번으로 여러 결석을 채움)
  set(['보강대상결석'], p.makeupDate ? p.makeupTargets : '');
  recordSheet.appendRow(row);
  const rowNum = recordSheet.getLastRow();
  return withCal({ result: 'success', rowNum: rowNum }, () => syncRecordCalendar(recordSheet, rowNum));
}

function updateRecord(p) {
  const ss = getSS();
  const recordSheet = ss.getSheetByName('수업기록');
  if (!recordSheet) return { error: '수업기록 시트를 찾을 수 없습니다' };
  const rowNum = parseInt(p.rowNum, 10);
  if (!rowNum || rowNum < 2) return { error: '수정할 기록을 특정할 수 없습니다' };
  const dataBefore = recordSheet.getDataRange().getValues();
  if (rowNum > dataBefore.length) return { error: '해당 기록을 찾을 수 없습니다 (시트가 변경된 것 같습니다. 새로고침 후 다시 시도해주세요)' };
  const nameIdxBefore = getHeaderIndex(dataBefore[0], ['학생이름']);
  const rowName = (dataBefore[rowNum - 1][nameIdxBefore] || '').toString().trim();
  const studentName = (p.studentName || '').toString().trim();
  if (studentName && rowName !== studentName) {
    return { error: '해당 기록을 찾을 수 없습니다 (시트가 변경된 것 같습니다. 새로고침 후 다시 시도해주세요)' };
  }
  ensureHeader(recordSheet, '알림장내용');
  const headers = ensureRecordTimeHeaders(recordSheet);
  const now = Utilities.formatDate(new Date(), getTZ(), 'yyyy-MM-dd HH:mm:ss');
  const setCell = (names, val) => {
    const idx = getHeaderIndex(headers, names);
    if (idx !== -1) recordSheet.getRange(rowNum, idx + 1).setValue(val || '');
  };
  setCell(['작성일시'], now);
  setCell(['교재명'], p.textbook);
  setCell(['오늘진도'], p.progress);
  setCell(['오늘과제'], p.homework);
  setCell(['알림장내용'], p.noticeContent);
  setCell(['개념암기결과'], p.conceptResult);
  setCell(['객관식점수'], p.quizScore);
  setCell(['결석일자'], p.absentDate);
  setCell(['보강일자'], p.makeupDate);
  setCell(['보강시간'], p.makeupTime);
  // 예전 버전 앱이 보낸 요청(시간 값 없음)이면 기존 값을 건드리지 않음
  if (p.absentTime !== undefined) setCell(['결석시간'], p.absentDate ? p.absentTime : '');
  if (p.absentEndTime !== undefined) setCell(['결석종료시간'], p.absentDate && p.absentTime ? p.absentEndTime : '');
  if (p.makeupEndTime !== undefined) setCell(['보강종료시간'], p.makeupDate && p.makeupTime ? p.makeupEndTime : '');
  if (p.makeupClassTime !== undefined) setCell(['보강수업시간'], p.makeupDate && p.makeupTime ? p.makeupClassTime : '');
  if (p.makeupClassEndTime !== undefined) setCell(['보강수업종료시간'], p.makeupDate && p.makeupTime && p.makeupClassTime ? p.makeupClassEndTime : '');
  setCell(['선생님전달사항'], p.memo);
  if (p.hwCheck !== undefined) setCell(['과제확인'], p.hwCheck);
  return withCal({ result: 'success', rowNum: rowNum }, () => syncRecordCalendar(recordSheet, rowNum));
}

function updateRecordField(p) {
  const ss = getSS();
  const recordSheet = ss.getSheetByName('수업기록');
  if (!recordSheet) return { error: '수업기록 시트를 찾을 수 없습니다' };
  const rowNum = parseInt(p.rowNum, 10);
  if (!rowNum || rowNum < 2) return { error: '수정할 기록을 특정할 수 없습니다' };
  const data = recordSheet.getDataRange().getValues();
  if (rowNum > data.length) return { error: '해당 기록을 찾을 수 없습니다 (시트가 변경된 것 같습니다. 새로고침 후 다시 시도해주세요)' };
  const headers = data[0];
  const nameIdx = getHeaderIndex(headers, ['학생이름']);
  const rowName = (data[rowNum - 1][nameIdx] || '').toString().trim();
  const studentName = (p.studentName || '').toString().trim();
  if (studentName && rowName !== studentName) {
    return { error: '해당 기록을 찾을 수 없습니다 (시트가 변경된 것 같습니다. 새로고침 후 다시 시도해주세요)' };
  }
  const fieldMap = { absentDate: '결석일자', makeupDate: '보강일자', makeupTime: '보강시간', absentTime: '결석시간', absentEndTime: '결석종료시간', makeupEndTime: '보강종료시간', makeupClassTime: '보강수업시간', makeupClassEndTime: '보강수업종료시간' };
  const headerName = fieldMap[p.field];
  if (!headerName) return { error: '알 수 없는 필드입니다' };
  const idx = getHeaderIndex(headers, [headerName]);
  if (idx === -1) return { error: '해당 열을 찾을 수 없습니다' };
  recordSheet.getRange(rowNum, idx + 1).setValue(p.value || '');
  return withCal({ result: 'success' }, () => syncRecordCalendar(recordSheet, rowNum));
}

function updateRecordFields(p) {
  const ss = getSS();
  const recordSheet = ss.getSheetByName('수업기록');
  if (!recordSheet) return { error: '수업기록 시트를 찾을 수 없습니다' };
  const rowNum = parseInt(p.rowNum, 10);
  if (!rowNum || rowNum < 2) return { error: '수정할 기록을 특정할 수 없습니다' };
  const data = recordSheet.getDataRange().getValues();
  if (rowNum > data.length) return { error: '해당 기록을 찾을 수 없습니다 (시트가 변경된 것 같습니다. 새로고침 후 다시 시도해주세요)' };
  const nameIdxCheck = getHeaderIndex(data[0], ['학생이름']);
  const rowName = (data[rowNum - 1][nameIdxCheck] || '').toString().trim();
  const studentName = (p.studentName || '').toString().trim();
  if (studentName && rowName !== studentName) {
    return { error: '해당 기록을 찾을 수 없습니다 (시트가 변경된 것 같습니다. 새로고침 후 다시 시도해주세요)' };
  }
  const fieldMap = { absentDate: '결석일자', makeupDate: '보강일자', makeupTime: '보강시간', absentTime: '결석시간', absentEndTime: '결석종료시간', makeupEndTime: '보강종료시간', makeupClassTime: '보강수업시간', makeupClassEndTime: '보강수업종료시간', makeupTargets: '보강대상결석', absentEventId: '결석캘린더ID', makeupEventId: '보강캘린더ID', quizScore: '객관식점수' };
  let fields;
  try { fields = JSON.parse(p.fields || '{}'); } catch (e) { return { error: '잘못된 요청입니다' }; }
  let headers = data[0];
  Object.keys(fields).forEach(key => {
    const headerName = fieldMap[key];
    if (!headerName) return;
    headers = ensureHeader(recordSheet, headerName);
    const idx = findHeader(headers, headerName);
    if (idx !== -1) recordSheet.getRange(rowNum, idx + 1).setValue(fields[key] || '');
  });
  if (fields.absentEventId !== undefined || fields.makeupEventId !== undefined) return { result: 'success' };
  // 시험 점수(재시험 통과 표시 등)만 고친 경우 캘린더는 건드리지 않음
  if (Object.keys(fields).every(k => k === 'quizScore')) return { result: 'success' };
  return withCal({ result: 'success' }, () => syncRecordCalendar(recordSheet, rowNum));
}

function deleteRecord(p) {
  const ss = getSS();
  const recordSheet = ss.getSheetByName('수업기록');
  if (!recordSheet) return { error: '수업기록 시트를 찾을 수 없습니다' };
  const rowNum = parseInt(p.rowNum, 10);
  const studentName = (p.studentName || '').toString().trim();
  if (!rowNum || rowNum < 2) return { error: '삭제할 기록을 특정할 수 없습니다' };
  const data = recordSheet.getDataRange().getValues();
  if (rowNum > data.length) return { error: '해당 기록을 찾을 수 없습니다 (시트가 변경된 것 같습니다. 새로고침 후 다시 시도해주세요)' };
  const headers = data[0];
  const nameIdx = getHeaderIndex(headers, ['학생이름']);
  const rowName = (data[rowNum - 1][nameIdx] || '').toString().trim();
  if (studentName && rowName !== studentName) {
    return { error: '해당 기록을 찾을 수 없습니다 (시트가 변경된 것 같습니다. 새로고침 후 다시 시도해주세요)' };
  }
  const out = { result: 'success' };
  const row = data[rowNum - 1];
  [['결석캘린더ID', '결석일자', '결석'], ['보강캘린더ID', '보강일자', '보강']].forEach(([idH, dateH, label]) => {
    const i = findHeader(headers, idH);
    const id = i === -1 ? '' : String(row[i] || '').trim();
    if (!id) return;
    try {
      const res = syncCalEvent(id, null, { date: toDateStr(row[findHeader(headers, dateH)]), title: label + ' - ' + rowName });
      if (res.deleted) out.calendarChanged = true;
      if (res.notFound) out.calendarWarn = (out.calendarWarn ? out.calendarWarn + ' / ' : '') + label + ' 일정을 캘린더에서 찾지 못했습니다';
    } catch (e) { out.calendarError = e.message; }
  });
  recordSheet.deleteRow(rowNum);
  return out;
}

// ================= 구글 캘린더 (서버에서 직접 처리) =================
// 편집기에서 한 번 실행해서 캘린더 권한을 허용해주세요.
function 캘린더권한허용() {
  const cal = CalendarApp.getDefaultCalendar();
  Logger.log('연결된 캘린더: ' + cal.getName());
}

function getCal() { return CalendarApp.getDefaultCalendar(); }

function toDateStr(v) {
  if (!v) return '';
  if (v instanceof Date) return formatDate(v);
  const m = String(v).trim().match(/^(\d{4})[-.\/](\d{1,2})[-.\/](\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}
function toTimeStr(v) {
  if (!v) return '';
  if (v instanceof Date) return formatTimeOnly(v);
  const m = String(v).trim().match(/^(\d{1,2}):(\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}

function findCalEvent(cal, id) {
  if (!id) return null;
  id = String(id).trim();
  // 예전 방식(앱에서 직접 등록)으로 저장된 ID는 뒤에 @google.com이 없습니다
  const tries = id.indexOf('@') === -1 ? [id + '@google.com', id] : [id];
  for (const t of tries) {
    try { const ev = cal.getEventById(t); if (ev) return ev; } catch (e) {}
  }
  return null;
}

function findCalEventByHint(cal, hint) {
  if (!hint || !hint.date || !hint.title) return null;
  try {
    const day = Utilities.parseDate(hint.date + ' 12:00', Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const matches = cal.getEventsForDay(day).filter(e => e.getTitle() === hint.title);
    return matches.length === 1 ? matches[0] : null;
  } catch (e) { return null; }
}

function calEventMatches(ev, want) {
  if (!want.time) {
    if (!ev.isAllDayEvent()) return false;
    return Utilities.formatDate(ev.getAllDayStartDate(), Session.getScriptTimeZone(), 'yyyy-MM-dd') === want.date;
  }
  if (ev.isAllDayEvent()) return false;
  if (Utilities.formatDate(ev.getStartTime(), getTZ(), 'yyyy-MM-dd HH:mm') !== want.date + ' ' + want.time) return false;
  const wantEnd = calEventEnd(want);
  return Math.abs(ev.getEndTime().getTime() - wantEnd.getTime()) < 60000;
}

// 종료시간이 있으면 그 시간, 없으면 시작 + 1시간
function calEventEnd(want) {
  const start = Utilities.parseDate(want.date + ' ' + want.time, getTZ(), 'yyyy-MM-dd HH:mm');
  if (want.end && want.end > want.time) return Utilities.parseDate(want.date + ' ' + want.end, getTZ(), 'yyyy-MM-dd HH:mm');
  return new Date(start.getTime() + 60 * 60 * 1000);
}

function createCalEvent(cal, want) {
  let ev;
  if (want.time) {
    const start = Utilities.parseDate(want.date + ' ' + want.time, getTZ(), 'yyyy-MM-dd HH:mm');
    const end = calEventEnd(want);
    ev = cal.createEvent(want.title, start, end, { description: want.desc || '' });
  } else {
    // 하루 종일 일정: 정오로 만들어 시간대 차이로 날짜가 밀리지 않게
    const d = Utilities.parseDate(want.date + ' 12:00', Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    ev = cal.createAllDayEvent(want.title, d, { description: want.desc || '' });
  }
  return ev.getId();
}

// want = null 이면 기존 일정 삭제. 날짜/시간이 같으면 그대로 두고 제목·설명만 맞춤.
// hint = {date, title} : ID로 못 찾을 때 삭제 대상을 날짜+제목으로 한 번 더 찾음
function syncCalEvent(existingId, want, hint) {
  const cal = getCal();
  let ev = findCalEvent(cal, existingId);
  if (!want) {
    if (!ev && existingId) ev = findCalEventByHint(cal, hint);
    if (ev) {
      ev.deleteEvent();  // 실패하면 오류로 알려줌
      return { id: '', changed: true, deleted: true };
    }
    return { id: '', changed: false, notFound: !!existingId };
  }
  if (ev && calEventMatches(ev, want)) {
    try {
      if (ev.getTitle() !== want.title) ev.setTitle(want.title);
      if ((ev.getDescription() || '') !== (want.desc || '')) ev.setDescription(want.desc || '');
    } catch (e) {}
    return { id: existingId, changed: false };
  }
  if (ev) { try { ev.deleteEvent(); } catch (e) {} }
  return { id: createCalEvent(cal, want), changed: true, created: true };
}

function readRow(sheet, rowNum, headers) {
  const row = sheet.getRange(rowNum, 1, 1, headers.length).getValues()[0];
  return {
    get: name => { const i = findHeader(headers, name); return i === -1 ? '' : row[i]; },
    set: (name, val) => { const i = findHeader(headers, name); if (i !== -1) sheet.getRange(rowNum, i + 1).setValue(val); }
  };
}

// 수업기록 한 행의 결석·보강을 캘린더와 맞춤
function syncRecordCalendar(sheet, rowNum) {
  ensureHeader(sheet, '결석캘린더ID');
  const headers = ensureHeader(sheet, '보강캘린더ID');
  const r = readRow(sheet, rowNum, headers);
  const name = String(r.get('학생이름') || '').trim() || '학생';
  const bl = [r.get('교재명'), r.get('오늘진도')].map(x => String(x || '').trim()).filter(Boolean).join(' ');
  const out = { changed: false, errors: [], warns: [] };

  try {
    const d = toDateStr(r.get('결석일자'));
    const oldId = String(r.get('결석캘린더ID') || '').trim();
    if (d || oldId) {
      const at = d ? toTimeStr(r.get('결석시간')) : '';
      const ae = at ? toTimeStr(r.get('결석종료시간')) : '';
      const res = syncCalEvent(oldId, d ? { date: d, time: at, end: ae, title: '결석 - ' + name, desc: name + ' 결석' + (bl ? ' · ' + bl : '') } : null);
      if (res.id !== oldId) r.set('결석캘린더ID', res.id);
      if (res.changed) out.changed = true;
      if (res.notFound) out.warns.push('결석 일정을 캘린더에서 찾지 못했습니다');
    }
  } catch (e) { out.errors.push('결석: ' + e.message); }

  try {
    const d = toDateStr(r.get('보강일자'));
    const t = d ? toTimeStr(r.get('보강시간')) : '';
    const oldId = String(r.get('보강캘린더ID') || '').trim();
    if (d || oldId) {
      const te = t ? toTimeStr(r.get('보강종료시간')) : '';
      const ct = t ? toTimeStr(r.get('보강수업시간')) : '';
      const ce = ct ? toTimeStr(r.get('보강수업종료시간')) : '';
      const split = ct && ce ? ' (수업 ' + ct + '~' + ce + ', 나머지 테스트)' : '';
      const res = syncCalEvent(oldId, d ? { date: d, time: t, end: te, title: '보강 - ' + name + split, desc: name + ' 보강' + split + (bl ? ' · ' + bl : '') } : null);
      if (res.id !== oldId) r.set('보강캘린더ID', res.id);
      if (res.changed) out.changed = true;
      if (res.notFound) out.warns.push('보강 일정을 캘린더에서 찾지 못했습니다');
    }
  } catch (e) { out.errors.push('보강: ' + e.message); }
  return out;
}

// 일정 시트 한 행을 캘린더와 맞춤
function syncGeneralEventCalendar(sheet, rowNum) {
  const headers = ensureHeader(sheet, '구글캘린더ID');
  const r = readRow(sheet, rowNum, headers);
  const out = { changed: false, errors: [] };
  try {
    const d = toDateStr(r.get('날짜'));
    const t = toTimeStr(r.get('시간'));
    const t2 = t ? toTimeStr(r.get('종료시간')) : '';
    const title = String(r.get('제목') || '').trim();
    const memo = String(r.get('메모') || '').trim();
    const oldId = String(r.get('구글캘린더ID') || '').trim();
    const res = syncCalEvent(oldId, (d && title) ? { date: d, time: t, end: t2, title: title, desc: memo || title } : null);
    if (res.id !== oldId) r.set('구글캘린더ID', res.id);
    out.changed = res.changed;
    out.eventId = res.id;
  } catch (e) { out.errors.push(e.message); }
  return out;
}

// 시트 저장은 성공으로 두고, 캘린더 결과만 덧붙임
function withCal(result, fn) {
  if (!result || result.error) return result;
  try {
    const c = fn();
    if (c.errors && c.errors.length) result.calendarError = c.errors.join(' / ');
    if (c.warns && c.warns.length) result.calendarWarn = c.warns.join(' / ');
    result.calendarChanged = !!c.changed;
  } catch (e) {
    result.calendarError = e.message;
  }
  return result;
}

function syncGeneralEventAction(p) {
  const sheet = getGeneralSheet(getSS());
  const rowNum = parseInt(p.rowNum, 10);
  if (!rowNum || rowNum < 2 || rowNum > sheet.getLastRow()) return { error: '해당 일정을 찾을 수 없습니다' };
  const c = syncGeneralEventCalendar(sheet, rowNum);
  if (c.errors.length) return { error: '캘린더 등록 실패: ' + c.errors.join(' / ') };
  return { result: 'success', eventId: c.eventId };
}

// 캘린더 ID가 빠진 일정을 한 번에 등록 (한 번 호출에 최대 limit건, 앱이 남은 게 없을 때까지 반복 호출)
// 반복 일정까지 한 번에 지우기
function deleteCalSeries(cal, id) {
  id = String(id || '').trim();
  if (!id) return false;
  try { const sr = cal.getEventSeriesById(id); if (sr) { sr.deleteEventSeries(); return true; } } catch (e) {}
  const ev = findCalEvent(cal, id);
  if (ev) { ev.deleteEvent(); return true; }
  return false;
}
// 주간 일정표에서 직접 추가한 학생(추가 수업·테스트)과 이번 주만 옮긴 수업은
// 구글 캘린더에 올리지 않습니다 (캘린더에는 결석·보강·기타일정만).
// 예전 버전에서 올라간 일정이 남아 있으면 지우고 ID를 비웁니다.
function clearRowCalendar(sheet, rowNum) {
  const headers = ensureHeader(sheet, '구글캘린더ID');
  const r = readRow(sheet, rowNum, headers);
  const out = { changed: false, errors: [] };
  const oldId = String(r.get('구글캘린더ID') || '').trim();
  if (!oldId) return out;
  try {
    if (deleteCalSeries(getCal(), oldId)) out.changed = true;
    r.set('구글캘린더ID', '');
  } catch (e) { out.errors.push(e.message); }
  return out;
}
function syncTtAddCalendar(sheet, rowNum) { return clearRowCalendar(sheet, rowNum); }
function syncTtOverrideCalendar(sheet, rowNum) { return clearRowCalendar(sheet, rowNum); }
// 편집기에서 한 번 ▶실행: 예전 버전에서 캘린더에 올라간 추가 수업·테스트·옮긴 수업 일정을 모두 지움
function 추가수업캘린더정리() {
  const ss = getSS();
  let n = 0;
  ['시간표추가', '시간표변경'].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    for (let i = 2; i <= sh.getLastRow(); i++) { if (clearRowCalendar(sh, i).changed) n++; }
  });
  Logger.log('캘린더에서 지운 일정: ' + n + '개');
  return n;
}

function syncMissingCalendar(p) {
  const ss = getSS();
  const fromDate = toDateStr(p.fromDate || '');
  const limit = Math.min(parseInt(p.limit, 10) || 20, 40);
  const inRange = d => d && (!fromDate || d >= fromDate);
  let done = 0, remaining = 0;
  const errors = [];

  const gSheet = getGeneralSheet(ss);
  const gHeaders = ensureHeader(gSheet, '구글캘린더ID');
  const gData = gSheet.getDataRange().getValues();
  const gDate = findHeader(gHeaders, '날짜'), gTitle = findHeader(gHeaders, '제목'), gId = findHeader(gHeaders, '구글캘린더ID');
  for (let i = 1; i < gData.length; i++) {
    const d = toDateStr(gData[i][gDate]);
    if (!inRange(d) || !String(gData[i][gTitle] || '').trim() || String(gData[i][gId] || '').trim()) continue;
    if (done >= limit) { remaining++; continue; }
    const c = syncGeneralEventCalendar(gSheet, i + 1);
    if (c.errors.length) errors.push('일정 ' + (i + 1) + '행: ' + c.errors.join(', ')); else done++;
    Utilities.sleep(150);
  }

  const rSheet = ss.getSheetByName('수업기록');
  if (rSheet && rSheet.getLastRow() > 1) {
    ensureHeader(rSheet, '결석캘린더ID');
    const rHeaders = ensureHeader(rSheet, '보강캘린더ID');
    const rData = rSheet.getDataRange().getValues();
    const aD = findHeader(rHeaders, '결석일자'), aId = findHeader(rHeaders, '결석캘린더ID');
    const mD = findHeader(rHeaders, '보강일자'), mId = findHeader(rHeaders, '보강캘린더ID');
    for (let i = 1; i < rData.length; i++) {
      const needA = aD !== -1 && inRange(toDateStr(rData[i][aD])) && !String(rData[i][aId] || '').trim();
      const needM = mD !== -1 && inRange(toDateStr(rData[i][mD])) && !String(rData[i][mId] || '').trim();
      if (!needA && !needM) continue;
      if (done >= limit) { remaining++; continue; }
      const c = syncRecordCalendar(rSheet, i + 1);
      if (c.errors.length) errors.push('수업기록 ' + (i + 1) + '행: ' + c.errors.join(', ')); else done++;
      Utilities.sleep(150);
    }
  }

  // 추가 수업·테스트·옮긴 수업은 캘린더에 올리지 않음 — 예전에 올라간 것이 있으면 정리
  let cleaned = 0;
  try { cleaned = 추가수업캘린더정리(); } catch (e) { errors.push('추가 수업 일정 정리: ' + e.message); }
  return { result: 'success', done: done, remaining: remaining, errors: errors, cleaned: cleaned };
}

function formatDate(dateObj) {
  if (!dateObj) return '';
  if (dateObj instanceof Date) {
    return Utilities.formatDate(dateObj, getTZ(), 'yyyy-MM-dd');
  }
  return dateObj.toString();
}

function formatDateTime(dateObj) {
  if (!dateObj) return '';
  if (dateObj instanceof Date) {
    return Utilities.formatDate(dateObj, getTZ(), 'yyyy-MM-dd HH:mm:ss');
  }
  return dateObj.toString();
}

function formatTimeOnly(dateObj) {
  if (!dateObj) return '';
  if (dateObj instanceof Date) {
    return Utilities.formatDate(dateObj, getTZ(), 'HH:mm');
  }
  return dateObj.toString();
}


// ================= 구글 시트 자동 백업 =================
// 드라이브의 "수업노트 백업" 폴더에 시트 사본을 만들고, 가장 최근 8개만 남깁니다.
// 매주 자동 백업을 켜려면 Apps Script 편집기에서 '주간백업설정'을 한 번 실행하세요.
const BACKUP_FOLDER_NAME = '수업노트 백업';
const BACKUP_KEEP = 8;
function backupSpreadsheet() {
  try {
    const ss = getSS();
    const file = DriveApp.getFileById(ss.getId());
    const it = DriveApp.getFoldersByName(BACKUP_FOLDER_NAME);
    const folder = it.hasNext() ? it.next() : DriveApp.createFolder(BACKUP_FOLDER_NAME);
    const stamp = Utilities.formatDate(new Date(), getTZ(), 'yyyy-MM-dd HH-mm');
    const copy = file.makeCopy(ss.getName() + ' 백업 ' + stamp, folder);
    // 오래된 백업 정리
    const files = [];
    const fi = folder.getFiles();
    while (fi.hasNext()) { const f = fi.next(); if (f.getName().indexOf(' 백업 ') !== -1) files.push(f); }
    files.sort((a, b) => b.getDateCreated() - a.getDateCreated());
    files.slice(BACKUP_KEEP).forEach(f => f.setTrashed(true));
    PropertiesService.getScriptProperties().setProperty('LAST_BACKUP', Utilities.formatDate(new Date(), getTZ(), 'yyyy-MM-dd HH:mm'));
    return { result: 'success', name: copy.getName(), url: copy.getUrl(), folderUrl: folder.getUrl(), kept: Math.min(files.length, BACKUP_KEEP) };
  } catch (e) {
    return { error: '백업 실패: ' + e.message + ' (Apps Script에서 "주간백업설정"을 한 번 실행해 드라이브 권한을 허용해주세요)' };
  }
}
// 편집기에서 한 번 실행: 매주 일요일 새벽 3시에 자동 백업
function 주간백업설정() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === '자동백업') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('자동백업').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(3).create();
  const r = backupSpreadsheet();
  Logger.log(r.error || ('매주 일요일 새벽 자동 백업을 켰고, 지금 첫 백업을 만들었습니다: ' + r.name));
}
function 자동백업() { backupSpreadsheet(); }
function 주간백업끄기() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === '자동백업') ScriptApp.deleteTrigger(t); });
  Logger.log('자동 백업을 껐습니다');
}


// ================= 오래된 수업기록 정리 =================
// 수업기록 시트에서 오래된 줄을 지웁니다. 지운 줄은 '수업기록 보관' 시트로 옮겨 두어 필요하면 되살릴 수 있습니다.
// 결석·보강이 적힌 줄은 보강 남음 계산이 틀어지지 않도록 RECORD_ABSENCE_KEEP_DAYS일 동안은 남깁니다.
const RECORD_KEEP_DAYS = 30;          // 자동 정리: 30일 지난 기록
const RECORD_ABSENCE_KEEP_DAYS = 60;  // 결석·보강 기록은 60일까지 남김
// 기록은 계절(12~2월 / 3~5월 / 6~8월 / 9~11월) 단위로 지금 계절 + 바로 전 계절까지 남김
// 예: 12월이면 9월 1일부터 남김, 3월이면 12월 1일부터 남김
function seasonKeepFrom_() {
  const now = new Date();
  let y = Number(Utilities.formatDate(now, getTZ(), 'yyyy')), m = Number(Utilities.formatDate(now, getTZ(), 'M'));
  let start = m === 12 ? 12 : m <= 2 ? 12 : m <= 5 ? 3 : m <= 8 ? 6 : 9;   // 지금 계절 시작 달
  let sy = (m <= 2) ? y - 1 : y;
  let pm = start - 3, py = sy;                                              // 바로 전 계절 시작 달
  if (pm <= 0) { pm += 12; py -= 1; }
  return py + '-' + ('0' + pm).slice(-2) + '-01';
}
function seasonKeepDays_() {
  const from = new Date(seasonKeepFrom_() + 'T00:00:00+09:00');
  return Math.max(RECORD_KEEP_DAYS, Math.ceil((Date.now() - from.getTime()) / 86400000));
}
// 보관 시트로 옮겨졌던 기록 중 남길 기간 안의 것은 수업기록으로 되돌림 (기간이 바뀔 때 한 번)
function restoreArchivedSince_(fromDate) {
  const ss = getSS();
  const ar = ss.getSheetByName('수업기록 보관'), sh = ss.getSheetByName('수업기록');
  if (!ar || !sh || ar.getLastRow() < 2) return 0;
  const adata = ar.getDataRange().getValues(), ah = adata[0];
  const iW = ah.indexOf('작성일시'); if (iW === -1) return 0;
  const sHead = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  ah.forEach(h => { if (h && sHead.indexOf(h) === -1) { sh.getRange(1, sHead.length + 1).setValue(h); sHead.push(h); } });
  const back = [], stay = [];
  for (let i = 1; i < adata.length; i++) {
    const r = adata[i];
    if (r.every(v => v === '' || v === null)) continue;
    (toDateStr(r[iW]) >= fromDate ? back : stay).push(r);
  }
  if (!back.length) return 0;
  const rows = back.map(r => sHead.map(h => { const k = ah.indexOf(h); return k === -1 ? '' : r[k]; }));
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, sHead.length).setValues(rows);
  const lastRow = ar.getLastRow(), lastCol = ar.getLastColumn();
  ar.getRange(2, 1, lastRow - 1, lastCol).clearContent();
  if (stay.length) ar.getRange(2, 1, stay.length, lastCol).setValues(stay.map(r => { const x = r.slice(0, lastCol); while (x.length < lastCol) x.push(''); return x; }));
  if (lastRow - 1 > stay.length) ar.deleteRows(stay.length + 2, lastRow - 1 - stay.length);
  return back.length;
}
function autoPurgeRecords() {
  try {
    const props = PropertiesService.getScriptProperties();
    const from = seasonKeepFrom_();
    if (props.getProperty('RESTORED_FROM') !== from) {
      const lock = LockService.getScriptLock();
      if (lock.tryLock(20000)) {
        try { if (props.getProperty('RESTORED_FROM') !== from) { restoreArchivedSince_(from); props.setProperty('RESTORED_FROM', from); } }
        finally { lock.releaseLock(); }
      }
    }
    const today = formatDate(new Date());
    if (props.getProperty('LAST_RECORD_PURGE') === today) return;
    props.setProperty('LAST_RECORD_PURGE', today);
    purgeOldRecords(seasonKeepDays_(), Math.max(RECORD_ABSENCE_KEEP_DAYS, seasonKeepDays_()));
  } catch (e) {}
}
function purgeOldRecords(keepDays, absenceKeepDays) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = getSS();
    const sh = ss.getSheetByName('수업기록');
    if (!sh || sh.getLastRow() < 2) return { result: 'success', removed: 0, kept: 0 };
    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const iW = getHeaderIndex(headers, ['작성일시']), iA = getHeaderIndex(headers, ['결석일자']), iM = getHeaderIndex(headers, ['보강일자']), iQ = getHeaderIndex(headers, ['객관식점수']);
    if (iW === -1) return { error: '수업기록 시트에서 작성일시 열을 찾지 못했습니다' };
    const dayKey = n => formatDate(new Date(Date.now() - n * 86400000));
    const cut = dayKey(keepDays), absCut = dayKey(absenceKeepDays);
    const keep = [], removed = [];
    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      if (r.every(v => v === '' || v === null)) continue;
      const w = toDateStr(r[iW]);
      const a = [iA !== -1 ? toDateStr(r[iA]) : '', iM !== -1 ? toDateStr(r[iM]) : ''].filter(Boolean).sort().pop() || '';
      // 아직 통과 못 한 재시험 기록은 날짜가 지나도 남김
      const q = iQ !== -1 ? String(r[iQ] || '') : '';
      const retestPending = /재시험/.test(q) && !/통과/.test(q);
      const stay = !w || w >= cut || (a && a >= absCut) || retestPending;
      (stay ? keep : removed).push(r);
    }
    if (!removed.length) return { result: 'success', removed: 0, kept: keep.length };
    // 보관 시트로 옮기기 (머리글 이름에 맞춰)
    let ar = ss.getSheetByName('수업기록 보관');
    if (!ar) { ar = ss.insertSheet('수업기록 보관'); ar.getRange(1, 1, 1, headers.length).setValues([headers]); }
    let ah = ar.getRange(1, 1, 1, Math.max(1, ar.getLastColumn())).getValues()[0];
    headers.forEach(h => { if (h && ah.indexOf(h) === -1) { ar.getRange(1, ah.length + 1).setValue(h); ah.push(h); } });
    const rows = removed.map(r => ah.map(h => { const k = headers.indexOf(h); return k === -1 ? '' : r[k]; }));
    ar.getRange(ar.getLastRow() + 1, 1, rows.length, ah.length).setValues(rows);
    // 수업기록 시트는 남길 줄만 다시 쓰기
    const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    sh.getRange(2, 1, lastRow - 1, lastCol).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, lastCol).setValues(keep.map(r => { const x = r.slice(0, lastCol); while (x.length < lastCol) x.push(''); return x; }));
    if (keep.length && lastRow - 1 > keep.length) sh.deleteRows(keep.length + 2, lastRow - 1 - keep.length);
    return { result: 'success', removed: removed.length, kept: keep.length };
  } finally { lock.releaseLock(); }
}

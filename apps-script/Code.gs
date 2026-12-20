/**
 * 핑크유미2 저택 웹앱 ↔ 구글 시트·드라이브 실시간 브릿지 (Google Apps Script)
 * ============================================================================
 * 이 파일은 '핑크유미2 저택' 웹앱(apps-script/Code.gs)의 복사본이자
 * 구글 Apps Script 편집기에 그대로 붙여넣는 무료 연결 다리 코드입니다.
 *
 * ■ 붙여넣는 방법 (3단계)
 *   1) 구글 시트(꿈꾸는 다락방 피클 우편함)를 연 상태에서
 *      [확장 프로그램] → [Apps Script] 를 엽니다.
 *   2) 편집기의 기존 내용을 모두 지우고 이 코드 전체를 붙여넣은 뒤 저장(💾)합니다.
 *   3) 오른쪽 위 [배포] → [새 배포] →
 *        · 유형 선택: 웹 앱
 *        · 설명: 핑크유미2 저택 브릿지 (아무 이름)
 *        · 실행 계정: 나
 *        · 액세스 권한이 있는 사용자: 모든 사용자
 *      → [배포] → 권한 승인(고급 → 안전하지 않은 페이지로 이동 → 허용) →
 *      나온 주소(https://script.google.com/macros/s/.../exec)를 복사해
 *      저택 웹앱 [📁 자료 창고] → [🔗 실시간 시트·드라이브 브릿지 연결]에 붙여넣고
 *      [연결 테스트] → [저장] 합니다.
 *
 * ■ 개인정보 안내
 *   이 파일에는 시트 ID·드라이브 폴더 ID·이메일·전화번호가 들어 있지 않습니다.
 *   - 시트에서 [확장 프로그램 → Apps Script]로 열면 시트 ID 없이 바로 연결됩니다.
 *     (따로 만든 스크립트라면 아래 CONFIG.SPREADSHEET_ID 에 시트 ID를 넣어 주세요.)
 *   - 드라이브 폴더는 이름이 '핑크유미2'인 폴더를 자동으로 찾습니다.
 *     자동으로 못 찾거나 폴더가 여러 개면 CONFIG.DRIVE_FOLDER_ID 에 폴더 ID를 넣어 주세요.
 *
 * ■ API
 *   GET  …/exec                 → { ok, ts, sheet, tasks[], root, rootFiles[], folders[], warnings[] }
 *   GET  …/exec?action=ping     → 위와 같음 + pong:true (연결 테스트용)
 *   GET  …/exec?callback=fn     → JSONP 응답 (브라우저 fetch 가 막힐 때 대비)
 *   POST …/exec  (본문 JSON 또는 form)
 *      { "action": "add", "content": "지시 내용", "target": "담당 대상", "note": "비고" }
 *        → '핑크유미2' 시트 다음 빈 행에 번호=다음 번호, 상태='대기',
 *          지시 내용='[웹앱-YYYYMMDD-NN] 지시 내용', 비고='담당 대상 · 비고' 로 추가
 *      { "action": "update", "no": "3", "status": "처리중", "report": "보고 내용" }
 *        → 해당 번호 행의 상태·보고를 수정하고 '보고 시각'을 현재 시각으로 기록
 *
 *   브라우저 POST 는 CORS 사전요청(OPTIONS)을 피하려고 Content-Type 을 text/plain 으로 보냅니다.
 *   (Apps Script 웹앱은 doGet/doPost 만 지원하고 OPTIONS 를 지원하지 않습니다.)
 */

var CONFIG = {
  SHEET_NAME: '핑크유미2',        // 작업 탭 이름 (헤더 '번호'·'상태' 행을 자동으로 찾습니다)
  SPREADSHEET_ID: '',             // 비워두면 이 스크립트가 붙어 있는(컨테이너) 스프레드시트 사용
  DRIVE_FOLDER_ID: '',            // 비워두면 드라이브에서 '핑크유미2' 폴더 자동 탐색
  DRIVE_FOLDER_NAME: '핑크유미2', // 자동 탐색할 드라이브 폴더 이름
  MAX_FILES_PER_FOLDER: 30,       // 폴더마다 돌려줄 최근 파일 수
  MAX_ROWS: 500,                  // 시트에서 읽을 최대 작업 행 수
  WEBAPP_CODE: '웹앱'             // 지시 내용 앞에 붙는 고유표 접두어 [웹앱-YYYYMMDD-NN]
};

/* ========================================================================== */
/* doGet : 시트 작업 목록 + 드라이브 폴더·파일 목록                           */
/* ========================================================================== */

function doGet(e) {
  var params = (e && e.parameter) || {};
  var cb = params.callback ? String(params.callback).replace(/[^\w$.]/g, '') : '';
  try {
    var ss = getSpreadsheet_();
    var sheet = getTaskSheet_(ss);
    var layout = readLayout_(sheet);
    var tz = getTimeZone_(ss);

    var out = {
      ok: true,
      ts: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss'),
      sheet: { name: sheet.getName(), title: ss.getName() },
      tasks: readTasks_(sheet, layout, tz),
      root: null,
      rootFiles: [],
      folders: [],
      warnings: []
    };

    try {
      var drive = readDrive_(tz);
      out.root = drive.root;
      out.rootFiles = drive.rootFiles;
      out.folders = drive.folders;
      if (drive.warning) out.warnings.push(drive.warning);
    } catch (errDrive) {
      out.warnings.push('드라이브 폴더를 읽지 못했어요: ' + errorMessage_(errDrive));
    }

    if (params.action === 'ping') out.pong = true;
    return output_(out, cb);
  } catch (err) {
    return output_({ ok: false, error: errorMessage_(err), ts: new Date().toISOString() }, cb);
  }
}

/* ========================================================================== */
/* doPost : 새 지시 추가(add) / 상태·보고 수정(update)                         */
/* ========================================================================== */

function doPost(e) {
  try {
    var body = parsePostBody_(e);
    var action = String(body.action || 'add');

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var ss = getSpreadsheet_();
      var sheet = getTaskSheet_(ss);
      var layout = readLayout_(sheet);

      if (action === 'add') return output_(addTask_(ss, sheet, layout, body));
      if (action === 'update') return output_(updateTask_(ss, sheet, layout, body));
      return output_({ ok: false, error: '알 수 없는 요청이에요 (action=' + action + ')' });
    } finally {
      try { lock.releaseLock(); } catch (errLock) {}
    }
  } catch (err) {
    return output_({ ok: false, error: errorMessage_(err) });
  }
}

function parsePostBody_(e) {
  var body = null;
  if (e && e.postData && e.postData.contents) {
    var raw = String(e.postData.contents);
    try {
      var parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') body = parsed;
    } catch (err) {
      body = null;   // JSON 이 아니면 form 인코딩으로 받는다
    }
  }
  if (!body) {
    body = {};
    var p = (e && e.parameter) || {};
    for (var k in p) {
      if (Object.prototype.hasOwnProperty.call(p, k)) body[k] = p[k];
    }
  }
  if (!body.action && e && e.parameter && e.parameter.action) body.action = e.parameter.action;
  return body;
}

/* ========================================================================== */
/* 시트 읽기·쓰기                                                              */
/* ========================================================================== */

function getSpreadsheet_() {
  if (CONFIG.SPREADSHEET_ID) return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  var activeFile = null;
  try { activeFile = SpreadsheetApp.getActive(); } catch (err) {}
  if (activeFile && activeFile.getId) return SpreadsheetApp.openById(activeFile.getId());
  throw new Error('스프레드시트를 열지 못했어요. 시트의 [확장 프로그램 → Apps Script]로 코드를 넣거나 CONFIG.SPREADSHEET_ID를 설정해 주세요.');
}

function getTaskSheet_(ss) {
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (sheet) return sheet;
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (String(sheets[i].getName()).trim() === String(CONFIG.SHEET_NAME).trim()) return sheets[i];
  }
  throw new Error("'" + CONFIG.SHEET_NAME + "' 탭을 찾지 못했어요. 시트 탭 이름을 확인해 주세요.");
}

/**
 * 헤더 행('번호'·'상태'가 함께 있는 행)을 자동으로 찾아 열 위치를 돌려준다.
 * 실제 시트: 위쪽에 제목·안내 행들이 있고, 7행쯤에
 *   번호 | 상태 | 지시 내용 (유미/대장님) | 보고 (핑크1호·핑크2호) | 보고 시각 | 비고
 * 헤더가 있는 행에서부터 열 이름을 찾으므로 헤더 순서가 바뀌어도 동작한다.
 */
function readLayout_(sheet) {
  var lastRow = Math.max(sheet.getLastRow(), 1);
  var lastCol = Math.max(sheet.getLastColumn(), 6);
  var scan = Math.min(lastRow, 40);
  var values = sheet.getRange(1, 1, scan, lastCol).getValues();

  var headerRow = -1;
  var header = null;
  for (var i = 0; i < values.length; i++) {
    var cells = values[i].map(trim_);
    if (cells.indexOf('번호') >= 0 && cells.indexOf('상태') >= 0) {
      headerRow = i + 1;   // 1부터 세는 행 번호
      header = cells;
      break;
    }
  }
  if (headerRow < 0 || !header) {
    throw new Error("'" + CONFIG.SHEET_NAME + "' 탭에서 '번호'·'상태' 헤더 행을 찾지 못했어요.");
  }

  function findCol(pred, fallback) {
    for (var j = 0; j < header.length; j++) {
      if (pred(String(header[j] || ''))) return j;
    }
    return fallback;
  }

  var cols = {
    no:      findCol(function (h) { return h === '번호' || h.indexOf('번호') === 0; }, 0),
    status:  findCol(function (h) { return h === '상태' || h.indexOf('상태') === 0; }, 1),
    content: findCol(function (h) { return h.indexOf('지시') === 0; }, 2),
    report:  findCol(function (h) { return h.indexOf('보고') === 0 && h.indexOf('시각') < 0 && h.indexOf('시간') < 0; }, 3),
    time:    findCol(function (h) { return h.indexOf('시각') >= 0 || h.indexOf('시간') >= 0; }, 4),
    note:    findCol(function (h) { return h.indexOf('비고') === 0 || h.indexOf('메모') === 0; }, 5)
  };

  return {
    headerRow: headerRow,
    cols: cols,
    lastCol: Math.max(lastCol, 6),
    width: Math.max(lastCol, 6, cols.no + 1, cols.status + 1, cols.content + 1, cols.report + 1, cols.time + 1, cols.note + 1)
  };
}

function readTasks_(sheet, layout, tz) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= layout.headerRow) return [];
  var count = Math.min(lastRow - layout.headerRow, CONFIG.MAX_ROWS);
  if (count <= 0) return [];
  var width = layout.width;
  var values = sheet.getRange(layout.headerRow + 1, 1, count, width).getValues();
  var c = layout.cols;
  var tasks = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var no = cellText_(row[c.no], tz);
    var status = trim_(cellText_(row[c.status], tz));
    var content = trim_(cellText_(row[c.content], tz));
    var report = trim_(cellText_(row[c.report], tz));
    var time = trim_(cellText_(row[c.time], tz));
    var note = trim_(cellText_(row[c.note], tz));

    if (!no && !status && !content && !report && !time && !note) continue;  // 빈 행
    if (!no && !content) continue;                                          // 작업 행이 아님

    tasks.push({
      no: no,
      status: status || '대기',
      content: content,
      report: report,
      reported_at: time,
      note: note,
      row: layout.headerRow + 1 + i
    });
  }
  return tasks;
}

function addTask_(ss, sheet, layout, body) {
  var content = trim_(body.content);
  if (!content) return { ok: false, error: '지시 내용이 비어 있어요.' };
  var target = trim_(body.target);
  var noteIn = trim_(body.note);

  var tz = getTimeZone_(ss);
  var now = new Date();
  var today = Utilities.formatDate(now, tz, 'yyyyMMdd');
  var stamp = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm');

  var startRow = layout.headerRow + 1;
  var lastRow = sheet.getLastRow();
  var count = lastRow >= startRow ? Math.min(lastRow - startRow + 1, CONFIG.MAX_ROWS) : 0;
  var width = layout.width;
  var c = layout.cols;
  var rows = count > 0 ? sheet.getRange(startRow, 1, count, width).getValues() : [];

  var prefix = '[' + CONFIG.WEBAPP_CODE + '-' + today + '-';
  var maxNo = 0;
  var seqToday = 0;
  var firstEmptyRow = 0;

  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var cellsTxt = [];
    var allEmpty = true;
    for (var j = 0; j < width; j++) {
      var t = trim_(cellText_(r[j], tz));
      cellsTxt.push(t);
      if (t) allEmpty = false;
    }
    if (allEmpty && !firstEmptyRow) firstEmptyRow = startRow + i;

    var noDigits = cellsTxt[c.no] ? cellsTxt[c.no].replace(/[^0-9]/g, '') : '';
    if (noDigits) {
      var num = parseInt(noDigits, 10);
      if (!isNaN(num) && num > maxNo) maxNo = num;
    }
    if (cellsTxt[c.content] && cellsTxt[c.content].indexOf(prefix) >= 0) seqToday++;
  }

  var targetRow = firstEmptyRow || (startRow + rows.length);
  if (sheet.getMaxRows() < targetRow) {
    sheet.insertRowsAfter(sheet.getMaxRows(), targetRow - sheet.getMaxRows());
  }

  var seq = ('0' + (seqToday + 1)).slice(-2);
  var code = '[' + CONFIG.WEBAPP_CODE + '-' + today + '-' + seq + ']';
  var nextNo = String(maxNo + 1);
  var contentOut = code + ' ' + content;

  var noteParts = [];
  if (target) noteParts.push('담당 대상 · ' + target);
  if (noteIn) noteParts.push(noteIn);
  noteParts.push('웹앱 등록');
  var noteOut = noteParts.join(' · ');

  var out = [];
  for (var k = 0; k < width; k++) out.push('');
  out[c.no] = nextNo;
  out[c.status] = '대기';
  out[c.content] = contentOut;
  out[c.report] = '';
  out[c.time] = '';
  out[c.note] = noteOut;

  sheet.getRange(targetRow, 1, 1, width).setValues([out]);

  return {
    ok: true,
    ts: stamp,
    code: code,
    task: {
      no: nextNo,
      status: '대기',
      content: contentOut,
      report: '',
      reported_at: '',
      note: noteOut,
      row: targetRow
    }
  };
}

function updateTask_(ss, sheet, layout, body) {
  var no = trim_(body.no);
  var wantRow = parseInt(body.row, 10);
  var tz = getTimeZone_(ss);
  var c = layout.cols;
  var width = layout.width;
  var tasks = readTasks_(sheet, layout, tz);

  var target = null;
  for (var i = 0; i < tasks.length; i++) {
    if (no && String(tasks[i].no) === no) { target = tasks[i]; break; }
  }
  if (!target && wantRow > layout.headerRow) {
    for (var j = 0; j < tasks.length; j++) {
      if (tasks[j].row === wantRow) { target = tasks[j]; break; }
    }
  }
  if (!target) return { ok: false, error: '시트에서 ' + (no || wantRow || '?') + '번 작업을 찾지 못했어요.' };

  var rowNum = target.row;
  var cur = sheet.getRange(rowNum, 1, 1, width).getValues()[0];
  var changed = [];

  if (typeof body.status === 'string' && trim_(body.status)) {
    cur[c.status] = trim_(body.status);
    changed.push('상태');
  }
  if (typeof body.report === 'string') {
    cur[c.report] = body.report;
    changed.push('보고');
  }
  if (!changed.length) return { ok: false, error: '수정할 내용(status 또는 report)이 없어요.' };

  var stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  cur[c.time] = stamp;
  sheet.getRange(rowNum, 1, 1, width).setValues([cur]);

  return {
    ok: true,
    ts: stamp,
    changed: changed,
    task: {
      no: target.no,
      status: trim_(cellText_(cur[c.status], tz)) || '대기',
      content: trim_(cellText_(cur[c.content], tz)),
      report: trim_(cellText_(cur[c.report], tz)),
      reported_at: trim_(cellText_(cur[c.time], tz)),
      note: trim_(cellText_(cur[c.note], tz)),
      row: rowNum
    }
  };
}

/* ========================================================================== */
/* 드라이브 읽기 : 루트(핑크유미2) + 하위 4종 폴더와 파일 목록               */
/* ========================================================================== */

function readDrive_(tz) {
  var root = findRootFolder_();
  if (!root) {
    return {
      root: null,
      rootFiles: [],
      folders: [],
      warning: "드라이브에서 '" + CONFIG.DRIVE_FOLDER_NAME + "' 폴더를 찾지 못했어요. CONFIG.DRIVE_FOLDER_ID에 폴더 ID를 넣어 주세요."
    };
  }

  var rootInfo = { id: root.getId(), name: root.getName(), url: root.getUrl() };
  var rootFiles = listFiles_(root, tz);
  var folders = [];
  var it = root.getFolders();
  var guard = 0;
  while (it.hasNext() && guard < 100) {
    guard++;
    var f = it.next();
    try { if (f.isTrashed && f.isTrashed()) continue; } catch (errT) {}
    folders.push({
      id: f.getId(),
      name: f.getName(),
      url: f.getUrl(),
      files: listFiles_(f, tz)
    });
  }
  folders.sort(function (a, b) { return a.name < b.name ? -1 : (a.name > b.name ? 1 : 0); });

  return { root: rootInfo, rootFiles: rootFiles, folders: folders, warning: '' };
}

function findRootFolder_() {
  if (CONFIG.DRIVE_FOLDER_ID) {
    try { return DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID); } catch (errId) {}
  }
  var it = DriveApp.getFoldersByName(CONFIG.DRIVE_FOLDER_NAME);
  var best = null;
  var bestScore = -1;
  var guard = 0;
  while (it.hasNext() && guard < 50) {
    guard++;
    var f = it.next();
    try { if (f.isTrashed && f.isTrashed()) continue; } catch (errT) {}
    var score = 0;
    var subs = f.getFolders();
    var g = 0;
    while (subs.hasNext() && g < 20) {
      g++;
      if (/^0[1-4]_/.test(subs.next().getName())) score++;
    }
    if (score > bestScore) { bestScore = score; best = f; }
  }
  return best;
}

function listFiles_(folder, tz) {
  var files = [];
  var it = folder.getFiles();
  var guard = 0;
  while (it.hasNext() && files.length < CONFIG.MAX_FILES_PER_FOLDER && guard < 400) {
    guard++;
    var f = it.next();
    try { if (f.isTrashed && f.isTrashed()) continue; } catch (errT) {}
    var mime = '';
    try { mime = f.getMimeType(); } catch (errM) {}
    var updated = '';
    try { updated = Utilities.formatDate(f.getLastUpdated(), tz, 'yyyy-MM-dd HH:mm'); } catch (errU) {}
    files.push({
      name: f.getName(),
      url: f.getUrl(),
      updated: updated,
      mime: shortMime_(mime)
    });
  }
  files.sort(function (a, b) { return a.updated < b.updated ? 1 : (a.updated > b.updated ? -1 : 0); });
  return files;
}

function shortMime_(m) {
  m = String(m || '');
  if (m === 'application/vnd.google-apps.folder') return '폴더';
  if (m === 'application/vnd.google-apps.spreadsheet') return '스프레드시트';
  if (m === 'application/vnd.google-apps.document') return '문서';
  if (m === 'application/vnd.google-apps.presentation') return '프레젠테이션';
  if (m.indexOf('image/') === 0) return '이미지';
  if (m.indexOf('video/') === 0) return '영상';
  if (m.indexOf('audio/') === 0) return '오디오';
  if (m === 'application/pdf') return 'PDF';
  if (m.indexOf('text/') === 0) return '텍스트';
  return m ? '파일' : '';
}

/* ========================================================================== */
/* 공통 도우미                                                                 */
/* ========================================================================== */

function output_(obj, callback) {
  var txt = JSON.stringify(obj);
  if (callback) {
    return ContentService.createTextOutput(callback + '(' + txt + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  // ContentService.MimeType.JSON → CORS 허용(*), 브라우저 fetch 로 읽을 수 있음
  return ContentService.createTextOutput(txt).setMimeType(ContentService.MimeType.JSON);
}

function getTimeZone_(ss) {
  try {
    var tz = ss.getSpreadsheetTimeZone();
    if (tz) return tz;
  } catch (err) {}
  try { return Session.getScriptTimeZone() || 'Asia/Seoul'; } catch (err2) { return 'Asia/Seoul'; }
}

function cellText_(v, tz) {
  if (v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    try { return Utilities.formatDate(v, tz || 'Asia/Seoul', 'yyyy-MM-dd HH:mm'); } catch (err) { return String(v); }
  }
  return String(v);
}

function trim_(v) {
  return v === null || v === undefined ? '' : String(v).replace(/^\s+|\s+$/g, '');
}

function errorMessage_(err) {
  if (!err) return '알 수 없는 오류';
  if (typeof err === 'string') return err;
  return err.message ? String(err.message) : String(err);
}

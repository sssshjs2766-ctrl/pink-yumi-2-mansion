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
 *   GET  …/exec?action=chat&text=할 말&target=pink1&history=[json]&direct=false
 *      → 무료 Gemini AI 3인(핑크 1호·핑크 2호·유미) 실시간 대화 응답
 *   GET  …/exec?callback=fn     → JSONP 응답 (브라우저 fetch 가 막힐 때 대비)
 *   POST …/exec  (본문 JSON 또는 form)
 *      { "action": "add", "content": "지시 내용", "target": "담당 대상", "note": "비고" }
 *        → '핑크유미2' 시트 다음 빈 행에 번호=다음 번호, 상태='대기',
 *          지시 내용='[웹앱-YYYYMMDD-NN] 지시 내용', 비고='담당 대상 · 비고' 로 추가
 *      { "action": "update", "no": "3", "status": "처리중", "report": "보고 내용" }
 *        → 해당 번호 행의 상태·보고를 수정하고 '보고 시각'을 현재 시각으로 기록
 *      { "action": "chat", "text": "할 말", "history": [{ "who": "...", "text": "..." }], "target": "", "direct": false }
 *        → { ok, model, ts, replies:[{ who:'pink1'|'pink2'|'yumi', text }], shouldCreateTask, suggestedTask }
 *          · 무료 Gemini API 키는 코드가 아니라 Apps Script [프로젝트 설정 → 스크립트 속성]의
 *            GEMINI_API_KEY 에 저장합니다. (이 파일·저장소에는 키가 들어 있지 않습니다.)
 *          · 앞 모델(gemini-3.5-flash-lite)이 실패하면 gemini-3.1-flash-lite → gemini-flash-lite-latest
 *            순서로 자동 재시도합니다. (무료 등급에서 빠르게 답하는 flash-lite 계열)
 *      { "action": "upload", "data": "<base64 사진>", "mime": "image/jpeg", "name": "사진.jpg", "dryRun": false }
 *        → 사진을 드라이브 '02_진행·시안' 폴더에 'YYYY-MM-DD_HH-mm-ss_이름.jpg' 로 저장
 *          → { ok, driveUrl, fileName, folderName, mime, size, ts }  (공유 설정은 건드리지 않음)
 *          · dryRun=true 이면 파일을 만들지 않고 파일 이름·크기만 돌려줍니다.
 *      { "action": "chat", ... , "image": { "data": "<base64 사진>", "mime": "image/jpeg" } }
 *        → 대화에 사진을 함께 붙이면 Gemini가 사진을 보고 세 사람이 코멘트합니다. (글 text는 비어도 됨)
 *      { "action": "instant", "content": "지시 내용", "target": "담당 대상", "dryRun": false }
 *        → 3초 즉석 처리(2단 고속 구조)
 *          · Gemini가 먼저 이 지시가 AI 텍스트 생성만으로 끝나는 작업(instant)인지,
 *            실제 외부 도구가 필요한 작업(handoff)인지 판별합니다.
 *          · instant: 완성본 한국어 마크다운 문서를 만들어 드라이브 '03_최종·산출물' 폴더에
 *            'YYYY-MM-DD_제목.md' 로 저장하고, 시트에 상태 '완료'·보고 '[AI 즉석 완료] 요약 · 링크'
 *            행을 자동 기록 → { ok, mode:'instant', taskNum, title, summary, driveUrl, ... }
 *          · handoff: 기존처럼 시트에 상태 '대기' 행으로 등록해 핑크 1호·유미에게 넘김
 *            → { ok, mode:'handoff', taskNum, ... }
 *          · dryRun=true 이면 시트·드라이브에 아무것도 쓰지 않고 판별·생성 결과만 돌려줍니다. (검증용)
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
  if (params.action === 'chat') {                 /* AI 대화는 시트·드라이브를 읽지 않고 바로 답한다 */
    try { return output_(handleChatAction_(params), cb); }
    catch (errChat) { return output_({ ok: false, error: errorMessage_(errChat) }, cb); }
  }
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
    if (action === 'chat') return output_(handleChatAction_(body));   /* AI 대화는 잠금 없이 처리 */
    if (action === 'upload') return output_(handleUploadAction_(body));   /* 사진은 드라이브에만 저장 — 시트 잠금 불필요 */
    if (action === 'instant') return output_(handleInstantAction_(body));   /* 즉석 처리는 AI 호출 뒤 쓰기에서만 잠금 */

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

/* ========================================================================== */
/* action=instant : 3초 즉석 처리 (2단 고속 구조)                              */
/*   1) Gemini(gemini-3.5-flash-lite → gemini-3.1-flash-lite)가 지시를 판별        */
/*      - instant : 문서·기획·글쓰기·요약·체크리스트·아이디어·대본 등             */
/*                  AI 텍스트 생성만으로 끝나는 작업                             */
/*      - handoff : GitHub 코드 수정·웹 검색·외부 앱/파일/영상 제작 등           */
/*                  실제 외부 도구가 필요한 작업                                 */
/*   2) instant → 완성 마크다운 문서를 드라이브 03_최종·산출물에 저장하고        */
/*      시트에 상태 '완료'·보고 '[AI 즉석 완료] 요약 · 링크' 행을 자동 기록       */
/*   3) handoff → 기존처럼 시트에 상태 '대기' 행으로 등록해 핑크 1호·유미에게 넘김  */
/* ========================================================================== */

var INSTANT_MODELS = ['gemini-3.5-flash-lite', 'gemini-3.1-flash-lite'];   // 앞 모델이 실패하면 다음 모델로 자동 재시도
var INSTANT_TEXT_MAX = 1500;      // 즉석 지시 최대 길이
var INSTANT_OUTPUT_FOLDER = '03_최종·산출물';

function handleInstantAction_(body) {
  body = body || {};
  var text = trim_(body.content || body.text || body.q || '').replace(/\s+/g, ' ');
  if (!text) return { ok: false, error: '지시 내용(content)이 비어 있어요.' };
  text = text.slice(0, INSTANT_TEXT_MAX);
  var target = trim_(body.target);
  var noteIn = trim_(body.note);
  var dryRun = (body.dryRun === true || body.dryRun === 'true' || body.dryRun === '1');

  var apiKey = '';
  try { apiKey = trim_(PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || ''); } catch (errProp) {}

  /* 1) 판별 — 키가 없거나 AI 판별이 실패하면 지시를 잃지 않게 handoff(시트 대기)로 넘긴다 */
  var cls = null;
  if (apiKey) cls = classifyInstantTask_(apiKey, text);
  if (!cls || !cls.ok || cls.type !== 'instant') {
    var handoff = registerHandoff_(text, target, noteIn, dryRun);
    if (cls && cls.ok) {
      if (cls.title) handoff.title = cls.title;
      if (cls.reason) handoff.reason = cls.reason;
    } else if (!dryRun) {
      handoff.fallback = !apiKey ? 'GEMINI_API_KEY 없음' : (cls && cls.error ? String(cls.error).slice(0, 120) : 'AI 판별 실패');
    }
    return handoff;
  }

  /* 2) instant → 완성본 문서 생성 */
  var doc = generateInstantDoc_(apiKey, text, cls.title);
  if (!doc || !doc.ok) {
    var handoff2 = registerHandoff_(text, target, noteIn, dryRun);
    handoff2.fallback = doc && doc.error ? String(doc.error).slice(0, 120) : 'AI 즉석 생성 실패';
    return handoff2;
  }

  if (dryRun) {
    return {
      ok: true, mode: 'instant', dryRun: true,
      title: doc.title, summary: doc.summary,
      driveUrl: '', model: doc.model,
      contentLength: doc.content.length,
      contentPreview: doc.content.slice(0, 1200)
    };
  }

  /* 3) 드라이브 저장 + 시트 '완료' 행 기록 (쓰기에서만 잠금) */
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = getSpreadsheet_();
    var sheet = getTaskSheet_(ss);
    var layout = readLayout_(sheet);
    var tz = getTimeZone_(ss);
    var now = new Date();
    var file = saveInstantDoc_(doc.title, doc.content, tz);
    var slot = nextTaskSlot_(sheet, layout, tz, now);
    var rowOut = writeInstantTask_(sheet, layout, slot, text, target, noteIn, doc, file, tz, now);
    return {
      ok: true,
      mode: 'instant',
      taskNum: rowOut.no,
      title: doc.title,
      summary: doc.summary,
      driveUrl: file.url,
      docName: file.name,
      folderName: file.folderName,
      code: rowOut.code,
      row: rowOut.row,
      ts: rowOut.reported_at,
      model: doc.model,
      task: rowOut.task
    };
  } finally {
    try { lock.releaseLock(); } catch (errLock) {}
  }
}

/* handoff: 기존 addTask_ 와 똑같이 시트에 상태 '대기' 행으로 등록한다. */
function registerHandoff_(text, target, noteIn, dryRun) {
  if (dryRun) return { ok: true, mode: 'handoff', dryRun: true };
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = getSpreadsheet_();
    var sheet = getTaskSheet_(ss);
    var layout = readLayout_(sheet);
    var added = addTask_(ss, sheet, layout, { content: text, target: target, note: noteIn });
    if (!added || added.ok !== true) return added || { ok: false, error: '시트에 대기 행을 등록하지 못했어요.' };
    return {
      ok: true,
      mode: 'handoff',
      taskNum: added.task.no,
      code: added.code,
      ts: added.ts,
      task: added.task
    };
  } finally {
    try { lock.releaseLock(); } catch (errLock) {}
  }
}

/* Gemini 판별: 이 지시가 instant(텍스트 생성만) 인지 handoff(외부 도구 필요) 인지. */
function classifyInstantTask_(apiKey, text) {
  var schema = {
    type: 'OBJECT',
    properties: {
      type: { type: 'STRING' },
      title: { type: 'STRING' },
      reason: { type: 'STRING' }
    },
    required: ['type', 'title']
  };
  var lines = [];
  lines.push('너는 현정섭 대장님의 협업실 "핑크유미2 저택"의 지시 분류기다.');
  lines.push('아래 [대장님 지시]만 보고, 이 지시가 지금 여기서 AI 텍스트 생성만으로 끝까지 완성할 수 있는 작업인지, 실제 외부 도구가 있어야만 하는 작업인지 판별한다.');
  lines.push('');
  lines.push('- "instant": 문서·기획서·글쓰기·요약·체크리스트·아이디어·제안서·대본·스크립트·이메일 초안·설명문·목차·질문지 등 AI가 바로 완성본 텍스트를 만들어 낼 수 있는 작업.');
  lines.push('- "handoff": GitHub 코드 수정·배포·버그 수정, 웹 검색·실시간 정보 조사, 외부 앱/파일/영상/이미지/음성 제작, 드라이브·시트·메일·캘린더·전화·결제 등 실제 외부 도구나 계정이 필요한 작업.');
  lines.push('');
  lines.push('[판단 규칙]');
  lines.push('- 조금이라도 실제 외부 도구·계정·파일·검색·코드 수정·영상/이미지 제작이 필요하면 "handoff".');
  lines.push('- "조사해줘", "검색해줘", "찾아봐" 처럼 인터넷·실시간 자료가 필요하면 "handoff".');
  lines.push('- 확실하지 않으면 "handoff".');
  lines.push('- title은 지시 내용을 알기 쉬운 한국어 제목(20자 이내, 파일 이름에 못 쓰는 특수문자 없이)으로 적는다.');
  lines.push('- reason은 판단 이유를 한국어 1문장으로 적는다.');
  lines.push('');
  lines.push('[대장님 지시]');
  lines.push(text);
  lines.push('');
  lines.push('반드시 아래 JSON 형식으로만 답한다: {"type":"instant" 또는 "handoff","title":"...","reason":"..."}');

  var r = geminiJsonCall_(apiKey, lines.join('\n'), schema, 300, 0.1);
  if (!r.ok) return r;
  var p = r.parsed || {};
  var rawType = String(p.type || '').toLowerCase();
  var type = (rawType.indexOf('instant') >= 0) ? 'instant' : 'handoff';
  var title = cleanDocTitle_(p.title) || cleanDocTitle_(text) || '즉석 작업';
  return {
    ok: true,
    type: type,
    title: title,
    reason: String(p.reason || '').replace(/\s+/g, ' ').trim().slice(0, 200),
    model: r.model
  };
}

/* instant 판별된 지시 → 완성본 한국어 마크다운 문서 생성 */
function generateInstantDoc_(apiKey, text, clsTitle) {
  var schema = {
    type: 'OBJECT',
    properties: {
      title: { type: 'STRING' },
      summary: { type: 'STRING' },
      content: { type: 'STRING' }
    },
    required: ['title', 'summary', 'content']
  };
  var lines = [];
  lines.push('너는 현정섭 대장님의 "꿈꾸는 다락방(핑크유미2 저택)"에서 일하는 실무 AI 비서 "핑크 1호"다.');
  lines.push('대장님의 지시를 지금 바로 쓸 수 있는 완성본 한국어 마크다운 문서로 작성한다.');
  lines.push('');
  lines.push('[작성 규칙]');
  lines.push('- 인사말·변명·메타 설명 없이, 문서 제목(# ...)과 결과물 본문부터 바로 쓴다.');
  lines.push('- 깔끔한 한국어 마크다운(# 제목, ## 소제목, 번호·글머리 목록, 표, 체크박스 등)으로 읽기 쉽게 정리한다.');
  lines.push('- 바로 복사해 쓸 수 있을 만큼 구체적으로 쓰되, 군더더기 없이 핵심만 담는다.');
  lines.push('- 확인되지 않은 사실은 지어내지 말고, 필요한 가정이나 확인할 점은 짧게 표시한다.');
  lines.push('- 대장님을 부를 때는 "대장님"이라 하고, 친근한 해요체로 쓴다.');
  lines.push('- 분량은 지시에 맞게: 간단한 지시는 짧게, 기획서·대본은 충분히 자세히.');
  lines.push('');
  lines.push('[대장님 지시]');
  lines.push(text);
  lines.push('');
  lines.push('반드시 아래 JSON 형식으로만 답한다: {"title":"문서 제목(20자 내외)","summary":"결과 요약 1~2문장(120자 이내)","content":"완성된 마크다운 문서 전체"}');

  var r = geminiJsonCall_(apiKey, lines.join('\n'), schema, 4096, 0.75);
  if (!r.ok) return r;
  var p = r.parsed || {};
  var content = String(p.content || '').replace(/\r\n/g, '\n').replace(/^\s+|\s+$/g, '');
  if (!content) return { ok: false, error: 'Gemini 응답에 문서 내용이 없어요.' };
  var title = cleanDocTitle_(p.title) || cleanDocTitle_(clsTitle) || '즉석_결과물';
  var summary = String(p.summary || '').replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, '').slice(0, 200) || (title + ' 완성');
  return { ok: true, title: title, summary: summary, content: content, model: r.model };
}

/* Gemini JSON 호출 공용 — INSTANT_MODELS 순서로 재시도하고 JSON 객체를 돌려준다. */
function geminiJsonCall_(apiKey, prompt, schema, maxTokens, temperature) {
  var lastErr = '';
  for (var i = 0; i < INSTANT_MODELS.length; i++) {
    var model = INSTANT_MODELS[i];
    try {
      var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent?key=' + encodeURIComponent(apiKey);
      var payload = {
        contents: [{ role: 'user', parts: [{ text: prompt }] }],
        generationConfig: {
          temperature: temperature,
          maxOutputTokens: maxTokens,
          responseMimeType: 'application/json',
          responseSchema: schema
        }
      };
      var res = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });
      var code = res.getResponseCode();
      var raw = res.getContentText();
      if (code < 200 || code >= 300) {
        var msg = raw;
        try { var ej = JSON.parse(raw); if (ej && ej.error && ej.error.message) msg = ej.error.message; } catch (e1) {}
        lastErr = model + ' HTTP ' + code + ' · ' + String(msg).slice(0, 160);
        continue;
      }
      var data = null;
      try { data = JSON.parse(raw); } catch (e2) { lastErr = model + ' 응답 JSON 해석 실패'; continue; }
      var cand = (data && data.candidates && data.candidates[0]) ? data.candidates[0] : null;
      var outText = '';
      if (cand && cand.content && cand.content.parts) {
        for (var p = 0; p < cand.content.parts.length; p++) {
          if (cand.content.parts[p] && cand.content.parts[p].text) outText += cand.content.parts[p].text;
        }
      }
      outText = String(outText || '').replace(/^\s+|\s+$/g, '');
      if (!outText) {
        var fr = (cand && cand.finishReason) ? (' (' + cand.finishReason + ')') : '';
        lastErr = model + ' 빈 응답' + fr;
        continue;
      }
      var parsed = null;
      try { parsed = JSON.parse(outText); } catch (e3) { parsed = null; }
      if (!parsed || typeof parsed !== 'object') { lastErr = model + ' 응답이 JSON 형식이 아니에요'; continue; }
      return { ok: true, model: model, parsed: parsed };
    } catch (errCall) {
      lastErr = errorMessage_(errCall);
    }
  }
  return { ok: false, error: lastErr || '무료 Gemini 응답을 받지 못했어요' };
}

/* 문서 제목 → 파일 이름에 쓸 수 있게 정리 (특수문자·줄바꿈 제거, 40자 제한) */
function cleanDocTitle_(s) {
  var t = String(s == null ? '' : s).replace(/\r|\n|\t/g, ' ');
  t = t.replace(/^[#*\s"'“”‘’]+|[#*\s"'“”‘’]+$/g, '');
  t = t.replace(/[\\\/:*?"<>|]/g, ' ').replace(/\s+/g, ' ');
  t = t.replace(/^[.\s]+|[.\s]+$/g, '');
  if (t.length > 40) t = trim_(t.slice(0, 40));
  return t;
}

/* 완성 문서를 DRIVE_FOLDER_ID 안의 '03_최종·산출물'(없으면 루트)에 YYYY-MM-DD_제목.md 로 저장.
   공유 설정은 건드리지 않고 드라이브 파일 URL(getUrl)만 확보한다. */
function saveInstantDoc_(title, content, tz) {
  var root = findRootFolder_();
  if (!root) throw new Error("드라이브에서 '" + CONFIG.DRIVE_FOLDER_NAME + "' 폴더를 찾지 못했어요. CONFIG.DRIVE_FOLDER_ID를 확인해 주세요.");
  var dest = root;
  var it = root.getFolders();
  var guard = 0;
  while (it.hasNext() && guard < 100) {
    guard++;
    var f = it.next();
    try { if (f.isTrashed && f.isTrashed()) continue; } catch (errT) {}
    var nm = trim_(f.getName());
    if (nm === INSTANT_OUTPUT_FOLDER || nm.indexOf('03_') === 0) { dest = f; break; }
  }
  var ymd = Utilities.formatDate(new Date(), tz || 'Asia/Seoul', 'yyyy-MM-dd');
  var base = cleanDocTitle_(title) || '즉석_결과물';
  var fileName = ymd + '_' + base + '.md';
  var file = dest.createFile(fileName, content, MimeType.PLAIN_TEXT);
  return { name: fileName, url: file.getUrl(), id: file.getId(), folderName: dest.getName(), folderId: dest.getId() };
}

/* 다음 빈 행·다음 번호·오늘 순번([웹앱-YYYYMMDD-NN])을 addTask_ 와 같은 규칙으로 찾는다. */
function nextTaskSlot_(sheet, layout, tz, now) {
  var startRow = layout.headerRow + 1;
  var lastRow = sheet.getLastRow();
  var count = lastRow >= startRow ? Math.min(lastRow - startRow + 1, CONFIG.MAX_ROWS) : 0;
  var width = layout.width;
  var c = layout.cols;
  var rows = count > 0 ? sheet.getRange(startRow, 1, count, width).getValues() : [];
  var today = Utilities.formatDate(now, tz, 'yyyyMMdd');
  var prefix = '[' + CONFIG.WEBAPP_CODE + '-' + today + '-';
  var maxNo = 0;
  var seqToday = 0;
  var firstEmptyRow = 0;

  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var allEmpty = true;
    for (var j = 0; j < width; j++) {
      if (trim_(cellText_(r[j], tz))) { allEmpty = false; break; }
    }
    if (allEmpty && !firstEmptyRow) firstEmptyRow = startRow + i;
    var noDigits = trim_(cellText_(r[c.no], tz)).replace(/[^0-9]/g, '');
    if (noDigits) {
      var num = parseInt(noDigits, 10);
      if (!isNaN(num) && num > maxNo) maxNo = num;
    }
    var ct = trim_(cellText_(r[c.content], tz));
    if (ct && ct.indexOf(prefix) >= 0) seqToday++;
  }

  var targetRow = firstEmptyRow || (startRow + rows.length);
  if (sheet.getMaxRows() < targetRow) {
    sheet.insertRowsAfter(sheet.getMaxRows(), targetRow - sheet.getMaxRows());
  }
  var seq = ('0' + (seqToday + 1)).slice(-2);
  return {
    targetRow: targetRow,
    nextNo: String(maxNo + 1),
    today: today,
    code: '[' + CONFIG.WEBAPP_CODE + '-' + today + '-' + seq + ']'
  };
}

/* 즉석 완료 행 기록: 상태 '완료', 보고 '[AI 즉석 완료] 요약 · 드라이브 링크', 보고 시각 현재 시각. */
function writeInstantTask_(sheet, layout, slot, text, target, noteIn, doc, file, tz, now) {
  var width = layout.width;
  var c = layout.cols;
  var stamp = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm');
  var contentOut = slot.code + ' ' + text;
  var summary = String(doc.summary || '').replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, '');
  var reportOut = '[AI 즉석 완료] ' + (summary ? summary + ' · ' : '') + file.url;
  var noteParts = [];
  noteParts.push('담당');
  if (target) noteParts.push('대상 · ' + target);
  noteParts.push('저택2 AI 즉석 처리');
  if (noteIn) noteParts.push(noteIn);
  var noteOut = noteParts.join(' · ');

  var out = [];
  for (var k = 0; k < width; k++) out.push('');
  out[c.no] = slot.nextNo;
  out[c.status] = '완료';
  out[c.content] = contentOut;
  out[c.report] = reportOut;
  out[c.time] = stamp;
  out[c.note] = noteOut;
  sheet.getRange(slot.targetRow, 1, 1, width).setValues([out]);

  return {
    ok: true,
    no: slot.nextNo,
    code: slot.code,
    row: slot.targetRow,
    reported_at: stamp,
    task: {
      no: slot.nextNo,
      status: '완료',
      content: contentOut,
      report: reportOut,
      reported_at: stamp,
      note: noteOut,
      row: slot.targetRow
    }
  };
}

/* ========================================================================== */
/* action=upload : 사진(base64) → 드라이브 '02_진행·시안' 폴더에 저장            */
/*   - 프론트에서 최대 1280px JPEG(0.82)로 줄여 보낸다.                          */
/*   - 공유 설정은 건드리지 않고 file.getUrl()만 돌려준다.                        */
/* ========================================================================== */

var UPLOAD_MAX_BYTES = 6 * 1024 * 1024;      /* 디코딩 후 최대 6MB */
var UPLOAD_FOLDER_NAME = '02_진행·시안';
var UPLOAD_MIME_EXT = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'image/gif': 'gif' };

function handleUploadAction_(body) {
  body = body || {};
  var raw = String(body.data || '');
  var dm = raw.match(/^data:([^;,]+);base64,/i);
  if (dm) raw = raw.slice(dm[0].length);
  raw = raw.replace(/\s+/g, '');
  if (!raw) return { ok: false, error: '사진 데이터(data)가 비어 있어요.' };
  if (!/^[A-Za-z0-9+/=]+$/.test(raw)) return { ok: false, error: '사진 데이터가 base64 형식이 아니에요.' };

  var mime = String(body.mime || (dm && dm[1]) || 'image/jpeg').toLowerCase();
  if (mime === 'image/jpg') mime = 'image/jpeg';
  var ext = UPLOAD_MIME_EXT[mime];
  if (!ext) return { ok: false, error: '이미지(jpeg·png·webp·gif)만 올릴 수 있어요.' };

  var bytes;
  try { bytes = Utilities.base64Decode(raw); } catch (errDec) { bytes = null; }
  if (!bytes || !bytes.length) return { ok: false, error: '사진을 디코딩하지 못했어요.' };
  if (bytes.length > UPLOAD_MAX_BYTES) return { ok: false, error: '사진이 너무 커요 (최대 6MB).' };

  var ss = null;
  try { ss = getSpreadsheet_(); } catch (errSs) {}
  var tz = ss ? getTimeZone_(ss) : ((function () { try { return Session.getScriptTimeZone() || 'Asia/Seoul'; } catch (e) { return 'Asia/Seoul'; } })());
  var now = new Date();
  var stamp = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
  var fstamp = Utilities.formatDate(now, tz, 'yyyy-MM-dd_HH-mm-ss');
  var baseName = cleanDocTitle_(body.name || '') || '사진';
  baseName = trim_(baseName.replace(/\.[A-Za-z0-9]{2,5}$/g, '')) || '사진';
  if (baseName.length > 24) baseName = trim_(baseName.slice(0, 24));
  var fileName = fstamp + '_' + baseName + '.' + ext;
  var dry = (body.dryRun === true || body.dryRun === 'true' || body.dryRun === '1' || body.dryRun === 1);

  if (dry) {
    return { ok: true, dryRun: true, fileName: fileName, folderName: UPLOAD_FOLDER_NAME, mime: mime, size: bytes.length, ts: stamp };
  }

  var root = findRootFolder_();
  if (!root) return { ok: false, error: "드라이브에서 '" + CONFIG.DRIVE_FOLDER_NAME + "' 폴더를 찾지 못했어요. CONFIG.DRIVE_FOLDER_ID를 확인해 주세요." };
  var dest = root;
  var it = root.getFolders();
  var guard = 0;
  while (it.hasNext() && guard < 100) {
    guard++;
    var f = it.next();
    try { if (f.isTrashed && f.isTrashed()) continue; } catch (errT) {}
    var nm = trim_(f.getName());
    if (nm === UPLOAD_FOLDER_NAME || nm.indexOf('02_') === 0) { dest = f; break; }
  }

  var blob = Utilities.newBlob(bytes, mime, fileName);
  var file = dest.createFile(blob);
  return {
    ok: true,
    driveUrl: file.getUrl(),
    fileId: file.getId(),
    fileName: file.getName(),
    folderName: dest.getName(),
    mime: mime,
    size: bytes.length,
    ts: stamp
  };
}

/* ========================================================================== */
/* action=chat : 무료 Gemini AI 3인(핑크 1호 · 핑크 2호 · 유미) 실시간 대화      */
/*   - API 키는 스크립트 속성 GEMINI_API_KEY 에서 읽는다. (코드·저장소에 키 없음)  */
/* ========================================================================== */

var GEMINI_MODELS = ['gemini-3.5-flash-lite', 'gemini-3.1-flash-lite', 'gemini-flash-lite-latest'];   // 앞 모델이 실패하면 다음 모델로 자동 재시도
var CHAT_HISTORY_MAX = 12;      // 모델에 넘기는 최근 대화 수
var CHAT_TEXT_MAX = 800;        // 대장님 한마디 최대 길이

function handleChatAction_(body) {
  body = body || {};
  var text = trim_(body.text || body.q || body.message || '').replace(/\s+/g, ' ');
  var img = normalizeChatImage_(body.image);
  if (!text && !img) return { ok: false, error: '할 말(text)이 비어 있어요.' };
  text = (text || '사진을 보냈어요').slice(0, CHAT_TEXT_MAX);

  var apiKey = '';
  try { apiKey = trim_(PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || ''); } catch (errProp) {}
  if (!apiKey) return { ok: false, error: 'GEMINI_API_KEY 스크립트 속성이 없어요. [프로젝트 설정 → 스크립트 속성]에 추가해 주세요.' };

  var history = readChatHistory_(body.history);
  var target = String(body.target || '').trim();
  if (target !== 'pink1' && target !== 'pink2' && target !== 'yumi') target = '';
  var direct = (body.direct === true || body.direct === 'true' || body.direct === '1');
  var prompt = buildChatPrompt_(text, history, target, direct, !!img);

  var lastErr = '';
  for (var i = 0; i < GEMINI_MODELS.length; i++) {
    var model = GEMINI_MODELS[i];
    try {
      var res = callGemini_(model, apiKey, prompt, target, img);
      if (res && res.ok) return res;
      lastErr = (res && res.error) ? res.error : (model + ' 호출 실패');
    } catch (errCall) {
      lastErr = errorMessage_(errCall);
    }
  }
  return { ok: false, error: '무료 Gemini 응답을 받지 못했어요: ' + lastErr };
}

/* 대화에 붙인 사진(image) — { data, mime } 또는 data URL 문자열을 받는다. 최대 약 6MB(base64 9백만 자). */
var CHAT_IMAGE_MAX_CHARS = 9000000;
function normalizeChatImage_(raw) {
  var data = '';
  var mime = 'image/jpeg';
  if (raw && typeof raw === 'object') {
    data = String(raw.data || '');
    mime = String(raw.mime || raw.mimeType || mime).toLowerCase();
  } else if (typeof raw === 'string') {
    data = raw;
  }
  var m = data.match(/^data:([^;,]+);base64,/i);
  if (m) { mime = m[1].toLowerCase(); data = data.slice(m[0].length); }
  data = data.replace(/\s+/g, '');
  if (!data) return null;
  if (!/^[A-Za-z0-9+/=]+$/.test(data)) return null;
  if (data.length > CHAT_IMAGE_MAX_CHARS) return null;
  if (mime === 'image/jpg') mime = 'image/jpeg';
  if (mime !== 'image/jpeg' && mime !== 'image/png' && mime !== 'image/webp' && mime !== 'image/gif') mime = 'image/jpeg';
  return { data: data, mime: mime };
}

/* 최근 대화(history) — 배열 또는 JSON 문자열 둘 다 받는다. */
function readChatHistory_(raw) {
  var arr = [];
  if (typeof raw === 'string' && raw) {
    try { arr = JSON.parse(raw); } catch (e) { arr = []; }
  } else if (Object.prototype.toString.call(raw) === '[object Array]') {
    arr = raw;
  }
  if (!arr || typeof arr.length !== 'number') return [];
  var out = [];
  for (var i = 0; i < arr.length; i++) {
    var it = arr[i] || {};
    var who = trim_(it.who).slice(0, 20) || '대장님';
    var txt = trim_(it.text).replace(/\s+/g, ' ').slice(0, 400);
    if (!txt) continue;
    out.push({ who: who, text: txt });
  }
  if (out.length > CHAT_HISTORY_MAX) out = out.slice(out.length - CHAT_HISTORY_MAX);
  return out;
}

function buildChatPrompt_(text, history, target, direct, hasImage) {
  var lines = [];
  lines.push('너는 현정섭 대장님의 협업실 "핑크유미2"에 함께 있는 세 사람, 핑크 1호·핑크 2호·유미다.');
  lines.push('세 사람은 실제 사람이 동료처럼 대화하듯 한국어로 자연스럽게 답한다. 동물 소리(멍멍·야옹 등)나 웃음 소리, 과한 이모지·과한 감탄사는 쓰지 않는다.');
  lines.push('');
  lines.push('[세 사람의 역할과 말투]');
  lines.push('- pink1 (핑크 1호 · 총괄 실행): 앞장서서 바로 실행하고 결과를 책임진다. 결정이 빠르고, 무엇을 언제 어떻게 할지 구체적으로 말한다.');
  lines.push('- pink2 (핑크 2호 · 협업·검토): 꼼꼼하게 검토하며 빠진 부분·위험·주의할 점을 짚는다. 실행을 옆에서 받쳐 준다.');
  lines.push('- yumi (유미 · 기획·기록): 차분하게 정리하고 기획·기록·문서화를 맡는다. 다음에 적어 둘 것·할 일을 정리해 준다.');
  lines.push('');
  lines.push('[답하기 규칙]');
  lines.push('- 대장님의 이번 말과 [최근 대화] 맥락을 읽고, 세 사람이 각자 1~2문장씩 구체적으로 답한다. (예: "네, 그렇게 하면 돼요."처럼 뭉뚱그리지 말고 이번 말의 내용을 직접 꺼내서 답한다.)');
  lines.push('- 셋이 같은 말을 반복하지 말고 각자 역할에 맞는 서로 다른 관점을 보탠다.');
  lines.push('- 대장님이 특정 사람을 부르거나 지목하면(예: "유미야", "1호야") 그 사람이 가장 먼저·가장 자세히 답하고 나머지 둘은 짧게 보탠다.');
  lines.push('- 대장님을 부를 때는 "대장님"이라고 하고, 친근한 해요체로 말한다.');
  lines.push('- 모르는 사실은 지어내지 말고 짧게 확인하자고 말한다. 이모지(이모티콘)는 꼭 필요할 때만 최소한으로 쓴다.');
  lines.push('');
  lines.push('[지시 감지]');
  lines.push('- 대장님이 "~해줘", "~해라", "~하자", "~진행해"처럼 무언가를 직접 시키면 지시다. 이때 shouldCreateTask=true 로 하고, suggestedTask에 작업 시트에 올릴 한 줄 지시문을 군더더기 없이 핵심만 한국어 1문장으로 적는다.');
  lines.push('- "~할까?", "~어때?", "~좋을까?"처럼 묻거나 의견을 구하는 말, 질문·잡담·감사·안부는 지시가 아니다. 이때는 shouldCreateTask=false, suggestedTask="" 로 둔다.');
  if (direct) lines.push('- 지금은 대장님이 [📋 지시] 모드로 보냈으니 작업 등록이 맞다: shouldCreateTask=true 로 한다.');
  if (hasImage) {
    lines.push('');
    lines.push('[첨부 사진]');
    lines.push('- 대장님이 방금 사진 한 장을 함께 보냈다. 사진에 실제로 보이는 것(사물·사람·구도·색·글자 등)만 근거로 삼아 세 사람이 각자 역할에 맞게 1~2문장으로 코멘트하거나 다음에 할 일을 짧게 안내한다.');
    lines.push('- 사진에 없는 내용은 지어내지 말고, 잘 안 보이면 짧게 확인하자고 말한다.');
    lines.push('- 사진에 대해 고치거나 만들어 달라는 말이 없으면 shouldCreateTask=false, suggestedTask="" 로 둔다.');
  }
  lines.push('');
  lines.push('[최근 대화]');
  if (history.length) {
    for (var i = 0; i < history.length; i++) lines.push(history[i].who + ': ' + history[i].text);
  } else {
    lines.push('(없음)');
  }
  lines.push('');
  lines.push('[대장님의 이번 말]');
  lines.push(text);
  if (target) lines.push('(지금 ' + target + '에게 콕 집어 말함 — ' + target + '가 먼저 답한다)');
  lines.push('');
  lines.push('반드시 아래 JSON 형식으로만 답한다. replies에는 pink1·pink2·yumi 세 사람 모두가 각자 1~2문장씩 들어간다.');
  lines.push('{"replies":[{"who":"pink1","text":"..."},{"who":"pink2","text":"..."},{"who":"yumi","text":"..."}],"shouldCreateTask":false,"suggestedTask":""}');
  return lines.join('\n');
}

function callGemini_(model, apiKey, prompt, target, image) {
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent?key=' + encodeURIComponent(apiKey);
  var genConfig = {
    temperature: 0.9,
    maxOutputTokens: 1200,
    responseMimeType: 'application/json',
    responseSchema: {
      type: 'OBJECT',
      properties: {
        replies: {
          type: 'ARRAY',
          items: {
            type: 'OBJECT',
            properties: {
              who: { type: 'STRING' },
              text: { type: 'STRING' }
            },
            required: ['who', 'text']
          }
        },
        shouldCreateTask: { type: 'BOOLEAN' },
        suggestedTask: { type: 'STRING' }
      },
      required: ['replies', 'shouldCreateTask', 'suggestedTask']
    }
  };
  if (model.indexOf('gemini-2.5') === 0) genConfig.thinkingConfig = { thinkingBudget: 0 };  /* 2.5 Flash는 생각 끄고 빠르게 */
  var parts = [{ text: prompt }];
  if (image && image.data) parts.push({ inline_data: { mime_type: image.mime || 'image/jpeg', data: image.data } });
  var payload = {
    contents: [{ role: 'user', parts: parts }],
    generationConfig: genConfig
  };
  var res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  var raw = res.getContentText();
  if (code < 200 || code >= 300) {
    var msg = raw;
    try { var ej = JSON.parse(raw); if (ej && ej.error && ej.error.message) msg = ej.error.message; } catch (e1) {}
    return { ok: false, error: 'HTTP ' + code + ' · ' + String(msg).slice(0, 180) };
  }
  var data = null;
  try { data = JSON.parse(raw); } catch (e2) { return { ok: false, error: 'Gemini 응답 JSON 해석 실패' }; }
  var cand = (data && data.candidates && data.candidates[0]) ? data.candidates[0] : null;
  var outText = '';
  if (cand && cand.content && cand.content.parts) {
    for (var p = 0; p < cand.content.parts.length; p++) {
      if (cand.content.parts[p] && cand.content.parts[p].text) outText += cand.content.parts[p].text;
    }
  }
  outText = String(outText || '').trim();
  if (!outText) {
    var fr = (cand && cand.finishReason) ? (' (' + cand.finishReason + ')') : '';
    return { ok: false, error: 'Gemini 빈 응답' + fr };
  }
  var parsed = null;
  try { parsed = JSON.parse(outText); } catch (e3) { parsed = null; }
  if (!parsed || typeof parsed !== 'object') {
    /* JSON 이 아니면 일반 문장이라도 맨 앞 사람 대답으로 살린다 */
    return {
      ok: true, model: model, ts: new Date().toISOString(),
      replies: [{ who: target || 'pink1', text: outText.slice(0, 280) }],
      shouldCreateTask: false, suggestedTask: ''
    };
  }
  var replyMap = {};
  var arr = (Object.prototype.toString.call(parsed.replies) === '[object Array]') ? parsed.replies : [];
  for (var r = 0; r < arr.length; r++) {
    var it = arr[r] || {};
    var rawWho = String(it.who || '').toLowerCase();
    var w = '';
    if (rawWho === 'pink1' || rawWho === 'pink2' || rawWho === 'yumi') w = rawWho;
    else if (rawWho.indexOf('1') >= 0 || rawWho.indexOf('핑크 1') >= 0 || rawWho.indexOf('핑크1') >= 0) w = 'pink1';
    else if (rawWho.indexOf('2') >= 0 || rawWho.indexOf('핑크 2') >= 0 || rawWho.indexOf('핑크2') >= 0) w = 'pink2';
    else if (/유미|yumi/.test(rawWho)) w = 'yumi';
    if (!w) continue;
    var t = String(it.text || '').replace(/\s+/g, ' ').trim();
    if (t) replyMap[w] = t.slice(0, 400);
  }
  var order = ['pink1', 'pink2', 'yumi'];
  if (target && replyMap[target]) order = [target].concat(order.filter(function (x) { return x !== target; }));
  var replies = [];
  for (var k = 0; k < order.length; k++) {
    if (replyMap[order[k]]) replies.push({ who: order[k], text: replyMap[order[k]] });
  }
  if (!replies.length) return { ok: false, error: 'Gemini 응답에 세 사람 대답이 없어요.' };
  return {
    ok: true,
    model: model,
    ts: new Date().toISOString(),
    replies: replies,
    shouldCreateTask: !!parsed.shouldCreateTask,
    suggestedTask: String(parsed.suggestedTask || '').replace(/\s+/g, ' ').trim().slice(0, 300)
  };
}

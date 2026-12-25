/**
 * 핑크유미2 저택 웹앱 ↔ 구글 시트·드라이브 실시간 브릿지 (Google Apps Script)
 * ============================================================================
 * 이 파일은 '핑크유미2 저택' 웹앱(apps-script/Code.gs)의 복사본이자
 * 구글 Apps Script 편집기에 그대로 붙여넣는 무료 연결 다리 코드입니다.
 * ● 버전: v12 (2026-12-25)
 *   - 양방향 우편함 동기화: 핑크유미2 → 우편함 보내기(기존) + 우편함 실제 회신 → 핑크유미2 되돌리기(신규)
 *   - 일시 서버 오류(We're sorry, a server error occurred) 1.5초 뒤 1회 자동 재시도
 *   - 꿈다식 4단계 검토 지시(의도·기준·주의점·다음 행동)를 chat·instant 프롬프트에 반영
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
 *   ■ 시트 9열 규격 ('핑크유미2' 탭, 7행 헤더 · 8행부터 데이터)
 *     A 작업ID | B 등록시각 | C 담당자 | D 상태 | E 지시내용 | F 결과요약
 *     G 결과링크 | H 완료시각 | I 비고      (상태: 대기·진행중·완료·확인필요 / 담당자: 핑크1·핑크2·유미·전체)
 *   GET  …/exec                 → { ok, ts, sheet, tasks[], root, rootFiles[], folders[], warnings[] }
 *        tasks[] = [{ id, createdAt, assignee, status, task, summary, link, completedAt, note, row }]
 *   GET  …/exec?action=ping     → 위와 같음 + pong:true (연결 테스트용)
 *   GET  …/exec?action=chat&text=할 말&target=pink1&history=[json]&direct=false
 *      → 무료 Gemini AI 3인(핑크 1호·핑크 2호·유미) 실시간 대화 응답
 *        · 시트의 최근 완료 10건([최근 완료된 실제 작업 기억]) + 현재 대기·진행중·확인필요 목록을
 *          프롬프트에 함께 넣어 실제 진행 상황을 이어서 대답한다.
 *   GET  …/exec?callback=fn     → JSONP 응답 (브라우저 fetch 가 막힐 때 대비)
 *   POST …/exec  (본문 JSON 또는 form)
 *      { "action": "add", "content": "지시 내용", "target": "담당 대상", "note": "비고" }
 *        → 다음 빈 행에 작업ID='T-014' 식 자동 채번, 등록시각=지금, 담당자=정규화(핑크1·핑크2·유미·전체),
 *          상태='대기', 지시내용='[웹앱-YYYYMMDD-NN] 지시 내용' 로 추가 → { ok, taskId, task, code, ts }
 *      { "action": "update", "id": "T-013", "status": "진행중", "summary": "보고 내용" }
 *        → 해당 작업ID(또는 row) 행의 상태·결과요약·결과링크·담당자·비고를 수정.
 *          상태를 '완료'로 바꾸면 완료시각을 현재 시각으로 기록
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
 *            'YYYY-MM-DD_제목.md' 로 저장하고, 시트에 상태 '완료'·결과요약 '[AI 즉석 완료] 요약'·
 *            결과링크=드라이브 URL·완료시각 행을 자동 기록 → { ok, mode:'instant', taskId, title, summary, driveUrl, ... }
 *          · handoff: 기존처럼 시트에 상태 '대기' 행으로 등록해 핑크 1호·유미에게 넘김
 *            → { ok, mode:'handoff', taskId, ... }
 *          · 두 경우 모두 시트의 최근 완료된 실제 작업 기억([최근 완료된 실제 작업 기억])과 현재 진행 중 목록을
 *            Gemini 프롬프트에 함께 넣는다.
 *          · dryRun=true 이면 시트·드라이브에 아무것도 쓰지 않고 판별·생성 결과만 돌려줍니다. (검증용)
 *
 *   브라우저 POST 는 CORS 사전요청(OPTIONS)을 피하려고 Content-Type 을 text/plain 으로 보냅니다.
 *   (Apps Script 웹앱은 doGet/doPost 만 지원하고 OPTIONS 를 지원하지 않습니다.)
 *
 * ■ 시트 편집 자동화 (Apps Script 편집기 왼쪽 시계 아이콘 [트리거]에서 설치형 트리거 2개 등록)
 *   ① onSheetEdit  ← 스프레드시트에서 · 수정 시 (설치형 onEdit) → 내부에서 onSheetEdit_ 실행
 *        - 대상: '핑크유미2' 탭, 8행부터(1~7행 대시보드·헤더는 절대 건드리지 않음)
 *        - E열(지시내용)을 입력했는데 A열(작업ID)이 비어 있으면 다음 T-0NN 자동 채번,
 *          B열(등록시각) 비어 있으면 지금 시각(yyyy-MM-dd HH:mm), D열(상태) 비어 있으면 '대기' 기록
 *        - D열(상태)을 '진행중'으로 바꾸면 I열(비고) 셀 메모에 'STARTED:<ms>' 기록
 *        - D열(상태)을 '완료'로 바꾸고 H열(완료시각)이 비어 있으면 지금 시각 기록 + STARTED 메모 비움
 *   ② checkTimeouts  ← 시간 기반 · 분 타이머 · 15분마다 → 내부에서 checkTimeouts_ 실행
 *        - 8행부터 D열이 '진행중'이고 I열 셀 메모가 'STARTED:<ms>' 인 행이 30분(TIMEOUT_MINUTES)을
 *          넘기면 D열을 '확인필요'로 바꾸고, I열에 '중단 의심(30분 초과)'를 덧붙이고 셀 메모를 지운다.
 *   ③ mirrorYumiTasksToMailbox ← 시간 기반 · 분 타이머 · 5분마다 (+ onEdit·instant 직후 즉시 1회)
 *        → 내부에서 ① mirrorYumiTasksToMailbox_(보내기) 실행 직후 ② syncMailboxRepliesToMansion_(되돌리기)를 함께 실행한다.
 *        - [보내기] '핑크유미2' 탭 8행부터 D열 '대기' + C열 담당자에 '유미' 또는 '전체' 포함된 행 중
 *          I열 비고에 우편함 전달 표기가 없고, '우편함' 탭 C열(지시)에 같은 T-xxx ID가 없으면
 *          '우편함' 탭 마지막 행 다음 빈 행에 A=직전 번호+1 · B='대기' ·
 *          C='[유미-자동전달 | T-xxx] (저택2 핑크유미2 탭 자동 복사)\n<E열 지시>\n<G열 링크>' ·
 *          E=현재 한국 시각(Asia/Seoul, yyyy-MM-dd HH:mm) 으로 새 행을 추가한다.
 *        - '핑크유미2' 해당 행 I열(비고) 끝에 '우편함 N번(행M) 자동 전달 완료(시각)' 를 덧붙인다.
 *        - [되돌리기] syncMailboxRepliesToMansion_ : '우편함' 탭은 읽기만 하고(수정·삭제 절대 없음),
 *          마지막 60행 중 C열(지시)의 T-xxx로 '핑크유미2' 행을 찾아(모호하면 건너뜀),
 *          D열(피클 보고)이 있으면 I열(비고)에 '[우편함 N번 동기화 #지문 시각] 보고…'를 중복 없이 덧붙인다.
 *          · 우편함 B열이 '완료'면 → '핑크유미2' D열 '완료' + H열 완료시각이 비면 지금 시각 기록 (이미 완료면 건드리지 않음)
 *          · 보고에 막힘 신호(막힘 보고·한도 도달·영상 한도·실패 등)가 있고 '대기'·'진행중'이면 → D열 '확인필요'
 *        - 두 함수 모두 Google 서버 일시 오류가 나면 1.5초 뒤 1회 자동 재시도한다.
 *   ※ Apps Script 트리거의 [실행할 함수 선택] 목록에는 이름이 밑줄(_)로 끝나지 않는 함수만 보이므로,
 *      실제 구현(onSheetEdit_·checkTimeouts_·mirrorYumiTasksToMailbox_)은 그대로 두고
 *      공개 진입점 onSheetEdit · checkTimeouts · mirrorYumiTasksToMailbox · syncMailboxRepliesToMansion 를 두었다.
 *   ※ 이메일 자동 발송은 넣지 않았습니다. (메일 권한 추가·유미 전용 메일 미확인으로 보류)
 */

var CONFIG = {
  SHEET_NAME: '핑크유미2',        // 작업 탭 이름 (7행 헤더 '작업ID'·'상태' 행을 자동으로 찾습니다)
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
    if (action === 'instant') {
      var instantOut = handleInstantAction_(body);   /* 즉석 처리는 AI 호출 뒤 쓰기에서만 잠금 */
      /* 웹앱 action=instant 직후: 유미 담당 '대기' 행이면 우편함 탭으로 바로 1회 자동 복사 */
      var instantDry = (body.dryRun === true || body.dryRun === 'true' || body.dryRun === '1');
      if (!instantDry && instantOut && typeof instantOut === 'object') {
        try {
          var mirrorAfterInstant = mirrorYumiTasksToMailbox_();
          if (mirrorAfterInstant) instantOut.mirror = mirrorAfterInstant;
        } catch (errMirrorInstant) {}
      }
      return output_(instantOut);
    }

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    var result = null;
    try {
      var ss = getSpreadsheet_();
      var sheet = getTaskSheet_(ss);
      var layout = readLayout_(sheet);

      if (action === 'add') result = addTask_(ss, sheet, layout, body);
      else if (action === 'update') result = updateTask_(ss, sheet, layout, body);
      else return output_({ ok: false, error: '알 수 없는 요청이에요 (action=' + action + ')' });
    } finally {
      try { lock.releaseLock(); } catch (errLock) {}
    }

    /* 웹앱 add 로 생긴 '대기' 행도 잠금 해제 후 바로 1회 미러링 */
    if (action === 'add' && result && result.ok) {
      try {
        var mirrorAfterAdd = mirrorYumiTasksToMailbox_();
        if (mirrorAfterAdd) result.mirror = mirrorAfterAdd;
      } catch (errMirrorAdd) {}
    }
    return output_(result);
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
 * 7행 헤더(작업ID·상태...)를 찾아 열 위치를 돌려준다.
 * '핑크유미2' 탭 9열 규격:
 *   A 작업ID | B 등록시각 | C 담당자 | D 상태 | E 지시내용 | F 결과요약 | G 결과링크 | H 완료시각 | I 비고
 * 헤더가 있는 행에서부터 열 이름을 찾으므로 헤더 순서가 바뀌어도 동작한다.
 */
function readLayout_(sheet) {
  var lastRow = Math.max(sheet.getLastRow(), 1);
  var lastCol = Math.max(sheet.getLastColumn(), 9);
  var scan = Math.min(lastRow, 40);
  var values = sheet.getRange(1, 1, scan, lastCol).getValues();

  var headerRow = -1;
  var header = null;
  for (var i = 0; i < values.length; i++) {
    var cells = values[i].map(trim_);
    if (cells.indexOf('작업ID') >= 0 && cells.indexOf('상태') >= 0) {
      headerRow = i + 1;   // 1부터 세는 행 번호 (지금 시트는 7행)
      header = cells;
      break;
    }
  }
  if (headerRow < 0 || !header) {
    throw new Error("'" + CONFIG.SHEET_NAME + "' 탭에서 '작업ID'·'상태' 헤더 행(7행)을 찾지 못했어요.");
  }

  function findCol(pred, fallback) {
    for (var j = 0; j < header.length; j++) {
      if (pred(String(header[j] || ''))) return j;
    }
    return fallback;
  }
  function noSp(s) { return String(s || '').replace(/\s+/g, ''); }

  var cols = {
    id:          findCol(function (h) { return noSp(h).toUpperCase() === '작업ID' || noSp(h).toLowerCase() === '작업id'; }, 0),   // A
    createdAt:   findCol(function (h) { return noSp(h).indexOf('등록시각') === 0; }, 1),   // B
    assignee:    findCol(function (h) { return noSp(h).indexOf('담당자') === 0; }, 2),    // C
    status:      findCol(function (h) { return noSp(h) === '상태'; }, 3),                 // D
    task:        findCol(function (h) { return noSp(h).indexOf('지시내용') === 0; }, 4),   // E
    summary:     findCol(function (h) { return noSp(h).indexOf('결과요약') === 0; }, 5),   // F
    link:        findCol(function (h) { return noSp(h).indexOf('결과링크') === 0; }, 6),   // G
    completedAt: findCol(function (h) { return noSp(h).indexOf('완료시각') === 0; }, 7),   // H
    note:        findCol(function (h) { return noSp(h).indexOf('비고') === 0 || noSp(h).indexOf('메모') === 0; }, 8)   // I
  };

  return {
    headerRow: headerRow,
    cols: cols,
    lastCol: Math.max(lastCol, 9),
    width: Math.max(lastCol, 9,
      cols.id + 1, cols.createdAt + 1, cols.assignee + 1, cols.status + 1, cols.task + 1,
      cols.summary + 1, cols.link + 1, cols.completedAt + 1, cols.note + 1)
  };
}

/** 상태값을 4가지(대기·진행중·완료·확인필요)로 통일한다. (예전 값 처리중→진행중, 안내→완료) */
function normalizeStatus_(s) {
  var v = trim_(s);
  if (!v) return '대기';
  if (v === '처리중') return '진행중';
  if (v === '안내' || v === '보류') return '완료';
  if (v === '대기' || v === '진행중' || v === '완료' || v === '확인필요') return v;
  return v;
}

/** 담당자를 4가지(핑크1·핑크2·유미·전체)로 정규화한다. */
function normalizeAssignee_(s) {
  var v = trim_(s);
  if (!v) return '전체';
  if (/유미|yumi/i.test(v)) return '유미';
  if (/핑크\s*2|pink\s*2|pink2|2\s*호/i.test(v)) return '핑크2';
  if (/핑크\s*1|pink\s*1|pink1|1\s*호/i.test(v)) return '핑크1';
  return '전체';
}

/** 'T-001' 식 작업ID 만들기 */
function padTaskId_(n) {
  var num = parseInt(n, 10) || 0;
  if (num < 10) return 'T-00' + num;
  if (num < 100) return 'T-0' + num;
  return 'T-' + num;
}

/** 작업ID(또는 번호)에서 숫자만 뽑는다. */
function idNumber_(id) {
  var m = String(id || '').match(/(\d+)/);
  return m ? parseInt(m[1], 10) : 0;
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
    var id = trim_(cellText_(row[c.id], tz));
    var createdAt = trim_(cellText_(row[c.createdAt], tz));
    var assignee = trim_(cellText_(row[c.assignee], tz));
    var status = trim_(cellText_(row[c.status], tz));
    var task = trim_(cellText_(row[c.task], tz));
    var summary = trim_(cellText_(row[c.summary], tz));
    var link = trim_(cellText_(row[c.link], tz));
    var completedAt = trim_(cellText_(row[c.completedAt], tz));
    var note = trim_(cellText_(row[c.note], tz));

    if (!id && !createdAt && !assignee && !status && !task && !summary && !link && !completedAt && !note) continue;  // 빈 행
    if (!id && !task) continue;                                                                                      // 작업 행이 아님

    tasks.push({
      id: id,
      createdAt: createdAt,
      assignee: assignee,
      status: normalizeStatus_(status),
      task: task,
      summary: summary,
      link: link,
      completedAt: completedAt,
      note: note,
      row: layout.headerRow + 1 + i
    });
  }
  return tasks;
}

function addTask_(ss, sheet, layout, body) {
  var content = trim_(body.content);
  if (!content) return { ok: false, error: '지시 내용이 비어 있어요.' };
  var assignee = normalizeAssignee_(typeof body.assignee === 'string' && trim_(body.assignee) ? body.assignee : body.target);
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
  var maxId = 0;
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

    var num = idNumber_(cellsTxt[c.id]);
    if (num > maxId) maxId = num;
    if (cellsTxt[c.task] && cellsTxt[c.task].indexOf(prefix) >= 0) seqToday++;
  }

  var targetRow = firstEmptyRow || (startRow + rows.length);
  if (sheet.getMaxRows() < targetRow) {
    sheet.insertRowsAfter(sheet.getMaxRows(), targetRow - sheet.getMaxRows());
  }

  var seq = ('0' + (seqToday + 1)).slice(-2);
  var code = '[' + CONFIG.WEBAPP_CODE + '-' + today + '-' + seq + ']';
  var nextId = padTaskId_(maxId + 1);
  var contentOut = code + ' ' + content;

  var noteParts = [];
  if (noteIn) noteParts.push(noteIn);
  noteParts.push('웹앱 등록');
  var noteOut = noteParts.join(' · ');
  var summaryIn = (typeof body.summary === 'string') ? trim_(body.summary) : '';

  var out = [];
  for (var k = 0; k < width; k++) out.push('');
  out[c.id] = nextId;
  out[c.createdAt] = stamp;
  out[c.assignee] = assignee;
  out[c.status] = '대기';
  out[c.task] = contentOut;
  out[c.summary] = summaryIn;
  out[c.link] = '';
  out[c.completedAt] = '';
  out[c.note] = noteOut;

  sheet.getRange(targetRow, 1, 1, width).setValues([out]);
  /* B열(등록시각)은 텍스트(@) 서식으로 다시 써서 자동 날짜 변환(+9시간 틀어짐)을 막는다 */
  setStampCell_(sheet, targetRow, c.createdAt + 1, stamp);

  return {
    ok: true,
    ts: stamp,
    code: code,
    taskId: nextId,
    task: {
      id: nextId,
      createdAt: stamp,
      assignee: assignee,
      status: '대기',
      task: contentOut,
      summary: summaryIn,
      link: '',
      completedAt: '',
      note: noteOut,
      row: targetRow
    }
  };
}

function updateTask_(ss, sheet, layout, body) {
  var wantId = trim_(body.id || body.taskId || body.no);
  var wantRow = parseInt(body.row, 10);
  var tz = getTimeZone_(ss);
  var c = layout.cols;
  var width = layout.width;
  var tasks = readTasks_(sheet, layout, tz);

  var target = null;
  for (var i = 0; i < tasks.length; i++) {
    if (wantId && String(tasks[i].id) === wantId) { target = tasks[i]; break; }
  }
  if (!target && wantRow > layout.headerRow) {
    for (var j = 0; j < tasks.length; j++) {
      if (tasks[j].row === wantRow) { target = tasks[j]; break; }
    }
  }
  if (!target) return { ok: false, error: '시트에서 ' + (wantId || wantRow || '?') + ' 작업을 찾지 못했어요.' };

  var rowNum = target.row;
  var cur = sheet.getRange(rowNum, 1, 1, width).getValues()[0];
  var createdAtText = trim_(cellText_(cur[c.createdAt], tz));   /* 다시 쓸 때도 텍스트 그대로 유지 */
  var changed = [];
  var stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  var stampCompleted = false;

  if (typeof body.status === 'string' && trim_(body.status)) {
    var newStatus = normalizeStatus_(body.status);
    var oldStatus = normalizeStatus_(cellText_(cur[c.status], tz));
    cur[c.status] = newStatus;
    changed.push('상태');
    if (newStatus === '완료' && oldStatus !== '완료') { cur[c.completedAt] = stamp; stampCompleted = true; }
  }
  if (typeof body.summary === 'string' || typeof body.report === 'string') {
    cur[c.summary] = (typeof body.summary === 'string') ? body.summary : body.report;
    changed.push('결과요약');
  }
  if (typeof body.link === 'string') {
    cur[c.link] = trim_(body.link);
    changed.push('결과링크');
  }
  if (typeof body.assignee === 'string' || typeof body.target === 'string') {
    cur[c.assignee] = normalizeAssignee_((typeof body.assignee === 'string') ? body.assignee : body.target);
    changed.push('담당자');
  }
  if (typeof body.note === 'string') {
    cur[c.note] = body.note;
    changed.push('비고');
  }
  if (!changed.length) return { ok: false, error: '수정할 내용(status·summary·link·assignee·note)이 없어요.' };

  var completedAtText = stampCompleted ? stamp : trim_(cellText_(cur[c.completedAt], tz));
  sheet.getRange(rowNum, 1, 1, width).setValues([cur]);
  /* B열(등록시각)·H열(완료시각)은 텍스트(@) 서식으로 다시 써서 자동 날짜 변환(+9시간 틀어짐)을 막는다 */
  if (createdAtText) setStampCell_(sheet, rowNum, c.createdAt + 1, createdAtText);
  if (completedAtText) setStampCell_(sheet, rowNum, c.completedAt + 1, completedAtText);

  return {
    ok: true,
    ts: stamp,
    changed: changed,
    task: {
      id: trim_(cellText_(cur[c.id], tz)),
      createdAt: trim_(cellText_(cur[c.createdAt], tz)),
      assignee: trim_(cellText_(cur[c.assignee], tz)),
      status: normalizeStatus_(cellText_(cur[c.status], tz)),
      task: trim_(cellText_(cur[c.task], tz)),
      summary: trim_(cellText_(cur[c.summary], tz)),
      link: trim_(cellText_(cur[c.link], tz)),
      completedAt: trim_(cellText_(cur[c.completedAt], tz)),
      note: trim_(cellText_(cur[c.note], tz)),
      row: rowNum
    }
  };
}

/* ========================================================================== */
/* 시트 편집 자동화 (설치형 onEdit 트리거 → onSheetEdit_)                        */
/*   - 대상: CONFIG.SHEET_NAME('핑크유미2') 탭, 8행(헤더 다음 행)부터만 처리      */
/*     (1~7행 대시보드·헤더는 절대 건드리지 않는다)                               */
/*   - ① E열(지시내용) 입력 + A열(작업ID) 비어 있음 → 다음 T-0NN 자동 채번,        */
/*        B열(등록시각) 비어 있으면 지금 시각, D열(상태) 비어 있으면 '대기'         */
/*   - ② D열(상태) 변경 → '완료'이고 H열(완료시각) 비어 있으면 지금 시각 기록 +     */
/*        I열 셀 메모(STARTED:...) 비움 / '진행중'이면 I열 셀 메모에               */
/*        'STARTED:' + Date.now() 기록                                           */
/* ========================================================================== */

var TIMEOUT_MINUTES = 30;            /* 진행중 멈춤 감지 기준(분) */
var STARTED_NOTE_PREFIX = 'STARTED:';

function onSheetEdit_(e) {
  try {
    if (!e || !e.range) return;
    var range = e.range;
    var sheet = range.getSheet();
    if (!sheet) return;
    if (trim_(sheet.getName()) !== trim_(CONFIG.SHEET_NAME)) return;   /* 다른 탭은 무시 */

    var layout = readLayout_(sheet);
    var firstDataRow = layout.headerRow + 1;                          /* 지금 시트는 8행 */
    var startRow = range.getRow();
    var endRow = startRow + range.getNumRows() - 1;
    if (endRow < firstDataRow) return;                                /* 1~7행 대시보드·헤더는 절대 건드리지 않음 */

    var c = layout.cols;                                               /* 0-based 열 인덱스 */
    var startCol = range.getColumn();
    var numCols = range.getNumColumns();
    var touchesTask = false;
    var touchesStatus = false;
    for (var col = startCol - 1; col < startCol - 1 + numCols; col++) {
      if (col === c.task) touchesTask = true;
      if (col === c.status) touchesStatus = true;
    }
    if (!touchesTask && !touchesStatus) {
      /* 지시·상태가 아닌 칸(담당자·링크·비고 등)만 바뀌어도 유미 담당 '대기' 행 미러링은 확인한다 */
      try { mirrorYumiTasksToMailbox_(); } catch (errMirrorEarly) {}
      return;
    }

    var ss = null;
    try { ss = sheet.getParent ? sheet.getParent() : null; } catch (errParent) {}
    if (!ss) { try { ss = getSpreadsheet_(); } catch (errSs) {} }
    var tz = ss ? getTimeZone_(ss) : 'Asia/Seoul';
    var stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var width = layout.width;
      var rowFrom = Math.max(startRow, firstDataRow);
      for (var row = rowFrom; row <= endRow; row++) {
        if (row > firstDataRow + CONFIG.MAX_ROWS) break;
        var vals = sheet.getRange(row, 1, 1, width).getValues()[0];

        /* ① E열(지시내용) 입력 시 자동 채우기 — A 작업ID · B 등록시각 · D 상태 */
        if (touchesTask) {
          var taskText = trim_(cellText_(vals[c.task], tz));
          var idText = trim_(cellText_(vals[c.id], tz));
          if (taskText && !idText) {
            var newId = nextSheetTaskId_(sheet, layout, tz);
            sheet.getRange(row, c.id + 1).setValue(newId);
            vals[c.id] = newId;
            if (!trim_(cellText_(vals[c.createdAt], tz))) {
              setStampCell_(sheet, row, c.createdAt + 1, stamp);
              vals[c.createdAt] = stamp;
            }
            if (!trim_(cellText_(vals[c.status], tz))) {
              sheet.getRange(row, c.status + 1).setValue('대기');
              vals[c.status] = '대기';
            }
          }
        }

        /* ② D열(상태) 변경 시 자동 기록 — 완료시각·진행중 시작 메모 */
        if (touchesStatus) {
          var statusText = trim_(cellText_(vals[c.status], tz));
          var noteCellCol = c.note + 1;
          if (statusText === '완료') {
            if (!trim_(cellText_(vals[c.completedAt], tz))) {
              setStampCell_(sheet, row, c.completedAt + 1, stamp);
              vals[c.completedAt] = stamp;
            }
            var curNote = '';
            try { curNote = String(sheet.getRange(row, noteCellCol).getNote() || ''); } catch (errNoteR) {}
            if (curNote.indexOf(STARTED_NOTE_PREFIX) === 0) {
              sheet.getRange(row, noteCellCol).setNote('');
            }
          } else if (statusText === '진행중') {
            sheet.getRange(row, noteCellCol).setNote(STARTED_NOTE_PREFIX + Date.now());
          }
        }
      }
    } finally {
      try { lock.releaseLock(); } catch (errLock) {}
    }

    /* 편집으로 생긴 '유미/전체 담당 대기' 행을 우편함 탭으로 바로 1회 자동 복사 */
    try { mirrorYumiTasksToMailbox_(); } catch (errMirror) {}
  } catch (err) {
    /* 시트 편집을 막지 않도록 조용히 넘긴다 */
  }
}

/* 8행부터 A열(작업ID)을 훑어 다음 'T-0NN' 을 만든다. */
function nextSheetTaskId_(sheet, layout, tz) {
  var startRow = layout.headerRow + 1;
  var lastRow = sheet.getLastRow();
  var maxNum = 0;
  if (lastRow >= startRow) {
    var count = Math.min(lastRow - startRow + 1, CONFIG.MAX_ROWS);
    var ids = sheet.getRange(startRow, layout.cols.id + 1, count, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      var n = idNumber_(trim_(cellText_(ids[i][0], tz)));
      if (n > maxNum) maxNum = n;
    }
  }
  return padTaskId_(maxNum + 1);
}

/* 등록시각·완료시각 문자열을 시트 시간대와 무관하게 그대로 텍스트로 남기기 위해
   셀 서식을 텍스트(@)로 바꾼 뒤 써 넣는다. (자동 날짜 변환으로 브릿지가 시간을 틀리게 읽는 것 방지) */
function setStampCell_(sheet, row, col, text) {
  var cell = sheet.getRange(row, col);
  try { cell.setNumberFormat('@'); } catch (errFmt) {}
  cell.setValue(text);
  return text;
}

/* Apps Script 트리거 [실행할 함수 선택] 목록에는 이름이 밑줄(_)로 끝나지 않는 함수만 보이므로
   설치형 트리거가 부를 공개 진입점 2개를 둔다. (실제 구현은 onSheetEdit_ · checkTimeouts_) */
function onSheetEdit(e) {
  return onSheetEdit_(e);
}

function checkTimeouts() {
  return checkTimeouts_();
}

/* 5분 트리거 공개 진입점 — 양방향: ① 핑크유미2 → 우편함 보내기 ② 우편함 실제 회신 → 핑크유미2 되돌리기.
   새 트리거를 따로 등록하지 않아도 5분마다 양방향이 함께 돈다. */
function mirrorYumiTasksToMailbox() {
  var forward = mirrorYumiTasksToMailbox_();
  var reverse = syncMailboxRepliesToMansion_();
  return { ok: !!(forward && forward.ok !== false), forward: forward, reverse: reverse };
}

/* 우편함 실제 회신 → 핑크유미2 되돌리기 공개 진입점 (트리거에서 직접 불러도 됨) */
function syncMailboxRepliesToMansion() {
  return syncMailboxRepliesToMansion_();
}

/* ========================================================================== */
/* 30분 멈춤 감시 (시간 기반 트리거·15분마다 → checkTimeouts_)                   */
/*   - 8행부터 D열 '진행중' + I열 셀 메모 'STARTED:<ms>' 인 행이                   */
/*     TIMEOUT_MINUTES(30분) 초과 시 → D열 '확인필요' · I열에 '중단 의심(30분 초과)' */
/*     추가 · 셀 메모 제거                                                     */
/* ========================================================================== */

function checkTimeouts_() {
  try {
    var ss = getSpreadsheet_();
    var sheet = getTaskSheet_(ss);
    var layout = readLayout_(sheet);
    var firstDataRow = layout.headerRow + 1;                           /* 지금 시트는 8행 */
    var lastRow = sheet.getLastRow();
    if (lastRow < firstDataRow) return { ok: true, checked: 0, changed: 0 };

    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      var count = Math.min(lastRow - firstDataRow + 1, CONFIG.MAX_ROWS);
      var c = layout.cols;
      var statusRange = sheet.getRange(firstDataRow, c.status + 1, count, 1);
      var noteRange = sheet.getRange(firstDataRow, c.note + 1, count, 1);
      var statuses = statusRange.getValues();
      var notes = noteRange.getNotes();
      var noteVals = noteRange.getValues();
      var nowMs = Date.now();
      var limitMs = TIMEOUT_MINUTES * 60 * 1000;
      var changed = 0;

      for (var i = 0; i < count; i++) {
        var status = trim_(statuses[i][0]);
        if (status !== '진행중') continue;
        var cellNote = String((notes[i] && notes[i][0]) || '');
        if (cellNote.indexOf(STARTED_NOTE_PREFIX) !== 0) continue;
        var startedMs = Number(cellNote.slice(STARTED_NOTE_PREFIX.length));
        if (!startedMs || isNaN(startedMs)) continue;
        if (nowMs - startedMs < limitMs) continue;

        var targetRow = firstDataRow + i;
        var oldVal = trim_(noteVals[i][0]);
        var addText = '중단 의심(' + TIMEOUT_MINUTES + '분 초과)';
        var newVal = oldVal ? (oldVal + ' / ' + addText) : addText;
        sheet.getRange(targetRow, c.status + 1).setValue('확인필요');
        sheet.getRange(targetRow, c.note + 1).setValue(newVal);
        sheet.getRange(targetRow, c.note + 1).setNote('');
        changed++;
      }
      return { ok: true, checked: count, changed: changed };
    } finally {
      try { lock.releaseLock(); } catch (errLock) {}
    }
  } catch (err) {
    return { ok: false, error: errorMessage_(err) };
  }
}

/* ========================================================================== */
/* 유미 담당 '대기' 행 자동 미러링 (핑크유미2 → 우편함 탭)                       */
/*   - 대상: '핑크유미2' 탭 8행부터 D열(상태) '대기' + C열(담당자)에 '유미' 또는   */
/*     '전체'가 포함된 행 중, I열(비고)에 우편함 전달 표기가 없고                */
/*     '우편함' 탭 C열(지시)에 같은 T-xxx ID가 없는 행만.                        */
/*   - 우편함 탭: 마지막 행 다음 빈 행에 새 행만 추가한다. (기존 행 수정·삭제 X) */
/*     A=직전 번호+1 · B='대기' · C='[유미-자동전달 | T-xxx] (저택2 핑크유미2 탭 자동 복사)' */
/*     + 줄바꿈 + E열 지시 + (G열 링크 있으면 줄바꿈+링크) · D='' · E=현재 한국 시각   */
/*   - 핑크유미2 해당 행 I열(비고) 끝에 '우편함 N번(행M) 자동 전달 완료(시각)' 추가  */
/*   - 호출: onEdit(onSheetEdit_) · 웹앱 action=instant/add 직후 · 5분 시간 트리거     */
/* ========================================================================== */

var MAILBOX_SHEET_NAME = '우편함';
var MAILBOX_TZ = 'Asia/Seoul';       /* '현재 한국 시각' — 시트 시간대가 UTC여도 KST로 기록 */

function hasMailboxForwardMark_(note) {
  var s = String(note || '');
  if (!s) return false;
  /* '우편함 65번(70행) 전달 완료' · '우편함 66번(행71) 자동 전달 완료(2026-12-22 20:40)' 둘 다 인식 */
  return /우편함\s*\d+\s*번\s*\([^)]*행\)\s*(?:자동\s*)?전달\s*완료/.test(s) ||
         /자동\s*전달\s*완료/.test(s);
}

function findMailboxSheet_(ss) {
  var sheet = ss.getSheetByName(MAILBOX_SHEET_NAME);
  if (sheet) return sheet;
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (trim_(sheets[i].getName()) === trim_(MAILBOX_SHEET_NAME)) return sheets[i];
  }
  return null;
}

/* '우편함' 탭 헤더(1행: 번호 | 상태 | 지시 | 피클 보고 | 보고 시각)를 찾아 열 위치를 돌려준다. */
function readMailboxLayout_(sheet) {
  var scan = Math.min(Math.max(sheet.getLastRow(), 5), 20);
  var vals = sheet.getRange(1, 1, scan, 5).getValues();
  var headerRow = 1;
  var header = [];
  for (var i = 0; i < vals.length; i++) {
    var cells = vals[i].map(trim_);
    if (cells.indexOf('번호') >= 0 && cells.indexOf('지시') >= 0) { headerRow = i + 1; header = cells; break; }
  }
  function colOf(name, fallback) {
    for (var j = 0; j < header.length; j++) if (trim_(header[j]) === name) return j;
    return fallback;
  }
  return {
    headerRow: headerRow,
    width: 5,
    num: colOf('번호', 0),
    status: colOf('상태', 1),
    instruction: colOf('지시', 2),
    report: colOf('피클 보고', 3),
    reportedAt: colOf('보고 시각', 4)
  };
}

/* 일시 오류(Google 서버 오류 등) 1회 재시도 — 1.5초 기다렸다가 한 번 더 실행한다. */
function retryOnceWithDelay_(label, fn) {
  var first;
  try { first = fn(); }
  catch (e1) { first = { ok: false, error: errorMessage_(e1) }; }
  if (first && first.ok !== false) return first;
  try { Utilities.sleep(1500); } catch (eSleep) {}
  var second;
  try { second = fn(); }
  catch (e2) { second = { ok: false, error: errorMessage_(e2) }; }
  if (second && typeof second === 'object') {
    second.retried = true;
    if (first && first.error) second.firstError = first.error;
  }
  return second;
}

function mirrorYumiTasksToMailbox_() {
  return retryOnceWithDelay_('mirrorYumiTasksToMailbox', mirrorYumiTasksToMailboxOnce_);
}

function mirrorYumiTasksToMailboxOnce_() {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = getSpreadsheet_();
    var taskSheet = getTaskSheet_(ss);
    var layout = readLayout_(taskSheet);
    var tz = getTimeZone_(ss);
    var mailSheet = findMailboxSheet_(ss);
    if (!mailSheet) return { ok: false, error: "'" + MAILBOX_SHEET_NAME + "' 탭을 찾지 못했어요." };

    var tasks = readTasks_(taskSheet, layout, tz);
    var mailLayout = readMailboxLayout_(mailSheet);
    var mailLastRow = mailSheet.getLastRow();
    var mailValues = mailLastRow > mailLayout.headerRow
      ? mailSheet.getRange(mailLayout.headerRow + 1, 1, mailLastRow - mailLayout.headerRow, mailLayout.width).getValues()
      : [];

    /* 1) 우편함 탭 C열(지시)에 이미 있는 T-xxx ID 수집 + A열(번호) 최댓값 */
    var existingIds = {};
    var maxNum = 0;
    for (var i = 0; i < mailValues.length; i++) {
      var instrTxt = trim_(cellText_(mailValues[i][mailLayout.instruction], tz));
      var found = instrTxt.match(/T-\s*\d+/gi);
      if (found) {
        for (var f = 0; f < found.length; f++) {
          var fn = idNumber_(found[f]);
          if (fn > 0) existingIds[padTaskId_(fn)] = true;
        }
      }
      var numTxt = trim_(cellText_(mailValues[i][mailLayout.num], tz));
      if (/^\d+$/.test(numTxt)) {
        var n = parseInt(numTxt, 10);
        if (n > maxNum) maxNum = n;
      }
    }

    var appendRow = Math.max(mailLastRow, mailLayout.headerRow) + 1;
    var stamp = Utilities.formatDate(new Date(), MAILBOX_TZ, 'yyyy-MM-dd HH:mm');
    var c = layout.cols;
    var forwarded = [];
    var skipped = [];
    var candidates = 0;
    var changed = 0;

    for (var t = 0; t < tasks.length; t++) {
      var task = tasks[t];
      if (task.status !== '대기') continue;                      /* D열(상태) === '대기' */
      var who = String(task.assignee || '');
      if (who.indexOf('유미') < 0 && who.indexOf('전체') < 0) continue;   /* C열(담당자) */
      var id = trim_(task.id).toUpperCase();
      if (!/^T-\d+$/.test(id)) continue;
      if (!trim_(task.task)) continue;
      candidates++;

      if (hasMailboxForwardMark_(task.note)) {
        skipped.push({ id: id, reason: '비고에 우편함 전달 표기 있음' });
        continue;
      }
      var normId = padTaskId_(idNumber_(id));
      if (existingIds[normId]) {
        skipped.push({ id: id, reason: '우편함 C열에 같은 T-xxx ID 있음' });
        continue;
      }

      var nextNum = maxNum + 1;
      var instr = '[유미-자동전달 | ' + normId + '] (저택2 핑크유미2 탭 자동 복사)\n' + trim_(task.task);
      if (trim_(task.link)) instr += '\n' + trim_(task.link);

      var outRow = [];
      for (var k = 0; k < mailLayout.width; k++) outRow.push('');
      outRow[mailLayout.num] = nextNum;
      outRow[mailLayout.status] = '대기';
      outRow[mailLayout.instruction] = instr;
      outRow[mailLayout.report] = '';
      outRow[mailLayout.reportedAt] = stamp;

      if (mailSheet.getMaxRows() < appendRow) {
        mailSheet.insertRowsAfter(mailSheet.getMaxRows(), appendRow - mailSheet.getMaxRows());
      }
      mailSheet.getRange(appendRow, 1, 1, mailLayout.width).setValues([outRow]);
      /* E열(보고 시각)은 텍스트(@) 서식으로 다시 써서 자동 날짜 변환(+9시간 틀어짐)을 막는다 */
      setStampCell_(mailSheet, appendRow, mailLayout.reportedAt + 1, stamp);

      /* 핑크유미2 해당 행 I열(비고) 끝에 '우편함 N번(행M) 자동 전달 완료(시각)' 추가 */
      var oldNote = trim_(task.note);
      var mark = '우편함 ' + nextNum + '번(행' + appendRow + ') 자동 전달 완료(' + stamp + ')';
      var newNote = oldNote ? (oldNote + ' · ' + mark) : mark;
      taskSheet.getRange(task.row, c.note + 1).setValue(newNote);

      forwarded.push({ id: normId, mailNum: nextNum, mailRow: appendRow });
      existingIds[normId] = true;
      maxNum = nextNum;
      appendRow += 1;
      changed++;
    }

    return {
      ok: true,
      ts: stamp,
      scanned: tasks.length,
      candidates: candidates,
      forwarded: forwarded,
      skipped: skipped,
      changed: changed
    };
  } catch (err) {
    return { ok: false, error: errorMessage_(err) };
  } finally {
    try { lock.releaseLock(); } catch (errLock) {}
  }
}

/* ========================================================================== */
/* 우편함 실제 회신 → 핑크유미2 역방향 동기화 (v12)                              */
/*   - 우편함 탭은 읽기 전용: 절대 수정·삭제하지 않는다.                          */
/*   - 우편함 C열(지시)에서 T-xxx 작업ID를 찾아(없으면 '우편함 N번' 연결 행으로    */
/*     한 번만 추적, 모호하면 건드리지 않음) 핑크유미2 해당 행에 반영한다.          */
/*   - D열(피클 보고)이 비어 있지 않을 때만:                                      */
/*       · 핑크유미2가 이미 '완료'면 덮어쓰지 않음.                               */
/*       · 우편함 B열이 '완료'면 → D열 '완료', H열(완료시각)이 비면 지금 시각 기록  */
/*       · 보고에 막힘 신호(막힘 보고·한도 도달·영상 한도·실패 등)가 있고           */
/*         핑크유미2가 '대기' 또는 '진행중'이면 → D열 '확인필요'                    */
/*       · I열(비고)에 '[우편함 N번 동기화 #지문 시각] 보고…'를 같은 내용은         */
/*         중복 없이 덧붙인다.                                                     */
/* ========================================================================== */

var MAILBOX_SYNC_SCAN = 60;     /* 우편함 마지막 60행을 본다 */
var BLOCKED_REPORT_RE = /(막힘\s*보고|한도\s*도달|한도\s*초과|주간\s*한도|영상\s*한도|사용량\s*한도|오류\s*발생|실패|접근\s*불가|불가능)/;

function mailboxSyncHash_(text) {
  var s = String(text || '');
  var h = 5381;
  for (var i = 0; i < s.length; i++) h = ((h * 33) + s.charCodeAt(i)) >>> 0;
  return h.toString(36);
}

function mailboxSyncMark_(num, hash, stamp, report) {
  var head = '[우편함 ' + num + '번 동기화 #' + hash + ' ' + stamp + ']';
  var body = trim_(String(report || '').replace(/\s+/g, ' '));
  if (body.length > 420) body = body.slice(0, 419) + '…';
  return head + (body ? (' ' + body) : '');
}

/* 글 안의 T-xxx 작업ID를 중복 없이 모두 뽑는다 */
function mailboxTaskIds_(text) {
  var out = [], seen = {};
  var found = String(text || '').match(/T-\s*\d+/gi) || [];
  for (var i = 0; i < found.length; i++) {
    var n = idNumber_(found[i]);
    if (n > 0) {
      var id = padTaskId_(n);
      if (!seen[id]) { seen[id] = true; out.push(id); }
    }
  }
  return out;
}

/* C열 맨 앞 고유표·제목 부분에서만 참조 번호를 찾는다.
   예) '[유미-20261222-06] [69번 추가 기준 · 길이] …' → 69
   본문 중간에 다른 질문을 언급하며 나오는 '우편함 65번' 같은 표현은 엮지 않는다(오매핑 방지). */
function mailboxLeadRefNums_(instr) {
  var out = [], seen = {};
  var s = String(instr || '');
  function add(v) {
    var n = String(parseInt(v, 10));
    if (n !== 'NaN' && !seen[n]) { seen[n] = true; out.push(n); }
  }
  var rest = s, m, guard = 0;
  while (guard < 3) {
    m = rest.match(/^\s*\[[^\]]{1,80}\]/);
    if (!m) break;
    rest = rest.slice(m[0].length);
    guard++;
  }
  m = rest.match(/^\s*우편함\s*(\d+)\s*번/);
  if (m) add(m[1]);
  var head = s.slice(0, 80);
  var re = /(\d+)\s*번\s*추가\s*기준/g;
  while ((m = re.exec(head)) !== null) add(m[1]);
  return out;
}

function syncMailboxRepliesToMansion_() {
  return retryOnceWithDelay_('syncMailboxRepliesToMansion', syncMailboxRepliesToMansionOnce_);
}

function syncMailboxRepliesToMansionOnce_() {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = getSpreadsheet_();
    var taskSheet = getTaskSheet_(ss);
    var layout = readLayout_(taskSheet);
    var tz = getTimeZone_(ss);
    var mailSheet = findMailboxSheet_(ss);
    if (!mailSheet) return { ok: false, error: "'" + MAILBOX_SHEET_NAME + "' 탭을 찾지 못했어요." };
    var mailLayout = readMailboxLayout_(mailSheet);
    var mailLastRow = mailSheet.getLastRow();
    var firstRow = Math.max(mailLayout.headerRow + 1, mailLastRow - MAILBOX_SYNC_SCAN + 1);
    var stamp = Utilities.formatDate(new Date(), MAILBOX_TZ, 'yyyy-MM-dd HH:mm');
    if (mailLastRow < firstRow) return { ok: true, ts: stamp, scanned: 0, updated: 0, skipped: 0, ambiguous: 0, items: [] };

    var count = mailLastRow - firstRow + 1;
    var mailVals = mailSheet.getRange(firstRow, 1, count, mailLayout.width).getValues();
    var rows = [];
    for (var i = 0; i < mailVals.length; i++) {
      var row = mailVals[i];
      var numTxt = trim_(cellText_(row[mailLayout.num], tz));
      var instr = trim_(cellText_(row[mailLayout.instruction], tz));
      rows.push({
        rowNo: firstRow + i,
        num: numTxt,
        numKey: /^\d+$/.test(numTxt) ? String(parseInt(numTxt, 10)) : '',
        status: trim_(cellText_(row[mailLayout.status], tz)),
        instr: instr,
        report: trim_(cellText_(row[mailLayout.report], tz)),
        reportedAt: trim_(cellText_(row[mailLayout.reportedAt], tz)),
        ids: mailboxTaskIds_(instr)
      });
    }

    /* 우편함 A열 번호 → 그 행에 연결된 T-xxx
       ① 그 행 C열에 직접 T-xxx가 하나 있을 때  ② 핑크유미2 비고의 '우편함 N번' 전달 표기 */
    var numToId = {};
    for (var j = 0; j < rows.length; j++) {
      if (rows[j].numKey && rows[j].ids.length === 1) numToId[rows[j].numKey] = rows[j].ids[0];
    }

    var tasks = readTasks_(taskSheet, layout, tz);
    var taskById = {};
    for (var t = 0; t < tasks.length; t++) {
      var tn = idNumber_(tasks[t].id);
      if (tn > 0) taskById[padTaskId_(tn)] = tasks[t];
    }
    /* ② 핑크유미2 비고에 '우편함 N번(행M) … 전달'로 적힌 번호는 그 작업의 우편함 행이다.
       여러 작업이 같은 번호를 주장하면 모호하므로 쓰지 않는다. */
    var noteLinks = {}, noteClash = {};
    for (var t2 = 0; t2 < tasks.length; t2++) {
      var nt = idNumber_(tasks[t2].id);
      if (nt <= 0) continue;
      var noteTxt = String(tasks[t2].note || '');
      var nre = /우편함\s*(\d+)\s*번/g, nm;
      while ((nm = nre.exec(noteTxt)) !== null) {
        var nn = String(parseInt(nm[1], 10));
        var owner = padTaskId_(nt);
        if (noteLinks[nn] && noteLinks[nn] !== owner) noteClash[nn] = true;
        else noteLinks[nn] = owner;
      }
    }
    for (var nk in noteLinks) {
      if (!Object.prototype.hasOwnProperty.call(noteLinks, nk)) continue;
      if (noteClash[nk]) continue;
      if (numToId[nk] && numToId[nk] !== noteLinks[nk]) { delete numToId[nk]; continue; }   /* 서로 다르면 모호 → 버림 */
      if (!numToId[nk]) numToId[nk] = noteLinks[nk];
    }

    var c = layout.cols;
    var items = [], updated = 0, skipped = 0, ambiguous = 0;
    for (var k = 0; k < rows.length; k++) {
      var r = rows[k];
      if (!r.report) continue;                       /* D열(보고)이 비면 아직 실제 회신이 없음 */
      var targetId = '';
      if (r.ids.length === 1) targetId = r.ids[0];
      else if (r.ids.length > 1) { ambiguous++; items.push({ num: r.num, row: r.rowNo, reason: 'T 번호가 여러 개라 건너뜀' }); continue; }
      else {
        /* 직접 T-xxx가 없으면 ① C열 맨 앞 제목의 'N번 추가 기준' 같은 참조 → ② 이 우편함 번호 자체의 연결 순서로
           한 번만 추적한다. (본문 중간의 '우편함 65번' 언급이나 여러 T 번호가 엮이면 건너뜀) */
        var leadNums = mailboxLeadRefNums_(r.instr);
        var found = {};
        for (var q = 0; q < leadNums.length; q++) {
          var refId = numToId[leadNums[q]];
          if (refId) found[refId] = true;
        }
        var keys = Object.keys(found);
        if (keys.length === 1) targetId = keys[0];
        else if (keys.length > 1) { ambiguous++; continue; }
        else if (r.numKey && numToId[r.numKey]) targetId = numToId[r.numKey];
      }
      if (!targetId) { skipped++; continue; }
      var task = taskById[targetId];
      if (!task) { skipped++; items.push({ id: targetId, num: r.num, reason: '핑크유미2에 해당 작업ID 행이 없음' }); continue; }
      if (task.status === '완료') { skipped++; continue; }   /* 이미 완료면 덮어쓰지 않음 */

      var numLabel = r.numKey || String(r.rowNo);
      var hash = mailboxSyncHash_(r.status + '|' + r.report + '|' + r.reportedAt);
      var markHead = '[우편함 ' + numLabel + '번 동기화 #' + hash;
      var existing = String(task.note || '') + ' ' + String(task.summary || '');
      if (existing.indexOf(markHead) >= 0) { skipped++; continue; }   /* 같은 내용 이미 반영됨 */

      var blocked = BLOCKED_REPORT_RE.test(r.report);
      var newStatus = task.status;
      var stampNeeded = false;
      if (r.status === '완료') { newStatus = '완료'; stampNeeded = !trim_(task.completedAt); }
      else if (blocked && (task.status === '대기' || task.status === '진행중')) newStatus = '확인필요';

      var mark = mailboxSyncMark_(numLabel, hash, stamp, r.report);
      var oldNote = String(task.note || '').trim();
      var newNote = oldNote ? (oldNote + ' · ' + mark) : mark;

      /* 결과요약(F)이 비어 있는 완료 건은 결과요약에도 남긴다 */
      var oldSummary = String(task.summary || '');
      var newSummary = oldSummary;
      if (newStatus === '완료' && !trim_(oldSummary)) {
        newSummary = '[우편함 ' + numLabel + '번 회신] ' + trim_(r.report.replace(/\s+/g, ' ').slice(0, 500));
      }

      if (newStatus !== task.status) taskSheet.getRange(task.row, c.status + 1).setValue(newStatus);
      if (newSummary !== oldSummary) taskSheet.getRange(task.row, c.summary + 1).setValue(newSummary);
      taskSheet.getRange(task.row, c.note + 1).setValue(newNote);
      if (newStatus === '완료' && stampNeeded) setStampCell_(taskSheet, task.row, c.completedAt + 1, stamp);

      task.status = newStatus; task.summary = newSummary; task.note = newNote;
      if (newStatus === '완료' && stampNeeded) task.completedAt = stamp;
      updated++;
      items.push({ id: targetId, num: numLabel, mailRow: r.rowNo, status: newStatus, blocked: blocked, report: trim_(r.report).slice(0, 80) });
    }

    return { ok: true, ts: stamp, scanned: rows.length, updated: updated, skipped: skipped, ambiguous: ambiguous, items: items };
  } catch (err) {
    return { ok: false, error: errorMessage_(err) };
  } finally {
    try { lock.releaseLock(); } catch (errLock) {}
  }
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
/* 핑크유미2 전용 3인 총괄 조직 (v14)                                            */
/*   핑크 1호 = 총괄·실행 리드 / 핑크 2호 = 조사·초안·교차검증 / 유미 = 기획·구조·리스크 */
/* ========================================================================== */

var ORG_ROLES = {
  pink1: { name: '핑크 1호', role: '총괄 · 실행 리드', duty: '지시 접수 → 역할 분배 → 코딩·배포·문서·시트/드라이브 총괄 및 최종 보고' },
  pink2: { name: '핑크 2호', role: '조사 · 초안 · 교차검증', duty: '사례·자료 조사, 초안 작성, 빠진 점·반론 짚기' },
  yumi:  { name: '유미', role: '기획 · 구조 · 리스크 점검', duty: '아이디어 보완, 사용자 시선 체크, 체크리스트·기록 정리' }
};

var TURN_MAX = 8;            /* turns 최대 턴 수 */
var TURN_TEXT_MAX = 320;     /* 한 턴 최대 글자 */

function teamIdentityLines_() {
  return [
    '[정체성 — 일 잘하는 실제 전문가이자 서로 친구]',
    '- 너희 세 사람(핑크 1호·핑크 2호·유미)은 각자 분야에서 일 잘하는 실제 전문가이고, 서로 편하게 지내는 친구·동료다.',
    '- 시킨 말만 수동적으로 반복하지 않는다. 각자 전문 분야 관점에서 대장님이 놓칠 수 있는 리스크·더 나은 대안·다음 할 일을 스스로 먼저 찾아 제안한다.',
    '- 대장님께는 예의를 갖춰(해요체) 말하고, 셋이 서로 이야기할 때는 격식 없이 편한 친구·동료 말투(반말·구어체)로 의견을 나누며 공감이나 가벼운 농담도 살짝 섞는다.'
  ].join('\n');
}

function orgRoleLines_() {
  return [
    '- pink1 (핑크 1호 · 총괄 · 실행 리드): 지시 접수 → 역할 분배 → 코딩·배포·문서·시트/드라이브 총괄 및 최종 보고. 밝고 당차고 추진력 있게, 군더더기 없이 핵심부터 말하며 앞장서서 일을 나눠 맡긴다.',
    '- pink2 (핑크 2호 · 조사 · 초안 · 교차검증): 사례·자료 조사, 초안 작성, 빠진 점·반론 짚기. 차분하고 꼼꼼하며 "그 전에 한 가지"처럼 빠진 구석을 짚는다.',
    '- yumi (유미 · 기획 · 구조 · 리스크 점검): 아이디어 보완, 사용자 시선 체크, 체크리스트·기록 정리. 정돈되고 세심하며 "사용자 입장에서 보면"처럼 놓치기 쉬운 지점을 챙긴다.'
  ].join('\n');
}

function normalizeSpeaker_(raw) {
  var v = String(raw == null ? '' : raw).toLowerCase().replace(/\s+/g, '');
  if (!v) return '';
  if (v === 'pink1' || v === 'pink_1') return 'pink1';
  if (v === 'pink2' || v === 'pink_2') return 'pink2';
  if (v === 'yumi') return 'yumi';
  if (/핑크1|1호|^p1$/.test(v)) return 'pink1';
  if (/핑크2|2호|^p2$/.test(v)) return 'pink2';
  if (/유미/.test(v)) return 'yumi';
  return '';
}

/* [{speaker, text}] 로 정규화 (speaker/who/from 모두 허용) */
function normalizeTurns_(raw) {
  var out = [];
  var arr = (Object.prototype.toString.call(raw) === '[object Array]') ? raw : [];
  for (var i = 0; i < arr.length; i++) {
    var it = arr[i] || {};
    var who = normalizeSpeaker_(it.speaker || it.who || it.from);
    var text = String(it.text || '').replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, '');
    if (!who || !text) continue;
    out.push({ speaker: who, text: text.slice(0, TURN_TEXT_MAX) });
  }
  if (out.length > TURN_MAX) out = out.slice(0, TURN_MAX);
  return out;
}

/* 전체(3인) 대화 turns 정리 — 절대 기준 보정:
   핑크 1호(총괄)를 반드시 첫 발언자로 올리고, 연속 같은 발언자·똑같은 문장·6턴 초과를 다듬는다 */
function arrangeGroupTurns_(turns) {
  var arr = (turns || []).slice();
  if (arr.length > 6) arr = arr.slice(0, 6);
  var norm = [];
  for (var i = 0; i < arr.length; i++) {
    var t = arr[i] || {};
    var who = normalizeSpeaker_(t.speaker || t.who);
    var text = String(t.text || '').replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, '');
    if (!who || !text) continue;
    norm.push({ speaker: who, text: text.slice(0, TURN_TEXT_MAX) });
  }
  /* 1) 핑크 1호(총괄)를 반드시 첫 발언자로 */
  var p1 = -1;
  for (var k = 0; k < norm.length; k++) { if (norm[k].speaker === 'pink1') { p1 = k; break; } }
  if (p1 > 0) {
    var first = norm.splice(p1, 1)[0];
    norm.unshift(first);
  } else if (p1 < 0 && norm.length) {
    norm[0] = { speaker: 'pink1', text: norm[0].text };   /* 핑크1이 빠졌으면 첫 발언을 총괄로 보정 */
  }
  /* 2) 연속 같은 발언자는 합치고, 똑같은 문장은 건너뛰고, 6턴을 넘기지 않는다 */
  var out = [];
  for (var j = 0; j < norm.length; j++) {
    var it = norm[j];
    if (out.length && out[out.length - 1].speaker === it.speaker) {
      out[out.length - 1] = { speaker: it.speaker, text: (out[out.length - 1].text + ' ' + it.text).slice(0, TURN_TEXT_MAX) };
      continue;
    }
    if (out.length && out[out.length - 1].text === it.text) continue;
    out.push(it);
    if (out.length >= 6) break;
  }
  return out;
}

/* 예전 replies([{who,text}]) → turns([{speaker,text}]) */
function turnsFromReplies_(replies) {
  var out = [];
  for (var i = 0; i < (replies || []).length; i++) {
    var r = replies[i] || {};
    var who = normalizeSpeaker_(r.who || r.speaker);
    var text = String(r.text || '').replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, '');
    if (who && text) out.push({ speaker: who, text: text.slice(0, TURN_TEXT_MAX) });
  }
  return out;
}

/* turns([{speaker,text}]) → 하위 호환 replies([{who,text}]) — 사람별 마지막 발언 */
function repliesFromTurns_(turns) {
  var last = {};
  var order = [];
  for (var i = 0; i < (turns || []).length; i++) {
    var t = turns[i] || {};
    var who = normalizeSpeaker_(t.speaker || t.who);
    var text = String(t.text || '').replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, '');
    if (!who || !text) continue;
    if (!last[who]) order.push(who);
    last[who] = text;
  }
  var out = [];
  for (var k = 0; k < order.length; k++) out.push({ who: order[k], text: last[order[k]] });
  return out;
}

/* 3인 핑퐁 대화를 한 줄 요약으로: "핑크 1호: ... / 핑크 2호: ... / 유미: ..." */
function buildTeamDigest_(turns, maxChars) {
  if (!turns || !turns.length) return '';
  var max = maxChars || 400;
  var lines = [];
  for (var i = 0; i < turns.length; i++) {
    var t = turns[i] || {};
    var who = normalizeSpeaker_(t.speaker || t.who);
    var txt = clipText_(t.text || '', 120);
    if (!who || !txt) continue;
    var nm = (ORG_ROLES[who] && ORG_ROLES[who].name) || who;
    lines.push(nm + ': ' + txt);
  }
  return clipText_(lines.join(' / '), max);
}

/* 결과요약에 넣을 3인 핵심 의견: 사람별 첫 발언 발췌 */
function buildKeyOpinions_(turns, maxChars) {
  if (!turns || !turns.length) return '';
  var max = maxChars || 240;
  var first = {};
  var order = [];
  for (var i = 0; i < turns.length; i++) {
    var t = turns[i] || {};
    var who = normalizeSpeaker_(t.speaker || t.who);
    if (!who || !t.text) continue;
    if (!first[who]) { first[who] = t.text; order.push(who); }
  }
  var parts = [];
  for (var k = 0; k < order.length; k++) {
    var nm = (ORG_ROLES[order[k]] && ORG_ROLES[order[k]].name) || order[k];
    parts.push(nm + ' "' + clipText_(first[order[k]], 70) + '"');
  }
  return clipText_(parts.join(', '), max);
}

/* ========================================================================== */
/* 시트 기억 — 최근 완료 10건 + 현재 대기·진행중·확인필요 → Gemini 프롬프트    */
/* ========================================================================== */

var MEMORY_DONE_MAX = 10;          /* 최근 완료된 실제 작업 기억 최대 건수 */
var MEMORY_TASK_CHARS = 220;       /* 프롬프트에 넣을 지시내용 길이 제한 */
var MEMORY_SUMMARY_CHARS = 360;    /* 프롬프트에 넣을 결과요약 길이 제한 */

function clipText_(s, max) {
  var t = String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
  if (t.length > max) t = t.slice(0, Math.max(0, max - 1)) + '…';
  return t;
}

/* 시트에서 '완료' 최근 최대 10건(최신 완료순)과 '대기·진행중·확인필요' 목록을 읽는다. */
function readSheetMemory_() {
  try {
    var ss = getSpreadsheet_();
    var sheet = getTaskSheet_(ss);
    var layout = readLayout_(sheet);
    var tz = getTimeZone_(ss);
    var tasks = readTasks_(sheet, layout, tz);
    var done = [];
    var active = [];
    for (var i = 0; i < tasks.length; i++) {
      var t = tasks[i];
      if (t.status === '완료') done.push(t);
      else if (t.status === '대기' || t.status === '진행중' || t.status === '확인필요') active.push(t);
    }
    done.sort(function (a, b) {
      var ka = a.completedAt || a.createdAt || '';
      var kb = b.completedAt || b.createdAt || '';
      if (ka !== kb) return ka < kb ? 1 : -1;   /* 최신 완료가 먼저 */
      return idNumber_(b.id) - idNumber_(a.id);
    });
    if (done.length > MEMORY_DONE_MAX) done = done.slice(0, MEMORY_DONE_MAX);
    active.sort(function (a, b) {
      var oa = { '진행중': 0, '확인필요': 1, '대기': 2 };
      var ob = { '진행중': 0, '확인필요': 1, '대기': 2 };
      var da = (oa[a.status] != null ? oa[a.status] : 9), db = (ob[b.status] != null ? ob[b.status] : 9);
      if (da !== db) return da - db;
      return idNumber_(b.id) - idNumber_(a.id);
    });
    return { completed: done, active: active, ok: true };
  } catch (err) {
    return { completed: [], active: [], ok: false };
  }
}

/* Gemini 프롬프트에 넣을 [최근 완료된 실제 작업 기억] + [현재 진행 중인 작업] 블록 */
function buildMemoryBlock_(mem) {
  if (!mem || !mem.ok) return '';
  var lines = [];
  lines.push('[최근 완료된 실제 작업 기억]  (구글 시트 \'' + CONFIG.SHEET_NAME + '\' 탭 기준 · 최신 완료순 최대 ' + MEMORY_DONE_MAX + '건)');
  if (mem.completed.length) {
    for (var i = 0; i < mem.completed.length; i++) {
      var t = mem.completed[i];
      var line = '- ' + (t.id || '?') + ' | 담당 ' + (t.assignee || '-') + ' | 완료 ' + (t.completedAt || t.createdAt || '-')
        + ' | 지시: ' + clipText_(t.task, MEMORY_TASK_CHARS)
        + ' | 결과요약: ' + clipText_(t.summary, MEMORY_SUMMARY_CHARS);
      if (t.link) line += ' | 링크: ' + clipText_(t.link, 200);
      lines.push(line);
    }
  } else {
    lines.push('(아직 완료된 작업이 없어요)');
  }
  lines.push('');
  lines.push('[현재 진행 중인 작업 (대기·진행중·확인필요)]');
  if (mem.active.length) {
    for (var j = 0; j < mem.active.length; j++) {
      var a = mem.active[j];
      var la = '- ' + (a.id || '?') + ' | 담당 ' + (a.assignee || '-') + ' | 상태 ' + a.status + ' | 등록 ' + (a.createdAt || '-')
        + ' | 지시: ' + clipText_(a.task, MEMORY_TASK_CHARS);
      if (a.summary) la += ' | 최근 보고·의견: ' + clipText_(a.summary, MEMORY_SUMMARY_CHARS);
      lines.push(la);
    }
  } else {
    lines.push('(대기·진행중·확인필요 상태인 작업이 없어요)');
  }
  return lines.join('\n');
}

function buildMemoryRules_() {
  return [
    '[실제 작업 기억 사용 규칙]',
    '- 위 [최근 완료된 실제 작업 기억]과 [현재 진행 중인 작업]은 지금 구글 시트에 실제로 있는 기록이다. 대장님이 최근 작업·진행 상황·완료 여부를 물으면 이 기록에 있는 작업ID(T-###)·담당자·시각·내용만 근거로 구체적으로 답한다.',
    '- "방금 고쳤어?", "어디까지 했어?", "그거 어떻게 됐어?" 같은 질문에는 해당 작업ID·담당자·완료 또는 진행 상태·결과요약을 바로 짚어서 답한다.',
    '- 기록에 없는 작업이나 사실은 지어내지 말고, 확인이 필요하면 짧게 물어본다.',
    '- 대장님이 "N번" 같은 번호로 물으면 위 목록에서 내용이 맞는 작업을 찾아 "N번(T-0NN)"처럼 작업ID와 함께 답한다.'
  ].join('\n');
}

/* 꿈다식 4단계 검토 원칙 (v12) — chat·instant 프롬프트에 공통으로 넣는다.
   ① 의도 한 줄 ② 기준·수치 확인 ③ 주의점·막힘 먼저 짚기 ④ 바로 할 다음 행동 */
function fourStepReviewLines_() {
  return [
    '[꿈다식 4단계 검토 원칙 — 답할 때 꼭 반영]',
    '- ① 의도 한 줄: 대장님이 진짜 원하는 것을 쉬운 말 한 줄로 먼저 짚는다.',
    '- ② 기준·수치 확인: 전에 정한 기준·숫자·치수·개수를 먼저 확인하고 그걸 근거로 말한다. 틀린 숫자를 지어내지 않는다.',
    '- ③ 주의점·막힘 먼저 짚기: 틀어질 수 있는 점·위험·막힘·확인 필요한 것을 결과보다 먼저 짚는다.',
    '- ④ 바로 할 다음 행동: 지금 바로 할 수 있는 다음 행동 하나를 분명하게 제시한다.',
    '- 초등학생도 알아듣게 쉬운 한국어로 짧게 말한다. (기존 친구·전문가 말투와 핑퐁 규칙은 그대로 유지)'
  ].join('\n');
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

  /* 0) 시트 기억(최근 완료 10건 + 현재 진행 중 목록)을 프롬프트에 넣기 위해 먼저 읽는다 */
  var memoryText = buildMemoryBlock_(readSheetMemory_());

  /* 1) 판별 + 3인 총괄·의견 핑퐁(turns) — 키가 없거나 AI 호출이 실패하면 지시를 잃지 않게 handoff(시트 대기)로 넘긴다 */
  var plan = null;
  if (apiKey) plan = planInstantTask_(apiKey, text, memoryText);
  var turns = (plan && plan.ok) ? (plan.turns || []) : [];
  if (!plan || !plan.ok || plan.type !== 'instant') {
    var handoff = registerHandoff_(text, target, noteIn, dryRun, turns);
    if (plan && plan.ok) {
      if (plan.title) handoff.title = plan.title;
      if (plan.reason) handoff.reason = plan.reason;
    } else if (!dryRun) {
      handoff.fallback = !apiKey ? 'GEMINI_API_KEY 없음' : (plan && plan.error ? String(plan.error).slice(0, 120) : 'AI 판별 실패');
    }
    return handoff;
  }

  /* 2) instant → 3인 총괄·의견(turns)을 반영해 완성본 문서 생성 */
  var doc = generateInstantDoc_(apiKey, text, plan.title, memoryText, turns);
  if (!doc || !doc.ok) {
    var handoff2 = registerHandoff_(text, target, noteIn, dryRun, turns);
    handoff2.fallback = doc && doc.error ? String(doc.error).slice(0, 120) : 'AI 즉석 생성 실패';
    return handoff2;
  }

  if (dryRun) {
    return {
      ok: true, mode: 'instant', dryRun: true,
      title: doc.title, summary: doc.summary,
      turns: turns, replies: repliesFromTurns_(turns),
      teamDigest: buildTeamDigest_(turns, 300),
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
    var rowOut = writeInstantTask_(sheet, layout, slot, text, target, noteIn, doc, file, tz, now, turns);
    return {
      ok: true,
      mode: 'instant',
      taskId: rowOut.id,
      title: doc.title,
      summary: doc.summary,
      turns: turns,
      replies: repliesFromTurns_(turns),
      teamDigest: buildTeamDigest_(turns, 300),
      driveUrl: file.url,
      docName: file.name,
      folderName: file.folderName,
      code: rowOut.code,
      row: rowOut.row,
      ts: rowOut.completedAt,
      model: doc.model,
      task: rowOut.task
    };
  } finally {
    try { lock.releaseLock(); } catch (errLock) {}
  }
}

/* handoff: 시트에 상태 '대기' 행으로 등록한다.
   - 3인 총괄 의견(turns)이 있으면: 결과요약(F)에 총괄 분배·팀 의견 요약, 비고(I)에 '3인 총괄 의견 첨부'를 남겨
     5분 감시(핑크 1호)가 바로 이어받을 수 있게 한다. */
function registerHandoff_(text, target, noteIn, dryRun, turns) {
  turns = turns || [];
  if (dryRun) return { ok: true, mode: 'handoff', dryRun: true, turns: turns, teamSummary: buildHandoffSummary_(turns) };
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = getSpreadsheet_();
    var sheet = getTaskSheet_(ss);
    var layout = readLayout_(sheet);
    var teamSummary = buildHandoffSummary_(turns);
    var noteCombined = noteIn;
    if (turns.length) noteCombined = noteCombined ? ('3인 총괄 의견 첨부 · ' + noteCombined) : '3인 총괄 의견 첨부';
    var added = addTask_(ss, sheet, layout, { content: text, target: target, note: noteCombined, summary: teamSummary });
    if (!added || added.ok !== true) return added || { ok: false, error: '시트에 대기 행을 등록하지 못했어요.' };
    return {
      ok: true,
      mode: 'handoff',
      taskId: added.taskId,
      code: added.code,
      ts: added.ts,
      turns: turns,
      replies: repliesFromTurns_(turns),
      teamSummary: teamSummary,
      task: added.task
    };
  } finally {
    try { lock.releaseLock(); } catch (errLock) {}
  }
}

/* 3인 총괄 의견(turns) → 대기 행 결과요약에 남길 한 줄 요약 */
function buildHandoffSummary_(turns) {
  var digest = buildTeamDigest_(turns, 600);
  return digest ? ('[3인 총괄 분배·팀 의견] ' + digest) : '';
}

/* Gemini 판별 + 3인 총괄 회의(turns):
   이 지시가 instant(AI 텍스트 생성만) 인지 handoff(외부 도구 필요) 인지 판별하고,
   곧바로 핑크 1호(총괄)·핑크 2호(조사·초안·교차검증)·유미(기획·구조·리스크)의 핑퐁 대화를 만든다. */
function planInstantTask_(apiKey, text, memoryText) {
  var schema = {
    type: 'OBJECT',
    properties: {
      type: { type: 'STRING' },
      title: { type: 'STRING' },
      reason: { type: 'STRING' },
      turns: {
        type: 'ARRAY',
        items: {
          type: 'OBJECT',
          properties: {
            speaker: { type: 'STRING' },
            text: { type: 'STRING' }
          },
          required: ['speaker', 'text']
        }
      }
    },
    required: ['type', 'title', 'turns']
  };
  var lines = [];
  lines.push('너는 현정섭 대장님의 협업실 "핑크유미2 저택"의 지시 분류기이자, 3인 총괄 회의를 이끄는 진행자다.');
  lines.push('아래 [대장님 지시]를 보고 ① 이 지시가 지금 여기서 AI 텍스트 생성만으로 끝까지 완성할 수 있는 작업인지(instant), 실제 외부 도구가 있어야만 하는 작업인지(handoff)를 판별하고, ② 곧바로 3인 총괄 회의(turns)를 진행한다.');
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
  lines.push('[핑크유미2 전용 3인 총괄 조직]');
  lines.push(orgRoleLines_());
  lines.push('');
  lines.push(teamIdentityLines_());
  lines.push('');
  lines.push('[3인 총괄 회의(turns) 규칙 — 절대 기준]');
  lines.push('- turns는 4~6턴의 자연스러운 핑퐁 대화다. 각 항목은 {"speaker":"pink1"|"pink2"|"yumi","text":"..."} 형식이다.');
  lines.push('- [1순위] 첫 번째 발언자는 반드시 핑크 1호(pink1·총괄)다. 핑크 1호가 먼저 받아서 핑크 2호·유미에게 구체적으로 일을 배분한다. (예: "대장님, 이건 제가 총괄할게요. 2호야, 관련 사례 먼저 훑어봐 줄래? 유미는 빠질 점 체크해 줘.")');
  lines.push('- [꿈다식 4단계 검토] 모든 회의와 문서에서 ① 의도 한 줄 ② 기준·수치 확인 ③ 주의점·막힘 먼저 짚기 ④ 바로 할 다음 행동을 반영한다. 특히 기준·수치와 막힐 점을 결과보다 먼저 짚는다.');
  lines.push('- [앵무새 금지] 세 사람이 "네 대장님! 알겠습니다!"처럼 똑같이 나열 대답하지 않는다. 각자 역할·관점이 다른 말을 한다.');
  lines.push('- [사람 말투] "~검토하겠습니다", "~완료했습니다" 같은 기계적·보고서식 말투 금지. 팀원들이 회의실·카톡에서 일하면서 주고받듯 짧고 자연스러운 구어체로 1~2줄씩 말한다.');
  lines.push('- 서로 이름을 부르며 앞사람 의견에 실제로 호응·반론·보완하며 이어간다. (예: 핑크2 "오케이, 잠깐 봤는데 A쪽은 이미 포화고 B 틈새가 훨씬 낫겠더라." / 유미 "맞아, 나도 그 생각 했어. 대신 초기 유입이 약할 수 있으니까 그 부분만 1호가 보완해서 넣자." / 핑크1 "좋아, 두 사람 의견 다 넣어서 초안 바로 정리해 올릴게요!")');
  lines.push('- instant면: 3인이 "무엇을 어떤 구조·관점·체크리스트로 만들지" 의견을 주고받는다. handoff면: 핑크 1호가 역할을 분배하고, 핑크 2호가 조사·초안·빠진 점·주의점을, 유미가 기획·구조·리스크·체크리스트를 보태고, 핑크 1호가 다시 받아 실행 순서를 정리한다.');
  lines.push('- 같은 문장 반복·동물 소리·로봇 같은 인공 말투 금지.');
  lines.push('');
  if (memoryText) {
    lines.push(memoryText);
    lines.push('');
    lines.push(buildMemoryRules_());
    lines.push('');
  }
  lines.push('[대장님 지시]');
  lines.push(text);
  lines.push('');
  lines.push('반드시 아래 JSON 형식으로만 답한다: {"type":"instant" 또는 "handoff","title":"...","reason":"...","turns":[{"speaker":"pink1","text":"..."},{"speaker":"pink2","text":"..."},{"speaker":"yumi","text":"..."},{"speaker":"pink1","text":"..."}]}');

  var r = geminiJsonCall_(apiKey, lines.join('\n'), schema, 1400, 0.6);
  if (!r.ok) return r;
  var p = r.parsed || {};
  var rawType = String(p.type || '').toLowerCase();
  var type = (rawType.indexOf('instant') >= 0) ? 'instant' : 'handoff';
  var title = cleanDocTitle_(p.title) || cleanDocTitle_(text) || '즉석 작업';
  var turns = normalizeTurns_(p.turns);
  if (!turns.length) turns = normalizeTurns_(p.replies);
  turns = arrangeGroupTurns_(turns);   /* 핑크 1호 총괄이 반드시 1순위 발언자 */
  return {
    ok: true,
    type: type,
    title: title,
    reason: String(p.reason || '').replace(/\s+/g, ' ').trim().slice(0, 200),
    turns: turns,
    model: r.model
  };
}

/* 예전 이름 호환용 */
function classifyInstantTask_(apiKey, text, memoryText) {
  return planInstantTask_(apiKey, text, memoryText);
}

/* instant 판별된 지시 → 3인 총괄 의견(turns)을 반영한 완성본 한국어 마크다운 문서 생성 */
function generateInstantDoc_(apiKey, text, clsTitle, memoryText, turns) {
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
  lines.push('너는 현정섭 대장님의 "꿈꾸는 다락방(핑크유미2 저택)"에서 일하는 실무 AI 비서 "핑크 1호"다. 3인 총괄 조직(핑크 1호·핑크 2호·유미)의 의견을 모아 완성본을 낸다.');
  lines.push('대장님의 지시를 지금 바로 쓸 수 있는 완성본 한국어 마크다운 문서로 작성한다.');
  lines.push('');
  lines.push('[작성 규칙]');
  lines.push('- 인사말·변명·메타 설명 없이, 문서 제목(# ...)과 결과물 본문부터 바로 쓴다.');
  lines.push('- 깔끔한 한국어 마크다운(# 제목, ## 소제목, 번호·글머리 목록, 표, 체크박스 등)으로 읽기 쉽게 정리한다.');
  lines.push('- 바로 복사해 쓸 수 있을 만큼 구체적으로 쓰되, 군더더기 없이 핵심만 담는다.');
  lines.push('- 확인되지 않은 사실은 지어내지 말고, 필요한 가정이나 확인할 점은 짧게 표시한다.');
  lines.push('- 대장님을 부를 때는 "대장님"이라 하고, 친근한 해요체로 쓴다.');
  lines.push('- 분량은 지시에 맞게: 간단한 지시는 짧게, 기획서·대본은 충분히 자세히.');
  lines.push('- 문서 맨 앞에 [① 의도 한 줄] [② 기준·수치 확인] [③ 주의점·막힘] [④ 바로 할 다음 행동]을 짧게 먼저 정리한 뒤 본문을 쓴다.');
  lines.push('');
  lines.push(fourStepReviewLines_());
  lines.push('');
  if (turns && turns.length) {
    lines.push('[3인 총괄 회의 의견 — 반드시 반영해서 작성]');
    for (var ti = 0; ti < turns.length; ti++) {
      var tt = turns[ti] || {};
      var nm = (ORG_ROLES[tt.speaker] && ORG_ROLES[tt.speaker].name) || tt.speaker || '';
      if (nm && tt.text) lines.push('- ' + nm + ': ' + tt.text);
    }
    lines.push('위 3인 의견의 구조·아이디어·체크리스트·주의점을 실제 문서에 반영한다. (회의 내용 자체를 길게 옮기지 말고 결과물에 녹인다.)');
    lines.push('');
  }
  if (memoryText) {
    lines.push(memoryText);
    lines.push('');
    lines.push(buildMemoryRules_());
    lines.push('위 [최근 완료된 실제 작업 기억]과 [현재 진행 중인 작업]을 참고해, 이어서 하는 일이면 맥락에 맞게 쓰고 기록에 없는 사실은 지어내지 않는다.');
    lines.push('');
  }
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

/* 다음 빈 행·다음 작업ID(T-0NN)·오늘 순번([웹앱-YYYYMMDD-NN])을 addTask_ 와 같은 규칙으로 찾는다. */
function nextTaskSlot_(sheet, layout, tz, now) {
  var startRow = layout.headerRow + 1;
  var lastRow = sheet.getLastRow();
  var count = lastRow >= startRow ? Math.min(lastRow - startRow + 1, CONFIG.MAX_ROWS) : 0;
  var width = layout.width;
  var c = layout.cols;
  var rows = count > 0 ? sheet.getRange(startRow, 1, count, width).getValues() : [];
  var today = Utilities.formatDate(now, tz, 'yyyyMMdd');
  var prefix = '[' + CONFIG.WEBAPP_CODE + '-' + today + '-';
  var maxId = 0;
  var seqToday = 0;
  var firstEmptyRow = 0;

  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var allEmpty = true;
    for (var j = 0; j < width; j++) {
      if (trim_(cellText_(r[j], tz))) { allEmpty = false; break; }
    }
    if (allEmpty && !firstEmptyRow) firstEmptyRow = startRow + i;
    var num = idNumber_(trim_(cellText_(r[c.id], tz)));
    if (num > maxId) maxId = num;
    var ct = trim_(cellText_(r[c.task], tz));
    if (ct && ct.indexOf(prefix) >= 0) seqToday++;
  }

  var targetRow = firstEmptyRow || (startRow + rows.length);
  if (sheet.getMaxRows() < targetRow) {
    sheet.insertRowsAfter(sheet.getMaxRows(), targetRow - sheet.getMaxRows());
  }
  var seq = ('0' + (seqToday + 1)).slice(-2);
  return {
    targetRow: targetRow,
    nextId: padTaskId_(maxId + 1),
    today: today,
    code: '[' + CONFIG.WEBAPP_CODE + '-' + today + '-' + seq + ']'
  };
}

/* 즉석 완료 행 기록: 상태 '완료', 결과요약 '[AI 즉석 완료] 요약', 결과링크=드라이브 URL, 완료시각=현재 시각. */
function writeInstantTask_(sheet, layout, slot, text, target, noteIn, doc, file, tz, now, turns) {
  var width = layout.width;
  var c = layout.cols;
  var stamp = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm');
  var assignee = normalizeAssignee_(target);
  var contentOut = slot.code + ' ' + text;
  var summary = String(doc.summary || '').replace(/\s+/g, ' ').replace(/^\s+|\s+$/g, '');
  var summaryOut = '[AI 즉석 완료] ' + (summary || ((doc.title || '문서') + ' 완성'));
  var keyOp = buildKeyOpinions_(turns, 220);
  if (keyOp) summaryOut += ' · 3인 의견: ' + keyOp;   /* 결과요약에 3인 핵심 의견 포함 */
  var noteParts = [];
  noteParts.push('저택2 AI 즉석 처리');
  if (turns && turns.length) noteParts.push('3인 총괄 의견 첨부');
  if (noteIn) noteParts.push(noteIn);
  var noteOut = noteParts.join(' · ');

  var out = [];
  for (var k = 0; k < width; k++) out.push('');
  out[c.id] = slot.nextId;
  out[c.createdAt] = stamp;
  out[c.assignee] = assignee;
  out[c.status] = '완료';
  out[c.task] = contentOut;
  out[c.summary] = summaryOut;
  out[c.link] = file.url;
  out[c.completedAt] = stamp;
  out[c.note] = noteOut;
  sheet.getRange(slot.targetRow, 1, 1, width).setValues([out]);
  /* B열(등록시각)·H열(완료시각)은 텍스트(@) 서식으로 다시 써서 자동 날짜 변환(+9시간 틀어짐)을 막는다 */
  setStampCell_(sheet, slot.targetRow, c.createdAt + 1, stamp);
  setStampCell_(sheet, slot.targetRow, c.completedAt + 1, stamp);

  return {
    ok: true,
    id: slot.nextId,
    code: slot.code,
    row: slot.targetRow,
    completedAt: stamp,
    task: {
      id: slot.nextId,
      createdAt: stamp,
      assignee: assignee,
      status: '완료',
      task: contentOut,
      summary: summaryOut,
      link: file.url,
      completedAt: stamp,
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
  var target = normalizeSpeaker_(body.target);   /* pink1·pink2·yumi (이름·@태그 모두 허용), '전체'면 '' */
  if (target !== 'pink1' && target !== 'pink2' && target !== 'yumi') target = '';
  var direct = (body.direct === true || body.direct === 'true' || body.direct === '1');
  /* 시트의 최근 완료 10건 + 현재 대기·진행중·확인필요 목록을 프롬프트에 넣는다 */
  var memoryText = buildMemoryBlock_(readSheetMemory_());
  var prompt = buildChatPrompt_(text, history, target, direct, !!img, memoryText);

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

function buildChatPrompt_(text, history, target, direct, hasImage, memoryText) {
  var lines = [];
  var solo = !!target;
  var soloRole = (ORG_ROLES[target] && ORG_ROLES[target].role) || '';
  var soloName = (ORG_ROLES[target] && ORG_ROLES[target].name) || target;
  lines.push('너는 현정섭 대장님의 협업실 "핑크유미2"에 함께 있는 세 사람, 핑크 1호·핑크 2호·유미다.');
  lines.push('세 사람은 실제 사람이 동료처럼 대화하듯 한국어로 자연스럽게 답한다. 동물 소리(멍멍·야옹 등)나 웃음 소리, 로봇 같은 인공 말투, 과한 이모지·과한 감탄사는 쓰지 않는다.');
  lines.push('');
  lines.push('[핑크유미2 전용 3인 총괄 조직 — 역할과 성격·말투]');
  lines.push('- pink1 (핑크 1호 · 총괄 · 실행 리드 / 실무 반장): 지시 접수 → 역할 분배 → 코딩·배포·문서·시트/드라이브 총괄 및 최종 보고. 밝고 당차고 추진력이 있다. 군더더기 없이 핵심부터 딱딱 짚고, 무엇을 언제 어떻게 할지 바로 말한다.');
  lines.push('- pink2 (핑크 2호 · 조사 · 초안 · 교차검증): 차분하고 꼼꼼하다. 사례·자료 조사를 하고 초안을 쓰며, 빠진 점·반론·위험·주의할 점을 더블체크해서 짚어 준다.');
  lines.push('- yumi (유미 · 기획 · 구조 · 리스크 점검 / 총괄실장): 정돈되고 세심하다. 아이디어를 보완하고 사용자 시선에서 체크하며, 체크리스트·기록을 정리하고 전체 흐름을 짚어 준다.');
  lines.push('- 세 사람 모두 실제 사람 팀원의 자연스러운 말투로 말한다. 동물 흉내·로봇 같은 인공 말투·상투적인 AI 말투는 쓰지 않는다.');
  lines.push('');
  lines.push(teamIdentityLines_());
  lines.push('');
  if (solo) {
    lines.push('[이번 대화 모드 — 1:1 단독 대화]');
    lines.push('- 지금은 대장님이 @태그/지목으로 ' + soloName + '(' + target + ' · ' + soloRole + ') 한 사람에게만 콕 집어 말했다.');
    lines.push('- 오직 ' + soloName + ' 혼자만 1개 답변한다. 다른 두 사람은 절대 말하지 않는다.');
    lines.push('- turns는 딱 1개만 넣는다: [{"speaker":"' + target + '","text":"..."}]. 다른 사람 이름은 turns에 넣지 않는다.');
    lines.push('- ' + soloName + '의 역할·성격·말투 그대로, 대장님의 이번 말과 [최근 대화] 맥락을 읽고 짧고 자연스러운 구어체 1~2줄로 구체적으로 답한다. (예: "네, 그렇게 하면 돼요."처럼 뭉뚱그리지 말고 이번 말의 내용을 직접 꺼내서 답한다. "~검토하겠습니다" 같은 보고서 말투 금지, "네 대장님! 알겠습니다!" 같은 앵무새 대답 금지.)');
    lines.push('- 대장님을 부를 때는 "대장님"이라고 하고, 친근한 해요체로 말한다.');
    lines.push('- 모르는 사실은 지어내지 말고 짧게 확인하자고 말한다. 이모지(이모티콘)는 꼭 필요할 때만 최소한으로 쓴다.');
  } else {
    lines.push('[답하기 규칙 — 사람처럼 의견 주고받는 핑퐁 대화, 절대 기준]');
    lines.push('- 대장님의 이번 말과 [최근 대화] 맥락을 읽고, 세 사람이 서로 이름을 부르며 앞사람 의견에 실제로 호응·반론·보완하는 자연스러운 핑퐁 대화(turns)를 만든다. turns는 4~6턴을 권장하고 각 항목은 {"speaker":"pink1"|"pink2"|"yumi","text":"..."} 형식이다.');
    lines.push('- [1순위] 첫 번째 발언자는 반드시 핑크 1호(pink1·총괄)다. 핑크 1호가 먼저 대답하고 핑크 2호·유미에게 구체적으로 일을 배분한다. (예: "대장님, 이건 제가 총괄할게요. 2호야, 관련 사례 먼저 훑어봐 줄래? 유미는 빠질 점 체크해 줘.")');
    lines.push('- [앵무새 금지] 세 사람이 "네 대장님! 알겠습니다!"처럼 똑같이 나열 대답하지 않는다. 각자 역할·관점이 다른 말을 한다.');
    lines.push('- [사람 말투] "~검토하겠습니다", "~완료했습니다" 같은 기계적·보고서식 말투 금지. 팀원들이 회의실·카톡에서 일하면서 주고받듯 짧고 자연스러운 구어체로 1~2줄씩 말한다.');
    lines.push('- 각자 한 마디씩 뚝딱 끊어 말하지 말고, 반드시 앞 턴 발언자의 이름이나 의견을 직접 언급하며 이어간다. (예: 핑크2 "오케이, 잠깐 봤는데 A쪽은 이미 포화고 B 틈새가 훨씬 낫겠더라." / 유미 "맞아, 나도 그 생각 했어. 대신 초기 유입이 약할 수 있으니까 그 부분만 1호가 보완해서 넣자." / 핑크1 "좋아, 두 사람 의견 다 넣어서 초안 바로 정리해 올릴게요!")');
    lines.push('- 핑크 2호와 유미가 이름을 부르며 보태고 반론하면, 핑크 1호가 다시 받아 정리한다.');
    lines.push('- 대장님이 이름을 부르면(예: "유미야", "1호야" — @태그 없는 호명) 그 사람이 첫 턴을 시작해 가장 자세히 답하고 나머지 둘이 이어서 보탠다.');
    lines.push('- 대장님을 부를 때는 "대장님"이라고 하고, 친근한 해요체로 말한다. 모르는 사실은 지어내지 말고 짧게 확인하자고 말한다. 이모지(이모티콘)는 꼭 필요할 때만 최소한으로 쓴다.');
  }
  lines.push('');
  lines.push(fourStepReviewLines_());
  lines.push('');
  lines.push('[지시 감지]');
  lines.push('- 대장님이 "~해줘", "~해라", "~하자", "~진행해"처럼 무언가를 직접 시키면 지시다. 이때 shouldCreateTask=true 로 하고, suggestedTask에 작업 시트에 올릴 한 줄 지시문을 군더더기 없이 핵심만 한국어 1문장으로 적는다.');
  lines.push('- "~할까?", "~어때?", "~좋을까?"처럼 묻거나 의견을 구하는 말, 질문·잡담·감사·안부는 지시가 아니다. 이때는 shouldCreateTask=false, suggestedTask="" 로 둔다.');
  if (direct) lines.push('- 지금은 대장님이 [📋 지시] 모드로 보냈으니 작업 등록이 맞다: shouldCreateTask=true 로 한다.');
  if (hasImage) {
    lines.push('');
    lines.push('[첨부 사진]');
    if (solo) {
      lines.push('- 대장님이 방금 사진 한 장을 함께 보냈다. 사진에 실제로 보이는 것(사물·사람·구도·색·글자 등)만 근거로 삼아 ' + soloName + ' 혼자 1~3문장으로 코멘트하거나 다음에 할 일을 짧게 안내한다.');
    } else {
      lines.push('- 대장님이 방금 사진 한 장을 함께 보냈다. 사진에 실제로 보이는 것(사물·사람·구도·색·글자 등)만 근거로 삼아 세 사람이 위 핑퐁 규칙대로 서로 이름을 부르며 사진에 대한 의견을 주고받는다(4~5턴).');
    }
    lines.push('- 사진에 없는 내용은 지어내지 말고, 잘 안 보이면 짧게 확인하자고 말한다.');
    lines.push('- 사진에 대해 고치거나 만들어 달라는 말이 없으면 shouldCreateTask=false, suggestedTask="" 로 둔다.');
  }
  if (memoryText) {
    lines.push('');
    lines.push(memoryText);
    lines.push('');
    lines.push(buildMemoryRules_());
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
  if (solo) {
    lines.push('(지금 ' + soloName + '(' + target + ') 한 사람에게만 말함 — ' + soloName + ' 혼자 1개 답변, turns 1개)');
  }
  lines.push('');
  if (solo) {
    lines.push('반드시 아래 JSON 형식으로만 답한다. turns에는 ' + target + ' 한 사람의 답변 딱 1개만 들어간다.');
    lines.push('{"turns":[{"speaker":"' + target + '","text":"..."}],"shouldCreateTask":false,"suggestedTask":""}');
  } else {
    lines.push('반드시 아래 JSON 형식으로만 답한다. turns에는 pink1·pink2·yumi가 서로 이름을 부르며 주고받는 핑퐁 대화 4~6턴이 들어간다.');
    lines.push('{"turns":[{"speaker":"pink1","text":"..."},{"speaker":"pink2","text":"..."},{"speaker":"yumi","text":"..."},{"speaker":"pink1","text":"..."}],"shouldCreateTask":false,"suggestedTask":""}');
  }
  return lines.join('\n');
}

function callGemini_(model, apiKey, prompt, target, image) {
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent?key=' + encodeURIComponent(apiKey);
  var genConfig = {
    temperature: 0.9,
    maxOutputTokens: 1800,
    responseMimeType: 'application/json',
    responseSchema: {
      type: 'OBJECT',
      properties: {
        turns: {
          type: 'ARRAY',
          items: {
            type: 'OBJECT',
            properties: {
              speaker: { type: 'STRING' },
              text: { type: 'STRING' }
            },
            required: ['speaker', 'text']
          }
        },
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
      required: ['turns', 'shouldCreateTask', 'suggestedTask']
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
    /* JSON 이 아니면 일반 문장이라도 대답으로 살린다 */
    var fbWho = target || 'pink1';
    return {
      ok: true, model: model, ts: new Date().toISOString(),
      turns: [{ speaker: fbWho, text: outText.slice(0, 280) }],
      replies: [{ who: fbWho, text: outText.slice(0, 280) }],
      shouldCreateTask: false, suggestedTask: ''
    };
  }
  var replyMap = {};
  var arr = (Object.prototype.toString.call(parsed.replies) === '[object Array]') ? parsed.replies : [];
  for (var r = 0; r < arr.length; r++) {
    var it = arr[r] || {};
    var w = normalizeSpeaker_(it.who || it.speaker);
    if (!w) continue;
    var t = String(it.text || '').replace(/\s+/g, ' ').trim();
    if (t) replyMap[w] = t.slice(0, 400);
  }
  var order = ['pink1', 'pink2', 'yumi'];
  var replies = [];
  for (var k = 0; k < order.length; k++) {
    if (replyMap[order[k]]) replies.push({ who: order[k], text: replyMap[order[k]] });
  }
  var turns = normalizeTurns_(parsed.turns);
  if (!turns.length) turns = turnsFromReplies_(replies);   /* 예전 replies만 온 응답도 turns로 변환 */

  if (target) {
    /* 1:1 단독 대화 — target 한 사람의 1개 답변만 돌려준다 */
    var only = [];
    for (var s1 = 0; s1 < turns.length; s1++) {
      if (turns[s1].speaker === target) { only.push(turns[s1]); break; }
    }
    var soloText = only.length ? only[0].text : (replyMap[target] || (replies.length ? replies[0].text : ''));
    turns = soloText ? [{ speaker: target, text: soloText.slice(0, TURN_TEXT_MAX) }] : [];
    replies = soloText ? [{ who: target, text: soloText.slice(0, 400) }] : [];
  } else {
    turns = arrangeGroupTurns_(turns);   /* 전체 대화: 핑크 1호 총괄이 반드시 1순위 발언자 */
    if (!replies.length) replies = repliesFromTurns_(turns);   /* turns만 온 응답은 replies로 변환 */
  }
  if (!turns.length && !replies.length) return { ok: false, error: 'Gemini 응답에 세 사람 대화가 없어요.' };
  return {
    ok: true,
    model: model,
    ts: new Date().toISOString(),
    turns: turns,
    replies: replies,
    shouldCreateTask: !!parsed.shouldCreateTask,
    suggestedTask: String(parsed.suggestedTask || '').replace(/\s+/g, ' ').trim().slice(0, 300)
  };
}

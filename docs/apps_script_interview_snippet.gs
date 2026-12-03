/**
 * 사후 질문(type: "interview") 저장용 코드 조각
 *
 * 이 저장소에는 apps_script.gs 원본이 없어서, 원본은 그대로 두고 아래 세 단계만 하면 되게 만들었습니다.
 *
 * 1) 이 파일 전체를 스크립트 프로젝트에 새 .gs 파일로 추가합니다.
 *    (구글 시트 → 확장 프로그램 → Apps Script → 왼쪽 '파일 +' → 스크립트)
 *
 * 2) 기존 doPost(e) 안에서, 요청 본문을 JSON 으로 파싱한 직후에 한 줄을 넣습니다.
 *    ※ 기존 doPost 가 LockService 로 잠금을 잡는다면, 반드시 "잠금을 잡기 전"에 넣으세요.
 *      이 코드는 잠금을 쓰지 않으므로 기존 잠금과 얽히지 않습니다.
 *
 *      var data = JSON.parse(e.postData.contents);          // ← 기존 코드의 변수 이름에 맞추세요
 *      if (data.type === "interview") return handleInterview_(data);
 *      // ... 여기부터 기존 코드 (lock.waitLock(...) 등)
 *
 * 3) 스크립트 편집기 위쪽 함수 선택 칸에서 setupInterviewSheet 를 골라 ▶ 실행을 한 번 누릅니다.
 *    'interview' 시트를 만들고 머리글을 넣고 모든 칸을 일반 텍스트 서식으로 지정합니다.
 *    (처음 실행하면 권한 승인 창이 뜹니다. 실행하지 않아도 첫 요청 때 시트는 만들어지지만 텍스트 서식은 빠집니다.)
 *
 * 그다음 "배포 → 배포 관리 → 기존 배포의 연필(편집) → 버전: 새 버전 → 배포"로 다시 배포해야 /exec 주소에 반영됩니다.
 * ("새 배포"를 만들면 /exec 주소가 바뀌어 설문이 끊깁니다. 기존 배포를 새 버전으로 올리세요.)
 *
 * 저장 방식
 *  - 'interview' 시트에 step 별로 한 행씩 추가합니다. main 시트와 분리됩니다.
 *    참여자 한 명당 s1 ~ s5 다섯 행, 감사 화면에서 덧붙인 말을 보내면 debrief 한 행이 더 생깁니다.
 *  - submission_id 로 main 시트의 응답과 연결합니다.
 *  - test 가 TRUE 인 행도 같은 시트에 들어갑니다. 분석할 때 test 열로 거르세요.
 *  - raw_json 열에 받은 내용 전체를 남깁니다(s1 의 영상 순서·조건, s5 의 events 포함).
 *  - 잠금 없이 appendRow 만 씁니다. appendRow 는 동시에 들어와도 행이 겹치지 않습니다.
 *
 * 열과 단계
 *   s1      : s1_choice (first / second / same), s1_why
 *   s2      : clip_index, s2_plain_text                       (되묻기만 한 영상)
 *   s3      : clip_index, s3_choice (told / not_told / dont_remember), s3_reason_text
 *   s4      : clip_index, s4_help, s4_hinder, s4_where (long, count_only, english, other 를 쉼표로), s4_where_other
 *   s5      : clip_index, s5_more_text
 *   debrief : debrief_text
 *   공통    : first_input_ms (화면 진입 → 첫 입력), ms (화면 진입 → 다음 클릭), still_error (사진 못 불러옴)
 *
 * 기존 스크립트가 SpreadsheetApp.openById(...) 로 시트를 연다면 INTERVIEW_SS_ 를 그 방식에 맞추세요.
 */

var INTERVIEW_SHEET_NAME = "interview";
var INTERVIEW_CELL_MAX = 45000;   // 시트 한 칸 상한 50,000자보다 작게

var INTERVIEW_HEADER = [
  "received_at", "step", "submission_id", "anon_id", "pid", "test", "clip_index",
  "s1_choice", "s1_why",
  "s2_plain_text",
  "s3_choice", "s3_reason_text",
  "s4_help", "s4_hinder", "s4_where", "s4_where_other",
  "s5_more_text",
  "debrief_text",
  "first_input_ms", "ms", "still_error",
  "raw_json"
];

function INTERVIEW_SS_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

// 편집기에서 한 번 실행: 시트 생성 + 머리글 + 일반 텍스트 서식
function setupInterviewSheet() {
  var sh = interviewSheet_();
  sh.getRange(1, 1, sh.getMaxRows(), INTERVIEW_HEADER.length).setNumberFormat("@");
}

function interviewSheet_() {
  var ss = INTERVIEW_SS_();
  var sh = ss.getSheetByName(INTERVIEW_SHEET_NAME) || ss.insertSheet(INTERVIEW_SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(INTERVIEW_HEADER);
    sh.setFrozenRows(1);
  }
  return sh;
}

function handleInterview_(data) {
  try {
    var sh = interviewSheet_();
    var st = ["s1", "s2", "s3", "s4", "s5", "debrief"].indexOf(data.step) >= 0 ? data.step : "unknown";
    var on = function (s, v) { return st === s ? v : ""; };
    var where = Array.isArray(data.where) ? data.where.join(",") : "";

    var row = [
      new Date(), st, data.submission_id, data.anon_id, data.pid, data.test === true,
      data.clip_index == null ? "" : data.clip_index,
      on("s1", data.choice), on("s1", data.why),
      on("s2", data.plain_text),
      on("s3", data.choice), on("s3", data.reason_text),
      on("s4", data.help), on("s4", data.hinder), on("s4", where), on("s4", data.where_other),
      on("s5", data.more_text),
      on("debrief", data.text),
      data.first_input_ms == null ? "" : data.first_input_ms,
      data.ms == null ? "" : data.ms,
      data.still_error === true ? true : (data.still_error === false ? false : ""),
      JSON.stringify(data)
    ].map(interviewCell_);

    sh.appendRow(row);
    return interviewJson_({ ok: true });
  } catch (err) {
    return interviewJson_({ ok: false, error: String(err) });
  }
}

// 문자열은 앞에 ' 를 붙여 시트가 수식·날짜·숫자로 바꾸지 않고 글자 그대로 두게 한다(' 는 값에 남지 않음).
// 너무 긴 글은 잘라서 appendRow 가 실패하지 않게 한다(원문 길이는 클라이언트에서 2000자로 제한).
function interviewCell_(v) {
  if (v === null || v === undefined) return "";
  if (typeof v === "string") {
    if (v.length > INTERVIEW_CELL_MAX) v = v.slice(0, INTERVIEW_CELL_MAX) + "…[truncated]";
    return v === "" ? "" : "'" + v;
  }
  return v;
}

function interviewJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

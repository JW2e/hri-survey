/**
 * 사후 질문(type: "followup") 저장용 코드 조각
 *
 * 이 저장소에는 apps_script.gs 원본이 없어서, 원본은 그대로 두고 아래 세 단계만 하면 되게 만들었습니다.
 *
 * 1) 이 파일 전체를 스크립트 프로젝트에 새 .gs 파일로 추가합니다.
 *
 * 2) 기존 doPost(e) 안에서, 요청 본문을 JSON 으로 파싱한 직후에 한 줄을 넣습니다.
 *    ※ 기존 doPost 가 LockService 로 잠금을 잡는다면, 반드시 "잠금을 잡기 전"에 넣으세요.
 *      이 코드는 잠금을 쓰지 않으므로 기존 잠금과 얽히지 않습니다.
 *
 *      var data = JSON.parse(e.postData.contents);          // ← 기존 코드의 변수 이름에 맞추세요
 *      if (data.type === "followup") return handleFollowup_(data);
 *      // ... 여기부터 기존 코드 (lock.waitLock(...) 등)
 *
 * 3) 스크립트 편집기에서 setupFollowupSheet 함수를 한 번 실행합니다(▶ 실행).
 *    'followup' 시트를 만들고 머리글을 넣고 모든 칸을 일반 텍스트 서식으로 지정합니다.
 *    (실행하지 않아도 첫 요청 때 시트를 만들지만, 그 경우 텍스트 서식 지정은 빠집니다.)
 *
 * 그다음 "배포 → 배포 관리 → 편집(연필) → 버전: 새 버전 → 배포"로 다시 배포해야 /exec 주소에 반영됩니다.
 * (새 배포를 만들면 /exec 주소가 바뀌므로, 기존 배포를 새 버전으로 올리세요.)
 *
 * 저장 방식
 *  - 'followup' 시트에 part 별로 한 행씩 추가합니다. main 시트와 분리됩니다.
 *      part = "compare" : 두 영상 비교(screenCompareA·B) — 참여자당 1행
 *      part = "clip"    : 마지막 장면을 보고 쓴 서술(screenFollowup) — 참여자당 1행
 *  - submission_id 로 main 시트의 응답과 연결합니다.
 *  - test 가 TRUE 인 행도 같은 시트에 들어갑니다. 분석할 때 test 열로 거르세요.
 *  - raw_json 열에 받은 내용 전체(사후 질문 중의 events 포함)를 남깁니다.
 *  - 잠금 없이 appendRow 만 씁니다. appendRow 는 동시에 들어와도 행이 겹치지 않습니다.
 *
 * 기존 스크립트가 SpreadsheetApp.openById(...) 로 시트를 연다면 FOLLOWUP_SS_ 를 그 방식에 맞추세요.
 */

var FOLLOWUP_SHEET_NAME = "followup";
var FOLLOWUP_CELL_MAX = 45000;   // 시트 한 칸 상한 50,000자보다 작게

var FOLLOWUP_HEADER = [
  "received_at", "part", "submission_id", "anon_id", "pid", "test",
  // part = compare
  "easier_choice", "easier_why", "wording_choice",
  "order_1", "order_2",            // "index:scenario:condition" (먼저 본 영상, 나중에 본 영상)
  "a_why_first_key_ms", "a_ms", "b_ms",
  // part = clip
  "clip_index", "clip_scenario", "help_hinder_text", "first_key_ms", "clip_ms", "still_error",
  "raw_json"
];

function FOLLOWUP_SS_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

// 편집기에서 한 번 실행: 시트 생성 + 머리글 + 일반 텍스트 서식
function setupFollowupSheet() {
  var sh = followupSheet_();
  sh.getRange(1, 1, sh.getMaxRows(), FOLLOWUP_HEADER.length).setNumberFormat("@");
}

function followupSheet_() {
  var ss = FOLLOWUP_SS_();
  var sh = ss.getSheetByName(FOLLOWUP_SHEET_NAME) || ss.insertSheet(FOLLOWUP_SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(FOLLOWUP_HEADER);
    sh.setFrozenRows(1);
  }
  return sh;
}

function handleFollowup_(data) {
  try {
    var sh = followupSheet_();
    var part = data.part === "compare" || data.part === "clip" ? data.part : "unknown";
    var isC = part === "compare", isK = part === "clip";
    var ms = data.ms && typeof data.ms === "object" ? data.ms : {};
    var order = Array.isArray(data.order) ? data.order : [];
    var orderCell = function (o) { return o ? [o.index, o.scenario, o.condition].join(":") : ""; };

    var row = [
      new Date(), part, data.submission_id, data.anon_id, data.pid, data.test === true,
      // compare
      isC ? data.easier_choice : "",
      isC ? data.easier_why : "",
      isC ? data.wording_choice : "",
      isC ? orderCell(order[0]) : "",
      isC ? orderCell(order[1]) : "",
      isC ? ms.a_why_first_key_ms : "",
      isC ? ms.a_ms : "",
      isC ? ms.b_ms : "",
      // clip  (clip 의 ms 는 숫자 하나)
      isK ? data.index : "",
      isK ? data.scenario : "",
      isK ? data.help_hinder_text : "",
      isK ? data.first_key_ms : "",
      isK ? data.ms : "",
      isK ? data.still_error === true : "",
      JSON.stringify(data)
    ].map(followupCell_);

    sh.appendRow(row);
    return followupJson_({ ok: true });
  } catch (err) {
    return followupJson_({ ok: false, error: String(err) });
  }
}

// 문자열은 앞에 ' 를 붙여 시트가 수식·날짜·숫자로 바꾸지 않고 글자 그대로 두게 한다(' 는 값에 남지 않음).
// 너무 긴 글은 잘라서 appendRow 가 실패하지 않게 한다(원문 길이는 클라이언트에서 2000자로 제한).
function followupCell_(v) {
  if (v === null || v === undefined) return "";
  if (typeof v === "string") {
    if (v.length > FOLLOWUP_CELL_MAX) v = v.slice(0, FOLLOWUP_CELL_MAX) + "…[truncated]";
    return v === "" ? "" : "'" + v;
  }
  return v;
}

function followupJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

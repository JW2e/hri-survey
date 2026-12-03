/**
 * 사후 질문(type: "followup") 저장용 코드 조각
 *
 * 이 저장소에는 apps_script.gs 원본이 없어서, 원본은 그대로 두고 아래 두 가지만 붙이면 되게 만들었습니다.
 *
 * 1) 기존 doPost(e) 안, 요청 본문을 JSON 으로 파싱한 직후(main/contact 분기보다 앞)에 한 줄 추가:
 *
 *      var data = JSON.parse(e.postData.contents);          // ← 기존 코드의 변수 이름에 맞추세요
 *      if (data.type === "followup") return handleFollowup_(data);
 *
 * 2) 이 파일의 나머지 내용을 스크립트 프로젝트에 그대로 붙여 넣습니다(새 .gs 파일로 추가해도 됩니다).
 *
 * 붙인 뒤에는 "배포 → 배포 관리 → 새 버전"으로 다시 배포해야 /exec 주소에 반영됩니다.
 *
 * 저장 방식
 *  - 'followup' 시트(없으면 자동 생성)에 part 별로 한 행씩 추가합니다. main 시트와 분리됩니다.
 *      part = "compare" : 두 영상 비교(screenCompareA·B) — 참여자당 1행
 *      part = "clip"    : 마지막 장면을 보고 쓴 서술(screenFollowup) — 참여자당 1행
 *  - submission_id 로 main 시트의 응답과 연결합니다.
 *  - test 가 true 인 행도 같은 시트에 들어갑니다. 분석할 때 test 열로 거르세요.
 *  - raw_json 열에 받은 내용 전체를 남겨 두므로, 나중에 필드가 늘어도 데이터는 잃지 않습니다.
 *
 * 기존 스크립트가 SpreadsheetApp.openById(...) 로 시트를 연다면 FOLLOWUP_SS_ 를 그 방식에 맞추세요.
 */

var FOLLOWUP_SHEET_NAME = "followup";

var FOLLOWUP_HEADER = [
  "received_at", "part", "submission_id", "anon_id", "pid", "test",
  // part = compare
  "easier_choice", "easier_why", "wording_choice",
  "order_1", "order_2",            // "index:scenario:condition" 형식 (먼저 본 영상, 나중에 본 영상)
  "a_why_first_key_ms", "a_ms", "b_ms",
  // part = clip
  "clip_index", "clip_scenario", "help_hinder_text", "first_key_ms", "clip_ms", "still_error",
  "raw_json"
];

function FOLLOWUP_SS_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function handleFollowup_(data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = FOLLOWUP_SS_();
    var sh = ss.getSheetByName(FOLLOWUP_SHEET_NAME) || ss.insertSheet(FOLLOWUP_SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(FOLLOWUP_HEADER);
      sh.setFrozenRows(1);
    }

    var part = data.part === "compare" || data.part === "clip" ? data.part : "unknown";
    var ms = data.ms && typeof data.ms === "object" ? data.ms : {};
    var order = Array.isArray(data.order) ? data.order : [];
    var orderCell = function (o) {
      return o ? [o.index, o.scenario, o.condition].join(":") : "";
    };

    var row = [
      new Date(), part, data.submission_id, data.anon_id, data.pid, data.test === true,
      // compare
      part === "compare" ? data.easier_choice : "",
      part === "compare" ? data.easier_why : "",
      part === "compare" ? data.wording_choice : "",
      part === "compare" ? orderCell(order[0]) : "",
      part === "compare" ? orderCell(order[1]) : "",
      part === "compare" ? ms.a_why_first_key_ms : "",
      part === "compare" ? ms.a_ms : "",
      part === "compare" ? ms.b_ms : "",
      // clip  (clip 의 ms 는 숫자 하나)
      part === "clip" ? data.index : "",
      part === "clip" ? data.scenario : "",
      part === "clip" ? data.help_hinder_text : "",
      part === "clip" ? data.first_key_ms : "",
      part === "clip" ? data.ms : "",
      part === "clip" ? data.still_error === true : "",
      JSON.stringify(data)
    ].map(followupSafeCell_);

    sh.appendRow(row);
    return followupJson_({ ok: true });
  } catch (err) {
    return followupJson_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// 참여자가 '=' '+' '-' '@' 로 시작하는 글을 쓰면 시트가 수식으로 해석하므로 앞에 ' 를 붙인다.
function followupSafeCell_(v) {
  if (v === null || v === undefined) return "";
  if (typeof v === "string" && /^[=+\-@]/.test(v)) return "'" + v;
  return v;
}

function followupJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

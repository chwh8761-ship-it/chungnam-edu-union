/**
 * 충청남도교육청통합공무원노동조합 홈페이지 › 가입신청서 접수 · 조합원 승인 확인
 *
 * 연결 구글 시트: 충남교육청통합노조_가입신청서_접수대장
 *   https://docs.google.com/spreadsheets/d/15nxMzo3cfzfCyGIm6KszPXhmtd4TB9aTkdw3U5wfGbg/edit
 * 시트 탭: 신청서접수 (1행 헤더, 2행부터 신청 내역)
 *
 * [배포 방법]
 * 1. 구글 시트 → 확장 프로그램 → Apps Script 에서 이 코드를 붙여넣고 저장(Ctrl+S)
 * 2. 오른쪽 위 [배포] → [새 배포] → 유형 선택: 웹 앱
 *    - 설명: 조합원 가입신청 접수
 *    - 다음 사용자로 실행: 나
 *    - 액세스 권한: 모든 사용자
 * 3. [배포] 후 나오는 웹 앱 URL(https://script.google.com/macros/s/.../exec)을 복사해
 *    홈페이지 index.html 의 APPS_SCRIPT_URL 에 입력
 *
 * - doPost: 신청서(JSON)를 신청서접수 시트에 새 행으로 추가, 상태 = "대기"
 * - doGet : action=check&name=...&phone=... 로 승인 조합원 여부 확인
 */

const SPREADSHEET_ID = "15nxMzo3cfzfCyGIm6KszPXhmtd4TB9aTkdw3U5wfGbg";
const SHEET_NAME = "신청서접수";

const HEADERS = [
  "접수일시", "상태", "가입구분", "직급", "월납입액", "성명", "소속",
  "연락처", "주민등록번호", "출금은행", "계좌번호", "신청일", "서명데이터"
];

const STATUS_PENDING = "대기";
const STATUS_APPROVED = "승인";
const TIMEZONE = "Asia/Seoul";

/** 신청서접수 시트를 가져오고, 비어 있으면 헤더를 채웁니다. */
function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * 조회(GET)
 *   ?action=check&name=성명&phone=연락처
 *   → { ok:true, approved:true, name, grade } 또는 { ok:true, approved:false }
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};

    if (params.action !== "check") {
      return jsonOut_({ ok: true, message: "충남교육청통합공무원노동조합 가입신청서 접수 API" });
    }

    const name = normalizeName_(params.name);
    const phoneDigits = onlyDigits_(params.phone);

    if (!name || !phoneDigits) {
      return jsonOut_({ ok: true, approved: false });
    }

    const sheet = getSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return jsonOut_({ ok: true, approved: false });
    }

    const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const rowStatus = String(row[1]).trim();
      const rowName = normalizeName_(row[5]);
      const rowPhone = onlyDigits_(row[7]);

      if (rowStatus === STATUS_APPROVED && rowName === name && rowPhone === phoneDigits) {
        return jsonOut_({
          ok: true,
          approved: true,
          name: String(row[5]).trim(),
          grade: String(row[3]).trim()
        });
      }
    }

    return jsonOut_({ ok: true, approved: false });
  } catch (err) {
    return jsonOut_({
      ok: false,
      approved: false,
      error: String(err && err.message ? err.message : err)
    });
  }
}

/**
 * 신청 접수(POST)
 * index.html 에서 text/plain 본문에 JSON 문자열로 전송합니다.
 * (JSON: member_type, grade, monthly_fee, name, org, phone, rrn, bank, account_no, apply_date, signature_data)
 */
function doPost(e) {
  try {
    const data = parseBody_(e);
    const name = String(data.name || "").trim();
    const phone = String(data.phone || "").trim();

    if (!name) {
      return jsonOut_({ ok: false, error: "성명이 비어 있습니다." });
    }

    const sheet = getSheet_();

    const row = [
      Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss"), // 접수일시
      STATUS_PENDING,                                                    // 상태
      String(data.member_type || "").trim(),                             // 가입구분
      String(data.grade || "").trim(),                                   // 직급
      String(data.monthly_fee || "").trim(),                             // 월납입액
      name,                                                              // 성명
      String(data.org || "").trim(),                                     // 소속
      phone,                                                             // 연락처
      String(data.rrn || "").trim(),                                     // 주민등록번호
      String(data.bank || "").trim(),                                    // 출금은행
      String(data.account_no || "").trim(),                              // 계좌번호
      String(data.apply_date || "").trim(),                              // 신청일
      String(data.signature_data || "")                                  // 서명데이터
    ];

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      sheet.appendRow(row);
    } finally {
      lock.releaseLock();
    }

    return jsonOut_({ ok: true });
  } catch (err) {
    return jsonOut_({
      ok: false,
      error: String(err && err.message ? err.message : err)
    });
  }
}

/** JSON(우선) 또는 form-urlencoded 본문을 객체로 변환합니다. */
function parseBody_(e) {
  const raw = (e && e.postData && e.postData.contents) || "";
  if (!raw) return {};

  // 1) JSON 본문 (index.html 에서 text/plain 으로 전송)
  try {
    const parsed = JSON.parse(raw);
    if (parsed && typeof parsed === "object") return parsed;
  } catch (ignore) {}

  // 2) 일반 form-urlencoded 본문
  try {
    const params = (e && e.parameter) || {};
    if (Object.keys(params).length > 0) return params;
  } catch (ignore) {}

  return {};
}

function onlyDigits_(value) {
  return String(value == null ? "" : value).replace(/\D/g, "");
}

function normalizeName_(value) {
  return String(value == null ? "" : value).replace(/\s+/g, "");
}

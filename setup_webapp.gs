// =====================================================
// 출결 자동화 — 초기 세팅 Web App  (setup_webapp.gs)
// =====================================================
// 역할: 새 Google Sheets에 출결 관리용 시트 프레임을 생성
//       데이터 없이 구조(헤더·설정값)만 초기화
//
// 배포 방법:
//   1. 새 Apps Script 프로젝트 생성
//   2. 이 파일 붙여넣기
//   3. 배포 → 웹 앱 → "누구나" 실행 가능으로 배포
//   4. 배포 URL을 확장 프로그램 config.js 의 SETUP_URL에 입력
//
// 사용 방법:
//   확장 프로그램의 "기초 세팅" 버튼 클릭
//   → 사용자가 자신의 Google Sheets ID 입력
//   → 이 Web App이 해당 시트에 프레임 생성
//
// ★ 중요: 이 Web App을 배포하는 Google 계정이
//    대상 Spreadsheet에 편집 권한을 가져야 합니다.
//    (자신의 시트에 세팅할 때는 자신의 계정으로 배포)
// =====================================================

const SETUP_SHEETS = {
  DASHBOARD  : "대시보드",
  PRE_NOTICE : "사전연락",
  LOG        : "출결로그",
  MEMBER_MGR : "수강생관리",
  SETTINGS   : "설정"
};

const SETUP_LOG_HEADERS = [
  "날짜","이름","전화번호",
  "입실시간","퇴실시간",
  "판정이력","최종판정",
  "지각·조퇴·외출","결석",
  "공가","전날퇴실누락",
  "사전연락","업데이트시간"
];

const SETUP_PRE_NOTICE_HEADERS = [
  "날짜","이름","예정상태","사유","연락받은시간","처리유형","2차연락제외","비고"
];

// ─────────────────────────────────────────────────────
// doPost
// ─────────────────────────────────────────────────────

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);

    if (!body.spreadsheetId) {
      return ng("spreadsheetId가 필요합니다.");
    }

    const ss = SpreadsheetApp.openById(body.spreadsheetId);
    const result = setupSheets(ss);

    return ok({
      message: "초기 세팅 완료",
      spreadsheetId: body.spreadsheetId,
      sheets: result
    });

  } catch (err) {
    return ng(err.message + "\n" + err.stack);
  }
}

function doGet() {
  return ok({ status: "Setup Web App is running. Use POST to initialize sheets." });
}

// ─────────────────────────────────────────────────────
// 시트 초기화
// ─────────────────────────────────────────────────────

function setupSheets(ss) {
  // 구버전 시트 정리
  ["오늘출결", "단위기간관리"].forEach(name => {
    const s = ss.getSheetByName(name);
    if (s) ss.deleteSheet(s);
  });

  // 필요한 시트 생성
  Object.values(SETUP_SHEETS).forEach(name => {
    if (!ss.getSheetByName(name)) ss.insertSheet(name);
  });

  setupLogSheet(ss);
  setupPreNoticeSheet(ss);
  setupSettingsSheet(ss);
  setupDashboardSheet(ss);
  setupMemberMgrSheet(ss);

  return Object.values(SETUP_SHEETS);
}

// ─────────────────────────────────────────────────────
// 출결로그 시트 초기화
// ─────────────────────────────────────────────────────

function setupLogSheet(ss) {
  const sheet = ss.getSheetByName(SETUP_SHEETS.LOG);
  sheet.clearContents();
  sheet.clearFormats();
  sheet.appendRow(SETUP_LOG_HEADERS);
  applySetupHeaderStyle(sheet, 1, SETUP_LOG_HEADERS.length);
  sheet.getRange(1, 8, sheet.getMaxRows(), 2).setNumberFormat("0");
  sheet.setFrozenRows(1);
}

// ─────────────────────────────────────────────────────
// 사전연락 시트 초기화
// ─────────────────────────────────────────────────────

function setupPreNoticeSheet(ss) {
  const sheet = ss.getSheetByName(SETUP_SHEETS.PRE_NOTICE);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(SETUP_PRE_NOTICE_HEADERS);
    applySetupHeaderStyle(sheet, 1, SETUP_PRE_NOTICE_HEADERS.length);
    sheet.setFrozenRows(1);
    // 안내 행 추가
    sheet.appendRow([
      "", "", "공가/전날퇴실누락/일반",
      "사유 입력", "", "공가 또는 전날퇴실누락 또는 일반",
      "Y (2차 연락 제외)", "비고"
    ]);
    sheet.getRange(2, 1, 1, SETUP_PRE_NOTICE_HEADERS.length)
      .setFontColor("#9e9e9e").setFontStyle("italic")
      .setBackground("#f5f5f5");
  }
}

// ─────────────────────────────────────────────────────
// 설정 시트 초기화
// ─────────────────────────────────────────────────────

function setupSettingsSheet(ss) {
  const sheet = ss.getSheetByName(SETUP_SHEETS.SETTINGS);
  if (sheet.getLastRow() > 0) return; // 이미 설정된 경우 덮어쓰지 않음

  const rows = [
    ["항목",                          "값",                                              "설명"],
    ["--- 과정 기본 설정 ---",         "",                                                "트랙별로 이 값을 수정하세요"],
    ["트랙명",                         "AI 디자이너 4기",                                 "과정/트랙 이름"],
    ["과정시작일",                      "2026-03-09",                                      "전체 훈련 시작일 (yyyy-MM-dd)"],
    ["과정종료일",                      "2026-07-30",                                      "전체 훈련 종료일 (yyyy-MM-dd)"],
    ["총원",                           "0",                                               "전체 등록 수강생 수 (중도하차 포함 원래 인원)"],
    ["--- 출결 기준 ---",              "",                                                ""],
    ["입실마감시간",                    "09:10:00",                                        "이 시간 이후 입실 시 지각"],
    ["정상퇴실시작",                    "20:50:00",                                        "이 시간 이전 퇴실 시 조퇴"],
    ["--- 프로젝트 기간 ---",          "",                                                ""],
    ["프로젝트시작일",                  "",                                                "팀프로젝트 시작일 (yyyy-MM-dd)"],
    ["프로젝트종료일",                  "",                                                "팀프로젝트 종료일 (yyyy-MM-dd)"],
    ["지각경고기준",                    "3",                                               "프로젝트 기간 내 지각·조퇴·외출 N회 이상 경고"],
    ["--- 훈련장려금 기준 ---",        "",                                                ""],
    ["훈련장려금_결석기준",             "1",                                               "결석 N일 이상 시 훈련장려금 불가 (보조 기준)"],
    ["훈련장려금_지각조퇴외출기준",     "3",                                               "지각+조퇴+외출 합산 N회 = 결석 1회"],
    ["출석률기준",                      "80",                                              "★ 단위기간 출석률 이 % 미만 시 훈련장려금 불가"],
    ["--- 공휴일/휴일 ---",            "",                                                "★ 쉼표로 구분하여 한 셀에 입력"],
    ["제외 할 공휴일 일정",             "",                                                "학습하지 않는 공휴일 일정 기재 (yyyy-MM-dd, 쉼표 구분)"],
    ["--- 중도하차 명단 ---",          "",                                                "★ B열에 쉼표로 구분하여 입력"],
    ["중도하차 명단",                   "",                                                "예) 홍길동,김철수,이영희"],
    ["중도하차 인원수",                 "0",                                               "수집 시 자동 업데이트 (수동 입력 불필요)"],
  ];

  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
  applySetupHeaderStyle(sheet, 1, 3);

  // 구분선 행 강조
  [2, 7, 10, 14, 18, 20].forEach(r => {
    sheet.getRange(r, 1, 1, 3)
      .setBackground("#d9d2e9").setFontWeight("bold").setFontColor("#4a148c");
  });

  // 공휴일 입력 셀 강조
  sheet.getRange(19, 1).setFontColor("#1565c0").setFontWeight("bold");
  sheet.getRange(19, 2).setBackground("#e8f5e9").setNumberFormat("@")
    .setNote("쉼표(,)로 날짜 구분. 예) 2026-05-05, 2026-05-25");
  sheet.getRange(19, 3).setFontColor("#555555").setFontStyle("italic");

  // 중도하차 명단 셀 강조
  sheet.getRange(21, 2).setBackground("#fff9c4").setFontColor("#e65100").setFontWeight("bold")
    .setNote("쉼표(,)로 이름 구분. 예) 홍길동,김철수,이영희");
  sheet.getRange(22, 2).setBackground("#f5f5f5").setFontColor("#9e9e9e")
    .setNote("수집 버튼 클릭 시 자동 업데이트됩니다.");

  sheet.setFrozenRows(1);
}

// ─────────────────────────────────────────────────────
// 대시보드 시트 초기화 (빈 프레임)
// ─────────────────────────────────────────────────────

function setupDashboardSheet(ss) {
  const sheet = ss.getSheetByName(SETUP_SHEETS.DASHBOARD);
  sheet.clearContents();
  sheet.clearFormats();

  sheet.getRange(1, 1).setValue("📊 출결 현황 대시보드")
    .setFontSize(16).setFontWeight("bold").setFontColor("#1a237e");
  sheet.getRange(2, 1).setValue("수집 버튼을 눌러 데이터를 업데이트하세요.")
    .setFontColor("#757575").setFontStyle("italic");
  sheet.getRange(3, 1).setValue("마지막 업데이트: -")
    .setFontColor("#9e9e9e");
  sheet.getRange(1, 1, 3, 8).setBackground("#e8eaf6");
}

// ─────────────────────────────────────────────────────
// 수강생관리 시트 초기화 (빈 프레임)
// ─────────────────────────────────────────────────────

function setupMemberMgrSheet(ss) {
  const sheet = ss.getSheetByName(SETUP_SHEETS.MEMBER_MGR);
  sheet.clearContents();
  sheet.clearFormats();

  sheet.getRange(1, 1).setValue("👥 수강생별 단위기간 출결 관리")
    .setFontSize(14).setFontWeight("bold").setFontColor("#ffffff")
    .setBackground("#4a86e8");
  sheet.getRange(2, 1).setValue("수집 버튼을 눌러 데이터를 업데이트하세요.")
    .setFontColor("#3949ab").setFontStyle("italic").setFontSize(10)
    .setBackground("#e8eaf6");
}

// ─────────────────────────────────────────────────────
// 공통 유틸
// ─────────────────────────────────────────────────────

function applySetupHeaderStyle(sheet, row, colCount) {
  sheet.getRange(row, 1, 1, colCount)
    .setFontWeight("bold")
    .setBackground("#4a86e8")
    .setFontColor("#ffffff")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
}

function ok(obj) {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, ...obj }))
    .setMimeType(ContentService.MimeType.JSON);
}

function ng(msg) {
  return ContentService.createTextOutput(JSON.stringify({ ok: false, error: msg }))
    .setMimeType(ContentService.MimeType.JSON);
}

// =====================================================
// 출결 싱크 헬퍼 — 설정 파일 (config.js)
// =====================================================
// ★ 사용 전 반드시 아래 값을 설정하세요.
//
// [설정 방법]
//  1. SETUP_URL: 초기 세팅용 GAS Web App URL 입력
//     (setup_webapp.gs 를 배포한 URL)
//  2. SYNC_URL: 데이터 수집용 GAS Web App URL 입력
//     (attendance_webapp.gs 를 배포한 URL)
//  3. SPREADSHEET_ID: 본인의 Google Sheets ID 입력
//     (시트 URL에서 /d/ 뒤의 긴 문자열)
//     예) https://docs.google.com/spreadsheets/d/[여기가 ID]/edit
//
// [여러 명이 사용하는 경우]
//  - 각자 GAS를 본인 계정으로 배포하고
//  - 각자의 URL과 시트 ID를 입력하면 됩니다.
// =====================================================

const CONFIG = {
  // ─── Web App URL ────────────────────────────────
  // 초기 세팅용 Web App URL (setup_webapp.gs 배포 URL)
  SETUP_URL: "",

  // 데이터 수집·전송용 Web App URL (attendance_webapp.gs 배포 URL)
  SYNC_URL: "",

  // ─── Google Sheets ID ───────────────────────────
  // 본인의 Google Sheets ID
  // 시트 URL: https://docs.google.com/spreadsheets/d/[SPREADSHEET_ID]/edit
  SPREADSHEET_ID: "",

  // ─── 수집 설정 ───────────────────────────────────
  // 인원 자동 감지 (true 권장)
  AUTO_DETECT_COUNT: true,

  // AUTO_DETECT_COUNT가 false일 때 사용할 고정 인원수
  FIXED_COUNT: 130,

  // 스크롤 설정
  SCROLL_STEP_PX: 600,
  SCROLL_DELAY_MS: 600,
  MAX_SCROLL_ROUNDS: 150,

  // 이 라운드 수 동안 새 데이터가 없으면 종료
  STABLE_ROUND_LIMIT: 8,

  // 콘솔 디버그 로그 출력 여부
  DEBUG: false
};
// =====================================================
// 출결 싱크 헬퍼 — 설정 파일 (config.js)
// =====================================================
// ★ v15.2 통합 Web App 호환 버전
//
// [v15.2 변경]
//  - setup_webapp.gs 와 attendance_webapp.gs 를 하나로 통합
//  - Web App URL은 하나만 사용합니다.
//  - 초기 세팅과 데이터 전송은 POST body의 action 값으로 구분합니다.
//
// [action 분기]
//  - action: "setup" → 초기 세팅
//  - action: "sync"  → 출결 데이터 수집 후 시트 기록
//
// [설정 방법]
//  1. Apps Script에 attendance_webapp.gs v15.2 통합 코드를 배포
//  2. 배포 URL을 WEB_APP_URL에 입력
//  3. Google Sheets ID 또는 전체 URL을 SPREADSHEET_ID에 입력
//
// [여러 명이 사용하는 경우]
//  - 각자 본인 Google 계정으로 GAS를 배포하고
//  - 각자의 Web App URL과 시트 ID를 입력하면 됩니다.
// =====================================================

const CONFIG = {
  // ─── 통합 Web App URL ─────────────────────────────
  // attendance_webapp.gs v15.2 통합 버전 배포 URL
  WEB_APP_URL: "",

  // ─── Google Sheets ID 또는 URL ───────────────────
  // ID만 입력해도 되고, 전체 URL을 입력해도 됩니다.
  // 예)
  // 1) 1thuFHnEIO27mCP03oQ08nhlxtdjXt6HvlhUgN_vf2oM
  // 2) https://docs.google.com/spreadsheets/d/1thuFHnEIO27mCP03oQ08nhlxtdjXt6HvlhUgN_vf2oM/edit
  SPREADSHEET_ID: "",

  // ─── 수집 설정 ───────────────────────────────────
  // 인원 자동 감지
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

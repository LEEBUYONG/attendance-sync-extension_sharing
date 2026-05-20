// =====================================================
// 출결 자동화 — 통합 Web App  (attendance_webapp.gs)
// =====================================================
// [v15.2 통합]
//  - setup_webapp.gs + attendance_webapp.gs 를 하나로 통합
//  - doPost 하나로 action 값 분기
//    action = "setup" → 초기 세팅 (시트 프레임 생성)
//    action = "sync"  → 출결 데이터 수집·기록 (기본값)
//  - 확장 프로그램 SETUP_URL = SYNC_URL = 동일한 배포 URL 사용
// =====================================================

// const FALLBACK_SPREADSHEET_ID = "여기에_본인_시트_ID_입력";

const SHEETS = {
  DASHBOARD  : "대시보드",
  PRE_NOTICE : "사전연락",
  LOG        : "출결로그",
  MEMBER_MGR : "수강생관리",
  SETTINGS   : "설정"
};

const LOG_HEADERS = [
  "날짜","이름","전화번호",
  "입실시간","퇴실시간",
  "판정이력","최종판정",
  "지각·조퇴·외출","결석",
  "공가","전날퇴실누락",
  "사전연락","업데이트시간"
];

const PRE_NOTICE_HEADERS = [
  "날짜","이름","예정상태","사유","연락받은시간","처리유형","2차연락제외","비고"
];

// ─────────────────────────────────────────────────────
// doPost / doGet  ★ v15.2: action 분기 통합
// ─────────────────────────────────────────────────────

function doPost(e) {
  try {
    const body   = JSON.parse(e.postData.contents);
    const action = String(body.action || "sync").trim();

    if (action === "setup") {
      return doSetup(body);
    } else {
      return doSync(body);
    }
  } catch (err) {
    return ng(err.message + "\n" + err.stack);
  }
}

function doGet() {
  return ok({ status: "출결 자동화 Web App v15.2 is running. (setup + sync 통합)" });
}

// ─────────────────────────────────────────────────────
// doSetup — 초기 세팅 (구 setup_webapp.gs의 doPost)
// ─────────────────────────────────────────────────────

function doSetup(body) {
  if (!body.spreadsheetId) return ng("spreadsheetId가 필요합니다.");

  const rawId = body.spreadsheetId;
  const match = rawId.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  const ssId  = match ? match[1] : rawId;
  const ss    = SpreadsheetApp.openById(ssId);

  const result = setupSheets(ss);

  return ok({
    message      : "초기 세팅 완료",
    spreadsheetId: ssId,
    sheets       : result
  });
}

// ─────────────────────────────────────────────────────
// doSync — 출결 데이터 수집·기록 (구 attendance_webapp.gs의 doPost)
// ─────────────────────────────────────────────────────

function doSync(body) {
  const rawId = body.spreadsheetId
    || (typeof FALLBACK_SPREADSHEET_ID !== "undefined" ? FALLBACK_SPREADSHEET_ID : null);
  if (!rawId) return ng("spreadsheetId가 필요합니다. 확장 프로그램 설정에서 시트 ID를 입력해주세요.");

  const match = rawId.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  const ssId  = match ? match[1] : rawId;
  const ss    = SpreadsheetApp.openById(ssId);

  initSheets(ss);

  const settings     = getSettings(ss);
  const holidays     = getHolidays(ss);
  const periods      = calcPeriods(settings, holidays);
  const dropoutNames = getDropoutNames(ss);

  const { date, collectedAt, rows } = normalizeBody(body);
  const activeRows   = rows.filter(r => !dropoutNames.has(r.name));
  const preNoticeMap = buildPreNoticeMap(ss, date);

  const enriched = activeRows.map(row => {
    const noticeKey  = `${date}_${row.name}`;
    const notice     = preNoticeMap.get(noticeKey);
    const hasNotice  = !!notice;
    const noticeType = notice ? (notice.type || "일반") : "";

    const isGongga      = noticeType === "공가";
    const isPrevMissOut = noticeType === "전날퇴실누락";

    let finalAutoStatus = row.autoStatus;
    if (isGongga)      finalAutoStatus = "정상입실";
    if (isPrevMissOut && row.autoStatus === "결석") finalAutoStatus = "정상입실";

    return {
      ...row,
      autoStatus    : finalAutoStatus,
      date, collectedAt,
      isGongga      : isGongga,
      isPrevMissOut : isPrevMissOut,
      preNotice     : hasNotice ? "Y" : "N",
      contactNeeded : needsContact(finalAutoStatus, hasNotice)
    };
  });

  upsertLogSheet(ss, enriched, date, dropoutNames);
  updateDashboard(ss, enriched, date, collectedAt, settings, periods, dropoutNames, holidays);
  updateMemberManager(ss, periods, date, settings, dropoutNames);
  updateDropoutCount(ss, dropoutNames);

  const summary = makeSummary(enriched);

  return ok({
    saved      : enriched.length,
    totalCount : enriched.length,
    date       : displayDate(date),
    summary    : summary,
    debug: {
      receivedRows  : body.rows ? body.rows.length : 0,
      normalizedRows: rows.length,
      activeRows    : activeRows.length,
      enrichedRows  : enriched.length,
      spreadsheetId : ssId,
      logLastRow    : ss.getSheetByName(SHEETS.LOG).getLastRow()
    }
  });
}

// ─────────────────────────────────────────────────────
// setupSheets — 초기 세팅 시트 생성
// ─────────────────────────────────────────────────────

function setupSheets(ss) {
  ["오늘출결", "단위기간관리"].forEach(name => {
    const s = ss.getSheetByName(name);
    if (s) ss.deleteSheet(s);
  });

  Object.values(SHEETS).forEach(name => {
    if (!ss.getSheetByName(name)) ss.insertSheet(name);
  });

  setupLogSheet(ss);
  setupPreNoticeSheet(ss);
  setupSettingsSheet(ss);
  setupDashboardSheet(ss);
  setupMemberMgrSheet(ss);

  return Object.values(SHEETS);
}

function setupLogSheet(ss) {
  const sheet = ss.getSheetByName(SHEETS.LOG);
  sheet.clearContents();
  sheet.clearFormats();
  sheet.appendRow(LOG_HEADERS);
  applyHeaderStyle(sheet, 1, LOG_HEADERS.length);
  sheet.getRange(1, 8, sheet.getMaxRows(), 2).setNumberFormat("0");
  sheet.setFrozenRows(1);
}

function setupPreNoticeSheet(ss) {
  const sheet = ss.getSheetByName(SHEETS.PRE_NOTICE);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(PRE_NOTICE_HEADERS);
    applyHeaderStyle(sheet, 1, PRE_NOTICE_HEADERS.length);
    sheet.setFrozenRows(1);
    sheet.appendRow([
      "", "", "공가/전날퇴실누락/일반",
      "사유 입력", "", "공가 또는 전날퇴실누락 또는 일반",
      "Y (2차 연락 제외)", "비고"
    ]);
    sheet.getRange(2, 1, 1, PRE_NOTICE_HEADERS.length)
      .setFontColor("#9e9e9e").setFontStyle("italic")
      .setBackground("#f5f5f5");
  }
}

function setupSettingsSheet(ss) {
  const sheet = ss.getSheetByName(SHEETS.SETTINGS);
  if (sheet.getLastRow() > 0) return;

  const rows = [
    ["항목",                          "값",                 "설명"],
    ["--- 과정 기본 설정 ---",         "",                   "트랙별로 이 값을 수정하세요"],
    ["트랙명",                         "AI 디자이너 4기",    "과정/트랙 이름"],
    ["과정시작일",                      "2026-03-09",         "전체 훈련 시작일 (yyyy-MM-dd)"],
    ["과정종료일",                      "2026-07-30",         "전체 훈련 종료일 (yyyy-MM-dd)"],
    ["총원",                           "0",                  "전체 등록 수강생 수 (중도하차 포함 원래 인원)"],
    ["--- 출결 기준 ---",              "",                   ""],
    ["입실마감시간",                    "09:10:00",           "이 시간 이후 입실 시 지각"],
    ["정상퇴실시작",                    "20:50:00",           "이 시간 이전 퇴실 시 조퇴"],
    ["--- 프로젝트 기간 ---",          "",                   ""],
    ["프로젝트시작일",                  "",                   "팀프로젝트 시작일 (yyyy-MM-dd)"],
    ["프로젝트종료일",                  "",                   "팀프로젝트 종료일 (yyyy-MM-dd)"],
    ["지각경고기준",                    "3",                  "프로젝트 기간 내 지각·조퇴·외출 N회 이상 경고"],
    ["--- 훈련장려금 기준 ---",        "",                   ""],
    ["훈련장려금_결석기준",             "1",                  "결석 N일 이상 시 훈련장려금 불가 (보조 기준)"],
    ["훈련장려금_지각조퇴외출기준",     "3",                  "지각+조퇴+외출 합산 N회 = 결석 1회"],
    ["출석률기준",                      "80",                 "★ 단위기간 출석률 이 % 미만 시 훈련장려금 불가"],
    ["--- 공휴일/휴일 ---",            "",                   "★ 쉼표로 구분하여 한 셀에 입력"],
    ["제외 할 공휴일 일정",             "",                   "학습하지 않는 공휴일 일정 기재 (yyyy-MM-dd, 쉼표 구분)"],
    ["--- 중도하차 명단 ---",          "",                   "★ B열에 쉼표로 구분하여 입력"],
    ["중도하차 명단",                   "",                   "예) 홍길동,김철수,이영희"],
    ["중도하차 인원수",                 "0",                  "수집 시 자동 업데이트 (수동 입력 불필요)"],
  ];

  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
  applyHeaderStyle(sheet, 1, 3);

  [2, 7, 10, 14, 18, 20].forEach(r => {
    sheet.getRange(r, 1, 1, 3)
      .setBackground("#d9d2e9").setFontWeight("bold").setFontColor("#4a148c");
  });

  sheet.getRange(19, 1).setFontColor("#1565c0").setFontWeight("bold");
  sheet.getRange(19, 2).setBackground("#e8f5e9").setNumberFormat("@")
    .setNote("쉼표(,)로 날짜 구분. 예) 2026-05-05, 2026-05-25");
  sheet.getRange(19, 3).setFontColor("#555555").setFontStyle("italic");

  sheet.getRange(21, 2).setBackground("#fff9c4").setFontColor("#e65100").setFontWeight("bold")
    .setNote("쉼표(,)로 이름 구분. 예) 홍길동,김철수,이영희");
  sheet.getRange(22, 2).setBackground("#f5f5f5").setFontColor("#9e9e9e")
    .setNote("수집 버튼 클릭 시 자동 업데이트됩니다.");

  sheet.setFrozenRows(1);
}

function setupDashboardSheet(ss) {
  const sheet = ss.getSheetByName(SHEETS.DASHBOARD);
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

function setupMemberMgrSheet(ss) {
  const sheet = ss.getSheetByName(SHEETS.MEMBER_MGR);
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
// 시트 초기화 (sync 시 호출)
// ─────────────────────────────────────────────────────

function initSheets(ss) {
  ["오늘출결", "단위기간관리"].forEach(name => {
    const s = ss.getSheetByName(name);
    if (s) ss.deleteSheet(s);
  });
  Object.values(SHEETS).forEach(name => {
    if (!ss.getSheetByName(name)) ss.insertSheet(name);
  });
  ensureLogHeader(ss);
  ensureHeader(ss, SHEETS.PRE_NOTICE, PRE_NOTICE_HEADERS);
  initSettings(ss);
}

function ensureHeader(ss, sheetName, header) {
  const sheet = ss.getSheetByName(sheetName);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(header);
    applyHeaderStyle(sheet, 1, header.length);
  }
}

function ensureLogHeader(ss) {
  const sheet = ss.getSheetByName(SHEETS.LOG);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(LOG_HEADERS);
  } else {
    sheet.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]);
  }
  applyHeaderStyle(sheet, 1, LOG_HEADERS.length);
  sheet.getRange(1, 8, sheet.getMaxRows(), 2).setNumberFormat("0");
}

function applyHeaderStyle(sheet, row, colCount) {
  sheet.getRange(row, 1, 1, colCount)
    .setFontWeight("bold")
    .setBackground("#4a86e8")
    .setFontColor("#ffffff")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
}

// ─────────────────────────────────────────────────────
// 설정 시트 초기화 (sync 시 호출 — 이미 있으면 skip)
// ─────────────────────────────────────────────────────

function initSettings(ss) {
  const sheet = ss.getSheetByName(SHEETS.SETTINGS);
  if (sheet.getLastRow() > 0) return;

  const rows = [
    ["항목",                    "값",              "설명"],
    ["--- 과정 기본 설정 ---",  "",                "트랙별로 이 값을 수정하세요"],
    ["트랙명",                  "AI 디자이너 4기", "과정/트랙 이름"],
    ["과정시작일",              "2026-03-09",      "전체 훈련 시작일 (yyyy-MM-dd)"],
    ["과정종료일",              "2026-07-30",      "전체 훈련 종료일 (yyyy-MM-dd)"],
    ["총원",                    "137",             "전체 등록 수강생 수"],
    ["--- 출결 기준 ---",       "",                ""],
    ["입실마감시간",            "09:10:00",        "이 시간 이후 입실 시 지각"],
    ["정상퇴실시작",            "20:50:00",        "이 시간 이전 퇴실 시 조퇴"],
    ["--- 프로젝트 기간 ---",   "",                ""],
    ["프로젝트시작일",          "2026-05-21",      "팀프로젝트 시작일"],
    ["프로젝트종료일",          "2026-06-02",      "팀프로젝트 종료일"],
    ["지각경고기준",            "3",               "프로젝트 기간 내 지각·조퇴·외출 N회 이상 경고"],
    ["--- 훈련장려금 기준 ---", "",                ""],
    ["훈련장려금_결석기준",     "1",               "결석 N일 이상 시 훈련장려금 불가 (보조 기준)"],
    ["훈련장려금_지각조퇴외출기준","3",            "지각+조퇴+외출 합산 N회 = 결석 1회"],
    ["출석률기준",              "80",              "★ 단위기간 출석률 이 % 미만 시 훈련장려금 불가"],
    ["--- 공휴일/휴일 ---",     "",                "★ 쉼표로 구분하여 한 셀에 입력"],
    ["제외 할 공휴일 일정",     "2026-05-05, 2026-05-25, 2026-06-03, 2026-07-17", "학습하지 않는 공휴일 일정 기재 (yyyy-MM-dd)"],
    ["--- 중도하차 명단 ---",   "",                "★ B열에 쉼표로 구분하여 입력"],
    ["중도하차 명단",           "",                "예) 홍길동,김철수,이영희"],
    ["중도하차 인원수",         "0",               "수집 시 자동 업데이트"],
  ];

  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
  applyHeaderStyle(sheet, 1, 3);
  [2, 7, 10, 14, 18, 20].forEach(r => {
    sheet.getRange(r, 1, 1, 3).setBackground("#d9d2e9").setFontWeight("bold").setFontColor("#4a148c");
  });
  sheet.getRange(19, 1).setFontColor("#1565c0").setFontWeight("bold");
  sheet.getRange(19, 2).setBackground("#e8f5e9").setNumberFormat("@")
    .setNote("쉼표(,)로 날짜 구분. 예) 2026-05-05, 2026-05-25");
  sheet.getRange(19, 3).setFontColor("#555555").setFontStyle("italic");
  sheet.getRange(21, 2).setBackground("#fff9c4").setFontColor("#e65100").setFontWeight("bold")
    .setNote("쉼표(,)로 이름 구분. 예) 홍길동,김철수,이영희");
  sheet.getRange(22, 2).setBackground("#f5f5f5").setFontColor("#9e9e9e")
    .setNote("수집 버튼 클릭 시 자동 업데이트됩니다.");
}

// ─────────────────────────────────────────────────────
// 공휴일 / 설정 읽기
// ─────────────────────────────────────────────────────

function getHolidays(ss) {
  const sheet  = ss.getSheetByName(SHEETS.SETTINGS);
  const values = sheet.getRange(1, 1, sheet.getLastRow(), 3).getValues();
  const set  = new Set();
  const list = [];

  function addDate(rawVal, desc) {
    let v = rawVal;
    if (Object.prototype.toString.call(v) === "[object Date]") {
      v = Utilities.formatDate(v, "Asia/Seoul", "yyyy-MM-dd");
    } else { v = String(v || "").trim(); }
    v.split(",").forEach(part => {
      const d = part.trim();
      if (d && /^\d{4}-\d{2}-\d{2}$/.test(d) && !set.has(d)) {
        set.add(d);
        list.push({ date: d, desc: desc || d });
      }
    });
  }

  values.forEach(row => {
    const k = String(row[0] || "").trim();
    if (k === "제외 할 공휴일 일정") addDate(row[1], "공휴일");
    if (k === "공휴일")              addDate(row[1], String(row[2] || "").trim());
  });

  list.sort((a, b) => a.date.localeCompare(b.date));
  return { set, list };
}

function getSettings(ss) {
  const sheet  = ss.getSheetByName(SHEETS.SETTINGS);
  const values = sheet.getRange(1, 1, sheet.getLastRow(), 2).getValues();
  const map = {};
  values.forEach(row => {
    const k = String(row[0] || "").trim();
    let v = row[1];
    if (Object.prototype.toString.call(v) === "[object Date]") {
      v = Utilities.formatDate(v, "Asia/Seoul", "yyyy-MM-dd");
    } else { v = String(v || "").trim(); }
    if (k && !k.startsWith("---") && k !== "공휴일" && k !== "제외 할 공휴일 일정") map[k] = v;
  });
  return map;
}

function getDropoutNames(ss) {
  const sheet  = ss.getSheetByName(SHEETS.SETTINGS);
  const values = sheet.getRange(1, 1, sheet.getLastRow(), 2).getValues();
  const set = new Set();
  for (const row of values) {
    const k = String(row[0] || "").trim();
    const v = String(row[1] || "").trim();
    if (k === "중도하차 명단" && v) {
      v.split(",").map(n => n.trim()).filter(Boolean).forEach(n => set.add(n));
      break;
    }
  }
  return set;
}

function updateDropoutCount(ss, dropoutNames) {
  const sheet  = ss.getSheetByName(SHEETS.SETTINGS);
  const values = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0] || "").trim() === "중도하차 인원수") {
      sheet.getRange(i + 1, 2).setValue(dropoutNames.size);
      break;
    }
  }
}

// ─────────────────────────────────────────────────────
// 단위기간 계산
// ─────────────────────────────────────────────────────

function calcPeriods(settings, holidays) {
  const courseStart = settings["과정시작일"];
  const courseEnd   = settings["과정종료일"];
  if (!courseStart || !courseEnd) return [];
  const periods = [];
  let cur = parseDate(courseStart);
  const end = parseDate(courseEnd);
  let idx = 1;
  while (cur <= end) {
    const periodStart   = fmtDateObj(cur);
    const nextStart     = new Date(cur);
    nextStart.setMonth(nextStart.getMonth() + 1);
    const periodEndDate = new Date(nextStart);
    periodEndDate.setDate(periodEndDate.getDate() - 1);
    const periodEnd    = periodEndDate > end ? fmtDateObj(end) : fmtDateObj(periodEndDate);
    const classDays    = calcClassDays(periodStart, periodEnd, holidays.set);
    const holidayCount = countHolidaysInRange(periodStart, periodEnd, holidays.set);
    periods.push({ index: idx, start: periodStart, end: periodEnd, classDays, holidayCount });
    idx++;
    if (periodEndDate >= end) break;
    cur = nextStart;
  }
  return periods;
}

function calcClassDays(periodStart, periodEnd, holidaySet) {
  let count = 0;
  let d = parseDate(periodStart);
  const end = parseDate(periodEnd);
  while (d <= end) {
    const dow = d.getDay();
    const ds  = fmtDateObj(d);
    if (dow !== 0 && dow !== 6 && !holidaySet.has(ds)) count++;
    d.setDate(d.getDate() + 1);
  }
  return count;
}

function countHolidaysInRange(periodStart, periodEnd, holidaySet) {
  let count = 0;
  holidaySet.forEach(ds => { if (ds >= periodStart && ds <= periodEnd) count++; });
  return count;
}

function calcTotalClassDays(periods) {
  return periods.reduce((sum, p) => sum + p.classDays, 0);
}

function getCurrentPeriod(periods, date) {
  return periods.find(p => date >= p.start && date <= p.end) || null;
}

// ─────────────────────────────────────────────────────
// 날짜 / 시간 유틸
// ─────────────────────────────────────────────────────

function toInternalDate(val) {
  if (!val) return "";
  if (Object.prototype.toString.call(val) === "[object Date]") {
    return Utilities.formatDate(val, "Asia/Seoul", "yyyy-MM-dd");
  }
  const s = String(val).trim();
  if (/^\d{2}\/\d{2}\/\d{2}$/.test(s)) return `20${s.slice(0,2)}-${s.slice(3,5)}-${s.slice(6,8)}`;
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  return s.slice(0, 10);
}

function displayDate(internalDate) {
  if (!internalDate) return "";
  const s = String(internalDate).trim().slice(0, 10);
  const p = s.split("-");
  if (p.length === 3) return `${p[0].slice(2)}/${p[1]}/${p[2]}`;
  return s;
}

function normalizeTimeVal(val) {
  if (!val || val === "-") return "-";
  if (Object.prototype.toString.call(val) === "[object Date]") {
    return [String(val.getHours()).padStart(2,"0"),
            String(val.getMinutes()).padStart(2,"0"),
            String(val.getSeconds()).padStart(2,"0")].join(":");
  }
  const s = String(val).trim();
  if (!s || s === "-") return "-";
  if (s.includes("1899") || s.includes("GMT")) {
    const m = s.match(/(\d{1,2}):(\d{2}):(\d{2})\s+GMT/);
    if (m) return `${m[1].padStart(2,"0")}:${m[2]}:${m[3]}`;
    try {
      const d = new Date(s);
      if (!isNaN(d.getTime())) {
        return [String(d.getHours()).padStart(2,"0"),
                String(d.getMinutes()).padStart(2,"0"),
                String(d.getSeconds()).padStart(2,"0")].join(":");
      }
    } catch(err) {}
  }
  if (/^\d{1,2}:\d{2}(:\d{2})?$/.test(s)) {
    const p = s.split(":");
    return `${p[0].padStart(2,"0")}:${p[1]}:${p[2] || "00"}`;
  }
  return s;
}

// ─────────────────────────────────────────────────────
// Payload 정규화
// ─────────────────────────────────────────────────────

function normalizeBody(body) {
  if (!body || !Array.isArray(body.rows)) throw new Error("rows 배열이 없습니다.");
  const date = toInternalDate(
    body.date || Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd")
  );
  const collectedAt = body.collectedAt
    ? Utilities.formatDate(new Date(body.collectedAt), "Asia/Seoul", "yy/MM/dd HH:mm:ss")
    : Utilities.formatDate(new Date(), "Asia/Seoul", "yy/MM/dd HH:mm:ss");
  const rows = body.rows.map(r => {
    let autoStatus    = String(r.autoStatus  || "").trim();
    const todayStatus = String(r.todayStatus || "").trim();
    const rawText     = String(r.rawText     || "");

    if (
      autoStatus === "지각" &&
      (todayStatus === "지각" || rawText.includes("입실(지각)완료"))
    ) {
      autoStatus = "입실(지각)완료";
    }

    return {
      name          : String(r.name          || "").trim(),
      phone         : formatPhone(String(r.phone || "").trim()),
      checkInTime   : normalizeTimeVal(r.checkInTime),
      checkOutTime  : normalizeTimeVal(r.checkOutTime),
      todayStatus,
      autoStatus,
      attendanceRate: String(r.attendanceRate || "").trim(),
      isDropout     : Boolean(r.isDropout)
    };
  }).filter(r => r.name);

  return { date, collectedAt, rows };
}

function formatPhone(phone) {
  if (!phone) return "";
  const d = phone.replace(/\D/g, "");
  if (d.length === 11) return `${d.slice(0,3)}-${d.slice(3,7)}-${d.slice(7)}`;
  if (d.length === 10) return `${d.slice(0,3)}-${d.slice(3,6)}-${d.slice(6)}`;
  return phone;
}

// ─────────────────────────────────────────────────────
// 사전연락
// ─────────────────────────────────────────────────────

function buildPreNoticeMap(ss, date) {
  const sheet  = ss.getSheetByName(SHEETS.PRE_NOTICE);
  const values = sheet.getDataRange().getValues();
  const map    = new Map();
  for (let i = 1; i < values.length; i++) {
    const rowDate = toInternalDate(values[i][0]);
    const name    = String(values[i][1] || "").trim();
    const status  = String(values[i][2] || "").trim();
    const type    = String(values[i][5] || "일반").trim();
    const exclude = String(values[i][6] || "Y").trim().toUpperCase();
    if (rowDate === date && name && exclude !== "N") {
      map.set(`${date}_${name}`, { status, type });
    }
  }
  return map;
}

function needsContact(autoStatus, hasPreNotice) {
  if (hasPreNotice) return "N";
  return ["지각","미입실","결석","조퇴","외출","입실(지각)완료"].includes(autoStatus) ? "Y" : "N";
}

// ─────────────────────────────────────────────────────
// 출결 합산
// ─────────────────────────────────────────────────────

function mergeAttendance(existing, incoming) {
  if (!existing) {
    const counts = statusToCounts(incoming.autoStatus);
    const extra  = Math.floor(counts.lco / 3);
    return {
      checkInTime  : incoming.checkInTime  || "-",
      checkOutTime : incoming.checkOutTime || "-",
      history      : incoming.autoStatus,
      finalStatus  : calcFinalStatus(counts.lco, counts.absent + extra, incoming.autoStatus),
      cntLCO       : counts.lco,
      cntAbsent    : counts.absent + extra,
      isGongga     : incoming.isGongga     || false,
      isPrevMissOut: incoming.isPrevMissOut || false,
      preNotice    : incoming.preNotice,
      updatedAt    : incoming.collectedAt
    };
  }
  const newStatus   = incoming.autoStatus;
  const checkIn     = earlierTime(existing.checkInTime,  incoming.checkInTime);
  const checkOut    = laterTime(existing.checkOutTime, incoming.checkOutTime);
  const lastHistory = String(existing.history || "");
  const lastStatus  = lastHistory.split("→").pop().trim();
  const history = (lastStatus === newStatus || !newStatus || newStatus === "정상입실")
    ? lastHistory
    : (lastHistory ? `${lastHistory}→${newStatus}` : newStatus);
  let cntLCO    = safeInt(existing.cntLCO);
  let cntAbsent = safeInt(existing.cntAbsent);
  if (lastStatus !== newStatus) {
    const nc = statusToCounts(newStatus);
    cntLCO    += nc.lco;
    cntAbsent += nc.absent;
  }
  const extra       = Math.floor(cntLCO / 3);
  const totalAbsent = cntAbsent + extra;
  return {
    checkInTime  : checkIn,
    checkOutTime : checkOut,
    history,
    finalStatus  : calcFinalStatus(cntLCO, totalAbsent, newStatus),
    cntLCO,
    cntAbsent    : totalAbsent,
    isGongga     : incoming.isGongga     || false,
    isPrevMissOut: incoming.isPrevMissOut || false,
    preNotice    : incoming.preNotice,
    updatedAt    : incoming.collectedAt
  };
}

function statusToCounts(status) {
  return {
    lco   : ["지각","조퇴","외출","입실(지각)완료"].includes(status) ? 1 : 0,
    absent: ["결석","미입실"].includes(status) ? 1 : 0
  };
}

function calcFinalStatus(cntLCO, cntAbsent, rawStatus) {
  if (cntAbsent > 0) return "결석";
  if (rawStatus === "입실(지각)완료") return "입실(지각)완료";
  if (cntLCO    > 0) return "지각·조퇴·외출";
  return "정상";
}

function earlierTime(t1, t2) {
  const v1 = normalizeTimeVal(t1);
  const v2 = normalizeTimeVal(t2);
  if (!v1 || v1 === "-") return v2 || "-";
  if (!v2 || v2 === "-") return v1;
  return v1 < v2 ? v1 : v2;
}

function laterTime(t1, t2) {
  const v1 = normalizeTimeVal(t1);
  const v2 = normalizeTimeVal(t2);
  if (!v1 || v1 === "-") return v2 || "-";
  if (!v2 || v2 === "-") return v1;
  return v1 > v2 ? v1 : v2;
}

// ─────────────────────────────────────────────────────
// 출결로그 upsert
// ─────────────────────────────────────────────────────

function upsertLogSheet(ss, rows, date, dropoutNames) {
  const sheet = ss.getSheetByName(SHEETS.LOG);
  ensureLogHeader(ss);

  const lastRow  = sheet.getLastRow();
  const existing = lastRow > 1
    ? sheet.getRange(2, 1, lastRow - 1, LOG_HEADERS.length).getValues()
    : [];

  const rowsToDelete = [];
  existing.forEach((row, idx) => {
    if (dropoutNames.has(String(row[1] || "").trim())) rowsToDelete.push(idx + 2);
  });
  for (let i = rowsToDelete.length - 1; i >= 0; i--) sheet.deleteRow(rowsToDelete[i]);

  const lastRow2  = sheet.getLastRow();
  const existing2 = lastRow2 > 1
    ? sheet.getRange(2, 1, lastRow2 - 1, LOG_HEADERS.length).getValues()
    : [];

  const keyToRowNum = new Map();
  existing2.forEach((row, idx) => {
    const d = toInternalDate(row[0]);
    const n = String(row[1] || "").trim();
    if (d && n) keyToRowNum.set(`${d}_${n}`, idx + 2);
  });

  const toUpdate = [];
  const toAppend = [];

  rows.forEach(r => {
    const key = `${date}_${r.name}`;
    if (keyToRowNum.has(key)) {
      const rowNum    = keyToRowNum.get(key);
      const existRow  = existing2[rowNum - 2];
      const existData = {
        checkInTime : normalizeTimeVal(existRow[3]),
        checkOutTime: normalizeTimeVal(existRow[4]),
        history     : String(existRow[5] || "").trim(),
        cntLCO      : safeInt(existRow[7]),
        cntAbsent   : safeInt(existRow[8])
      };
      const merged = mergeAttendance(existData, r);
      toUpdate.push({ rowNum, values: buildLogRow(date, r, merged), merged });
    } else {
      const merged = mergeAttendance(null, r);
      toAppend.push({ values: buildLogRow(date, r, merged), merged });
    }
  });

  if (toUpdate.length > 0) {
    toUpdate.sort((a, b) => a.rowNum - b.rowNum);
    const blocks = [];
    let block = [toUpdate[0]];
    for (let i = 1; i < toUpdate.length; i++) {
      if (toUpdate[i].rowNum === block[block.length - 1].rowNum + 1) {
        block.push(toUpdate[i]);
      } else {
        blocks.push(block);
        block = [toUpdate[i]];
      }
    }
    blocks.push(block);

    blocks.forEach(blk => {
      const startRow = blk[0].rowNum;
      const numRows  = blk.length;
      sheet.getRange(startRow, 1, numRows, LOG_HEADERS.length)
           .setValues(blk.map(b => b.values));
      sheet.getRange(startRow, 8, numRows, 2).setNumberFormat("0");
      const bgs = blk.map(b => Array(LOG_HEADERS.length).fill(calcLogRowBg(b.merged)));
      const fgs = blk.map(b => Array(LOG_HEADERS.length).fill(calcLogRowFg(b.merged)));
      sheet.getRange(startRow, 1, numRows, LOG_HEADERS.length)
           .setBackgrounds(bgs).setFontColors(fgs);
      blk.forEach((b, i) => applyLogRowSpecialStyle(sheet, startRow + i, b.merged));
    });
  }

  if (toAppend.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, toAppend.length, LOG_HEADERS.length)
         .setValues(toAppend.map(t => t.values));
    sheet.getRange(startRow, 8, toAppend.length, 2).setNumberFormat("0");
    const bgs = toAppend.map(t => Array(LOG_HEADERS.length).fill(calcLogRowBg(t.merged)));
    const fgs = toAppend.map(t => Array(LOG_HEADERS.length).fill(calcLogRowFg(t.merged)));
    sheet.getRange(startRow, 1, toAppend.length, LOG_HEADERS.length)
         .setBackgrounds(bgs).setFontColors(fgs);
    toAppend.forEach((t, i) => applyLogRowSpecialStyle(sheet, startRow + i, t.merged));
  }
}

function buildLogRow(date, r, merged) {
  return [
    "'" + displayDate(date),
    r.name, r.phone,
    merged.checkInTime, merged.checkOutTime,
    merged.history,     merged.finalStatus,
    merged.cntLCO,      merged.cntAbsent,
    merged.isGongga      ? "Y" : "",
    merged.isPrevMissOut ? "Y" : "",
    merged.preNotice,   merged.updatedAt
  ];
}

function calcLogRowBg(merged) {
  if (merged.preNotice === "Y") return "#c8e6c9";
  const s = merged.finalStatus;
  if (s === "결석")           return "#fce4ec";
  if (s === "입실(지각)완료") return "#b3e5fc";
  if (s === "지각·조퇴·외출") return "#fff8e1";
  if (s.includes("미입실"))   return "#fff3e0";
  return "#ffffff";
}

function calcLogRowFg(merged) {
  return merged.preNotice === "Y" ? "#1b5e20" : "#000000";
}

function applyLogRowSpecialStyle(sheet, rowNum, merged) {
  if (merged.preNotice   === "Y") sheet.getRange(rowNum, 12).setFontWeight("bold");
  if (merged.isGongga)            sheet.getRange(rowNum, 10).setFontWeight("bold").setFontColor("#1565c0");
  if (merged.isPrevMissOut)       sheet.getRange(rowNum, 11).setFontWeight("bold").setFontColor("#6a1b9a");
}

// ─────────────────────────────────────────────────────
// 대시보드
// ─────────────────────────────────────────────────────

function updateDashboard(ss, rows, date, collectedAt, settings, periods, dropoutNames, holidays) {
  const sheet = ss.getSheetByName(SHEETS.DASHBOARD);
  sheet.clear();

  const summary        = makeSummary(rows);
  const trackName      = settings["트랙명"] || "출결 대시보드";
  const curPeriod      = getCurrentPeriod(periods, date);
  const shortStart     = displayDate(settings["과정시작일"] || "");
  const shortEnd       = displayDate(settings["과정종료일"] || "");
  const totalEnrolled  = parseInt(settings["총원"] || "0", 10);
  const dropoutCount   = dropoutNames.size;
  const activeTotal    = totalEnrolled - dropoutCount;
  const totalClassDays = calcTotalClassDays(periods);
  const attLimit       = parseInt(settings["출석률기준"] || "80", 10);

  let wr = 1;

  const topData = [
    [`📊 ${trackName} 출결 현황`, ""],
    ["기준일",              "'" + displayDate(date)],
    ["마지막 업데이트",     collectedAt],
    ["과정기간",            `${shortStart} ~ ${shortEnd}`],
    ["전체 수업일수",       totalClassDays + "일"],
    ["공휴일/휴일",         holidays.list.length + "일"],
    ["", ""],
    ["항목", "인원"],
    ["총원 (등록)",         totalEnrolled],
    ["중도하차",            dropoutCount],
    ["실제 출결 관리 인원", activeTotal],
    ["", ""],
    ["항목", "인원"],
    ["✅ 정상입실",         summary.normal],
    ["🔵 입실(지각)완료",   summary.lateCheckin],
    ["⏰ 지각·조퇴·외출",   summary.lco],
    ["❓ 미입실",           summary.notCheckedIn],
    ["❌ 결석",             summary.absent],
    ["📞 사전연락자",       summary.preNotice],
    ["🔔 연락 필요",        summary.contactNeeded],
    ["", ""]
  ];

  sheet.getRange(wr, 1, topData.length, 2).setValues(topData);
  sheet.getRange(wr, 1).setFontSize(15).setFontWeight("bold");
  applyHeaderStyle(sheet, wr + 7,  2);
  applyHeaderStyle(sheet, wr + 12, 2);
  sheet.getRange(wr + 4,  1, 1, 2).setBackground("#e8f5e9").setFontWeight("bold");
  sheet.getRange(wr + 5,  1, 1, 2).setBackground("#fff3e0");
  sheet.getRange(wr + 9,  1, 1, 2).setBackground("#eeeeee").setFontColor("#757575");
  sheet.getRange(wr + 10, 1, 1, 2).setBackground("#e8f5e9").setFontWeight("bold").setFontColor("#1b5e20");
  if (summary.lateCheckin  > 0) sheet.getRange(wr + 14, 1, 1, 2).setBackground("#b3e5fc");
  if (summary.lco          > 0) sheet.getRange(wr + 15, 1, 1, 2).setBackground("#fff8e1");
  if (summary.notCheckedIn > 0) sheet.getRange(wr + 16, 1, 1, 2).setBackground("#fff3e0");
  if (summary.absent       > 0) sheet.getRange(wr + 17, 1, 1, 2).setBackground("#fce4ec");
  wr += topData.length;

  if (holidays.list.length > 0) {
    writeSection(sheet, wr, `📅 공휴일/휴일 목록 (총 ${holidays.list.length}일)`, 3);
    wr++;
    sheet.getRange(wr, 1, 1, 3).setValues([["날짜","설명","단위기간"]]);
    applyHeaderStyle(sheet, wr, 3);
    wr++;
    holidays.list.forEach(h => {
      const p = periods.find(p => h.date >= p.start && h.date <= p.end);
      sheet.getRange(wr, 1, 1, 3).setValues([[
        "'" + displayDate(h.date), h.desc || "-",
        p ? `${p.index}단위` : "-"
      ]]).setBackground("#fff8e1");
      wr++;
    });
    wr++;
  }

  writeSection(sheet, wr, "📋 단위기간별 수업일수 요약", 6);
  wr++;
  const sdH = ["단위기간","기간","평일수","공휴일","수업일수","비고"];
  sheet.getRange(wr, 1, 1, sdH.length).setValues([sdH]);
  applyHeaderStyle(sheet, wr, sdH.length);
  wr++;
  let totalWeekdays = 0, totalHolidays = 0;
  periods.forEach(p => {
    let weekdays = 0;
    let d = parseDate(p.start);
    const end = parseDate(p.end);
    while (d <= end) { if (d.getDay() !== 0 && d.getDay() !== 6) weekdays++; d.setDate(d.getDate()+1); }
    totalWeekdays += weekdays;
    totalHolidays += p.holidayCount;
    const isCurrent = curPeriod && p.index === curPeriod.index;
    const isPast    = p.end < date;
    const bg = isCurrent ? "#e8f5e9" : (isPast ? "#f5f5f5" : "#ffffff");
    const holidayLabel = p.holidayCount > 0 ? `-${p.holidayCount}일` : "0일";
    sheet.getRange(wr, 1, 1, 6).setValues([[
      `${p.index}단위`,
      `${displayDate(p.start)} ~ ${displayDate(p.end)}`,
      weekdays + "일",
      holidayLabel,
      p.classDays + "일",
      isCurrent ? "📍 진행중" : (isPast ? "완료" : "예정")
    ]]).setBackground(bg);
    if (p.holidayCount > 0) sheet.getRange(wr, 4).setFontColor("#e65100").setFontWeight("bold");
    wr++;
  });
  sheet.getRange(wr, 1, 1, 6).setValues([[
    "합계","",
    totalWeekdays + "일",
    totalHolidays > 0 ? `-${totalHolidays}일 (공휴일)` : "0일",
    totalClassDays + "일", ""
  ]]).setBackground("#e3f2fd").setFontWeight("bold");
  if (totalHolidays > 0) sheet.getRange(wr, 4).setFontColor("#e65100").setFontWeight("bold");
  wr += 2;

  const changedRows = rows.filter(r =>
    ["지각","미입실","결석","조퇴","외출","입실(지각)완료"].includes(r.autoStatus)
  );
  writeSection(sheet, wr, "⚠️ 오늘 출석 변동자 전체", 7);
  wr++;
  const ch = ["구분","이름","전화번호","입실시간","퇴실시간","사전연락","연락필요"];
  sheet.getRange(wr, 1, 1, ch.length).setValues([ch]);
  applyHeaderStyle(sheet, wr, ch.length);
  wr++;
  if (changedRows.length > 0) {
    const chData = changedRows.map(r => [
      r.autoStatus, r.name, r.phone,
      r.checkInTime || "-", r.checkOutTime || "-",
      r.preNotice, r.contactNeeded
    ]);
    sheet.getRange(wr, 1, chData.length, ch.length).setValues(chData);
    changedRows.forEach((r, i) => {
      const rowRange = sheet.getRange(wr + i, 1, 1, ch.length);
      if (r.preNotice === "Y") {
        rowRange.setBackground("#c8e6c9").setFontColor("#1b5e20");
        sheet.getRange(wr + i, 6).setFontWeight("bold");
      } else if (r.autoStatus === "입실(지각)완료") {
        rowRange.setBackground("#b3e5fc");
      } else {
        const bg = statusColor(r.autoStatus);
        if (bg) rowRange.setBackground(bg);
      }
    });
    wr += changedRows.length;
  } else {
    sheet.getRange(wr, 1).setValue("변동자 없음 ✅");
    wr++;
  }
  wr++;

  const projStart = settings["프로젝트시작일"];
  const projEnd   = settings["프로젝트종료일"];
  if (projStart && projEnd && date >= projStart && date <= projEnd) {
    const projWarning = getProjectLateWarning(ss, date, settings);
    writeSection(sheet, wr, `🚨 프로젝트 지각·조퇴·외출 누적 (${displayDate(projStart)}~${displayDate(projEnd)})`, 6);
    wr++;
    const projH = ["이름","LCO","결석","상태","최근발생일","비고"];
    sheet.getRange(wr, 1, 1, projH.length).setValues([projH]);
    applyHeaderStyle(sheet, wr, projH.length);
    wr++;
    if (projWarning.length > 0) {
      const pData = projWarning.map(r => [
        r.name, r.lco, r.absent, r.status, r.lastDate,
        r.lco >= 3 ? `LCO ${r.lco}회 → 결석 ${Math.floor(r.lco/3)}회 간주` : ""
      ]);
      sheet.getRange(wr, 1, pData.length, 6).setValues(pData);
      projWarning.forEach((r, i) => {
        sheet.getRange(wr + i, 1, 1, 6)
          .setBackground(r.status === "경고" ? "#fce4ec" : "#fff3e0");
      });
      wr += projWarning.length;
    } else {
      sheet.getRange(wr, 1).setValue("해당 없음");
      wr++;
    }
    wr++;
  }

  writeSection(sheet, wr, `📋 전체 기간 위험군 현황 (출석률 ${attLimit}% 미만 또는 LCO 누적)`, 6);
  wr++;
  const allH = ["이름","LCO","결석","훈련장려금","출석률","비고"];
  sheet.getRange(wr, 1, 1, allH.length).setValues([allH]);
  applyHeaderStyle(sheet, wr, allH.length);
  wr++;
  const lcoLimit   = parseInt(settings["훈련장려금_지각조퇴외출기준"] || "3", 10);
  const allWarning = getAllPeriodWarning(ss, settings, periods);
  if (allWarning.length > 0) {
    const aData = allWarning.map(r => {
      const eligible = r.attRate < attLimit
        ? `❌ 불가(${r.attRate}%)`
        : (r.lco >= lcoLimit ? `⚠️(LCO ${r.lco})` : "✅ 가능");
      return [
        r.name, r.lco, r.absent, eligible, r.attRate + "%",
        r.lco >= lcoLimit ? `LCO ${r.lco}회 (결석 ${Math.floor(r.lco/lcoLimit)}회 간주)` : ""
      ];
    });
    sheet.getRange(wr, 1, aData.length, 6).setValues(aData);
    allWarning.forEach((r, i) => {
      const rowRange = sheet.getRange(wr + i, 1, 1, 6);
      if (r.attRate < attLimit) {
        rowRange.setBackground("#fce4ec");
        sheet.getRange(wr + i, 5).setBackground("#ff1744").setFontColor("#ffffff").setFontWeight("bold");
      } else if (r.lco >= lcoLimit) {
        rowRange.setBackground("#fff8e1");
      }
    });
    wr += allWarning.length;
  } else {
    sheet.getRange(wr, 1).setValue("위험군 없음 ✅");
    wr++;
  }
}

// ─────────────────────────────────────────────────────
// 수강생관리
// ─────────────────────────────────────────────────────

function updateMemberManager(ss, periods, today, settings, dropoutNames) {
  const sheet = ss.getSheetByName(SHEETS.MEMBER_MGR);
  sheet.clear();
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).breakApart();
  sheet.setFrozenColumns(0);
  sheet.setFrozenRows(0);

  const absLimit  = parseInt(settings["훈련장려금_결석기준"]        || "1",  10);
      const lcoLimit  = parseInt(settings["훈련장려금_지각조퇴외출기준"] || "3",  10);
    const attLimit  = parseInt(settings["출석률기준"]                  || "80", 10);
    const curPeriod = getCurrentPeriod(periods, today);

    const memberData = collectMemberData(ss, periods, today, dropoutNames);

    const members = [...memberData.keys()].sort((a, b) => {
      const ma = memberData.get(a);
      const mb = memberData.get(b);
      const rateA = calcOverallAttRate(ma, periods, today, curPeriod);
      const rateB = calcOverallAttRate(mb, periods, today, curPeriod);
      if (rateA !== rateB) return rateA - rateB;
      return a.localeCompare(b, "ko");
    });

    const periodCols = periods.length * 4;
    const totalCols  = 2 + periodCols + 2;

    let wr = 1;

    sheet.getRange(wr, 1, 1, totalCols).setBackground("#4a86e8");
    sheet.getRange(wr, 1)
      .setValue("👥 수강생별 단위기간 출결 관리 (출석률 낮은 순)")
      .setFontSize(14)
      .setFontWeight("bold")
      .setFontColor("#ffffff")
      .setHorizontalAlignment("left");
    wr++;

    sheet.getRange(wr, 1, 1, totalCols).setBackground("#e8eaf6");
    sheet.getRange(wr, 1)
      .setValue(`마지막 업데이트: ${Utilities.formatDate(new Date(), "Asia/Seoul", "yy/MM/dd HH:mm:ss")}`)
      .setFontColor("#3949ab")
      .setFontStyle("italic")
      .setFontSize(10);
    wr++;

    sheet.getRange(wr, 1, 1, totalCols).setBackground("#ffffff");
    wr++;

    const H1_ROW = wr;
    sheet.getRange(H1_ROW, 1).setValue("이름");
    sheet.getRange(H1_ROW, 2).setValue("전화번호");

    periods.forEach((p, i) => {
      const startCol = 3 + i * 4;
      sheet.getRange(H1_ROW, startCol, 1, 4).merge();
      sheet.getRange(H1_ROW, startCol)
        .setValue(`${p.index}단위 ${displayDate(p.start)}~${displayDate(p.end)} (${p.classDays}일)`);
    });

    sheet.getRange(H1_ROW, 3 + periodCols).setValue("전체\nLCO");
    sheet.getRange(H1_ROW, 4 + periodCols).setValue("전체\n결석");

    sheet.getRange(H1_ROW, 1, 1, totalCols)
      .setBackground("#1a237e")
      .setFontColor("#ffffff")
      .setFontWeight("bold")
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setWrap(true);
    wr++;

    const H2_ROW = wr;
    sheet.getRange(H2_ROW, 1).setValue("이름");
    sheet.getRange(H2_ROW, 2).setValue("전화번호");

    periods.forEach((p, i) => {
      const startCol = 3 + i * 4;
      sheet.getRange(H2_ROW, startCol).setValue("LCO");
      sheet.getRange(H2_ROW, startCol + 1).setValue("결석");
      sheet.getRange(H2_ROW, startCol + 2).setValue("장려금");
      sheet.getRange(H2_ROW, startCol + 3).setValue("출석률");
    });

    sheet.getRange(H2_ROW, 3 + periodCols).setValue("합계");
    sheet.getRange(H2_ROW, 4 + periodCols).setValue("합계");

    sheet.getRange(H2_ROW, 1, 1, totalCols)
      .setBackground("#3949ab")
      .setFontColor("#ffffff")
      .setFontWeight("bold")
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle");
    wr++;

    const DATA_START_ROW = wr;
    sheet.setFrozenRows(DATA_START_ROW - 1);

    const allRowData = [];
    const allBgData  = [];
    const attRiskCells = [];

    members.forEach((name, rowIdx) => {
      const mData   = memberData.get(name);
      const rowData = [name, mData.phone];
      let totalLCO = 0;
      let totalAbsent = 0;

      periods.forEach((p, periodIdx) => {
        const ps     = mData.periods[p.index] || { lco: 0, absent: 0 };
        const isPast = p.end < today;
        const isCur  = curPeriod && p.index === curPeriod.index;

        const eligible = checkPersonEligibility(
          ps,
          p.classDays,
          absLimit,
          lcoLimit,
          attLimit,
          isPast,
          isCur
        );

        let attRate = "-";
        if ((isPast || isCur) && p.classDays > 0) {
          const rate = Math.round((p.classDays - ps.absent) / p.classDays * 100);
          attRate = rate + "%";

          if (rate < attLimit) {
            attRiskCells.push({
              row: DATA_START_ROW + rowIdx,
              col: 3 + periodIdx * 4 + 3
            });
          }
        }

        rowData.push(
          (isPast || isCur) ? ps.lco    : "-",
          (isPast || isCur) ? ps.absent : "-",
          eligible.label,
          attRate
        );

        totalLCO    += ps.lco;
        totalAbsent += ps.absent;
      });

      rowData.push(totalLCO, totalAbsent);
      allRowData.push(rowData);

      const risk = getOverallRisk(mData, periods, absLimit, lcoLimit, attLimit, today, curPeriod);
      const rowBg = risk === "danger" ? "#fce4ec"
                  : risk === "warn"   ? "#fff8e1"
                  : rowIdx % 2 === 0  ? "#f8f9fa"
                  : "#ffffff";

      allBgData.push(Array(totalCols).fill(rowBg));
    });

    if (allRowData.length > 0) {
      sheet.getRange(DATA_START_ROW, 1, allRowData.length, totalCols).setValues(allRowData);
      sheet.getRange(DATA_START_ROW, 1, allRowData.length, totalCols).setBackgrounds(allBgData);

      attRiskCells.forEach(({ row, col }) => {
        sheet.getRange(row, col)
          .setBackground("#ff1744")
          .setFontColor("#ffffff")
          .setFontWeight("bold");
      });
    }

    wr = DATA_START_ROW + members.length + 2;

    writeSection(sheet, wr, "📌 범례 및 기준", 4);
    wr++;

    const legends = [
      ["✅ 가능",       `단위기간 출석률 ${attLimit}% 이상 + LCO ${lcoLimit - 1}회 이하`, "#e8f5e9", "#000000"],
      ["⚠️ 확인",      `LCO ${lcoLimit}회 이상 → 결석 1회 간주`,                        "#fff3e0", "#000000"],
      ["❌ 불가",       `단위기간 출석률 ${attLimit}% 미만 → 훈련장려금 불가`,           "#fce4ec", "#c62828"],
      ["🔴 출석률",     `출석률 ${attLimit}% 미만`,                                      "#ff1744", "#ffffff"],
      ["🔵 입실(지각)", "입실(지각)완료 상태",                                           "#b3e5fc", "#000000"],
      ["🟢 사전연락",   "사전연락 Y → 연락 필요 없음",                                  "#c8e6c9", "#1b5e20"],
      ["⬜ 예정",       "아직 시작 전 단위기간",                                         "#f5f5f5", "#000000"],
      ["LCO",          "지각·조퇴·외출 합산 횟수",                                      "#e8eaf6", "#000000"]
    ];

    legends.forEach(([label, desc, bg, fg]) => {
      sheet.getRange(wr, 1)
        .setValue(label)
        .setBackground(bg)
        .setFontColor(fg)
        .setFontWeight("bold");

      sheet.getRange(wr, 2).setValue(desc);
      wr++;
    });
  }

  function calcOverallAttRate(mData, periods, today, curPeriod) {
    let totalDays = 0;
    let totalAbsent = 0;

    periods.forEach(p => {
      const isPast = p.end < today;
      const isCur  = curPeriod && p.index === curPeriod.index;

      if (!isPast && !isCur) return;

      const ps = mData.periods[p.index] || { lco: 0, absent: 0 };
      totalDays   += p.classDays;
      totalAbsent += ps.absent;
    });

    if (totalDays === 0) return 100;
    return Math.round((totalDays - totalAbsent) / totalDays * 100);
  }

  // ─────────────────────────────────────────────────────
  // 수강생 데이터 수집
  // ─────────────────────────────────────────────────────

  function collectMemberData(ss, periods, today, dropoutNames) {
    const logSheet = ss.getSheetByName(SHEETS.LOG);
    const lastRow  = logSheet.getLastRow();
    const memberMap = new Map();

    if (lastRow <= 1) return memberMap;

    const logData = logSheet.getRange(2, 1, lastRow - 1, LOG_HEADERS.length).getValues();

    logData.forEach(row => {
      const date  = toInternalDate(row[0]);
      const name  = String(row[1] || "").trim();
      const phone = String(row[2] || "").trim();

      if (!date || !name || date > today) return;
      if (dropoutNames && dropoutNames.has(name)) return;

      if (!memberMap.has(name)) {
        memberMap.set(name, { phone, periods: {} });
      }

      const mData = memberMap.get(name);
      if (phone && !mData.phone) mData.phone = phone;

      const period = periods.find(p => date >= p.start && date <= p.end);
      if (!period) return;

      if (!mData.periods[period.index]) {
        mData.periods[period.index] = { lco: 0, absent: 0 };
      }

      const ps = mData.periods[period.index];
      ps.lco    += safeInt(row[7]);
      ps.absent += safeInt(row[8]);
    });

    return memberMap;
  }

  function checkPersonEligibility(ps, classDays, absLimit, lcoLimit, attLimit, isPast, isCurrent) {
    if (!isPast && !isCurrent) {
      return { label: "⬜", color: "#f5f5f5" };
    }

    if (classDays > 0) {
      const rate = Math.round((classDays - ps.absent) / classDays * 100);
      if (rate < attLimit) {
        return { label: `❌(${rate}%)`, color: "#fce4ec" };
      }
    }

    if (ps.lco >= lcoLimit) {
      return { label: `⚠️(LCO ${ps.lco})`, color: "#fff3e0" };
    }

    return { label: "✅", color: "#e8f5e9" };
  }

  function getOverallRisk(mData, periods, absLimit, lcoLimit, attLimit, today, curPeriod) {
    let totalAbsent = 0;
    let totalLCO = 0;
    let totalDays = 0;

    periods.forEach(p => {
      const isPast = p.end < today;
      const isCur  = curPeriod && p.index === curPeriod.index;

      if (!isPast && !isCur) return;

      const ps = mData.periods[p.index] || { lco: 0, absent: 0 };

      totalAbsent += ps.absent;
      totalLCO    += ps.lco;
      totalDays   += p.classDays;
    });

    if (totalDays > 0) {
      const rate = Math.round((totalDays - totalAbsent) / totalDays * 100);
      if (rate < attLimit) return "danger";
    }

    if (totalLCO >= lcoLimit) return "warn";

    return "ok";
  }

  // ─────────────────────────────────────────────────────
  // 프로젝트 기간 지각 누적
  // ─────────────────────────────────────────────────────

  function getProjectLateWarning(ss, today, settings) {
    const projStart = settings["프로젝트시작일"];
    const projEnd   = settings["프로젝트종료일"];
    const threshold = parseInt(settings["지각경고기준"] || "3", 10);

    if (!projStart || !projEnd) return [];

    const logSheet = ss.getSheetByName(SHEETS.LOG);
    const lastRow  = logSheet.getLastRow();

    if (lastRow <= 1) return [];

    const logData   = logSheet.getRange(2, 1, lastRow - 1, LOG_HEADERS.length).getValues();
    const personMap = new Map();

    logData.forEach(row => {
      const date = toInternalDate(row[0]);
      const name = String(row[1] || "").trim();

      if (!date || !name || date < projStart || date > projEnd) return;

      const cur = personMap.get(name) || { lco: 0, absent: 0, lastDate: "" };
      const lco = safeInt(row[7]);

      cur.lco    += lco;
      cur.absent += safeInt(row[8]);

      if (lco > 0 && (!cur.lastDate || date > cur.lastDate)) {
        cur.lastDate = date;
      }

      personMap.set(name, cur);
    });

    const result = [];

    personMap.forEach((val, name) => {
      if (val.lco >= threshold - 1 || val.absent >= 1) {
        result.push({
          name,
          ...val,
          lastDate: val.lastDate ? displayDate(val.lastDate) : "-",
          status  : val.lco >= threshold || val.absent >= 1 ? "경고" : "주의"
        });
      }
    });

    return result.sort((a, b) => (b.lco + b.absent * 3) - (a.lco + a.absent * 3));
  }

  // ─────────────────────────────────────────────────────
  // 전체 기간 위험군
  // ─────────────────────────────────────────────────────

  function getAllPeriodWarning(ss, settings, periods) {
    const lcoLimit = parseInt(settings["훈련장려금_지각조퇴외출기준"] || "3", 10);
    const attLimit = parseInt(settings["출석률기준"] || "80", 10);

    const logSheet = ss.getSheetByName(SHEETS.LOG);
    const lastRow  = logSheet.getLastRow();

    if (lastRow <= 1) return [];

    const logData   = logSheet.getRange(2, 1, lastRow - 1, LOG_HEADERS.length).getValues();
    const personMap = new Map();

    logData.forEach(row => {
      const name = String(row[1] || "").trim();
      if (!name) return;

      const cur = personMap.get(name) || { lco: 0, absent: 0 };

      cur.lco    += safeInt(row[7]);
      cur.absent += safeInt(row[8]);

      personMap.set(name, cur);
    });

    const totalDays = calcTotalClassDays(periods);
    const result = [];

    personMap.forEach((val, name) => {
      const attRate = totalDays > 0
        ? Math.round((totalDays - val.absent) / totalDays * 100)
        : 100;

      const isRisk = attRate < attLimit || val.lco >= lcoLimit;

      if (isRisk) {
        result.push({
          name,
          lco: val.lco,
          absent: val.absent,
          attRate
        });
      }
    });

    return result.sort((a, b) => a.attRate - b.attRate || b.lco - a.lco);
  }

  // ─────────────────────────────────────────────────────
  // 요약
  // ─────────────────────────────────────────────────────

  function makeSummary(rows) {
    const s = {
      total: rows.length,

      normal: 0,
      late: 0,
      earlyLeave: 0,
      outing: 0,
      notCheckedIn: 0,
      absent: 0,
      unknown: 0,

      lateCheckin: 0,
      lco: 0,
      preNotice: 0,
      contactNeeded: 0
    };

    rows.forEach(r => {
      const status = String(r.autoStatus || "").trim();

      if (status === "정상입실" || status === "정상") {
        s.normal++;
      } else if (status === "입실(지각)완료") {
        s.late++;
        s.lateCheckin++;
        s.lco++;
      } else if (status === "지각") {
        s.late++;
        s.lco++;
      } else if (status === "조퇴") {
        s.earlyLeave++;
        s.lco++;
      } else if (status === "외출") {
        s.outing++;
        s.lco++;
      } else if (status === "미입실") {
        s.notCheckedIn++;
      } else if (status === "결석") {
        s.absent++;
      } else {
        s.unknown++;
      }

      if (r.preNotice === "Y") s.preNotice++;
      if (r.contactNeeded === "Y") s.contactNeeded++;
    });

    return s;
  }

  // ─────────────────────────────────────────────────────
  // 공통 유틸
  // ─────────────────────────────────────────────────────

  function safeInt(val) {
    if (val === null || val === undefined || val === "" || val === "-") return 0;
    if (Object.prototype.toString.call(val) === "[object Date]") return 0;

    const n = parseInt(String(val).replace(/[^0-9\-]/g, ""), 10);
    return isNaN(n) ? 0 : n;
  }

  function writeSection(sheet, row, title, colCount) {
    const range = colCount > 1
      ? sheet.getRange(row, 1, 1, colCount).merge()
      : sheet.getRange(row, 1);

    range.setValue(title)
      .setFontWeight("bold")
      .setFontSize(12)
      .setBackground("#e8eaf6")
      .setFontColor("#1a237e");
  }

  function statusColor(status) {
    if (!status) return null;

    if (status === "입실(지각)완료") return "#b3e5fc";
    if (status.includes("결석")) return "#fce4ec";
    if (status.includes("미입실")) return "#fff3e0";

    if (["지각", "조퇴", "외출", "지각·조퇴·외출"].some(s => status.includes(s))) {
      return "#fff8e1";
    }

    return null;
  }

  function fitSheet(sheet, colCount) {}

  function parseDate(str) {
    const [y, m, d] = String(str).split("-").map(Number);
    return new Date(y, m - 1, d);
  }

  function fmtDateObj(d) {
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }

  function ok(obj) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, ...obj }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  function ng(msg) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: msg }))
      .setMimeType(ContentService.MimeType.JSON);
  }
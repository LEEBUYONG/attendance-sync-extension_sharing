// =====================================================
// 출결 싱크 헬퍼 — popup.js  v1.1.0
// =====================================================
// attendance_webapp.gs v15.2 통합 Web App 호환
//
// 핵심:
//  - Web App URL 하나만 사용
//  - 기초 세팅: action = "setup"
//  - 데이터 전송: action = "sync"
// =====================================================

// ─── DOM 요소 ─────────────────────────────────────
const setupBtn        = document.getElementById("setupBtn");
const syncBtn         = document.getElementById("syncBtn");
const copyBtn         = document.getElementById("copyBtn");
const resultEl        = document.getElementById("result");
const settingsToggle  = document.getElementById("settingsToggle");
const settingsBody    = document.getElementById("settingsBody");
const saveConfigBtn   = document.getElementById("saveConfigBtn");
const configStatus    = document.getElementById("configStatus");
const configNotice    = document.getElementById("configNotice");
const webAppUrlInput  = document.getElementById("webAppUrl");
const ssIdInput       = document.getElementById("spreadsheetId");

// ─── 상태 ─────────────────────────────────────────
let lastPayload = null;
let isLoading   = false;

// ─────────────────────────────────────────────────────
// 초기화
// ─────────────────────────────────────────────────────

document.addEventListener("DOMContentLoaded", async () => {
  await loadConfig();
});

// ─────────────────────────────────────────────────────
// 설정 로드
// ─────────────────────────────────────────────────────

async function loadConfig() {
  const stored = await chrome.storage.local.get([
    "webAppUrl",
    "setupUrl",
    "syncUrl",
    "spreadsheetId",
    "lastPayload"
  ]);

  // v1.0 호환:
  // 기존 setupUrl/syncUrl 저장값이 있으면 webAppUrl로 승격
  const webAppUrl =
    stored.webAppUrl ||
    stored.syncUrl ||
    stored.setupUrl ||
    CONFIG.WEB_APP_URL ||
    "";

  const spreadsheetId =
    stored.spreadsheetId ||
    CONFIG.SPREADSHEET_ID ||
    "";

  webAppUrlInput.value = webAppUrl;
  ssIdInput.value      = spreadsheetId;

  if (stored.lastPayload) {
    lastPayload = stored.lastPayload;
  }

  // 기존 저장값을 v1.1 포맷으로 정리 저장
  if (webAppUrl && !stored.webAppUrl) {
    await chrome.storage.local.set({ webAppUrl });
  }

  updateConfigNotice(webAppUrl, spreadsheetId);

  return { webAppUrl, spreadsheetId };
}

// ─────────────────────────────────────────────────────
// 설정 읽기
// ─────────────────────────────────────────────────────

async function getStoredConfig() {
  const stored = await chrome.storage.local.get([
    "webAppUrl",
    "setupUrl",
    "syncUrl",
    "spreadsheetId"
  ]);

  const webAppUrl =
    stored.webAppUrl ||
    stored.syncUrl ||
    stored.setupUrl ||
    CONFIG.WEB_APP_URL ||
    "";

  const spreadsheetId =
    stored.spreadsheetId ||
    CONFIG.SPREADSHEET_ID ||
    "";

  return { webAppUrl, spreadsheetId };
}

function updateConfigNotice(webAppUrl, spreadsheetId) {
  const missing = !webAppUrl || !spreadsheetId;
  configNotice.style.display = missing ? "block" : "none";
}

// ─────────────────────────────────────────────────────
// 설정 저장
// ─────────────────────────────────────────────────────

saveConfigBtn.addEventListener("click", async () => {
  const webAppUrl    = webAppUrlInput.value.trim();
  const spreadsheetId = ssIdInput.value.trim();

  let hasError = false;

  if (webAppUrl && !webAppUrl.includes("script.google.com")) {
    webAppUrlInput.classList.add("error");
    hasError = true;
  } else {
    webAppUrlInput.classList.remove("error");
  }

  if (!spreadsheetId) {
    ssIdInput.classList.add("error");
    hasError = true;
  } else {
    ssIdInput.classList.remove("error");
  }

  if (hasError) {
    showConfigStatus("Web App URL 또는 Google Sheets ID를 확인해주세요.", false);
    return;
  }

  await chrome.storage.local.set({
    webAppUrl,
    spreadsheetId,

    // v1.0 호환용으로도 같이 저장
    setupUrl: webAppUrl,
    syncUrl : webAppUrl
  });

  updateConfigNotice(webAppUrl, spreadsheetId);
  showConfigStatus("설정이 저장되었습니다.", true);
});

function showConfigStatus(msg, ok) {
  configStatus.textContent = msg;
  configStatus.className = "config-status " + (ok ? "ok" : "err");
  configStatus.style.display = "block";

  setTimeout(() => {
    configStatus.style.display = "none";
  }, 3000);
}

// ─────────────────────────────────────────────────────
// 설정 패널 토글
// ─────────────────────────────────────────────────────

settingsToggle.addEventListener("click", () => {
  const isOpen = settingsBody.classList.toggle("open");
  settingsToggle.classList.toggle("open", isOpen);
});

// ─────────────────────────────────────────────────────
// 공통 유틸
// ─────────────────────────────────────────────────────

function setLoading(flag) {
  isLoading = flag;
  setupBtn.disabled = flag;
  syncBtn.disabled  = flag;
  copyBtn.disabled  = flag;
}

function print(msg, cls = "") {
  resultEl.textContent = msg;
  resultEl.className = "result " + cls;
}

async function postToWebApp(url, payload) {
  const res = await fetch(url, {
    method: "POST",
    body: JSON.stringify(payload)
  });

  const text = await res.text();

  let json;
  try {
    json = JSON.parse(text);
  } catch (err) {
    throw new Error("Web App 응답을 JSON으로 해석할 수 없습니다.\n\n" + text);
  }

  if (!json.ok) {
    throw new Error(json.error || "Web App 처리 실패");
  }

  return json;
}

function extractSpreadsheetId(raw) {
  const s = String(raw || "").trim();
  const match = s.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  return match ? match[1] : s;
}

// ─────────────────────────────────────────────────────
// 기초 세팅
// ─────────────────────────────────────────────────────

setupBtn.addEventListener("click", async () => {
  if (isLoading) return;

  const cfg = await getStoredConfig();

  if (!cfg.webAppUrl || !cfg.spreadsheetId) {
    print("Web App URL과 Google Sheets ID를 먼저 설정해주세요.", "err");
    settingsBody.classList.add("open");
    settingsToggle.classList.add("open");
    return;
  }

  setLoading(true);
  print("기초 세팅 중입니다...", "info");

  try {
    const result = await postToWebApp(cfg.webAppUrl, {
      action       : "setup",
      spreadsheetId: cfg.spreadsheetId
    });

    print(
      `✅ 기초 세팅 완료!\n\n` +
      `시트 ID: ${result.spreadsheetId || extractSpreadsheetId(cfg.spreadsheetId)}\n` +
      `생성/확인된 시트:\n${(result.sheets || []).join(", ")}`,
      "ok"
    );

  } catch (err) {
    print(`❌ 기초 세팅 실패\n\n${err.message}`, "err");
  } finally {
    setLoading(false);
  }
});

// ─────────────────────────────────────────────────────
// 데이터 수집 후 시트 전송
// ─────────────────────────────────────────────────────

syncBtn.addEventListener("click", async () => {
  if (isLoading) return;

  const cfg = await getStoredConfig();

  if (!cfg.webAppUrl || !cfg.spreadsheetId) {
    print("Web App URL과 Google Sheets ID를 먼저 설정해주세요.", "err");
    settingsBody.classList.add("open");
    settingsToggle.classList.add("open");
    return;
  }

  setLoading(true);
  print("백오피스 출결 데이터를 수집 중입니다...", "info");

  try {
    const [tab] = await chrome.tabs.query({
      active: true,
      currentWindow: true
    });

    if (!tab || !tab.id) {
      throw new Error("활성 탭을 찾을 수 없습니다.");
    }

    // content.js 주입
    await chrome.scripting.executeScript({
      target: { tabId: tab.id },
      files: ["content.js"]
    });

    // 수집 실행
    const injected = await chrome.scripting.executeScript({
      target: { tabId: tab.id },
      func: async (options) => {
        if (!window.__attendanceCollect) {
          return {
            ok: false,
            error: "수집 함수가 로드되지 않았습니다. 페이지를 새로고침 후 다시 시도해주세요."
          };
        }
        return await window.__attendanceCollect(options);
      },
      args: [{
        autoDetectCount : CONFIG.AUTO_DETECT_COUNT,
        fixedCount      : CONFIG.FIXED_COUNT,
        scrollStepPx    : CONFIG.SCROLL_STEP_PX,
        scrollDelayMs   : CONFIG.SCROLL_DELAY_MS,
        maxScrollRounds : CONFIG.MAX_SCROLL_ROUNDS,
        stableRoundLimit: CONFIG.STABLE_ROUND_LIMIT,
        debug           : CONFIG.DEBUG
      }]
    });

    const collected = injected && injected[0] ? injected[0].result : null;

    if (!collected || !collected.ok) {
      throw new Error((collected && collected.error) || "출결 데이터 수집 실패");
    }

    const rows = Array.isArray(collected.rows) ? collected.rows : [];

    if (rows.length === 0) {
      throw new Error("수집된 출결 데이터가 없습니다. 백오피스 출결 페이지에서 실행했는지 확인해주세요.");
    }

    const payload = {
      action       : "sync",
      collectedAt  : new Date().toISOString(),
      date         : collected.date,
      pageUrl      : collected.pageUrl,
      rows         : rows,
      source       : "backoffice-dom",
      spreadsheetId: cfg.spreadsheetId,
      summary      : collected.summary || {},
      totalCount   : collected.count || rows.length
    };

    lastPayload = payload;
    await chrome.storage.local.set({ lastPayload: payload });

    print(
      `수집 완료. 시트로 전송 중입니다...\n\n` +
      `날짜: ${payload.date}\n` +
      `수집 인원: ${rows.length}명`,
      "info"
    );

    const webResult = await postToWebApp(cfg.webAppUrl, payload);

    const s = webResult.summary || {};
    const savedCount = webResult.totalCount || webResult.saved || payload.totalCount || rows.length;

    print(
      `✅ 전송 완료!\n\n` +
      `날짜: ${webResult.date || payload.date}\n` +
      `전송 인원: ${savedCount}명\n\n` +
      `정상: ${s.normal || 0}명  |  입실(지각): ${s.lateCheckin || 0}명\n` +
      `지각·조퇴·외출: ${s.lco || 0}명  |  미입실: ${s.notCheckedIn || 0}명\n` +
      `결석: ${s.absent || 0}명  |  사전연락: ${s.preNotice || 0}명\n` +
      `연락 필요: ${s.contactNeeded || 0}명`,
      "ok"
    );

  } catch (err) {
    print(`❌ 전송 실패\n\n${err.message}`, "err");
  } finally {
    setLoading(false);
  }
});

// ─────────────────────────────────────────────────────
// 마지막 수집 결과 JSON 복사
// ─────────────────────────────────────────────────────

copyBtn.addEventListener("click", async () => {
  if (!lastPayload) {
    const stored = await chrome.storage.local.get(["lastPayload"]);
    if (stored.lastPayload) {
      lastPayload = stored.lastPayload;
    }
  }

  if (!lastPayload) {
    print("복사할 수집 결과가 없습니다. 먼저 데이터 수집을 실행해주세요.", "err");
    return;
  }

  try {
    await navigator.clipboard.writeText(JSON.stringify(lastPayload, null, 2));

    const s = lastPayload.summary || {};
    const rows = Array.isArray(lastPayload.rows) ? lastPayload.rows : [];

    print(
      `📋 클립보드에 복사 완료!\n\n` +
      `날짜: ${lastPayload.date || "-"}\n` +
      `수집 인원: ${rows.length}명\n\n` +
      `정상: ${s.normal || 0}명  |  지각: ${s.late || 0}명\n` +
      `미입실: ${s.notCheckedIn || 0}명  |  결석: ${s.absent || 0}명`,
      "ok"
    );

  } catch (err) {
    print(`❌ 클립보드 복사 실패\n\n${err.message}`, "err");
  }
});
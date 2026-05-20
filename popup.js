// =====================================================
// 출결 싱크 헬퍼 — popup.js  v1.0.0
// =====================================================

// ─── DOM 요소 ─────────────────────────────────────
const setupBtn      = document.getElementById("setupBtn");
const syncBtn       = document.getElementById("syncBtn");
const copyBtn       = document.getElementById("copyBtn");
const resultEl      = document.getElementById("result");
const settingsToggle = document.getElementById("settingsToggle");
const settingsBody  = document.getElementById("settingsBody");
const saveConfigBtn = document.getElementById("saveConfigBtn");
const configStatus  = document.getElementById("configStatus");
const configNotice  = document.getElementById("configNotice");
const setupUrlInput = document.getElementById("setupUrl");
const syncUrlInput  = document.getElementById("syncUrl");
const ssIdInput     = document.getElementById("spreadsheetId");

// ─── 상태 ─────────────────────────────────────────
let lastPayload = null;   // 마지막 수집 데이터 (메모리)
let isLoading   = false;

// ─────────────────────────────────────────────────────
// 초기화: 저장된 설정 불러오기
// ─────────────────────────────────────────────────────

async function loadConfig() {
  const stored = await chrome.storage.local.get(["setupUrl", "syncUrl", "spreadsheetId", "lastPayload"]);

  // config.js 기본값 → storage 저장값 순서로 우선순위
  const setupUrl      = stored.setupUrl      || CONFIG.SETUP_URL      || "";
  const syncUrl       = stored.syncUrl       || CONFIG.SYNC_URL       || "";
  const spreadsheetId = stored.spreadsheetId || CONFIG.SPREADSHEET_ID || "";

  setupUrlInput.value = setupUrl;
  syncUrlInput.value  = syncUrl;
  ssIdInput.value     = spreadsheetId;

  // 마지막 수집 데이터 복원 (팝업 재오픈 시에도 유지)
  if (stored.lastPayload) {
    lastPayload = stored.lastPayload;
  }

  updateConfigNotice(setupUrl, syncUrl, spreadsheetId);
  return { setupUrl, syncUrl, spreadsheetId };
}

function updateConfigNotice(setupUrl, syncUrl, spreadsheetId) {
  const missing = !setupUrl || !syncUrl || !spreadsheetId;
  configNotice.style.display = missing ? "block" : "none";
}

// ─────────────────────────────────────────────────────
// 설정 저장
// ─────────────────────────────────────────────────────

saveConfigBtn.addEventListener("click", async () => {
  const setupUrl      = setupUrlInput.value.trim();
  const syncUrl       = syncUrlInput.value.trim();
  const spreadsheetId = ssIdInput.value.trim();

  // 유효성 검사
  let hasError = false;
  [
    [setupUrlInput,  setupUrl,      "script.google.com"],
    [syncUrlInput,   syncUrl,       "script.google.com"],
  ].forEach(([el, val, keyword]) => {
    if (val && !val.includes(keyword)) {
      el.classList.add("error");
      hasError = true;
    } else {
      el.classList.remove("error");
    }
  });

  if (hasError) {
    showConfigStatus("URL 형식을 확인해주세요. (script.google.com 포함)", false);
    return;
  }

  await chrome.storage.local.set({ setupUrl, syncUrl, spreadsheetId });
  updateConfigNotice(setupUrl, syncUrl, spreadsheetId);
  showConfigStatus("설정이 저장되었습니다.", true);
});

function showConfigStatus(msg, ok) {
  configStatus.textContent = msg;
  configStatus.className   = "config-status " + (ok ? "ok" : "err");
  configStatus.style.display = "block";
  setTimeout(() => { configStatus.style.display = "none"; }, 3000);
}

// ─────────────────────────────────────────────────────
// 설정 패널 토글
// ─────────────────────────────────────────────────────

settingsToggle.addEventListener("click", () => {
  const isOpen = settingsBody.classList.toggle("open");
  settingsToggle.classList.toggle("open", isOpen);
});

// ─────────────────────────────────────────────────────
// 유틸
// ─────────────────────────────────────────────────────

function setLoading(flag) {
  isLoading = flag;
  setupBtn.disabled = flag;
  syncBtn.disabled  = flag;
  copyBtn.disabled  = flag;
}

function print(msg, cls = "") {
  resultEl.textContent = msg;
  resultEl.className   = cls;
}

async function getActiveTab() {
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (!tab?.id) throw new Error("활성 탭을 찾지 못했습니다.");
  return tab;
}

async function getStoredConfig() {
  const stored = await chrome.storage.local.get(["setupUrl", "syncUrl", "spreadsheetId"]);
  return {
    setupUrl      : stored.setupUrl      || CONFIG.SETUP_URL      || "",
    syncUrl       : stored.syncUrl       || CONFIG.SYNC_URL       || "",
    spreadsheetId : stored.spreadsheetId || CONFIG.SPREADSHEET_ID || ""
  };
}

// ─────────────────────────────────────────────────────
// 수집 실행 (content.js 주입 후 실행)
// ─────────────────────────────────────────────────────

async function runCollector() {
  const tab = await getActiveTab();

  await chrome.scripting.executeScript({
    target: { tabId: tab.id },
    files: ["content.js"]
  });

  const results = await chrome.scripting.executeScript({
    target: { tabId: tab.id },
    func: async (cfg) => {
      return await window.__attendanceCollect(cfg);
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

  const result = results?.[0]?.result;
  if (!result)       throw new Error("수집 결과가 없습니다. 백오피스 출결 페이지인지 확인해주세요.");
  if (!result.ok)    throw new Error(result.error || "수집 중 오류가 발생했습니다.");
  return result;
}

async function collectPayload() {
  const result = await runCollector();
  const cfg    = await getStoredConfig();

  const payload = {
    source        : "backoffice-dom",
    collectedAt   : new Date().toISOString(),
    pageUrl       : result.pageUrl,
    date          : result.date,
    totalCount    : result.rows.length,
    summary       : result.summary,
    rows          : result.rows,
    spreadsheetId : cfg.spreadsheetId   // ★ 범용화: 시트 ID 포함
  };

  lastPayload = payload;
  // ★ 데이터 보존: storage에 저장 (팝업 닫혀도 유지)
  await chrome.storage.local.set({ lastPayload: payload });
  return payload;
}

// ─────────────────────────────────────────────────────
// Web App 전송
// ─────────────────────────────────────────────────────

async function postToWebApp(url, payload) {
  if (!url || url.includes("여기에")) {
    throw new Error("Web App URL이 설정되지 않았습니다. ⚙️ 설정에서 URL을 입력해주세요.");
  }

  const res = await fetch(url, {
    method : "POST",
    mode   : "cors",
    headers: { "Content-Type": "text/plain;charset=utf-8" },
    body   : JSON.stringify(payload)
  });

  const text = await res.text();
  let parsed;
  try { parsed = JSON.parse(text); } catch { parsed = { raw: text }; }
  if (!res.ok) throw new Error(`전송 실패: ${res.status}\n${text}`);
  return parsed;
}

// ─────────────────────────────────────────────────────
// ★ 버튼 1: 기초 세팅
// ─────────────────────────────────────────────────────

setupBtn.addEventListener("click", async () => {
  try {
    const cfg = await getStoredConfig();

    if (!cfg.setupUrl) {
      print("⚙️ 설정에서 '초기 세팅 Web App URL'을 먼저 입력해주세요.", "error");
      settingsBody.classList.add("open");
      settingsToggle.classList.add("open");
      return;
    }
    if (!cfg.spreadsheetId) {
      print("⚙️ 설정에서 'Google Sheets ID'를 먼저 입력해주세요.", "error");
      settingsBody.classList.add("open");
      settingsToggle.classList.add("open");
      return;
    }

    // ★ 데이터 보존 안내: 기존 수집 데이터가 있으면 경고
    const hasData = !!lastPayload;
    const confirmMsg = hasData
      ? `기초 세팅을 실행하면 시트의 기존 설정 시트가 초기화됩니다.\n(수집된 출결 데이터는 보존됩니다)\n\n계속 진행하시겠습니까?`
      : `시트 ID: ${cfg.spreadsheetId}\n\n위 시트에 출결 관리 프레임을 생성합니다.\n계속 진행하시겠습니까?`;

    if (!confirm(confirmMsg)) {
      print("기초 세팅이 취소되었습니다.");
      return;
    }

    setLoading(true);
    print("기초 세팅 중...\n시트에 출결 관리 프레임을 생성하고 있습니다.");

    // ★ 세팅 전 현재 lastPayload 백업 (storage에 이미 저장되어 있음)
    const backupPayload = lastPayload;

    const result = await postToWebApp(cfg.setupUrl, {
      spreadsheetId: cfg.spreadsheetId
    });

    // ★ 세팅 후 백업 데이터 복원 (세팅이 lastPayload를 덮어쓰지 않도록)
    if (backupPayload) {
      lastPayload = backupPayload;
      await chrome.storage.local.set({ lastPayload: backupPayload });
    }

    if (result.ok) {
      print(
        `✅ 기초 세팅 완료!\n\n생성된 시트: ${(result.sheets || []).join(", ")}\n\n` +
        `다음 단계:\n1. Google Sheets를 열어 설정 시트에서 과정 정보를 입력하세요.\n` +
        `2. 공휴일, 프로젝트 기간 등을 설정하세요.\n` +
        `3. 이후 "데이터 수집 후 시트로 전송" 버튼을 사용하세요.`,
        "success"
      );
    } else {
      throw new Error(result.error || "세팅 중 오류가 발생했습니다.");
    }

  } catch (e) {
    print(`오류 발생\n${e.message}`, "error");
  } finally {
    setLoading(false);
  }
});

// ─────────────────────────────────────────────────────
// ★ 버튼 2: 데이터 수집 후 시트로 전송
// ─────────────────────────────────────────────────────

syncBtn.addEventListener("click", async () => {
  try {
    const cfg = await getStoredConfig();

    if (!cfg.syncUrl) {
      print("⚙️ 설정에서 '데이터 수집 Web App URL'을 먼저 입력해주세요.", "error");
      settingsBody.classList.add("open");
      settingsToggle.classList.add("open");
      return;
    }
    if (!cfg.spreadsheetId) {
      print("⚙️ 설정에서 'Google Sheets ID'를 먼저 입력해주세요.", "error");
      settingsBody.classList.add("open");
      settingsToggle.classList.add("open");
      return;
    }

    setLoading(true);
    print("출결 데이터를 수집 중입니다...\n(페이지 끝까지 스크롤하며 인원을 파악합니다)");

    const payload = await collectPayload();
    print(`수집 완료: ${payload.totalCount}명\nGoogle Sheets로 전송 중...`);

    const webResult = await postToWebApp(cfg.syncUrl, payload);

    if (webResult.ok) {
      const s = webResult.summary || {};
      print(
        `✅ 전송 완료!\n\n` +
        `날짜: ${webResult.date || payload.date}\n` +
        `전송 인원: ${webResult.saved || payload.totalCount}명\n\n` +
        `정상: ${s.normal || 0}명  |  입실(지각): ${s.lateCheckin || 0}명\n` +
        `지각·조퇴·외출: ${s.lco || 0}명  |  미입실: ${s.notCheckedIn || 0}명\n` +
        `결석: ${s.absent || 0}명  |  사전연락: ${s.preNotice || 0}명\n` +
        `연락 필요: ${s.contactNeeded || 0}명`,
        "success"
      );
    } else {
      throw new Error(webResult.error || "전송 중 오류가 발생했습니다.");
    }

  } catch (e) {
    print(`오류 발생\n${e.message}`, "error");
  } finally {
    setLoading(false);
  }
});

// ─────────────────────────────────────────────────────
// ★ 버튼 3: 수집 결과 JSON 복사
// ─────────────────────────────────────────────────────

copyBtn.addEventListener("click", async () => {
  try {
    setLoading(true);

    // 수집된 데이터가 없으면 먼저 수집
    if (!lastPayload) {
      print("수집된 데이터가 없어 먼저 수집합니다...");
      lastPayload = await collectPayload();
    }

    await navigator.clipboard.writeText(JSON.stringify(lastPayload, null, 2));

    const s = lastPayload.summary || {};
    print(
      `📋 클립보드에 복사 완료!\n\n` +
      `날짜: ${lastPayload.date}\n` +
      `수집 인원: ${lastPayload.totalCount}명\n\n` +
      `정상: ${s.normal || 0}명  |  지각: ${s.late || 0}명\n` +
      `미입실: ${s.notCheckedIn || 0}명  |  결석: ${s.absent || 0}명`,
      "success"
    );

  } catch (e) {
    print(`오류 발생\n${e.message}`, "error");
  } finally {
    setLoading(false);
  }
});

// ─────────────────────────────────────────────────────
// 시작 시 설정 불러오기
// ─────────────────────────────────────────────────────

loadConfig().then(cfg => {
  // 설정이 하나라도 비어있으면 설정 패널 자동 열기
  if (!cfg.setupUrl || !cfg.syncUrl || !cfg.spreadsheetId) {
    settingsBody.classList.add("open");
    settingsToggle.classList.add("open");
  }
});
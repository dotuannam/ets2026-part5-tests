(() => {
  const STORAGE_KEY_RESULTS = "ets2026_part5_results_v1";
  const STORAGE_KEY_SYNC_URL = "ets2026_part5_apps_script_url";
  const STORAGE_KEY_UNLOCKED = "ets2026_part5_unlocked_cache_v1";
  const STORAGE_KEY_STUDENT_SESSION = "ets2026_part5_student_session_v1";

  const TOTAL = window.APP_CONFIG.TOTAL_QUESTIONS_PER_TEST || 30;
  const Q_START = window.APP_CONFIG.QUESTION_START || 101;
  const Q_END = window.APP_CONFIG.QUESTION_END || 130;
  const SHEET_NAME = window.APP_CONFIG.SHEET_NAME || "ETS2026_Part 5_Tests 1-5";
  const CONFIG_KEY = window.APP_CONFIG.CONFIG_KEY || "ets2026_part5_unlocked_tests";
  const EF = window.ToeicExamFeatures;

  const SHARED_GAS_V3_CODE = `// Google Apps Script Web App v4.1 — Dùng chung cho toàn bộ 4 trang Mini Test TOEIC
// Cập nhật: Deploy -> Manage deployments -> Edit (biểu tượng cây bút) -> Version: New version -> Deploy

const DEFAULT_SHEET_NAME = "650_Mini test Part 7 Đơn_ 29Qs";
const CONFIG_SHEET_NAME = "_AppConfig";
const PASSCODE_SALT = "toeic-admin-v4:";
const DEFAULT_PASSCODE_SHA256 = "b82fa24a24dd2ee388a17b259f398bffb9e5c3ce62923c0512e0df2d077d4bc7";

function jsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}

function sha256Hex(input) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, input, Utilities.Charset.UTF_8);
  let hex = "";
  for (let i = 0; i < digest.length; i++) hex += ("0" + (digest[i] & 0xff).toString(16)).slice(-2);
  return hex;
}

function isValidAdminPasscode(candidate) {
  const val = String(candidate || "").trim();
  if (!val) return false;
  const customProp = PropertiesService.getScriptProperties().getProperty("ADMIN_PASSCODE");
  if (customProp) return val === String(customProp).trim();
  return sha256Hex(PASSCODE_SALT + val) === DEFAULT_PASSCODE_SHA256;
}

function getOrCreateSheet(sheetName, hasTestCol) {
  const targetName = String(sheetName || DEFAULT_SHEET_NAME).trim() || DEFAULT_SHEET_NAME;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(targetName);
  if (!sheet) sheet = ss.insertSheet(targetName);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(hasTestCol
      ? ["ID", "Timestamp", "Name", "Score", "Total", "Percentage", "Test"]
      : ["ID", "Timestamp", "Name", "Score", "Total", "Percentage"]);
  }
  return sheet;
}

function getConfigSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG_SHEET_NAME);
    sheet.appendRow(["Key", "Value", "UpdatedAt"]);
  }
  return sheet;
}

function readConfigValue(key) {
  const rows = getConfigSheet().getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(key)) {
      try { return JSON.parse(rows[i][1]); } catch (err) { return rows[i][1]; }
    }
  }
  return null;
}

function writeConfigValue(key, value) {
  const sheet = getConfigSheet();
  const rows = sheet.getDataRange().getValues();
  const serialized = JSON.stringify(value);
  const now = new Date().toISOString();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(key)) {
      sheet.getRange(i + 1, 2, 1, 2).setValues([[serialized, now]]);
      return;
    }
  }
  sheet.appendRow([String(key), serialized, now]);
}

function sheetHasTestColumn(sheet) {
  if (sheet.getLastRow() === 0) return false;
  const headers = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
  return headers.map(function (h) { return String(h).trim().toLowerCase(); }).indexOf("test") !== -1;
}

function normalizeTimestamp(ts) {
  return (ts instanceof Date) ? ts.toISOString() : String(ts || "");
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : "";
  if (action === "getConfig") {
    const key = (e && e.parameter && e.parameter.key) ? String(e.parameter.key) : "";
    return jsonResponse({ status: "ok", multiTab: true, configSupported: true, key: key, value: readConfigValue(key) });
  }
  const providedPass = (e && e.parameter && e.parameter.passcode) ? e.parameter.passcode : "";
  if (!isValidAdminPasscode(providedPass)) {
    return jsonResponse({ status: "unauthorized", message: "Invalid passcode" });
  }
  const requestedSheet = (e && e.parameter && e.parameter.sheet) ? String(e.parameter.sheet).trim() : DEFAULT_SHEET_NAME;
  if (requestedSheet === CONFIG_SHEET_NAME) return jsonResponse({ status: "error", message: "Reserved sheet name" });
  const sheet = getOrCreateSheet(requestedSheet, false);
  const hasTest = sheetHasTestColumn(sheet);
  const rows = sheet.getDataRange().getValues();
  const results = [];
  for (let i = 1; i < rows.length; i++) {
    const [id, timestamp, name, score, total, percentage, testCol] = rows[i];
    if (!name) continue;
    const item = { id: String(id), timestamp: normalizeTimestamp(timestamp), name: String(name), score: Number(score), total: Number(total), percentage: Number(percentage), sheet: sheet.getName(), source: "Cloud" };
    if (hasTest && testCol) item.testTitle = String(testCol);
    results.push(item);
  }
  return jsonResponse({ status: "ok", multiTab: true, configSupported: true, sheet: sheet.getName(), results: results.reverse() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const data = JSON.parse(e.postData.contents);
    if (data.action === "setConfig") {
      if (!isValidAdminPasscode(data.passcode)) return jsonResponse({ status: "unauthorized", message: "Invalid passcode" });
      writeConfigValue(data.key, data.value);
      return jsonResponse({ status: "ok", multiTab: true, configSupported: true, key: data.key, value: data.value });
    }
    const targetSheet = String(data.sheet || (e && e.parameter && e.parameter.sheet) || DEFAULT_SHEET_NAME).trim() || DEFAULT_SHEET_NAME;
    if (targetSheet === CONFIG_SHEET_NAME) return jsonResponse({ status: "error", message: "Reserved sheet name" });
    const sheet = getOrCreateSheet(targetSheet, Boolean(data.testTitle));
    const rowBase = [data.id || Utilities.getUuid(), data.timestamp || new Date().toISOString(), data.name || "Unknown", Number(data.score || 0), Number(data.total || 0), Number(data.percentage || 0)];
    if (sheetHasTestColumn(sheet)) rowBase.push(data.testTitle || "Test 1");
    sheet.appendRow(rowBase);
    return jsonResponse({ status: "ok", multiTab: true, configSupported: true, sheet: sheet.getName() });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.message });
  } finally {
    lock.releaseLock();
  }
}`;

  const testsList = window.ALL_TESTS || [];
  const testsById = {};
  const adminTitleByAnyLabel = {};
  testsList.forEach((t) => {
    testsById[t.id] = t;
    const adm = t.adminTitle || t.title;
    adminTitleByAnyLabel[t.id.toLowerCase()] = adm;
    adminTitleByAnyLabel[t.title.toLowerCase()] = adm;
    adminTitleByAnyLabel[adm.toLowerCase()] = adm;
  });

  function getAdminTestLabel(testObj) {
    if (!testObj) return "Test 1";
    return testObj.adminTitle || testObj.title || "Test 1";
  }

  function normalizeAdminTestLabel(rawLabel, fallbackId) {
    if (fallbackId && testsById[fallbackId]) {
      return getAdminTestLabel(testsById[fallbackId]);
    }
    const key = String(rawLabel || "").trim().toLowerCase();
    if (key && adminTitleByAnyLabel[key]) {
      return adminTitleByAnyLabel[key];
    }
    return String(rawLabel || "Test 1");
  }

  let studentName = "";
  let currentTestId = "test1";
  // Strictly default to ONLY ["test1"] unlocked until Cloud / Admin says otherwise
  let unlockedTestIds = new Set(["test1"]);
  // Per-test answers & submissions in current browser session
  const answersByTest = {};
  const submissionsByTest = {};
  testsList.forEach((t) => {
    answersByTest[t.id] = {};
    submissionsByTest[t.id] = null;
  });

  let adminUnlocked = false;
  // Held strictly in private closure memory after server verification; never stored in frontend config or Web Storage
  let adminSessionPasscode = "";
  let cachedResults = [];
  let cloudConfigSupported = true;

  // DOM elements
  const nameModal = document.getElementById("nameModal");
  const nameForm = document.getElementById("nameForm");
  const studentNameInput = document.getElementById("studentNameInput");
  const nameError = document.getElementById("nameError");
  const modalAdminBtn = document.getElementById("modalAdminBtn");
  const studentBadge = document.getElementById("studentBadge");
  const studentNameDisplay = document.getElementById("studentNameDisplay");
  const changeStudentBtn = document.getElementById("changeStudentBtn");

  const tabTestBtn = document.getElementById("tabTestBtn");
  const tabAdminBtn = document.getElementById("tabAdminBtn");
  const testTab = document.getElementById("testTab");
  const adminTab = document.getElementById("adminTab");

  const testSelectorBar = document.getElementById("testSelectorBar");
  const refreshUnlockStudentBtn = document.getElementById("refreshUnlockStudentBtn");
  const lockedToast = document.getElementById("lockedToast");
  const activeTestBadge = document.getElementById("activeTestBadge");
  const submitTestLabel = document.getElementById("submitTestLabel");

  const directionsCard = document.getElementById("directionsCard");
  const questionsContainer = document.getElementById("questionsContainer");
  const questionNavPills = document.getElementById("questionNavPills");
  const answeredCountEl = document.getElementById("answeredCount");
  const answeredCountBottomEl = document.getElementById("answeredCountBottom");
  const progressFill = document.getElementById("progressFill");
  const cloudStatusBadge = document.getElementById("cloudStatusBadge");

  const submitTestBtn = document.getElementById("submitTestBtn");
  const submitBar = document.getElementById("submitBar");
  const resultBanner = document.getElementById("resultBanner");
  const resultTestTitle = document.getElementById("resultTestTitle");
  const resultTestName = document.getElementById("resultTestName");
  const finalScoreEl = document.getElementById("finalScore");
  const finalTotalEl = document.getElementById("finalTotal");
  const finalPercentEl = document.getElementById("finalPercent");
  const finalRightCountEl = document.getElementById("finalRightCount");
  const finalWrongCountEl = document.getElementById("finalWrongCount");
  const resultStudentNameEl = document.getElementById("resultStudentName");
  const saveStatusTextEl = document.getElementById("saveStatusText");
  const retakeBtn = document.getElementById("retakeBtn");

  // Admin DOM
  const adminLockCard = document.getElementById("adminLockCard");
  const adminDashboard = document.getElementById("adminDashboard");
  const adminPasscodeForm = document.getElementById("adminPasscodeForm");
  const adminPasscodeInput = document.getElementById("adminPasscodeInput");
  const passcodeError = document.getElementById("passcodeError");
  const lockAdminBtn = document.getElementById("lockAdminBtn");

  const adminUnlockGrid = document.getElementById("adminUnlockGrid");
  const unlockNextBtn = document.getElementById("unlockNextBtn");
  const resetToTest1Btn = document.getElementById("resetToTest1Btn");
  const unlockSyncStatus = document.getElementById("unlockSyncStatus");
  const configUpgradeNotice = document.getElementById("configUpgradeNotice");

  const refreshResultsBtn = document.getElementById("refreshResultsBtn");
  const exportCsvBtn = document.getElementById("exportCsvBtn");
  const clearLocalBtn = document.getElementById("clearLocalBtn");
  const adminTestFilter = document.getElementById("adminTestFilter");
  const adminSearchInput = document.getElementById("adminSearchInput");
  const resultsTableBody = document.getElementById("resultsTableBody");
  const statTotalCount = document.getElementById("statTotalCount");
  const statAvgScore = document.getElementById("statAvgScore");
  const statMaxScore = document.getElementById("statMaxScore");
  const appsScriptUrlInput = document.getElementById("appsScriptUrlInput");
  const saveSyncUrlBtn = document.getElementById("saveSyncUrlBtn");
  const copyGasCodeBtn = document.getElementById("copyGasCodeBtn");
  const syncSaveMsg = document.getElementById("syncSaveMsg");
  const targetSheetLabel = document.getElementById("targetSheetLabel");
  const syncSheetCode = document.getElementById("syncSheetCode");

  if (targetSheetLabel) targetSheetLabel.textContent = SHEET_NAME;
  if (syncSheetCode) syncSheetCode.textContent = SHEET_NAME;

  function getAppsScriptUrl() {
    return localStorage.getItem(STORAGE_KEY_SYNC_URL) || window.APP_CONFIG.APPS_SCRIPT_URL || "";
  }

  function buildSheetSyncUrl(baseUrl) {
    if (!baseUrl) return "";
    const sep = baseUrl.includes("?") ? "&" : "?";
    return `${baseUrl}${sep}sheet=${encodeURIComponent(SHEET_NAME)}`;
  }

  function buildGetConfigUrl(baseUrl) {
    if (!baseUrl) return "";
    const sep = baseUrl.includes("?") ? "&" : "?";
    return `${baseUrl}${sep}action=getConfig&key=${encodeURIComponent(CONFIG_KEY)}&_t=${Date.now()}`;
  }

  function loadCachedUnlocked() {
    try {
      const raw = JSON.parse(localStorage.getItem(STORAGE_KEY_UNLOCKED) || "null");
      if (Array.isArray(raw) && raw.length > 0) {
        const valid = raw.filter((id) => Boolean(testsById[id]));
        if (!valid.includes("test1")) valid.unshift("test1");
        unlockedTestIds = new Set(valid);
      }
    } catch {
      unlockedTestIds = new Set(["test1"]);
    }
  }

  function persistCachedUnlocked() {
    localStorage.setItem(STORAGE_KEY_UNLOCKED, JSON.stringify(Array.from(unlockedTestIds)));
  }

  async function fetchCloudUnlockedConfig() {
    const baseUrl = getAppsScriptUrl();
    if (!baseUrl) return false;
    try {
      const res = await fetch(buildGetConfigUrl(baseUrl));
      const data = await res.json();
      if (data && data.configSupported) {
        cloudConfigSupported = true;
        if (configUpgradeNotice) configUpgradeNotice.classList.add("hidden");
        if (Array.isArray(data.value) && data.value.length > 0) {
          const valid = data.value.filter((id) => Boolean(testsById[id]));
          if (!valid.includes("test1")) valid.unshift("test1");
          unlockedTestIds = new Set(valid);
          persistCachedUnlocked();
        } else {
          // Default on cloud not set yet -> strictly Test 1 only
          unlockedTestIds = new Set(["test1"]);
          persistCachedUnlocked();
        }
        // If student was viewing a test that Admin just locked, return them to Test 1
        if (!unlockedTestIds.has(currentTestId)) {
          currentTestId = "test1";
          saveStudentSession();
          renderCurrentTest();
        }
        renderTestSelector();
        if (adminUnlocked) renderAdminUnlockManager();
        if (EF && EF.loadCloudGradingModes) EF.loadCloudGradingModes();
        return true;
      } else {
        // Apps Script is still running v2 without configSupported
        cloudConfigSupported = false;
        if (configUpgradeNotice && adminUnlocked) configUpgradeNotice.classList.remove("hidden");
      }
    } catch {
      // Offline or network error -> keep cached state
    }
    return false;
  }

  async function saveUnlockedConfigToCloud(newUnlockedArray) {
    const valid = newUnlockedArray.filter((id) => Boolean(testsById[id]));
    if (!valid.includes("test1")) valid.unshift("test1");

    unlockedTestIds = new Set(valid);
    persistCachedUnlocked();
    if (!unlockedTestIds.has(currentTestId)) {
      currentTestId = "test1";
      renderCurrentTest();
    }
    renderTestSelector();
    renderAdminUnlockManager();

    const baseUrl = getAppsScriptUrl();
    if (!baseUrl) {
      unlockSyncStatus.textContent = "Đã lưu trạng thái mở khóa trên trình duyệt này (chưa cấu hình URL Google Sheets).";
      return;
    }

    unlockSyncStatus.textContent = "Đang đồng bộ trạng thái mở khóa lên Google Sheets cho toàn bộ học viên...";
    try {
      const res = await fetch(baseUrl, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify({
          action: "setConfig",
          passcode: adminSessionPasscode,
          key: CONFIG_KEY,
          value: Array.from(unlockedTestIds)
        })
      });
      const respData = await res.json().catch(() => null);
      if (respData && respData.status === "unauthorized") {
        lockAdminBtn.click();
        return;
      }

      // Verify roundtrip via GET
      const verified = await fetchCloudUnlockedConfig();
      if (verified && cloudConfigSupported) {
        const names = testsList.filter((t) => unlockedTestIds.has(t.id)).map((t) => getAdminTestLabel(t)).join(", ");
        unlockSyncStatus.textContent = `✓ Đã đồng bộ lên Google Sheets! Các đề đang mở: ${names}.`;
      } else {
        unlockSyncStatus.textContent = "Đã lưu cục bộ. Lưu ý: Hãy cập nhật mã Code.gs mới nhất trên Apps Script để đồng bộ mở khóa sang máy học viên.";
        if (configUpgradeNotice) configUpgradeNotice.classList.remove("hidden");
      }
    } catch {
      unlockSyncStatus.textContent = "Đã lưu cục bộ (không thể kết nối Google Sheets).";
    }
  }

  function getLocalResults() {
    try {
      return JSON.parse(localStorage.getItem(STORAGE_KEY_RESULTS) || "[]");
    } catch {
      return [];
    }
  }

  function saveLocalResult(entry) {
    const existing = getLocalResults();
    existing.unshift(entry);
    localStorage.setItem(STORAGE_KEY_RESULTS, JSON.stringify(existing));
  }

  function markLocalEntrySynced(id) {
    const list = getLocalResults();
    let changed = false;
    list.forEach((item) => {
      if (item.id === id) {
        item.source = "Cloud";
        changed = true;
      }
    });
    if (changed) localStorage.setItem(STORAGE_KEY_RESULTS, JSON.stringify(list));
  }

  function sanitizeCsvCell(val) {
    let s = String(val ?? "").replace(/"/g, '""');
    if (/^[=+\-@\t\r]/.test(s)) s = "'" + s;
    return `"${s}"`;
  }

  // Persist & restore student's submitted work automatically across reloads / test switches
  function saveStudentSession() {
    try {
      const submittedTests = {};
      testsList.forEach((t) => {
        if (submissionsByTest[t.id]) {
          submittedTests[t.id] = submissionsByTest[t.id];
        }
      });
      const payload = {
        studentName,
        currentTestId,
        submittedTests,
        updatedAt: new Date().toISOString()
      };
      localStorage.setItem(STORAGE_KEY_STUDENT_SESSION, JSON.stringify(payload));
    } catch {
      // Ignore storage quota errors
    }
  }

  function loadStudentSession() {
    try {
      const raw = JSON.parse(localStorage.getItem(STORAGE_KEY_STUDENT_SESSION) || "null");
      if (!raw || typeof raw !== "object") return;
      if (typeof raw.studentName === "string" && raw.studentName.trim().length >= 2) {
        studentName = raw.studentName.trim();
        if (EF) EF.ensureStudent(studentName);
        studentNameDisplay.textContent = studentName;
        studentBadge.classList.remove("hidden");
        nameModal.classList.add("hidden");
      }
      if (raw.submittedTests && typeof raw.submittedTests === "object") {
        testsList.forEach((t) => {
          const savedSub = raw.submittedTests[t.id];
          if (savedSub && typeof savedSub === "object") {
            submissionsByTest[t.id] = savedSub;
            answersByTest[t.id] = { ...(savedSub.selectedAnswers || {}) };
          }
        });
      }
      if (raw.currentTestId && testsById[raw.currentTestId] && unlockedTestIds.has(raw.currentTestId)) {
        currentTestId = raw.currentTestId;
      }
    } catch {
      // Ignore malformed session data
    }
  }

  // Tab switching
  function switchTab(tab) {
    const isTest = tab === "test";
    tabTestBtn.classList.toggle("active", isTest);
    tabAdminBtn.classList.toggle("active", !isTest);
    testTab.classList.toggle("hidden", !isTest);
    adminTab.classList.toggle("hidden", isTest);

    if (!isTest) {
      nameModal.classList.add("hidden");
      if (adminUnlocked) {
        renderAdminUnlockManager();
        fetchCloudUnlockedConfig();
        loadAdminResults();
      }
    } else {
      fetchCloudUnlockedConfig();
      if (!studentName) {
        nameModal.classList.remove("hidden");
      }
    }
  }

  tabTestBtn.addEventListener("click", () => switchTab("test"));
  tabAdminBtn.addEventListener("click", () => switchTab("admin"));
  if (modalAdminBtn) modalAdminBtn.addEventListener("click", () => switchTab("admin"));

  // Name Modal
  nameForm.addEventListener("submit", (e) => {
    e.preventDefault();
    const val = studentNameInput.value.trim();
    if (val.length < 2) {
      nameError.classList.remove("hidden");
      return;
    }
    nameError.classList.add("hidden");
    const prevName = studentName;
    studentName = val;
    if (EF) EF.ensureStudent(val);
    if (prevName && prevName.toLowerCase() !== val.toLowerCase()) {
      // Switching to a different student starts a fresh working session (Admin history in STORAGE_KEY_RESULTS is preserved)
      testsList.forEach((t) => {
        answersByTest[t.id] = {};
        submissionsByTest[t.id] = null;
      });
      currentTestId = "test1";
    }
    studentNameDisplay.textContent = studentName;
    studentBadge.classList.remove("hidden");
    nameModal.classList.add("hidden");
    saveStudentSession();
    renderTestSelector();
    renderCurrentTest();
  });

  if (changeStudentBtn) {
    changeStudentBtn.addEventListener("click", () => {
      studentNameInput.value = studentName;
      nameError.classList.add("hidden");
      nameModal.classList.remove("hidden");
      setTimeout(() => {
        studentNameInput.focus();
        studentNameInput.select();
      }, 30);
    });
  }

  let toastTimer = null;
  function showLockedMessage(msg) {
    lockedToast.textContent = msg;
    lockedToast.classList.remove("hidden");
    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      lockedToast.classList.add("hidden");
    }, 4000);
  }

  // Render Test Selector (Test 1 -> Test 5)
  function renderTestSelector() {
    testSelectorBar.innerHTML = "";
    testsList.forEach((t) => {
      const isUnlocked = unlockedTestIds.has(t.id);
      const isActive = t.id === currentTestId;
      const sub = submissionsByTest[t.id];

      const btn = document.createElement("button");
      btn.type = "button";
      btn.id = `select-${t.id}`;
      btn.className = `test-chip${isActive ? " active" : ""}${!isUnlocked ? " locked" : ""}`;

      const icon = isUnlocked ? "" : "🔒 ";
      let html = `<span>${icon}${escapeHtml(t.title)}</span>`;
      if (sub) {
        html += `<span class="test-chip-done">✓ ${sub.score}/${sub.total}</span>`;
      }
      btn.innerHTML = html;

      btn.addEventListener("click", async () => {
        if (!unlockedTestIds.has(t.id)) {
          // Re-check cloud config in case teacher just unlocked it!
          btn.disabled = true;
          await fetchCloudUnlockedConfig();
          btn.disabled = false;
          if (!unlockedTestIds.has(t.id)) {
            showLockedMessage(`🔒 ${t.title} hiện đang khóa. Vui lòng hoàn thành đề đang mở và đợi giảng viên mở khóa ${t.title}.`);
            return;
          }
        }
        lockedToast.classList.add("hidden");
        if (currentTestId !== t.id) {
          currentTestId = t.id;
          saveStudentSession();
          renderTestSelector();
          renderCurrentTest();
          window.scrollTo({ top: 0, behavior: "smooth" });
        }
      });

      testSelectorBar.appendChild(btn);
    });
  }

  refreshUnlockStudentBtn.addEventListener("click", async () => {
    refreshUnlockStudentBtn.textContent = "Đang kiểm tra...";
    await fetchCloudUnlockedConfig();
    refreshUnlockStudentBtn.textContent = "✓ Đã cập nhật";
    setTimeout(() => {
      refreshUnlockStudentBtn.textContent = "↻ Cập nhật trạng thái đề";
    }, 1800);
  });

  // Render Directions
  function renderDirections() {
    const meta = window.TEST_META;
    if (!meta || !directionsCard) return;

    const introHtml = (meta.readingIntro || [])
      .map((p) => `<p class="directions-intro">${escapeHtml(p)}</p>`)
      .join("");

    directionsCard.innerHTML = `
      <h2 class="directions-section-title">${escapeHtml(meta.sectionTitle || "READING TEST")}</h2>
      ${introHtml}
      <hr class="directions-divider" />
      <h3 class="directions-part-title">${escapeHtml(meta.partTitle || "PART 5")}</h3>
      <p class="directions-text">${escapeHtml(meta.directions || "")}</p>
    `;
  }

  // Render active test questions & state
  function renderCurrentTest() {
    const test = testsById[currentTestId];
    if (!test) return;

    const currentAnswers = answersByTest[currentTestId] || {};
    const sub = submissionsByTest[currentTestId];
    const isSubmitted = Boolean(sub);

    activeTestBadge.textContent = test.title;
    submitTestLabel.textContent = test.title;

    renderDirections();
    questionsContainer.innerHTML = "";
    questionNavPills.innerHTML = "";

    test.questions.forEach((q) => {
      // Quick-jump pill
      const pill = document.createElement("button");
      pill.type = "button";
      pill.className = "q-pill";
      pill.id = `pill-${q.id}`;
      pill.textContent = q.id;
      pill.addEventListener("click", () => {
        document.getElementById(`question-${q.id}`).scrollIntoView({ behavior: "smooth", block: "center" });
      });
      questionNavPills.appendChild(pill);

      // Question card
      const card = document.createElement("article");
      card.className = "question-card";
      card.id = `question-${q.id}`;

      const promptEl = document.createElement("div");
      promptEl.className = "question-prompt";
      promptEl.innerHTML = `<span class="question-num">${q.id}.</span> ${escapeHtml(q.q)}`;
      card.appendChild(promptEl);

      const optionsList = document.createElement("div");
      optionsList.className = "options-list";

      ["A", "B", "C", "D"].forEach((letter, idx) => {
        const optLabel = document.createElement("label");
        optLabel.className = `option-label${isSubmitted ? " locked" : ""}`;
        optLabel.id = `opt-${q.id}-${letter}`;

        const radio = document.createElement("input");
        radio.type = "radio";
        radio.name = `q_${currentTestId}_${q.id}`;
        radio.value = letter;
        radio.checked = currentAnswers[q.id] === letter;
        radio.disabled = isSubmitted;
        radio.addEventListener("change", () => {
          if (submissionsByTest[currentTestId]) return;
          answersByTest[currentTestId][q.id] = letter;
          updateProgress();
        });

        const textSpan = document.createElement("span");
        textSpan.textContent = `(${letter}) ${q.options[idx]}`;

        optLabel.appendChild(radio);
        optLabel.appendChild(textSpan);
        optionsList.appendChild(optLabel);
      });

      const feedbackEl = document.createElement("div");
      feedbackEl.className = "question-feedback hidden";
      feedbackEl.id = `feedback-${q.id}`;

      card.appendChild(optionsList);
      card.appendChild(feedbackEl);
      questionsContainer.appendChild(card);
    });

    if (isSubmitted) {
      const wrongCount = (sub.total || TOTAL) - sub.score;
      resultTestTitle.textContent = `KẾT QUẢ ${test.title.toUpperCase()}`;
      resultTestName.textContent = test.title;
      finalScoreEl.textContent = sub.score;
      finalTotalEl.textContent = sub.total;
      finalPercentEl.textContent = `${sub.percentage}%`;
      if (finalRightCountEl) finalRightCountEl.textContent = sub.score;
      if (finalWrongCountEl) finalWrongCountEl.textContent = wrongCount;
      resultStudentNameEl.textContent = sub.name;
      saveStatusTextEl.textContent = sub.saveStatus || "Đã tự động lưu bài làm trên trình duyệt.";
      cloudStatusBadge.textContent = "Đã nộp bài";
      resultBanner.classList.remove("hidden");
      submitBar.classList.add("hidden");
      updateProgress();
      applyRightWrongOnlyUI(test, currentAnswers);
    } else {
      resultBanner.classList.add("hidden");
      submitBar.classList.remove("hidden");
      cloudStatusBadge.textContent = "Sẵn sàng";
      updateProgress();
    }
    refreshStartGate();
  }

  function refreshStartGate() {
    if (!EF) return;
    const test = testsById[currentTestId];
    const isSubmitted = Boolean(submissionsByTest[currentTestId]);
    const label = test ? test.title : currentTestId;
    EF.syncStartGate({
      isActiveOrDone: isSubmitted || EF.isStarted(currentTestId),
      badge: `ETS 2026 PART 5 • ${label.toUpperCase()}`,
      title: `Sẵn sàng làm ${label}`,
      subtitle: `${label} gồm 30 câu hỏi (Câu 101–130). Nhấn Bắt đầu làm bài để mở đề và bắt đầu tính thời gian làm bài.`,
      chips: [`Học viên: ${studentName || "Chưa nhập"}`, label, "30 câu (101–130)"],
      buttonText: `▶ Bắt đầu làm bài (${label})`,
      onStart: () => {
        EF.startTimer(currentTestId);
        refreshStartGate();
        window.scrollTo({ top: 0, behavior: "smooth" });
      }
    });
  }

  // Applies grading UI according to cloud grading mode (show_answers | right_wrong_only | score_only)
  function applyRightWrongOnlyUI(test, chosenAnswers) {
    const mode = EF && EF.getGradingMode ? EF.getGradingMode(test.id) : "right_wrong_only";
    test.questions.forEach((q) => {
      const chosen = chosenAnswers[q.id] || null;
      const isRight = Boolean(chosen && chosen === q.a);

      document.querySelectorAll(`input[name="q_${test.id}_${q.id}"]`).forEach((inp) => {
        inp.disabled = true;
      });
      ["A", "B", "C", "D"].forEach((letter) => {
        const lbl = document.getElementById(`opt-${q.id}-${letter}`);
        if (lbl) {
          lbl.classList.add("locked");
          lbl.classList.remove("chosen-correct", "chosen-wrong", "correct-answer", "wrong-selected");
        }
      });

      const card = document.getElementById(`question-${q.id}`);
      if (card) card.classList.remove("is-correct", "is-wrong");

      const pill = document.getElementById(`pill-${q.id}`);
      if (pill) pill.classList.remove("answered", "correct", "wrong");

      const fb = document.getElementById(`feedback-${q.id}`);
      if (mode === "score_only") {
        if (pill) pill.classList.toggle("answered", Boolean(chosen));
        if (fb) {
          fb.textContent = "";
          fb.classList.add("hidden");
        }
        return;
      }

      if (card) card.classList.add(isRight ? "is-correct" : "is-wrong");
      if (pill) pill.classList.add(isRight ? "correct" : "wrong");

      if (mode === "show_answers") {
        const correctLbl = document.getElementById(`opt-${q.id}-${q.a}`);
        if (correctLbl) correctLbl.classList.add("correct-answer");
        if (!isRight && chosen) {
          const wrongLbl = document.getElementById(`opt-${q.id}-${chosen}`);
          if (wrongLbl) wrongLbl.classList.add("wrong-selected");
        }
        if (fb) {
          fb.classList.remove("hidden");
          fb.textContent = isRight
            ? `✓ Chính xác (${q.a})`
            : chosen
              ? `✗ Bạn chọn (${chosen}) — Đáp án đúng: (${q.a})`
              : `✗ Chưa chọn — Đáp án đúng: (${q.a})`;
        }
      } else {
        if (chosen) {
          const chosenLbl = document.getElementById(`opt-${q.id}-${chosen}`);
          if (chosenLbl) {
            chosenLbl.classList.add(isRight ? "chosen-correct" : "chosen-wrong");
          }
        }
        if (fb) {
          fb.classList.remove("hidden");
          fb.textContent = isRight
            ? `✓ Đúng — Bạn chọn (${chosen})`
            : chosen
              ? `✗ Sai — Bạn chọn (${chosen})`
              : "✗ Sai — Chưa chọn đáp án";
        }
      }
    });

    const noteEl = document.querySelector("#resultBanner .muted-note");
    if (noteEl) {
      noteEl.textContent =
        mode === "score_only"
          ? "Chế độ hiện tại chỉ hiển thị tổng điểm bài làm."
          : mode === "show_answers"
            ? "Kéo xuống để đối chiếu đáp án chi tiết: câu đúng tô xanh, câu sai tô đỏ kèm đáp án đúng."
            : "Kéo xuống để xem câu Đúng/Sai (đáp án đúng được bảo mật không hiển thị).";
    }
  }

  function updateProgress() {
    const currentAnswers = answersByTest[currentTestId] || {};
    const isSubmitted = Boolean(submissionsByTest[currentTestId]);
    const count = Object.keys(currentAnswers).length;
    answeredCountEl.textContent = count;
    answeredCountBottomEl.textContent = count;
    progressFill.style.width = `${Math.round((count / TOTAL) * 100)}%`;

    if (isSubmitted) return;
    for (let num = Q_START; num <= Q_END; num++) {
      const pill = document.getElementById(`pill-${num}`);
      if (pill) {
        pill.classList.toggle("answered", Boolean(currentAnswers[num]));
      }
    }
  }

  // Submit & Grade (Shows total right/wrong + per-question right/wrong status; hides correct answers; auto-saves submission)
  submitTestBtn.addEventListener("click", async () => {
    if (!studentName) {
      nameModal.classList.remove("hidden");
      return;
    }
    if (!unlockedTestIds.has(currentTestId)) {
      showLockedMessage("Đề thi này hiện đang khóa.");
      return;
    }
    if (submissionsByTest[currentTestId]) return;

    const test = testsById[currentTestId];
    const currentAnswers = { ...(answersByTest[currentTestId] || {}) };
    const answered = Object.keys(currentAnswers).length;

    if (answered < TOTAL) {
      const ok = confirm(`Bạn mới trả lời ${answered}/${TOTAL} câu của ${test.title}. Bạn vẫn muốn nộp bài chứ?`);
      if (!ok) return;
    }

    let score = 0;
    test.questions.forEach((q) => {
      const chosen = currentAnswers[q.id] || null;
      if (chosen && chosen === q.a) {
        score++;
      }
    });

    applyRightWrongOnlyUI(test, currentAnswers);

    const submittedTestId = currentTestId;
    const durationSeconds = EF ? EF.getElapsedSeconds(submittedTestId) : 0;
    const durationFormatted = EF ? EF.formatDuration(durationSeconds) : "";
    if (EF) EF.clearTimer(submittedTestId);

    const questionDetails = EF ? EF.buildQuestionDetails(test.questions, currentAnswers) : [];

    const wrongCount = TOTAL - score;
    const percentage = Math.round((score / TOTAL) * 100);
    const entry = {
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      testId: test.id,
      studentTestTitle: test.title,
      testTitle: getAdminTestLabel(test),
      name: studentName,
      score,
      wrongCount,
      total: TOTAL,
      percentage,
      durationSeconds,
      durationFormatted,
      sheet: SHEET_NAME,
      timestamp: new Date().toISOString(),
      source: "Local"
    };

    submissionsByTest[submittedTestId] = {
      ...entry,
      selectedAnswers: currentAnswers,
      saveStatus: "Đã tự động lưu bài làm • Đang đồng bộ Google Sheets..."
    };

    saveLocalResult(entry);
    saveStudentSession();
    renderTestSelector();

    // Display score banner
    resultTestTitle.textContent = `KẾT QUẢ ${test.title.toUpperCase()}`;
    resultTestName.textContent = test.title;
    finalScoreEl.textContent = score;
    finalTotalEl.textContent = TOTAL;
    finalPercentEl.textContent = `${percentage}%`;
    if (finalRightCountEl) finalRightCountEl.textContent = score;
    if (finalWrongCountEl) finalWrongCountEl.textContent = wrongCount;
    resultStudentNameEl.textContent = studentName;
    saveStatusTextEl.textContent = submissionsByTest[submittedTestId].saveStatus;
    resultBanner.classList.remove("hidden");
    submitBar.classList.add("hidden");
    window.scrollTo({ top: 0, behavior: "smooth" });

    // Sync to Google Sheets
    const baseUrl = getAppsScriptUrl();
    if (baseUrl) {
      cloudStatusBadge.textContent = "Đang đồng bộ...";
      try {
        const res = await fetch(buildSheetSyncUrl(baseUrl), {
          method: "POST",
          headers: { "Content-Type": "text/plain;charset=utf-8" },
          body: JSON.stringify({
            ...entry,
            examLabel: `ETS 2026 Part 5 — ${getAdminTestLabel(test)}`,
            questionDetails
          })
        });
        const respData = await res.json().catch(() => null);
        const ok = res.ok && (!respData || respData.status === "ok" || respData.result === "success");
        const msg = ok
          ? "Đã tự động lưu bài làm trên trình duyệt & đồng bộ Google Sheets."
          : "Đã tự động lưu bài làm trên trình duyệt (Google Sheets phản hồi lỗi đồng bộ).";
        if (ok) markLocalEntrySynced(entry.id);
        if (submissionsByTest[submittedTestId]) {
          submissionsByTest[submittedTestId].saveStatus = msg;
          saveStudentSession();
        }
        if (currentTestId === submittedTestId) {
          saveStatusTextEl.textContent = msg;
          cloudStatusBadge.textContent = ok ? "Đã nộp bài" : "Đã lưu cục bộ";
        }
      } catch {
        const msg = "Đã tự động lưu bài làm trên trình duyệt (lỗi kết nối Google Sheets).";
        if (submissionsByTest[submittedTestId]) {
          submissionsByTest[submittedTestId].saveStatus = msg;
          saveStudentSession();
        }
        if (currentTestId === submittedTestId) {
          saveStatusTextEl.textContent = msg;
          cloudStatusBadge.textContent = "Đã lưu cục bộ";
        }
      }
    } else {
      const msg = "Đã tự động lưu bài làm trên trình duyệt này.";
      if (submissionsByTest[submittedTestId]) {
        submissionsByTest[submittedTestId].saveStatus = msg;
        saveStudentSession();
      }
      saveStatusTextEl.textContent = msg;
      cloudStatusBadge.textContent = "Đã nộp bài";
    }
  });

  // Retake current test
  retakeBtn.addEventListener("click", () => {
    const test = testsById[currentTestId];
    const label = test ? test.title : "đề này";
    if (!confirm(`Bạn muốn xóa bài làm đã lưu của ${label} để làm lại từ đầu chứ?`)) return;
    answersByTest[currentTestId] = {};
    submissionsByTest[currentTestId] = null;
    if (EF) EF.clearTimer(currentTestId);
    saveStudentSession();
    renderTestSelector();
    renderCurrentTest();
    window.scrollTo({ top: 0, behavior: "smooth" });
  });

  function extractCloudRowsFromPayload(data) {
    if (!data || data.status !== "ok" || !Array.isArray(data.results)) return null;
    if (!data.configSupported) {
      cloudConfigSupported = false;
      if (configUpgradeNotice && adminUnlocked) configUpgradeNotice.classList.remove("hidden");
    } else {
      cloudConfigSupported = true;
      if (configUpgradeNotice) configUpgradeNotice.classList.add("hidden");
    }
    const rows = data.multiTab
      ? data.results
      : data.results.filter((r) => Number(r.total) === TOTAL);
    return rows.map((r) => ({ ...r, source: "Cloud" }));
  }

  function mergeAndCacheEtsResults(cloud) {
    const local = getLocalResults();
    const localById = {};
    local.forEach((item) => {
      if (item.id) localById[item.id] = item;
    });

    const seen = new Set();
    const merged = [];
    [...cloud, ...local].forEach((item) => {
      const key = item.id || `${item.testTitle || ""}-${item.name}-${item.timestamp}`;
      if (!seen.has(key)) {
        seen.add(key);
        const loc = item.id ? localById[item.id] : null;
        merged.push({
          ...item,
          testTitle: normalizeAdminTestLabel(item.testTitle || (loc && loc.testTitle), item.testId || (loc && loc.testId))
        });
      }
    });

    merged.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
    cachedResults = merged;
    renderAdminTable();
  }

  // Admin Passcode (verified server-side via Google Apps Script; never stored in frontend)
  adminPasscodeForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    const entered = adminPasscodeInput.value.trim();
    if (!entered) return;

    const baseUrl = getAppsScriptUrl();
    if (!baseUrl) {
      passcodeError.textContent = "Chưa cấu hình URL Google Apps Script để xác thực.";
      passcodeError.classList.remove("hidden");
      return;
    }

    const submitBtn = adminPasscodeForm.querySelector('button[type="submit"]');
    const origText = submitBtn.textContent;
    submitBtn.disabled = true;
    submitBtn.textContent = "Đang xác thực...";
    passcodeError.classList.add("hidden");

    try {
      const res = await fetch(`${buildSheetSyncUrl(baseUrl)}&passcode=${encodeURIComponent(entered)}&_t=${Date.now()}`);
      const data = await res.json();
      if (data && data.status === "ok" && Array.isArray(data.results)) {
        adminUnlocked = true;
        adminSessionPasscode = entered;
        adminPasscodeInput.value = "";
        adminLockCard.classList.add("hidden");
        adminDashboard.classList.remove("hidden");
        appsScriptUrlInput.value = baseUrl;
        renderAdminUnlockManager();
        fetchCloudUnlockedConfig();
        const cloudRows = extractCloudRowsFromPayload(data) || [];
        if (EF) EF.onAdminUnlocked(entered, data);
        mergeAndCacheEtsResults(cloudRows);
      } else {
        passcodeError.textContent = "Passcode không đúng. Vui lòng thử lại.";
        passcodeError.classList.remove("hidden");
      }
    } catch {
      passcodeError.textContent = "Không thể kết nối máy chủ xác thực Google Sheets. Vui lòng thử lại.";
      passcodeError.classList.remove("hidden");
    } finally {
      submitBtn.disabled = false;
      submitBtn.textContent = origText;
    }
  });

  lockAdminBtn.addEventListener("click", () => {
    adminUnlocked = false;
    adminSessionPasscode = "";
    cachedResults = [];
    if (EF) EF.onAdminLocked();
    adminDashboard.classList.add("hidden");
    adminLockCard.classList.remove("hidden");
  });

  // Render Admin Sequential Test Unlock Manager
  function renderAdminUnlockManager() {
    if (!adminUnlockGrid) return;
    adminUnlockGrid.innerHTML = "";

    // Find the first currently-locked test for the quick "Unlock Next Test" button
    const nextLocked = testsList.find((t) => !unlockedTestIds.has(t.id));
    if (nextLocked) {
      unlockNextBtn.disabled = false;
      unlockNextBtn.textContent = `🔓 Mở khóa tiếp theo (${getAdminTestLabel(nextLocked)})`;
    } else {
      unlockNextBtn.disabled = true;
      unlockNextBtn.textContent = `✓ Đã mở khóa đủ Test 1 – Test ${testsList.length}`;
    }

    testsList.forEach((t, idx) => {
      const isOpen = unlockedTestIds.has(t.id);
      const adminLabel = getAdminTestLabel(t);
      const item = document.createElement("div");
      item.className = `unlock-item${isOpen ? " is-open" : ""}`;

      const topRow = document.createElement("div");
      topRow.className = "unlock-item-top";
      topRow.innerHTML = `
        <span class="unlock-test-name">${escapeHtml(adminLabel)}</span>
        <span class="unlock-badge ${isOpen ? "open" : "closed"}">${isOpen ? "Đang mở" : "Đang khóa 🔒"}</span>
      `;
      item.appendChild(topRow);

      if (t.id === "test1") {
        const fixedBtn = document.createElement("button");
        fixedBtn.type = "button";
        fixedBtn.className = "btn btn-sm btn-secondary";
        fixedBtn.disabled = true;
        fixedBtn.textContent = "Mở mặc định";
        item.appendChild(fixedBtn);
      } else {
        // Sequential rule check: can unlock Test k when Test k-1 is already open (or unlock up to k)
        const prevTest = testsList[idx - 1];
        const prevOpen = prevTest ? unlockedTestIds.has(prevTest.id) : true;

        const actionBtn = document.createElement("button");
        actionBtn.type = "button";
        if (isOpen) {
          actionBtn.className = "btn btn-sm btn-outline";
          actionBtn.textContent = `Khóa ${adminLabel}`;
          actionBtn.addEventListener("click", () => {
            // Locking Test k also locks subsequent tests > k to preserve sequential order
            const keep = testsList.slice(0, idx).map((x) => x.id).filter((id) => unlockedTestIds.has(id));
            saveUnlockedConfigToCloud(keep);
          });
        } else {
          actionBtn.className = `btn btn-sm ${prevOpen ? "btn-primary" : "btn-secondary"}`;
          actionBtn.textContent = prevOpen ? `🔓 Mở khóa ${adminLabel}` : `Mở theo thứ tự (đến ${adminLabel})`;
          actionBtn.addEventListener("click", () => {
            // Unlock sequentially from Test 1 through Test k
            const openUpToHere = testsList.slice(0, idx + 1).map((x) => x.id);
            saveUnlockedConfigToCloud(openUpToHere);
          });
        }
        item.appendChild(actionBtn);
      }

      adminUnlockGrid.appendChild(item);
    });
  }

  unlockNextBtn.addEventListener("click", () => {
    const nextIdx = testsList.findIndex((t) => !unlockedTestIds.has(t.id));
    if (nextIdx !== -1) {
      const openUpToNext = testsList.slice(0, nextIdx + 1).map((x) => x.id);
      saveUnlockedConfigToCloud(openUpToNext);
    }
  });

  resetToTest1Btn.addEventListener("click", () => {
    saveUnlockedConfigToCloud(["test1"]);
  });

  // Load Admin Results (Cloud + Local merged)
  async function loadAdminResults() {
    if (!adminUnlocked || !adminSessionPasscode) return;
    if (!cachedResults.length) mergeAndCacheEtsResults([]);
    let cloud = [];
    const baseUrl = getAppsScriptUrl();

    if (baseUrl) {
      try {
        const res = await fetch(`${buildSheetSyncUrl(baseUrl)}&passcode=${encodeURIComponent(adminSessionPasscode)}&_t=${Date.now()}`);
        const data = await res.json();
        if (data && data.status === "unauthorized") {
          lockAdminBtn.click();
          return;
        }
        const rows = extractCloudRowsFromPayload(data);
        if (rows !== null) {
          cloud = rows;
          if (EF) EF.applyCloudMetadata(data);
        }
      } catch {
        // Fallback to local only
      }
    }

    mergeAndCacheEtsResults(cloud);
  }

  function renderAdminTable() {
    const filterTest = adminTestFilter.value;
    const q = adminSearchInput.value.trim().toLowerCase();

    const filtered = cachedResults.filter((r) => {
      const label = normalizeAdminTestLabel(r.testTitle, r.testId);
      const matchTest = filterTest === "ALL" || label === filterTest;
      const matchName = String(r.name || "").toLowerCase().includes(q);
      return matchTest && matchName;
    });

    statTotalCount.textContent = filtered.length;
    if (filtered.length > 0) {
      const sum = filtered.reduce((acc, r) => acc + Number(r.score || 0), 0);
      const max = Math.max(...filtered.map((r) => Number(r.score || 0)));
      statAvgScore.textContent = `${(sum / filtered.length).toFixed(1)} / ${TOTAL}`;
      statMaxScore.textContent = `${max} / ${TOTAL}`;
    } else {
      statAvgScore.textContent = `0 / ${TOTAL}`;
      statMaxScore.textContent = `0 / ${TOTAL}`;
    }

    if (filtered.length === 0) {
      resultsTableBody.innerHTML = `<tr><td colspan="8" class="empty-cell">Chưa có dữ liệu bài làm phù hợp.</td></tr>`;
      return;
    }

    resultsTableBody.innerHTML = filtered
      .map((r, idx) => {
        const dateStr = new Date(r.timestamp).toLocaleString("vi-VN");
        const pct = r.percentage ?? Math.round((Number(r.score) / TOTAL) * 100);
        const testLabel = normalizeAdminTestLabel(r.testTitle, r.testId);
        const dur = r.durationFormatted || (EF && r.durationSeconds ? EF.formatDurationCompact(r.durationSeconds) : "—");
        return `
          <tr>
            <td>${idx + 1}</td>
            <td><span class="test-pill-cell">${escapeHtml(testLabel)}</span></td>
            <td><strong>${escapeHtml(r.name)}</strong></td>
            <td><strong>${r.score} / ${r.total || TOTAL}</strong></td>
            <td>${pct}%</td>
            <td>${escapeHtml(dur)}</td>
            <td>${escapeHtml(dateStr)}</td>
            <td>${escapeHtml(r.source || "Local")}</td>
          </tr>
        `;
      })
      .join("");
  }

  adminTestFilter.addEventListener("change", renderAdminTable);
  adminSearchInput.addEventListener("input", renderAdminTable);
  refreshResultsBtn.addEventListener("click", () => {
    fetchCloudUnlockedConfig();
    loadAdminResults();
  });

  clearLocalBtn.addEventListener("click", () => {
    if (confirm("Xóa toàn bộ kết quả lưu cục bộ trên trình duyệt này?")) {
      localStorage.removeItem(STORAGE_KEY_RESULTS);
      loadAdminResults();
    }
  });

  exportCsvBtn.addEventListener("click", () => {
    const filterTest = adminTestFilter.value;
    const q = adminSearchInput.value.trim().toLowerCase();
    const rowsToExport = cachedResults.filter((r) => {
      const label = normalizeAdminTestLabel(r.testTitle, r.testId);
      const matchTest = filterTest === "ALL" || label === filterTest;
      const matchName = String(r.name || "").toLowerCase().includes(q);
      return matchTest && matchName;
    });

    if (rowsToExport.length === 0) {
      alert("Chưa có dữ liệu để xuất.");
      return;
    }

    const header = ["STT", "Bai Test", "Ho ten", "Diem", "Tong cau", "Ti le (%)", "Thoi luong", "Thoi gian", "Nguon"];
    const rows = rowsToExport.map((r, i) => [
      i + 1,
      sanitizeCsvCell(normalizeAdminTestLabel(r.testTitle, r.testId)),
      sanitizeCsvCell(r.name || ""),
      r.score,
      r.total || TOTAL,
      r.percentage ?? Math.round((Number(r.score) / TOTAL) * 100),
      sanitizeCsvCell(r.durationFormatted || (EF && r.durationSeconds ? EF.formatDurationCompact(r.durationSeconds) : "")),
      sanitizeCsvCell(new Date(r.timestamp).toLocaleString("vi-VN")),
      sanitizeCsvCell(r.source || "Local")
    ]);
    const csv = "\uFEFF" + [header.join(","), ...rows.map((r) => r.join(","))].join("\n");
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `ets2026-part5-results-${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(url);
  });

  saveSyncUrlBtn.addEventListener("click", () => {
    const val = appsScriptUrlInput.value.trim();
    if (val) {
      localStorage.setItem(STORAGE_KEY_SYNC_URL, val);
      syncSaveMsg.textContent = "Đã lưu URL Google Apps Script. Đang tải lại dữ liệu...";
    } else {
      localStorage.removeItem(STORAGE_KEY_SYNC_URL);
      syncSaveMsg.textContent = "Đã xóa URL cấu hình cục bộ (dùng mặc định từ config.js).";
    }
    fetchCloudUnlockedConfig();
    loadAdminResults();
  });

  copyGasCodeBtn.addEventListener("click", async () => {
    try {
      await navigator.clipboard.writeText(window.TOEIC_SHARED_GAS_CODE || SHARED_GAS_V3_CODE);
      syncSaveMsg.textContent = "✓ Đã sao chép mã Code.gs v4.2 mới nhất (hỗ trợ Email thông báo, Thời lượng, Mở khóa đề & Đa tab)! Hãy dán vào Extensions → Apps Script trên Google Sheet và bấm Deploy → Manage deployments → Edit → New version.";
    } catch {
      syncSaveMsg.textContent = "Không thể sao chép tự động. Vui lòng mở file google-apps-script/Code.gs trong mã nguồn.";
    }
  });

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  // Initialize
  if (EF && EF.onGradingModesUpdated) {
    EF.onGradingModesUpdated(() => {
      const test = testsById[currentTestId];
      const sub = submissionsByTest[currentTestId];
      if (test && sub) {
        applyRightWrongOnlyUI(test, sub.selectedAnswers || {});
      }
    });
  }
  loadCachedUnlocked();
  loadStudentSession();
  renderTestSelector();
  renderCurrentTest();
  fetchCloudUnlockedConfig();
})();

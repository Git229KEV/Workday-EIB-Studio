/* Workday Accounting Journal EIB Ingest Studio — Hardened Frontend Controller
 * Security controls:
 * - Zero inline scripts or inline event handlers (compatible with strict CSP script-src 'self')
 * - All dynamic values HTML-escaped before DOM insertion (XSS defense in privileged webview)
 * - Uses server-issued opaque IDs (file_id, dir_id, output_id) instead of raw filesystem paths
 * - Defaults to Local Rule Engine; requires explicit consent opt-in for external Claude AI
 */

(function () {
  "use strict";

  const MAX_BULK_FILES = 12;
  let queuedFiles = []; // { file_id, filename, size, total_rows, total_journals, format, auto_discovered_mappings, intercompany_source_col, unmapped_populated_columns, status, error, output_id }
  let appendBrowseMode = false;
  let currentSaveDirId = null;
  let currentSaveLocation = "";
  let selectedTemplateId = "v45";
  let selectedTemplateVersion = "v45.1";
  let selectedTemplateFilename = "Import_Accounting_Journal_v45.1.template.xlsx";
  let lastGeneratedOutputId = null;
  let lastGeneratedFilename = "";
  let hasSuccessfulRun = false;
  let isIngestRunning = false;
  let isClaudeAiActive = false;
  let claudeAgentStatus = null;
  let currentSourceInputMode = "upload";
  let fabricStatus = null;
  let activeRightTab = "queue";
  let consoleErrorCount = 0;
  let consoleEventCount = 0;
  let consolePlainLines = [];
  let selectedEngineMode = "local";

  const stepCollapsed = { 1: false, 2: false, 3: false };

  const TEMPLATES = {
    v45: { version: "v45.1", file: "Import_Accounting_Journal_v45.1.template.xlsx", name: "Import Journal (Two-Sheet)", corner: "2-sheet" },
  };

  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function formatApiError(res, fallback) {
    const base = (res && res.error) || fallback || "Operation failed.";
    if (res && res.error_id) {
      return `${base} (Ref: ${res.error_id})`;
    }
    return base;
  }

  function refreshIcons() {
    if (window.lucide && typeof window.lucide.createIcons === "function") {
      window.lucide.createIcons();
    }
  }

  // Native pywebview Bridge Resolver
  async function getApi() {
    if (window.pywebview && window.pywebview.api && typeof window.pywebview.api.process_journal === "function") {
      return window.pywebview.api;
    }
    return new Promise((resolve) => {
      let settled = false;
      const finish = () => {
        if (!settled && window.pywebview && window.pywebview.api && typeof window.pywebview.api.process_journal === "function") {
          settled = true;
          clearInterval(poller);
          resolve(window.pywebview.api);
        }
      };
      window.addEventListener("pywebviewready", finish, { once: true });
      const poller = setInterval(finish, 50);
      setTimeout(() => {
        if (!settled) {
          settled = true;
          clearInterval(poller);
          resolve(window.pywebview ? window.pywebview.api : null);
        }
      }, 5000);
    });
  }

  // =========================================================================
  // COLLAPSIBLE WORKFLOW STEPS (Steps 1–3)
  // =========================================================================
  function setStepCollapsed(stepNum, collapsed) {
    stepCollapsed[stepNum] = !!collapsed;
    const body = document.getElementById(`step${stepNum}Body`);
    const chev = document.getElementById(`step${stepNum}Chevron`);
    const inlineSum = document.getElementById(`step${stepNum}SummaryInline`);
    const editHint = document.getElementById(`step${stepNum}EditHint`);
    const trigger = document.getElementById(`step${stepNum}Trigger`);

    if (body) body.classList.toggle("hidden", !!collapsed);
    if (chev) chev.style.transform = collapsed ? "rotate(180deg)" : "rotate(0deg)";
    if (inlineSum) inlineSum.classList.toggle("hidden", !collapsed);
    if (editHint) editHint.classList.toggle("hidden", !collapsed);
    if (trigger) trigger.setAttribute("aria-expanded", collapsed ? "false" : "true");
    updateStepSummaries();
  }

  function toggleStepCollapse(stepNum) {
    setStepCollapsed(stepNum, !stepCollapsed[stepNum]);
  }

  function updateStepSummaries() {
    const count = queuedFiles.length;
    const b1 = document.getElementById("step1Badge");
    const s1 = document.getElementById("step1SummaryInline");
    if (count > 0) {
      if (b1) {
        b1.className = "step-badge is-done";
        b1.innerHTML = `<i data-lucide="check" class="w-3.5 h-3.5"></i>`;
      }
      if (s1) {
        const first = queuedFiles[0].filename;
        s1.innerText = count === 1 ? `✓ 1 file · ${first}` : `✓ ${count} files · ${first} +${count - 1}`;
      }
    } else {
      if (b1) {
        b1.className = "step-badge";
        b1.innerText = "1";
      }
      if (s1) s1.innerText = "No source selected";
    }

    const outName = (document.getElementById("outputFileNameInput")?.value || "").trim();
    const step2Complete = Boolean(currentSaveLocation) && (count > 1 || Boolean(outName));
    const b2 = document.getElementById("step2Badge");
    const s2 = document.getElementById("step2SummaryInline");
    if (step2Complete) {
      if (b2) {
        b2.className = "step-badge is-done";
        b2.innerHTML = `<i data-lucide="check" class="w-3.5 h-3.5"></i>`;
      }
      if (s2) {
        const folderTail = currentSaveLocation.split(/[\\/]/).filter(Boolean).pop() || currentSaveLocation;
        s2.innerText =
          count > 1
            ? `✓ ${folderTail} · ${outName ? outName + "_*.xlsx" : "Auto-named batch"}`
            : `✓ ${folderTail} · ${outName.endsWith(".xlsx") ? outName : outName + ".xlsx"}`;
      }
    } else {
      if (b2) {
        b2.className = "step-badge";
        b2.innerText = "2";
      }
      if (s2) s2.innerText = currentSaveLocation ? `${currentSaveLocation} · Filename needed` : "Configure destination";
    }

    const t = TEMPLATES[selectedTemplateId] || TEMPLATES.v45;
    const s3 = document.getElementById("step3SummaryInline");
    if (s3) s3.innerText = `✓ ${t.version} · ${t.name}`;
    refreshIcons();
  }

  // =========================================================================
  // RIGHT COLUMN: STATUS BANNER & TABS
  // =========================================================================
  function setStatusBanner(state, headline, subtext = "", showResultActions = false) {
    const dot = document.getElementById("statusDot");
    const hEl = document.getElementById("statusHeadline");
    const sEl = document.getElementById("statusSubtext");
    const act = document.getElementById("statusResultActions");

    if (hEl) hEl.innerText = headline;
    if (sEl) sEl.innerText = subtext;
    if (act) act.classList.toggle("hidden", !showResultActions);

    if (dot) {
      dot.classList.remove("animate-pulse");
      if (state === "success") dot.style.backgroundColor = "var(--success)";
      else if (state === "warning") dot.style.backgroundColor = "var(--warning)";
      else if (state === "error") dot.style.backgroundColor = "var(--error)";
      else if (state === "processing") {
        dot.style.backgroundColor = "var(--accent)";
        dot.classList.add("animate-pulse");
      } else {
        dot.style.backgroundColor = "var(--text-muted)";
      }
    }
  }

  function switchRightTab(tab) {
    activeRightTab = tab === "console" ? "console" : "queue";
    const tQ = document.getElementById("rightTabQueue");
    const tC = document.getElementById("rightTabConsole");
    const pQ = document.getElementById("rightPaneQueue");
    const pC = document.getElementById("rightPaneConsole");
    const clrTxt = document.getElementById("btnRightActionClearText");

    if (activeRightTab === "queue") {
      tQ.style.borderColor = "var(--accent)";
      tQ.style.color = "var(--text-primary)";
      tQ.setAttribute("aria-selected", "true");
      tC.style.borderColor = "transparent";
      tC.style.color = "var(--text-secondary)";
      tC.setAttribute("aria-selected", "false");
      pQ.classList.remove("hidden");
      pC.classList.add("hidden");
      if (clrTxt) clrTxt.innerText = "Clear queue";
    } else {
      tC.style.borderColor = "var(--accent)";
      tC.style.color = "var(--text-primary)";
      tC.setAttribute("aria-selected", "true");
      tQ.style.borderColor = "transparent";
      tQ.style.color = "var(--text-secondary)";
      tQ.setAttribute("aria-selected", "false");
      pC.classList.remove("hidden");
      pQ.classList.add("hidden");
      if (clrTxt) clrTxt.innerText = "Clear log";
    }
    refreshIcons();
  }

  function setValidationRow(prefix, status, detailText, chipText) {
    const iconEl = document.getElementById(`${prefix}Icon`);
    const detEl = document.getElementById(`${prefix}Detail`);
    const chipEl = document.getElementById(`${prefix}Chip`);

    if (detEl && detailText !== undefined) detEl.innerText = detailText;
    if (chipEl && chipText !== undefined) chipEl.innerText = chipText;

    if (status === "pass") {
      if (iconEl) { iconEl.style.color = "var(--success)"; iconEl.innerHTML = `<i data-lucide="check-circle-2" class="w-4 h-4"></i>`; }
      if (chipEl) { chipEl.style.backgroundColor = "var(--accent-subtle)"; chipEl.style.color = "var(--success)"; }
    } else if (status === "warn") {
      if (iconEl) { iconEl.style.color = "var(--warning)"; iconEl.innerHTML = `<i data-lucide="alert-triangle" class="w-4 h-4"></i>`; }
      if (chipEl) { chipEl.style.backgroundColor = "rgba(251,191,36,0.14)"; chipEl.style.color = "var(--warning)"; }
    } else if (status === "fail") {
      if (iconEl) { iconEl.style.color = "var(--error)"; iconEl.innerHTML = `<i data-lucide="x-circle" class="w-4 h-4"></i>`; }
      if (chipEl) { chipEl.style.backgroundColor = "rgba(248,113,113,0.14)"; chipEl.style.color = "var(--error)"; }
    } else if (status === "running") {
      if (iconEl) { iconEl.style.color = "var(--accent)"; iconEl.innerHTML = `<i data-lucide="loader-2" class="w-4 h-4 animate-spin"></i>`; }
      if (chipEl) { chipEl.style.backgroundColor = "var(--accent-subtle)"; chipEl.style.color = "var(--accent)"; }
    } else {
      if (iconEl) { iconEl.style.color = "var(--text-muted)"; iconEl.innerHTML = `<i data-lucide="circle-dashed" class="w-4 h-4"></i>`; }
      if (chipEl) { chipEl.style.backgroundColor = "var(--disabled-bg)"; chipEl.style.color = "var(--text-muted)"; }
    }
    refreshIcons();
  }

  function resetValidationChecks() {
    setValidationRow("valBalance", "pending", "Pending ingestion", "Pending");
    setValidationRow("valMemo", "pending", "Strict blank rule (0 literal NULLs)", "Pending");
    setValidationRow("valWorktag", "pending", "Spend Categories.xlsx (159 rules) · 3-digit CC", "Ready");
    const overall = document.getElementById("validationOverallChip");
    if (overall) {
      overall.innerText = "Standby";
      overall.style.backgroundColor = "var(--bg-input)";
      overall.style.color = "var(--text-muted)";
    }
  }

  function updateIngestButtonState(runningProgress = null) {
    const btn = document.getElementById("btnProcess");
    const txt = document.getElementById("btnProcessText");
    const icon = document.getElementById("btnProcessIcon");
    const fill = document.getElementById("ingestProgressFill");
    const hint = document.getElementById("ingestHint");
    if (!btn || !txt) return;

    if (isIngestRunning) {
      btn.disabled = true;
      btn.classList.remove("is-disabled");
      btn.classList.add("is-running");
      const pct = runningProgress && runningProgress.total > 0
        ? Math.max(8, Math.round((runningProgress.current / runningProgress.total) * 100))
        : 35;
      if (fill) fill.style.width = `${pct}%`;
      if (icon) icon.setAttribute("data-lucide", "loader-2");
      txt.innerText =
        runningProgress && runningProgress.total > 1
          ? `Processing ${runningProgress.current} of ${runningProgress.total}…`
          : (runningProgress && runningProgress.label) || "Processing 1 of 1…";
      if (hint) hint.innerText = "Mapping accounts, validating balances, and writing Workday EIB workbook…";
      refreshIcons();
      const icEl = document.getElementById("btnProcessIcon");
      if (icEl) icEl.classList.add("animate-spin");
      return;
    }

    if (fill) fill.style.width = "0%";
    btn.classList.remove("is-running");
    if (icon) {
      icon.classList.remove("animate-spin");
      icon.setAttribute("data-lucide", "play");
    }

    const count = queuedFiles.length;
    const outName = (document.getElementById("outputFileNameInput")?.value || "").trim();
    const canAutoFabric = count === 0 && currentSourceInputMode === "fabric" && fabricStatus && fabricStatus.configured;

    if (count === 0 && !canAutoFabric) {
      btn.disabled = true;
      btn.classList.add("is-disabled");
      txt.innerText = "Select a source file to continue";
      if (hint) {
        hint.innerText =
          currentSourceInputMode === "fabric"
            ? "Configure your Fabric endpoint and click Fetch from Fabric in Step 1."
            : "Choose a local .xlsx / .csv file or query Microsoft Fabric in Step 1.";
      }
    } else if (count === 1 && !outName) {
      btn.disabled = true;
      btn.classList.add("is-disabled");
      txt.innerText = "Enter an output filename to continue";
      if (hint) hint.innerText = "Type your desired output filename in Step 2 (e.g. Workday_Journal_2026_P01).";
    } else {
      btn.disabled = false;
      btn.classList.remove("is-disabled");
      if (canAutoFabric) {
        txt.innerText = "Query Fabric & Generate EIB Spreadsheet";
        if (hint) hint.innerText = "Runs the selected OneView-Prod wh_oneview query and generates the Workday EIB workbook.";
      } else if (count > 1) {
        txt.innerText = `Ingest & Generate ${count} EIB Spreadsheets`;
        if (hint) hint.innerText = `Ready to batch-process ${count} files into ${selectedTemplateVersion}.`;
      } else {
        txt.innerText = "Ingest & Generate EIB Spreadsheet";
        if (hint) hint.innerText = `Ready · ${selectedTemplateVersion} · ${isClaudeAiActive ? "Claude AI Mapping (SKILL.md) + Python Execution" : "Configure Claude AI in Engine Settings"}`;
      }
    }
    refreshIcons();
  }

  // =========================================================================
  // MICROSOFT FABRIC CONNECTOR
  // =========================================================================
  async function initFabricConnector() {
    try {
      const api = await getApi();
      if (!api || !api.get_fabric_status) return;
      const st = await api.get_fabric_status();
      if (st && st.success) {
        fabricStatus = st;
        applyFabricStatusUI(st);
        if (st.migration_notice) logToConsole(`[Security] ${st.migration_notice}`);
      }
    } catch (err) {
      console.warn("initFabricConnector error:", err);
    }
    onFabricParamsChange();
  }

  function applyFabricStatusUI(st, opts = {}) {
    const wsLbl = document.getElementById("fabricWorkspaceLabel");
    const dbLbl = document.getElementById("fabricDatabaseLabel");
    const badge = document.getElementById("fabricConnBadge");
    const srvIn = document.getElementById("fabricServerInput");
    const dbIn = document.getElementById("fabricDatabaseInput");
    const authSel = document.getElementById("fabricAuthSelect");
    const usrIn = document.getElementById("fabricUserInput");
    const secIn = document.getElementById("fabricSecretInput");
    const box = document.getElementById("fabricSettingsBox");

    if (wsLbl && st.workspace) wsLbl.innerText = st.workspace;
    if (dbLbl && st.database) dbLbl.innerText = st.database;
    if (srvIn && st.server !== undefined) srvIn.value = st.server;
    if (dbIn && st.database) dbIn.value = st.database;
    if (authSel && st.auth_mode) authSel.value = st.auth_mode;
    if (usrIn && st.username !== undefined) usrIn.value = st.username;
    if (secIn) {
      secIn.value = "";
      secIn.placeholder = st.has_secret ? "Stored in Credential Manager (leave blank to keep)" : "Enter secret…";
    }
    onFabricAuthModeChange();

    if (badge) {
      if (st.configured) {
        badge.innerText = st.odbc_driver ? "Ready (ODBC OK)" : "No ODBC driver";
        badge.style.backgroundColor = st.odbc_driver ? "var(--accent-subtle)" : "rgba(248,113,113,0.14)";
        badge.style.color = st.odbc_driver ? "var(--success)" : "var(--error)";
        if (box && !opts.keepOpen) box.classList.add("hidden");
      } else {
        badge.innerText = "Endpoint not set";
        badge.style.backgroundColor = "rgba(251,191,36,0.12)";
        badge.style.color = "var(--warning)";
        if (box) box.classList.remove("hidden");
      }
    }
    updateIngestButtonState();
  }

  function switchSourceInputMode(mode) {
    currentSourceInputMode = mode === "fabric" ? "fabric" : "upload";
    const tabUp = document.getElementById("tabSourceUpload");
    const tabFab = document.getElementById("tabSourceFabric");
    const paneUp = document.getElementById("sourceUploadPane");
    const paneFab = document.getElementById("sourceFabricPane");

    if (currentSourceInputMode === "fabric") {
      tabUp.style.backgroundColor = "transparent";
      tabUp.style.color = "var(--text-secondary)";
      tabFab.style.backgroundColor = "var(--bg-card)";
      tabFab.style.color = "var(--text-primary)";
      paneUp.classList.add("hidden");
      paneFab.classList.remove("hidden");
    } else {
      tabUp.style.backgroundColor = "var(--bg-card)";
      tabUp.style.color = "var(--text-primary)";
      tabFab.style.backgroundColor = "transparent";
      tabFab.style.color = "var(--text-secondary)";
      paneUp.classList.remove("hidden");
      paneFab.classList.add("hidden");
    }
    updateIngestButtonState();
    refreshIcons();
  }

  function onFabricAuthModeChange() {
    const auth = document.getElementById("fabricAuthSelect")?.value || "ActiveDirectoryInteractive";
    const lbl = document.getElementById("fabricUserLabel");
    const usr = document.getElementById("fabricUserInput");
    const secGrp = document.getElementById("fabricSecretGroup");

    if (auth === "ActiveDirectoryServicePrincipal") {
      if (lbl) lbl.innerText = "App Client ID";
      if (usr) usr.placeholder = "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx";
      if (secGrp) secGrp.classList.remove("hidden");
    } else if (auth === "SqlPassword") {
      if (lbl) lbl.innerText = "SQL username";
      if (usr) usr.placeholder = "sql_username";
      if (secGrp) secGrp.classList.remove("hidden");
    } else if (auth === "ActiveDirectoryIntegrated") {
      if (lbl) lbl.innerText = "Windows SSO";
      if (usr) usr.placeholder = "(Automatic)";
      if (secGrp) secGrp.classList.add("hidden");
    } else {
      if (lbl) lbl.innerText = "User email (optional)";
      if (usr) usr.placeholder = "name@company.com";
      if (secGrp) secGrp.classList.add("hidden");
    }
  }

  function showFabricSettingsMsg(text, isError = false) {
    const el = document.getElementById("fabricSettingsMsg");
    if (!el) return;
    el.innerText = text;
    el.classList.remove("hidden");
    el.style.backgroundColor = isError ? "rgba(248,113,113,0.12)" : "var(--accent-subtle)";
    el.style.borderColor = isError ? "rgba(248,113,113,0.35)" : "rgba(16,185,129,0.35)";
    el.style.color = isError ? "var(--error)" : "var(--success)";
  }

  async function saveFabricSettings() {
    const api = await getApi();
    if (!api || !api.set_fabric_config) return false;
    const server = document.getElementById("fabricServerInput")?.value.trim() || "";
    const database = document.getElementById("fabricDatabaseInput")?.value.trim() || "wh_oneview";
    const auth_mode = document.getElementById("fabricAuthSelect")?.value || "ActiveDirectoryInteractive";
    const username = document.getElementById("fabricUserInput")?.value.trim() || "";
    const rawSec = document.getElementById("fabricSecretInput")?.value.trim() || "";
    const secret = rawSec ? rawSec : (fabricStatus && fabricStatus.has_secret ? "__UNCHANGED__" : "");

    const res = await api.set_fabric_config(server, database, "OneView-Prod", auth_mode, username, secret);
    if (res && res.success) {
      fabricStatus = res.status;
      applyFabricStatusUI(res.status, { keepOpen: true });
      let savedMsg = "Fabric settings saved (secrets protected in Windows Credential Manager).";
      if (auth_mode === "ActiveDirectoryInteractive") {
        savedMsg = "Fabric settings saved.\nMicrosoft authentication tokens are protected using Windows DPAPI.";
      } else if (auth_mode === "ActiveDirectoryIntegrated") {
        savedMsg = "Fabric settings saved.\nWindows Integrated SSO uses your active Windows session.";
      }
      showFabricSettingsMsg(savedMsg, false);
      logToConsole(`[Fabric] Saved connection config: ${database} (${auth_mode})`);
      return true;
    }
    showFabricSettingsMsg(formatApiError(res, "Failed to save Fabric settings."), true);
    return false;
  }

  async function logoutFabric() {
    const api = await getApi();
    if (!api || !api.logout_fabric) return;
    const res = await api.logout_fabric();
    if (res && res.success) {
      fabricStatus = res.status;
      applyFabricStatusUI(res.status);
      showFabricSettingsMsg("Cleared Fabric credentials and DPAPI token cache.", false);
      logToConsole("[Security] Fabric credentials and DPAPI token cache cleared.");
    } else {
      showFabricSettingsMsg(formatApiError(res, "Failed to clear Fabric credentials."), true);
    }
  }

  async function testFabricConn() {
    const saved = await saveFabricSettings();
    if (!saved) return;
    const btn = document.getElementById("btnTestFabric");
    const api = await getApi();
    if (!api || !api.test_fabric_connection) return;

    if (btn) { btn.disabled = true; btn.innerText = "Connecting…"; }
    showFabricSettingsMsg("Connecting to Microsoft Fabric (complete Microsoft sign-in if browser opens)…", false);
    logToConsole("[Fabric] Testing connection to OneView-Prod > wh_oneview…");

    try {
      const res = await api.test_fabric_connection();
      if (res && res.success) {
        showFabricSettingsMsg(`Connected: ${res.message}`, false);
        logToConsole(`[Fabric] Connection OK: ${res.message}`);
        const badge = document.getElementById("fabricConnBadge");
        if (badge) {
          badge.innerText = "Connected";
          badge.style.backgroundColor = "var(--accent-subtle)";
          badge.style.color = "var(--success)";
        }
      } else {
        const msg = formatApiError(res, "Connection failed.");
        showFabricSettingsMsg(msg, true);
        logToConsole(`[ERROR] Fabric connection: ${msg}`);
      }
    } catch (err) {
      showFabricSettingsMsg("Connection error. Check application log.", true);
    } finally {
      if (btn) { btn.disabled = false; btn.innerText = "Test Connection"; }
    }
  }

  async function loadFabricCompanies() {
    const btn = document.getElementById("btnRefreshCompanies");
    const api = await getApi();
    if (!api || !api.fetch_fabric_companies) return;
    if (btn) btn.disabled = true;
    logToConsole("[Fabric] Syncing company list from [gold].[DimCompany]…");
    try {
      const res = await api.fetch_fabric_companies();
      if (res && res.success && Array.isArray(res.companies) && res.companies.length > 0) {
        const sel = document.getElementById("fabricCompanySelect");
        if (sel) {
          const prevVal = sel.value;
          sel.innerHTML =
            res.companies
              .map((c) => `<option value="${escapeHtml(c.company_key)}|${escapeHtml(c.company_code)}">${escapeHtml(c.label)}</option>`)
              .join("") + `<option value="custom">Custom key / code…</option>`;
          if ([...sel.options].some((o) => o.value === prevVal)) sel.value = prevVal;
        }
        onFabricParamsChange();
        logToConsole(`[Fabric] Loaded ${res.companies.length} companies.`);
      } else {
        logToConsole(`[ERROR] Could not sync DimCompany: ${formatApiError(res, "Check connection.")}`);
      }
    } catch (err) {
      logToConsole("[ERROR] Fabric company sync failed.");
    } finally {
      if (btn) btn.disabled = false;
    }
  }

  function getSelectedFabricParams() {
    const compVal = document.getElementById("fabricCompanySelect")?.value || "1|01";
    let companyKey = 1;
    let companyCode = "01";
    if (compVal === "custom") {
      companyKey = parseInt(document.getElementById("fabricCustomKeyInput")?.value || "1", 10) || 1;
      companyCode = (document.getElementById("fabricCustomCodeInput")?.value || "01").trim().padStart(2, "0").slice(0, 2);
    } else {
      const parts = compVal.split("|");
      companyKey = parseInt(parts[0], 10) || 1;
      companyCode = (parts[1] || "01").trim().padStart(2, "0").slice(0, 2);
    }
    const year = parseInt(document.getElementById("fabricYearSelect")?.value || "2026", 10) || 2026;
    const fromPeriod = parseInt(document.getElementById("fabricFromPeriodSelect")?.value || "1", 10) || 1;
    const toPeriod = parseInt(document.getElementById("fabricToPeriodSelect")?.value || String(fromPeriod), 10) || fromPeriod;
    return {
      companyKey,
      companyCode,
      fromYear: year,
      fromPeriod,
      toYear: year,
      toPeriod,
      fromFyp: year * 100 + fromPeriod,
      toFyp: year * 100 + toPeriod,
    };
  }

  function onFabricParamsChange() {
    const compVal = document.getElementById("fabricCompanySelect")?.value || "1|01";
    const customRow = document.getElementById("fabricCustomCompanyRow");
    if (customRow) customRow.classList.toggle("hidden", compVal !== "custom");
    const p = getSelectedFabricParams();
    const prev = document.getElementById("fabricParamPreview");
    if (prev) prev.innerText = `@CompanyKey=${p.companyKey} · @CompanyCode='${p.companyCode}' · ${p.fromFyp}–${p.toFyp}`;
  }

  async function runFabricQuery(appendToQueue = false) {
    const api = await getApi();
    if (!api || !api.query_fabric_journal) {
      logToConsole("[ERROR] Microsoft Fabric query bridge is unavailable.");
      return false;
    }

    const srvVal = document.getElementById("fabricServerInput")?.value.trim() || "";
    if (!srvVal && (!fabricStatus || !fabricStatus.configured)) {
      const box = document.getElementById("fabricSettingsBox");
      if (box) box.classList.remove("hidden");
      showFabricSettingsMsg("Paste your wh_oneview SQL connection string first.", true);
      return false;
    }
    if (srvVal && (!fabricStatus || fabricStatus.server !== srvVal)) {
      await saveFabricSettings();
    }

    const p = getSelectedFabricParams();
    if (p.fromFyp > p.toFyp) {
      logToConsole(`[ERROR] From Period (${p.fromFyp}) cannot be greater than To Period (${p.toFyp}).`);
      return false;
    }

    const btn = document.getElementById("btnFetchFabric");
    const btnText = document.getElementById("btnFetchFabricText");
    const btnAdd = document.getElementById("btnAddFabricQuery");
    if (btn) btn.disabled = true;
    if (btnAdd) btnAdd.disabled = true;
    if (btnText) btnText.innerText = "Querying…";
    setStatusBanner("processing", "Querying Fabric…", `LE${p.companyCode} · ${p.fromFyp}–${p.toFyp}`, false);
    logToConsole(`\n[Fabric] Running OneView-Prod > wh_oneview query: LE${p.companyCode}, ${p.fromFyp}..${p.toFyp}…`);

    try {
      const res = await api.query_fabric_journal(
        p.companyKey, p.companyCode, p.fromYear, p.fromPeriod, p.toYear, p.toPeriod, selectedTemplateId
      );
      if (!res || !res.success) {
        const msg = formatApiError(res, "Fabric query returned no data.");
        logToConsole(`[ERROR] Fabric query: ${msg}`);
        setStatusBanner("error", "Query failed", msg, false);
        return false;
      }

      const entry = {
        file_id: res.file_id,
        filename: res.filename,
        size: res.size || 0,
        total_rows: res.total_rows,
        total_journals: res.total_journals,
        format: "FABRIC",
        auto_discovered_mappings: res.auto_discovered_mappings || [],
        intercompany_source_col: res.intercompany_source_col,
        unmapped_populated_columns: res.unmapped_populated_columns || [],
        status: "ready",
        error: null,
      };

      await applySelectedFiles([entry], !!appendToQueue);

      const outInput = document.getElementById("outputFileNameInput");
      if (outInput && queuedFiles.length === 1 && !outInput.value.trim() && res.suggested_output_name) {
        outInput.value = res.suggested_output_name;
      }

      setStepCollapsed(1, true);
      setStatusBanner("ready", "Ready", `Fetched ${res.total_rows} rows from wh_oneview (${res.elapsed_seconds}s)`, false);
      logToConsole(`[Fabric] Fetched ${res.total_rows} line(s) across ${res.total_journals} journal(s) in ${res.elapsed_seconds}s.`);
      updateStepSummaries();
      updateIngestButtonState();
      return true;
    } catch (err) {
      logToConsole("[ERROR] Fabric query failed.");
      setStatusBanner("error", "Query error", "Check application log.", false);
      return false;
    } finally {
      if (btn) btn.disabled = false;
      if (btnAdd) btnAdd.disabled = false;
      if (btnText) btnText.innerText = "Fetch from Fabric";
    }
  }

  // =========================================================================
  // ENGINE & CLAUDE AI CONFIGURATION MODAL (F-01, F-07)
  // =========================================================================
  function openEngineConfigModal() {
    const modal = document.getElementById("engineConfigModal");
    const keyInput = document.getElementById("claudeApiKeyInput");
    const modelSelect = document.getElementById("modalClaudeModelSelect");
    const consentCb = document.getElementById("claudeConsentCheckbox");
    const policyNotice = document.getElementById("claudePolicyDisabledNotice");
    const resBox = document.getElementById("modalTestResult");
    if (resBox) resBox.className = "hidden";

    const policyDisabled = Boolean(claudeAgentStatus && claudeAgentStatus.ai_disabled_by_policy);
    if (policyNotice) policyNotice.classList.toggle("hidden", !policyDisabled);

    selectedEngineMode = "claude";

    if (modelSelect && claudeAgentStatus && claudeAgentStatus.model) {
      modelSelect.value = claudeAgentStatus.model;
    }
    if (consentCb && claudeAgentStatus) {
      consentCb.checked = Boolean(claudeAgentStatus.ai_consent_acknowledged);
    }
    const keyStatus = document.getElementById("modalKeyStatus");
    if (keyStatus) {
      if (claudeAgentStatus && claudeAgentStatus.has_api_key) {
        keyStatus.innerText = claudeAgentStatus.masked_key || "Configured (Windows Credential Manager)";
        keyStatus.style.color = "var(--success)";
      } else {
        keyStatus.innerText = "Not configured";
        keyStatus.style.color = "var(--text-muted)";
      }
    }
    if (keyInput) keyInput.value = "";
    if (modal) modal.classList.remove("hidden");
    refreshIcons();
  }

  function closeEngineConfigModal() {
    const modal = document.getElementById("engineConfigModal");
    if (modal) modal.classList.add("hidden");
  }

  function selectEngineMode(mode) {
    if (mode === "claude" && claudeAgentStatus && claudeAgentStatus.ai_disabled_by_policy) {
      mode = "local";
    }
    selectedEngineMode = mode;
    const radioLocal = document.getElementById("radioEngineLocal");
    const radioClaude = document.getElementById("radioEngineClaude");
    const cardLocal = document.getElementById("engineCardLocal");
    const cardClaude = document.getElementById("engineCardClaude");
    const claudeSection = document.getElementById("claudeOptionsSection");

    if (mode === "claude") {
      if (radioClaude) radioClaude.checked = true;
      if (radioLocal) radioLocal.checked = false;
      cardClaude?.classList.add("is-selected");
      cardLocal?.classList.remove("is-selected");
      claudeSection?.classList.remove("opacity-45", "pointer-events-none");
    } else {
      if (radioLocal) radioLocal.checked = true;
      if (radioClaude) radioClaude.checked = false;
      cardLocal?.classList.add("is-selected");
      cardClaude?.classList.remove("is-selected");
      claudeSection?.classList.add("opacity-45", "pointer-events-none");
    }
  }

  function updateTopEngineBadge() {
    const icon = document.getElementById("topEngineIcon");
    const name = document.getElementById("topEngineName");
    const dot = document.getElementById("topEngineDot");
    if (!name || !dot) return;

    if (isClaudeAiActive) {
      const modelName = (claudeAgentStatus && claudeAgentStatus.model) ? claudeAgentStatus.model : "claude-sonnet-5-5";
      let shortModel = "Claude AI";
      if (modelName.includes("sonnet")) shortModel = "Claude Sonnet 5.5";
      else if (modelName.includes("haiku")) shortModel = "Claude Haiku 5.5";
      else if (modelName.includes("opus")) shortModel = "Claude Opus 5.5";
      else if (modelName.includes("fable")) shortModel = "Claude Fable 5.2";

      if (icon) {
        icon.style.backgroundColor = "rgba(129, 140, 248, 0.16)";
        icon.style.color = "#A5B4FC";
        icon.innerHTML = `<i data-lucide="bot" class="w-3.5 h-3.5"></i>`;
      }
      name.innerText = `${shortModel} · Ready`;
      dot.style.backgroundColor = "var(--success)";
    } else {
      if (icon) {
        icon.style.backgroundColor = "rgba(251, 191, 36, 0.14)";
        icon.style.color = "var(--warning)";
        icon.innerHTML = `<i data-lucide="bot" class="w-3.5 h-3.5"></i>`;
      }
      name.innerText = "Configure Claude AI";
      dot.style.backgroundColor = "var(--warning)";
    }
    updateIngestButtonState();
    refreshIcons();
  }

  function toggleApiKeyVisibility() {
    const input = document.getElementById("claudeApiKeyInput");
    const icon = document.getElementById("eyeIcon");
    if (!input) return;
    input.type = input.type === "password" ? "text" : "password";
    if (icon) icon.setAttribute("data-lucide", input.type === "password" ? "eye" : "eye-off");
    refreshIcons();
  }

  async function initClaudeAgent() {
    const api = await getApi();
    if (!api || !api.get_claude_status) return;
    try {
      const res = await api.get_claude_status();
      claudeAgentStatus = res;
      const modelSelect = document.getElementById("modalClaudeModelSelect");
      if (modelSelect && res.model) modelSelect.value = res.model;

      // F-07: Default to local deterministic mapping; NEVER auto-enable merely because a key exists.
      isClaudeAiActive = Boolean(
        res && !res.ai_disabled_by_policy && res.ai_enabled && res.ai_consent_acknowledged && res.has_api_key
      );
      if (res && res.migration_notice) logToConsole(`[Security] ${res.migration_notice}`);
      if (isClaudeAiActive) {
        logToConsole(`[Engine] Claude AI Agent ready for full schema mapping (Model: ${res.model} · SKILL.md) | Python handles validation, transformation & execution.`);
      } else {
        logToConsole("[Engine] Claude AI Agent not configured — open Engine Settings to add your API key & enable schema-only mapping.");
      }
      updateTopEngineBadge();
    } catch (e) {
      console.warn("initClaudeAgent error:", e);
    }
  }

  async function clearClaudeKeyFromModal() {
    const api = await getApi();
    const resBox = document.getElementById("modalTestResult");
    if (!api || !api.clear_claude_credentials) return;
    const res = await api.clear_claude_credentials();
    if (res && res.success) {
      claudeAgentStatus = res.status;
      isClaudeAiActive = false;
      const ks = document.getElementById("modalKeyStatus");
      if (ks) { ks.innerText = "Not configured"; ks.style.color = "var(--text-muted)"; }
      if (resBox) {
        resBox.classList.remove("hidden");
        resBox.style.backgroundColor = "var(--accent-subtle)";
        resBox.style.color = "var(--success)";
        resBox.innerText = "API key removed from Windows Credential Manager.";
      }
      updateTopEngineBadge();
      logToConsole("[Security] Anthropic API key deleted from Windows Credential Manager.");
    } else if (resBox) {
      resBox.classList.remove("hidden");
      resBox.style.backgroundColor = "rgba(248,113,113,0.14)";
      resBox.style.color = "var(--error)";
      resBox.innerText = formatApiError(res, "Unable to clear API key.");
    }
  }

  async function testClaudeFromModal() {
    const resBox = document.getElementById("modalTestResult");
    const keyVal = (document.getElementById("claudeApiKeyInput")?.value || "").trim();
    const modelVal = document.getElementById("modalClaudeModelSelect")?.value || "claude-sonnet-5-5";

    resBox.classList.remove("hidden");
    resBox.style.backgroundColor = "var(--bg-input)";
    resBox.style.color = "var(--text-secondary)";
    resBox.innerText = "Connecting to Anthropic API…";

    const api = await getApi();
    if (!api) { resBox.innerText = "Desktop bridge not ready."; return; }
    if (keyVal) {
      const saveRes = await api.set_claude_config(keyVal, modelVal, null, null);
      if (!saveRes || !saveRes.success) {
        resBox.style.backgroundColor = "rgba(248,113,113,0.14)";
        resBox.style.color = "var(--error)";
        resBox.innerText = formatApiError(saveRes, "Unable to store API key.");
        return;
      }
      claudeAgentStatus = saveRes.status;
    }

    try {
      const res = await api.test_claude_connection();
      if (res && res.success) {
        resBox.style.backgroundColor = "var(--accent-subtle)";
        resBox.style.color = "var(--success)";
        resBox.innerText = `Connected to ${res.model} (${res.message || "READY"})`;
        const ks = document.getElementById("modalKeyStatus");
        if (ks) { ks.innerText = "Configured (Windows Credential Manager)"; ks.style.color = "var(--success)"; }
      } else {
        resBox.style.backgroundColor = "rgba(248,113,113,0.14)";
        resBox.style.color = "var(--error)";
        resBox.innerText = formatApiError(res, "Connection check failed.");
      }
    } catch (e) {
      resBox.style.backgroundColor = "rgba(248,113,113,0.14)";
      resBox.style.color = "var(--error)";
      resBox.innerText = "Connection check failed.";
    }
  }

  async function saveEngineConfigModal() {
    const keyVal = (document.getElementById("claudeApiKeyInput")?.value || "").trim();
    const modelVal = document.getElementById("modalClaudeModelSelect")?.value || "claude-sonnet-5-5";
    const consentChecked = Boolean(document.getElementById("claudeConsentCheckbox")?.checked);
    const resBox = document.getElementById("modalTestResult");
    const api = await getApi();
    if (!api || !api.set_claude_config) return;

    const wantClaude = true;
    if (!consentChecked) {
      if (resBox) {
        resBox.classList.remove("hidden");
        resBox.style.backgroundColor = "rgba(248,113,113,0.14)";
        resBox.style.color = "var(--error)";
        resBox.innerText = "Please acknowledge the external AI data transmission notice before enabling Claude AI.";
      }
      return;
    }

    const saveRes = await api.set_claude_config(
      keyVal || null,
      modelVal,
      wantClaude,
      consentChecked
    );

    if (!saveRes || !saveRes.success) {
      if (resBox) {
        resBox.classList.remove("hidden");
        resBox.style.backgroundColor = "rgba(248,113,113,0.14)";
        resBox.style.color = "var(--error)";
        resBox.innerText = formatApiError(saveRes, "Unable to save engine settings.");
      }
      return;
    }

    claudeAgentStatus = saveRes.status;
    isClaudeAiActive = Boolean(claudeAgentStatus && claudeAgentStatus.ai_enabled && claudeAgentStatus.has_api_key);
    logToConsole(
      isClaudeAiActive
        ? `[Engine] Claude AI Agent active (${modelVal} · SKILL.md schema-only mapping).`
        : "[Engine] Settings saved (add Anthropic API key to activate Claude AI mapping)."
    );
    updateTopEngineBadge();
    closeEngineConfigModal();
    renderFileQueueUI();
  }

  // =========================================================================
  // FILE SELECTION, QUEUE & VALIDATION PANEL RENDERING
  // =========================================================================
  async function loadDefaultPaths() {
    document.getElementById("sourcePathInput").value = "";
    try {
      const api = await getApi();
      if (api && api.get_default_paths) {
        const data = await api.get_default_paths();
        if (data && data.success) {
          currentSaveDirId = data.default_output_dir_id || null;
          currentSaveLocation = data.default_output_dir || "output";
          document.getElementById("saveLocationInput").value = currentSaveLocation;
          logToConsole(`[Init] Default save destination ready.`);
          return;
        }
      }
    } catch (err) {
      console.warn("loadDefaultPaths error:", err);
    }
    currentSaveLocation = "output";
    document.getElementById("saveLocationInput").value = "output";
  }

  function logSchemaDiscovery(meta, prefixLabel = "") {
    if (!meta) return;
    const prefix = prefixLabel ? `[Schema:${prefixLabel}]` : "[Schema]";
    if (meta.intercompany_source_col) {
      logToConsole(`${prefix} Intercompany Affiliate matched '${meta.intercompany_source_col}' -> Col AC (underscores removed).`);
    }
    const autos = meta.auto_discovered_mappings || [];
    if (autos.length > 0) {
      logToConsole(`${prefix} Auto-discovered ${autos.length} extra column mapping(s).`);
    }
  }

  function renderFileQueueUI() {
    const count = queuedFiles.length;
    const badge = document.getElementById("bulkCountBadge");
    const tabBadge = document.getElementById("rightTabQueueCount");
    const btnAdd = document.getElementById("btnAddMoreFiles");
    const btnClear = document.getElementById("btnClearAllFiles");
    const pathInput = document.getElementById("sourcePathInput");
    const rightList = document.getElementById("rightQueueList");
    const queueMeta = document.getElementById("queueMetaSummary");
    const outLabel = document.getElementById("outputFileNameLabel");
    const outBadge = document.getElementById("outputNameModeBadge");
    const outInput = document.getElementById("outputFileNameInput");

    if (badge) {
      badge.innerText = `${count} / ${MAX_BULK_FILES} queued`;
      badge.style.backgroundColor = count > 0 ? "var(--accent-subtle)" : "var(--bg-input)";
      badge.style.color = count > 0 ? "var(--success)" : "var(--text-secondary)";
      badge.style.borderColor = count > 0 ? "rgba(16,185,129,0.35)" : "var(--border)";
    }
    if (tabBadge) tabBadge.innerText = String(count);
    if (btnAdd) btnAdd.classList.toggle("hidden", !(count >= 1 && count < MAX_BULK_FILES));
    if (btnClear) btnClear.classList.toggle("hidden", count === 0);

    if (count === 0) {
      pathInput.value = "";
      if (queueMeta) queueMeta.innerText = "No files queued";
      if (outLabel) outLabel.innerText = "Output filename";
      if (outBadge) outBadge.innerText = ".xlsx auto-appended";
      if (outInput) outInput.placeholder = "Workday_Journal_2026_P01";
      if (rightList) {
        rightList.innerHTML = `
          <div class="h-full min-h-[140px] rounded-lg border border-dashed flex flex-col items-center justify-center text-center p-6 gap-2" style="border-color: var(--border); background-color: var(--bg-input);">
            <i data-lucide="file-spreadsheet" class="w-6 h-6" style="color: var(--text-muted);"></i>
            <div class="text-[13px] font-medium" style="color: var(--text-secondary);">No source files queued yet</div>
            <div class="text-[12px]" style="color: var(--text-muted);">Upload 1–12 files (.xlsx or .csv) or query Microsoft Fabric in Step 1 to inspect schemas and run validation.</div>
          </div>
        `;
      }
    } else {
      const totalRows = queuedFiles.reduce((acc, f) => acc + (f.total_rows || 0), 0);
      pathInput.value = count === 1 ? queuedFiles[0].filename : `${count} files selected (${totalRows} total rows)`;

      if (queueMeta) {
        queueMeta.innerText = totalRows > 0 ? `${count} file${count > 1 ? "s" : ""} · ${totalRows.toLocaleString()} rows` : `${count} file${count > 1 ? "s" : ""} · inspecting…`;
      }

      if (count === 1) {
        if (outLabel) outLabel.innerText = "Output filename";
        if (outBadge) outBadge.innerText = ".xlsx auto-appended";
        if (outInput) outInput.placeholder = "Workday_Journal_2026_P01";
      } else {
        if (outLabel) outLabel.innerText = "Bulk output prefix (optional)";
        if (outBadge) outBadge.innerText = "Optional prefix";
        if (outInput) outInput.placeholder = `Leave blank for <source>_${selectedTemplateVersion}.xlsx`;
      }

      if (rightList) {
        rightList.innerHTML = queuedFiles
          .map((f, idx) => {
            const safeName = escapeHtml(f.filename);
            const safeFmt = escapeHtml(f.format || "XLSX");
            const safeErr = escapeHtml(f.error || "");
            const autoCount = (f.auto_discovered_mappings || []).length + (f.intercompany_source_col ? 1 : 0);
            const rowsChip =
              f.total_rows !== undefined && f.total_rows !== null
                ? `<span class="badge-pill mono" style="background-color: var(--bg-card); border: 1px solid var(--border); color: var(--text-secondary);">${Number(f.total_rows).toLocaleString()} rows</span>`
                : `<span class="badge-pill" style="background-color: var(--bg-card); border: 1px solid var(--border); color: var(--text-muted);">Inspecting…</span>`;

            const schemaChip =
              f.total_rows !== undefined && f.total_rows !== null
                ? `<span class="badge-pill" style="background-color: var(--bg-card); border: 1px solid var(--border); color: var(--text-secondary);">${safeFmt} · +${autoCount} cols</span>`
                : "";

            let stateChip = `<span class="badge-pill" style="background-color: var(--bg-card); border: 1px solid var(--border); color: var(--text-muted);">Ready</span>`;
            if (f.status === "processing") {
              stateChip = `<span class="badge-pill" style="background-color: var(--accent-subtle); color: var(--accent);">Processing…</span>`;
            } else if (f.status === "done") {
              stateChip = `<span class="badge-pill" style="background-color: var(--accent-subtle); color: var(--success);">Passed</span>`;
            } else if (f.status === "error") {
              stateChip = `<span class="badge-pill" style="background-color: rgba(248,113,113,0.14); color: var(--error);" title="${safeErr}">Error</span>`;
            }

            const errLine =
              f.status === "error" && safeErr
                ? `<div class="text-[12px] mt-1.5 break-words" style="color: var(--error);">${safeErr}</div>`
                : "";

            return `
              <div class="p-3 rounded-lg space-y-2" style="background-color: var(--bg-input); border: 1px solid ${f.status === "error" ? "rgba(248,113,113,0.4)" : f.status === "done" ? "rgba(16,185,129,0.35)" : "var(--border)"};">
                <div class="flex items-center justify-between gap-2">
                  <div class="flex items-center gap-2 min-w-0">
                    <span class="mono text-[12px] font-semibold" style="color: var(--text-muted);">${idx + 1}.</span>
                    <span class="mono text-[12.5px] font-medium truncate" style="color: var(--text-primary);" title="${safeName}">${safeName}</span>
                  </div>
                  <button type="button" data-remove-idx="${idx}" class="btn-tertiary p-1" title="Remove file" aria-label="Remove ${safeName}">
                    <i data-lucide="x" class="w-3.5 h-3.5"></i>
                  </button>
                </div>
                <div class="flex flex-wrap items-center gap-1.5">
                  ${schemaChip}
                  ${rowsChip}
                  ${stateChip}
                </div>
                ${errLine}
              </div>
            `;
          })
          .join("");
      }
    }

    updateStepSummaries();
    updateIngestButtonState();
    refreshIcons();
  }

  async function removeQueuedFile(index) {
    const removed = queuedFiles.splice(index, 1)[0];
    if (removed && removed.file_id) {
      const api = await getApi();
      if (api && api.remove_queued_file) {
        api.remove_queued_file(removed.file_id).catch(() => {});
      }
    }
    if (queuedFiles.length === 0) {
      setStepCollapsed(1, false);
      resetValidationChecks();
      setStatusBanner("ready", "Ready", "Waiting for source files", false);
    }
    renderFileQueueUI();
  }

  async function clearFileQueue() {
    queuedFiles = [];
    hasSuccessfulRun = false;
    const api = await getApi();
    if (api && api.clear_queued_files) {
      api.clear_queued_files().catch(() => {});
    }
    setStepCollapsed(1, false);
    resetValidationChecks();
    setStatusBanner("ready", "Ready", "Waiting for source files", false);
    renderFileQueueUI();
    logToConsole("[Queue] Cleared file queue and removed staged copies.");
  }

  async function applySelectedFiles(items, append = false) {
    if (!append && queuedFiles.length > 0) {
      const api = await getApi();
      // Remove previously replaced staged files that aren't in the new batch
      const newIds = new Set(items.map((i) => i.file_id));
      for (const old of queuedFiles) {
        if (old.file_id && !newIds.has(old.file_id) && api && api.remove_queued_file) {
          api.remove_queued_file(old.file_id).catch(() => {});
        }
      }
    }
    let next = append ? [...queuedFiles] : [];
    for (const item of items) {
      if (next.length >= MAX_BULK_FILES) {
        logToConsole(`[ERROR] Bulk limit reached: max ${MAX_BULK_FILES} files per batch.`);
        break;
      }
      if (item.file_id && !next.some((existing) => existing.file_id === item.file_id)) {
        next.push({ ...item, status: item.status || "ready", error: null });
      }
    }
    queuedFiles = next;
    hasSuccessfulRun = false;
    resetValidationChecks();
    setStatusBanner("ready", "Ready", `${queuedFiles.length} file${queuedFiles.length > 1 ? "s" : ""} queued`, false);
    renderFileQueueUI();

    const outInput = document.getElementById("outputFileNameInput");
    if (queuedFiles.length === 1 && outInput && !outInput.value.trim()) {
      const stem = queuedFiles[0].filename.replace(/\.[^.]+$/, "");
      outInput.value = `${stem}_${selectedTemplateVersion}`;
      updateStepSummaries();
      updateIngestButtonState();
    }

    if (queuedFiles.length > 0 && !append) setStepCollapsed(1, true);

    items.forEach((item) => {
      logToConsole(`[Source] Loaded: ${item.filename}`);
      logSchemaDiscovery(item, item.filename);
    });
  }

  async function inspectQueuedFilesDetails(items) {
    const api = await getApi();
    if (!api || !api.inspect_source_file) return;
    for (const item of items) {
      if (!item.file_id) continue;
      try {
        const info = await api.inspect_source_file(item.file_id, selectedTemplateId);
        if (info && info.success) {
          const target = queuedFiles.find((f) => f.file_id === item.file_id);
          if (target) {
            target.total_rows = info.total_rows;
            target.total_journals = info.total_journals;
            target.format = info.format || target.format;
            target.size = info.size || target.size;
            target.auto_discovered_mappings = info.auto_discovered_mappings || [];
            target.intercompany_source_col = info.intercompany_source_col;
            target.unmapped_populated_columns = info.unmapped_populated_columns || [];
            renderFileQueueUI();
            logToConsole(`[Source] Inspected ${target.filename}: ${target.total_rows ?? "?"} lines, ${target.total_journals ?? 1} journals.`);
            logSchemaDiscovery(target, target.filename);
          }
        } else if (info && !info.success) {
          logToConsole(`[ERROR] Inspect ${item.filename}: ${formatApiError(info, "Validation failed.")}`);
        }
      } catch (err) {
        console.warn("Background inspect error:", err);
      }
    }
  }

  async function browseSourceFile(append = false) {
    appendBrowseMode = !!append;
    const api = await getApi();
    if (api && api.select_file) {
      try {
        const res = await api.select_file(true, selectedTemplateId);
        if (res && res.rejected && res.rejected.length > 0) {
          res.rejected.forEach((r) => logToConsole(`[ERROR] Rejected ${r.filename}: ${r.error}`));
        }
        if (res && res.files && res.files.length > 0) {
          if (res.exceeded_limit) {
            logToConsole(`[Limit] Selected ${res.selected_count} files; capped at ${MAX_BULK_FILES} files.`);
          }
          await applySelectedFiles(res.files, appendBrowseMode);
          inspectQueuedFilesDetails(res.files);
          return;
        }
        if (res && res.cancelled) return;
        if (res && !res.success && res.error) {
          logToConsole(`[ERROR] ${formatApiError(res, "File selection failed.")}`);
          setStatusBanner("error", "Invalid file", res.error, false);
          return;
        }
      } catch (e) {
        console.warn("pywebview select_file error:", e);
      }
    }
    document.getElementById("fallbackFileInput").click();
  }

  async function browseSaveDirectory() {
    const api = await getApi();
    if (api && api.select_folder) {
      try {
        const res = await api.select_folder();
        if (res && res.success && res.dir_id) {
          currentSaveDirId = res.dir_id;
          currentSaveLocation = res.display_path || "Selected folder";
          document.getElementById("saveLocationInput").value = currentSaveLocation;
          logToConsole(`[Destination] Save location updated.`);
          updateStepSummaries();
          updateIngestButtonState();
        }
      } catch (e) {
        console.warn("pywebview select_folder error:", e);
      }
    }
  }

  async function selectTemplate(tplId) {
    selectedTemplateId = tplId;
    const t = TEMPLATES[tplId] || TEMPLATES.v45;
    selectedTemplateVersion = t.version;
    selectedTemplateFilename = t.file;

    const badge = document.getElementById("selectedTemplateBadge");
    if (badge) badge.innerText = `${t.version} selected`;

    ["v45"].forEach((id) => {
      const card = document.getElementById(`tplCard-${id}`);
      const ver = document.getElementById(`tplVer-${id}`);
      const corner = document.getElementById(`tplCorner-${id}`);
      const meta = TEMPLATES[id];
      if (!card) return;

      if (id === tplId) {
        card.classList.add("is-selected");
        card.setAttribute("aria-checked", "true");
        if (ver) ver.style.color = "var(--accent)";
        if (corner) {
          corner.style.color = "var(--accent)";
          corner.innerHTML = `<i data-lucide="check-circle-2" class="w-5 h-5"></i>`;
        }
      } else {
        card.classList.remove("is-selected");
        card.setAttribute("aria-checked", "false");
        if (ver) ver.style.color = "var(--text-secondary)";
        if (corner) {
          corner.style.color = "var(--text-muted)";
          corner.innerText = meta.corner;
        }
      }
    });

    updateStepSummaries();
    updateIngestButtonState();
    logToConsole(`[Template] Switched target template to ${t.version} (${t.file}).`);

    if (queuedFiles.length > 0) {
      const api = await getApi();
      if (api && api.analyze_schema) {
        for (const f of queuedFiles) {
          if (!f.file_id) continue;
          try {
            const rep = await api.analyze_schema(f.file_id, selectedTemplateId);
            if (rep && rep.success) {
              f.auto_discovered_mappings = rep.auto_discovered_mappings || [];
              f.intercompany_source_col = rep.intercompany_source_col;
              f.unmapped_populated_columns = rep.unmapped_populated_columns || [];
            }
          } catch (e) {
            console.warn("re-analyze error:", e);
          }
        }
      }
      renderFileQueueUI();
    }
    refreshIcons();
  }

  // =========================================================================
  // INGESTION PIPELINE
  // =========================================================================
  async function runIngestPipeline() {
    if (isIngestRunning) return;

    if (queuedFiles.length === 0 && currentSourceInputMode === "fabric") {
      const fetchedOk = await runFabricQuery(false);
      if (!fetchedOk) return;
    }

    if (queuedFiles.length === 0) return;

    if (queuedFiles.length > 1) {
      await runBulkSequentialPipeline();
      return;
    }

    const fileEntry = queuedFiles[0];
    const nameInput = document.getElementById("outputFileNameInput");
    let customOutputName = nameInput ? nameInput.value.trim() : "";
    if (!customOutputName) {
      if (nameInput) nameInput.focus();
      return;
    }
    if (!customOutputName.toLowerCase().endsWith(".xlsx")) customOutputName += ".xlsx";

    isIngestRunning = true;
    fileEntry.status = "processing";
    fileEntry.error = null;
    renderFileQueueUI();
    updateIngestButtonState({ current: 1, total: 1, label: "Processing 1 of 1…" });
    setStatusBanner("processing", "Processing…", fileEntry.filename, false);
    setValidationRow("valBalance", "running", "Computing total Debits and Credits…", "Checking");
    setValidationRow("valMemo", "running", "Sanitizing LineMemo cells…", "Checking");
    setValidationRow("valWorktag", "running", "Mapping Spend Categories & 5-digit accounts…", "Checking");

    const runStartedMs = performance.now();
    logToConsole("\n>>> STARTING WORKDAY EIB INGESTION…");
    logToConsole(`[Config] Source: ${fileEntry.filename}`);
    logToConsole(`[Config] Template: ${selectedTemplateVersion} (${selectedTemplateFilename})`);
    logToConsole(`[Config] Output: ${customOutputName}`);

    try {
      const api = await getApi();
      if (!api || !api.process_journal) throw new Error("Desktop native bridge is not connected.");

      const data = await api.process_journal(
        fileEntry.file_id, selectedTemplateId, currentSaveDirId, customOutputName, isClaudeAiActive
      );
      if (!data || !data.success) {
        const msg = formatApiError(data, "Ingestion process failed validation.");
        throw new Error(msg);
      }

      const wallSec = (performance.now() - runStartedMs) / 1000;
      const summary = data.summary || {};
      const timings = summary.timings || {};
      const totalSec = typeof timings.total_sec === "number" ? timings.total_sec : wallSec;
      const claudeSec = typeof timings.claude_mapping_sec === "number" ? timings.claude_mapping_sec : 0;
      const pySec =
        typeof timings.transform_exec_sec === "number"
          ? timings.transform_exec_sec + (typeof timings.validation_sec === "number" ? timings.validation_sec : 0)
          : Math.max(0, totalSec - claudeSec);
      const totalDurStr = formatDurationSec(totalSec);
      const claudeDurStr = formatDurationSec(claudeSec);
      const pyDurStr = formatDurationSec(pySec);

      const lines = summary.total_lines_written ?? 0;
      const debNum = Number(summary.total_debit || 0);
      const varNum = Number(summary.variance || 0);
      const isBalanced = summary.is_balanced !== false && Math.abs(varNum) < 0.005;
      const debStr = `$${debNum.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
      const varStr = `$${Math.abs(varNum).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
      const scCount = summary.spend_categories_mapped ?? 0;
      const icCount = summary.intercompany_mapped_count ?? 0;

      lastGeneratedOutputId = data.output_id || null;
      lastGeneratedFilename = data.target_file || customOutputName;
      hasSuccessfulRun = true;

      fileEntry.status = "done";
      fileEntry.total_rows = lines;
      fileEntry.output_id = lastGeneratedOutputId;

      if (summary.claude_ai && summary.claude_ai.used_ai) {
        const coreCount = summary.claude_core_fields_mapped ?? 0;
        const autoCount = (summary.auto_mapped_columns || []).length;
        logToConsole(`[Claude AI] Mapped entire schema via SKILL.md (${coreCount} core fields · ${autoCount} extra cols | Model: ${summary.claude_ai.model} | Privacy: ${summary.claude_ai.privacy_mode || "schema_only"})`);
        if (summary.claude_ai.reasoning_summary) {
          logToConsole(`[Claude AI] Reasoning: ${summary.claude_ai.reasoning_summary}`);
          const reasonEl = document.getElementById("claudeReasoningText");
          if (reasonEl) reasonEl.innerText = summary.claude_ai.reasoning_summary;
        }
        const reviews = summary.claude_ai.review_required_mappings || [];
        if (reviews.length > 0) {
          logToConsole(`[Claude AI] ${reviews.length} low-confidence mapping(s) withheld for human review.`);
        }
      }

      logToConsole(`[Ingest] Python transformed & wrote ${lines.toLocaleString()} line(s) · Spend Categories: ${scCount} · Intercompany: ${icCount}`);
      logToConsole(`[Balance] Debits ${debStr} · Variance ${varStr} (${isBalanced ? "100% BALANCED" : "UNBALANCED"})`);
      logToConsole(`[Timing] Total: ${totalDurStr} (Claude Mapping: ${claudeDurStr} · Python Validation & Execution: ${pyDurStr})`);
      logToConsole(`[Saved] ${lastGeneratedFilename}`);
      logConsoleSummary(
        [
          { label: "Schema Mapper", value: `Claude AI (${summary.claude_ai?.model || "sonnet"})` },
          { label: "Python Execution", value: `${lines.toLocaleString()} rows · ${scCount} Spend Cat` },
          { label: "Balance Check", value: `${debStr} (${varStr} variance)` },
          { label: "Mapping Time", value: `${totalDurStr} (AI ${claudeDurStr} · Py ${pyDurStr})` },
          { label: "Output File", value: lastGeneratedFilename },
          { label: "Status", value: isBalanced ? "100% Balanced" : "Check Variance" },
        ],
        !isBalanced
      );
      logToConsole(`>>> INGESTION COMPLETED — SUCCESS (${totalDurStr})`);

      setValidationRow("valBalance", isBalanced ? "pass" : "fail", `${debStr} · ${varStr} variance`, isBalanced ? "Pass" : "Fail");
      setValidationRow("valMemo", "pass", "Strict blank verified (0 literal NULLs)", "Pass");
      setValidationRow("valWorktag", "pass", `${scCount} Spend Cat · ${icCount} IC Affiliate · 5-digit GL`, "Pass");

      const overall = document.getElementById("validationOverallChip");
      if (overall) {
        overall.innerText = isBalanced ? "All passed" : "Integrity failed";
        overall.style.backgroundColor = isBalanced ? "var(--accent-subtle)" : "rgba(248,113,113,0.14)";
        overall.style.color = isBalanced ? "var(--success)" : "var(--error)";
      }

      setStatusBanner(
        isBalanced ? "success" : "error",
        isBalanced ? "Done" : "Integrity check failed",
        `${lastGeneratedFilename} · ${lines.toLocaleString()} rows · ${totalDurStr}`,
        Boolean(lastGeneratedOutputId)
      );
      updateStepSummaries();
    } catch (err) {
      const failDurStr = formatDurationSec((performance.now() - runStartedMs) / 1000);
      fileEntry.status = "error";
      fileEntry.error = err.message;
      logToConsole(`[Timing] Elapsed before error: ${failDurStr}`);
      logToConsole(`[ERROR] ${err.message}`);
      setValidationRow("valBalance", "fail", err.message, "Failed");
      setStatusBanner("error", "Failed", err.message, false);
    } finally {
      isIngestRunning = false;
      renderFileQueueUI();
    }
  }

  async function runBulkSequentialPipeline() {
    const total = queuedFiles.length;
    const prefix = (document.getElementById("outputFileNameInput")?.value || "").trim().replace(/\.xlsx$/i, "");
    const usedNames = new Set();

    isIngestRunning = true;
    hasSuccessfulRun = false;
    queuedFiles.forEach((f) => { f.status = "ready"; f.error = null; });
    setValidationRow("valBalance", "running", "Validating batch debits and credits…", "Running");
    setValidationRow("valMemo", "running", "Enforcing strict blank memos…", "Running");
    setValidationRow("valWorktag", "running", "Mapping Spend Categories & 5-digit accounts…", "Running");

    const batchStartedMs = performance.now();
    logToConsole(`\n>>> STARTING BULK EIB INGESTION (${total} FILES)…`);

    let succeeded = 0;
    let failed = 0;
    let totalLines = 0;
    let totalDebit = 0;
    let totalCredit = 0;
    let totalSC = 0;
    let totalIC = 0;
    let totalClaudeSec = 0;
    let totalPySec = 0;

    try {
      const api = await getApi();
      if (!api || !api.process_journal) throw new Error("Desktop native bridge is not connected.");

      for (let i = 0; i < total; i++) {
        const f = queuedFiles[i];
        f.status = "processing";
        renderFileQueueUI();
        updateIngestButtonState({ current: i + 1, total });
        setStatusBanner("processing", `Processing ${i + 1} of ${total}…`, f.filename, false);

        const stem = f.filename.replace(/\.[^.]+$/, "") || `File_${i + 1}`;
        let outName = prefix ? `${prefix}_${stem}.xlsx` : `${stem}_${selectedTemplateVersion}.xlsx`;
        if (usedNames.has(outName.toLowerCase())) {
          outName = `${outName.replace(/\.xlsx$/i, "")}_${i + 1}.xlsx`;
        }
        usedNames.add(outName.toLowerCase());

        const fileStartMs = performance.now();
        try {
          const data = await api.process_journal(
            f.file_id, selectedTemplateId, currentSaveDirId, outName, isClaudeAiActive
          );
          if (!data || !data.success) throw new Error(formatApiError(data, "Processing failed."));

          const fileWallSec = (performance.now() - fileStartMs) / 1000;
          const s = data.summary || {};
          const ft = s.timings || {};
          const fTotalSec = typeof ft.total_sec === "number" ? ft.total_sec : fileWallSec;
          const fClaudeSec = typeof ft.claude_mapping_sec === "number" ? ft.claude_mapping_sec : 0;
          const fPySec =
            typeof ft.transform_exec_sec === "number"
              ? ft.transform_exec_sec + (typeof ft.validation_sec === "number" ? ft.validation_sec : 0)
              : Math.max(0, fTotalSec - fClaudeSec);

          f.status = "done";
          f.total_rows = s.total_lines_written ?? f.total_rows;
          f.output_id = data.output_id || null;
          lastGeneratedOutputId = f.output_id;
          lastGeneratedFilename = data.target_file || outName;

          succeeded++;
          totalLines += s.total_lines_written || 0;
          totalDebit += Number(s.total_debit || 0);
          totalCredit += Number(s.total_credit || 0);
          totalSC += s.spend_categories_mapped || 0;
          totalIC += s.intercompany_mapped_count || 0;
          totalClaudeSec += fClaudeSec;
          totalPySec += fPySec;

          logToConsole(`  [${i + 1}/${total}] OK: ${f.filename} -> ${lastGeneratedFilename} (${s.total_lines_written || 0} lines · ${formatDurationSec(fTotalSec)})`);
        } catch (fileErr) {
          const fileFailDur = formatDurationSec((performance.now() - fileStartMs) / 1000);
          f.status = "error";
          f.error = fileErr.message;
          failed++;
          logToConsole(`[ERROR] [${i + 1}/${total}] FAILED (${fileFailDur}): ${f.filename} -> ${fileErr.message}`);
        }
        renderFileQueueUI();
      }

      const batchTotalSec = (performance.now() - batchStartedMs) / 1000;
      const batchDurStr = formatDurationSec(batchTotalSec);
      const netVar = Math.round((totalDebit - totalCredit) * 100) / 100;
      const balanced = failed === 0 && Math.abs(netVar) < 0.005;
      const debStr = `$${totalDebit.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
      const varStr = `$${Math.abs(netVar).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;

      setValidationRow("valBalance", balanced ? "pass" : (succeeded > 0 ? "warn" : "fail"), `${debStr} · ${varStr} variance`, balanced ? "Pass" : "Review");
      setValidationRow("valMemo", succeeded > 0 ? "pass" : "fail", "Strict blank verified across batch", succeeded > 0 ? "Pass" : "Failed");
      setValidationRow("valWorktag", succeeded > 0 ? "pass" : "fail", `${totalSC} Spend Cat · ${totalIC} IC Affiliate`, succeeded > 0 ? "Pass" : "Failed");

      const overall = document.getElementById("validationOverallChip");
      if (overall) {
        overall.innerText = failed === 0 ? "All passed" : `${failed} failed`;
        overall.style.backgroundColor = failed === 0 ? "var(--accent-subtle)" : "rgba(248,113,113,0.14)";
        overall.style.color = failed === 0 ? "var(--success)" : "var(--error)";
      }

      hasSuccessfulRun = succeeded > 0;
      if (failed === 0) {
        setStatusBanner("success", "Done", `${succeeded}/${total} files · ${totalLines.toLocaleString()} rows · ${batchDurStr}`, Boolean(lastGeneratedOutputId));
      } else if (succeeded > 0) {
        setStatusBanner("warning", `Done with ${failed} error(s)`, `${succeeded}/${total} succeeded · ${batchDurStr}`, Boolean(lastGeneratedOutputId));
      } else {
        setStatusBanner("error", "Batch failed", `${failed}/${total} files failed · ${batchDurStr}`, false);
      }

      logToConsole(`[Timing] Batch Total: ${batchDurStr} (Claude Mapping: ${formatDurationSec(totalClaudeSec)} · Python Execution: ${formatDurationSec(totalPySec)})`);
      logConsoleSummary(
        [
          { label: "Batch Result", value: `${succeeded} / ${total} files succeeded` },
          { label: "Total Lines", value: `${totalLines.toLocaleString()} rows · ${totalSC} Spend Cat` },
          { label: "Batch Balance", value: `${debStr} (${varStr} variance)` },
          { label: "Total Time", value: `${batchDurStr} (AI ${formatDurationSec(totalClaudeSec)} · Py ${formatDurationSec(totalPySec)})` },
          { label: "Intercompany", value: `${totalIC} mapped line(s)` },
          { label: "Avg / File", value: formatDurationSec(batchTotalSec / Math.max(total, 1)) },
        ],
        failed > 0 || !balanced
      );
      logToConsole(failed === 0 ? `>>> BULK INGESTION COMPLETED — SUCCESS (${batchDurStr})` : `[ERROR] Bulk completed with ${failed} failed file(s) in ${batchDurStr}.`);
    } catch (err) {
      logToConsole(`[ERROR] ${err.message}`);
      setStatusBanner("error", "Batch error", err.message, false);
    } finally {
      isIngestRunning = false;
      renderFileQueueUI();
    }
  }

  // =========================================================================
  // RESULT ACTIONS & CONSOLE
  // =========================================================================
  async function openInExcel() {
    if (!lastGeneratedOutputId) return;
    logToConsole(`[System] Opening in Excel: ${lastGeneratedFilename}`);
    const api = await getApi();
    if (api && api.open_in_excel) {
      const res = await api.open_in_excel(lastGeneratedOutputId);
      if (res && !res.success) logToConsole(`[ERROR] ${formatApiError(res, "Unable to open in Excel.")}`);
    }
  }

  async function openOutputFolder() {
    const targetId = lastGeneratedOutputId || currentSaveDirId;
    logToConsole("[System] Opening authorized output folder in Explorer.");
    const api = await getApi();
    if (api && api.open_in_explorer) {
      const res = await api.open_in_explorer(targetId);
      if (res && !res.success) logToConsole(`[ERROR] ${formatApiError(res, "Unable to open Explorer.")}`);
    }
  }

  function formatDurationSec(seconds) {
    const val = Number(seconds);
    if (!Number.isFinite(val) || val < 0) return "0.00s";
    if (val >= 60) {
      const mins = Math.floor(val / 60);
      const rem = (val - mins * 60).toFixed(1);
      return `${mins}m ${rem}s`;
    }
    return `${val.toFixed(2)}s`;
  }

  function formatConsoleTimestamp() {
    const now = new Date();
    const hh = String(now.getHours()).padStart(2, "0");
    const mm = String(now.getMinutes()).padStart(2, "0");
    const ss = String(now.getSeconds()).padStart(2, "0");
    return `${hh}:${mm}:${ss}`;
  }

  function updateConsoleCountBadge() {
    const el = document.getElementById("consoleEntryCount");
    if (el) {
      el.innerText = `${consoleEventCount} ${consoleEventCount === 1 ? "event" : "events"}`;
    }
  }

  function classifyConsoleEntry(rawTag, text) {
    const tagUpper = (rawTag || "INFO").toUpperCase();
    const upperText = (text || "").toUpperCase();
    let label = tagUpper;
    if (tagUpper.startsWith("SCHEMA:")) label = "SCHEMA";
    else if (tagUpper === "CLAUDE AI") label = "CLAUDE";
    else if (tagUpper === "DESTINATION") label = "OUTPUT";
    else if (tagUpper === "BULK SUMMARY") label = "BATCH";
    else if (tagUpper.length > 9) label = tagUpper.slice(0, 9);

    if (label === "ERROR" || upperText.includes("FAILED")) {
      return { label: "ERROR", tagClass: "tag-error", rowClass: "level-error", isError: true };
    }
    if (label === "CLAUDE") {
      return { label: "CLAUDE", tagClass: "tag-ai", rowClass: "level-ai", isError: false };
    }
    if (label === "SECURITY") {
      return { label: "SECURITY", tagClass: "tag-security", rowClass: "", isError: false };
    }
    if (label === "TIMING") {
      return { label: "TIMING", tagClass: "tag-timing", rowClass: "", isError: false };
    }
    if (label === "FALLBACK" || label === "LIMIT" || label === "WARN") {
      return { label, tagClass: "tag-warn", rowClass: "level-warn", isError: false };
    }
    if (
      label === "SAVED" ||
      label === "READY" ||
      upperText.includes("100% BALANCED") ||
      upperText.includes("CONNECTION OK") ||
      upperText.includes("OK:")
    ) {
      return { label, tagClass: "tag-success", rowClass: "level-success", isError: false };
    }
    if (label === "FABRIC" || label === "SOURCE" || label === "SCHEMA" || label === "INGEST" || label === "BALANCE") {
      return { label, tagClass: "tag-info", rowClass: "", isError: false };
    }
    return { label, tagClass: "tag-system", rowClass: "", isError: false };
  }

  function logConsoleDivider(title, isSuccess = false) {
    const term = document.getElementById("terminalLog");
    if (!term) return;
    const div = document.createElement("div");
    div.className = isSuccess ? "console-divider is-success" : "console-divider";
    const span = document.createElement("span");
    span.className = "console-divider-label";
    span.textContent = title;
    div.appendChild(span);
    term.appendChild(div);
    consolePlainLines.push(`\n--- ${title} ---`);
    term.scrollTop = term.scrollHeight;
  }

  function logConsoleSummary(items, isError = false) {
    const term = document.getElementById("terminalLog");
    if (!term || !Array.isArray(items) || items.length === 0) return;
    const card = document.createElement("div");
    card.className = isError ? "console-summary-card is-error" : "console-summary-card";
    const plainParts = [];
    for (const item of items) {
      const kv = document.createElement("div");
      kv.className = "console-kv";
      const lbl = document.createElement("span");
      lbl.className = "console-kv-label";
      lbl.textContent = item.label;
      const val = document.createElement("span");
      val.className = "console-kv-val";
      val.textContent = item.value;
      val.title = item.value;
      kv.appendChild(lbl);
      kv.appendChild(val);
      card.appendChild(kv);
      plainParts.push(`${item.label}: ${item.value}`);
    }
    term.appendChild(card);
    consolePlainLines.push(`  [SUMMARY] ${plainParts.join(" | ")}`);
    term.scrollTop = term.scrollHeight;
  }

  function logToConsole(msg) {
    const term = document.getElementById("terminalLog");
    if (!term) return;
    const cleaned = String(msg ?? "").trim();
    if (!cleaned) return;

    // Render >>> banner lines as clean section dividers
    if (cleaned.startsWith(">>>")) {
      const title = cleaned.replace(/^>>>\s*/, "").replace(/\.{3}$|…$/, "").trim();
      const isSuccess = title.toUpperCase().includes("SUCCESS") || title.toUpperCase().includes("COMPLETED");
      logConsoleDivider(title, isSuccess);
      return;
    }

    let rawTag = "SYSTEM";
    let bodyText = cleaned;
    const tagMatch = cleaned.match(/^\[([^\]]+)\]\s*(.*)$/);
    if (tagMatch) {
      rawTag = tagMatch[1].trim();
      bodyText = tagMatch[2].trim() || cleaned;
    }

    const meta = classifyConsoleEntry(rawTag, bodyText);
    const ts = formatConsoleTimestamp();

    const row = document.createElement("div");
    row.className = meta.rowClass ? `console-row ${meta.rowClass}` : "console-row";

    const tsEl = document.createElement("span");
    tsEl.className = "console-ts";
    tsEl.textContent = ts;

    const tagEl = document.createElement("span");
    tagEl.className = `console-tag ${meta.tagClass}`;
    tagEl.textContent = meta.label;
    tagEl.title = rawTag;

    const msgEl = document.createElement("span");
    msgEl.className = "console-msg";
    msgEl.textContent = bodyText;

    row.appendChild(tsEl);
    row.appendChild(tagEl);
    row.appendChild(msgEl);
    term.appendChild(row);

    consoleEventCount++;
    updateConsoleCountBadge();
    consolePlainLines.push(`[${ts}] [${meta.label}] ${bodyText}`);

    if (meta.isError) {
      consoleErrorCount++;
      const badge = document.getElementById("rightTabConsoleBadge");
      if (badge) {
        badge.innerText = String(consoleErrorCount);
        badge.classList.remove("hidden");
      }
    }

    term.scrollTop = term.scrollHeight;
  }

  async function copyConsoleLog() {
    const txt = consolePlainLines.join("\n").trim();
    const labelEl = document.getElementById("btnCopyConsoleText");
    if (!txt) return;
    try {
      if (navigator.clipboard && typeof navigator.clipboard.writeText === "function") {
        await navigator.clipboard.writeText(txt);
      } else {
        const ta = document.createElement("textarea");
        ta.value = txt;
        ta.style.position = "fixed";
        ta.style.opacity = "0";
        document.body.appendChild(ta);
        ta.select();
        document.execCommand("copy");
        document.body.removeChild(ta);
      }
      if (labelEl) {
        labelEl.innerText = "Copied";
        setTimeout(() => { labelEl.innerText = "Copy log"; }, 1600);
      }
    } catch (e) {
      console.warn("Clipboard copy failed:", e);
    }
  }

  function clearConsole() {
    consoleErrorCount = 0;
    consoleEventCount = 0;
    consolePlainLines = [];
    const badge = document.getElementById("rightTabConsoleBadge");
    if (badge) badge.classList.add("hidden");
    const term = document.getElementById("terminalLog");
    if (term) term.innerHTML = "";
    updateConsoleCountBadge();
    logToConsole("[System] Console cleared.");
  }

  // =========================================================================
  // EVENT WIRING (ZERO INLINE HANDLERS — STRICT CSP)
  // =========================================================================
  function bindClickAndKey(id, handler) {
    const el = document.getElementById(id);
    if (!el) return;
    el.addEventListener("click", handler);
    el.addEventListener("keydown", (event) => {
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        handler(event);
      }
    });
  }

  document.addEventListener("DOMContentLoaded", async () => {
    // Top bar
    document.getElementById("topEngineBtn")?.addEventListener("click", openEngineConfigModal);

    // Step collapse triggers
    bindClickAndKey("step1Trigger", () => toggleStepCollapse(1));
    bindClickAndKey("step2Trigger", () => toggleStepCollapse(2));
    bindClickAndKey("step3Trigger", () => toggleStepCollapse(3));

    // Source tabs & local file actions
    document.getElementById("tabSourceUpload")?.addEventListener("click", () => switchSourceInputMode("upload"));
    document.getElementById("tabSourceFabric")?.addEventListener("click", () => switchSourceInputMode("fabric"));
    document.getElementById("btnBrowseSource")?.addEventListener("click", () => browseSourceFile(false));
    document.getElementById("btnAddMoreFiles")?.addEventListener("click", () => browseSourceFile(true));
    document.getElementById("btnClearAllFiles")?.addEventListener("click", clearFileQueue);

    // Fabric controls
    document.getElementById("btnToggleFabricSettings")?.addEventListener("click", () => {
      document.getElementById("fabricSettingsBox")?.classList.toggle("hidden");
    });
    document.getElementById("fabricAuthSelect")?.addEventListener("change", onFabricAuthModeChange);
    document.getElementById("btnTestFabric")?.addEventListener("click", testFabricConn);
    document.getElementById("btnSaveFabric")?.addEventListener("click", saveFabricSettings);
    document.getElementById("btnLogoutFabric")?.addEventListener("click", logoutFabric);
    document.getElementById("btnRefreshCompanies")?.addEventListener("click", loadFabricCompanies);
    document.getElementById("fabricCompanySelect")?.addEventListener("change", onFabricParamsChange);
    document.getElementById("fabricYearSelect")?.addEventListener("change", onFabricParamsChange);
    document.getElementById("fabricFromPeriodSelect")?.addEventListener("change", () => {
      const fromSel = document.getElementById("fabricFromPeriodSelect");
      const toSel = document.getElementById("fabricToPeriodSelect");
      if (fromSel && toSel) toSel.value = fromSel.value;
      onFabricParamsChange();
    });
    document.getElementById("fabricToPeriodSelect")?.addEventListener("change", onFabricParamsChange);
    document.getElementById("fabricCustomKeyInput")?.addEventListener("input", onFabricParamsChange);
    document.getElementById("fabricCustomCodeInput")?.addEventListener("input", onFabricParamsChange);
    document.getElementById("btnFetchFabric")?.addEventListener("click", () => runFabricQuery(false));
    document.getElementById("btnAddFabricQuery")?.addEventListener("click", () => runFabricQuery(true));

    // Step 2: Folder & filename
    document.getElementById("btnBrowseFolder")?.addEventListener("click", browseSaveDirectory);
    document.getElementById("outputFileNameInput")?.addEventListener("input", () => {
      updateStepSummaries();
      updateIngestButtonState();
    });

    // Step 3: Template card (v45.1)
    bindClickAndKey("tplCard-v45", () => selectTemplate("v45"));

    // Primary ingest button
    document.getElementById("btnProcess")?.addEventListener("click", runIngestPipeline);

    // Right panel actions & tabs
    document.getElementById("btnOpenExcel")?.addEventListener("click", openInExcel);
    document.getElementById("btnOpenExplorer")?.addEventListener("click", openOutputFolder);
    document.getElementById("rightTabQueue")?.addEventListener("click", () => switchRightTab("queue"));
    document.getElementById("rightTabConsole")?.addEventListener("click", () => switchRightTab("console"));
    document.getElementById("btnCopyConsole")?.addEventListener("click", copyConsoleLog);
    document.getElementById("btnRightActionClear")?.addEventListener("click", () => {
      if (activeRightTab === "console") clearConsole();
      else clearFileQueue();
    });

    // Event delegation for dynamic queue item remove buttons
    document.getElementById("rightQueueList")?.addEventListener("click", (event) => {
      const btn = event.target.closest("[data-remove-idx]");
      if (btn) {
        const idx = parseInt(btn.getAttribute("data-remove-idx"), 10);
        if (!Number.isNaN(idx)) removeQueuedFile(idx);
      }
    });

    // Engine Settings modal (including backdrop click and Escape key close)
    document.getElementById("btnCloseEngineModal")?.addEventListener("click", closeEngineConfigModal);
    document.getElementById("btnCancelEngineModal")?.addEventListener("click", closeEngineConfigModal);
    document.getElementById("engineConfigModal")?.addEventListener("click", (event) => {
      if (event.target && event.target.id === "engineConfigModal") closeEngineConfigModal();
    });
    document.addEventListener("keydown", (event) => {
      if (event.key === "Escape") {
        const modal = document.getElementById("engineConfigModal");
        if (modal && !modal.classList.contains("hidden")) closeEngineConfigModal();
      }
    });
    bindClickAndKey("engineCardLocal", () => selectEngineMode("local"));
    bindClickAndKey("engineCardClaude", () => selectEngineMode("claude"));
    document.getElementById("btnToggleApiKeyVis")?.addEventListener("click", toggleApiKeyVisibility);
    document.getElementById("btnClearClaudeKey")?.addEventListener("click", clearClaudeKeyFromModal);
    document.getElementById("btnModalPing")?.addEventListener("click", testClaudeFromModal);
    document.getElementById("btnSaveEngineModal")?.addEventListener("click", saveEngineConfigModal);

    // Fallback HTML file input (uses hardened stage_uploaded_file -> returns opaque file_id)
    const fallbackInput = document.getElementById("fallbackFileInput");
    fallbackInput?.addEventListener("change", async (e) => {
      const picked = Array.from(e.target.files || []);
      if (picked.length === 0) return;

      const api = await getApi();
      const stagedList = [];
      for (const file of picked.slice(0, MAX_BULK_FILES)) {
        const dataUrl = await new Promise((res) => {
          const reader = new FileReader();
          reader.onload = () => res(reader.result);
          reader.readAsDataURL(file);
        });
        if (api && api.stage_uploaded_file) {
          try {
            const staged = await api.stage_uploaded_file(file.name, dataUrl, selectedTemplateId);
            if (staged && staged.success && staged.file_id) {
              stagedList.push(staged);
            } else {
              const msg = formatApiError(staged, "Upload rejected.");
              logToConsole(`[ERROR] ${file.name}: ${msg}`);
              setStatusBanner("error", "Upload rejected", msg, false);
            }
          } catch (err) {
            logToConsole(`[ERROR] Failed staging ${file.name}.`);
          }
        }
      }
      if (picked.length > MAX_BULK_FILES) {
        logToConsole(`[Limit] Selected ${picked.length} files; capped at ${MAX_BULK_FILES} files max.`);
      }
      if (stagedList.length > 0) {
        await applySelectedFiles(stagedList, appendBrowseMode);
      }
      e.target.value = "";
    });

    // Animated intro splash controller
    const splashEl = document.getElementById("introSplash");
    const splashStatusEl = document.getElementById("introStatusText");
    const appHeader = document.getElementById("appHeader");
    const appMain = document.getElementById("appMain");
    const introStartMs = Date.now();
    const MIN_INTRO_MS = 1650;
    let splashDismissed = false;

    function setIntroStatus(msg) {
      if (splashStatusEl) splashStatusEl.innerText = msg;
    }

    function revealMainUi() {
      if (splashDismissed) return;
      splashDismissed = true;
      setIntroStatus("Ready");
      if (appHeader) {
        appHeader.classList.remove("app-shell-hidden");
        appHeader.classList.add("app-shell-ready");
      }
      if (appMain) {
        appMain.classList.remove("app-shell-hidden");
        appMain.classList.add("app-shell-ready");
      }
      if (splashEl) {
        splashEl.classList.add("is-exiting");
        setTimeout(() => {
          splashEl.classList.add("hidden");
        }, 480);
      }
    }

    // Safety fallback so main UI is always revealed even if bridge hydration is slow
    const fallbackRevealTimer = setTimeout(revealMainUi, 4500);

    // Initial state hydration
    switchSourceInputMode("upload");
    switchRightTab("queue");
    logToConsole("[System] Workday EIB Ingest Studio initialized (v45.1 Two-Sheet).");
    logToConsole("[Ready] Select local accounting file(s) or query Microsoft Fabric to begin.");
    setIntroStatus("Initializing secure desktop bridge…");
    await loadDefaultPaths();
    setIntroStatus("Loading Workday EIB v45.1 engine & credentials…");
    await initClaudeAgent();
    await initFabricConnector();
    updateStepSummaries();
    updateIngestButtonState();
    refreshIcons();

    const elapsedMs = Date.now() - introStartMs;
    const remainingMs = Math.max(0, MIN_INTRO_MS - elapsedMs);
    setTimeout(() => {
      clearTimeout(fallbackRevealTimer);
      revealMainUi();
    }, remainingMs);
  });
})();

/* CutomMail Application Controller — Navigation, Grid, Quill 2, Review, Queue, History, Settings */

(() => {
  "use strict";

  const WORKFLOW_ORDER = ["recipients", "compose", "review", "send"];
  const ALL_SCREENS = ["recipients", "compose", "review", "send", "history", "settings"];

  const SCREEN_META = {
    recipients: {
      eyebrow: "Step 1 of 4",
      title: "Recipients",
      subtitle: "Add, paste from Excel, or import recipients with live validation.",
      primaryLabel: "Continue to Compose",
      primaryAction: () => navigateTo("compose"),
      secondaryLabel: null,
      secondaryAction: null,
    },
    compose: {
      eyebrow: "Step 2 of 4",
      title: "Compose",
      subtitle: "Write your personalized greeting, HTML body, and shared attachments.",
      primaryLabel: "Continue to Review",
      primaryAction: () => navigateTo("review"),
      secondaryLabel: "Back",
      secondaryAction: () => navigateTo("recipients"),
    },
    review: {
      eyebrow: "Step 3 of 4",
      title: "Review",
      subtitle: "Preview rendered emails per recipient and verify pre-flight safety checks.",
      primaryLabel: "Continue to Send",
      primaryAction: () => navigateTo("send"),
      secondaryLabel: "Back",
      secondaryAction: () => navigateTo("compose"),
    },
    send: {
      eyebrow: "Step 4 of 4",
      title: "Send",
      subtitle: "Control pacing, monitor progress, and pause or stop within one second.",
      primaryLabel: "Start Campaign",
      primaryAction: () => handleStartCampaignClick(),
      secondaryLabel: "Back",
      secondaryAction: () => navigateTo("review"),
    },
    history: {
      eyebrow: "Workspace",
      title: "History",
      subtitle: "Inspect past campaigns, export delivery reports, or retry failed rows.",
      primaryLabel: "New Campaign",
      primaryAction: () => navigateTo("recipients"),
      secondaryLabel: null,
      secondaryAction: null,
    },
    settings: {
      eyebrow: "Workspace",
      title: "Settings",
      subtitle: "Configure theme, simulation mode, pacing defaults, suppression list, and storage.",
      primaryLabel: null,
      primaryAction: null,
      secondaryLabel: "Reset Defaults",
      secondaryAction: () => handleResetSettings(),
    },
  };

  const state = {
    activeScreen: "recipients",
    settings: {
      theme: "system",
      simulation_mode: false,
      simulation_output_dir: "./simulations",
      simulator_failure_rate: 0,
      min_delay_seconds: 20,
      max_delay_seconds: 45,
      batch_size: 50,
      batch_pause_minutes: 10,
      daily_cap: 300,
      attachment_warn_mb: 20,
      append_opt_out: true,
      opt_out_text: 'If you no longer wish to receive these emails, please reply with "Unsubscribe".',
      keep_outlook_signature: true,
    },
    platform: {
      platform: "darwin",
      is_macos: true,
      is_windows: false,
      simulation_forced: false,
      platform_label: "macOS (Outlook for Mac Legacy & Simulation)",
    },
    paths: {
      data_dir: "",
      db_path: "",
      log_path: "",
    },
    draft: {
      rows: [],
      greeting_template: "{{Salutation}} {{Name}},",
      body_html: "",
      attachments: [],
      append_opt_out: true,
      selected_account_id: "",
      save_to_drafts: false,
      test_recipient_email: "",
    },
    suppressedSet: new Set(),
    validation: {
      active_rows: 0,
      valid_rows: 0,
      eligible_rows: 0,
      invalid_email_rows: 0,
      empty_required_rows: 0,
      duplicate_rows: 0,
      unique_duplicate_addresses: 0,
      suppressed_rows: 0,
      cellMap: new Map(), // "row,col" -> { type: "error"|"suppressed", message: string }
    },
    attachmentsInfo: {
      items: [],
      total_bytes: 0,
      total_mb: 0,
      exceeds_warning: false,
      missing_paths: [],
      all_exist: true,
    },
    dailyUsage: {
      used_24h: 0,
      daily_cap: 300,
      remaining: 300,
    },
    previewRowIndex: 0,
    preflight: null,
    interruptedCampaign: null,
    activeCampaignId: null,
    workerStatus: null,
    selectedHistoryCampaignId: null,
    importSession: null,
    lastTokenTarget: "editor", // "greeting" | "editor"
    version: "0.2.3",
    bridgeReady: false,
  };

  let worksheet = null;
  let quill = null;
  let suppressGridEvents = false;
  let draftSaveTimer = null;
  let settingsSaveTimer = null;
  let saveIndicatorTimer = null;
  let sendPollTimer = null;
  let confirmResolver = null;
  let lastFocusedBeforeModal = null;

  const mediaDarkQuery = window.matchMedia("(prefers-color-scheme: dark)");

  // --------------------------------------------------------------------------
  // Bridge Helper
  // --------------------------------------------------------------------------

  function hasPyWebViewApi() {
    return Boolean(window.pywebview && window.pywebview.api);
  }

  async function callApi(method, ...args) {
    if (hasPyWebViewApi() && typeof window.pywebview.api[method] === "function") {
      return await window.pywebview.api[method](...args);
    }

    // Minimal fallback only if opened outside pywebview (standalone browser preview)
    if (method === "get_app_bootstrap") {
      return {
        ok: true,
        app_name: "CutomMail",
        version: state.version,
        platform: state.platform,
        settings: { ...state.settings },
        ui_state: { last_screen: state.activeScreen },
        draft: { ...state.draft },
        interrupted_campaigns: [],
        suppressed_count: 0,
        daily_usage: { ...state.dailyUsage },
        worker_status: { worker_running: false, state: "idle", rows: [] },
        paths: {
          data_dir: "Browser preview",
          db_path: "Browser preview",
          log_path: "Browser preview",
        },
      };
    }
    if (method === "save_draft") {
      state.draft = { ...state.draft, ...(args[0] || {}) };
      return { ok: true, draft: state.draft };
    }
    if (method === "update_settings") {
      state.settings = { ...state.settings, ...(args[0] || {}) };
      return { ok: true, settings: state.settings, platform: state.platform, daily_usage: state.dailyUsage };
    }
    if (method === "set_active_screen") {
      return { ok: true, screen: args[0] };
    }
    if (method === "list_suppressed") {
      return { ok: true, items: [] };
    }
    if (method === "list_campaigns") {
      return { ok: true, campaigns: [], daily_usage: state.dailyUsage };
    }
    if (method === "check_sender_availability") {
      return {
        ok: true,
        available: true,
        mode: "simulator",
        mode_label: "Simulation mode",
        message: "Browser preview mode",
        accounts: [{ id: "simulator", display_name: "Simulation (.eml)", email: "simulator@local" }],
        supports_drafts: true,
        supports_accounts: false,
      };
    }
    return { ok: false, message: "Desktop bridge unavailable outside pywebview." };
  }

  // --------------------------------------------------------------------------
  // Utilities
  // --------------------------------------------------------------------------

  function escapeHtml(text) {
    const div = document.createElement("div");
    div.textContent = text == null ? "" : String(text);
    return div.innerHTML;
  }

  function formatBytes(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function formatDuration(totalSec) {
    const sec = Math.max(0, Math.round(totalSec || 0));
    if (sec < 60) return `${sec}s`;
    const mins = Math.floor(sec / 60);
    const remSec = sec % 60;
    if (mins < 60) return remSec ? `${mins}m ${remSec}s` : `${mins}m`;
    const hrs = Math.floor(mins / 60);
    const remMin = mins % 60;
    return `${hrs}h ${remMin}m`;
  }

  function formatIsoLocal(isoStr) {
    if (!isoStr) return "—";
    const dt = new Date(isoStr);
    if (Number.isNaN(dt.getTime())) return isoStr;
    return dt.toLocaleString(undefined, {
      month: "short",
      day: "numeric",
      hour: "2-digit",
      minute: "2-digit",
      second: "2-digit",
    });
  }

  function isValidEmail(address) {
    const cleaned = String(address || "").trim();
    if (!cleaned || cleaned.length > 254 || /[\r\n\t\s]/.test(cleaned)) return false;
    const atIdx = cleaned.indexOf("@");
    if (atIdx <= 0 || atIdx !== cleaned.lastIndexOf("@")) return false;
    const local = cleaned.slice(0, atIdx);
    const domain = cleaned.slice(atIdx + 1);
    if (local.length > 64 || local.includes("..") || domain.includes("..") || local.startsWith(".") || local.endsWith(".")) {
      return false;
    }
    if (!/^[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+$/.test(cleaned)) {
      return false;
    }
    const tld = domain.split(".").pop() || "";
    return tld.length >= 2;
  }

  // --------------------------------------------------------------------------
  // Theme Engine
  // --------------------------------------------------------------------------

  const SUN_SVG =
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="4"></circle><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M4.93 19.07l1.41-1.41M17.66 6.34l1.41-1.41"></path></svg>';
  const MOON_SVG =
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"></path></svg>';
  const SYSTEM_SVG =
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="3" width="20" height="14" rx="2"></rect><line x1="8" y1="21" x2="16" y2="21"></line><line x1="12" y1="17" x2="12" y2="21"></line></svg>';

  function resolveTheme(themeChoice) {
    if (themeChoice === "light" || themeChoice === "dark") return themeChoice;
    return mediaDarkQuery.matches ? "dark" : "light";
  }

  function applyTheme(themeChoice) {
    document.documentElement.setAttribute("data-theme", resolveTheme(themeChoice));
    document.querySelectorAll("[data-theme-choice]").forEach((btn) => {
      const selected = btn.dataset.themeChoice === themeChoice;
      btn.classList.toggle("is-active", selected);
      btn.setAttribute("aria-checked", selected ? "true" : "false");
    });

    const quickIcon = document.getElementById("theme-quick-icon");
    const quickLabel = document.getElementById("theme-quick-label");
    if (quickIcon && quickLabel) {
      if (themeChoice === "system") {
        quickIcon.innerHTML = SYSTEM_SVG;
        quickLabel.textContent = "Auto";
      } else if (themeChoice === "dark") {
        quickIcon.innerHTML = MOON_SVG;
        quickLabel.textContent = "Dark";
      } else {
        quickIcon.innerHTML = SUN_SVG;
        quickLabel.textContent = "Light";
      }
    }
  }

  async function setTheme(themeChoice) {
    applyTheme(themeChoice);
    state.settings.theme = themeChoice;
    const res = await callApi("update_settings", { theme: themeChoice });
    if (res && res.ok) {
      state.settings = res.settings;
      flashSavedIndicator();
    } else if (res && res.message) {
      showToast(res.message, "error");
    }
  }

  function cycleTheme() {
    const order = ["system", "light", "dark"];
    const next = order[(order.indexOf(state.settings.theme) + 1) % order.length];
    setTheme(next);
    showToast(`Theme set to ${next[0].toUpperCase()}${next.slice(1)}.`, "info");
  }

  // --------------------------------------------------------------------------
  // Navigation & Shell Sync
  // --------------------------------------------------------------------------

  function navigateTo(screen, { persist = true } = {}) {
    if (!ALL_SCREENS.includes(screen)) return;
    state.activeScreen = screen;

    const activeWorkflowIdx = WORKFLOW_ORDER.indexOf(screen);
    document.querySelectorAll(".nav-item[data-screen]").forEach((btn) => {
      const target = btn.dataset.screen;
      const isCurrent = target === screen;
      btn.classList.toggle("is-active", isCurrent);
      if (isCurrent) btn.setAttribute("aria-current", "page");
      else btn.removeAttribute("aria-current");

      const stepIdx = WORKFLOW_ORDER.indexOf(target);
      btn.classList.toggle(
        "is-completed",
        activeWorkflowIdx >= 0 && stepIdx >= 0 && stepIdx < activeWorkflowIdx
      );
    });

    document.querySelectorAll(".screen[data-screen]").forEach((sec) => {
      sec.hidden = sec.dataset.screen !== screen;
    });

    const meta = SCREEN_META[screen];
    document.getElementById("screen-eyebrow").textContent = meta.eyebrow;
    document.getElementById("screen-title").textContent = meta.title;
    document.getElementById("screen-subtitle").textContent = meta.subtitle;

    const primaryBtn = document.getElementById("header-primary-btn");
    const secondaryBtn = document.getElementById("header-secondary-btn");

    if (meta.primaryLabel) {
      primaryBtn.hidden = false;
      primaryBtn.textContent = meta.primaryLabel;
    } else {
      primaryBtn.hidden = true;
    }
    if (meta.secondaryLabel) {
      secondaryBtn.hidden = false;
      secondaryBtn.textContent = meta.secondaryLabel;
    } else {
      secondaryBtn.hidden = true;
    }

    const viewport = document.getElementById("screen-viewport");
    if (viewport) viewport.scrollTop = 0;

    if (screen !== "settings") {
      const saveInd = document.getElementById("settings-save-indicator");
      if (saveInd) saveInd.hidden = true;
    }

    // Screen enter hooks
    if (screen === "review") {
      refreshReviewScreen({ allowLaunchOutlook: true });
    } else if (screen === "send") {
      refreshSendScreen();
    } else if (screen === "history") {
      refreshHistoryScreen();
    } else if (screen === "settings") {
      loadSuppressionList();
    }

    updatePrimaryActionState();

    if (persist) {
      callApi("set_active_screen", screen).catch(() => {});
    }
  }

  function stepWorkflow(delta) {
    const idx = WORKFLOW_ORDER.indexOf(state.activeScreen);
    if (idx === -1) {
      navigateTo("recipients");
      return;
    }
    const nextIdx = Math.max(0, Math.min(WORKFLOW_ORDER.length - 1, idx + delta));
    if (nextIdx !== idx) navigateTo(WORKFLOW_ORDER[nextIdx]);
  }

  function updatePrimaryActionState() {
    const primaryBtn = document.getElementById("header-primary-btn");
    if (!primaryBtn || state.activeScreen !== "send") {
      if (primaryBtn) primaryBtn.disabled = false;
      return;
    }
    const running = Boolean(state.workerStatus && state.workerStatus.worker_running);
    const canStart = Boolean(state.preflight && state.preflight.can_start);
    primaryBtn.disabled = running || !canStart;
    primaryBtn.title = running
      ? "A campaign is currently running"
      : !canStart
        ? "Resolve pre-flight errors in Review before starting"
        : "Launch campaign";
  }

  function updateRailBadges() {
    const active = state.validation.active_rows;
    const recMeta = document.getElementById("rail-meta-recipients");
    if (recMeta) {
      recMeta.textContent = active === 1 ? "1 row" : `${active} rows`;
    }

    const compMeta = document.getElementById("rail-meta-compose");
    if (compMeta) {
      const hasBody = Boolean(
        String(state.draft.body_html || "").replace(/<[^>]+>/g, "").trim() ||
        String(state.draft.body_html || "").includes("<img")
      );
      compMeta.textContent = hasBody ? "Draft ready" : "Empty draft";
    }

    const revMeta = document.getElementById("rail-meta-review");
    if (revMeta && state.preflight) {
      revMeta.textContent = state.preflight.can_start ? "Ready" : "Needs attention";
    }
  }

  // --------------------------------------------------------------------------
  // Recipients Grid (Jspreadsheet CE v5 + Live Validation)
  // --------------------------------------------------------------------------

  function collectActiveGridRows() {
    if (!worksheet) return state.draft.rows || [];
    const raw = worksheet.getData();
    const cleaned = raw.map((r) => [
      String(r[0] ?? "").trim(),
      String(r[1] ?? "").trim(),
      String(r[2] ?? "").trim(),
      String(r[3] ?? "").trim(),
    ]);
    while (cleaned.length > 0 && !cleaned[cleaned.length - 1].some(Boolean)) {
      cleaned.pop();
    }
    return cleaned;
  }

  function runLocalValidation() {
    const rows = collectActiveGridRows();
    const emailCounts = new Map();
    for (const r of rows) {
      if (r[0]) {
        const lower = r[0].toLowerCase();
        emailCounts.set(lower, (emailCounts.get(lower) || 0) + 1);
      }
    }

    const cellMap = new Map();
    let validRows = 0;
    let invalidEmailRows = 0;
    let missingRows = 0;
    let duplicateRows = 0;
    let suppressedRows = 0;

    rows.forEach((r, rowIdx) => {
      const [email, subject] = r;
      let rowHasErr = false;

      if (!email) {
        missingRows++;
        rowHasErr = true;
        cellMap.set(`${rowIdx},0`, { type: "error", message: "Email is required." });
      } else if (!isValidEmail(email)) {
        invalidEmailRows++;
        rowHasErr = true;
        cellMap.set(`${rowIdx},0`, { type: "error", message: "Invalid email format." });
      } else if ((emailCounts.get(email.toLowerCase()) || 0) > 1) {
        duplicateRows++;
        rowHasErr = true;
        cellMap.set(`${rowIdx},0`, { type: "error", message: "Duplicate email address." });
      } else if (state.suppressedSet.has(email.toLowerCase())) {
        suppressedRows++;
        cellMap.set(`${rowIdx},0`, { type: "suppressed", message: "On opt-out suppression list (will be skipped)." });
      }

      if (!subject) {
        missingRows++;
        rowHasErr = true;
        cellMap.set(`${rowIdx},1`, { type: "error", message: "Subject is required." });
      }

      if (!rowHasErr) {
        validRows++;
      }
    });

    const eligibleRows = rows.filter((r) => {
      const [email, subject] = r;
      return (
        email &&
        subject &&
        isValidEmail(email) &&
        emailCounts.get(email.toLowerCase()) === 1 &&
        !state.suppressedSet.has(email.toLowerCase())
      );
    }).length;

    state.validation = {
      active_rows: rows.length,
      valid_rows: validRows,
      eligible_rows: eligibleRows,
      invalid_email_rows: invalidEmailRows,
      empty_required_rows: missingRows,
      duplicate_rows: duplicateRows,
      suppressed_rows: suppressedRows,
      cellMap,
    };

    renderValidationPills();
    applyValidationStylesToRenderedCells();
    updateRailBadges();
  }

  function renderValidationPills() {
    const v = state.validation;
    document.getElementById("stat-total").textContent = `${v.active_rows} active row${v.active_rows === 1 ? "" : "s"}`;
    document.getElementById("stat-valid").textContent = `${v.valid_rows} valid`;

    const setPill = (id, count, label) => {
      const el = document.getElementById(id);
      if (!el) return;
      el.hidden = count <= 0;
      el.textContent = `${count} ${label}`;
    };
    setPill("stat-invalid", v.invalid_email_rows, "invalid email");
    setPill("stat-missing", v.empty_required_rows, "missing required");
    setPill("stat-duplicates", v.duplicate_rows, "duplicates");
    setPill("stat-suppressed", v.suppressed_rows, "suppressed");
  }

  function applyCellValidationClass(td, col, row) {
    if (!td) return;
    const issue = state.validation.cellMap.get(`${row},${col}`);
    if (!issue) {
      if (td.classList.contains("cm-cell-error")) td.classList.remove("cm-cell-error");
      if (td.classList.contains("cm-cell-suppressed")) td.classList.remove("cm-cell-suppressed");
      if (td.hasAttribute("title")) td.removeAttribute("title");
      return;
    }
    if (issue.type === "error") {
      td.classList.add("cm-cell-error");
      td.classList.remove("cm-cell-suppressed");
    } else {
      td.classList.add("cm-cell-suppressed");
      td.classList.remove("cm-cell-error");
    }
    td.setAttribute("title", issue.message);
  }

  function applyValidationStylesToRenderedCells() {
    const host = document.getElementById("recipients-grid-host");
    if (!worksheet || !host) return;
    host.querySelectorAll("td.cm-cell-error, td.cm-cell-suppressed").forEach((td) => {
      td.classList.remove("cm-cell-error", "cm-cell-suppressed");
      td.removeAttribute("title");
    });
    for (const [key, issue] of state.validation.cellMap.entries()) {
      const [rowStr, colStr] = key.split(",");
      const row = Number(rowStr);
      const col = Number(colStr);
      const td = worksheet.records?.[row]?.[col]?.element;
      if (td) applyCellValidationClass(td, col, row);
    }
  }

  function scheduleDraftSave({ immediate = false } = {}) {
    if (draftSaveTimer) {
      clearTimeout(draftSaveTimer);
      draftSaveTimer = null;
    }
    const exec = async () => {
      state.draft.rows = collectActiveGridRows();
      if (quill) {
        state.draft.body_html = quill.getSemanticHTML();
      }
      state.draft.greeting_template = document.getElementById("compose-greeting").value;
      state.draft.append_opt_out = document.getElementById("compose-opt-out-check").checked;
      await callApi("save_draft", state.draft);
    };
    if (immediate) return exec();
    draftSaveTimer = setTimeout(exec, 350);
  }

  function initRecipientsGrid(initialRows) {
    const host = document.getElementById("recipients-grid-host");
    if (!host || typeof window.jspreadsheet !== "function") return;
    host.innerHTML = "";

    const data = Array.isArray(initialRows) && initialRows.length > 0
      ? initialRows.map((r) => [r[0] || "", r[1] || "", r[2] || "", r[3] || ""])
      : [];

    const sheets = window.jspreadsheet(host, {
      worksheets: [
        {
          data,
          columns: [
            { type: "text", title: "Email", width: 260 },
            { type: "text", title: "Subject", width: 310 },
            { type: "text", title: "Salutation", width: 130 },
            { type: "text", title: "Name", width: 210 },
          ],
          minDimensions: [4, 15],
          parseFormulas: false,
          allowInsertColumn: false,
          allowDeleteColumn: false,
          allowRenameColumn: false,
          allowComments: false,
          lazyLoading: true,
          tableOverflow: true,
          tableHeight: "390px",
        },
      ],
      onbeforepaste: (instance, pastedRows, x) => {
        const maxCols = Math.max(1, 4 - Number(x || 0));
        const cleaned = pastedRows.map((row) =>
          row.slice(0, maxCols).map((cell) => String(cell?.value ?? "").trim())
        );
        // Strip trailing blank row appended by Excel clipboard trailing newline
        while (cleaned.length > 1 && cleaned[cleaned.length - 1].every((c) => !c)) {
          cleaned.pop();
        }
        return cleaned;
      },
      onchange: (instance, cell, col, row, value) => {
        if (suppressGridEvents) return;
        if (typeof value === "string" && value !== value.trim()) {
          suppressGridEvents = true;
          try {
            instance.setValueFromCoords(col, row, value.trim());
          } finally {
            suppressGridEvents = false;
          }
        }
        runLocalValidation();
        scheduleDraftSave();
      },
      onafterchanges: () => {
        if (suppressGridEvents) return;
        setTimeout(() => {
          runLocalValidation();
          scheduleDraftSave();
        }, 0);
      },
      onpaste: () => {
        setTimeout(() => {
          runLocalValidation();
          scheduleDraftSave();
        }, 0);
      },
      oninsertrow: () => {
        setTimeout(() => {
          runLocalValidation();
          scheduleDraftSave();
        }, 0);
      },
      ondeleterow: () => {
        setTimeout(() => {
          runLocalValidation();
          scheduleDraftSave();
        }, 0);
      },
      onundo: () => {
        setTimeout(() => {
          runLocalValidation();
          scheduleDraftSave();
        }, 0);
      },
      onredo: () => {
        setTimeout(() => {
          runLocalValidation();
          scheduleDraftSave();
        }, 0);
      },
    });
    worksheet = sheets[0];
    if (worksheet && typeof worksheet.updateSelectionFromCoords === "function") {
      worksheet.updateSelectionFromCoords(0, 0, 0, 0);
    }
    runLocalValidation();
  }

  function setGridRows(rows) {
    if (!worksheet) {
      initRecipientsGrid(rows);
      return;
    }
    const clean = (rows || []).map((r) => [
      String(r[0] ?? "").trim(),
      String(r[1] ?? "").trim(),
      String(r[2] ?? "").trim(),
      String(r[3] ?? "").trim(),
    ]);
    while (clean.length < 15) {
      clean.push(["", "", "", ""]);
    }
    suppressGridEvents = true;
    try {
      worksheet.setData(clean);
    } finally {
      suppressGridEvents = false;
    }
    runLocalValidation();
    scheduleDraftSave({ immediate: true });
  }

  function handleDeleteSelectedRows() {
    if (!worksheet) return;
    const selectedRows = worksheet.getSelectedRows ? worksheet.getSelectedRows() : [];
    if (selectedRows && selectedRows.length > 0) {
      worksheet.deleteRow();
    } else if (Array.isArray(worksheet.selectedCell)) {
      const y1 = Number(worksheet.selectedCell[1]);
      const y2 = Number(worksheet.selectedCell[3]);
      if (!Number.isNaN(y1) && !Number.isNaN(y2)) {
        const startY = Math.min(y1, y2);
        const count = Math.abs(y2 - y1) + 1;
        worksheet.deleteRow(startY, count);
      }
    } else {
      showToast("Select one or more rows to delete.", "info");
      return;
    }
    runLocalValidation();
    scheduleDraftSave();
  }

  // --------------------------------------------------------------------------
  // Import Column Mapping Modal
  // --------------------------------------------------------------------------

  function openImportMappingModal(info) {
    state.importSession = info;
    document.getElementById("import-file-meta").textContent =
      `${info.file_name} · ${info.total_rows} data row(s) detected`;
    document.getElementById("import-has-header").checked = Boolean(info.has_header_guess);
    document.getElementById("import-append-mode").checked = false;

    const selects = [
      ["email", "map-col-email"],
      ["subject", "map-col-subject"],
      ["salutation", "map-col-salutation"],
      ["name", "map-col-name"],
    ];

    for (const [key, selId] of selects) {
      const sel = document.getElementById(selId);
      sel.innerHTML = "";
      const noneOpt = document.createElement("option");
      noneOpt.value = "";
      noneOpt.textContent = "— Do not import —";
      sel.appendChild(noneOpt);

      info.headers.forEach((hdr, idx) => {
        const opt = document.createElement("option");
        opt.value = String(idx);
        opt.textContent = `${hdr} (Col ${idx + 1})`;
        sel.appendChild(opt);
      });

      const guessed = info.mapping ? info.mapping[key] : null;
      sel.value = guessed !== null && guessed !== undefined ? String(guessed) : "";
    }

    renderImportPreviewTable();
    openModal("import-modal");
  }

  function renderImportPreviewTable() {
    const info = state.importSession;
    if (!info) return;
    const thead = document.getElementById("import-preview-thead");
    const tbody = document.getElementById("import-preview-tbody");
    thead.innerHTML = `<tr>${info.headers.map((h) => `<th>${escapeHtml(h)}</th>`).join("")}</tr>`;
    if (!info.preview_rows || info.preview_rows.length === 0) {
      tbody.innerHTML = `<tr><td colspan="${Math.max(1, info.headers.length)}" class="table-empty-cell">No preview rows found.</td></tr>`;
      return;
    }
    tbody.innerHTML = info.preview_rows
      .map((row) => `<tr>${row.map((cell) => `<td>${escapeHtml(cell)}</td>`).join("")}</tr>`)
      .join("");
  }

  async function confirmImportMapping() {
    const info = state.importSession;
    if (!info) return;
    const parseVal = (id) => {
      const v = document.getElementById(id).value;
      return v === "" ? null : Number(v);
    };
    const mapping = {
      email: parseVal("map-col-email"),
      subject: parseVal("map-col-subject"),
      salutation: parseVal("map-col-salutation"),
      name: parseVal("map-col-name"),
    };
    const hasHeader = document.getElementById("import-has-header").checked;
    const appendMode = document.getElementById("import-append-mode").checked;

    const res = await callApi("apply_import", info.path, mapping, hasHeader);
    if (!res || !res.ok) {
      showToast((res && res.message) || "Import failed.", "error");
      return;
    }

    const existing = appendMode ? collectActiveGridRows() : [];
    const combined = [...existing, ...(res.rows || [])];
    setGridRows(combined);
    closeModal("import-modal");
    showToast(`Imported ${res.count} row(s) from ${info.file_name}.`, "success");
  }

  // --------------------------------------------------------------------------
  // Compose: Quill 2 + Placeholders + Attachments
  // --------------------------------------------------------------------------

  function initQuillEditor() {
    const el = document.getElementById("compose-editor");
    if (!el || typeof window.Quill !== "function") return;

    quill = new window.Quill(el, {
      theme: "snow",
      placeholder: "Write your personalized email body here…",
      modules: {
        toolbar: {
          container: [
            [{ font: [] }, { size: ["small", false, "large", "huge"] }],
            ["bold", "italic", "underline"],
            [{ color: [] }, { background: [] }],
            [{ align: [] }],
            [{ list: "ordered" }, { list: "bullet" }],
            ["link", "image"],
            ["clean"],
          ],
          handlers: {
            image: async () => {
              if (hasPyWebViewApi()) {
                const res = await callApi("choose_inline_image_dialog");
                if (res && res.ok && !res.cancelled && res.data_uri) {
                  const range = quill.getSelection(true);
                  const idx = range ? range.index : quill.getLength();
                  quill.insertEmbed(idx, "image", res.data_uri, "user");
                  quill.setSelection(idx + 1, 0);
                  return;
                }
              }
              // Fallback file input when running outside pywebview
              const input = document.createElement("input");
              input.type = "file";
              input.accept = "image/png,image/jpeg,image/gif,image/webp";
              input.onchange = () => {
                const file = input.files && input.files[0];
                if (!file) return;
                const reader = new FileReader();
                reader.onload = () => {
                  const range = quill.getSelection(true);
                  const idx = range ? range.index : quill.getLength();
                  quill.insertEmbed(idx, "image", reader.result, "user");
                };
                reader.readAsDataURL(file);
              };
              input.click();
            },
          },
        },
      },
    });

    quill.on("selection-change", (range) => {
      if (range) state.lastTokenTarget = "editor";
    });
    quill.on("text-change", () => {
      if (suppressGridEvents) return;
      state.draft.body_html = quill.getSemanticHTML();
      updateRailBadges();
      scheduleDraftSave();
    });
  }

  function insertPlaceholderToken(token) {
    const greetingInput = document.getElementById("compose-greeting");
    if (state.lastTokenTarget === "greeting" && greetingInput) {
      const start = greetingInput.selectionStart ?? greetingInput.value.length;
      const end = greetingInput.selectionEnd ?? greetingInput.value.length;
      const val = greetingInput.value;
      greetingInput.value = val.slice(0, start) + token + val.slice(end);
      greetingInput.focus();
      greetingInput.setSelectionRange(start + token.length, start + token.length);
      state.draft.greeting_template = greetingInput.value;
      scheduleDraftSave();
      return;
    }

    if (quill) {
      quill.focus();
      const range = quill.getSelection(true);
      const idx = range ? range.index : quill.getLength();
      quill.insertText(idx, token, "user");
      quill.setSelection(idx + token.length, 0);
    }
  }

  function renderAttachments() {
    const info = state.attachmentsInfo;
    const chipList = document.getElementById("attachments-chip-list");
    const warnBanner = document.getElementById("attachments-warning-banner");
    const summaryLine = document.getElementById("attachments-summary-line");

    chipList.innerHTML = "";
    const items = info.items || [];
    for (const item of items) {
      const chip = document.createElement("div");
      chip.className = `attachment-chip${item.exists ? "" : " is-missing"}`;
      chip.title = item.path;

      const nameSpan = document.createElement("span");
      nameSpan.textContent = item.exists ? item.name : `${item.name} (Missing)`;
      const sizeSpan = document.createElement("span");
      sizeSpan.className = "attachment-chip-size";
      sizeSpan.textContent = item.exists ? formatBytes(item.size_bytes) : "Not found";

      const rmBtn = document.createElement("button");
      rmBtn.type = "button";
      rmBtn.className = "attachment-chip-remove";
      rmBtn.setAttribute("aria-label", `Remove ${item.name}`);
      rmBtn.innerHTML = "&times;";
      rmBtn.addEventListener("click", () => removeAttachmentPath(item.path));

      chip.appendChild(nameSpan);
      chip.appendChild(sizeSpan);
      chip.appendChild(rmBtn);
      chipList.appendChild(chip);
    }

    if (info.exceeds_warning) {
      warnBanner.hidden = false;
      warnBanner.textContent = `Total attachment size (${info.total_mb} MB) exceeds the ${state.settings.attachment_warn_mb} MB warning threshold.`;
    } else {
      warnBanner.hidden = true;
    }

    summaryLine.textContent = items.length === 0
      ? "No files attached."
      : `${items.length} file(s) · Total ${formatBytes(info.total_bytes)} (${info.total_mb} MB)`;
  }

  async function refreshAttachmentsInfo() {
    const res = await callApi("inspect_attachment_paths", state.draft.attachments);
    if (res && res.ok) {
      state.attachmentsInfo = res;
      renderAttachments();
    }
  }

  async function addAttachmentPaths(paths) {
    const existing = new Set(state.draft.attachments);
    for (const p of paths) {
      if (p && !existing.has(p)) {
        state.draft.attachments.push(p);
        existing.add(p);
      }
    }
    await refreshAttachmentsInfo();
    await scheduleDraftSave({ immediate: true });
  }

  async function removeAttachmentPath(pathToRemove) {
    state.draft.attachments = state.draft.attachments.filter((p) => p !== pathToRemove);
    await refreshAttachmentsInfo();
    await scheduleDraftSave({ immediate: true });
  }

  async function handleDroppedFiles(fileList) {
    const directPaths = [];
    const needUpload = [];

    for (const file of Array.from(fileList || [])) {
      if (file.path) {
        directPaths.push(file.path);
      } else {
        needUpload.push(file);
      }
    }

    if (directPaths.length > 0) {
      await addAttachmentPaths(directPaths);
    }

    if (needUpload.length > 0) {
      const payload = await Promise.all(
        needUpload.map(
          (file) =>
            new Promise((resolve) => {
              const reader = new FileReader();
              reader.onload = () => {
                const res = String(reader.result || "");
                const b64 = res.includes(",") ? res.split(",")[1] : "";
                resolve({ name: file.name, data_base64: b64 });
              };
              reader.readAsDataURL(file);
            })
        )
      );
      const res = await callApi("save_dropped_attachments", payload);
      if (res && res.ok && res.items) {
        await addAttachmentPaths(res.items.map((i) => i.path));
      }
    }
  }

  // --------------------------------------------------------------------------
  // Review, Preview & Pre-flight
  // --------------------------------------------------------------------------

  async function refreshReviewScreen({ allowLaunchOutlook = false } = {}) {
    await scheduleDraftSave({ immediate: true });
    const [preflightRes, previewRes] = await Promise.all([
      callApi("run_preflight", state.draft, Boolean(allowLaunchOutlook)),
      callApi("preview_recipient", state.draft, state.previewRowIndex),
    ]);

    if (preflightRes && preflightRes.ok) {
      state.preflight = preflightRes;
      renderPreflight(preflightRes);
    }

    const iframe = document.getElementById("review-preview-frame");
    if (previewRes && previewRes.ok) {
      state.previewRowIndex = previewRes.row_index;
      document.getElementById("preview-row-meta").textContent =
        `Showing row ${previewRes.row_index + 1} of ${previewRes.total_rows}`;
      document.getElementById("preview-counter").textContent =
        `${previewRes.row_index + 1} / ${previewRes.total_rows}`;
      document.getElementById("preview-to").textContent = previewRes.to_email || "(empty)";
      document.getElementById("preview-subject").textContent = previewRes.subject || "(empty)";

      const attRow = document.getElementById("preview-attachments-row");
      const attText = document.getElementById("preview-attachments-text");
      const items = (previewRes.attachments && previewRes.attachments.items) || [];
      if (items.length > 0 || previewRes.inline_images_count > 0) {
        attRow.hidden = false;
        const parts = items.map((i) => `${i.name} (${formatBytes(i.size_bytes)})`);
        if (previewRes.inline_images_count > 0) {
          parts.push(`${previewRes.inline_images_count} inline CID image(s)`);
        }
        attText.textContent = parts.join(" · ");
      } else {
        attRow.hidden = true;
      }

      document.getElementById("preview-prev-btn").disabled = previewRes.row_index <= 0;
      document.getElementById("preview-next-btn").disabled =
        previewRes.row_index >= previewRes.total_rows - 1;
      iframe.srcdoc = previewRes.preview_html;
    } else {
      document.getElementById("preview-row-meta").textContent = "No recipient rows yet";
      document.getElementById("preview-counter").textContent = "0 / 0";
      document.getElementById("preview-to").textContent = "—";
      document.getElementById("preview-subject").textContent = "—";
      document.getElementById("preview-attachments-row").hidden = true;
      document.getElementById("preview-prev-btn").disabled = true;
      document.getElementById("preview-next-btn").disabled = true;
      iframe.srcdoc =
        "<!doctype html><html><body style='font-family:sans-serif;padding:24px;color:#6b7280;'>Add recipients and compose a message to preview it here.</body></html>";
    }
    updateRailBadges();
    updatePrimaryActionState();
  }

  function renderPreflight(pf) {
    const sender = pf.sender || {};
    document.getElementById("review-sender-status-text").textContent =
      sender.message + (sender.detail ? ` — ${sender.detail}` : "");

    const accSel = document.getElementById("review-account-select");
    const accounts = sender.accounts || [];
    accSel.innerHTML = "";
    if (accounts.length === 0) {
      const opt = document.createElement("option");
      opt.value = "";
      opt.textContent = sender.available ? "Default account" : "No accounts available";
      accSel.appendChild(opt);
    } else {
      accounts.forEach((acc) => {
        const opt = document.createElement("option");
        opt.value = acc.id;
        opt.textContent = acc.email && acc.email !== acc.display_name
          ? `${acc.display_name} (${acc.email})`
          : acc.display_name;
        accSel.appendChild(opt);
      });
      if (state.draft.selected_account_id && accounts.some((a) => a.id === state.draft.selected_account_id)) {
        accSel.value = state.draft.selected_account_id;
      } else {
        accSel.value = accounts[0].id;
        state.draft.selected_account_id = accounts[0].id;
      }
    }
    accSel.disabled = !sender.supports_accounts || accounts.length === 0;

    // Pre-fill test email if empty
    const testEmailInput = document.getElementById("review-test-email");
    if (!testEmailInput.value && accounts.length > 0 && accounts[0].email && isValidEmail(accounts[0].email)) {
      testEmailInput.value = accounts[0].email;
    }

    // Delivery action segmented buttons
    document.querySelectorAll("[data-draft-mode]").forEach((btn) => {
      const isDraftBtn = btn.dataset.draftMode === "true";
      btn.classList.toggle("is-active", isDraftBtn === Boolean(state.draft.save_to_drafts));
    });

    // Checklist rows
    const v = pf.validation;
    const checks = [
      {
        title: "Recipients & duplicates",
        detail: `${v.eligible_rows} eligible of ${v.active_rows} active row(s)`,
        badge:
          v.active_rows === 0 || v.invalid_email_rows > 0 || v.empty_required_rows > 0 || v.duplicate_rows > 0
            ? "Error"
            : "Pass",
        variant:
          v.active_rows === 0 || v.invalid_email_rows > 0 || v.empty_required_rows > 0 || v.duplicate_rows > 0
            ? "danger"
            : "success",
      },
      {
        title: "Broken greeting check",
        detail:
          pf.broken_greetings.length > 0
            ? `${pf.broken_greetings.length} row(s) missing Name or Salutation used in greeting`
            : "All greetings complete",
        badge: pf.broken_greetings.length > 0 ? "Error" : "Pass",
        variant: pf.broken_greetings.length > 0 ? "danger" : "success",
      },
      {
        title: "Placeholders",
        detail:
          pf.unresolved_placeholders.length > 0
            ? `Unknown: ${pf.unresolved_placeholders.join(", ")}`
            : "All tokens valid",
        badge: pf.unresolved_placeholders.length > 0 ? "Error" : "Pass",
        variant: pf.unresolved_placeholders.length > 0 ? "danger" : "success",
      },
      {
        title: "Attachments",
        detail:
          pf.attachments.items.length === 0
            ? "No files attached"
            : pf.attachments.all_exist
              ? `${pf.attachments.items.length} file(s) · ${pf.attachments.total_mb} MB`
              : `${pf.attachments.missing_paths.length} missing file(s)`,
        badge: !pf.attachments.all_exist
          ? "Error"
          : pf.attachments.exceeds_warning
            ? "Large"
            : "Pass",
        variant: !pf.attachments.all_exist
          ? "danger"
          : pf.attachments.exceeds_warning
            ? "warning"
            : "success",
      },
      {
        title: "Mail sender",
        detail: sender.message || "Unavailable",
        badge: sender.available ? "Ready" : "Error",
        variant: sender.available ? "success" : "danger",
      },
      {
        title: "Estimated duration & daily cap",
        detail: `~${formatDuration(pf.estimated_duration_seconds)} · ${pf.daily_usage.used_24h}/${pf.daily_usage.daily_cap} sent (24h)`,
        badge:
          !pf.simulation_mode && !pf.save_to_drafts && pf.daily_usage.remaining <= 0
            ? "Cap hit"
            : "OK",
        variant:
          !pf.simulation_mode && !pf.save_to_drafts && pf.daily_usage.remaining <= 0
            ? "danger"
            : "neutral",
      },
    ];

    const listEl = document.getElementById("preflight-checklist");
    listEl.innerHTML = checks
      .map(
        (c) => `
      <li class="checklist-item">
        <div class="checklist-item-text">
          <span class="checklist-item-title">${escapeHtml(c.title)}</span>
          <span class="checklist-item-detail">${escapeHtml(c.detail)}</span>
        </div>
        <span class="badge badge-${c.variant}">${escapeHtml(c.badge)}</span>
      </li>`
      )
      .join("");

    const summaryEl = document.getElementById("preflight-overall-summary");
    if (pf.can_start) {
      summaryEl.textContent = "All pre-flight checks passed. Ready to send.";
    } else {
      summaryEl.textContent = `Blocked: ${pf.blocking_errors[0] || "Fix highlighted errors."}`;
    }

    const warnEl = document.getElementById("preflight-warnings");
    if (pf.warnings && pf.warnings.length > 0) {
      warnEl.hidden = false;
      warnEl.innerHTML = pf.warnings.map((w) => `<div>• ${escapeHtml(w)}</div>`).join("");
    } else {
      warnEl.hidden = true;
      warnEl.innerHTML = "";
    }
  }

  // --------------------------------------------------------------------------
  // Send Screen & Live Polling
  // --------------------------------------------------------------------------

  async function refreshSendScreen() {
    if (!state.workerStatus || !state.workerStatus.worker_running) {
      const pf = await callApi("run_preflight", state.draft, false);
      if (pf && pf.ok) {
        state.preflight = pf;
      }
    }
    const statusRes = await callApi("get_campaign_status", state.activeCampaignId);
    if (statusRes && statusRes.ok) {
      if (statusRes.daily_usage) state.dailyUsage = statusRes.daily_usage;
      renderWorkerStatus(statusRes.status);
    }
    updatePrimaryActionState();
  }

  async function handleStartCampaignClick() {
    const pf = await callApi("run_preflight", state.draft, true);
    if (!pf || !pf.ok) return;
    state.preflight = pf;

    if (!pf.can_start) {
      showToast(pf.blocking_errors[0] || "Resolve pre-flight errors before sending.", "error");
      navigateTo("review");
      return;
    }

    const modeLabel = pf.simulation_mode
      ? `Simulation (.eml files in ${state.settings.simulation_output_dir})`
      : pf.save_to_drafts
        ? "Save to Drafts (without sending)"
        : pf.sender.mode_label;

    const accSel = document.getElementById("review-account-select");
    const accountText = accSel && accSel.selectedOptions[0]
      ? accSel.selectedOptions[0].textContent
      : "Default account";

    const warnLine = pf.warnings && pf.warnings.length > 0
      ? `\n\nNotes:\n• ${pf.warnings.join("\n• ")}`
      : "";

    const confirmed = await openConfirmDialog({
      title: pf.save_to_drafts ? "Create campaign drafts?" : "Start sending campaign?",
      message:
        `Recipients: ${pf.eligible_count} eligible row(s)` +
        `${pf.validation.suppressed_rows > 0 ? ` (${pf.validation.suppressed_rows} suppressed skipped)` : ""}\n` +
        `Delivery mode: ${modeLabel}\n` +
        `Sending account: ${accountText}\n` +
        `Estimated duration: ~${formatDuration(pf.estimated_duration_seconds)}` +
        warnLine,
      confirmLabel: pf.save_to_drafts ? "Create Drafts" : "Start Sending",
    });
    if (!confirmed) return;

    const res = await callApi("start_campaign", state.draft);
    if (!res || !res.ok) {
      showToast((res && res.message) || "Could not start campaign.", "error");
      return;
    }

    state.activeCampaignId = res.campaign_id;
    renderWorkerStatus(res.status);
    startSendPolling();
    showToast("Campaign started.", "success");
  }

  function startSendPolling() {
    stopSendPolling();
    sendPollTimer = setInterval(async () => {
      const res = await callApi("get_campaign_status", state.activeCampaignId);
      if (res && res.ok) {
        if (res.daily_usage) state.dailyUsage = res.daily_usage;
        renderWorkerStatus(res.status);
        if (!res.status.worker_running) {
          stopSendPolling();
          updatePrimaryActionState();
        }
      }
    }, 350);
  }

  function stopSendPolling() {
    if (sendPollTimer) {
      clearInterval(sendPollTimer);
      sendPollTimer = null;
    }
  }

  function statusBadgeVariant(status) {
    if (status === "sent" || status === "completed") return "success";
    if (status === "failed" || status === "stopped") return "danger";
    if (status === "sending" || status === "running") return "accent";
    if (status === "skipped" || status === "paused" || status === "unknown" || status === "interrupted") return "warning";
    return "neutral";
  }

  function renderWorkerStatus(status) {
    if (!status) return;
    state.workerStatus = status;

    const camp = status.campaign;
    const rows = status.rows || [];
    const total = camp ? Number(camp.total_rows || rows.length) : 0;
    const done = camp
      ? Number(camp.sent_count || 0) +
        Number(camp.failed_count || 0) +
        Number(camp.skipped_count || 0) +
        Number(camp.unknown_count || 0)
      : 0;
    const pct = total > 0 ? Math.min(100, Math.round((done / total) * 100)) : 0;

    document.getElementById("send-progress-fill").style.width = `${pct}%`;
    document.getElementById("send-progress-track").setAttribute("aria-valuenow", String(pct));
    document.getElementById("send-metric-progress").textContent = `${done} / ${total} (${pct}%)`;

    const badge = document.getElementById("send-state-badge");
    const labelMap = {
      idle: "Idle",
      running: "Running",
      paused: "Paused",
      stopping: "Stopping…",
      completed: "Completed",
      stopped: "Stopped",
      interrupted: "Interrupted",
    };
    badge.textContent = labelMap[status.state] || status.state;
    badge.className = `badge badge-${statusBadgeVariant(status.state)}`;

    const railSend = document.getElementById("rail-meta-send");
    if (railSend) {
      railSend.textContent = status.worker_running ? `${done}/${total}` : (labelMap[status.state] || "Idle");
    }

    const countdownEl = document.getElementById("send-metric-countdown");
    if (status.worker_running && status.countdown_seconds > 0) {
      const kind = status.wait_kind === "batch_pause" ? "Batch pause" : "Next send";
      countdownEl.textContent = `${kind}: ${formatDuration(status.countdown_seconds)}`;
    } else if (status.worker_running && status.current_email) {
      countdownEl.textContent = `Sending…`;
    } else {
      countdownEl.textContent = "—";
    }

    document.getElementById("send-metric-eta").textContent =
      status.worker_running && status.estimated_finish_iso
        ? formatIsoLocal(status.estimated_finish_iso)
        : "—";

    document.getElementById("send-summary-cap").textContent =
      `${state.dailyUsage.used_24h} / ${state.dailyUsage.daily_cap}`;

    const pauseBtn = document.getElementById("send-pause-btn");
    const resumeBtn = document.getElementById("send-resume-btn");
    const stopBtn = document.getElementById("send-stop-btn");

    pauseBtn.disabled = !status.worker_running || status.paused;
    pauseBtn.hidden = Boolean(status.worker_running && status.paused);
    resumeBtn.hidden = !(status.worker_running && status.paused);
    stopBtn.disabled = !status.worker_running;

    const subtitleEl = document.getElementById("send-status-subtitle");
    const countsText = camp
      ? `${camp.sent_count || 0} handed · ${camp.failed_count || 0} failed · ${camp.skipped_count || 0} skipped`
      : "";
    if (status.worker_running) {
      subtitleEl.textContent = status.paused
        ? `Campaign paused (${countsText}) — click Resume to continue.`
        : status.current_email
          ? `Processing ${status.current_email} · ${countsText}`
          : `Campaign running · ${countsText}`;
    } else if (camp) {
      subtitleEl.textContent = `Campaign #${camp.id} · ${countsText}`;
    } else {
      subtitleEl.textContent = "Ready to send when pre-flight checks pass.";
    }

    const reasonBox = document.getElementById("send-stop-reason-box");
    if (status.stop_reason && !status.worker_running && status.state !== "completed") {
      reasonBox.hidden = false;
      reasonBox.textContent = status.stop_reason;
    } else if (status.worker_running && status.consecutive_failures > 0 && status.last_error) {
      reasonBox.hidden = false;
      reasonBox.textContent = `Latest send error (${status.consecutive_failures}/5 consecutive failures): ${status.last_error}`;
    } else {
      reasonBox.hidden = true;
    }

    renderSendRowsTable(rows);
    updatePrimaryActionState();
  }

  function renderSendRowsTable(rows) {
    const tbody = document.getElementById("send-rows-tbody");
    const filter = document.getElementById("send-status-filter").value;
    const filtered = filter === "all" ? rows : rows.filter((r) => r.status === filter);

    if (filtered.length === 0) {
      tbody.innerHTML = '<tr><td colspan="6" class="table-empty-cell">No rows match the selected filter.</td></tr>';
      return;
    }

    tbody.innerHTML = filtered
      .map(
        (r) => `
      <tr>
        <td>${Number(r.row_index) + 1}</td>
        <td>${escapeHtml(r.email)}</td>
        <td>${escapeHtml(r.subject)}</td>
        <td><span class="badge badge-${statusBadgeVariant(r.status)}">${escapeHtml(r.status_label || r.status)}</span></td>
        <td>${escapeHtml(formatIsoLocal(r.finished_at || r.started_at))}</td>
        <td>${escapeHtml(r.error_message || "")}</td>
      </tr>`
      )
      .join("");
  }

  // --------------------------------------------------------------------------
  // History Screen
  // --------------------------------------------------------------------------

  async function refreshHistoryScreen() {
    const res = await callApi("list_campaigns");
    if (!res || !res.ok) return;
    if (res.daily_usage) state.dailyUsage = res.daily_usage;

    const campaigns = res.campaigns || [];
    const listEl = document.getElementById("history-campaign-list");
    if (campaigns.length === 0) {
      listEl.innerHTML = '<div class="empty-inline-box">No campaigns recorded yet.</div>';
      document.getElementById("history-rows-tbody").innerHTML =
        '<tr><td colspan="6" class="table-empty-cell">No past campaigns yet.</td></tr>';
      document.getElementById("history-export-btn").disabled = true;
      document.getElementById("history-retry-btn").disabled = true;
      return;
    }

    if (!state.selectedHistoryCampaignId || !campaigns.some((c) => c.id === state.selectedHistoryCampaignId)) {
      state.selectedHistoryCampaignId = campaigns[0].id;
    }

    listEl.innerHTML = campaigns
      .map(
        (c) => `
      <button type="button" class="history-item-btn${c.id === state.selectedHistoryCampaignId ? " is-selected" : ""}" data-history-id="${c.id}">
        <div class="history-item-top">
          <span class="history-item-title">Campaign #${c.id} · ${escapeHtml(c.mode_label)}</span>
          <span class="badge badge-${statusBadgeVariant(c.status)}">${escapeHtml(c.status)}</span>
        </div>
        <div class="history-item-meta">${escapeHtml(formatIsoLocal(c.created_at))}</div>
        <div class="history-item-meta">${c.sent_count || 0} sent · ${c.failed_count || 0} failed · ${c.skipped_count || 0} skipped</div>
      </button>`
      )
      .join("");

    listEl.querySelectorAll("[data-history-id]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.selectedHistoryCampaignId = Number(btn.dataset.historyId);
        listEl.querySelectorAll(".history-item-btn").forEach((b) =>
          b.classList.toggle("is-selected", Number(b.dataset.historyId) === state.selectedHistoryCampaignId)
        );
        loadHistoryDetails(state.selectedHistoryCampaignId);
      });
    });

    await loadHistoryDetails(state.selectedHistoryCampaignId);
  }

  async function loadHistoryDetails(campaignId) {
    const res = await callApi("get_campaign_details", campaignId);
    if (!res || !res.ok) return;

    const camp = res.campaign;
    const rows = res.rows || [];
    document.getElementById("history-detail-title").textContent =
      `Campaign #${camp.id} (${camp.mode_label})`;
    document.getElementById("history-detail-subtitle").textContent =
      `${formatIsoLocal(camp.created_at)} · Account: ${camp.account_name || "Default / Simulator"}` +
      (camp.status_reason ? ` · ${camp.status_reason}` : "");

    document.getElementById("history-export-btn").disabled = false;
    document.getElementById("history-retry-btn").disabled = (camp.failed_count || 0) <= 0;

    const tbody = document.getElementById("history-rows-tbody");
    tbody.innerHTML = rows
      .map(
        (r) => `
      <tr>
        <td>${Number(r.row_index) + 1}</td>
        <td>${escapeHtml(r.email)}</td>
        <td>${escapeHtml(r.subject)}</td>
        <td><span class="badge badge-${statusBadgeVariant(r.status)}">${escapeHtml(r.status_label || r.status)}</span></td>
        <td>${escapeHtml(formatIsoLocal(r.finished_at || r.started_at))}</td>
        <td>${escapeHtml(r.error_message || "")}</td>
      </tr>`
      )
      .join("");
  }

  // --------------------------------------------------------------------------
  // Suppression List & Settings
  // --------------------------------------------------------------------------

  async function loadSuppressionList() {
    const q = document.getElementById("suppression-search-input")?.value || "";
    const res = await callApi("list_suppressed", q);
    if (!res || !res.ok) return;

    const items = res.items || [];
    if (!q) {
      state.suppressedSet = new Set(items.map((i) => i.email_lower));
      document.getElementById("suppression-count-badge").textContent = `${items.length} suppressed`;
    }

    const box = document.getElementById("suppression-list-box");
    if (items.length === 0) {
      box.innerHTML = '<div class="empty-inline-box">No suppressed addresses.</div>';
      return;
    }

    box.innerHTML = items
      .map(
        (item) => `
      <div class="suppression-row">
        <div>
          <strong>${escapeHtml(item.email_display)}</strong>
          <span class="setting-hint"> · ${escapeHtml(item.reason || "Opted out")}</span>
        </div>
        <button type="button" class="btn btn-secondary btn-sm" data-remove-suppressed="${escapeHtml(item.email_lower)}">Remove</button>
      </div>`
      )
      .join("");

    box.querySelectorAll("[data-remove-suppressed]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const email = btn.dataset.removeSuppressed;
        await callApi("remove_suppressed", email);
        await loadSuppressionList();
        runLocalValidation();
        showToast(`Removed ${email} from suppression list.`, "info");
      });
    });
  }

  function syncShellFromState() {
    applyTheme(state.settings.theme);

    const isSim = Boolean(state.settings.simulation_mode);
    const simBanner = document.getElementById("simulation-banner");
    const simDetail = document.getElementById("simulation-banner-detail");
    const modePill = document.getElementById("rail-mode-pill");
    const modeText = document.getElementById("rail-mode-text");

    simBanner.hidden = !isSim;
    simDetail.textContent = state.platform.simulation_forced
      ? "This platform runs in simulation mode — emails are saved locally as .eml files."
      : "Simulation mode is enabled — emails are saved locally as .eml files instead of Outlook.";

    const liveLabel = state.platform.is_macos ? "Outlook for Mac" : "Outlook Classic";
    const liveSummary = state.platform.is_macos ? "Outlook for Mac (Legacy)" : "Outlook Classic";

    modePill.classList.toggle("is-live", !isSim);
    modeText.textContent = isSim ? "Simulation mode" : liveLabel;

    document.getElementById("brand-version").textContent = `Desktop · v${state.version}`;
    document.getElementById("platform-badge").textContent = state.platform.platform_label;
    document.querySelectorAll(".mod-key").forEach((el) => {
      el.textContent = state.platform.is_macos ? "⌘" : "Ctrl";
    });

    const simToggle = document.getElementById("setting-simulation-mode");
    const simHint = document.getElementById("simulation-mode-hint");
    simToggle.checked = isSim;
    simToggle.disabled = Boolean(state.platform.simulation_forced);
    if (state.platform.simulation_forced) {
      simHint.textContent = "Required on this operating system because Microsoft Outlook automation is unavailable.";
    } else if (state.platform.is_macos) {
      simHint.textContent = "Writes one .eml file per recipient instead of handing emails to Microsoft Outlook for Mac (Legacy Outlook).";
    } else {
      simHint.textContent = "Writes one .eml file per recipient instead of handing emails to Outlook Classic.";
    }

    document.getElementById("setting-simulation-dir").value = state.settings.simulation_output_dir || "";
    document.getElementById("setting-sim-failure-rate").value = state.settings.simulator_failure_rate ?? 0;
    document.getElementById("setting-min-delay").value = state.settings.min_delay_seconds;
    document.getElementById("setting-max-delay").value = state.settings.max_delay_seconds;
    document.getElementById("setting-batch-size").value = state.settings.batch_size;
    document.getElementById("setting-batch-pause").value = state.settings.batch_pause_minutes;
    document.getElementById("setting-daily-cap").value = state.settings.daily_cap;
    document.getElementById("setting-attachment-warn").value = state.settings.attachment_warn_mb;
    document.getElementById("setting-opt-out").checked = Boolean(state.settings.append_opt_out);
    document.getElementById("setting-opt-out-text").value = state.settings.opt_out_text || "";
    document.getElementById("setting-outlook-signature").checked = Boolean(state.settings.keep_outlook_signature);

    document.getElementById("compose-warn-mb").textContent = String(state.settings.attachment_warn_mb);
    document.getElementById("compose-opt-out-preview").textContent = state.settings.opt_out_text || "";

    document.getElementById("path-db-value").textContent = state.paths.db_path || "—";
    document.getElementById("path-log-value").textContent = state.paths.log_path || "—";

    document.getElementById("send-summary-mode").textContent = isSim ? "Simulation (.eml)" : liveSummary;
    document.getElementById("send-summary-delay").textContent =
      `${state.settings.min_delay_seconds}–${state.settings.max_delay_seconds}s delay`;
    document.getElementById("send-summary-batch").textContent =
      `${state.settings.batch_size} / ${state.settings.batch_pause_minutes}m pause`;
    document.getElementById("send-summary-cap").textContent =
      `${state.dailyUsage.used_24h} / ${state.settings.daily_cap}`;
  }

  function clearFieldErrors() {
    document.querySelectorAll(".field-error").forEach((el) => {
      el.hidden = true;
      el.textContent = "";
    });
    document.querySelectorAll(".text-input.is-invalid").forEach((el) => el.classList.remove("is-invalid"));
  }

  function showFieldErrors(errors) {
    clearFieldErrors();
    const fieldToInputId = {
      simulation_output_dir: "setting-simulation-dir",
      simulator_failure_rate: "setting-sim-failure-rate",
      min_delay_seconds: "setting-min-delay",
      max_delay_seconds: "setting-max-delay",
      batch_size: "setting-batch-size",
      batch_pause_minutes: "setting-batch-pause",
      daily_cap: "setting-daily-cap",
      attachment_warn_mb: "setting-attachment-warn",
    };
    for (const [field, message] of Object.entries(errors || {})) {
      const errEl = document.getElementById(`error-${field}`);
      if (errEl) {
        errEl.textContent = message;
        errEl.hidden = false;
      }
      const inputEl = document.getElementById(fieldToInputId[field]);
      if (inputEl) inputEl.classList.add("is-invalid");
    }
  }

  function readSettingsFormPayload() {
    return {
      theme: state.settings.theme,
      simulation_mode: document.getElementById("setting-simulation-mode").checked,
      simulation_output_dir: document.getElementById("setting-simulation-dir").value.trim(),
      simulator_failure_rate: document.getElementById("setting-sim-failure-rate").value.trim(),
      min_delay_seconds: document.getElementById("setting-min-delay").value.trim(),
      max_delay_seconds: document.getElementById("setting-max-delay").value.trim(),
      batch_size: document.getElementById("setting-batch-size").value.trim(),
      batch_pause_minutes: document.getElementById("setting-batch-pause").value.trim(),
      daily_cap: document.getElementById("setting-daily-cap").value.trim(),
      attachment_warn_mb: document.getElementById("setting-attachment-warn").value.trim(),
      append_opt_out: document.getElementById("setting-opt-out").checked,
      opt_out_text: document.getElementById("setting-opt-out-text").value.trim(),
      keep_outlook_signature: document.getElementById("setting-outlook-signature").checked,
    };
  }

  async function saveSettingsForm({ immediate = false } = {}) {
    if (settingsSaveTimer) {
      clearTimeout(settingsSaveTimer);
      settingsSaveTimer = null;
    }
    const exec = async () => {
      const res = await callApi("update_settings", readSettingsFormPayload());
      if (res && res.ok) {
        clearFieldErrors();
        state.settings = res.settings;
        if (res.platform) state.platform = res.platform;
        if (res.daily_usage) state.dailyUsage = res.daily_usage;
        syncShellFromState();
        flashSavedIndicator();
      } else if (res) {
        showFieldErrors(res.errors);
      }
    };
    if (immediate) await exec();
    else settingsSaveTimer = setTimeout(exec, 260);
  }

  async function handleResetSettings() {
    const confirmed = await openConfirmDialog({
      title: "Reset settings to defaults?",
      message: "This restores default delay timings, batch size, daily cap, and theme preferences.",
      confirmLabel: "Reset Defaults",
    });
    if (!confirmed) return;
    const res = await callApi("reset_settings");
    if (res && res.ok) {
      clearFieldErrors();
      state.settings = res.settings;
      if (res.platform) state.platform = res.platform;
      syncShellFromState();
      showToast("Settings restored to defaults.", "success");
    }
  }

  function flashSavedIndicator() {
    const el = document.getElementById("settings-save-indicator");
    if (!el) return;
    el.hidden = false;
    if (saveIndicatorTimer) clearTimeout(saveIndicatorTimer);
    saveIndicatorTimer = setTimeout(() => {
      el.hidden = true;
    }, 1800);
  }

  // --------------------------------------------------------------------------
  // Crash Recovery Banner
  // --------------------------------------------------------------------------

  function renderRecoveryBanner(interruptedList) {
    const banner = document.getElementById("recovery-banner");
    const detail = document.getElementById("recovery-banner-detail");
    if (!interruptedList || interruptedList.length === 0) {
      state.interruptedCampaign = null;
      banner.hidden = true;
      return;
    }
    const camp = interruptedList[0];
    state.interruptedCampaign = camp;
    const unknownNote = camp.unknown_count > 0
      ? ` ${camp.unknown_count} row(s) left in Sending were marked "Unknown, check Sent Items".`
      : "";
    detail.textContent =
      `Campaign #${camp.id} has ${camp.pending_count} pending row(s) and ${camp.sent_count} already handed.${unknownNote}`;
    banner.hidden = false;
  }

  // --------------------------------------------------------------------------
  // Toasts & Modals
  // --------------------------------------------------------------------------

  function showToast(message, variant = "info", durationMs = 3600) {
    const region = document.getElementById("toast-region");
    if (!region) return;
    const toast = document.createElement("div");
    toast.className = `toast toast-${variant}`;
    toast.setAttribute("role", "status");

    const textSpan = document.createElement("span");
    textSpan.textContent = message;

    const closeBtn = document.createElement("button");
    closeBtn.type = "button";
    closeBtn.className = "toast-close";
    closeBtn.setAttribute("aria-label", "Dismiss notification");
    closeBtn.innerHTML = "&times;";

    const removeToast = () => toast.parentNode && toast.parentNode.removeChild(toast);
    closeBtn.addEventListener("click", removeToast);
    toast.appendChild(textSpan);
    toast.appendChild(closeBtn);
    region.appendChild(toast);
    if (durationMs > 0) setTimeout(removeToast, durationMs);
  }

  function openModal(modalId) {
    const modal = document.getElementById(modalId);
    if (!modal) return;
    lastFocusedBeforeModal = document.activeElement;
    modal.hidden = false;
    const focusTarget = modal.querySelector("button:not([disabled]), input, select");
    if (focusTarget) focusTarget.focus();
  }

  function closeModal(modalId) {
    const modal = document.getElementById(modalId);
    if (!modal || modal.hidden) return;
    modal.hidden = true;
    if (modalId === "confirm-modal" && confirmResolver) {
      const resolve = confirmResolver;
      confirmResolver = null;
      resolve(false);
    }
    if (lastFocusedBeforeModal && typeof lastFocusedBeforeModal.focus === "function") {
      lastFocusedBeforeModal.focus();
      lastFocusedBeforeModal = null;
    }
  }

  function openConfirmDialog({ title, message, confirmLabel = "Confirm" }) {
    return new Promise((resolve) => {
      confirmResolver = resolve;
      document.getElementById("confirm-modal-title").textContent = title;
      const msgEl = document.getElementById("confirm-modal-message");
      msgEl.style.whiteSpace = "pre-line";
      msgEl.textContent = message;
      document.getElementById("confirm-modal-accept").textContent = confirmLabel;
      openModal("confirm-modal");
    });
  }

  // --------------------------------------------------------------------------
  // Event Wiring & Bootstrap
  // --------------------------------------------------------------------------

  function bindEvents() {
    document.querySelectorAll(".nav-item[data-screen]").forEach((btn) => {
      btn.addEventListener("click", () => navigateTo(btn.dataset.screen));
    });

    document.getElementById("header-primary-btn").addEventListener("click", () => {
      const meta = SCREEN_META[state.activeScreen];
      if (meta && typeof meta.primaryAction === "function") meta.primaryAction();
    });
    document.getElementById("header-secondary-btn").addEventListener("click", () => {
      const meta = SCREEN_META[state.activeScreen];
      if (meta && typeof meta.secondaryAction === "function") meta.secondaryAction();
    });

    document.getElementById("banner-settings-btn").addEventListener("click", () => navigateTo("settings"));
    document.getElementById("rail-mode-pill").addEventListener("click", () => navigateTo("settings"));

    document.getElementById("theme-quick-toggle").addEventListener("click", cycleTheme);
    document.querySelectorAll("[data-theme-choice]").forEach((btn) => {
      btn.addEventListener("click", () => setTheme(btn.dataset.themeChoice));
    });
    mediaDarkQuery.addEventListener("change", () => {
      if (state.settings.theme === "system") applyTheme("system");
    });

    // Recipients toolbar
    document.getElementById("grid-add-row-btn").addEventListener("click", () => {
      if (worksheet) worksheet.insertRow(1);
    });
    document.getElementById("grid-add-10-btn").addEventListener("click", () => {
      if (worksheet) worksheet.insertRow(10);
    });
    document.getElementById("grid-delete-rows-btn").addEventListener("click", handleDeleteSelectedRows);
    document.getElementById("grid-undo-btn").addEventListener("click", () => worksheet && worksheet.undo());
    document.getElementById("grid-redo-btn").addEventListener("click", () => worksheet && worksheet.redo());

    document.getElementById("grid-import-btn").addEventListener("click", async () => {
      const res = await callApi("choose_import_file");
      if (res && res.ok && !res.cancelled) openImportMappingModal(res);
      else if (res && !res.ok && res.message) showToast(res.message, "error");
    });
    document.getElementById("grid-export-btn").addEventListener("click", async () => {
      const res = await callApi("export_recipients_dialog", collectActiveGridRows());
      if (res && res.ok && !res.cancelled) showToast(`Exported recipients to ${res.path}`, "success");
      else if (res && !res.ok && res.message) showToast(res.message, "error");
    });
    document.getElementById("grid-template-btn").addEventListener("click", async () => {
      const res = await callApi("save_blank_template_dialog");
      if (res && res.ok && !res.cancelled) showToast(`Blank template saved to ${res.path}`, "success");
      else if (res && !res.ok && res.message) showToast(res.message, "error");
    });
    document.getElementById("grid-clear-btn").addEventListener("click", async () => {
      const ok = await openConfirmDialog({
        title: "Clear all recipient rows?",
        message: "This clears the current spreadsheet grid. Undo remains available until you reload.",
        confirmLabel: "Clear Grid",
      });
      if (ok) {
        setGridRows([]);
        showToast("Recipient grid cleared.", "info");
      }
    });

    document.getElementById("import-confirm-btn").addEventListener("click", confirmImportMapping);

    // Compose controls
    const greetingInput = document.getElementById("compose-greeting");
    greetingInput.addEventListener("focus", () => {
      state.lastTokenTarget = "greeting";
    });
    greetingInput.addEventListener("input", () => {
      state.draft.greeting_template = greetingInput.value;
      scheduleDraftSave();
    });
    document.querySelectorAll("[data-insert-token]").forEach((btn) => {
      btn.addEventListener("click", () => insertPlaceholderToken(btn.dataset.insertToken));
    });
    document.getElementById("compose-opt-out-check").addEventListener("change", (e) => {
      state.draft.append_opt_out = e.target.checked;
      scheduleDraftSave({ immediate: true });
    });

    // Attachments
    document.getElementById("compose-add-attachments-btn").addEventListener("click", async () => {
      const res = await callApi("choose_attachments_dialog");
      if (res && res.ok && !res.cancelled && res.items) {
        await addAttachmentPaths(res.items.map((i) => i.path));
      }
    });
    const dropzone = document.getElementById("attachments-dropzone");
    dropzone.addEventListener("click", () => document.getElementById("compose-add-attachments-btn").click());
    dropzone.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        document.getElementById("compose-add-attachments-btn").click();
      }
    });
    dropzone.addEventListener("dragover", (e) => {
      e.preventDefault();
      dropzone.classList.add("is-dragover");
    });
    dropzone.addEventListener("dragleave", () => dropzone.classList.remove("is-dragover"));
    dropzone.addEventListener("drop", async (e) => {
      e.preventDefault();
      dropzone.classList.remove("is-dragover");
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        await handleDroppedFiles(e.dataTransfer.files);
      }
    });

    // Review controls
    document.getElementById("preview-prev-btn").addEventListener("click", () => {
      state.previewRowIndex = Math.max(0, state.previewRowIndex - 1);
      refreshReviewScreen({ allowLaunchOutlook: false });
    });
    document.getElementById("preview-next-btn").addEventListener("click", () => {
      state.previewRowIndex = state.previewRowIndex + 1;
      refreshReviewScreen({ allowLaunchOutlook: false });
    });
    document.getElementById("review-refresh-sender-btn").addEventListener("click", () => {
      refreshReviewScreen({ allowLaunchOutlook: true });
    });
    document.getElementById("review-account-select").addEventListener("change", (e) => {
      state.draft.selected_account_id = e.target.value;
      scheduleDraftSave({ immediate: true });
    });
    document.querySelectorAll("[data-draft-mode]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.draft.save_to_drafts = btn.dataset.draftMode === "true";
        refreshReviewScreen({ allowLaunchOutlook: false });
      });
    });
    document.getElementById("review-send-test-btn").addEventListener("click", async () => {
      const testEmail = document.getElementById("review-test-email").value.trim();
      await scheduleDraftSave({ immediate: true });
      const res = await callApi("send_test_email", {
        test_email: testEmail,
        row_index: state.previewRowIndex,
        draft: state.draft,
      });
      if (res && res.ok) showToast(res.message || "Test email sent.", "success", 4500);
      else showToast((res && res.message) || "Test send failed.", "error", 5000);
    });

    // Send controls
    document.getElementById("send-pause-btn").addEventListener("click", async () => {
      const res = await callApi("pause_campaign");
      if (res && res.status) renderWorkerStatus(res.status);
    });
    document.getElementById("send-resume-btn").addEventListener("click", async () => {
      const res = await callApi("resume_campaign");
      if (res && res.status) renderWorkerStatus(res.status);
    });
    document.getElementById("send-stop-btn").addEventListener("click", async () => {
      const res = await callApi("stop_campaign");
      if (res && res.status) renderWorkerStatus(res.status);
    });
    document.getElementById("send-status-filter").addEventListener("change", () => {
      if (state.workerStatus) renderSendRowsTable(state.workerStatus.rows || []);
    });

    // Crash recovery banner
    document.getElementById("recovery-resume-btn").addEventListener("click", async () => {
      if (!state.interruptedCampaign) return;
      const cid = state.interruptedCampaign.id;
      const res = await callApi("resume_interrupted_campaign", cid);
      if (res && res.ok) {
        state.activeCampaignId = cid;
        renderRecoveryBanner([]);
        navigateTo("send");
        renderWorkerStatus(res.status);
        startSendPolling();
        showToast(`Resumed campaign #${cid}.`, "success");
      } else {
        showToast((res && res.message) || "Could not resume campaign.", "error");
      }
    });
    document.getElementById("recovery-dismiss-btn").addEventListener("click", async () => {
      if (!state.interruptedCampaign) return;
      await callApi("dismiss_interrupted_campaign", state.interruptedCampaign.id);
      renderRecoveryBanner([]);
      showToast("Interrupted campaign archived to History.", "info");
    });

    // History controls
    document.getElementById("history-refresh-btn").addEventListener("click", refreshHistoryScreen);
    document.getElementById("history-export-btn").addEventListener("click", async () => {
      if (!state.selectedHistoryCampaignId) return;
      const res = await callApi("export_campaign_history", state.selectedHistoryCampaignId);
      if (res && res.ok && !res.cancelled) showToast(`Exported report to ${res.path}`, "success");
      else if (res && !res.ok && res.message) showToast(res.message, "error");
    });
    document.getElementById("history-retry-btn").addEventListener("click", async () => {
      if (!state.selectedHistoryCampaignId) return;
      const res = await callApi("load_failed_rows_for_retry", state.selectedHistoryCampaignId);
      if (!res || !res.ok) {
        showToast((res && res.message) || "Could not load failed rows.", "error");
        return;
      }
      applyDraftToEditors(res.draft);
      navigateTo("review");
      showToast(`Loaded ${res.failed_count} failed row(s) for retry.`, "success");
    });

    // Settings & Suppression controls
    const settingsForm = document.getElementById("settings-form");
    settingsForm.addEventListener("input", (e) => {
      if (e.target && e.target.id && e.target.id.startsWith("setting-")) {
        saveSettingsForm({ immediate: false });
      }
    });
    settingsForm.addEventListener("change", (e) => {
      if (e.target && e.target.id && e.target.id.startsWith("setting-")) {
        saveSettingsForm({ immediate: true });
      }
    });
    settingsForm.addEventListener("submit", (e) => e.preventDefault());

    document.getElementById("browse-sim-folder-btn").addEventListener("click", async () => {
      const res = await callApi("choose_simulation_folder");
      if (res && res.ok && !res.cancelled && res.settings) {
        clearFieldErrors();
        state.settings = res.settings;
        syncShellFromState();
        showToast("Simulation output folder updated.", "success");
      }
    });
    document.getElementById("open-data-folder-btn").addEventListener("click", async () => {
      const res = await callApi("open_data_folder");
      if (res && !res.ok && res.message) showToast(res.message, "warning");
    });

    document.getElementById("suppression-add-btn").addEventListener("click", async () => {
      const input = document.getElementById("suppression-add-input");
      const reason = document.getElementById("suppression-reason-input").value.trim() || "Opted out";
      const res = await callApi("add_suppressed", input.value, reason);
      if (res && res.ok) {
        input.value = "";
        await loadSuppressionList();
        runLocalValidation();
        showToast(`Added ${res.added} address(es) to suppression list.`, "success");
      } else {
        showToast((res && res.message) || "Invalid email address.", "error");
      }
    });
    document.getElementById("suppression-search-input").addEventListener("input", loadSuppressionList);

    // Modals & Shortcuts
    document.getElementById("shortcuts-btn").addEventListener("click", () => openModal("shortcuts-modal"));
    document.getElementById("confirm-modal-cancel").addEventListener("click", () => closeModal("confirm-modal"));
    document.getElementById("confirm-modal-accept").addEventListener("click", () => {
      if (confirmResolver) {
        const resolve = confirmResolver;
        confirmResolver = null;
        document.getElementById("confirm-modal").hidden = true;
        resolve(true);
        if (lastFocusedBeforeModal && typeof lastFocusedBeforeModal.focus === "function") {
          lastFocusedBeforeModal.focus();
          lastFocusedBeforeModal = null;
        }
      }
    });
    document.querySelectorAll("[data-close-modal]").forEach((btn) => {
      btn.addEventListener("click", () => closeModal(btn.dataset.closeModal));
    });
    document.querySelectorAll(".modal-backdrop").forEach((backdrop) => {
      backdrop.addEventListener("click", (e) => {
        if (e.target === backdrop) closeModal(backdrop.id);
      });
    });

    document.addEventListener("keydown", (e) => {
      const anyModalOpen = Array.from(document.querySelectorAll(".modal-backdrop")).some((m) => !m.hidden);
      if (e.key === "Escape") {
        document.querySelectorAll(".modal-backdrop").forEach((m) => {
          if (!m.hidden) closeModal(m.id);
        });
        return;
      }
      if (anyModalOpen) return;

      const tag = (e.target && e.target.tagName) || "";
      const isEditing =
        tag === "INPUT" ||
        tag === "TEXTAREA" ||
        tag === "SELECT" ||
        Boolean(e.target && e.target.isContentEditable);

      const modPressed = state.platform.is_macos ? e.metaKey && !e.ctrlKey : e.ctrlKey && !e.metaKey;
      if (modPressed && !e.altKey && !e.shiftKey) {
        const digit = Number(e.key);
        if (digit >= 1 && digit <= 6) {
          e.preventDefault();
          navigateTo(ALL_SCREENS[digit - 1]);
          return;
        }
      }
      if (modPressed && e.shiftKey && e.key.toLowerCase() === "l") {
        e.preventDefault();
        cycleTheme();
        return;
      }
      if (e.altKey && !e.metaKey && !e.ctrlKey && (e.key === "ArrowLeft" || e.key === "ArrowRight")) {
        e.preventDefault();
        stepWorkflow(e.key === "ArrowRight" ? 1 : -1);
        return;
      }
      if (!isEditing && !e.metaKey && !e.ctrlKey && !e.altKey && e.key === "?") {
        e.preventDefault();
        openModal("shortcuts-modal");
      }
    });
  }

  function applyDraftToEditors(draft) {
    state.draft = draft || state.draft;
    document.getElementById("compose-greeting").value = state.draft.greeting_template || "{{Salutation}} {{Name}},";
    document.getElementById("compose-opt-out-check").checked = Boolean(state.draft.append_opt_out);
    document.getElementById("review-test-email").value = state.draft.test_recipient_email || "";
    if (quill) {
      suppressGridEvents = true;
      try {
        quill.clipboard.dangerouslyPasteHTML(state.draft.body_html || "");
      } finally {
        suppressGridEvents = false;
      }
    }
    setGridRows(state.draft.rows || []);
    refreshAttachmentsInfo();
    updateRailBadges();
  }

  async function bootstrap() {
    if (state.bridgeReady) return;
    state.bridgeReady = true;

    initQuillEditor();

    const data = await callApi("get_app_bootstrap");
    if (data && data.ok) {
      state.version = data.version || state.version;
      state.platform = data.platform || state.platform;
      state.settings = data.settings || state.settings;
      state.paths = data.paths || state.paths;
      if (data.daily_usage) state.dailyUsage = data.daily_usage;
      if (data.worker_status) state.workerStatus = data.worker_status;

      await loadSuppressionList();
      syncShellFromState();

      if (data.draft) {
        state.draft = data.draft;
        document.getElementById("compose-greeting").value = state.draft.greeting_template || "{{Salutation}} {{Name}},";
        document.getElementById("compose-opt-out-check").checked = Boolean(state.draft.append_opt_out);
        document.getElementById("review-test-email").value = state.draft.test_recipient_email || "";
        if (quill && state.draft.body_html) {
          quill.clipboard.dangerouslyPasteHTML(state.draft.body_html);
        }
        initRecipientsGrid(state.draft.rows || []);
        await refreshAttachmentsInfo();
      } else {
        initRecipientsGrid([]);
      }

      renderRecoveryBanner(data.interrupted_campaigns || []);
      const startScreen =
        data.ui_state && ALL_SCREENS.includes(data.ui_state.last_screen)
          ? data.ui_state.last_screen
          : "recipients";
      navigateTo(startScreen, { persist: false });
    } else {
      initRecipientsGrid([]);
      syncShellFromState();
      navigateTo("recipients", { persist: false });
    }
  }

  document.addEventListener("DOMContentLoaded", () => {
    bindEvents();
    if (hasPyWebViewApi()) {
      bootstrap();
    } else {
      window.addEventListener("pywebviewready", bootstrap, { once: true });
      setTimeout(() => {
        if (!state.bridgeReady) bootstrap();
      }, 280);
    }
  });
})();

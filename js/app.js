/* =====================================================================
   SolarLink Connect — App shell
   ===================================================================== */

// Baked-in defaults so anyone opening this page (not just whoever first
// configured it) gets a working connection without typing anything in.
// Neither value is sensitive — the actual credential (the Google service
// account's private key) lives only in the deployed proxy, never here.
// Settings can still override these; whatever's saved in this browser's
// localStorage always wins over these defaults.
const DEFAULT_PROXY_BASE_URL = "https://solarlink-cors-proxy.saxon-solarlink.workers.dev";
const DEFAULT_SPREADSHEET_ID = "1Sq2AYWWDOBvlrrvcesw3bxrJHWE0xe-m5i_qkG46BCY";
const DEFAULT_SIGNIN_CLIENT_ID = "336493659847-g7ip6cjvb4un4ouru4fod3605a50q2gu.apps.googleusercontent.com";

const App = (() => {
  let connections = [];      // cached from Google Sheets (or local draft before first sync)
  let activeAuthByConn = {}; // connectionId -> { base, headers, ... } from buildAuth()
  let currentView = "dashboard";
  let pendingBrand = null;   // brand selected inside Add Company modal
  let currentRole = null;    // "Admin" | "User" — set once whoAmI() succeeds
  let currentEmail = null;   // signed-in user's email — stamped on every audit entry
  let settingsUnlocked = false; // Settings tab is password-locked; re-locks whenever you leave it
  let stationsModalDirty = false;

  const els = {};

  function qs(id) { return document.getElementById(id); }

  async function boot() {
    cacheEls();
    wireStaticEvents();

    if (!ProxyClient.getProxyBaseUrl() && DEFAULT_PROXY_BASE_URL) {
      ProxyClient.setProxyBaseUrl(DEFAULT_PROXY_BASE_URL);
    }
    let cfg = SheetsClient.loadConfig();
    if (!cfg?.spreadsheetId && DEFAULT_SPREADSHEET_ID) {
      cfg = { ...(cfg || {}), spreadsheetId: DEFAULT_SPREADSHEET_ID };
      SheetsClient.saveConfig(cfg);
    }
    if (!AuthClient.loadClientId() && DEFAULT_SIGNIN_CLIENT_ID) {
      AuthClient.saveClientId(DEFAULT_SIGNIN_CLIENT_ID);
    }
    qs("cfgSpreadsheetId").value = cfg?.spreadsheetId || "";
    qs("cfgProxyUrl").value = ProxyClient.getProxyBaseUrl();
    qs("cfgSignInClientId").value = AuthClient.loadClientId();
    qs("cfgSchedulerUrl").value = SchedulerClient.getBaseUrl();

    startAuthGate();
  }

  /* ---------------------------- sign-in gate ---------------------------- */

  function startAuthGate(retriesLeft = 20) {
    const clientId = AuthClient.loadClientId();
    if (!clientId) {
      qs("authGateNotConfigured").hidden = false;
      return;
    }
    qs("authGateNotConfigured").hidden = true;

    if (typeof google === "undefined") {
      // The Google Sign-In script (accounts.google.com/gsi/client) hasn't
      // finished loading yet — wait briefly and retry rather than silently
      // showing an empty box. If it never loads (ad blocker, network
      // block), say so plainly instead of leaving the gate blank forever.
      if (retriesLeft > 0) { setTimeout(() => startAuthGate(retriesLeft - 1), 150); return; }
      const box = qs("authGateError");
      box.hidden = false;
      box.innerHTML = `<strong>Google Sign-In didn't load</strong>Check your internet connection or whether an ad/script blocker is blocking accounts.google.com, then reload the page.`;
      return;
    }
    const ok = AuthClient.init(onGoogleSignedIn);
    if (ok) AuthClient.renderButton(qs("authGateButton"));
  }

  async function onGoogleSignedIn() {
    qs("authGateError").hidden = true;
    qs("authGateButton").innerHTML = `<span class="field-help">Checking access…</span>`;
    try {
      const who = await SheetsClient.whoAmI();
      currentRole = who.role;
      currentEmail = who.email;
      qs("authGateOverlay").classList.remove("active");
      qs("authUserLabel").textContent = `${who.email} · ${who.role}`;
      qs("navAudit").hidden = who.role !== "Admin";
      Audit.log("Sign in", "", `Role: ${who.role}`);
      await afterSignedIn();
    } catch (e) {
      AuthClient.signOut();
      qs("authGateButton").innerHTML = "";
      AuthClient.init(onGoogleSignedIn);
      AuthClient.renderButton(qs("authGateButton"));
      const box = qs("authGateError");
      box.hidden = false;
      box.innerHTML = `<strong>Sign-in didn't go through</strong>${escapeHtml(e.message)}`;
    }
  }

  async function afterSignedIn() {
    updateConnectionBanner();
    if (SheetsClient.isConfigured()) await refreshConnections();
    renderBrandGrid();
    showView("dashboard");
  }

  function handleSignOut() {
    Audit.log("Sign out", "", "");
    currentEmail = null;
    AuthClient.signOut();
    location.reload(); // simplest reliable way back to a clean, gated state
  }

  function cacheEls() {
    ["dashboard", "extraction", "compare", "export", "settings", "audit"].forEach(v => els[v] = qs(`view-${v}`));
  }

  function wireStaticEvents() {
    DatePicker.attach(qs("extStart"));
    DatePicker.attach(qs("extEnd"));
    DatePicker.attach(qs("expStart"));
    DatePicker.attach(qs("expEnd"));
    qs("btnSignOut").addEventListener("click", handleSignOut);
    qs("authGateClientIdSave").addEventListener("click", () => {
      const id = qs("authGateClientIdInput").value.trim();
      if (!id) return;
      AuthClient.saveClientId(id);
      qs("cfgSignInClientId").value = id;
      startAuthGate();
    });
    document.querySelectorAll(".nav-btn[data-view]").forEach(btn => {
      btn.addEventListener("click", () => showView(btn.dataset.view));
    });
    populateCompareMonthSelects();
    qs("btnSettingsUnlock").addEventListener("click", handleSettingsUnlock);
    qs("settingsPasswordInput").addEventListener("keydown", (e) => { if (e.key === "Enter") handleSettingsUnlock(); });
    qs("btnSettingsLockCancel").addEventListener("click", closeSettingsLock);
    qs("btnSettingsLockClose").addEventListener("click", closeSettingsLock);
    qs("btnSettingsRelock").addEventListener("click", () => { settingsUnlocked = false; Audit.log("Settings locked", "", ""); showView("dashboard"); });
    qs("btnAuditRefresh").addEventListener("click", loadAuditLog);
    qs("btnAuditDownload").addEventListener("click", downloadAuditLog);
    ["auditFilterUser", "auditFilterAction", "auditFilterText"].forEach(id => qs(id).addEventListener("input", renderAuditTable));
    qs("btnAddCompany").addEventListener("click", openAddCompanyModal);
    qs("btnModalClose").addEventListener("click", closeAddCompanyModal);
    qs("btnStationsModalClose").addEventListener("click", closeStationsModal);
    qs("btnStationsModalDone").addEventListener("click", closeStationsModal);
    qs("btnToggleStationIds").addEventListener("click", () => setStationEditorOpen(qs("stationsModalEditor").hidden));
    qs("btnResyncStations").addEventListener("click", resyncStations);
    const setAllExtStations = (on) => qs("extStations").querySelectorAll("input[type=checkbox]").forEach(i => { i.checked = on; });
    qs("btnExtSelectAll").addEventListener("click", () => setAllExtStations(true));
    qs("btnExtClearAll").addEventListener("click", () => setAllExtStations(false));
    qs("stationsResyncResult").addEventListener("click", (e) => {
      if (e.target.id === "btnApplyResync") applyResync();
      if (e.target.id === "btnCancelResync") { resyncPending = null; qs("stationsResyncResult").hidden = true; }
    });
    qs("stationsModalOverlay").addEventListener("click", (e) => { if (e.target.id === "stationsModalOverlay") closeStationsModal(); });
    qs("stationsModalTable").addEventListener("input", (e) => {
      if (e.target.classList.contains("modalStationNoteInput")) {
        // Notes don't affect grouping, so just store the text (saved on "change").
        stationsModalState.stationNotes = stationsModalState.stationNotes || {};
        stationsModalState.stationNotes[e.target.dataset.station] = e.target.value;
        return;
      }
      if (!e.target.classList.contains("modalStationFacilityInput")) return;
      stationsModalState.stationFacility[e.target.dataset.station] = e.target.value;
      renderStationsModalFacilityTable();
      const conn = connections.find(c => c.id === stationsModalConnId);
      if (conn) { renderMissingFacilityWarning(conn); renderStationsSummary(conn); }
    });
    qs("stationsModalTable").addEventListener("change", saveStationsModalSettings);
    qs("stationsModalFacilityTable").addEventListener("change", (e) => {
      const fid = e.target.dataset.facility;
      if (!fid) return;
      stationsModalState.facilityGroups[fid] = stationsModalState.facilityGroups[fid] || {};
      if (e.target.classList.contains("modalFacilityMeterInput")) stationsModalState.facilityGroups[fid].meterId = e.target.value;
      if (e.target.classList.contains("modalFacilityRegistrySelect")) stationsModalState.facilityGroups[fid].eacRegistryId = e.target.value;
      saveStationsModalSettings();
    });
    qs("btnModalCancel").addEventListener("click", closeAddCompanyModal);
    qs("btnSaveWithoutTest").addEventListener("click", () => saveConnectionFromModal(false));
    qs("btnTestConnect").addEventListener("click", () => saveConnectionFromModal(true));
    qs("btnSaveSettings").addEventListener("click", handleSaveSettings);
    qs("btnQueueExtraction").addEventListener("click", handleQueueExtraction);
    qs("extCompany").addEventListener("change", handleExtractionCompanyChange);
    qs("extResolution").addEventListener("change", suggestStartDateFromCursor);
    qs("btnRunCompare").addEventListener("click", handleRunCompare);
    qs("btnDownloadCompare").addEventListener("click", handleDownloadCompare);
    qs("btnRunExport").addEventListener("click", handleRunExport);
    qs("btnResumeAll").addEventListener("click", handleResumeAll);
    qs("btnAutoJobsRefresh").addEventListener("click", () => renderAutoJobs());
    qs("btnAutoJobsClear").addEventListener("click", clearCompletedAutoJobs);
    qs("expResolution").addEventListener("change", () => { syncExportFieldVisibility(); refreshExportMonths(); });
    qs("expCompany").addEventListener("change", handleExportCompanyChange);

    // Excel import — same modal from both tabs, pre-set to whatever that tab has selected.
    ExcelImport.init({
      getConnections: () => connections,
      audit: (action, company, details) => Audit.log(action, company, details),
      onImported: handleExcelImported,
    });
    qs("btnImportFromCompare").addEventListener("click", () =>
      ExcelImport.open({ companyId: qs("cmpCompany").value, resolution: "Hourly" }));
    qs("btnImportFromExport").addEventListener("click", () =>
      ExcelImport.open({ companyId: qs("expCompany").value, resolution: qs("expResolution").value }));
  }

  // After an import, select that company on Compare and Export and reload
  // Compare's period list so the newly imported months show up straight away.
  // A new Excel-import company was also just added to Connections, so
  // reload the list before selecting it.
  async function handleExcelImported(conn) {
    await refreshConnections();
    const id = (connections.find(c => c.id === conn.id || c.companyName === conn.companyName) || conn).id;
    if (currentView === "compare") {
      populateCompareCompanySelect();
      qs("cmpCompany").value = id;
      refreshComparePeriods();
    } else if (currentView === "export") {
      populateExportCompanySelect();
      qs("expCompany").value = id;
      handleExportCompanyChange(); // new months may have been imported
    }
  }

  function showView(view) {
    if (view === "settings" && !settingsUnlocked) { openSettingsLock(); return; }
    if (view === "audit" && currentRole !== "Admin") { alert("Only Admins can view the audit log."); return; }
    if (currentView === "settings" && view !== "settings") settingsUnlocked = false; // leaving Settings re-locks it
    currentView = view;
    Object.entries(els).forEach(([k, el]) => el.classList.toggle("active", k === view));
    document.querySelectorAll(".nav-btn[data-view]").forEach(b => b.classList.toggle("active", b.dataset.view === view));
    if (view === "extraction") { populateExtractionCompanySelect(); renderPersistedPendingJobs(); renderAutoJobs(); }
    clearInterval(autoJobsTimer);
    autoJobsTimer = view === "extraction" ? setInterval(() => renderAutoJobs({ quiet: true }), 60000) : null;
    if (view === "compare") populateCompareCompanySelect();
    if (view === "export") { populateExportCompanySelect(); syncExportFieldVisibility(); }
    if (view === "audit") loadAuditLog();
  }

  /* ---------------------------- settings / connection status ---------------------------- */

  function updateConnectionBanner() {
    const banner = qs("connectionBanner");
    const configured = SheetsClient.isConfigured();
    banner.style.display = configured ? "none" : "flex";
    banner.classList.remove("banner-error");
    banner.textContent = "Set your Proxy base URL and Google Sheet ID under Settings to load and save company connections.";
  }

  async function handleSaveSettings() {
    SheetsClient.saveConfig({ spreadsheetId: qs("cfgSpreadsheetId").value.trim() });
    ProxyClient.setProxyBaseUrl(qs("cfgProxyUrl").value.trim());
    SchedulerClient.setBaseUrl(qs("cfgSchedulerUrl").value.trim());
    const newClientId = qs("cfgSignInClientId").value.trim();
    const clientIdChanged = newClientId !== AuthClient.loadClientId();
    AuthClient.saveClientId(newClientId);
    updateConnectionBanner();
    qs("settingsSavedNote").textContent = "Saved.";
    Audit.log("Settings saved", "", `Proxy: ${qs("cfgProxyUrl").value.trim() || "(blank)"} · Sheet ID: ${qs("cfgSpreadsheetId").value.trim() || "(blank)"} · Scheduler: ${qs("cfgSchedulerUrl").value.trim() || "(blank)"}${clientIdChanged ? " · Sign-in Client ID changed" : ""}`);
    qs("settingsSavedNote").style.color = "var(--ok)";
    if (SheetsClient.isConfigured()) {
      try {
        await refreshConnections();
        qs("settingsSavedNote").textContent = "Saved — connected to Google Sheet.";
      } catch (e) {
        qs("settingsSavedNote").textContent = `Saved, but: ${e.message}`;
        qs("settingsSavedNote").style.color = "var(--err)";
      }
    }
    if (clientIdChanged) {
      qs("settingsSavedNote").textContent = "Sign-in Client ID changed — reloading…";
      setTimeout(() => location.reload(), 1200);
      return;
    }
    setTimeout(() => (qs("settingsSavedNote").textContent = ""), 6000);
  }

  async function refreshConnections() {
    try {
      connections = await SheetsClient.listConnections();
    } catch (e) {
      console.warn("Could not load connections from Google Sheets:", e.message);
      connections = connections || [];
    }
    renderDashboard();
  }

  /* ---------------------------- dashboard ---------------------------- */

  function missingFacilityStations(conn) {
    const map = (conn.templateSettings?.stationFacility) || {};
    return (conn.stations || []).filter(s => !(map[s.id] || "").trim());
  }

  function renderDashboard() {
    const root = qs("companyList");
    root.innerHTML = "";
    if (!connections.length) {
      root.innerHTML = `<div class="empty-state">No companies connected yet. Click <strong>+ Add Company</strong> to link your first inverter-brand account.</div>`;
      return;
    }
    for (const conn of connections) {
      const brand = BRANDS[conn.brand];
      const missing = missingFacilityStations(conn);
      const missingBadge = missing.length
        ? `<span class="pill warn" title="${escapeHtml(missing.map(s => s.name).join(", "))}">⚠ ${missing.length} missing facility_id</span>`
        : "";
      // Station notes (set in the Edit station IDs table) shown right under the company.
      const noteMap = conn.templateSettings?.stationNotes || {};
      const noted = (conn.stations || []).filter(s => (noteMap[s.id] || "").trim());
      const single = (conn.stations || []).length === 1;
      const MAX_NOTES = 4;
      const noteLines = noted.slice(0, MAX_NOTES).map(s =>
        `<div class="company-note" data-action="notes" data-id="${conn.id}" title="Click to edit notes">📝 ${single ? "" : `<strong>${escapeHtml(s.name)}:</strong> `}${escapeHtml(noteMap[s.id].trim())}</div>`).join("")
        + (noted.length > MAX_NOTES ? `<div class="company-note">+${noted.length - MAX_NOTES} more note(s) — click to view</div>` : "");
      const row = document.createElement("div");
      row.className = "company-row";
      row.innerHTML = `
        <div class="badge" style="background:${brand.color}">${brand.badge}</div>
        <div class="company-main" data-action="view-stations" data-id="${conn.id}">
          <div class="company-name">${escapeHtml(conn.companyName)}</div>
          <div class="company-sub">${brand.label} · ${(conn.stations || []).length} station(s)</div>
          ${noteLines}
        </div>
        <div class="company-status">${brand.manual ? "<span class=\"pill ok\">Imported data</span>" : brand.confidence === "verified" ? "<span class=\"pill ok\">Ready</span>" : "<span class=\"pill warn\">Untested endpoints</span>"}${missingBadge}</div>
        <div class="company-actions">
          <button class="btn btn-ghost" data-action="notes" data-id="${conn.id}">📝 Notes</button>
          ${brand.manual
            ? `<button class="btn btn-ghost" data-action="import" data-id="${conn.id}">Import</button>`
            : `<button class="btn btn-ghost" data-action="extract" data-id="${conn.id}">Extract</button>`}
          ${currentRole === "Admin" ? `<button class="btn btn-ghost" data-action="delete" data-id="${conn.id}">Remove</button>` : ""}
        </div>`;
      root.appendChild(row);
    }
    root.querySelectorAll("[data-action='view-stations']").forEach(el => el.addEventListener("click", () => openStationsModal(el.dataset.id)));
    // Registered after view-stations; stopPropagation keeps a note click from also opening the stations window.
    root.querySelectorAll("[data-action='notes']").forEach(el => el.addEventListener("click", (e) => { e.stopPropagation(); openNotesModal(el.dataset.id); }));
    root.querySelectorAll("[data-action='extract']").forEach(b => b.addEventListener("click", () => { showView("extraction"); qs("extCompany").value = b.dataset.id; handleExtractionCompanyChange(); }));
    root.querySelectorAll("[data-action='import']").forEach(b => b.addEventListener("click", () => ExcelImport.open({ companyId: b.dataset.id })));
    root.querySelectorAll("[data-action='delete']").forEach(b => b.addEventListener("click", (e) => { e.stopPropagation(); handleDeleteConnection(b.dataset.id); }));
  }

  /* ---------------------- station notes window (Dashboard) ----------------------
     Edits conn.templateSettings.stationNotes directly — the same data the
     Edit station IDs table uses. The two windows are never open together. */
  let notesModalConnId = null;
  let notesModalDirty = false;
  let notesModalWired = false;

  function openNotesModal(connId) {
    const conn = connections.find(c => c.id === connId);
    if (!conn) return;
    notesModalConnId = connId;
    notesModalDirty = false;
    qs("notesModalTitle").textContent = `Station notes — ${conn.companyName}`;
    qs("notesModalSavedNote").textContent = "";
    const notes = conn.templateSettings?.stationNotes || {};
    const stations = conn.stations || [];
    qs("notesModalTable").innerHTML = stations.length
      ? `<thead><tr><th>Station</th><th>Note</th></tr></thead><tbody>` + stations.map(s => `
          <tr>
            <td style="white-space:nowrap;">${escapeHtml(s.name)}<div class="station-list-code">${escapeHtml(s.id)}</div></td>
            <td><input type="text" class="notesModalInput" data-station="${escapeHtml(s.id)}" value="${escapeHtml(notes[s.id] || "")}" placeholder="Add a note…" maxlength="500"></td>
          </tr>`).join("") + `</tbody>`
      : `<tbody><tr><td class="field-help">No stations cached yet — re-run "Test & Connect" on this company to fetch the station list.</td></tr></tbody>`;
    if (!notesModalWired) {
      notesModalWired = true;
      qs("notesModalTable").addEventListener("input", (e) => {
        if (!e.target.classList.contains("notesModalInput")) return;
        const c = connections.find(x => x.id === notesModalConnId);
        if (!c) return;
        c.templateSettings = c.templateSettings || TemplateExport.defaultSettings("1");
        c.templateSettings.stationNotes = c.templateSettings.stationNotes || {};
        c.templateSettings.stationNotes[e.target.dataset.station] = e.target.value;
      });
      qs("notesModalTable").addEventListener("change", async () => {
        const c = connections.find(x => x.id === notesModalConnId);
        if (!c) return;
        const note = qs("notesModalSavedNote");
        note.style.color = "var(--ok)"; note.textContent = "Saving…";
        try {
          await SheetsClient.saveConnection(c);
          note.textContent = "Saved.";
          notesModalDirty = true;
        } catch (err) {
          note.style.color = "var(--err)";
          note.textContent = `Could not save: ${err.message}`;
        }
      });
      qs("btnNotesModalDone").addEventListener("click", closeNotesModal);
      qs("btnNotesModalClose").addEventListener("click", closeNotesModal);
      qs("notesModalOverlay").addEventListener("click", (e) => { if (e.target.id === "notesModalOverlay") closeNotesModal(); });
    }
    qs("notesModalOverlay").classList.add("active");
  }

  function closeNotesModal() {
    qs("notesModalOverlay").classList.remove("active");
    if (notesModalDirty) {
      const c = connections.find(x => x.id === notesModalConnId);
      const n = Object.values(c?.templateSettings?.stationNotes || {}).filter(v => (v || "").trim()).length;
      Audit.log("Edit station notes", c?.companyName || "", `${n} station note(s)`);
      notesModalDirty = false;
    }
    notesModalConnId = null;
    if (currentView === "dashboard") renderDashboard();
  }

  // stationsModalState holds a working copy of the CURRENTLY OPEN company's
  // templateSettings while the modal is open (this is the only place these
  // settings are edited now — the Extraction tab's own copy was removed
  // since the Export tab supersedes it).
  let stationsModalState = null;
  let stationsModalConnId = null;

  function openStationsModal(connId) {
    const conn = connections.find(c => c.id === connId);
    if (!conn) return;
    stationsModalConnId = connId;
    stationsModalDirty = false;
    const brand = BRANDS[conn.brand];
    qs("stationsModalTitle").innerHTML = `<span class="badge" style="background:${brand.color};display:inline-flex;width:26px;height:26px;font-size:.62rem;vertical-align:middle;margin-right:8px;">${brand.badge}</span>${escapeHtml(conn.companyName)}`;

    stationsModalState = conn.templateSettings ? JSON.parse(JSON.stringify(conn.templateSettings)) : TemplateExport.defaultSettings("1");
    stationsModalState.stationFacility = stationsModalState.stationFacility || {};
    stationsModalState.facilityGroups = stationsModalState.facilityGroups || {};
    stationsModalState.stationNotes = stationsModalState.stationNotes || {}; // free-text note per station id

    renderStationsModalTable(conn);
    renderStationsModalFacilityTable();
    renderMissingFacilityWarning(conn);
    renderStationsSummary(conn);
    setStationEditorOpen(false); // station / facility tables stay hidden until the user asks to edit
    qs("stationsModalSavedNote").textContent = "";
    resyncPending = null; qs("stationsResyncResult").hidden = true; qs("stationsResyncResult").innerHTML = "";
    qs("btnResyncStations").hidden = !!brand.manual || typeof brand.listStations !== "function";
    qs("stationsModalOverlay").classList.add("active");
    loadDataStoredSummary(conn);
  }

  function setStationEditorOpen(open) {
    qs("stationsModalEditor").hidden = !open;
    const btn = qs("btnToggleStationIds");
    btn.textContent = open ? "▴ Hide station IDs" : "✎ Edit station IDs";
    btn.setAttribute("aria-expanded", open ? "true" : "false");
  }

  function renderStationsSummary(conn) {
    const stations = conn.stations || [];
    const fmap = stationsModalState?.stationFacility || {};
    const distinct = new Set(stations.map(s => (fmap[s.id] || "").trim()).filter(Boolean));
    qs("stationsModalSummary").textContent = stations.length
      ? `${stations.length} station(s) · ${distinct.size} facility_id(s) assigned`
      : "No stations cached yet";
    qs("btnToggleStationIds").disabled = !stations.length;
  }

  async function loadDataStoredSummary(conn) {
    const table = qs("stationsModalDataStoredTable");
    table.innerHTML = `<tbody><tr><td class="field-help">Loading…</td></tr></tbody>`;
    qs("stationsModalMonthlyCheck").innerHTML = "";
    try {
      const summary = await getReadingsSummary(conn);
      renderDataStoredSummary(table, summary);
      verifyUnfinishedMonthly(conn, summary);
    } catch (e) {
      table.innerHTML = `<tbody><tr><td class="field-help">Could not load: ${escapeHtml(e.message)}</td></tr></tbody>`;
    }
  }

  function renderDataStoredSummary(table, summary) {
    const order = ["Hourly", "Daily", "Monthly"];
    const keys = Object.keys(summary || {}).sort((a, b) => ((order.indexOf(a) + 1) || 99) - ((order.indexOf(b) + 1) || 99));
    if (!keys.length) {
      table.innerHTML = `<tbody><tr><td class="field-help">Nothing extracted yet for this company.</td></tr></tbody>`;
      return;
    }
    const cell = (k) => {
      const s = summary[k];
      if (k !== "Monthly") return [escapeHtml(s.earliest), escapeHtml(s.latest)];
      // Monthly rows are one per month (dated the 1st), so show "Sep 2026"
      // rather than a day. Latest = the latest month that's actually over;
      // rows for the current (or a later) month are checked separately by
      // verifyUnfinishedMonthly() and noted underneath.
      const months = monthsOfSummary(s);
      if (!months.length) return ["?", "?"];
      const now = new Date();
      const thisMonth = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}`;
      const finished = months.filter(m => m < thisMonth);
      const notOver = months.filter(m => m >= thisMonth);
      const latest = finished.length ? monthYearLabel(finished[finished.length - 1]) : "—";
      const note = notOver.length
        ? `<div class="field-help" style="margin-top:2px;">${escapeHtml(notOver.map(monthYearLabel).join(", "))} also stored, though that month isn't over — checked below</div>`
        : "";
      return [escapeHtml(monthYearLabel(months[0])), escapeHtml(latest) + note];
    };
    table.innerHTML = `<thead><tr><th>Resolution</th><th>Rows</th><th>Earliest</th><th>Latest</th></tr></thead><tbody>` +
      keys.map(k => { const [first, last] = cell(k);
        return `<tr><td>${escapeHtml(k)}</td><td>${summary[k].rows}</td><td>${first}</td><td>${last}</td></tr>`; }).join("") +
      `</tbody>`;
  }

  // Months a resolution has data for: the proxy's per-month list, or — if it
  // doesn't send one — every month between earliest and latest.
  function monthsOfSummary(s) {
    let months = (s?.months || []).map(m => String(m).slice(0, 7)).sort();
    if (!months.length && /^\d{4}-\d{2}/.test(s?.earliest || "") && /^\d{4}-\d{2}/.test(s?.latest || "")) {
      for (let [y, m] = String(s.earliest).slice(0, 7).split("-").map(Number); ; ) {
        const v = `${y}-${String(m).padStart(2, "0")}`;
        months.push(v);
        if (v >= String(s.latest).slice(0, 7) || months.length > 600) break;
        if (++m > 12) { m = 1; y++; }
      }
    }
    return months;
  }

  // A Monthly row for a month that isn't over can't be a full month's total,
  // so read those rows and test each one against the rest of the data:
  //   - a month that hasn't started, or a row fetched before its month began → wrong date
  //   - the same value as the previous month → that month stored again under the wrong date
  //   - the previous month's hourly total matching it instead of the previous month's own
  //     Monthly figure → dates shifted by a month
  //   - far more kWh than the days elapsed could produce (from last month's daily average)
  //   - 0 kWh → a placeholder, not real generation yet
  //   - otherwise a genuine month-to-date figure (cross-checked with hourly data if there is any)
  async function verifyUnfinishedMonthly(conn, summary) {
    const box = qs("stationsModalMonthlyCheck");
    const now = new Date();
    const thisMonth = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}`;
    const suspect = monthsOfSummary(summary?.Monthly).filter(m => m >= thisMonth);
    // Hourly rows for the current (or a later) month are reported too, even when no Monthly row exists yet.
    const hourlyNow = monthsOfSummary(summary?.Hourly).filter(m => m >= thisMonth);
    const focus = [...new Set([...suspect, ...hourlyNow])].sort();
    if (!focus.length) { box.innerHTML = ""; return; }
    const [ty, tm] = thisMonth.split("-").map(Number);
    const prevMonth = tm === 1 ? `${ty - 1}-12` : `${ty}-${String(tm - 1).padStart(2, "0")}`;
    const last = focus[focus.length - 1];
    const label = monthYearLabel;
    box.innerHTML = `<div class="field-help" style="margin-top:10px;">Checking the ${escapeHtml(focus.map(label).join(", "))} data…</div>`;

    let rows;
    try {
      rows = dedupeReadings(await SheetsClient.listReadings(conn.companyName, { fromDate: `${prevMonth}-01`, toDate: monthEnd(`${last}-01`) }));
    } catch (e) {
      box.innerHTML = `<div class="field-help" style="margin-top:10px;color:var(--warn);">Couldn't check the ${escapeHtml(focus.map(label).join(", "))} data: ${escapeHtml(e.message)}</div>`;
      return;
    }
    const monthOf = (r) => (extractDateOnly(r.timestamp) || "").slice(0, 7);
    const dayOf = (r) => Number((extractDateOnly(r.timestamp) || "").slice(8, 10));
    const res = (r) => String(r.resolution).trim();
    const monthly = (st, m) => rows.find(r => res(r) === "Monthly" && r.stationId === st && monthOf(r) === m);
    const hourly = (st, m, uptoDay = 31) => {
      const list = rows.filter(r => res(r) === "Hourly" && r.stationId === st && monthOf(r) === m && dayOf(r) <= uptoDay);
      return { kwh: list.reduce((t, r) => t + (Number(r.kwh) || 0), 0), days: new Set(list.map(dayOf)).size };
    };
    const daysIn = (m) => { const [y, mo] = m.split("-").map(Number); return new Date(Date.UTC(y, mo, 0)).getUTCDate(); };
    const close = (a, b, pct) => Math.abs(a - b) <= Math.max(0.01, Math.abs(b) * pct);
    const fmt = (n) => (Math.round(n * 100) / 100).toLocaleString("en-GB");

    const checks = [];
    for (const r of rows.filter(r => res(r) === "Monthly" && suspect.includes(monthOf(r)))) {
      const m = monthOf(r), kwh = Number(r.kwh) || 0;
      const fetched = r.runAt && !isNaN(new Date(r.runAt)) ? localISODate(new Date(r.runAt)) : "";
      const name = r.stationName || r.stationId;
      let verdict, kind;
      const prev = monthly(r.stationId, prevMonth);
      const prevKwh = prev ? Number(prev.kwh) || 0 : null;
      const prevHourly = hourly(r.stationId, prevMonth);
      if (m > thisMonth) {
        kind = "bad"; verdict = `${label(m)} hasn't started yet, so this row can't be real data — its date is wrong.`;
      } else if (fetched && fetched < `${m}-01`) {
        kind = "bad"; verdict = `Fetched on ${fetched}, before ${label(m)} began, so it can't be ${label(m)} data — its date is wrong.`;
      } else if (prevKwh != null && kwh > 0 && close(kwh, prevKwh, 0.005)) {
        kind = "bad"; verdict = `Same value as ${label(prevMonth)} (${fmt(prevKwh)} kWh) — looks like ${label(prevMonth)}'s total stored again under ${label(m)}.`;
      } else if (prevHourly.days >= daysIn(prevMonth) && kwh > 0 && close(kwh, prevHourly.kwh, 0.01)
                 && (prevKwh == null || !close(prevKwh, prevHourly.kwh, 0.01))) {
        kind = "bad"; verdict = `Matches ${label(prevMonth)}'s hourly total (${fmt(prevHourly.kwh)} kWh) rather than anything in ${label(m)} — Monthly dates look shifted by one month.`;
      } else {
        const fetchedDay = fetched && fetched.slice(0, 7) === m ? Number(fetched.slice(8, 10)) : null;
        const daysCovered = fetchedDay || now.getDate();
        const expected = prevKwh ? (prevKwh / daysIn(prevMonth)) * daysCovered : null;
        const h = hourly(r.stationId, m, daysCovered);
        if (kwh === 0) {
          kind = "info"; verdict = `0 kWh${fetched ? ` (fetched ${fetched})` : ""} — a placeholder for a month that has only just started, not real generation yet.`;
        } else if (expected != null && kwh > expected * 2 + 1 && kwh > prevKwh * 0.5) {
          kind = "bad"; verdict = `Too high for ${daysCovered} day(s): ${fmt(kwh)} kWh, against about ${fmt(expected)} kWh expected from ${label(prevMonth)}'s daily average. Probably a full month's total under the wrong date.`;
        } else if (h.days && !close(kwh, h.kwh, 0.05)) {
          kind = "warn"; verdict = `Month-to-date figure (1–${daysCovered} ${label(m)}), but it doesn't match the hourly data for those days (${fmt(h.kwh)} kWh over ${h.days} day(s)).`;
        } else {
          kind = "ok"; verdict = `Real month-to-date figure: 1–${daysCovered} ${label(m)}${fetched ? `, fetched ${fetched}` : ""}${h.days ? `, and it matches the hourly data` : ""}. Not a full month — extract ${label(m)} again after it ends to replace it.`;
        }
      }
      checks.push({ m, sid: r.stationId, name, kwh, fetched, verdict, kind });
    }
    const color = { bad: "var(--err)", warn: "var(--warn)", info: "var(--muted)", ok: "var(--ok)" };
    const icon = { bad: "✕", warn: "⚠", info: "○", ok: "✓" };
    const bad = checks.filter(c => c.kind === "bad").length;
    const heading = (t) => `<div style="margin:14px 0 6px;font-weight:600;">${t}</div>`;

    /* ---- Monthly section ---- */
    const monthlyHtml = !checks.length
      ? `<div class="field-help">No Monthly row for a month that isn't over.</div>`
      : `
      <div class="callout${bad ? " warn" : ""}" style="margin:0 0 8px;">
        <strong>Check of unfinished month(s): ${escapeHtml([...new Set(checks.map(c => c.m))].map(label).join(", "))}</strong>
        ${bad ? `${bad} of ${checks.length} Monthly row(s) don't hold up — see below. Compare will show them against the hourly data until they're re-extracted.`
              : `The ${checks.length} Monthly row(s) for a month that isn't over were checked against the rest of the data.`}
      </div>
      <div class="table-scroll" style="max-height:200px;"><table>
        <thead><tr><th>Month</th><th>Station</th><th>kWh</th><th>Fetched</th><th>Result</th></tr></thead><tbody>
        ${checks.map(c => `<tr><td style="white-space:nowrap;">${escapeHtml(label(c.m))}</td><td>${escapeHtml(c.name)}</td><td>${fmt(c.kwh)}</td>
          <td style="white-space:nowrap;">${escapeHtml(c.fetched || "unknown")}</td>
          <td style="color:${color[c.kind]};">${icon[c.kind]} ${escapeHtml(c.verdict)}</td></tr>`).join("")}
        </tbody></table></div>`;

    /* ---- Hourly section: per station, what date range the hourly data actually covers ---- */
    const dayLabel = (d) => `${Number(d.slice(8, 10))} ${monthYearLabel(d)}`;
    const timeOf = (ts) => (String(ts).match(/[T ](\d{2}:\d{2})/) || [])[1] || "";
    const hourlyBy = new Map();
    const touch = (m, sid, name) => {
      const k = `${m}|${sid}`;
      if (!hourlyBy.has(k)) hourlyBy.set(k, { m, name, dates: new Set(), first: null, last: null, kwh: 0, n: 0 });
      return hourlyBy.get(k);
    };
    for (const r of rows) {
      if (res(r) !== "Hourly" || !focus.includes(monthOf(r))) continue;
      const e = touch(monthOf(r), r.stationId, r.stationName || r.stationId);
      const d = extractDateOnly(r.timestamp);
      if (!d) continue;
      e.dates.add(d); e.n++; e.kwh += Number(r.kwh) || 0;
      const ts = String(r.timestamp);
      if (!e.first || ts < e.first) e.first = ts;
      if (!e.last || ts > e.last) e.last = ts;
    }
    for (const c of checks) touch(c.m, c.sid, c.name); // stations with a Monthly row but no hourly rows still get listed
    const missingDays = (e) => {
      const ds = [...e.dates].sort();
      if (!ds.length) return [];
      const out = [];
      for (let d = Number(ds[0].slice(8, 10)); d <= Number(ds[ds.length - 1].slice(8, 10)); d++) {
        if (!e.dates.has(`${e.m}-${String(d).padStart(2, "0")}`)) out.push(d);
      }
      return out;
    };
    const hRows = [...hourlyBy.values()].sort((a, b) => a.m.localeCompare(b.m) || String(a.name).localeCompare(String(b.name)));
    const hs = summary?.Hourly;
    const overall = hs
      ? `Hourly data stored for this company overall: ${escapeHtml(hs.earliest || "?")} → ${escapeHtml(hs.latest || "?")} (${hs.rows} row(s)).`
      : `No Hourly data stored for this company.`;
    const hourlyHtml = `
      <div class="field-help" style="margin-bottom:6px;">${overall} Below: what each station has for the unfinished month(s).</div>
      ${hRows.length ? `<div class="table-scroll" style="max-height:200px;"><table>
        <thead><tr><th>Month</th><th>Station</th><th>From</th><th>To</th><th>Days</th><th>Missing days</th><th>kWh</th></tr></thead><tbody>
        ${hRows.map(e => {
          if (!e.dates.size) return `<tr><td style="white-space:nowrap;">${escapeHtml(label(e.m))}</td><td>${escapeHtml(e.name)}</td><td colspan="5" style="color:var(--muted);">No hourly data for this month</td></tr>`;
          const miss = missingDays(e);
          const f = [...e.dates].sort()[0], l = [...e.dates].sort().pop();
          const missTxt = !miss.length ? "none" : miss.length <= 6 ? miss.join(", ") : `${miss.slice(0, 6).join(", ")} … (+${miss.length - 6})`;
          return `<tr><td style="white-space:nowrap;">${escapeHtml(label(e.m))}</td><td>${escapeHtml(e.name)}</td>
            <td style="white-space:nowrap;">${escapeHtml(dayLabel(f))}</td>
            <td style="white-space:nowrap;">${escapeHtml(dayLabel(l))}${timeOf(e.last) ? ` <span class="field-help" style="display:inline;">(last ${escapeHtml(timeOf(e.last))})</span>` : ""}</td>
            <td>${e.dates.size}</td>
            <td style="color:${miss.length ? "var(--warn)" : "var(--ok)"};">${escapeHtml(missTxt)}</td>
            <td>${fmt(e.kwh)}</td></tr>`;
        }).join("")}
        </tbody></table></div>` : `<div class="field-help">No hourly rows for the unfinished month(s).</div>`}`;

    box.innerHTML = heading("Monthly data") + monthlyHtml + heading("Hourly data") + hourlyHtml;
  }

  // "2026-09" or "2026-09-01" -> "Sep 2026" (built from the text itself, no timezone shifts).
  function monthYearLabel(ym) {
    const m = String(ym || "").match(/^(\d{4})-(\d{2})/);
    if (!m) return String(ym || "");
    return `${["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"][+m[2] - 1]} ${m[1]}`;
  }

  function renderDataStoredTable(table, readings) {
    if (!readings.length) {
      table.innerHTML = `<tbody><tr><td class="field-help">Nothing extracted yet for this company.</td></tr></tbody>`;
      return;
    }
    // Grouped by resolution. Dates are extracted as plain text from the
    // timestamp string — deliberately NOT run through `new Date(...)`, since
    // that would interpret an already-local time string as the *viewer's own
    // browser* timezone, then shift it when reformatting, silently rolling
    // the date back or forward depending on the viewer's own UTC offset.
    const byResolution = {};
    for (const r of readings) {
      const bucket = byResolution[r.resolution] || (byResolution[r.resolution] = { count: 0, min: null, max: null });
      bucket.count++;
      const dateStr = extractDateOnly(r.timestamp);
      if (!dateStr) continue;
      if (!bucket.min || dateStr < bucket.min) bucket.min = dateStr;
      if (!bucket.max || dateStr > bucket.max) bucket.max = dateStr;
    }
    const order = ["Hourly", "Daily", "Monthly"];
    const resolutions = Object.keys(byResolution).sort((a, b) => order.indexOf(a) - order.indexOf(b));
    table.innerHTML = `<thead><tr><th>Resolution</th><th>Rows</th><th>Earliest</th><th>Latest</th></tr></thead><tbody>` +
      resolutions.map(res => {
        const b = byResolution[res];
        return `<tr><td>${escapeHtml(res)}</td><td>${b.count}</td><td>${b.min || "?"}</td><td>${b.max || "?"}</td></tr>`;
      }).join("") + `</tbody>`;
  }

  // Current format: a plain "YYYY-MM-DD HH:MM:SS" local-time string (already
  // correctly localized when it was written) — just take the date prefix,
  // no Date object involved at all. Falls back to reading an older raw-epoch
  // row's UTC calendar date (getUTC*, never local getters) for rows written
  // before the readable-timestamp fix.
  function extractDateOnly(timestamp) {
    const s = String(timestamp).trim();
    const m = s.match(/^(\d{4}-\d{2}-\d{2})/);
    if (m) return m[1];
    const n = Number(s);
    if (!isNaN(n) && n > 1e10) {
      const d = new Date(n);
      return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, "0")}-${String(d.getUTCDate()).padStart(2, "0")}`;
    }
    return null;
  }

  function renderMissingFacilityWarning(conn) {
    const box = qs("stationsModalMissingWarning");
    const missing = (conn.stations || []).filter(s => !(stationsModalState.stationFacility[s.id] || "").trim());
    if (!missing.length) { box.hidden = true; box.textContent = ""; return; }
    box.hidden = false;
    box.innerHTML = `<strong>${missing.length} station(s) have no facility_id set</strong>`
      + `Each will export as its own separate facility until assigned: ${missing.map(s => escapeHtml(s.name)).join(", ")}.`;
  }

  function renderStationsModalTable(conn) {
    const wrap = qs("stationsModalTable");
    const stations = conn.stations || [];
    if (!stations.length) {
      wrap.innerHTML = `<tbody><tr><td class="field-help">No stations cached yet — re-run "Test & Connect" on this company to fetch the station list.</td></tr></tbody>`;
      return;
    }
    wrap.innerHTML = `<thead><tr><th>Station</th><th>facility_id</th><th>Note</th></tr></thead><tbody>` +
      stations.map(s => `
        <tr>
          <td>${escapeHtml(s.name)}${s.notInApi ? ' <span class="pill warn" title="Not returned by the brand\'s API at the last resync. Kept so its stored data and IDs stay valid.">not in API</span>' : ""}<div class="station-list-code">${escapeHtml(s.id)}</div></td>
          <td><input type="text" class="modalStationFacilityInput" data-station="${escapeHtml(s.id)}"
                     value="${escapeHtml(stationsModalState.stationFacility[s.id] || "")}"
                     placeholder="${escapeHtml(s.id)}"></td>
          <td><input type="text" class="modalStationNoteInput" data-station="${escapeHtml(s.id)}"
                     value="${escapeHtml((stationsModalState.stationNotes || {})[s.id] || "")}"
                     placeholder="Add a note…" maxlength="500" style="min-width:160px;"></td>
        </tr>`).join("") + `</tbody>`;
  }

  function renderStationsModalFacilityTable() {
    const wrap = qs("stationsModalFacilityTable");
    const distinct = [...new Set(Object.values(stationsModalState.stationFacility).filter(v => v && v.trim()))];
    if (!distinct.length) {
      wrap.innerHTML = `<tbody><tr><td class="field-help">No facility_id assigned yet — enter one above to see its group settings here.</td></tr></tbody>`;
      return;
    }
    // meter_id is user-editable (falls back to facility_id when blank); eac_registry_id always equals facility_id.
    distinct.forEach(fid => {
      stationsModalState.facilityGroups[fid] = stationsModalState.facilityGroups[fid] || {};
    });
    wrap.innerHTML = `<thead><tr><th>facility_id</th><th>meter_id</th><th>eac_registry_id</th></tr></thead><tbody>` +
      distinct.map(fid => {
        const g = stationsModalState.facilityGroups[fid] || {};
        return `<tr>
          <td>${escapeHtml(fid)}</td>
          <td><input class="modalFacilityMeterInput" data-facility="${escapeHtml(fid)}"
                     value="${escapeHtml(g.meterId || "")}" placeholder="${escapeHtml(fid)}"></td>
          <td title="Always the same as facility_id">${escapeHtml(fid)}</td>
        </tr>`;
      }).join("") + `</tbody>`;
  }

  async function saveStationsModalSettings() {
    const conn = connections.find(c => c.id === stationsModalConnId);
    if (!conn || !stationsModalState) return;
    conn.templateSettings = stationsModalState;
    qs("stationsModalSavedNote").textContent = "Saving…";
    try {
      await SheetsClient.saveConnection(conn);
      qs("stationsModalSavedNote").textContent = "Saved.";
      stationsModalDirty = true;
      // AGG IDs may have changed — refresh any grouping picker showing this company.
      refreshGroupingPickers(conn.id);
    } catch (e) {
      qs("stationsModalSavedNote").textContent = `Could not save: ${e.message}`;
      qs("stationsModalSavedNote").style.color = "var(--err)";
    }
  }

  /* ---------------------- resync stations (non-destructive) ----------------------
     Re-fetches the station list from the brand and diffs it against conn.stations,
     matching on the brand's own station id (s.id). Existing stations are never
     renamed, re-keyed or removed, so facility_id / meter_id / eac_registry_id
     mappings and stored Readings rows keep pointing at the same ids.
       - New in API     -> appended (blank facility_id until you set one)
       - Gone from API  -> kept, flagged notInApi (cleared again if it reappears)
       - Name changed   -> reported only, saved name is left alone                   */
  let resyncPending = null;

  async function resyncStations() {
    const conn = connections.find(c => c.id === stationsModalConnId);
    if (!conn) return;
    const brand = BRANDS[conn.brand];
    const btn = qs("btnResyncStations"), box = qs("stationsResyncResult");
    btn.disabled = true; btn.textContent = "Checking…";
    resyncPending = null;
    try {
      const auth = await brand.buildAuth(conn.credentials, ProxyClient.call);
      const fresh = await brand.listStations({ call: ProxyClient.call, auth });
      const saved = conn.stations || [];
      const savedById = new Map(saved.map(s => [String(s.id), s]));
      const freshById = new Map(fresh.map(s => [String(s.id), s]));
      const added = fresh.filter(s => !savedById.has(String(s.id)));
      const gone = saved.filter(s => !freshById.has(String(s.id)) && !s.notInApi);
      const back = saved.filter(s => freshById.has(String(s.id)) && s.notInApi);
      const renamed = saved.filter(s => freshById.has(String(s.id)) && freshById.get(String(s.id)).name !== s.name)
        .map(s => ({ id: s.id, from: s.name, to: freshById.get(String(s.id)).name }));
      // An empty reply from the API is more likely a glitch than "every station was removed".
      const suspicious = !fresh.length && saved.length > 0;
      resyncPending = { connId: conn.id, added, gone: suspicious ? [] : gone, back, renamed, total: fresh.length };

      const list = (arr, fmt) => `<ul style="margin:4px 0 8px 18px;">${arr.map(x => `<li>${fmt(x)}</li>`).join("")}</ul>`;
      const nm = s => `${escapeHtml(s.name)} <span class="station-list-code" style="display:inline;">${escapeHtml(s.id)}</span>`;
      let html = `<div class="callout ${added.length || gone.length ? "warn" : ""}"><strong>API returned ${fresh.length} station(s); ${saved.length} saved.</strong>`;
      if (suspicious) html += `<div>The API returned no stations at all — not flagging anything as missing. Check the credentials and try again.</div>`;
      if (added.length) html += `<div style="margin-top:6px;">New in API (${added.length}) — will be added:</div>${list(added, nm)}`;
      if (gone.length && !suspicious) html += `<div style="margin-top:6px;">Saved but not in API (${gone.length}) — will be kept and flagged, not deleted:</div>${list(gone, nm)}`;
      if (back.length) html += `<div style="margin-top:6px;">Back in API (${back.length}) — flag will be cleared:</div>${list(back, nm)}`;
      if (renamed.length) html += `<div style="margin-top:6px;">Name differs in API (${renamed.length}) — saved name left unchanged:</div>${list(renamed, r => `${escapeHtml(r.from)} → ${escapeHtml(r.to)} <span class="station-list-code" style="display:inline;">${escapeHtml(r.id)}</span>`)}`;
      const changes = added.length + (suspicious ? 0 : gone.length) + back.length;
      if (!changes) html += `<div style="margin-top:6px;">No extra or missing stations. Nothing to change.</div>`;
      html += `</div>`;
      if (changes) html += `<div style="display:flex;gap:8px;margin-top:8px;"><button class="btn btn-primary" id="btnApplyResync">Apply changes</button><button class="btn" id="btnCancelResync">Cancel</button></div>`;
      box.innerHTML = html; box.hidden = false;
    } catch (e) {
      box.innerHTML = `<div class="callout warn">Resync failed: ${escapeHtml(e.message)}</div>`; box.hidden = false;
    } finally {
      btn.disabled = false; btn.textContent = "⟳ Resync stations";
    }
  }

  async function applyResync() {
    const r = resyncPending;
    const conn = r && connections.find(c => c.id === r.connId);
    if (!conn) return;
    const btn = qs("btnApplyResync"); btn.disabled = true; btn.textContent = "Saving…";
    const before = JSON.parse(JSON.stringify(conn.stations || []));
    const goneIds = new Set(r.gone.map(s => String(s.id)));
    const backIds = new Set(r.back.map(s => String(s.id)));
    conn.stations = before.map(s => {
      if (goneIds.has(String(s.id))) return { ...s, notInApi: true };
      if (backIds.has(String(s.id))) { const { notInApi, ...rest } = s; return rest; }
      return s;
    }).concat(r.added);
    try {
      await SheetsClient.saveConnection(conn);
    } catch (e) {
      conn.stations = before; // roll back the in-memory copy
      alert(`Could not save: ${e.message}`);
      btn.disabled = false; btn.textContent = "Apply changes";
      return;
    }
    Audit.log("Resync stations", conn.companyName,
      `Added ${r.added.length}${r.added.length ? " (" + r.added.map(s => s.id).join(", ") + ")" : ""} · flagged not-in-API ${r.gone.length}${r.gone.length ? " (" + r.gone.map(s => s.id).join(", ") + ")" : ""} · restored ${r.back.length}`);
    resyncPending = null;
    qs("stationsResyncResult").innerHTML = `<div class="callout">Resync saved. Existing station IDs were not changed.</div>`;
    stationsModalDirty = false;
    renderStationsModalTable(conn); renderStationsModalFacilityTable();
    renderMissingFacilityWarning(conn); renderStationsSummary(conn);
    if (currentView === "dashboard") renderDashboard();
  }

  function closeStationsModal() {
    qs("stationsModalOverlay").classList.remove("active");
    if (stationsModalDirty) {
      const conn = connections.find(c => c.id === stationsModalConnId);
      const map = conn?.templateSettings?.stationFacility || {};
      const noteCount = Object.values(conn?.templateSettings?.stationNotes || {}).filter(v => (v || "").trim()).length;
      Audit.log("Edit company facility settings", conn?.companyName || "", Object.entries(map).map(([st, f]) => `${st}→${f || "(none)"}`).join(", ")
        + (noteCount ? ` · ${noteCount} station note(s)` : ""));
      stationsModalDirty = false;
    }
    if (currentView === "dashboard") renderDashboard(); // refresh the missing-facility_id badge without a full reload
  }

  async function handleDeleteConnection(id) {
    if (!confirm("Remove this company connection? This does not delete anything on the vendor side.")) return;
    const removed = connections.find(c => c.id === id);
    try {
      await SheetsClient.deleteConnection(id);
      Audit.log("Remove company", removed?.companyName || id, removed ? `Brand: ${BRANDS[removed.brand]?.label || removed.brand}` : "");
      await refreshConnections();
    } catch (e) {
      alert(`Could not remove: ${e.message}`);
    }
  }

  /* ---------------------------- add company modal ---------------------------- */

  function renderBrandGrid() {
    const grid = qs("brandGrid");
    grid.innerHTML = "";
    Object.values(BRANDS).filter(b => !b.manual).forEach(b => { // Excel-import companies are made from the import, not here
      const card = document.createElement("button");
      card.type = "button";
      card.className = "brand-card";
      card.dataset.brand = b.key;
      card.innerHTML = `<div class="brand-badge" style="background:${b.color}">${b.badge}</div><div>${b.label}</div>`;
      card.addEventListener("click", () => selectBrand(b.key));
      grid.appendChild(card);
    });
  }

  function openAddCompanyModal() {
    qs("modalOverlay").classList.add("active");
    qs("companyNameInput").value = "";
    pendingBrand = null;
    qs("credFields").innerHTML = "";
    qs("brandNotice").innerHTML = "";
    document.querySelectorAll(".brand-card").forEach(c => c.classList.remove("selected"));
  }
  function closeAddCompanyModal() { qs("modalOverlay").classList.remove("active"); }

  function selectBrand(key) {
    pendingBrand = key;
    document.querySelectorAll(".brand-card").forEach(c => c.classList.toggle("selected", c.dataset.brand === key));
    const brand = BRANDS[key];
    const wrap = qs("credFields");
    wrap.innerHTML = "";
    brand.fields.forEach(f => wrap.appendChild(renderField(f)));
    const notice = qs("brandNotice");
    if (brand.confidence === "bestEffort") {
      notice.innerHTML = `<div class="callout warn"><strong>Untested / best-effort</strong>${escapeHtml(brand.docsNote || "")}</div>`;
    } else {
      notice.innerHTML = `<div class="callout"><strong>Verified against your Postman collection</strong>${escapeHtml(brand.quotaNote || "")}</div>`;
    }
    wireRegionBaseUrlTie(brand);
  }

  // For brands whose "region" field maps to a known base URL (currently
  // FusionSolar), auto-fill the Base URL field from whichever region is
  // selected, so the correct endpoint doesn't have to be typed in by hand.
  // The field stays editable — typing a different value overrides the tie
  // until a region is picked again, matching the "override" label/help text.
  function wireRegionBaseUrlTie(brand) {
    const regionField = brand.fields.find(f => f.key === "region" && f.type === "select");
    const baseUrlField = brand.fields.find(f => f.key === "baseUrl");
    if (!regionField || !baseUrlField) return;
    const regionEl = qs("cred_region");
    const baseUrlEl = qs("cred_baseUrl");
    if (!regionEl || !baseUrlEl) return;

    const applyRegion = () => {
      const opt = regionField.options.find(o => o.value === regionEl.value);
      if (opt?.base) {
        baseUrlEl.value = opt.base;
        baseUrlEl.placeholder = opt.base;
      }
    };
    applyRegion(); // fill it for whatever region is selected by default
    regionEl.addEventListener("change", applyRegion);
  }

  function renderField(f) {
    const wrap = document.createElement("div");
    wrap.className = "field";
    const label = document.createElement("label");
    label.textContent = f.label;
    wrap.appendChild(label);
    let input;
    if (f.type === "select") {
      input = document.createElement("select");
      f.options.forEach(o => {
        const opt = document.createElement("option");
        opt.value = o.value; opt.textContent = o.label;
        input.appendChild(opt);
      });
    } else {
      input = document.createElement("input");
      input.type = f.type === "password" ? "password" : "text";
      if (f.placeholder) input.placeholder = f.placeholder;
    }
    input.id = `cred_${f.key}`;
    input.dataset.key = f.key;
    wrap.appendChild(input);
    if (f.help) {
      const help = document.createElement("div");
      help.className = "field-help";
      help.textContent = f.help;
      wrap.appendChild(help);
    }
    return wrap;
  }

  function readCredsFromModal() {
    const creds = {};
    qs("credFields").querySelectorAll("[data-key]").forEach(el => (creds[el.dataset.key] = el.value));
    return creds;
  }

  async function saveConnectionFromModal(testFirst) {
    if (!pendingBrand) { alert("Pick a brand first."); return; }
    const companyName = qs("companyNameInput").value.trim();
    if (!companyName) { alert("Give this connection a company/site name."); return; }
    const brand = BRANDS[pendingBrand];
    const creds = readCredsFromModal();
    for (const f of brand.fields) {
      if (f.required && !creds[f.key]) { alert(`"${f.label}" is required for ${brand.label}.`); return; }
    }

    let stations = [];
    if (testFirst) {
      qs("btnTestConnect").disabled = true;
      qs("btnTestConnect").textContent = "Testing…";
      try {
        const auth = await brand.buildAuth(creds, ProxyClient.call);
        const ctx = { call: ProxyClient.call, auth };
        stations = await brand.listStations(ctx);
        alert(`Connected — found ${stations.length} station(s).`);
      } catch (e) {
        alert(`Connection failed: ${e.message}`);
        qs("btnTestConnect").disabled = false;
        qs("btnTestConnect").textContent = "Test & Connect";
        return;
      }
      qs("btnTestConnect").disabled = false;
      qs("btnTestConnect").textContent = "Test & Connect";
    }

    const conn = { companyName, brand: pendingBrand, credentials: creds, stations, cursor: {} };
    try {
      await SheetsClient.saveConnection(conn);
    } catch (e) {
      alert(`Could not save connection (${e.message}). Check Settings → Proxy base URL and Google Sheet ID.`);
      return;
    }
    Audit.log("Add company", companyName, `Brand: ${brand.label} · ${testFirst ? `Tested, ${stations.length} station(s) found` : "Saved without test"}`);
    closeAddCompanyModal();
    await refreshConnections();
  }

  /* ---------------------------- extraction ---------------------------- */

  function populateExtractionCompanySelect() {
    const sel = qs("extCompany");
    sel.innerHTML = `<option value="">Select a company…</option>`;
    connections.filter(c => !BRANDS[c.brand]?.manual).forEach(c => { // Excel-import companies have no API to extract from
      const opt = document.createElement("option");
      opt.value = c.id; opt.textContent = `${c.companyName} (${BRANDS[c.brand].label})`;
      sel.appendChild(opt);
    });
  }

  /* ---------------------------- AGG ID grouping picker (Export only) ---------------------------- */
  // Decides how stations sharing an AGG ID (facility_id) go into the export files.
  // Extraction and Compare don't use it: extraction always keeps every station
  // separate, and Compare always checks per AGG ID.
  //   combined  every station of an AGG ID summed into one file (the old behaviour)
  //   separate  one file per station
  //   custom    per station: ticked stations of an AGG ID are summed into one
  //             file, each unticked station gets its own file
  // grouping = { mode, separate: [stationId, …] } — `separate` lists the
  // unticked stations in custom mode, so stations added later start combined.
  // Kept for this session only; it doesn't change the company's saved settings.
  const groupingByConn = {};
  const GROUPING_WRAPS = ["expGroupingWrap"];

  function getGrouping(connId) {
    return groupingByConn[connId] || { mode: "combined", separate: [] };
  }

  function stationNameMap(conn) {
    return Object.fromEntries((conn?.stations || []).map(s => [s.id, s.name]));
  }

  // AGG IDs with more than one station — the only ones where combining vs
  // splitting makes a difference. [[aggId, [{ id, name }, …]], …]
  function multiStationAggIds(conn) {
    const byAgg = new Map();
    for (const st of conn.stations || []) {
      const agg = TemplateExport.facilityKeyFor(st.id, conn.templateSettings || {});
      if (agg === st.id) continue; // no AGG ID assigned — always on its own
      if (!byAgg.has(agg)) byAgg.set(agg, []);
      byAgg.get(agg).push({ id: st.id, name: st.name || st.id });
    }
    return [...byAgg.entries()].filter(([, list]) => list.length > 1).sort((a, b) => a[0].localeCompare(b[0]));
  }

  function renderGroupingPicker(wrapId, conn) {
    const wrap = qs(wrapId);
    if (!wrap) return;
    if (!conn) { wrap.innerHTML = ""; wrap.dataset.conn = ""; return; }
    wrap.dataset.conn = conn.id;
    const g = getGrouping(conn.id);
    const sep = new Set(g.separate || []);
    const multi = multiStationAggIds(conn);
    const opt = (v, label) => `<option value="${v}"${g.mode === v ? " selected" : ""}>${label}</option>`;

    let customList = "";
    if (g.mode === "custom" && multi.length) {
      customList = `<div class="grp-custom">${multi.map(([agg, list]) => {
        const ticked = list.filter(st => !sep.has(st.id)).length;
        const summary = ticked === list.length ? `all ${list.length} combined`
          : ticked === 0 ? `all ${list.length} separate`
          : `${ticked} combined · ${list.length - ticked} separate`;
        return `<div class="grp-agg">
            <label class="grp-agg-head"><input type="checkbox" data-agg-all="${escapeHtml(agg)}"${ticked === list.length ? " checked" : ""}${ticked && ticked < list.length ? " data-partial=\"1\"" : ""}>
              <strong>${escapeHtml(agg)}</strong><span class="grp-names">${summary}</span></label>
            ${list.map(st => `<label class="grp-row"><input type="checkbox" data-agg="${escapeHtml(agg)}" data-station="${escapeHtml(st.id)}"${sep.has(st.id) ? "" : " checked"}>
              <span>${escapeHtml(st.name)}</span></label>`).join("")}
          </div>`;
      }).join("")}</div>
      <div class="field-help">Ticked stations of an AGG ID are combined into one file. Each unticked station gets its own file.</div>`;
    }
    const note = !multi.length
      ? `<div class="field-help">No AGG ID has more than one station in this company, so this choice makes no difference.</div>`
      : g.mode === "custom" ? "" : `<div class="field-help">${multi.length} AGG ID(s) here have more than one station.</div>`;
    wrap.innerHTML = `<div class="field" style="margin:0;max-width:560px;">
        <label>AGG ID grouping</label>
        <select class="grp-mode">
          ${opt("combined", "Combine stations by AGG ID")}
          ${opt("separate", "Keep every station separate")}
          ${opt("custom", "Choose which stations to combine…")}
        </select>
      </div>${customList}${note}`;
    wrap.querySelectorAll("input[data-partial]").forEach(cb => { cb.indeterminate = true; });

    wrap.querySelector(".grp-mode").addEventListener("change", (e) =>
      setGrouping(conn, { mode: e.target.value, separate: getGrouping(conn.id).separate || [] }));
    const readSeparate = () => [...wrap.querySelectorAll("input[data-station]")].filter(x => !x.checked).map(x => x.dataset.station);
    wrap.querySelectorAll("input[data-station]").forEach(cb => cb.addEventListener("change", () =>
      setGrouping(conn, { mode: "custom", separate: readSeparate() })));
    // AGG ID header box ticks / unticks all of its stations at once.
    wrap.querySelectorAll("input[data-agg-all]").forEach(cb => cb.addEventListener("change", () => {
      wrap.querySelectorAll(`input[data-station]`).forEach(x => { if (x.dataset.agg === cb.dataset.aggAll) x.checked = cb.checked; });
      setGrouping(conn, { mode: "custom", separate: readSeparate() });
    }));
  }

  function setGrouping(conn, grouping) {
    groupingByConn[conn.id] = grouping;
    refreshGroupingPickers(conn.id);
    // Files already listed were built with the old choice.
    if (qs("expCompany").value === conn.id && !qs("expResultsCard").hidden)
      qs("expStatus").textContent = "AGG ID grouping changed — click Build export to update the files.";
  }

  function refreshGroupingPickers(connId) {
    const conn = connections.find(c => c.id === connId);
    GROUPING_WRAPS.forEach(id => { if (qs(id)?.dataset.conn === connId) renderGroupingPicker(id, conn); });
  }

  // Group label used in tables, file lists and the audit log.
  function groupLabel(g) {
    return g.stationName ? `${g.facilityId} · ${g.stationName}` : g.facilityId;
  }

  /* ---------------------------- compare (hourly vs monthly) ---------------------------- */

  let lastCompareResult = null; // kept around for the Download Excel button

  function populateCompareCompanySelect() {
    const sel = qs("cmpCompany");
    const keep = sel.value;
    sel.innerHTML = `<option value="">Select a company…</option>`;
    connections.forEach(c => {
      const opt = document.createElement("option");
      opt.value = c.id; opt.textContent = `${c.companyName} (${BRANDS[c.brand].label})`;
      sel.appendChild(opt);
    });
    if (keep && connections.some(c => c.id === keep)) sel.value = keep;
    if (!sel.dataset.periodHooked) {
      sel.dataset.periodHooked = "1";
      sel.addEventListener("change", refreshComparePeriods);
    }
    refreshComparePeriods();
  }

  // What's been extracted for a company, per resolution: { Hourly: { rows,
  // earliest, latest, months: ["2026-07", …] }, Monthly: {…} }. Uses the
  // proxy's light readingsSummary action; falls back to reading the rows if
  // the proxy hasn't been updated with it yet.
  async function getReadingsSummary(conn) {
    try {
      return await SheetsClient.readingsSummary(conn.companyName);
    } catch (e) {
      if (!/Unknown action/i.test(e.message)) throw e;
      const out = {};
      for (const r of dedupeReadings(await SheetsClient.listReadings(conn.companyName))) {
        const d = extractDateOnly(r.timestamp);
        if (!d) continue;
        const res = String(r.resolution).trim();
        const s = out[res] || (out[res] = { rows: 0, earliest: d, latest: d, months: [] });
        s.rows++;
        if (d < s.earliest) s.earliest = d;
        if (d > s.latest) s.latest = d;
        if (!s.months.includes(d.slice(0, 7))) s.months.push(d.slice(0, 7));
      }
      Object.values(out).forEach(s => s.months.sort());
      return out;
    }
  }

  // Compare period. The list is built from what's actually been extracted
  // for the selected company, from January of THIS year onwards:
  //   - a quarter is offered only if it contains Hourly or Monthly data;
  //   - each shows how many of its months have Hourly / Monthly data;
  //   - "Custom range…" From/To months run from the first to the last month
  //     with data (this year onwards).
  // Picking a quarter fills in From/To and locks them. Default: the latest
  // quarter that has data. Quarters: Q1 Jan–Mar, Q2 Apr–Jun, Q3 Jul–Sep, Q4 Oct–Dec.
  const QUARTER_MONTHS = ["Jan–Mar", "Apr–Jun", "Jul–Sep", "Oct–Dec"];
  let comparePeriodSeq = 0;

  function populateCompareMonthSelects() {
    qs("cmpPeriod").addEventListener("change", applyComparePeriod);
    setComparePeriodPlaceholder("Select a company first");
  }

  function setComparePeriodPlaceholder(text) {
    qs("cmpPeriod").innerHTML = `<option value="">${escapeHtml(text)}</option>`;
    qs("cmpPeriod").disabled = true;
    ["cmpFromMonth", "cmpToMonth"].forEach(id => { qs(id).innerHTML = ""; qs(id).disabled = true; });
    qs("btnRunCompare").disabled = true;
  }

  async function refreshComparePeriods() {
    const conn = connections.find(c => c.id === qs("cmpCompany").value);
    if (!conn) { setComparePeriodPlaceholder("Select a company first"); return; }
    const seq = ++comparePeriodSeq; // ignore answers for a company that's no longer selected
    const keep = qs("cmpPeriod").value;
    setComparePeriodPlaceholder("Checking extracted dates…");
    let summary;
    try {
      summary = await getReadingsSummary(conn);
    } catch (e) {
      if (seq === comparePeriodSeq) setComparePeriodPlaceholder(`Could not load dates (${e.message})`);
      return;
    }
    if (seq !== comparePeriodSeq) return;

    const yearStart = `${new Date().getFullYear()}-01`;
    const monthsOf = (res) => new Set((summary[res]?.months || []).filter(m => m >= yearStart));
    const hourly = monthsOf("Hourly"), monthly = monthsOf("Monthly");
    const withData = [...new Set([...hourly, ...monthly])].sort();
    if (!withData.length) {
      setComparePeriodPlaceholder(`No Hourly or Monthly data extracted for ${new Date().getFullYear()} yet`);
      return;
    }

    // Quarters that contain data, newest first.
    const now = new Date(), curKey = `Q${Math.ceil((now.getMonth() + 1) / 3)}-${now.getFullYear()}`;
    const quarters = new Map();
    for (const m of withData) {
      const [y, mo] = m.split("-").map(Number);
      const key = `Q${Math.ceil(mo / 3)}-${y}`;
      if (!quarters.has(key)) quarters.set(key, { y, q: Math.ceil(mo / 3) });
    }
    const opts = [...quarters.entries()].sort((a, b) => (b[1].y - a[1].y) || (b[1].q - a[1].q)).map(([key, { y, q }]) => {
      const qMonths = [0, 1, 2].map(i => `${y}-${String(q * 3 - 2 + i).padStart(2, "0")}`);
      const h = qMonths.filter(m => hourly.has(m)).length, mo = qMonths.filter(m => monthly.has(m)).length;
      return `<option value="${key}">Q${q} ${y} (${QUARTER_MONTHS[q - 1]}) · Hourly ${h}/3 · Monthly ${mo}/3${key === curKey ? " · in progress" : ""}</option>`;
    });
    qs("cmpPeriod").innerHTML = opts.join("") + `<option value="custom">Custom range…</option>`;
    qs("cmpPeriod").disabled = false;

    // Custom-range months: first → last month with data, continuous.
    const months = [];
    for (let [y, m] = withData[0].split("-").map(Number); ; ) {
      const v = `${y}-${String(m).padStart(2, "0")}`;
      months.push(v);
      if (v >= withData[withData.length - 1]) break;
      if (++m > 12) { m = 1; y++; }
    }
    const label = (v) => { const [y, m] = v.split("-").map(Number); return new Date(y, m - 1, 1).toLocaleString("en-GB", { month: "short", year: "numeric" }); };
    const tag = (v) => [hourly.has(v) && "H", monthly.has(v) && "M"].filter(Boolean).join("+") || "no data";
    const html = months.slice().reverse().map(v => `<option value="${v}">${label(v)} (${tag(v)})</option>`).join("");
    qs("cmpFromMonth").innerHTML = html;
    qs("cmpToMonth").innerHTML = html;

    qs("cmpPeriod").value = [...qs("cmpPeriod").options].some(o => o.value === keep) ? keep : qs("cmpPeriod").options[0].value;
    qs("btnRunCompare").disabled = false;
    applyComparePeriod();
  }

  function applyComparePeriod() {
    const v = qs("cmpPeriod").value;
    const custom = v === "custom";
    qs("cmpFromMonth").disabled = !custom;
    qs("cmpToMonth").disabled = !custom;
    const avail = [...qs("cmpToMonth").options].map(o => o.value); // newest first
    if (!avail.length) return;
    if (custom) {
      if (!qs("cmpFromMonth").value) qs("cmpFromMonth").value = avail[avail.length - 1];
      if (!qs("cmpToMonth").value) qs("cmpToMonth").value = avail[0];
      return;
    }
    const m = v.match(/^Q(\d)-(\d{4})$/);
    if (!m) return;
    const q = +m[1], y = +m[2];
    const qMonths = [0, 1, 2].map(i => `${y}-${String(q * 3 - 2 + i).padStart(2, "0")}`);
    // Clamp the quarter to months that exist in the list (e.g. an in-progress quarter).
    const inList = qMonths.filter(x => avail.includes(x));
    const first = inList[0] || qMonths[0], last = inList[inList.length - 1] || qMonths[2];
    if (avail.includes(first)) qs("cmpFromMonth").value = first;
    if (avail.includes(last)) qs("cmpToMonth").value = last;
  }

  // "Q3 2026" for a quarter, "2026-02 → 2026-05" for a custom range.
  function comparePeriodLabel(fromMonth, toMonth) {
    const v = qs("cmpPeriod").value;
    if (v !== "custom") { const [, q, y] = v.match(/^Q(\d)-(\d{4})$/); return `Q${q} ${y}`; }
    return fromMonth === toMonth ? fromMonth : `${fromMonth} → ${toMonth}`;
  }

  async function handleRunCompare() {
    const id = qs("cmpCompany").value;
    const conn = connections.find(c => c.id === id);
    if (!conn) { alert("Pick a company first."); return; }
    let fromMonth = qs("cmpFromMonth").value, toMonth = qs("cmpToMonth").value;
    const qm = qs("cmpPeriod").value.match(/^Q(\d)-(\d{4})$/);
    if (qm) { // a quarter always compares its full 3 months
      fromMonth = `${qm[2]}-${String(+qm[1] * 3 - 2).padStart(2, "0")}`;
      toMonth = `${qm[2]}-${String(+qm[1] * 3).padStart(2, "0")}`;
    }
    if (!fromMonth || !toMonth) { alert("Pick a period first."); return; }
    if (toMonth < fromMonth) { alert("To month is before From month — please fix the range."); return; }
    const fromDate = `${fromMonth}-01`, toDate = monthEnd(`${toMonth}-01`);
    const periodLabel = comparePeriodLabel(fromMonth, toMonth);

    qs("btnRunCompare").disabled = true;
    qs("cmpStatus").textContent = "Reading Hourly and Monthly rows from your Google Sheet…";
    qs("cmpResultsCard").hidden = true;

    try {
      // Range is also applied here, in case an older proxy ignores fromDate/toDate.
      const rawReadings = dedupeReadings(await SheetsClient.listReadings(conn.companyName, { fromDate, toDate }))
        .filter(r => { const d = String(r.timestamp).trim().slice(0, 10); return !/^\d{4}-\d{2}-\d{2}$/.test(d) || (d >= fromDate && d <= toDate); });
      const readings = normalizeReadingsForTemplates(rawReadings, conn.brand, conn.templateSettings?.utcOffset);
      let result = CompareEngine.compareHourlyVsMonthly(readings, conn);
      // If the engine parses the readable "YYYY-MM-DD HH:MM:SS" strings itself
      // (rather than via wallClockFromRow), the epoch-converted copy would read
      // as no data — so fall back to the rows exactly as stored.
      const hasHourly = rawReadings.some(r => String(r.resolution).trim() === "Hourly");
      const hasMonthly = rawReadings.some(r => String(r.resolution).trim() === "Monthly");
      if ((hasHourly && !result.hourlyMonths.length) || (hasMonthly && !result.monthlyMonths.length)) {
        const alt = CompareEngine.compareHourlyVsMonthly(rawReadings.map(r => ({ ...r, kwh: Number(r.kwh) })), conn);
        if (alt.hourlyMonths.length + alt.monthlyMonths.length > result.hourlyMonths.length + result.monthlyMonths.length) result = alt;
      }
      lastCompareResult = { conn, result, periodLabel };
      renderCompareResults(conn, result);
      qs("cmpStatus").textContent = `Done — ${readings.length} row(s) read for ${periodLabel}${periodLabel.startsWith("Q") ? ` (${fromMonth} → ${toMonth})` : ""}.`;
      Audit.log("Comparison", conn.companyName, `Hourly vs Monthly · ${periodLabel} · ${result.totalChecked} facility-month(s) checked · ${result.flagged.length} need attention · ${(result.notExtracted || []).length} hourly not extracted · ${(result.monthlyMissing || []).length} monthly missing`);
    } catch (e) {
      qs("cmpStatus").textContent = `Failed: ${e.message}`;
    }
    qs("btnRunCompare").disabled = false;
  }

  // One list of every row the Compare results show (and download): months
  // needing attention, months with no hourly data, months with no Monthly figure.
  // Every facility-month Compare knows about — OK ones included — in
  // facility, then month order. Used for both the table and the download.
  function compareRows(result) {
    const rows = [
      ...(result.ok || []),
      ...result.flagged,
      ...(result.notExtracted || []).map(r => ({
        facilityId: r.facilityId, month: r.month, kind: "notExtracted",
        monthlyKwh: r.monthlyKwh, hourlyKwh: "", diffKwh: "", diffPct: "",
        hourlyCoverage: "0 days", missingRanges: r.missingRanges || "whole month",
        monthlyAsOf: r.monthlyAsOf || "", monthlyStale: false, complete: false,
        issue: "Hourly not extracted for this month — not checked",
      })),
      ...(result.monthlyMissing || []).map(r => ({
        facilityId: r.facilityId, month: r.month, kind: "monthlyMissing",
        monthlyKwh: "", hourlyKwh: r.hourlyKwh, diffKwh: "", diffPct: "",
        hourlyCoverage: r.hourlyCoverage, missingRanges: r.missingRanges || "",
        monthlyAsOf: "", monthlyStale: false, complete: !r.missingRanges,
        issue: "No Monthly figure for this month — run a Monthly extraction to compare"
          + (r.missingRanges ? " · some hourly days missing" : ""),
      })),
    ];
    return rows.sort((a, b) => a.facilityId.localeCompare(b.facilityId) || a.month.localeCompare(b.month));
  }

  const COMPARE_STATUS = {
    ok:             { label: "✓ OK",               color: "var(--ok)" },
    mismatch:       { label: "⚠ Mismatch",         color: "var(--warn)" },
    outage:         { label: "⚠ Outage",           color: "var(--err)" },
    zero:           { label: "⚠ 0 kWh",            color: "var(--warn)" },
    incomplete:     { label: "◐ Incomplete hourly", color: "var(--warn)" },
    notExtracted:   { label: "○ No hourly",         color: "var(--muted)" },
    monthlyMissing: { label: "○ No monthly",        color: "var(--muted)" },
  };

  function renderCompareResults(conn, result) {
    qs("cmpResultsCard").hidden = false;
    const noHourly = !result.hourlyMonths.length;
    const noMonthly = !result.monthlyMonths.length;
    const notExtracted = result.notExtracted || [];
    const monthlyMissing = result.monthlyMissing || [];
    const okMonths = result.ok || [];
    const gaps = result.flagged.filter(f => f.hasGap && f.complete);
    const incomplete = result.flagged.filter(f => !f.complete);
    const zero = result.flagged.filter(f => f.kind === "zero");
    const stale = result.flagged.filter(f => f.monthlyStale);

    const lines = [];
    let head = `Checked ${result.totalChecked} facility-month combination(s): `;
    if (noHourly || noMonthly) {
      head += `<strong style="color:var(--warn);">Missing ${noHourly ? "Hourly" : "Monthly"} data entirely for this company — run that extraction first.</strong>`;
    } else {
      head += `<span style="color:var(--ok);">${okMonths.length} OK</span>`
        + (result.flagged.length ? `, <strong style="color:var(--warn);">${result.flagged.length} need attention</strong>` : "")
        + (gaps.length ? ` (${gaps.length} with a kWh gap)` : "") + ".";
    }
    lines.push(head);
    if (incomplete.length) lines.push(`<span style="color:var(--warn);">${incomplete.length} month(s) with hourly data missing for some days</span> — see "Missing days".`);
    if (zero.length) lines.push(`<span style="color:var(--warn);">⚠ ${zero.length} month(s) show 0 kWh in both Monthly and Hourly (${escapeHtml(summarizeMonths(zero))})</span> — the plant may have been offline or not reporting.`);
    if (stale.length) lines.push(`<span style="color:var(--warn);">⚠ ${stale.length} Monthly figure(s) were fetched before that month's hourly data ended (${escapeHtml([...new Set(stale.map(f => f.month))].join(", "))})</span>, so they can't include the later days. Re-run the Monthly extraction for those month(s).`);
    if (notExtracted.length && !noHourly) lines.push(`Hourly not extracted (whole month missing): <strong>${escapeHtml(summarizeMonths(notExtracted))}</strong>. Run an Hourly extraction for those dates to include them.`);
    if (monthlyMissing.length && !noMonthly) lines.push(`No Monthly figure to compare against: <strong>${escapeHtml(summarizeMonths(monthlyMissing))}</strong>. Run a Monthly extraction for those month(s).`);
    if (result.unreadable?.count) lines.push(`<span style="color:var(--err);">⚠ ${result.unreadable.count} row(s) skipped — their timestamp couldn't be read</span> (e.g. ${escapeHtml(result.unreadable.samples.join("; "))}). Send this to your developer.`);
    // Keep whatever filters were chosen before a re-run, if they still apply.
    const prev = {
      facility: qs("cmpFilterFacility")?.value || "",
      month: qs("cmpFilterMonth")?.value || "",
      status: qs("cmpFilterStatus")?.value || "",
    };
    const all = compareRows(result);
    const facilities = [...new Set(all.map(r => r.facilityId))].sort();
    const months = [...new Set(all.map(r => r.month))].sort();
    const statuses = Object.keys(COMPARE_STATUS).filter(k => all.some(r => r.kind === k));
    const opt = (v, label, sel) => `<option value="${escapeHtml(v)}"${v === sel ? " selected" : ""}>${escapeHtml(label)}</option>`;
    const keep = (v, list) => (v === "" || list.includes(v) ? v : "");
    const fac = keep(prev.facility, facilities), mon = keep(prev.month, months);
    const sta = prev.status === "issues" ? "issues" : keep(prev.status, statuses);
    const countBy = (k) => all.filter(r => r.kind === k).length;

    qs("cmpSummary").innerHTML = lines.map((l, i) => `<div style="${i ? "margin-top:6px;" : ""}">${l}</div>`).join("")
      + `<div class="extraction-grid" style="grid-template-columns:1fr 1fr 1.2fr auto;align-items:end;margin-top:14px;gap:10px;">
           <div class="field" style="margin:0;"><label>facility_id</label>
             <select id="cmpFilterFacility">${opt("", `All facilities (${facilities.length})`, fac)}${facilities.map(f => opt(f, f, fac)).join("")}</select></div>
           <div class="field" style="margin:0;"><label>Month</label>
             <select id="cmpFilterMonth">${opt("", `All months (${months.length})`, mon)}${months.map(m => opt(m, m, mon)).join("")}</select></div>
           <div class="field" style="margin:0;"><label>Status</label>
             <select id="cmpFilterStatus">${opt("", "All statuses", sta)}${opt("issues", `All issues (${all.filter(r => r.kind !== "ok").length})`, sta)}
               ${statuses.map(k => opt(k, `${COMPARE_STATUS[k].label} (${countBy(k)})`, sta)).join("")}</select></div>
           <button class="btn" id="btnCmpClearFilters" style="height:38px;">Clear</button>
         </div>
         <div id="cmpFilterCount" class="field-help" style="margin-top:8px;"></div>`;
    ["cmpFilterFacility", "cmpFilterMonth", "cmpFilterStatus"].forEach(id => qs(id).addEventListener("change", () => renderCompareTable(result)));
    qs("btnCmpClearFilters").addEventListener("click", () => {
      ["cmpFilterFacility", "cmpFilterMonth", "cmpFilterStatus"].forEach(id => { qs(id).value = ""; });
      renderCompareTable(result);
    });
    renderCompareTable(result);
  }

  // Rows after the facility / month / status filters — shared by the table and the Excel download.
  function filteredCompareRows(result) {
    const fac = qs("cmpFilterFacility")?.value || "";
    const mon = qs("cmpFilterMonth")?.value || "";
    const sta = qs("cmpFilterStatus")?.value || "";
    return compareRows(result).filter(r => (!fac || r.facilityId === fac) && (!mon || r.month === mon)
      && (!sta || (sta === "issues" ? r.kind !== "ok" : r.kind === sta)));
  }

  function compareFilterDescription() {
    const parts = [
      qs("cmpFilterFacility")?.value && `facility ${qs("cmpFilterFacility").value}`,
      qs("cmpFilterMonth")?.value && `month ${qs("cmpFilterMonth").value}`,
      qs("cmpFilterStatus")?.value && `status ${qs("cmpFilterStatus").selectedOptions[0].textContent.replace(/\s*\(\d+\)$/, "")}`,
    ].filter(Boolean);
    return parts.join(", ");
  }

  function renderCompareTable(result) {
    const rows = filteredCompareRows(result);
    const total = compareRows(result).length;
    const desc = compareFilterDescription();
    if (qs("cmpFilterCount")) qs("cmpFilterCount").textContent = desc
      ? `Showing ${rows.length} of ${total} row(s) — filtered by ${desc}. Download Excel exports these rows.`
      : `Showing all ${total} row(s).`;
    const table = qs("cmpResultsTable");
    if (!rows.length) { table.innerHTML = `<tbody><tr><td class="field-help">No rows match these filters.</td></tr></tbody>`; return; }
    const pctCell = (v) => v === "" ? "" : `${v}%`;
    table.innerHTML = `<thead><tr><th>facility_id</th><th>Month</th><th>Status</th><th>Monthly report (kWh)</th><th>Hourly sum (kWh)</th><th>Diff (kWh)</th><th>Diff (%)</th><th>Hourly coverage</th><th>Missing days (no hourly data)</th><th>Monthly fetched</th><th>Details</th></tr></thead><tbody>` +
      rows.map(r => {
        const st = COMPARE_STATUS[r.kind] || { label: r.kind, color: "var(--muted)" };
        return `
        <tr>
          <td>${escapeHtml(r.facilityId)}</td>
          <td style="white-space:nowrap;">${escapeHtml(r.month)}</td>
          <td style="white-space:nowrap;color:${st.color};font-weight:600;">${st.label}</td>
          <td>${r.monthlyKwh}</td>
          <td>${r.hourlyKwh}</td>
          <td>${r.diffKwh}</td>
          <td>${pctCell(r.diffPct)}</td>
          <td style="white-space:nowrap;">${escapeHtml(r.hourlyCoverage || "")}</td>
          <td>${r.missingRanges ? escapeHtml(r.missingRanges).replace(/, /g, "<br>") : `<span style="color:var(--muted);">none</span>`}</td>
          <td style="white-space:nowrap;${r.monthlyStale ? "color:var(--warn);font-weight:600;" : ""}">${escapeHtml(r.monthlyAsOf || "")}${r.monthlyStale ? " ⚠" : ""}</td>
          <td style="color:var(--muted);">${escapeHtml(r.issue)}</td>
        </tr>`; }).join("") + `</tbody>`;
  }

  // "GEN3228: 2026-01 → 2026-06; GEN1111: 2026-03" — compact list of months per facility.
  function summarizeMonths(list) {
    const byFac = new Map();
    list.forEach(x => { if (!byFac.has(x.facilityId)) byFac.set(x.facilityId, []); byFac.get(x.facilityId).push(x.month); });
    const next = (m) => { const [y, mo] = m.split("-").map(Number); return mo === 12 ? `${y + 1}-01` : `${y}-${String(mo + 1).padStart(2, "0")}`; };
    return [...byFac.entries()].map(([fac, months]) => {
      months.sort();
      const ranges = [];
      let a = months[0], b = months[0];
      for (const m of months.slice(1)) { if (m === next(b)) b = m; else { ranges.push(a === b ? a : `${a} → ${b}`); a = b = m; } }
      ranges.push(a === b ? a : `${a} → ${b}`);
      return `${fac}: ${ranges.join(", ")}`;
    }).join("; ");
  }

  function handleDownloadCompare() {
    if (!lastCompareResult) return;
    const { conn, result } = lastCompareResult;
    Audit.log("Download comparison", conn.companyName, `${filteredCompareRows(result).length} row(s)${compareFilterDescription() ? ` · filtered by ${compareFilterDescription()}` : ""}`);
    const headers = ["facility_id", "Month", "Status", "Monthly report (kWh)", "Hourly sum (kWh)", "Diff (kWh)", "Diff (%)", "Hourly coverage", "Missing days (no hourly data)", "Monthly fetched", "Details"];
    const rows = filteredCompareRows(result).map(r => [r.facilityId, r.month, (COMPARE_STATUS[r.kind] || {}).label || r.kind,
      r.monthlyKwh, r.hourlyKwh, r.diffKwh, r.diffPct,
      r.hourlyCoverage || "", r.missingRanges || "none", r.monthlyAsOf || "", r.issue]);
    if (!rows.length) rows.push(["No rows match these filters", ...headers.slice(1).map(() => "")]);
    const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
    ws["!cols"] = [10, 9, 18, 14, 14, 11, 9, 13, 40, 13, 60].map(wch => ({ wch }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "HourlyVsMonthly");
    const period = (lastCompareResult.periodLabel || "").replace(/\s*→\s*/g, "_to_").replace(/\s+/g, "_");
    XLSX.writeFile(wb, `${conn.companyName}_HourlyVsMonthly${period ? `_${period}` : ""}.xlsx`);
  }

  /* ---------------------------- export (Template 1/2 from stored Readings) ---------------------------- */

  function populateExportCompanySelect() {
    const sel = qs("expCompany");
    const keep = sel.value;
    sel.innerHTML = `<option value="">Select a company…</option>`;
    connections.forEach(c => {
      const opt = document.createElement("option");
      opt.value = c.id; opt.textContent = `${c.companyName} (${BRANDS[c.brand].label})`;
      sel.appendChild(opt);
    });
    if (keep && connections.some(c => c.id === keep)) sel.value = keep;
    handleExportCompanyChange();
  }

  function handleExportCompanyChange() {
    renderGroupingPicker("expGroupingWrap", connections.find(c => c.id === qs("expCompany").value));
    refreshExportMonths();
  }

  function syncExportFieldVisibility() {
    const res = qs("expResolution").value;
    const isHourly = res === "Hourly", isDaily = res === "Daily", isMonthly = res === "Monthly";
    qs("expTemplateWrap").hidden = !isHourly;
    qs("expDailyNote").hidden = !isDaily;
    qs("expMonthlyNote").hidden = !isMonthly;
    // Monthly picks whole months from a list; Hourly and Daily keep the day-level date pickers.
    ["expStartDateField", "expEndDateField"].forEach(id => { qs(id).hidden = isMonthly; });
    ["expStartMonthField", "expEndMonthField"].forEach(id => { qs(id).hidden = !isMonthly; });
  }

  // Monthly export: Start / End month lists hold only the months that actually
  // have Monthly data in the Readings tab for the selected company, newest first.
  // Defaults to the whole range (earliest → latest), keeping any months already
  // picked if they're still in the list.
  let exportMonthsSeq = 0;
  async function refreshExportMonths() {
    if (qs("expResolution").value !== "Monthly") return;
    const from = qs("expFromMonth"), to = qs("expToMonth");
    const keep = { from: from.value, to: to.value };
    const setPlaceholder = (text) => {
      from.innerHTML = to.innerHTML = `<option value="">${escapeHtml(text)}</option>`;
      from.disabled = to.disabled = true;
    };
    const conn = connections.find(c => c.id === qs("expCompany").value);
    if (!conn) { setPlaceholder("Select a company first"); return; }
    const seq = ++exportMonthsSeq; // ignore answers for a company/resolution no longer selected
    setPlaceholder("Checking extracted months…");
    let months = [];
    try {
      months = ((await getReadingsSummary(conn)).Monthly?.months || []).slice().sort();
    } catch (e) {
      if (seq === exportMonthsSeq) setPlaceholder(`Could not read months: ${e.message}`);
      return;
    }
    if (seq !== exportMonthsSeq || qs("expResolution").value !== "Monthly") return;
    if (!months.length) { setPlaceholder("No Monthly data extracted yet"); return; }
    const label = (v) => { const [y, m] = v.split("-").map(Number); return new Date(y, m - 1, 1).toLocaleString("en-GB", { month: "short", year: "numeric" }); };
    const html = months.slice().reverse().map(v => `<option value="${v}">${label(v)}</option>`).join("");
    from.innerHTML = to.innerHTML = html;
    from.disabled = to.disabled = false;
    from.value = months.includes(keep.from) ? keep.from : months[0];
    to.value = months.includes(keep.to) ? keep.to : months[months.length - 1];
  }

  async function handleRunExport() {
    const id = qs("expCompany").value;
    const conn = connections.find(c => c.id === id);
    if (!conn) { alert("Pick a company first."); return; }
    const resolution = qs("expResolution").value;
    let startDate, endDate;
    if (resolution === "Monthly") {
      const fromMonth = qs("expFromMonth").value, toMonth = qs("expToMonth").value;
      if (!fromMonth || !toMonth) { alert("Pick a start and end month."); return; }
      if (toMonth < fromMonth) { alert(`End month (${toMonth}) is before start month (${fromMonth}) — please fix the range.`); return; }
      startDate = `${fromMonth}-01`;            // whole months, start and end inclusive
      endDate = monthEnd(`${toMonth}-01`);
    } else {
      startDate = DatePicker.getISO(qs("expStart"));
      endDate = DatePicker.getISO(qs("expEnd"));
      if (!startDate || !endDate) { alert("Pick a start and end date."); return; }
      if (endDate < startDate) { alert(`End date (${endDate}) is before start date (${startDate}) — please fix the range.`); return; }
    }

    qs("btnRunExport").disabled = true;
    qs("expStatus").textContent = `Reading ${resolution} rows from your Google Sheet…`;
    qs("expResultsCard").hidden = true;

    try {
      const rawReadings = dedupeReadings(await SheetsClient.listReadings(conn.companyName,
        { fromDate: `${startDate.slice(0, 7)}-01`, toDate: endDate }));
      const brandKey = conn.brand;
      const readings = normalizeReadingsForTemplates(rawReadings, brandKey, conn.templateSettings?.utcOffset);
      const grouping = getGrouping(conn.id);
      const groupingDesc = TemplateExport.describeGrouping(grouping, stationNameMap(conn));

      if (resolution === "Hourly") {
        // Facility mapping (station→facility_id, meter_id, eac_registry_id) still
        // comes from what's configured on the company — only the template
        // number (1 vs 2) is chosen fresh here, independent of that saved default.
        const baseSettings = conn.templateSettings ? JSON.parse(JSON.stringify(conn.templateSettings)) : TemplateExport.defaultSettings("1");
        baseSettings.template = qs("expTemplate").value === "2" ? "2" : "1"; // ACT format removed
        const utcOffset = baseSettings.utcOffset ?? 8;
        const filtered = readings.filter(r => {
          if (String(r.resolution).trim() !== "Hourly") return false;
          const wc = TemplateExport.wallClockFromRow(r, brandKey, utcOffset);
          if (!wc) return false;
          const localDate = `${wc.y}-${String(wc.mo).padStart(2, "0")}-${String(wc.d).padStart(2, "0")}`;
          return localDate >= startDate && localDate <= endDate;
        });
        const groups = TemplateExport.build(filtered, brandKey, baseSettings, grouping, stationNameMap(conn));
        attachMissingNotes(groups, "Hourly", startDate, endDate, baseSettings.template);
        renderExportResults(conn, { resolution, template: baseSettings.template }, groups, filtered.length, "Hourly");
        Audit.log("Export built", conn.companyName, `Hourly · ${TemplateExport.templateLabel(baseSettings.template)} · ${startDate} → ${endDate} · ${groupingDesc} · ${filtered.length} row(s) · ${groups.length} file(s)`);
        qs("expStatus").textContent = `Done — ${readings.length} row(s) read, ${filtered.length} in range.` + (filtered.length ? "" : exportDiagnostic(readings, resolution, brandKey, conn.templateSettings?.utcOffset ?? 8, startDate, endDate));
      } else if (resolution === "Daily") {
        const settingsForFacility = conn.templateSettings || {};
        const utcOffset = settingsForFacility.utcOffset ?? 8;
        const filtered = readings.filter(r => {
          if (String(r.resolution).trim() !== "Daily") return false;
          const wc = TemplateExport.wallClockFromRow(r, brandKey, utcOffset);
          if (!wc) return false;
          const localDate = `${wc.y}-${String(wc.mo).padStart(2, "0")}-${String(wc.d).padStart(2, "0")}`;
          return localDate >= startDate && localDate <= endDate;
        });
        const groups = buildDailyExportGroups(filtered, brandKey, settingsForFacility, grouping, stationNameMap(conn), startDate, endDate, conn.companyName);
        renderExportResults(conn, { resolution, template: null }, groups, filtered.length, "Daily");
        Audit.log("Export built", conn.companyName, `Daily · ${startDate} → ${endDate} · ${groupingDesc} · ${filtered.length} row(s) · ${groups.length} file(s)`);
        qs("expStatus").textContent = `Done — ${readings.length} row(s) read, ${filtered.length} in range.` + (filtered.length ? "" : exportDiagnostic(readings, resolution, brandKey, utcOffset, startDate, endDate));
      } else {
        const settingsForFacility = conn.templateSettings || {};
        const startMonth = `${startDate.slice(0, 7)}-01`;
        const filtered = readings.filter(r => {
          if (String(r.resolution).trim() !== "Monthly") return false;
          const wc = TemplateExport.wallClockFromRow(r, brandKey, settingsForFacility.utcOffset ?? 8);
          if (!wc) return false;
          const rowMonth = `${wc.y}-${String(wc.mo).padStart(2, "0")}-01`;
          return rowMonth >= startMonth && rowMonth <= endDate;
        });
        const groups = buildMonthlyExportGroups(filtered, brandKey, settingsForFacility, grouping, stationNameMap(conn));
        attachMissingNotes(groups, "Monthly", startDate, endDate);
        renderExportResults(conn, { resolution, template: null }, groups, filtered.length, "Monthly");
        Audit.log("Export built", conn.companyName, `Monthly · ${startDate} → ${endDate} · ${groupingDesc} · ${filtered.length} row(s) · ${groups.length} file(s)`);
        qs("expStatus").textContent = `Done — ${readings.length} row(s) read, ${filtered.length} in range.` + (filtered.length ? "" : exportDiagnostic(readings, resolution, brandKey, conn.templateSettings?.utcOffset ?? 8, startDate, endDate));
      }
    } catch (e) {
      qs("expStatus").textContent = `Failed: ${e.message}`;
    }
    qs("btnRunExport").disabled = false;
  }

  // The Monthly template is fixed and much simpler than Template 1/2: one
  // row per STATION per month (not summed across stations sharing a
  // facility_id — stationName stays its own column), tagged with its
  // facility_id under the header "GEN ID" to match the reference format.
  // Combined stations of an AGG ID: one file holding all their rows. Stations
  // kept separate (see the AGG ID grouping picker): one file per station.
  function buildMonthlyExportGroups(readings, brandKey, settings, grouping, stationNames = {}) {
    const headers = ["GEN ID", "stationName", "collectTime", "PVYield (kWh)"];
    const byGroup = new Map(); // group key -> { g, entries }
    for (const r of readings) {
      const wc = TemplateExport.wallClockFromRow(r, brandKey, settings.utcOffset ?? 8);
      if (!wc) continue;
      const g = TemplateExport.groupFor(r.stationId, settings, grouping);
      const collectTime = `${wc.y}-${String(wc.mo).padStart(2, "0")}-01 00:00:00`;
      const kwhR = Math.round((r.kwh || 0) * 100) / 100;
      if (!byGroup.has(g.key)) byGroup.set(g.key, { g, entries: [], members: new Set() });
      byGroup.get(g.key).members.add(stationNames[r.stationId] || r.stationName || r.stationId);
      byGroup.get(g.key).entries.push({ epoch: Date.UTC(wc.y, wc.mo - 1, 1), row: [g.facilityId, r.stationName, collectTime, kwhR] });
    }
    const groups = [];
    for (const { g, entries, members } of byGroup.values()) {
      entries.sort((a, b) => a.epoch - b.epoch);
      groups.push({ key: g.key, facilityId: g.facilityId, stationId: g.stationId, members: [...members].sort(),
        stationName: g.stationId ? (stationNames[g.stationId] || g.stationId) : "", headers, rows: entries.map(e => e.row) });
    }
    groups.sort((a, b) => a.facilityId.localeCompare(b.facilityId) || a.stationName.localeCompare(b.stationName));
    return groups;
  }

  // The Daily template is fixed: one sheet per calendar month in the range
  // (sheet title = the month), header "Date | PV Yield", one row per day, then a
  // Total row summing that month's PV Yield. Stations sharing an AGG ID are summed
  // per day (same as Hourly); stations kept separate get their own file.
  // Days with no stored reading are left blank so every month lists all its days
  // (clamped to the chosen start / end date).
  const MONTH_ABBR = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  function buildDailyExportGroups(readings, brandKey, settings, grouping, stationNames = {}, startDate, endDate, companyName = "") {
    const headers = ["Date", "PV Yield (kWh)", "Company", "Device ID"];
    const byGroup = new Map(); // group key -> { g, days: Map("YYYY-MM-DD" -> kWh), members }
    for (const r of readings) {
      const wc = TemplateExport.wallClockFromRow(r, brandKey, settings.utcOffset ?? 8);
      if (!wc) continue;
      const g = TemplateExport.groupFor(r.stationId, settings, grouping);
      const day = `${wc.y}-${String(wc.mo).padStart(2, "0")}-${String(wc.d).padStart(2, "0")}`;
      if (!byGroup.has(g.key)) byGroup.set(g.key, { g, days: new Map(), members: new Set(), zeroByStation: new Map() });
      const entry = byGroup.get(g.key);
      const memberName = stationNames[r.stationId] || r.stationName || r.stationId;
      entry.members.add(memberName);
      entry.days.set(day, (entry.days.get(day) || 0) + (Number(r.kwh) || 0));
      // A 0 kWh daily reading means the data was lost — remember which station/day,
      // so it still shows up when combined with other stations that did report.
      if (!(Number(r.kwh) > 0)) {
        if (!entry.zeroByStation.has(memberName)) entry.zeroByStation.set(memberName, new Set());
        entry.zeroByStation.get(memberName).add(day);
      }
    }
    const toUTC = (iso) => { const [y, m, d] = iso.split("-").map(Number); return Date.UTC(y, m - 1, d); };
    const groups = [];
    for (const { g, days, members, zeroByStation } of byGroup.values()) {
      const sheets = [];
      const monthKeys = [...new Set([...days.keys()].map(d => d.slice(0, 7)))].sort();
      // Also cover months in the range that have gaps only in the middle (first→last month)
      const months = [];
      if (monthKeys.length) {
        let [y, m] = monthKeys[0].split("-").map(Number);
        const [ly, lm] = monthKeys[monthKeys.length - 1].split("-").map(Number);
        while (y < ly || (y === ly && m <= lm)) { months.push([y, m]); m++; if (m > 12) { m = 1; y++; } }
      }
      let dayRows = 0;
      for (const [y, m] of months) {
        const dim = new Date(Date.UTC(y, m, 0)).getUTCDate();
        const first = Math.max(toUTC(`${y}-${String(m).padStart(2, "0")}-01`), toUTC(startDate));
        const last = Math.min(toUTC(`${y}-${String(m).padStart(2, "0")}-${String(dim).padStart(2, "0")}`), toUTC(endDate));
        const rows = [];
        let total = 0;
        for (let t = first; t <= last; t += 86400000) {
          const dt = new Date(t);
          const iso = `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, "0")}-${String(dt.getUTCDate()).padStart(2, "0")}`;
          const serial = (t - Date.UTC(1899, 11, 30)) / 86400000; // Excel date serial
          if (days.has(iso)) {
            const v = Math.round(days.get(iso) * 1e6) / 1e6; // only strips float noise from summing; values otherwise as stored
            total += v; dayRows++;
            rows.push([serial, v]);
          } else {
            rows.push([serial, null]);
          }
        }
        // Per-station lost days (0 kWh) in this sheet's month, only where the
        // combined total for that day isn't already 0 / blank (those are listed anyway).
        const monthPrefix = `${y}-${String(m).padStart(2, "0")}`;
        const stationLost = [];
        if (members.size > 1) {
          for (const [name, set] of [...zeroByStation.entries()].sort((a, b) => a[0].localeCompare(b[0]))) {
            const lostDays = [...set].filter(d => d.startsWith(monthPrefix) && d >= startDate && d <= endDate && days.get(d) > 0);
            if (lostDays.length) stationLost.push({ name, days: lostDays });
          }
        }
        sheets.push({ name: `${MONTH_ABBR[m - 1]} ${y}`, headers, rows, company: companyName, deviceId: g.facilityId, total: Math.round(total * 1e6) / 1e6, stationLost });
      }
      groups.push({ key: g.key, facilityId: g.facilityId, stationId: g.stationId, members: [...members].sort(),
        stationName: g.stationId ? (stationNames[g.stationId] || g.stationId) : "", headers, sheets, rows: Array.from({ length: dayRows }) });
    }
    groups.sort((a, b) => a.facilityId.localeCompare(b.facilityId) || a.stationName.localeCompare(b.stationName));
    return groups;
  }

  // ---- Missing-data check, written under the table of every exported sheet ----
  // Hourly : days with no hourly rows at all, plus hours missing inside a day's
  //          recorded span (night hours outside the first/last reading are not
  //          counted, since solar systems produce nothing then).
  // Daily  : days in the range with no reading (the blank PV Yield rows).
  // Monthly: months in the range with no monthly row.
  const pad2 = (n) => String(n).padStart(2, "0");
  const isoToDMY = (iso) => `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}`;
  const isoDaysBetween = (a, b) => {
    const out = [];
    const toUTC = (iso) => Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10));
    for (let t = toUTC(a); t <= toUTC(b); t += 86400000) {
      const d = new Date(t);
      out.push(`${d.getUTCFullYear()}-${pad2(d.getUTCMonth() + 1)}-${pad2(d.getUTCDate())}`);
    }
    return out;
  };
  // ["2026-10-03","2026-10-04","2026-10-09"] -> "03/10/2026 – 04/10/2026 (2 days), 09/10/2026"
  function compressDays(isoDays) {
    const days = [...isoDays].sort();
    const parts = [];
    let i = 0;
    while (i < days.length) {
      let j = i;
      while (j + 1 < days.length && isoDaysBetween(days[j], days[j + 1]).length === 2) j++;
      parts.push(j === i ? isoToDMY(days[i]) : `${isoToDMY(days[i])} – ${isoToDMY(days[j])} (${j - i + 1} days)`);
      i = j + 1;
    }
    return parts.join(", ");
  }
  function missingNoteLines(resolution, group, startDate, endDate, template) {
    if (resolution === "Hourly") {
      const hoursByDay = new Map();
      for (const row of group.rows) {
        const ts = String(template === "1" ? row[3] : row[0]); // "YYYY-MM-DD HH…" or "YYYY-MM-DDTHH…"
        const day = ts.slice(0, 10), hr = Number(ts.slice(11, 13));
        if (!hoursByDay.has(day)) hoursByDay.set(day, new Set());
        hoursByDay.get(day).add(hr);
      }
      const noData = [], partial = [];
      for (const day of isoDaysBetween(startDate, endDate)) {
        const hrs = hoursByDay.get(day);
        if (!hrs) { noData.push(day); continue; }
        const lo = Math.min(...hrs), hi = Math.max(...hrs), gaps = [];
        for (let h = lo; h <= hi; h++) if (!hrs.has(h)) gaps.push(`${pad2(h)}:00`);
        if (gaps.length) partial.push(`${isoToDMY(day)}: ${gaps.join(", ")}`);
      }
      const lines = [];
      if (noData.length) lines.push(`Days with no hourly data: ${compressDays(noData)}`);
      partial.forEach(p => lines.push(`Missing hours — ${p}`));
      return lines.length ? lines : ["No missing hourly data — every day in the range has data."];
    }
    // Monthly
    const have = new Set(group.rows.map(r => String(r[2]).slice(0, 7)));
    const missing = [];
    let y = +startDate.slice(0, 4), m = +startDate.slice(5, 7);
    const ey = +endDate.slice(0, 4), em = +endDate.slice(5, 7);
    while (y < ey || (y === ey && m <= em)) {
      if (!have.has(`${y}-${pad2(m)}`)) missing.push(`${MONTH_ABBR[m - 1]} ${y}`);
      m++; if (m > 12) { m = 1; y++; }
    }
    // A 0 kWh monthly reading means the data was lost.
    // Row: [GEN ID, stationName, collectTime, PVYield (kWh)]
    const lost = group.rows.filter(r => !(Number(r[3]) > 0)).map(r => {
      const ym = String(r[2]).slice(0, 7);
      const label = `${MONTH_ABBR[+ym.slice(5, 7) - 1]} ${ym.slice(0, 4)}`;
      return r[1] ? `${label} (${r[1]})` : label;
    });
    const lines = [];
    if (missing.length) lines.push(`Missing monthly data: ${missing.join(", ")}`);
    if (lost.length) lines.push(`Data lost (0 kWh): ${lost.join(", ")}`);
    return lines.length ? lines : ["No missing monthly data — every month in the range has data."];
  }
  function attachMissingNotes(groups, resolution, startDate, endDate, template) {
    for (const g of groups) g.missingLines = missingNoteLines(resolution, g, startDate, endDate, template);
  }

  function renderExportResults(conn, exportKind, groups, rowCount, resolutionLabel) {
    qs("expResultsCard").hidden = false;
    qs("expSummary").innerHTML = groups.length
      ? `${rowCount} ${resolutionLabel.toLowerCase()} row(s) in range, grouped into <strong>${groups.length}</strong> file(s) <span style="color:var(--muted);">(${escapeHtml(TemplateExport.describeGrouping(getGrouping(conn.id), stationNameMap(conn)))})</span>.`
      : `No ${resolutionLabel.toLowerCase()} rows found in that date range for this company.`;

    const list = qs("expFacilityList");
    list.innerHTML = "";
    groups.forEach(g => {
      const row = document.createElement("div");
      row.className = "export-facility-row";
      const formatLabel = exportKind.resolution === "Hourly" ? TemplateExport.templateLabel(exportKind.template) : exportKind.resolution === "Daily" ? "Daily template" : "Monthly template";
      row.innerHTML = `
        <div>
          <div style="font-weight:600;">${escapeHtml(g.facilityId)}${g.stationName ? ` <span style="font-weight:400;color:var(--muted);">· ${escapeHtml(g.stationName)}</span>` : ""}</div>
          <div class="meta">${g.rows.length} row(s) · ${escapeHtml(formatLabel)} · ${g.stationName ? "this station only"
            : g.members.length > 1 ? `${g.members.length} stations combined: ${escapeHtml(g.members.join(", "))}` : escapeHtml(g.members[0] || "")}</div>
        </div>
        <button class="btn btn-primary">Download</button>`;
      row.querySelector("button").addEventListener("click", () => downloadExportFacility(conn, exportKind, g));
      list.appendChild(row);
    });
  }

  function downloadExportFacility(conn, exportKind, group) {
    Audit.log("Export downloaded", conn.companyName, `${groupLabel(group)}${group.stationName ? "" : ` (${group.members.join(", ")})`} · ${exportKind.resolution === "Hourly" ? TemplateExport.templateLabel(exportKind.template) : exportKind.resolution} · ${group.rows.length} row(s)`);
    const safeFacility = (group.stationName ? `${group.facilityId}_${group.stationName}` : group.facilityId).replace(/[^a-z0-9_-]+/gi, "_");
    const wb = XLSX.utils.book_new();
    if (exportKind.resolution === "Daily") {
      for (const sh of group.sheets) {
        const ws = XLSX.utils.aoa_to_sheet([sh.headers]);
        sh.rows.forEach(([serial, v], i) => {
          const r = i + 1; // 0-based row index; header is row 0
          ws[XLSX.utils.encode_cell({ r, c: 2 })] = { t: "s", v: String(sh.company ?? "") };
          ws[XLSX.utils.encode_cell({ r, c: 3 })] = { t: "s", v: String(sh.deviceId ?? "") };
          ws[XLSX.utils.encode_cell({ r, c: 0 })] = { t: "n", v: serial, z: "dd/mm/yyyy" };
          if (v != null) ws[XLSX.utils.encode_cell({ r, c: 1 })] = { t: "n", v };
        });
        const totalRow = sh.rows.length + 1;
        ws[XLSX.utils.encode_cell({ r: totalRow, c: 0 })] = { t: "s", v: "Total" };
        ws[XLSX.utils.encode_cell({ r: totalRow, c: 1 })] = sh.rows.length
          ? { t: "n", f: `SUM(B2:B${sh.rows.length + 1})`, v: sh.total }
          : { t: "n", v: 0 };
        const serialToIso = (serial) => new Date(Date.UTC(1899, 11, 30) + serial * 86400000).toISOString().slice(0, 10);
        // Blank = no reading stored; 0 = reading came back as 0, i.e. data lost.
        const gapDays = sh.rows.filter(([, v]) => v == null).map(([serial]) => serialToIso(serial));
        const zeroDays = sh.rows.filter(([, v]) => v === 0).map(([serial]) => serialToIso(serial));
        const dailyNotes = [];
        if (gapDays.length) dailyNotes.push(`Missing daily data (no reading): ${compressDays(gapDays)}`);
        if (zeroDays.length) dailyNotes.push(`Data lost (0 kWh): ${compressDays(zeroDays)}`);
        (sh.stationLost || []).forEach(s => dailyNotes.push(`Data lost (0 kWh) for ${s.name}: ${compressDays(s.days)}`));
        if (!dailyNotes.length) dailyNotes.push("No missing daily data — every day in this month has a reading.");
        ws[XLSX.utils.encode_cell({ r: totalRow + 2, c: 0 })] = { t: "s", v: "Missing data check" };
        dailyNotes.forEach((line, i) => { ws[XLSX.utils.encode_cell({ r: totalRow + 3 + i, c: 0 })] = { t: "s", v: line }; });
        ws["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: totalRow + 2 + dailyNotes.length, c: 3 } });
        ws["!cols"] = [{ wch: 14 }, { wch: 14 }, { wch: 28 }, { wch: 16 }];
        XLSX.utils.book_append_sheet(wb, ws, sh.name);
      }
      XLSX.writeFile(wb, `${conn.companyName}_${safeFacility}_export_daily.xlsx`);
      return;
    }
    // STX format is uploaded as-is: table data only, no missing-data notes underneath.
    const isStx = exportKind.resolution === "Hourly" && exportKind.template === "2";
    const noteRows = !isStx && (group.missingLines || []).length ? [[], ["Missing data check"], ...group.missingLines.map(l => [l])] : [];
    const ws = XLSX.utils.aoa_to_sheet([group.headers, ...group.rows, ...noteRows]);
    if (exportKind.resolution === "Hourly") {
      const sheetName = exportKind.template === "1" ? "Data" : "MeterData";
      XLSX.utils.book_append_sheet(wb, ws, sheetName);
      XLSX.writeFile(wb, `${conn.companyName}_${safeFacility}_export_template_${exportKind.template}.xlsx`);
    } else {
      XLSX.utils.book_append_sheet(wb, ws, "Data");
      XLSX.writeFile(wb, `${conn.companyName}_${safeFacility}_export_monthly.xlsx`);
    }
  }

  async function handleExtractionCompanyChange() {
    const id = qs("extCompany").value;
    const stationBox = qs("extStations");
    stationBox.innerHTML = "";
    if (!id) return;
    const conn = connections.find(c => c.id === id);
    if (!conn) return;
    (conn.stations || []).forEach(s => {
      const row = document.createElement("label");
      row.className = "station-row";
      row.innerHTML = `<input type="checkbox" value="${s.id}" ${s.notInApi ? "" : "checked"}> ${escapeHtml(s.name)}${s.notInApi ? " <span class=\"field-help\">(not in API at last resync)</span>" : ""}`;
      stationBox.appendChild(row);
    });
    if (!conn.stations?.length) {
      stationBox.innerHTML = `<div class="field-help">No stations cached yet — re-run "Test & Connect" on this company to fetch the station list.</div>`;
    }
    suggestStartDateFromCursor();
  }

  // Pre-fills Start Date with wherever this company+resolution last left off,
  // as a convenience default — purely a suggestion, never a hidden override.
  // Typing a different date (e.g. an earlier one, to backfill) is fully
  // respected; nothing silently resumes from the cursor instead anymore.
  function suggestStartDateFromCursor() {
    const id = qs("extCompany").value;
    const conn = connections.find(c => c.id === id);
    if (!conn) return;
    const picked = qs("extResolution").value;
    // "All" suggests the earliest resume point across Hourly / Daily / Monthly,
    // so none of the three is left with a gap (already-extracted dates are
    // still skipped by the extraction lock per resolution).
    const resList = picked === EXT_RES_ALL ? EXT_ALL_RESOLUTIONS : [picked];
    // The cursor is the last day/month already fetched, so suggest the one after it.
    const suggestions = resList
      .map(r => ExtractionEngine.nextStartAfter(r, conn.cursor?.[r]))
      .filter(Boolean)
      .sort();
    const suggested = suggestions[0];
    if (suggested && !DatePicker.getISO(qs("extStart"))) {
      DatePicker.setFromISO(qs("extStart"), suggested);
    }
  }

  // A global queue so that clicking "Queue extraction" for a second company
  // while the first is still running doesn't let both jobs' API calls
  // interleave — only one job's actual calls run at a time. This matters
  // for two reasons: it avoids bursting the Google Sheets API's per-minute
  // read quota, and (more importantly) it stops two simultaneous jobs for
  // the SAME brand from collectively exceeding that brand's own daily call
  // quota — each job only tracks its own count, so without this, two
  // FusionSolar jobs running "at once" could together blow past 25/day
  // without either one knowing about the other.
  const extractionQueue = [];
  let queueRunning = false;

  function enqueueExtraction(task) {
    extractionQueue.push(task);
    runQueue();
  }
  async function runQueue() {
    if (queueRunning) return;
    queueRunning = true;
    while (extractionQueue.length) {
      const task = extractionQueue.shift();
      try { await task(); } catch (e) { console.error("Queued extraction failed:", e); }
    }
    queueRunning = false;
  }

  // The Resolution dropdown's "All" choice queues Monthly, Daily and Hourly (in that order)
  // for the same company / stations / date range, one after another. Each
  // resolution is planned and queued independently (own extraction lock,
  // own job row, own auto-continue job), so "All" is just three normal runs.
  const EXT_RES_ALL = "All";
  const EXT_ALL_RESOLUTIONS = ["Monthly", "Daily", "Hourly"]; // queue order = priority

  async function handleQueueExtraction() {
    const id = qs("extCompany").value;
    const conn = connections.find(c => c.id === id);
    if (!conn) { alert("Pick a company first."); return; }
    const stationIds = [...qs("extStations").querySelectorAll("input:checked")].map(i => i.value);
    const picked = qs("extResolution").value;
    const resolutions = picked === EXT_RES_ALL ? EXT_ALL_RESOLUTIONS : [picked];
    const startDate = DatePicker.getISO(qs("extStart"));
    const endDate = DatePicker.getISO(qs("extEnd"));
    if (!startDate || !endDate) { alert("Pick a start and end date."); return; }
    if (endDate < startDate) { alert("End date is before start date — please fix the range."); return; }
    if (!stationIds.length) { alert("Tick at least one station."); return; }
    const today = localISODate(new Date()); // local date — toISOString() gave yesterday's date before 8am in UTC+8
    if (qs("extAutoContinue").checked) {
      for (const r of resolutions) await queueAutoContinueJob(conn, r, stationIds, startDate, endDate);
      return;
    }
    if (endDate > today) {
      if (confirm("The end date is in the future, so this range can't be finished today.\n\nSwitch on \"Auto-continue on the server\"? The server will extract what's available now, then keep going every day until the end date is saved.")) {
        qs("extAutoContinue").checked = true;
        for (const r of resolutions) await queueAutoContinueJob(conn, r, stationIds, startDate, endDate);
      }
      return;
    }
    // Resolutions are handled one at a time so any "already extracted" prompt
    // is answered before the next resolution is checked.
    for (const r of resolutions) await queueOneResolution(conn, r, stationIds, startDate, endDate);
  }

  async function queueOneResolution(conn, resolution, stationIds, startDate, endDate) {
    // ---- extraction lock: don't re-fetch what's already in the Readings tab ----
    const btn = qs("btnQueueExtraction");
    if (btn) btn.disabled = true;
    let plan;
    try {
      plan = await planExtraction(conn, resolution, stationIds, startDate, endDate);
    } catch (e) {
      if (btn) btn.disabled = false;
      alert(`Could not check which dates are already extracted (${e.message}). Try again in a moment.`);
      return;
    }
    if (btn) btn.disabled = false;

    const rangeText = `${resolution} · ${startDate} → ${endDate} · ${stationIds.length} station(s)`;
    if (!plan.done.length) { queueExtractionJob(conn, resolution, stationIds, startDate, endDate); return; }

    const choice = await askExtractionLock(conn, resolution, plan);
    if (choice === "missing") {
      Audit.log("Extraction — already-extracted dates skipped", conn.companyName,
        `${rangeText} · skipped ${plan.done.length}: ${plan.doneText} · fetching ${plan.missing.length}: ${plan.missingText}`);
      const first = plan.missing[0], last = plan.missing[plan.missing.length - 1];
      // Start/end narrowed to the missing span; anything already extracted inside it is skipped.
      queueExtractionJob(conn, resolution, stationIds,
        resolution === "Monthly" ? maxISO(first, startDate) : first,
        resolution === "Monthly" ? minISO(monthEnd(last), endDate) : last,
        { skipPoints: new Set(plan.done) });
    } else if (choice === "all") {
      Audit.log("Re-extraction (Admin override)", conn.companyName, `${rangeText} · ${plan.done.length} already-extracted ${plan.unit}(s) fetched again: ${plan.doneText}`);
      queueExtractionJob(conn, resolution, stationIds, startDate, endDate);
    } else {
      Audit.log("Extraction blocked — already extracted", conn.companyName, `${rangeText} · ${plan.doneText}`);
    }
  }

  /* ---------------------------- auto-continue (server) jobs ---------------------------- */
  // Long or future-dated ranges are handed to the scheduler Worker
  // (api-proxy/cloudflare-scheduler), which keeps extracting every hour —
  // up to each brand's daily quota and never past the last complete day —
  // until the end date is saved, whether or not this page is open.
  let autoJobsTimer = null;
  const AUTO_BRANDS = ["fusionsolar", "solaredge"];

  async function queueAutoContinueJob(conn, resolution, stationIds, startDate, endDate) {
    if (!AUTO_BRANDS.includes(conn.brand)) {
      alert(`Auto-continue currently works for FusionSolar and SolarEdge only. ${BRANDS[conn.brand]?.label || conn.brand}'s historical-data endpoint isn't confirmed yet.`);
      return;
    }
    if (!SchedulerClient.isConfigured()) { alert("Set the auto-continue scheduler URL under Settings first."); return; }
    const btn = qs("btnQueueExtraction");
    btn.disabled = true;
    try {
      // Days already in the Readings tab are skipped by the server, same as "Fetch missing only".
      let skip = [];
      const yesterday = localISODate(new Date(Date.now() - 86400000));
      const pastEnd = minISO(endDate, yesterday);
      if (startDate <= pastEnd) {
        const plan = await planExtraction(conn, resolution, stationIds, startDate, pastEnd);
        if (plan.done.length) {
          const ok = confirm(`${plan.done.length} ${plan.unit}(s) in this range are already in the Readings tab and will be skipped:\n${plan.doneText}\n\nQueue the rest for auto-continue?`);
          if (!ok) { Audit.log("Auto-continue not queued — already extracted", conn.companyName, `${resolution} · ${startDate} → ${endDate} · ${plan.doneText}`); return; }
          skip = plan.done;
        }
      }
      const job = await SchedulerClient.create({ connectionId: conn.id, resolution, stationIds, startDate, endDate, skip });
      Audit.log("Auto-continue extraction queued", conn.companyName,
        `${resolution} · ${startDate} → ${endDate} · ${stationIds.length} station(s)${skip.length ? ` · ${skip.length} already-extracted skipped` : ""}`);
      await renderAutoJobs();
      // The first batch runs on the server right away; show its progress shortly.
      setTimeout(() => renderAutoJobs({ quiet: true }), 20000);
      return job;
    } catch (e) {
      alert(`Couldn't queue the auto-continue job: ${e.message}`);
    } finally {
      btn.disabled = false;
    }
  }

  async function renderAutoJobs({ quiet = false } = {}) {
    const list = qs("autoJobList");
    if (!list) return;
    if (!SchedulerClient.isConfigured()) {
      list.innerHTML = `<div class="empty-state">Set the auto-continue scheduler URL under Settings to use auto-continue jobs.</div>`;
      return;
    }
    if (!quiet && !list.children.length) list.innerHTML = `<div class="field-help">Loading…</div>`;
    let jobs;
    try {
      jobs = await SchedulerClient.list();
    } catch (e) {
      if (!quiet) list.innerHTML = `<div class="callout warn"><strong>Couldn't load auto-continue jobs</strong>${escapeHtml(e.message)}</div>`;
      return;
    }
    const recent = Date.now() - 14 * 86400000;
    jobs = jobs
      .filter(j => j.status !== "cancelled")
      .filter(j => !hiddenAutoJobIds().has(j.jobId))
      .filter(j => j.status !== "done" || Date.parse(j.updatedAt || j.createdAt || 0) > recent)
      .sort((a, b) => (a.status === "done") - (b.status === "done") || String(b.createdAt).localeCompare(String(a.createdAt)));
    if (!jobs.length) {
      list.innerHTML = `<div class="empty-state">No auto-continue jobs. Tick "Auto-continue on the server" above when you queue an extraction.</div>`;
      return;
    }
    list.innerHTML = "";
    for (const j of jobs) list.appendChild(autoJobRow(j));
  }

  function autoJobRow(j) {
    const prog = rangeProgress(j.resolution, j.startDate, j.endDate, j.cursor);
    const pill = {
      active: `<span class="pill ok">Auto-continuing</span>`, paused: `<span class="pill warn">Paused</span>`,
      error: `<span class="pill err">Error</span>`, done: `<span class="pill muted">Complete</span>`,
    }[j.status] || "";
    const row = document.createElement("div");
    row.className = "job-row";
    row.innerHTML = `<div class="job-title">${escapeHtml(j.company)} · ${escapeHtml(j.resolution)} · ${escapeHtml(j.startDate)} → ${escapeHtml(j.endDate)} ${pill}</div>
      <div class="job-bar"><div class="job-bar-fill" style="width:${prog.pct}%"></div></div>
      <div class="job-status">${prog.hasData ? `<strong>Saved through ${escapeHtml(j.cursor)}</strong> · ${prog.done} of ${prog.total} ${prog.unit}(s) (${prog.pct}%) · ` : ""}${j.rowsSaved || 0} row(s)${j.skippedCount ? ` · ${j.skippedCount} already-extracted skipped` : ""}</div>
      <div class="job-status" style="margin-top:4px;">${escapeHtml(j.status === "error" ? `${j.lastError || "Stopped."}` : j.note || "")}</div>
      <div class="job-status" style="margin-top:4px;opacity:.75;">Queued by ${escapeHtml(j.createdBy || "?")}${j.lastRunAt ? ` · last run ${escapeHtml(new Date(j.lastRunAt).toLocaleString())}` : ""}</div>`;
    const addBtn = (label, action, primary) => {
      const b = document.createElement("button");
      b.className = primary ? "btn btn-primary" : "btn btn-ghost";
      b.textContent = label;
      b.addEventListener("click", () => autoJobAction(j, action, b));
      row.appendChild(b);
    };
    if (j.status === "active") { addBtn("Run now", "runNow"); addBtn("Pause", "pause"); }
    if (j.status === "paused") addBtn("Resume", "resume", true);
    if (j.status === "error") addBtn("Retry", "resume", true);
    if (j.status !== "done") addBtn("Cancel", "cancel");
    else addBtn("Clear", "clear");
    return row;
  }

  // Clearing a completed job removes it from this list. It asks the scheduler
  // to retire the job (same "cancel" call; readings already saved are untouched).
  // If the scheduler refuses, the job is hidden in this browser only instead.
  const HIDDEN_JOBS_KEY = "slc.hiddenAutoJobs";
  function hiddenAutoJobIds() {
    try { return new Set(JSON.parse(localStorage.getItem(HIDDEN_JOBS_KEY) || "[]")); } catch { return new Set(); }
  }
  function hideAutoJobLocally(id) {
    try { const s = hiddenAutoJobIds(); s.add(id); localStorage.setItem(HIDDEN_JOBS_KEY, JSON.stringify([...s])); } catch {}
  }
  async function clearAutoJob(j) {
    try { await SchedulerClient.act("cancel", j.jobId); }
    catch { hideAutoJobLocally(j.jobId); }
  }

  async function clearCompletedAutoJobs() {
    const btn = qs("btnAutoJobsClear");
    btn.disabled = true;
    try {
      const done = (await SchedulerClient.list()).filter(j => j.status === "done" && !hiddenAutoJobIds().has(j.jobId));
      if (!done.length) { alert("No completed auto-continue jobs to clear."); return; }
      if (!confirm(`Clear ${done.length} completed auto-continue job(s) from this list? Readings already saved are kept.`)) return;
      for (const j of done) await clearAutoJob(j);
      Audit.log("Auto-continue jobs cleared", "", `${done.length} completed job(s)`);
      await renderAutoJobs();
    } catch (e) {
      alert(e.message);
    } finally {
      btn.disabled = false;
    }
  }

  async function autoJobAction(j, action, btn) {
    if (action === "clear") {
      btn.disabled = true;
      await clearAutoJob(j);
      Audit.log("Auto-continue job cleared", j.company, `${j.resolution} · ${j.startDate} → ${j.endDate}`);
      await renderAutoJobs();
      return;
    }
    if (action === "cancel" && !confirm(`Stop auto-continuing ${j.company} · ${j.resolution} · ${j.startDate} → ${j.endDate}? Readings already saved are kept.`)) return;
    btn.disabled = true;
    try {
      await SchedulerClient.act(action, j.jobId);
      const label = { runNow: "run now", pause: "paused", resume: "resumed", cancel: "cancelled" }[action];
      Audit.log(`Auto-continue job ${label}`, j.company, `${j.resolution} · ${j.startDate} → ${j.endDate} · saved through ${j.cursor || "nothing yet"}`);
      await renderAutoJobs();
      if (action === "runNow" || action === "resume") setTimeout(() => renderAutoJobs({ quiet: true }), 20000);
    } catch (e) {
      alert(e.message);
      btn.disabled = false;
    }
  }

  /* ---------------------------- extraction lock ---------------------------- */
  // A day (Hourly/Daily) or month (Monthly) counts as ALREADY EXTRACTED when
  // every selected station has rows for it in the Readings tab AND those rows
  // were fetched after that day/month had ended. So today, the current month,
  // and anything fetched while it was still in progress are never locked —
  // they may still be missing data and can always be fetched again.
  function localISODate(d) {
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }
  function monthEnd(firstOfMonth) {
    const [y, m] = firstOfMonth.split("-").map(Number);
    return `${y}-${String(m).padStart(2, "0")}-${String(new Date(Date.UTC(y, m, 0)).getUTCDate()).padStart(2, "0")}`;
  }
  const maxISO = (a, b) => (a > b ? a : b);
  const minISO = (a, b) => (a < b ? a : b);

  async function planExtraction(conn, resolution, stationIds, startDate, endDate) {
    const points = ExtractionEngine.buildCursorPoints(conn.brand, resolution, startDate, endDate);
    const readings = dedupeReadings(await SheetsClient.listReadings(conn.companyName,
      { fromDate: `${startDate.slice(0, 7)}-01`, toDate: resolution === "Monthly" ? monthEnd(`${endDate.slice(0, 7)}-01`) : endDate }));
    const monthly = resolution === "Monthly";

    // point -> Map(stationId -> newest RunAt local date for that point)
    const seen = new Map();
    for (const r of readings) {
      if (String(r.resolution).trim() !== resolution) continue;
      const m = String(r.timestamp).trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
      if (!m) continue;
      const point = monthly ? `${m[1]}-${m[2]}-01` : `${m[1]}-${m[2]}-${m[3]}`;
      if (!seen.has(point)) seen.set(point, new Map());
      const byStation = seen.get(point);
      const fetchedOn = r.runAt ? localISODate(new Date(r.runAt)) : "";
      if (fetchedOn > (byStation.get(r.stationId) || "")) byStation.set(r.stationId, fetchedOn);
    }

    const done = [], missing = [];
    for (const point of points) {
      const lastDay = monthly ? monthEnd(point) : point;
      const byStation = seen.get(point);
      const complete = !!byStation && stationIds.every(st => (byStation.get(st) || "") > lastDay);
      (complete ? done : missing).push(point);
    }
    const unit = monthly ? "month" : "day";
    const fmt = (list) => monthly ? summarizeMonthPoints(list) : summarizeDayPoints(list);
    return { points, done, missing, unit, doneText: fmt(done), missingText: fmt(missing) };
  }

  function summarizeDayPoints(days) {
    if (!days.length) return "none";
    const next = (s) => { const [y, m, d] = s.split("-").map(Number); return localISODate(new Date(y, m - 1, d + 1)); };
    const out = []; let a = days[0], b = days[0];
    for (const d of days.slice(1)) { if (d === next(b)) b = d; else { out.push(a === b ? a : `${a} → ${b}`); a = b = d; } }
    out.push(a === b ? a : `${a} → ${b}`);
    return out.join(", ");
  }
  function summarizeMonthPoints(months) {
    if (!months.length) return "none";
    return summarizeMonths(months.map(p => ({ facilityId: "", month: p.slice(0, 7) }))).replace(/^: /, "");
  }

  // Resolves "missing" | "all" | "cancel".
  function askExtractionLock(conn, resolution, plan) {
    const isAdmin = currentRole === "Admin";
    const allDone = !plan.missing.length;
    const unitPl = plan.unit + "(s)";
    qs("extLockTitle").textContent = allDone ? "🔒 Already extracted" : "Some dates already extracted";
    qs("extLockBody").innerHTML = `
      <p><strong>${escapeHtml(conn.companyName)}</strong> · ${escapeHtml(resolution)}</p>
      <p><strong>${plan.done.length} of ${plan.points.length} ${unitPl}</strong> in this range are already in the Readings tab for every selected station:</p>
      <div class="callout" style="margin:6px 0 12px;">${escapeHtml(plan.doneText)}</div>
      ${allDone
        ? `<p>Nothing new to fetch.${isAdmin ? " As an Admin you can re-extract it anyway (e.g. if the vendor corrected its figures) — this is recorded in the audit log." : " Ask an Admin if this data needs to be re-extracted."}</p>`
        : `<p><strong>${plan.missing.length} ${unitPl}</strong> still missing — only these will be fetched:</p>
           <div class="callout" style="margin:6px 0 12px;">${escapeHtml(plan.missingText)}</div>`}
      <p class="field-help" style="margin-top:4px;">Today, the current month, and anything fetched before it had ended are never locked.</p>`;
    qs("btnExtLockMissing").hidden = allDone;
    qs("btnExtLockAll").hidden = !isAdmin;
    qs("btnExtLockAll").textContent = allDone ? "Re-extract anyway (Admin)" : "Re-extract everything (Admin)";
    qs("btnExtLockCancel").textContent = allDone && !isAdmin ? "OK" : "Cancel";
    qs("extLockOverlay").classList.add("active");
    return new Promise(resolve => {
      const done = (v) => {
        qs("extLockOverlay").classList.remove("active");
        ["btnExtLockMissing", "btnExtLockAll", "btnExtLockCancel", "btnExtLockClose"].forEach(id => { qs(id).onclick = null; });
        resolve(v);
      };
      qs("btnExtLockMissing").onclick = () => done("missing");
      qs("btnExtLockAll").onclick = () => done("all");
      qs("btnExtLockCancel").onclick = () => done("cancel");
      qs("btnExtLockClose").onclick = () => done("cancel");
    });
  }

  // Shared by both "Queue extraction" (fresh, from the form) and "Resume"
  // (reconstructed from a persisted pendingJob, no form re-entry needed).
  function queueExtractionJob(conn, resolution, stationIds, startDate, endDate, opts = {}) {
    const brand = BRANDS[conn.brand];

    // Created immediately so it shows up in the Jobs list right away, even
    // if it has to wait its turn behind another job that's already running.
    const jobRow = document.createElement("div");
    jobRow.className = "job-row";
    jobRow.innerHTML = `<div class="job-title">${escapeHtml(conn.companyName)} · ${resolution} · ${startDate} → ${endDate}${opts.skipPoints?.size ? ` <span style="color:var(--muted);font-weight:400;">· ${opts.skipPoints.size} already-extracted ${resolution === "Monthly" ? "month" : "day"}(s) skipped</span>` : ""}</div>
      <div class="job-bar"><div class="job-bar-fill"></div></div>
      <div class="job-status">${queueRunning || extractionQueue.length ? "Waiting for other extraction(s) to finish…" : "Starting…"}</div>`;
    qs("jobList").prepend(jobRow);

    const job = ExtractionEngine.createJob({
      connection: conn, brand: conn.brand, resolution, startDate, endDate, stationIds,
      skipPoints: opts.skipPoints,
      onProgress: (j) => renderJobProgress(jobRow, j, startDate, endDate),
    });
    liveJobKeys.add(`${conn.id}|${resolution}`); // so a persisted "Resume" card for the same job doesn't also render

    // Remember this as unfinished right away — saved to the Sheet, not just
    // in memory — so if the tab gets closed mid-run (or it just pauses on
    // quota), the NEXT time this company's shown, a "Resume" card appears
    // instead of the info being lost.
    conn.pendingJob = conn.pendingJob || {};
    conn.pendingJob[resolution] = { stationIds, startDate, endDate };
    SheetsClient.saveConnection(conn).catch(() => {});

    const cancelBtn = document.createElement("button");
    cancelBtn.className = "btn btn-ghost job-cancel";
    cancelBtn.textContent = "Cancel";
    cancelBtn.addEventListener("click", () => {
      // Cancels immediately whether it's already running or still waiting
      // in the queue — for a queued-but-not-started job this just marks it
      // stopped so runQueue() skips its real work when its turn comes.
      ExtractionEngine.stop(job.id);
      cancelBtn.disabled = true;
      cancelBtn.textContent = "Cancelling…";
    });
    jobRow.appendChild(cancelBtn);

    enqueueExtraction(async () => {
      if (job.status === "stopped") {
        jobRow.querySelector(".job-status").textContent = "Cancelled (was still waiting in the queue)";
        cancelBtn.remove();
        return;
      }

      let auth = activeAuthByConn[conn.id];
      if (!auth) {
        try {
          auth = await brand.buildAuth(conn.credentials, ProxyClient.call);
          activeAuthByConn[conn.id] = auth;
        } catch (e) { jobRow.querySelector(".job-status").textContent = `Error: could not authenticate — ${e.message}`; return; }
      }
      const ctx = { call: ProxyClient.call, auth };

      // Snapshot so the cursor can be rolled back if the Sheet sync fails —
      // otherwise Resume would skip days whose rows never got saved.
      const cursorBefore = JSON.parse(JSON.stringify(conn.cursor || {}));
      let syncFailed = false;

      await ExtractionEngine.run(job.id, ctx);

      // "error" included: rows fetched before the error are valid and the
      // cursor has already moved past them, so they must be saved too.
      if (["done", "paused", "stopped", "error"].includes(job.status) && job.rowsCollected.length) {
        try {
          const utcOffset = conn.templateSettings?.utcOffset ?? 8;
          await SheetsClient.appendReadings(job.rowsCollected.map(r => ({
            timestamp: formatReadableTimestamp(r, conn.brand, utcOffset), company: conn.companyName, brand: brand.label,
            stationId: r.stationId, stationName: (conn.stations.find(s => s.id === r.stationId) || {}).name || r.stationId,
            resolution, kwh: r.kwh,
          })));
          jobRow.querySelector(".job-status").textContent += " · Synced to Google Sheet";
        } catch (e) {
          syncFailed = true;
          jobRow.querySelector(".job-status").textContent += ` · Sheet sync failed (${e.message}) — progress not saved, this range will be fetched again on the next run`;
        }
      }
      // No-data runs roll the cursor back too, so a later retry re-fetches the range.
      conn.cursor = (syncFailed || job.noData) ? cursorBefore : job.connection.cursor;
      job.connection.cursor = conn.cursor;
      if (job.status === "done" && !syncFailed) {
        delete conn.pendingJob[resolution]; // fully caught up — nothing left to resume
      }
      await SheetsClient.saveConnection(conn).catch(() => {});
      Audit.log("Data extraction", conn.companyName,
        `${resolution} · ${startDate} → ${endDate} · ${stationIds.length} station(s) · Status: ${job.noData ? "FAILED (no data returned)" : job.status} · ${job.rowsCollected.length} row(s)`
        + (syncFailed ? " · Sheet sync FAILED (cursor not advanced)" : ""));
      job._downloadRows = job.rowsCollected;
      jobRow._job = job;
    });
  }

  // Companies with a saved pendingJob (paused/cancelled/tab-closed in a
  // previous session) get a "Resume" card here — same Jobs list, no form
  // re-entry needed. Skips anything already shown live this session.
  const liveJobKeys = new Set();

  // Tracks every currently-rendered "Resume" card's action, so "Resume all"
  // can trigger them in one click instead of clicking each individually.
  const pendingResumeActions = [];

  function renderPersistedPendingJobs() {
    for (const conn of connections) {
      if (!conn.pendingJob) continue;
      for (const [resolution, pending] of Object.entries(conn.pendingJob)) {
        const key = `${conn.id}|${resolution}`;
        if (liveJobKeys.has(key)) continue;
        liveJobKeys.add(key);

        // Resume from the day/month AFTER the last one fetched (resuming AT the
        // cursor re-fetched it — the source of the duplicate boundary days).
        // A cursor from before this job's start (left over from an older run)
        // is ignored so the job's own start date is honoured.
        const cursor = conn.cursor?.[resolution];
        const effectiveStart = cursor && cursor >= pending.startDate
          ? ExtractionEngine.nextStartAfter(resolution, cursor)
          : pending.startDate;
        if (effectiveStart > pending.endDate) {
          delete conn.pendingJob[resolution]; // everything in range was already fetched
          SheetsClient.saveConnection(conn).catch(() => {});
          continue;
        }
        const jobRow = document.createElement("div");
        jobRow.className = "job-row";
        const prog = rangeProgress(resolution, pending.startDate, pending.endDate, cursor);
        jobRow.innerHTML = `<div class="job-title">${escapeHtml(conn.companyName)} · ${resolution} · ${pending.startDate} → ${pending.endDate}</div>
          <div class="job-bar"><div class="job-bar-fill" style="width:${prog.pct}%"></div></div>
          <div class="job-status">${prog.hasData
            ? `<strong>Extracted up to ${escapeHtml(cursor)}</strong> · ${prog.done} of ${prog.total} ${prog.unit}(s) (${prog.pct}%) · paused — resumes from ${escapeHtml(effectiveStart)}.`
            : `Nothing extracted yet for this range — will start from ${escapeHtml(effectiveStart)}.`}</div>`;
        const resumeThis = () => {
          const idx = pendingResumeActions.indexOf(resumeThis);
          if (idx !== -1) pendingResumeActions.splice(idx, 1);
          qs("btnResumeAll").hidden = pendingResumeActions.length === 0;
          jobRow.remove();
          queueExtractionJob(conn, resolution, pending.stationIds, effectiveStart, pending.endDate);
        };
        const resumeBtn = document.createElement("button");
        resumeBtn.className = "btn btn-primary";
        resumeBtn.textContent = "Resume";
        resumeBtn.addEventListener("click", resumeThis);
        jobRow.appendChild(resumeBtn);

        // Cancel: discard this unfinished job for good. Already-saved Readings
        // are untouched; only the saved "resume" record (conn.pendingJob) is removed.
        const cancelPendingBtn = document.createElement("button");
        cancelPendingBtn.className = "btn btn-ghost";
        cancelPendingBtn.textContent = "Cancel";
        cancelPendingBtn.addEventListener("click", async () => {
          if (!confirm(`Discard the unfinished ${resolution} extraction for ${conn.companyName} (${pending.startDate} → ${pending.endDate})? Data already saved to the Readings tab is kept.`)) return;
          const idx = pendingResumeActions.indexOf(resumeThis);
          if (idx !== -1) pendingResumeActions.splice(idx, 1);
          qs("btnResumeAll").hidden = pendingResumeActions.length === 0;
          jobRow.remove();
          delete conn.pendingJob[resolution];
          try {
            await SheetsClient.saveConnection(conn);
          } catch (e) {
            alert(`Removed here, but couldn't save to the Sheet (${e.message}). It may reappear on reload — try Cancel again.`);
          }
          Audit.log("Extraction job cancelled", conn.companyName,
            `${resolution} · ${pending.startDate} → ${pending.endDate} · had fetched up to ${cursor || "nothing"}`);
        });
        jobRow.appendChild(cancelPendingBtn);

        qs("jobList").appendChild(jobRow);
        pendingResumeActions.push(resumeThis);
      }
    }
    qs("btnResumeAll").hidden = pendingResumeActions.length === 0;
  }

  function handleResumeAll() {
    // Snapshot first — each resumeThis() call removes its own row and enqueues
    // a real job, which shouldn't affect the ones still waiting to be triggered.
    const actions = pendingResumeActions.splice(0, pendingResumeActions.length);
    actions.forEach(fn => fn());
    qs("btnResumeAll").hidden = true;
  }

  // Progress of a date range, measured by the cursor (the last day / month
  // already fetched) — so it can be rebuilt from the saved connection after a
  // refresh. Monthly counts months; Hourly / Daily count days.
  function rangeProgress(resolution, startDate, endDate, cursor) {
    const monthly = resolution === "Monthly";
    const idx = (iso) => {
      const [y, m, d] = String(iso).slice(0, 10).split("-").map(Number);
      return monthly ? y * 12 + (m - 1) : Math.round(Date.UTC(y, m - 1, d) / 86400000);
    };
    const total = Math.max(1, idx(endDate) - idx(startDate) + 1);
    const hasData = !!cursor && cursor >= startDate;
    const done = hasData ? Math.min(total, Math.max(0, idx(cursor) - idx(startDate) + 1)) : 0;
    return { total, done, hasData, unit: monthly ? "month" : "day", pct: Math.round((done / total) * 100) };
  }

  function renderJobProgress(jobRow, job, startDate, endDate) {
    const cursor = job.connection?.cursor?.[job.resolution];
    const prog = rangeProgress(job.resolution, startDate, endDate, cursor);
    let pct = prog.pct;
    if (!prog.hasData) { // no cursor yet — fall back to the call count
      const total = Math.max(1, (new Date(endDate) - new Date(startDate)) / 86400000 + 1);
      pct = Math.min(100, Math.round((job.callsMadeToday / total) * 100));
    }
    jobRow.querySelector(".job-bar-fill").style.width = `${pct}%`;
    let statusText = `${job.rowsCollected.length} rows · ${job.status}`;
    if (prog.hasData) statusText += ` · extracted up to ${cursor} (${prog.done} of ${prog.total} ${prog.unit}s)`;
    if (job.status === "paused" && job.pausedReason === "quota") statusText += " (daily quota reached — resumes tomorrow / next run)";
    if (job.status === "stopped") statusText = `${job.rowsCollected.length} rows · Cancelled`;
    if (job.status === "error") {
      statusText = job.noData ? job.error : `Error: ${job.error}`;
      if (job.noData) jobRow.querySelector(".job-bar-fill").style.width = "0%";
    }
    jobRow.querySelector(".job-status").textContent = statusText;
    jobRow.querySelector(".job-status").style.color = job.status === "error" ? "var(--err)" : "";

    if (job.status !== "running" && job.status !== "queued") {
      const cancelBtn = jobRow.querySelector(".job-cancel");
      if (cancelBtn) cancelBtn.remove();
    }
    // Download Excel is offered only once the job has fully finished — never for a
    // paused (quota), cancelled or failed run, whose file would hold a partial range.
    if (job.status !== "done") jobRow.querySelector(".job-download")?.remove();
    if (job.status === "done" && job.rowsCollected.length && !jobRow.querySelector(".job-download")) {
      const dl = document.createElement("button");
      dl.className = "btn btn-ghost job-download";
      dl.textContent = "Download Excel";
      dl.addEventListener("click", () => { if (job.status === "done") downloadRowsAsExcel(job); });
      jobRow.appendChild(dl);
    }
  }

  // Raw readings for this one job — always one row per station per timestamp,
  // never combined, even for stations sharing an AGG ID. (Each station is
  // fetched and stored separately; combining only happens on the Export tab.)
  // The AGG ID column is there so the rows can still be filtered by facility.
  // For Template 1/2, use the Export tab, which reads accumulated Readings for
  // any date range rather than just this one job's in-memory rows.
  function downloadRowsAsExcel(job) {
    const conn = connections.find(c => c.id === job.connection.id) || job.connection; // latest AGG IDs
    const settings = conn.templateSettings || {};
    const utcOffset = settings.utcOffset ?? 8;
    const names = stationNameMap(conn);
    const rows = job.rowsCollected.map(r => ({
      Timestamp: formatReadableTimestamp(r, job.brand, utcOffset),
      "AGG ID": TemplateExport.facilityKeyFor(r.stationId, settings),
      Station: names[r.stationId] || r.stationId,
      Resolution: job.resolution,
      kWh: r.kwh,
    })).sort((x, y) => x["AGG ID"].localeCompare(y["AGG ID"]) || x.Station.localeCompare(y.Station)
      || String(x.Timestamp).localeCompare(String(y.Timestamp)));
    Audit.log("Download raw extraction", conn.companyName, `${job.resolution} · ${job.startDate} → ${job.endDate} · ${rows.length} row(s), per station`);
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, job.resolution);
    XLSX.writeFile(wb, `${conn.companyName}_${job.resolution}_${job.startDate}_${job.endDate}_raw.xlsx`);
  }

  /* ---------------------------- settings password lock ---------------------------- */
  // NOTE: this is a UI lock only. The check runs in the browser, so anyone who
  // opens DevTools can get past it — it stops casual/accidental changes, not a
  // determined user. Only the SHA-256 of the password is stored here.
  const SETTINGS_PASSWORD_SHA256 = "03ac674216f3e15c761ee1a5e255f067953623c8b388b4459e13f978d7c846f4";

  function openSettingsLock() {
    qs("settingsPasswordInput").value = "";
    qs("settingsLockError").textContent = "";
    qs("settingsLockOverlay").classList.add("active");
    setTimeout(() => qs("settingsPasswordInput").focus(), 30);
  }
  function closeSettingsLock() { qs("settingsLockOverlay").classList.remove("active"); }

  function handleSettingsUnlock() {
    const pw = qs("settingsPasswordInput").value;
    if (CryptoJS.SHA256(pw).toString() === SETTINGS_PASSWORD_SHA256) {
      settingsUnlocked = true;
      closeSettingsLock();
      Audit.log("Settings unlocked", "", "");
      showView("settings");
    } else {
      qs("settingsLockError").textContent = "Incorrect password.";
      qs("settingsPasswordInput").select();
      Audit.log("Settings unlock FAILED", "", "Wrong password entered");
    }
  }

  /* ---------------------------- audit log ---------------------------- */
  // Every entry goes to the Google Sheet's "Audit" tab via the proxy. If the
  // proxy can't take it (offline, or its appendAudit action isn't deployed
  // yet), the entry is kept in this browser and re-sent with the next one —
  // so nothing is lost, but it's only visible here until it syncs.
  const Audit = (() => {
    const PENDING_KEY = "slc.auditPending";
    const loadPending = () => { try { return JSON.parse(localStorage.getItem(PENDING_KEY) || "[]"); } catch { return []; } };
    const savePending = (arr) => { try { localStorage.setItem(PENDING_KEY, JSON.stringify(arr.slice(-2000))); } catch {} };
    let flushing = false;

    async function flush() {
      if (flushing) return;
      const pending = loadPending();
      if (!pending.length) return;
      flushing = true;
      try {
        await SheetsClient.appendAudit(pending);
        const now = loadPending();
        savePending(now.slice(pending.length)); // keep anything logged while we were sending
      } catch { flushing = false; return; /* stays pending; retried on the next log() */ }
      flushing = false;
      if (loadPending().length) return flush(); // entries logged mid-send go out right away
    }

    function log(action, company, details) {
      const entry = {
        timestamp: new Date().toISOString(),
        user: currentEmail || "(not signed in)",
        role: currentRole || "",
        action, company: company || "", details: details || "",
      };
      savePending([...loadPending(), entry]);
      flush();
    }
    return { log, flush, loadPending };
  })();

  let auditEntries = [];
  let auditSource = "";

  async function loadAuditLog() {
    qs("auditStatus").textContent = "Loading…";
    await Audit.flush();
    const pending = Audit.loadPending().map(e => ({ ...e, _pending: true }));
    try {
      const res = await SheetsClient.listAudit();
      const rows = Array.isArray(res) ? res : (res.rows || res.entries || []);
      auditEntries = [...rows, ...pending];
      auditSource = pending.length ? `${pending.length} entr${pending.length === 1 ? "y" : "ies"} not yet synced to the Sheet (shown with ⏳).` : "";
    } catch (e) {
      auditEntries = pending;
      auditSource = `Could not read the Audit tab from the Sheet (${e.message}). Showing only entries stored in this browser.`;
    }
    auditEntries.sort((a, b) => String(b.timestamp).localeCompare(String(a.timestamp)));
    const actions = [...new Set(auditEntries.map(e => e.action))].sort();
    const sel = qs("auditFilterAction"), keep = sel.value;
    sel.innerHTML = `<option value="">All actions</option>` + actions.map(a => `<option>${escapeHtml(a)}</option>`).join("");
    sel.value = actions.includes(keep) ? keep : "";
    const users = [...new Set(auditEntries.map(e => e.user))].sort();
    const usel = qs("auditFilterUser"), ukeep = usel.value;
    usel.innerHTML = `<option value="">All users</option>` + users.map(u => `<option>${escapeHtml(u)}</option>`).join("");
    usel.value = users.includes(ukeep) ? ukeep : "";
    renderAuditTable();
  }

  function filteredAuditEntries() {
    const u = qs("auditFilterUser").value, a = qs("auditFilterAction").value;
    const t = qs("auditFilterText").value.trim().toLowerCase();
    return auditEntries.filter(e => (!u || e.user === u) && (!a || e.action === a)
      && (!t || `${e.company} ${e.details}`.toLowerCase().includes(t)));
  }

  function fmtAuditTime(ts) {
    const d = new Date(ts);
    if (isNaN(d)) return String(ts);
    const p = n => String(n).padStart(2, "0");
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
  }

  function renderAuditTable() {
    const list = filteredAuditEntries();
    qs("auditStatus").textContent = `${list.length} of ${auditEntries.length} entr${auditEntries.length === 1 ? "y" : "ies"}. ${auditSource}`;
    const table = qs("auditTable");
    if (!list.length) { table.innerHTML = `<tbody><tr><td class="field-help">No audit entries match.</td></tr></tbody>`; return; }
    table.innerHTML = `<thead><tr><th>Time (your local)</th><th>User</th><th>Action</th><th>Company</th><th>Details</th></tr></thead><tbody>` +
      list.slice(0, 1000).map(e => `<tr>
        <td style="white-space:nowrap;">${e._pending ? "⏳ " : ""}${escapeHtml(fmtAuditTime(e.timestamp))}</td>
        <td>${escapeHtml(e.user)}${e.role ? `<div class="field-help" style="margin-top:0;">${escapeHtml(e.role)}</div>` : ""}</td>
        <td><span class="audit-action" data-kind="${escapeHtml(auditKind(e.action))}">${escapeHtml(e.action)}</span></td>
        <td>${escapeHtml(e.company)}</td>
        <td style="color:var(--muted);">${escapeHtml(e.details)}</td></tr>`).join("") + `</tbody>`;
  }

  function auditKind(action) {
    const a = String(action).toLowerCase();
    if (a.includes("failed") || a.includes("remove")) return "danger";
    if (a.includes("import")) return "import";
    if (a.includes("settings")) return "settings";
    if (a.includes("extraction")) return "extract";
    if (a.includes("export") || a.includes("download")) return "export";
    if (a.includes("compar")) return "compare";
    if (a.includes("company")) return "company";
    return "other";
  }

  function downloadAuditLog() {
    const list = filteredAuditEntries();
    Audit.log("Download audit log", "", `${list.length} entr${list.length === 1 ? "y" : "ies"}`);
    const ws = XLSX.utils.aoa_to_sheet([["Timestamp", "User", "Role", "Action", "Company", "Details"],
      ...list.map(e => [fmtAuditTime(e.timestamp), e.user, e.role, e.action, e.company, e.details])]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Audit");
    XLSX.writeFile(wb, `SolarLink_AuditLog_${new Date().toISOString().slice(0, 10)}.xlsx`);
  }

  function escapeHtml(s) { return String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])); }

  // FusionSolar's raw timestamp is an epoch number (e.g. 1782835200000) —
  // fine for calculation, unreadable if written straight into the Sheet.
  // SolarEdge's is already a readable local-time string from their API.
  // This makes both consistent: a plain "YYYY-MM-DD HH:MM:SS" local string,
  // reusing the exact same brand-aware wall-clock logic already verified
  // correct in Template exports.
  // Rows are written to the Sheet with a readable "YYYY-MM-DD HH:MM:SS"
  // local-time timestamp (see formatReadableTimestamp). But
  // TemplateExport.wallClockFromRow expects each brand's RAW API timestamp —
  // for FusionSolar that's an epoch number — so for readable-string rows it
  // returns null and every row gets silently dropped from Export/Compare.
  // This converts readable rows back into a form wallClockFromRow accepts,
  // and verifies the round-trip so no row is ever shifted by the wrong offset.
  // Same rule as the proxy's listReadings: one row per (Resolution,
  // StationId, Timestamp), newest RunAt wins. Duplicates come from backfill
  // chunks resuming on the day the previous chunk ended, and from re-running
  // an extraction — left in, they're double-counted by Compare and Export.
  // Harmless no-op once the updated proxy is deployed (it already de-dupes).
  function dedupeReadings(readings) {
    const newest = new Map();
    for (const r of readings || []) {
      const key = `${r.resolution}\u0001${r.stationId}\u0001${String(r.timestamp).trim()}`;
      const prev = newest.get(key);
      if (!prev || String(r.runAt || "") >= String(prev.runAt || "")) newest.set(key, r);
    }
    return [...newest.values()];
  }

  function normalizeReadingsForTemplates(readings, brandKey, utcOffset) {
    const off = utcOffset ?? 8;
    // A wall-clock result only counts if every field is a real number AND it
    // lands on the same date/hour as the readable string. (A NaN-filled object
    // is truthy, so a plain truthiness check would wrongly accept it.)
    const matches = (wc, p) => !!wc && [wc.y, wc.mo, wc.d, wc.H].every(Number.isFinite)
      && (!p || (wc.y === p.y && wc.mo === p.mo && wc.d === p.d && wc.H === p.H));
    return readings.map(r => {
      const row = { ...r, readableTimestamp: r.readableTimestamp ?? r.timestamp, kwh: r.kwh === "" || r.kwh == null ? r.kwh : Number(r.kwh) };
      const m = String(r.timestamp).trim().match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})(?::(\d{2}))?/);
      if (!m) return matches(safeWallClock(row, brandKey, off)) ? row : row; // old epoch rows etc. — leave as-is
      const [y, mo, d, H, Mi, S] = [m[1], m[2], m[3], m[4], m[5], m[6] || "0"].map(Number);
      const parsed = { y, mo, d, H };
      if (matches(safeWallClock(row, brandKey, off), parsed)) return row; // e.g. SolarEdge: string is native
      const epoch = Date.UTC(y, mo - 1, d, H, Mi, S) - off * 3600000; // local wall clock -> UTC epoch
      for (const candidate of [epoch, String(epoch), Math.floor(epoch / 1000)]) {
        const test = { ...row, timestamp: candidate, collectTime: candidate };
        if (matches(safeWallClock(test, brandKey, off), parsed)) return test;
      }
      return row;
    });
  }

  function safeWallClock(row, brandKey, off) {
    try { return TemplateExport.wallClockFromRow(row, brandKey, off); } catch { return null; }
  }

  // Shown in the status line only when rows exist but none land in range,
  // so the cause is visible on screen instead of a bare "0 in range".
  function exportDiagnostic(readings, resolution, brandKey, off, startDate, endDate) {
    const same = readings.filter(r => String(r.resolution).trim() === resolution);
    if (!same.length) {
      const seen = [...new Set(readings.map(r => JSON.stringify(r.resolution)))].slice(0, 5).join(", ");
      return ` No rows with resolution "${resolution}" — values seen: ${seen || "none"}.`;
    }
    const s = same[0];
    const wc = safeWallClock(s, brandKey, off);
    return ` Range ${startDate} → ${endDate}. Sample row timestamp ${JSON.stringify(s.timestamp)} (${typeof s.timestamp})`
      + ` parsed as ${wc ? JSON.stringify({ y: wc.y, mo: wc.mo, d: wc.d, H: wc.H }) : "null"}.`;
  }

  function formatReadableTimestamp(row, brandKey, utcOffset) {
    const wc = TemplateExport.wallClockFromRow(row, brandKey, utcOffset ?? 8);
    if (!wc) return String(row.timestamp);
    const pad = n => String(n).padStart(2, "0");
    return `${wc.y}-${pad(wc.mo)}-${pad(wc.d)} ${pad(wc.H)}:${pad(wc.Mi)}:${pad(wc.S)}`;
  }


  return { boot };
})();

window.addEventListener("DOMContentLoaded", App.boot);

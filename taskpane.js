// ─── CONFIG ───────────────────────────────────────────────────────────────────
const MSAL_CONFIG = {
  auth: {
    clientId: "8e5155fb-6221-4508-97ea-3661438c6688",
    authority: "https://login.microsoftonline.com/f374c024-71c2-48b6-8420-076fff97327c",
    redirectUri: "https://smartias.github.io/setty-pms-addin/taskpane.html",
  },
  // Persist login across taskpane reloads while users open different emails.
  cache: { cacheLocation: "localStorage" }
};
const GRAPH_SCOPES = [
  "User.Read",
  "Mail.Read",
  "Calendars.ReadWrite.Shared",
  "Notes.ReadWrite",      // needed for OneNote page creation — no admin consent required
  // Files.ReadWrite.All removed 2026-08-04: it was never admin-consented for this app,
  // so requesting it at sign-in walled the ENTIRE add-in behind "Approval required"
  // (tenant has user self-consent disabled). Every other scope here is already consented.
  // Save-to-SharePoint (doSaveToSharePoint) will 403 until it is re-wired to the narrow
  // Sites.Selected scope (single-site grant on NYCProjects) — the least-privilege
  // replacement that avoids the firm-wide "all files" grant IT is uncomfortable with.
  // Sites.Read.All removed — site and drive IDs are hardcoded below (no admin consent needed)
];
// Scopes requested ON-DEMAND only — kept out of the default sign-in flow so
// users don't see a longer consent dialog at first run. First use of the
// associated feature triggers a one-time per-user consent popup; afterwards
// the token is cached silently like any other Graph token.
const CHANNEL_MESSAGE_SCOPES = ["ChannelMessage.Send"];
// On-demand too: reading a mailbox that's been shared/delegated to the signed-in
// user (e.g. a departed colleague's) needs Mail.Read.Shared. Kept out of the
// default sign-in so the consent popup only appears the first time someone
// actually scans another person's mailbox.
const SHARED_MAIL_SCOPES = ["Mail.Read.Shared"];
const TEAMS_TEAM_ID   = "a4c48361-7991-43db-af83-4c854918a760";
const TEAMS_TENANT_ID = "f374c024-71c2-48b6-8420-076fff97327c";
const SUPABASE_URL  = "https://khxmgjilwhdguuepbhne.supabase.co";
const SUPABASE_ANON = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6ImtoeG1namlsd2hkZ3V1ZXBiaG5lIiwicm9sZSI6ImFub24iLCJpYXQiOjE3NzMwNjg2MDYsImV4cCI6MjA4ODY0NDYwNn0.vtHt2eydU2iQ426iYOzLrqpH2WLXdRnicq-3sNfoNq8";
const PMS_PROJECT_BASE_URL = "https://smartias.github.io/setty-pms/SettyPMS.html#project:";
const PMS_DASHBOARD_URL = "https://smartias.github.io/setty-pms/SettyPMS.html#dashboard";
const PMS_ADD_SERVICES_URL = "https://smartias.github.io/setty-pms/SettyPMS.html#pendingcos";
const SP_SITE      = "setty.sharepoint.com:/sites/NYCProjects:";
const SP_LIBRARY   = "Project Document Library";
// ─── STATE ────────────────────────────────────────────────────────────────────
let msalApp = null;
// Which sign-in the pane is using (paneAuth.js): Outlook's own account when
// the host offers it, the pane's popup otherwise. msalApp is paneAuth.app.
let paneAuth = null;
let msalAccount = null;
let allProjects = [];
// pms_projects.team (NY / DC / BT) per project id — a real column on the row,
// never a key inside the project blob (the PMS keeps it that way, and save
// flows re-fetch and merge the blob). Kept beside allProjects for the same
// reason. Empty on the legacy pms_data path, so callers treat null as unknown.
let _projectTeamById = new Map();
function projectTeamOf(p) {
  const t = p && p.id ? _projectTeamById.get(p.id) : null;
  return t ? String(t).toUpperCase() : null;
}
let allClients = [];
let selectedProject = null;
// Ask-Claude URL for the CURRENT jobcard — built by renderJobcard (it already
// has the milestone/RFI snapshot in hand), consumed by the quick-links button.
let jobcardAskUrl = "";
let emailItem = null;
let emailBody = "";
let emailFrom = "";
let emailFromAddress = "";
let emailParticipants = []; // { label, displayName, emailAddress }
let currentItemKind = "message"; // message | appointment
let currentItemICalUId = "";    // iCalUId for appointments — same across all attendees' mailboxes
let currentItemRestId = "";     // Graph REST id for appointments — resolved async in compose mode
let lastAttachmentUploadStats = null;
let currentConversationId = "";
// Context generation: incremented every time loadItemContext fires (= every
// time the user clicks a different email/appointment). All in-flight async
// fetches capture the generation number at start and discard their results
// if the generation has advanced. Without this, slow Graph calls from email
// A complete after the user moved to email B and stamp module-level state
// (`currentItemICalUId`, `emailParticipants`) with values from the wrong item.
let itemContextGeneration = 0;
// Save in-flight flag — prevents double-clicks on save buttons from launching
// parallel save paths that race the version counter and produce phantom errors.
let saveInFlight = false;
// When and why the lock was taken, so a stuck save can be named and, after
// SAVE_LOCK_STALE_MS, released instead of locking the user out of every
// save until they close the pane (a hung network call or an Office callback
// that never fires keeps the awaiting function — and the lock — alive forever).
let saveInFlightSince = 0;
let saveInFlightName = "";
const SAVE_LOCK_STALE_MS = 3 * 60 * 1000;
function _takeSaveLock(name) { saveInFlight = true; saveInFlightSince = Date.now(); saveInFlightName = name || "another save"; }
function _releaseSaveLock() { saveInFlight = false; saveInFlightSince = 0; saveInFlightName = ""; }
// Gate for every save entry point. True = still busy, caller returns. A lock
// older than SAVE_LOCK_STALE_MS is treated as stuck and cleared so the new
// save can run (the stuck one, if it ever finishes, still goes through the
// version guard like any other save). After 20 s the busy message offers a
// manual reset for the user who can see it is stuck.
function saveLockBusy(statusElId) {
  if (!saveInFlight) return false;
  const ageMs = Date.now() - (saveInFlightSince || Date.now());
  const what = saveInFlightName || "another save";
  if (ageMs >= SAVE_LOCK_STALE_MS) {
    console.warn("[save-lock] " + what + " held the save lock for " + Math.round(ageMs / 1000) + "s — treating it as stuck and releasing it.");
    _releaseSaveLock();
    return false;
  }
  const ago = ageMs < 60000 ? Math.round(ageMs / 1000) + " s ago" : Math.round(ageMs / 60000) + " min ago";
  setStatus(statusElId, "info", "⏳ Still busy with " + what + " (started " + ago + "). Wait a moment and try again.");
  if (ageMs > 20000) {
    const el = document.getElementById(statusElId);
    if (el) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.textContent = "Stuck? Reset and try again";
      btn.style.cssText = "margin-left:8px;background:none;border:1px solid var(--border-strong);border-radius:6px;padding:2px 8px;font-size:11px;font-weight:600;cursor:pointer;color:var(--primary);";
      btn.onclick = () => {
        console.warn("[save-lock] user reset the save lock held by " + what + " for " + Math.round((Date.now() - saveInFlightSince) / 1000) + "s");
        _releaseSaveLock();
        setStatus(statusElId, "info", "Cleared. Click the save button again.");
      };
      el.appendChild(btn);
    }
  }
  return true;
}
// Hardcoded SharePoint IDs — eliminates Sites.Read.All (the only admin-consent scope).
// Retrieved once via https://setty.sharepoint.com/sites/NYCProjects/_api/v2.0/drives
const SP_SITE_ID_HARDCODED  = "setty.sharepoint.com,aa580464-13e9-4eb4-8ad4-ca6ff5b9e001,c97a67e8-fb1b-4a23-a29a-753a5d57d410";
const SP_DRIVE_ID_HARDCODED = "b!ZARYqukTtE6K1Mpv9bngAehneskb-yNKopp1Ol1X1BBnJPKsNGM-TaGmbGiL3ZaU";
let _spIds = { siteId: SP_SITE_ID_HARDCODED, driveId: SP_DRIVE_ID_HARDCODED };
const LAST_ACCOUNT_STORAGE_KEY = "settyPms:lastMsalAccountHomeId";
const EMAIL_PROJECT_MAP_STORAGE_KEY = "settyPms:emailProjectMap";
const EMAIL_CONVO_PROJECT_MAP_STORAGE_KEY = "settyPms:conversationProjectMap";
const TEAMS_SENT_MAP_STORAGE_KEY = "settyPms:teamsChannelSentMap";
const EMAIL_THREAD_TAGS_TABLE = "pms_email_thread_tags";
const EMAIL_WATCHLIST_TABLE = "pms_email_watchlist";
const PROJECT_EMAILS_TABLE = "pms_project_emails";
// ─── INIT ─────────────────────────────────────────────────────────────────────
Office.onReady(async (info) => {
  if (info.host !== Office.HostType.Outlook) {
    document.body.innerHTML = '<p style="color:#f87171;padding:16px;font-family:sans-serif;">This add-in only runs in Outlook.</p>';
    return;
  }
  try {
    paneAuth = await SettyPaneAuth.create(msal, MSAL_CONFIG, Office);
    msalApp = paneAuth.app;
    // In current Outlook this is the account Outlook itself is signed in with,
    // handed over without a prompt; elsewhere, the account saved by the popup.
    msalAccount = await SettyPaneAuth.restore(paneAuth, GRAPH_SCOPES, localStorage.getItem(LAST_ACCOUNT_STORAGE_KEY));
    if (msalAccount) {
      msalApp.setActiveAccount(msalAccount);
      await onSignedIn();
      // Surface the response watchlist once projects are loaded.
      void renderResponseWatchlist();
      scheduleAttachmentNameBackfill();
      const sweepBlock = document.getElementById("sweepBlock");
      if (sweepBlock) sweepBlock.style.display = "block";
    } else {
      showView("signInView");
    }
    setupEventListeners();
    applyComposeModeUiGuard();
    // When the task pane is pinned, Office swaps mailbox.item silently as the user
    // clicks different emails. ItemChanged fires each time — reload the pane context.
    // The compose-mode guard re-runs here too because Reply/Forward swaps the item
    // from a Read-mode message to an Edit-mode draft.
    Office.context.mailbox.addHandlerAsync(
      Office.EventType.ItemChanged,
      // ItemChanged only ever fires while the pane is pinned, so the first one
      // we receive doubles as proof the user found the pin — hide the hint.
      // Signed-out guard: without it, a pinned-but-signed-out user landed on a
      // non-functional main view with no sign-in button.
      () => {
        markPanePinned();
        applyComposeModeUiGuard();
        if (!msalAccount) { showView("signInView"); return; }
        showView("mainView");
        loadItemContext();
        void checkForPaneUpdate();
        void logSentReturns();
      }
    );
    loadItemContext();
    void checkForPaneUpdate();
  } catch (e) {
    // Show something rather than a black screen if init fails
    showView("signInView");
    setStatus("signInStatus", "error", "Startup error: " + e.message);
  }
});
// In Compose mode (the user hit Reply / Forward / New) the email isn't sent
// yet, so the file-to-SharePoint / log-as-note / log-as-RFI / etc. flows
// don't apply. Hide everything except the project picker (still useful as
// context) and the Quick Text + Templates section (the only Compose-relevant
// feature). Detection: in Compose mode `mailbox.item.to` is a Recipients
// object with setAsync(); in Read mode it's an array of EmailAddressDetails.
function isComposeMode() {
  try {
    const item = Office.context.mailbox && Office.context.mailbox.item;
    return !!(item && item.to && typeof item.to.setAsync === "function");
  } catch { return false; }
}
// Hide the "Log as RFI" + "Log as Submittal" buttons on the main view when the
// selected project's status is not "In Construction Administration" — RFIs and
// submittals are only a CA-phase activity, so showing the entry points during
// other phases (Proposal, In Progress, Completed, etc.) just clutters the UI
// and invites mis-filing.
//
// Note: this only hides the buttons that LAUNCH those flows. The flows
// themselves (rfiView, subView) remain in the DOM and continue to work if
// reached — guarding the entry points is sufficient for the user-facing goal.
function applyConstructionAdminGuard() {
  const inCA = selectedProject?.status === "In Construction Administration";
  // If no project is selected, show the buttons by default (so users see the
  // moreActions row's full menu after picking a project). Without this, an
  // empty selection would also hide them, which is more aggressive than asked.
  const shouldHide = !!selectedProject && !inCA;
  const ids = ["logRfiBtn", "logSubBtn"];
  for (const id of ids) {
    const el = document.getElementById(id);
    if (el) el.style.display = shouldHide ? "none" : "";
  }
}

function applyComposeModeUiGuard() {
  const compose = isComposeMode();
  document.body.classList.toggle("compose-mode", compose);
  // Hide in Compose: there's no sent email yet to file or log.
  // NOTE: saveRecordBtn ("Save to Project") is deliberately NOT in this list — it's
  // retired (auto-file on tag covers the record) and stays hidden via its inline
  // display:none. Listing it here would reset display="" in read mode and un-hide it,
  // since nothing else re-applies its visibility afterward.
  const hiddenInCompose = [
    "saveSpBtn", "saveConfirmation",
    "logNoteBtn", "sendToTeamsBtn", "newActionItemBtn",
    "moreActions", "oneNoteLinkBanner",
    "dateSuggestionBlock",
    // Top-level now (no longer inside moreActions) — keep the old compose-
    // hidden behavior. NOTE: in read mode this guard resets display to "";
    // updatePeopleButtonBadge runs after and applies the real visibility.
    "addParticipantBtn",
    "accoladeBlock",
  ];
  // Hide in Read: templates only make sense while composing a reply.
  const hiddenInRead = ["quickTemplatesSection"];
  for (const id of hiddenInCompose) {
    const el = document.getElementById(id);
    if (el) el.style.display = compose ? "none" : "";
  }
  for (const id of hiddenInRead) {
    const el = document.getElementById(id);
    if (el) el.style.display = compose ? "" : "none";
  }
  // Save-row + caption sit in divs without ids — find via class.
  const saveRow = document.querySelector(".save-row");
  const saveRowCaption = document.querySelector(".save-row-caption");
  if (saveRow)        saveRow.style.display        = compose ? "none" : "";
  if (saveRowCaption) saveRowCaption.style.display = compose ? "none" : "";
  renderPendingReturnPdf();
}
// ── Pin hint banner ──────────────────────────────────────────────────────────
// The pane is far more useful pinned (it follows the user from email to email),
// but the pin icon Outlook renders in the pane chrome is tiny and most users
// never notice it. The banner stays up until either (a) the user dismisses it,
// or (b) an ItemChanged event proves they pinned — whichever comes first.
function markPanePinned() {
  try { localStorage.setItem("setty_addin_pin_seen", "1"); } catch (e) {}
  const b = document.getElementById("pinHintBanner");
  if (b) b.style.display = "none";
}
function initPinHintBanner() {
  const b = document.getElementById("pinHintBanner");
  if (!b) return;
  let hidden = false;
  try {
    hidden = !!(localStorage.getItem("setty_addin_pin_seen") || localStorage.getItem("setty_addin_pin_dismissed"));
  } catch (e) {}
  if (hidden) return;
  b.style.display = "flex";
  const x = document.getElementById("pinHintDismiss");
  if (x) x.onclick = () => {
    try { localStorage.setItem("setty_addin_pin_dismissed", "1"); } catch (e) {}
    b.style.display = "none";
  };
}
function setupEventListeners() {
  document.getElementById("signInBtn").onclick     = doSignIn;
  document.getElementById("signOutBtn").onclick    = doSignOut;
  const wlRefresh = document.getElementById("responseWatchlistRefresh");
  if (wlRefresh) wlRefresh.onclick = () => { void renderResponseWatchlist(); };
  const sweepFileBtn = document.getElementById("sweepFileBtn");
  if (sweepFileBtn) sweepFileBtn.onclick = () => { void sweepRunAndFile(true); };
  const sweepRunAllBtn = document.getElementById("sweepRunAllBtn");
  if (sweepRunAllBtn) sweepRunAllBtn.onclick = () => { void sweepAutoRunToEnd(); };
  const sweepStopBtn = document.getElementById("sweepStopBtn");
  if (sweepStopBtn) sweepStopBtn.onclick = () => {
    _sweepAutoStop = true;
    const s = document.getElementById("sweepStatus");
    if (s) s.textContent += "  ·  ⏹ stopping after this page…";
  };
  const sweepClearBtn = document.getElementById("sweepClearBtn");
  if (sweepClearBtn) sweepClearBtn.onclick = () => sweepClearResults();
  const sweepMoreBtn = document.getElementById("sweepMoreBtn");
  if (sweepMoreBtn) sweepMoreBtn.onclick = () => { void sweepRunAndFile(false); };
  // A previous session's review queue may be waiting in localStorage — offer a resume.
  sweepCheckStoredReview();
  wireAccoladeForm();
  document.getElementById("saveSpBtn").onclick     = doSaveToSharePoint;
  document.getElementById("saveRecordBtn").onclick = doSaveToProjectRecordOnly;
  const linkArtifactBtn = document.getElementById("linkArtifactBtn");
  if (linkArtifactBtn) linkArtifactBtn.onclick = () => { void linkSelectedArtifactFromMain(); };
  // Pin hint banner — show unless previously dismissed or pinning was detected.
  initPinHintBanner();
  // Version footer — took over the old main-view logo's jobs (hover tooltip +
  // easter egg) when the red header was removed to save vertical space.
  const versionFooter = document.getElementById("versionFooter");
  if (versionFooter) versionFooter.textContent = "v" + (window.__appVersion || "");
  // 5-click easter egg — reveals the cornerstone card. Counter resets after
  // 3 seconds idle so a curious user has time to discover the pattern but
  // doesn't accidentally trigger it across casual clicks.
  // Bound to the signInView logo AND the mainView version footer (the
  // mainView header-logo no longer exists). Counter is shared across both.
  let _logoClickCount = 0;
  let _logoClickTimer = null;
  document.querySelectorAll(".header-logo, #versionFooter").forEach(logoEl => {
    logoEl.title = "v" + (window.__appVersion || "");
    logoEl.onclick = () => {
      _logoClickCount++;
      clearTimeout(_logoClickTimer);
      if (_logoClickCount >= 5) {
        _logoClickCount = 0;
        const overlay = document.getElementById("creditsOverlay");
        if (overlay) overlay.classList.add("show");
        loadConfetti().then(ok => {
          if (!ok || typeof confetti !== "function") return;
          confetti({ particleCount: 40, spread: 60, origin: { y: 0.5 }, scalar: 0.7, ...(getSeasonalConfettiOpts() || {}) });
        });
        return;
      }
      _logoClickTimer = setTimeout(() => { _logoClickCount = 0; }, 3000);
    };
  });
  const credits = document.getElementById("creditsOverlay");
  if (credits) credits.onclick = () => credits.classList.remove("show");
  // Hint banner link — single entry point for "open project in PMS" so the
  // URL/permissions logic stays in one place (openSelectedProjectInPms).
  const spHintLink = document.getElementById("spFolderHintLink");
  if (spHintLink) spHintLink.onclick = (e) => { e.preventDefault(); openSelectedProjectInPms(); };
  document.getElementById("logNoteBtn").onclick    = () => { resetNoteView(); showView("noteView"); };
  // Show the "Staff on site visit" field only when the Site Visit category is picked.
  document.getElementById("noteCategory").onchange = toggleSiteVisitStaffField;
  // Manual "pull latest from PMS" — new projects / schedule edits made elsewhere
  // don't appear mid-session otherwise (project data is loaded once at open).
  document.getElementById("refreshProjectsBtn").onclick = () => refreshProjectData();
  document.getElementById("sendToTeamsBtn").onclick = sendToTeamsChannel;
  document.getElementById("joinTeamBtn").onclick = joinProjectTeam;
  document.getElementById("openFollowupsBtn").onclick = openFollowupsView;
  document.getElementById("followupsBack").onclick = () => showView("mainView");
  document.getElementById("fuTrackBtn").onclick = fuTrackCurrentEmail;
  document.getElementById("fuSyncBtn").onclick = () => fuSyncFlagged(true);
  document.getElementById("fuReloadBtn").onclick = () => fuLoadAndRender();
  document.getElementById("fuKind").onchange = fuKindChanged;
  document.getElementById("newActionItemBtn").onclick = () => { prefillActionItem(); showView("actionItemView"); };
  document.getElementById("logRfiBtn").onclick       = () => { const n = goToCaLogProject(); prefillRfi(); showView("rfiView"); if (n) setStatus("rfiStatus", "info", n); };
  document.getElementById("logSubBtn").onclick       = () => { const n = goToCaLogProject(); prefillSub(); showView("subView"); if (n) setStatus("subStatus", "info", n); };
  document.getElementById("noteBack").onclick    = () => showView("mainView");
  document.getElementById("actionItemBack").onclick = () => showView("mainView");
  { const g = id => document.getElementById(id);
    if (g("newOpportunityBtn")) g("newOpportunityBtn").onclick = openNewOpportunity;
    if (g("newOppBack")) g("newOppBack").onclick = () => showView("mainView");
    if (g("newOppDoneBtn")) g("newOppDoneBtn").onclick = () => showView("mainView");
    if (g("newOppGoBtn")) g("newOppGoBtn").onclick = () => { void runNewOpportunity(); };
    if (g("newOppName")) g("newOppName").oninput = refreshNewOppDuplicate;
    if (g("newOppClaudeBtn")) g("newOppClaudeBtn").onclick = openProposalIntakeChat;
    if (g("newOppOpenPmsBtn")) g("newOppOpenPmsBtn").onclick = () => { if (selectedProject) openExternalUrl(PMS_PROJECT_BASE_URL + encodeURIComponent(selectedProject.id)); }; }
  document.getElementById("rfiBack").onclick     = () => showView("mainView");
  document.getElementById("subBack").onclick     = () => showView("mainView");
  // Response/review views (RFI Log Response, Submittal Log Review)
  const rfiRespBack = document.getElementById("rfiResponseBack");
  if (rfiRespBack) rfiRespBack.onclick = () => showView("mainView");
  const subRevBack = document.getElementById("subReviewBack");
  if (subRevBack) subRevBack.onclick = () => showView("mainView");
  const submitRfiResp = document.getElementById("submitRfiResponseBtn");
  if (submitRfiResp) submitRfiResp.onclick = submitRfiResponse;
  const submitSubRev = document.getElementById("submitSubReviewBtn");
  if (submitSubRev) submitSubRev.onclick = submitSubReview;
  const pdfAttachBtn = document.getElementById("returnPdfAttachBtn");
  if (pdfAttachBtn) pdfAttachBtn.onclick = () => { void attachPendingReturnPdf(); };
  const pdfAttachNo = document.getElementById("returnPdfAttachDismiss");
  if (pdfAttachNo) pdfAttachNo.onclick = caPendingPdfClear;
  const rfiReadyBtn = document.getElementById("rfiAnswerReadyBtn");
  if (rfiReadyBtn) rfiReadyBtn.onclick = () => handCaAnswerToCa("rfi");
  const subReadyBtn = document.getElementById("subAnswerReadyBtn");
  if (subReadyBtn) subReadyBtn.onclick = () => handCaAnswerToCa("sub");
  document.getElementById("peopleBack").onclick  = () => showView("mainView");
  // Contact form back returns wherever it was opened from — the participant list
  // normally, or the main screen when reached via the enrich-from-signature shortcut.
  document.getElementById("contactBack").onclick = () => showView(_contactReturnView || "peopleView");
  document.getElementById("datesBack").onclick   = () => showView("mainView");
  // "More" expander — persist open/closed state across emails so power users
  // who expand it once don't have to keep doing so.
  const moreEl = document.getElementById("moreActions");
  if (moreEl) {
    if (localStorage.getItem("settyPms:moreExpanded") === "1") moreEl.open = true;
    moreEl.addEventListener("toggle", () => {
      localStorage.setItem("settyPms:moreExpanded", moreEl.open ? "1" : "0");
    });
  }
  document.getElementById("manualMilestoneBtn").onclick = showManualMilestoneForm;
  document.getElementById("addParticipantBtn").onclick = onAddParticipantClick;
  document.getElementById("saveMilestoneBtn").onclick = doSaveMilestone;
  document.getElementById("billableScheduleToggle").onclick = toggleBillableSchedule;
  document.getElementById("saveNoteBtn").onclick    = doSaveNote;
  document.getElementById("saveActionItemBtn").onclick = doSaveActionItem;
  document.getElementById("saveRfiBtn").onclick     = () => { void saveArtifactThen("rfi", false); };
  document.getElementById("saveSubBtn").onclick     = () => { void saveArtifactThen("sub", false); };
  const saveRfiAnotherBtn = document.getElementById("saveRfiAnotherBtn");
  if (saveRfiAnotherBtn) saveRfiAnotherBtn.onclick = () => { void saveArtifactThen("rfi", true); };
  const saveSubAnotherBtn = document.getElementById("saveSubAnotherBtn");
  if (saveSubAnotherBtn) saveSubAnotherBtn.onclick = () => { void saveArtifactThen("sub", true); };
  // Response view: "Pending Sub Response" needs a sub; picking one points the draft at them.
  { const st = document.getElementById("rfiResponseStatus"), wrap = document.getElementById("rfiPendingSubWrap"), sel = document.getElementById("rfiPendingSub");
    if (st && wrap && sel) {
      st.onchange = () => { wrap.style.display = st.value === "Pending Sub Response" ? "" : "none"; if (st.value === "Pending Sub Response") sel.onchange(); else if (_activeResponseRfiId) { const r = (selectedProject?.rfis || []).find(x => x.id === _activeResponseRfiId); if (r) fillResponseRecipients("rfi", r, selectedProject); } };
      sel.onchange = () => { const s = (selectedProject?.subconsultants || []).find(x => x.id === sel.value); const to = document.getElementById("rfiResponseTo"); const hint = document.getElementById("rfiResponseToHint");
        if (s && to) { to.value = s.email || ""; if (hint) hint.textContent = s.email ? "(" + (s.contact || s.firm || "the sub") + " — the question goes to them)" : "(no email on file for " + (s.firm || "this sub") + " — type it)"; } };
    } }
  // Review view: the stamp decides the status unless the user overrides it.
  { const st = document.getElementById("subReviewStamp"), ss = document.getElementById("subReviewStatus");
    if (st && ss) st.onchange = () => { ss.value = subStatusForStamp(st.value); }; }
  // Assignee suggestion follows the discipline until the person ticks someone themselves.
  for (const kind of ["rfi", "sub"]) {
    const d = document.getElementById(kind === "rfi" ? "rfiDiscipline" : "subDiscipline");
    const box = document.getElementById(kind === "rfi" ? "rfiAssignedTo" : "subAssignedTo");
    if (d) d.addEventListener("change", () => applyAssigneeSuggestion(kind));
    if (box) box.addEventListener("change", () => { box.dataset.touched = "1"; });
  }
  // Spec section typed by hand → guess the discipline (same rules as the Tracker) while it is still unset.
  { const sp = document.getElementById("subSpec"), sd = document.getElementById("subDiscipline");
    if (sp && sd) sp.oninput = () => { const CI = window.CaIntake; if (!sd.value && CI && CI.inferDiscipline) { const g = CI.inferDiscipline({ specSection: sp.value, title: document.getElementById("subDesc")?.value || "" }, "submittal"); if (g) { sd.value = g; applyAssigneeSuggestion("sub"); } } }; }
  document.getElementById("saveContactBtn").onclick = doSaveContact;
  // A click anywhere on the jobcard opens the project in the PMS (it replaced
  // the "PMS" quick-link button, 2026-12-03). The × that clears the tag, and
  // any other control placed in the card later, keep their own behavior.
  document.getElementById("selectedProjectBadge").addEventListener("click", (e) => {
    const ctl = e.target.closest("button, a, input, select, textarea");
    // A control naming a PMS tab (the QA line) opens the project on that tab.
    if (ctl && ctl.dataset.pmsTab) { openSelectedProjectInPms(ctl.dataset.pmsTab); return; }
    if (ctl && !ctl.classList.contains("jobcard-open")) return;
    openSelectedProjectInPms();
  });
  document.getElementById("openSpFolderBtn").onclick = openSelectedProjectSpFolder;
  document.getElementById("openExplorerBtn").onclick = openSelectedProjectExplorer;
  document.getElementById("askClaudeBtn").onclick = askClaudeAboutSelectedProject;
  document.getElementById("openDashboardBtn").onclick = openPmsDashboard;
  { const b = document.getElementById("addServiceFlagBtn"); if (b) b.onclick = openAddServiceFlagForm;
    const s = document.getElementById("addServiceFlagSave"); if (s) s.onclick = () => { void saveAddServiceFlag(); };
    const c = document.getElementById("addServiceFlagCancel"); if (c) c.onclick = () => { _addServiceFlagOpen = false; refreshAddServiceFlagRow(); };
    const l = document.getElementById("addServiceFlagOpenPms"); if (l) l.onclick = (e) => { e.preventDefault(); openExternalUrl(PMS_ADD_SERVICES_URL); }; }
  { const b = document.getElementById("proposalIntakeBtn"); if (b) b.onclick = openProposalIntakeChat;
    const f = document.getElementById("proposalFileBtn"); if (f) f.onclick = () => { void fileRequestAttachments(selectedProject, emailItem); };
    const l = document.getElementById("proposalIntakeOpenPms"); if (l) l.onclick = (e) => { e.preventDefault(); if (selectedProject) openExternalUrl(PMS_PROJECT_BASE_URL + encodeURIComponent(selectedProject.id)); }; }
  // Quick text + templates — clipboard-based, no Outlook compose API needed.
  // Event delegation on the parent: click any .btn-quick → copy its template.
  document.querySelectorAll(".btn-quick").forEach(btn => {
    btn.onclick = () => copyTemplateToClipboard(btn.getAttribute("data-tpl"), btn);
  });
  spAttachSetup();
  document.getElementById("clearProjectTagBtn").onclick = () => { void clearProjectTagForCurrentEmail(); };
  // RFI mode toggles
  document.getElementById("rfiModeNew").onclick      = () => setRfiMode("new");
  document.getElementById("rfiModeExisting").onclick = () => setRfiMode("existing");
  document.getElementById("fileRfiBtn").onclick      = doFileToExistingRfi;
  // Submittal mode toggles
  document.getElementById("subModeNew").onclick      = () => setSubMode("new");
  document.getElementById("subModeExisting").onclick = () => setSubMode("existing");
  document.getElementById("fileSubBtn").onclick      = doFileToExistingSub;
  // Project search — debounced so fast typing doesn't rebuild the dropdown
  // DOM on every keystroke; one delegated click handler instead of re-binding
  // per option on each render.
  const searchInput = document.getElementById("projectSearch");
  const dropdown    = document.getElementById("projectDropdown");
  dropdown.addEventListener("click", (ev) => {
    const opt = ev.target.closest(".proj-option");
    if (!opt) return;
    setSelectedProject(getProjectById(opt.dataset.id), true);
    searchInput.value = "";
    dropdown.style.display = "none";
  });
  let searchDebounce = null;
  searchInput.addEventListener("input", () => {
    clearTimeout(searchDebounce);
    searchDebounce = setTimeout(() => {
      const q = searchInput.value.trim().toLowerCase();
      if (!q) { dropdown.style.display = "none"; return; }
      const matches = allProjects.filter(p =>
        (p.name || "").toLowerCase().includes(q) ||
        (p.projectNumber || "").toLowerCase().includes(q) ||
        pipelinePrimeOf(p).toLowerCase().includes(q)
      ).slice(0, 10);
      if (!matches.length) { dropdown.style.display = "none"; return; }
      dropdown.innerHTML = matches.map(p => `
        <div class="proj-option" data-id="${escHtml(p.id)}">
          <div class="proj-num">${escHtml(projectSmallLabel(p))}</div>
          <div class="proj-name">${escHtml(p.name || "")}</div>
        </div>
      `).join("");
      dropdown.style.display = "block";
    }, 150);
  });
  document.addEventListener("click", (e) => {
    if (!e.target.closest(".project-search-wrapper")) dropdown.style.display = "none";
  });
}

// O(1) project lookup. The Map is rebuilt lazily whenever the allProjects
// ARRAY REFERENCE changes (cache hydration and fresh loads always assign a
// new array, they never mutate in place — so reference identity is a valid
// staleness check). Replaces linear .find() scans in render loops.
let _projectMapSource = null;
let _projectMap = null;
function getProjectById(id) {
  if (_projectMapSource !== allProjects) {
    _projectMap = new Map((allProjects || []).map(p => [p.id, p]));
    _projectMapSource = allProjects;
  }
  return _projectMap.get(id);
}
// ─── OUTLOOK ITEM CONTEXT (MAIL + CALENDAR) ─────────────────────────────────
function dedupeParticipants(participants) {
  const seen = new Set();
  return (participants || []).filter(p => {
    const email = (p.emailAddress || "").trim().toLowerCase();
    if (!email || seen.has(email)) return false;
    seen.add(email);
    return true;
  });
}
function getAppointmentDateLabel(item) {
  const start = item?.start;
  if (!start) return "";
  const d = new Date(start);
  if (Number.isNaN(d.getTime())) return "";
  return d.toLocaleString("en-US", {
    month: "short", day: "numeric", year: "numeric", hour: "numeric", minute: "2-digit"
  });
}
function buildMeetingNoteBody(item) {
  // In compose mode (organizer editing their own meeting), properties like subject,
  // start, attendees are async objects — read them defensively and skip if not plain values.
  const isComposeMode = typeof item?.subject !== "string";
  const lines = [];
  lines.push(isComposeMode ? "" : (item?.subject || "(No subject)"));
  lines.push("");
  lines.push("Meeting details:");
  if (!isComposeMode) {
    if (item?.location && typeof item.location === "string") lines.push("Location: " + item.location);
    if (item?.start && !(item.start?.getAsync)) lines.push("Start: " + new Date(item.start).toLocaleString("en-US"));
    if (item?.end   && !(item.end?.getAsync))   lines.push("End: "   + new Date(item.end).toLocaleString("en-US"));
    const organizer = item?.organizer;
    if (organizer?.displayName || organizer?.emailAddress)
      lines.push("Organizer: " + (organizer.displayName || organizer.emailAddress));
    const attendees = dedupeParticipants([
      ...(Array.isArray(item?.requiredAttendees) ? item.requiredAttendees : []).map(a => ({ displayName: a.displayName || "", emailAddress: a.emailAddress || "" })),
      ...(Array.isArray(item?.optionalAttendees) ? item.optionalAttendees : []).map(a => ({ displayName: a.displayName || "", emailAddress: a.emailAddress || "" })),
    ]);
    if (attendees.length) {
      lines.push("");
      lines.push("Attendees:");
      attendees.forEach(a => lines.push("- " + (a.displayName || a.emailAddress) + (a.emailAddress ? " <" + a.emailAddress + ">" : "")));
    }
  }
  lines.push("");
  lines.push("Summary:");
  lines.push("");
  lines.push("Action items:");
  return lines.join("\n");
}

function loadItemContext() {
  // Compose-mode short-circuit: there's no sent email to read, and the item
  // properties have different shapes (e.g. subject is a Subject object with
  // getAsync, not a string). Skip the entire context load — the templates
  // section doesn't need email metadata.
  if (isComposeMode()) {
    emailItem = null;
    portalEvent = null; try { renderPortalIntakeBanner(); } catch (e) {}
    hideArtifactDone();
    // A pinned pane moving from a tagged read item into Reply/Forward keeps
    // selectedProject, and nothing below runs — so hide the join banner here
    // (it's read-mode only; the predicate inside checks isComposeMode).
    try { refreshJoinTeamBanner(); } catch {}
    return;
  }
  // Leaving the pane pinned all day? Quietly pull the latest projects/schedules
  // on email switch (throttled) so the data doesn't silently go stale.
  maybeAutoRefreshProjects();
  // Bump the generation. All async work below captures `myGen` at start and
  // bails out before writing module state if the generation has advanced
  // (= user clicked a different email mid-fetch).
  hideUntagPrompt(); // a remove-logged-email offer is only valid for the email it was shown on
  itemContextGeneration++;
  const myGen = itemContextGeneration;
  emailItem = Office.context.mailbox.item;
  try { closeAccoladeForm(); } catch {}   // a half-filled accolade belongs to the previous email
  // Portal state belongs to one email: clear it before either branch below so
  // an appointment opened after a Procore notification never shows that
  // email's banner (setSelectedProject re-renders it for any item kind).
  portalEvent = null; pendingPortalMeta = null;
  try { renderPortalIntakeBanner(); } catch (e) {}
  hideArtifactDone();
  refreshTeamsBtn();
  currentConversationId = "";
  currentItemICalUId = "";
  currentItemRestId = "";
  emailParticipants = [];
  // Per-item ✓ "added this session" marks reset when item changes
  _sessionSavedContactEmails.clear();
  // Stale people-picker status from the previous email shouldn't carry over.
  try { setStatus("peopleStatus", "", ""); } catch {}
  // Drop the per-item Graph caches (email body, etc.) so a different item
  // can't accidentally serve cached body HTML from the previous one. Cheap.
  if (typeof clearEmailBodyCache === "function") clearEmailBodyCache();
  // Custom SharePoint folder name is per-email; clear when switching emails so
  // last email's chosen name doesn't accidentally get applied to a new save.
  _customSpFolderName = "";
  if (!emailItem) return;
  // For appointments, resolve the item id + iCalUId in the background.
  // READ mode exposes item.itemId directly; COMPOSE mode (the organizer/edit
  // view — the NORMAL way the calendar owner and shared-calendar editors open
  // an event) only exposes it via getItemIdAsync (Mailbox 1.8). Before 8/24
  // this used emailItem.itemId unconditionally, so in compose mode the
  // convertToRestId call threw and BOTH ids stayed empty — the milestone-event
  // card and iCalUId-keyed note matching silently never worked there.
  if (emailItem.itemType === Office.MailboxEnums.ItemType.Appointment) {
    void (async () => {
      try {
        const rawId = await new Promise(resolve => {
          if (emailItem?.itemId) return resolve(emailItem.itemId);
          if (typeof emailItem?.getItemIdAsync === "function") {
            try {
              emailItem.getItemIdAsync(r => resolve(r?.status === Office.AsyncResultStatus.Succeeded ? (r.value || "") : ""));
              return;
            } catch { /* fall through */ }
          }
          resolve("");
        });
        if (myGen !== itemContextGeneration || !rawId) return;
        const restId = Office.context.mailbox.convertToRestId(rawId, Office.MailboxEnums.RestVersion.v2_0);
        currentItemRestId = restId || "";
        // The rest id alone can already match a milestone synced from this
        // mailbox — render before the Graph roundtrip, refine after.
        try { renderMilestoneEventCard(); } catch { /* non-fatal */ }
        const ev = await graphFetch("GET", `/me/events/${restId}?$select=iCalUId`);
        // Stale-result guard — discard if user has moved to another item
        if (myGen !== itemContextGeneration) return;
        currentItemICalUId = ev?.iCalUId || "";
        refreshOneNoteLinkBanner();
        refreshCalendarStatus();
        // Re-attempt restoration if no project was found on the first pass.
        // The first pass (in loadItemContext) might have run before iCalUId
        // was available — without this re-fire, an appointment opened on a
        // device that's never tagged it would never auto-restore the tag.
        if (!selectedProject && (currentItemICalUId || currentItemRestId)) {
          await restoreProjectSelectionForCurrentEmail();
        }
      } catch {
        // Graph fetch failed — the rest id may still be usable for matching.
        if (myGen === itemContextGeneration) {
          try { renderMilestoneEventCard(); } catch { /* non-fatal */ }
          if (!selectedProject && currentItemRestId) {
            try { await restoreProjectSelectionForCurrentEmail(); } catch { /* non-fatal */ }
          }
        }
      }
    })();
  }
  currentItemKind = emailItem.itemType === Office.MailboxEnums.ItemType.Appointment ? "appointment" : "message";
  // First-pass milestone card: hides on messages, and on appointments may
  // already match via the subject before the iCalUId fetch re-renders it.
  try { renderMilestoneEventCard(); } catch (e) { console.warn("milestone card:", e); }
  if (currentItemKind === "appointment") {
    // Restore a previously-saved project association for this appointment.
    // (Same mechanism as emails — keyed on the REST item ID in localStorage.)
    setSelectedProject(null, false);
    void restoreProjectSelectionForCurrentEmail();

    // Detect compose vs read mode — subject is a plain string in read mode,
    // an async Subject object in compose mode (when the user is the organizer editing their own meeting).
    const isComposeMode = typeof emailItem.subject !== "string";

    // ── Subject ──────────────────────────────────────────────────────────────
    if (isComposeMode) {
      document.getElementById("emailSubject").textContent = "(Loading…)";
      emailItem.subject.getAsync(r => {
        if (myGen !== itemContextGeneration) return; // user moved on
        if (r.status === Office.AsyncResultStatus.Succeeded) {
          document.getElementById("emailSubject").textContent = r.value || "(No subject)";
          // The milestone-event card's subject fallback can only match once
          // the resolved subject exists — re-render now that it does.
          try { renderMilestoneEventCard(); } catch { /* non-fatal */ }
        }
      });
    } else {
      document.getElementById("emailSubject").textContent = emailItem.subject || "(No subject)";
    }

    // ── Organizer ────────────────────────────────────────────────────────────
    // In compose mode item.organizer doesn't exist — the signed-in user IS the organizer.
    if (isComposeMode) {
      emailFrom = msalAccount?.name || "";
      emailFromAddress = msalAccount?.username || "";
    } else {
      const organizer = emailItem.organizer;
      emailFrom = organizer?.displayName || "";
      emailFromAddress = organizer?.emailAddress || "";
    }

    // ── Date display ─────────────────────────────────────────────────────────
    if (isComposeMode) {
      document.getElementById("emailMeta").textContent = "Organizer: " + (emailFrom || "(You)");
      emailItem.start.getAsync(r => {
        if (myGen !== itemContextGeneration) return;
        if (r.status === Office.AsyncResultStatus.Succeeded) {
          const d = new Date(r.value);
          const dateFmt = isNaN(d) ? "" : d.toLocaleString("en-US", { month: "short", day: "numeric", year: "numeric", hour: "numeric", minute: "2-digit" });
          if (dateFmt) document.getElementById("emailMeta").textContent += "  ·  " + dateFmt;
        }
      });
    } else {
      const date = getAppointmentDateLabel(emailItem);
      document.getElementById("emailMeta").textContent =
        "Organizer: " + (emailFrom || emailFromAddress || "(Unknown)") + (date ? "  ·  " + date : "");
    }
    try { renderSenderFace(); } catch {}
    void ensureStaffDirectory();

    // ── Participants ─────────────────────────────────────────────────────────
    emailParticipants = dedupeParticipants([
      { label: "Organizer", displayName: emailFrom, emailAddress: emailFromAddress },
    ]);
    if (isComposeMode) {
      // Compose mode — attendees are async Recipients objects. Without
      // generation guarding, a user clicking "Log as Note" within ~200ms of
      // opening a compose-mode appointment would save the note before
      // attendees finished loading. Now: each callback bails if the item
      // changed; loadAtts dispatches both required+optional in parallel and
      // doesn't update emailParticipants from a stale generation.
      const loadAtts = (getter, label) => getter.getAsync(r => {
        if (myGen !== itemContextGeneration) return;
        if (r.status === Office.AsyncResultStatus.Succeeded) {
          emailParticipants = dedupeParticipants([
            ...emailParticipants,
            ...(r.value || []).map(a => ({ label, displayName: a.displayName || "", emailAddress: a.emailAddress || "" })),
          ]);
          try { updatePeopleButtonBadge(); } catch {}
        }
      });
      if (emailItem.requiredAttendees?.getAsync) loadAtts(emailItem.requiredAttendees, "Required");
      if (emailItem.optionalAttendees?.getAsync) loadAtts(emailItem.optionalAttendees, "Optional");
    } else {
      // Read mode — attendees are plain arrays
      emailParticipants = dedupeParticipants([
        ...emailParticipants,
        ...(emailItem.requiredAttendees || []).map(r => ({ label: "Required", displayName: r.displayName || "", emailAddress: r.emailAddress || "" })),
        ...(emailItem.optionalAttendees || []).map(r => ({ label: "Optional", displayName: r.displayName || "", emailAddress: r.emailAddress || "" })),
      ]);
    }
    try { updatePeopleButtonBadge(); } catch {}

    document.getElementById("noteCategory").value = "Client Meeting";
    document.getElementById("noteBody").value = buildMeetingNoteBody(emailItem);
    document.getElementById("saveSpBtn").disabled = true;
    document.getElementById("saveRecordBtn").disabled = true;
    document.getElementById("logNoteBtn").disabled = true;
    document.getElementById("newActionItemBtn").disabled = true;
    document.getElementById("logRfiBtn").disabled = true;
    document.getElementById("logSubBtn").disabled = true;
    document.getElementById("manualMilestoneBtn").disabled = true;
    // Status depends on whether this event was already logged; refreshCalendarStatus()
    // is also called from setSelectedProject() so it re-evaluates once the project restores.
    refreshCalendarStatus();
  } else {
    document.getElementById("saveSpBtn").disabled = false;
    document.getElementById("saveRecordBtn").disabled = false;
    document.getElementById("logNoteBtn").disabled = false;
    document.getElementById("newActionItemBtn").disabled = false;
    document.getElementById("logRfiBtn").disabled = false;
    document.getElementById("logSubBtn").disabled = false;
    document.getElementById("manualMilestoneBtn").disabled = false;
    setStatus("actionStatus", "", "");
    document.getElementById("emailSubject").textContent = emailItem.subject || "(No subject)";
    const from = emailItem.from;
    emailFrom = from?.displayName || "";
    emailFromAddress = from?.emailAddress || "";
    const date = emailItem.dateTimeCreated ? new Date(emailItem.dateTimeCreated).toLocaleDateString("en-US", {
      month: "short", day: "numeric", year: "numeric"
    }) : "";
    document.getElementById("emailMeta").textContent =
      "From: " + (emailFrom || emailFromAddress) + (date ? "  ·  " + date : "");
    try { renderSenderFace(); } catch {}
    void ensureStaffDirectory();
    // Build participants list from From / To / CC
    const toList = emailItem.to || [];
    const ccList = emailItem.cc || [];
    emailParticipants = dedupeParticipants([
      { label: "From", displayName: emailFrom, emailAddress: emailFromAddress },
      ...toList.map(r => ({ label: "To", displayName: r.displayName || "", emailAddress: r.emailAddress || "" })),
      ...ccList.map(r => ({ label: "CC", displayName: r.displayName || "", emailAddress: r.emailAddress || "" })),
    ]);
    try { updatePeopleButtonBadge(); } catch {}
    // Pre-fill note body
    document.getElementById("noteBody").value = emailItem.subject || "";
    // Pre-fill RFI from
    document.getElementById("rfiFrom").value = emailFrom;
    document.getElementById("subFrom").value = emailFrom;
    // Clear any previously selected project immediately — restoreProjectSelection
    // will re-populate it if this email/conversation has a saved tag.
    setSelectedProject(null, false);
    void restoreProjectSelectionForCurrentEmail();
    refreshEmailSavedIndicator();
    // Kick off async Message-ID header fetch — it'll re-trigger chip detection
    // once it lands, so RFIs whose sourceMessageId was captured (or whose
    // source/linked email records have that ID stored) become matchable.
    try { fetchInternetMessageIdFromHeaders(); } catch {}
    try { refreshLinkToTargetDropdown(); } catch {}
    try { refreshLoggedArtifactChips(); } catch {}
    maybeShowAecQuip();
    // Portal notification? Offer "Log as RFI / submittal" prefilled from it.
    void detectPortalEvent(myGen);
    // Score this client email; if it looks like it needs a reply, add it to
    // the shared watchlist. Async + silent — never blocks item loading.
    void maybeAddToWatchlist(myGen);
  }
}
function getCurrentMessageRestId() {
  if (!emailItem?.itemId) return "";
  return Office.context.mailbox.convertToRestId(emailItem.itemId, Office.MailboxEnums.RestVersion.v2_0);
}
// Graph webLink for the current message — a URL that opens the exact email in
// Outlook on the web. Stored on a watchlist row so the panel can link back to
// the original. Returns "" if it can't be resolved (link is best-effort).
async function getCurrentMessageWebLink() {
  try {
    const restId = getCurrentMessageRestId();
    if (!restId) return "";
    const data = await graphFetch("GET", "/me/messages/" + restId + "?$select=webLink", null);
    return data?.webLink || "";
  } catch { return ""; }
}
// Fetched-from-headers Message-ID, keyed by itemContextGeneration so it
// invalidates when the user opens a different item. Set asynchronously by
// fetchInternetMessageIdFromHeaders() — `emailItem.internetMessageId` is
// unreliable across Outlook clients (returns "" in new Outlook for Windows),
// so we read the raw RFC-822 Message-ID header as a fallback.
let cachedInternetMessageId = "";
let cachedInternetMessageIdGen = -1;
function fetchInternetMessageIdFromHeaders() {
  const myGen = itemContextGeneration;
  if (!emailItem?.itemId) return;
  // Already have a synchronous value? No need to fetch.
  if (emailItem?.internetMessageId) {
    cachedInternetMessageId = emailItem.internetMessageId;
    cachedInternetMessageIdGen = myGen;
    return;
  }
  if (!emailItem.getAllInternetHeadersAsync) return; // requires Mailbox 1.8+
  emailItem.getAllInternetHeadersAsync(result => {
    if (myGen !== itemContextGeneration) return; // user moved on
    if (result.status !== Office.AsyncResultStatus.Succeeded) return;
    const m = String(result.value || "").match(/^Message-ID:\s*(.+)$/im);
    const id = m ? m[1].trim() : "";
    if (!id) return;
    cachedInternetMessageId = id;
    cachedInternetMessageIdGen = myGen;
    // Now that we have the stable ID, re-run chip detection — earlier calls
    // may have returned nothing because matching depended on this value.
    try { refreshLoggedArtifactChips(); } catch {}
  });
}
function getEffectiveInternetMessageId() {
  if (emailItem?.internetMessageId) return emailItem.internetMessageId;
  if (cachedInternetMessageIdGen === itemContextGeneration) return cachedInternetMessageId;
  return "";
}
// Awaitable form: resolves the STABLE internetMessageId, fetching it from raw
// headers if Outlook didn't expose it synchronously (new Outlook for Windows
// returns "" for internetMessageId). Callers MUST await this before keying a
// record on getCurrentMessageRecordId(), so auto-log/save never fall back to the
// volatile REST/item id — that fallback was drifting across re-opens, producing
// duplicate rows and a disconnected Save-to-SharePoint patch. Resolves "" only if
// headers are unavailable (Mailbox < 1.8) or the fetch times out, in which case
// callers keep the legacy fallback — never worse than before.
function ensureInternetMessageId() {
  const sync = getEffectiveInternetMessageId();
  if (sync) return Promise.resolve(sync);
  const myGen = itemContextGeneration;
  if (!emailItem?.getAllInternetHeadersAsync) return Promise.resolve("");
  return new Promise(resolve => {
    let done = false;
    const finish = v => { if (!done) { done = true; resolve(v); } };
    setTimeout(() => finish(""), 2500); // never hang a save on a stuck header fetch
    try {
      emailItem.getAllInternetHeadersAsync(result => {
        if (myGen !== itemContextGeneration) return finish(""); // user moved on
        if (result.status !== Office.AsyncResultStatus.Succeeded) return finish("");
        const m = String(result.value || "").match(/^Message-ID:\s*(.+)$/im);
        const id = m ? m[1].trim() : "";
        if (id) { cachedInternetMessageId = id; cachedInternetMessageIdGen = myGen; }
        finish(id);
      });
    } catch { finish(""); }
  });
}
function getCurrentMessageRecordId() {
  // Prefer internetMessageId (shared across recipients) for cross-mailbox matching.
  // Keep REST/item IDs as fallbacks so existing records created before this change still resolve.
  return getEffectiveInternetMessageId() || getCurrentMessageRestId() || emailItem?.itemId || "";
}
function getCurrentMessageIdCandidates() {
  return [...new Set([
    getEffectiveInternetMessageId(),
    getCurrentMessageRestId(),
    emailItem?.itemId || "",
  ].filter(Boolean))];
}
function getCurrentSharedMessageId() {
  return getEffectiveInternetMessageId();
}
async function getCurrentConversationId() {
  if (currentConversationId) return currentConversationId;
  try {
    // Stale-result guard: loadItemContext resets currentConversationId on item
    // switch, but a fetch started for the PREVIOUS item can resolve after that
    // reset and stamp the old thread's id onto the new item's context. A tag
    // written against that id lands in pms_email_thread_tags under the WRONG
    // conversation — and that table drives auto-tagging for the whole firm.
    const myGen = itemContextGeneration;
    const restId = getCurrentMessageRestId();
    if (!restId) return "";
    const data = await graphFetch("GET", "/me/messages/" + restId + "?$select=conversationId", null);
    if (myGen !== itemContextGeneration) return ""; // user moved on — don't stamp
    currentConversationId = data?.conversationId || "";
    return currentConversationId;
  } catch {
    return "";
  }
}

// Shared key for the current item — used by the cross-device tag system in
// pms_email_thread_tags so a project tag set on one device shows up on others.
//   - Emails:      conversationId (Graph; shared across all recipients of a thread)
//   - Appointments: iCalUId         (Graph; shared across all attendees of an event)
//
// This was the missing piece for cross-device persistence on calendar events:
// previously appointments fell through to getCurrentConversationId() which
// returned "" (because the /me/messages endpoint 404s for appointments), so
// no shared tag was ever written or read for appointments. Now the iCalUId
// acts as the cross-device key, reusing the existing tag-table infrastructure.
async function getCurrentSharedKey() {
  if (currentItemKind === "appointment") {
    if (currentItemICalUId) return currentItemICalUId;
    // iCalUId not yet loaded — fetch synchronously now
    if (emailItem?.itemId) {
      try {
        // Same stale-result guard as getCurrentConversationId: never stamp a
        // previous item's iCalUId onto the current context after an item switch.
        const myGen = itemContextGeneration;
        const restId = Office.context.mailbox.convertToRestId(emailItem.itemId, Office.MailboxEnums.RestVersion.v2_0);
        const ev = await graphFetch("GET", "/me/events/" + restId + "?$select=iCalUId", null);
        if (myGen !== itemContextGeneration) return ""; // user moved on — don't stamp
        currentItemICalUId = ev?.iCalUId || "";
        return currentItemICalUId;
      } catch {
        return "";
      }
    }
    return "";
  }
  // Default (emails, drafts, etc.) — use conversationId
  return await getCurrentConversationId();
}
function findSavedEmailRecord(project, msgId) {
  if (!project || !msgId) return null;
  const candidateIds = getCurrentMessageIdCandidates();
  return _emailRowsFor(project).find(e => candidateIds.includes(e.msgId) || e.msgId === msgId) || null;
}
// "jane.doe@setty.com" -> "Jane Doe"; "you" when it is the signed-in user.
function formatLoggedByName(savedBy) {
  const raw = String(savedBy || "").trim();
  if (!raw) return "";
  if (raw.toLowerCase() === String(_getCurrentUserEmail() || "").toLowerCase()) return "you";
  const local = raw.split("@")[0];
  return local.split(/[._-]+/).filter(Boolean)
    .map(w => w.charAt(0).toUpperCase() + w.slice(1)).join(" ") || raw;
}
function getLoggedEmailArtifactLabels(project) {
  if (!project || !emailItem?.itemId) return [];
  const labels = [];
  const sourceItemId = emailItem.itemId;
  const sourceMessageIds = getCurrentMessageIdCandidates();

  const notes = project.notes || [];
  const hasActionItem = notes.some(n =>
    (n?.sourceItemId === sourceItemId || sourceMessageIds.includes(n?.sourceMessageId))
    && (n?.actionItem || n?.category === "Action Item")
  );
  const hasNote = notes.some(n =>
    (n?.sourceItemId === sourceItemId || sourceMessageIds.includes(n?.sourceMessageId))
    && !(n?.actionItem || n?.category === "Action Item")
  );
  const hasMilestone = (project.milestones || []).some(m =>
    m?.sourceItemId === sourceItemId || sourceMessageIds.includes(m?.sourceMessageId)
  );

  if (hasNote) labels.push("note");
  if (hasActionItem) labels.push("action item");
  if (hasMilestone) labels.push("milestone");
  // Surface RFIs/Submittals here too so they show up in the "also logged as"
  // line of the saved-email indicator. The dedicated chip row above the save
  // buttons (refreshLoggedArtifactChips) gives the prominent affordance the
  // user expects for these specifically.
  const rfiMatch = (project.rfis || []).some(r =>
    r?.sourceItemId === sourceItemId || sourceMessageIds.includes(r?.sourceMessageId)
  );
  const subMatch = (project.submittals || []).some(s =>
    s?.sourceItemId === sourceItemId || sourceMessageIds.includes(s?.sourceMessageId)
  );
  if (rfiMatch) labels.push("RFI");
  if (subMatch) labels.push("Submittal");
  return labels;
}

// ── An assignment email names its own item ──────────────────────────────────
// Every "Assign to the team" email (PMS item window, Tracker, this pane)
// carries an "Open in the PMS" link: ...SettyPMS.html#project:<id>:rfi:<number>
// (or :submittal:). The reviewer who receives it, and anyone on a reply or a
// forward that still quotes it, gets the project picked and the item's chip
// with its buttons, with nothing stored anywhere. Outlook may wrap the link
// (Safe Links), so the percent-encoded form is read too. The first link in
// the body wins: in a thread that is the newest message.
function caLinkFromBody(html) {
  const text = String(html || "").replace(/&amp;/g, "&").replace(/&#58;/g, ":").replace(/&#35;/g, "#");
  const dec = v => { let out = String(v || ""); for (let i = 0; i < 2; i++) { try { const d = decodeURIComponent(out); if (d === out) break; out = d; } catch { break; } } return out; };
  const plain = /SettyPMS\.html#project:([^:"'<>\s&]+):(rfi|submittal):([^"'<>\s&]+)/i.exec(text);
  const wrapped = /SettyPMS\.html%23project%3A([^"'<>\s&]+)/i.exec(text);
  let m = null;
  if (plain && (!wrapped || plain.index < wrapped.index)) m = [plain[1], plain[2], plain[3]];
  else if (wrapped) { const w = /^([^:]+):(rfi|submittal):(.+)$/i.exec(dec(wrapped[1])); if (w) m = [w[1], w[2], w[3]]; }
  if (!m) return null;
  const number = dec(m[2 + 0]).trim();
  const projectId = dec(m[0]).trim();
  if (!projectId || !number) return null;
  return { projectId, kind: m[1].toLowerCase() === "rfi" ? "rfi" : "sub", number };
}
function caLinkNumberKey(n) {
  return String(n == null ? "" : n).trim().toLowerCase();
}
let currentCaBodyLink = null;
let currentCaBodyLinkGen = -1;
// The link in the open email, read once per email (null when there is none or
// the body could not be read). Messages only: an appointment has no such link.
async function readCaBodyLink() {
  const myGen = itemContextGeneration;
  if (currentCaBodyLinkGen === myGen) return currentCaBodyLink;
  let link = null;
  if (currentItemKind !== "appointment" && emailItem?.body?.getAsync) {
    const html = await withTimeout(new Promise(resolve => {
      try {
        emailItem.body.getAsync(Office.CoercionType.Html, r =>
          resolve(r.status === Office.AsyncResultStatus.Succeeded ? (r.value || "") : ""));
      } catch { resolve(""); }
    }), 6000, "");
    link = caLinkFromBody(html);
  }
  if (myGen !== itemContextGeneration) return null;
  currentCaBodyLink = link; currentCaBodyLinkGen = myGen;
  return link;
}
// Is `record` the item the open email's link names? (Same project only.)
function caBodyLinkNames(project, kind, record) {
  const l = currentCaBodyLinkGen === itemContextGeneration ? currentCaBodyLink : null;
  return !!(l && project && record && l.kind === kind && (l.projectId === project.id || (project.slug && l.projectId === project.slug))
    && caLinkNumberKey(l.number) && caLinkNumberKey(l.number) === caLinkNumberKey(record.number));
}

// Returns RFI/Submittal records related to the currently-open mailbox item.
// A third relationship, ASSIGNED: the open email is the item's assignment
// email, or quotes it (caBodyLinkNames above).
// Two kinds of relationship are detected:
//   1. SOURCE — the artifact was originally logged FROM this email
//      (matches via sourceItemId / sourceMessageId)
//   2. LINKED — the user later linked this email to the artifact via the
//      "Link to RFI/Sub" dropdown (matches via artifact.links[].targetId
//      pointing at an email record whose msgId matches this item)
//
// Used by refreshLoggedArtifactChips to surface chips on the main view.
// `status` drives whether the action button (Log Response / Log Review)
// shows below the chip.
function getLoggedRfiSubArtifacts(project) {
  if (!project || !emailItem?.itemId) return [];
  const sourceItemId = emailItem.itemId;
  const sourceMessageIds = getCurrentMessageIdCandidates();
  // Build set of email-record IDs for emails on this project that match
  // the currently-open item. Used to detect "linked" relationships below.
  const matchingEmailRecordIds = new Set();
  for (const e of _emailRowsFor(project)) {
    if (!e?.msgId) continue;
    if (e.msgId === sourceItemId || sourceMessageIds.includes(e.msgId)) {
      if (e.id) matchingEmailRecordIds.add(e.id);
    }
  }
  // Supplemental fuzzy match: same email may have multiple records with
  // different EWS IDs (e.g. email moved between folders). Links and source
  // references may point at an older record whose msgId no longer matches
  // the current EWS ID. Match by subject + sender + date (day) instead.
  {
    const curSubject = typeof emailItem.subject === "string" ? emailItem.subject.trim() : "";
    const curFrom = (emailFromAddress || "").toLowerCase().trim();
    const curDateRaw = emailItem.dateTimeCreated;
    const curDate = curDateRaw instanceof Date
      ? curDateRaw.toISOString().slice(0, 10)
      : typeof curDateRaw === "string" ? curDateRaw.slice(0, 10) : "";
    if (curSubject && curFrom) {
      for (const e of _emailRowsFor(project)) {
        if (matchingEmailRecordIds.has(e.id)) continue;
        if ((e.subject || "").trim() !== curSubject) continue;
        if ((e.fromAddress || "").toLowerCase().trim() !== curFrom) continue;
        if (curDate && e.date && String(e.date).slice(0, 10) !== curDate) continue;
        if (e.id) matchingEmailRecordIds.add(e.id);
      }
    }
  }
  // Helper: does this artifact's links[] reference any matching email record?
  const hasLinkToCurrentEmail = (links) =>
    (links || []).some(lk =>
      lk?.targetSystem === "pms" &&
      lk?.targetType === "email" &&
      lk?.targetId &&
      matchingEmailRecordIds.has(lk.targetId)
    );

  // Helper: does the artifact's sourceItemId belong to an email record that
  // the fuzzy matcher recognized as the current email? Handles the case where
  // the email was moved (EWS ID changed) and sourceMessageId was never stored.
  const isSourceViaFuzzy = (srcItemId) => {
    if (!srcItemId) return false;
    return _emailRowsFor(project).some(
      e => e.msgId === srcItemId && matchingEmailRecordIds.has(e.id)
    );
  };

  const matches = [];
  for (const r of (project.rfis || [])) {
    const isSource = r?.sourceItemId === sourceItemId ||
                     (r?.sourceMessageId && sourceMessageIds.includes(r.sourceMessageId)) ||
                     isSourceViaFuzzy(r?.sourceItemId);
    const isLinked = hasLinkToCurrentEmail(r?.links);
    const isAssigned = caBodyLinkNames(project, "rfi", r);
    if (isSource || isLinked || isAssigned) {
      matches.push({
        kind: "rfi",
        id: r.id,
        number: r.number || "RFI",
        title: r.title || "",
        date: r.createdAt || r.dateReceived || null,
        spFolderUrl: r.spFolderUrl || "",
        status: r.status || "Open",
        relationship: isSource ? "source" : isLinked ? "linked" : "assigned",
        aiReview: !!r.aiReview,
        aiState: caAiState(r).state,
        assignedTo: Array.isArray(r.assignedTo) ? r.assignedTo : [],
        assignEmailed: r.assignEmailed || null,
      });
    }
  }
  for (const s of (project.submittals || [])) {
    const isSource = s?.sourceItemId === sourceItemId ||
                     (s?.sourceMessageId && sourceMessageIds.includes(s.sourceMessageId)) ||
                     isSourceViaFuzzy(s?.sourceItemId);
    const isLinked = hasLinkToCurrentEmail(s?.links);
    const isAssigned = caBodyLinkNames(project, "sub", s);
    if (isSource || isLinked || isAssigned) {
      matches.push({
        kind: "sub",
        id: s.id,
        number: s.number || "SUB",
        title: s.description || "",
        date: s.createdAt || s.dateReceived || null,
        spFolderUrl: s.spFolderUrl || "",
        status: s.status || "Received",
        relationship: isSource ? "source" : isLinked ? "linked" : "assigned",
        aiReview: !!s.aiReview,
        aiState: caAiState(s).state,
        assignedTo: Array.isArray(s.assignedTo) ? s.assignedTo : [],
        assignEmailed: s.assignEmailed || null,
      });
    }
  }
  return matches;
}

// "Open"-ish RFI statuses where a response action is still meaningful. We
// stop showing the Log Response button once the RFI is Responded/Closed/Void.
const RFI_OPEN_STATUSES = new Set(["Open", "Pending Sub Response"]);
// Same notion for submittals: while still under review (not yet returned).
// Submittal vocabulary is the PMS's (SUB_STATUSES in SettyPMS.html and the
// Tracker): the old "In Review" / "Pending Sub Response" names never existed
// there, so a submittal the PMS moved to Under Review lost its Log Review button.
// Resubmittal Required is the contractor's move (stamped Revise and Resubmit /
// Rejected): not open, matching the PMS and the Tracker. When the revision
// arrives the item is set back to Received and gets its Log Review button again.
const SUB_OPEN_STATUSES = new Set(["Received", "Under Review", "Pending Sub Review"]);

// Populate the "Link to RFI/Submittal" dropdown on the main view. Lists only
// OPEN artifacts (the user can't link to a closed RFI in a meaningful way).
// Hides the row entirely when there are no open RFIs/Subs on the selected
// project. Option value encodes the kind: "rfi:<id>" or "sub:<id>".
// Secondary copy: after the primary Save SP completes, optionally copy the
// email + attachments into a linked RFI or Submittal's /IN folder, and update
// the artifact's links[] array to reference the email record.
//
// linkValue is the encoded dropdown value: "rfi:<id>" or "sub:<id>" or "".
// emailRecord is the email object that was just persisted to pms_project_emails
// (we need its id for the bidirectional cross-link).
// snapItem is the captured Office mailbox item (required by the attachment
// upload path to avoid item-switch races).
//
// Returns { ok: bool, label: string } so the caller can append to the status
// message. Failure is non-fatal — the primary save already succeeded; the
// secondary link is a bonus we attempt best-effort.
async function linkEmailToArtifact({ linkValue, emailRecord, snapItem }) {
  if (!linkValue) return { ok: false, label: "" };
  if (!selectedProject?.projectFolderUrl) return { ok: false, label: "" };
  const kind = linkValue.startsWith("rfi:") ? "rfi" :
               linkValue.startsWith("sub:") ? "sub" : null;
  if (!kind) return { ok: false, label: "" };
  const targetId = linkValue.slice(kind === "rfi" ? "rfi:".length : "sub:".length);
  const arr = kind === "rfi" ? (selectedProject.rfis || []) : (selectedProject.submittals || []);
  const target = arr.find(x => x.id === targetId);
  if (!target) return { ok: false, label: "" };

  try {
    const token = await getToken();
    const { driveId, libraryUrl: spLibUrl } = await resolveSpIdsFor(selectedProject);
    // Resolve the artifact's root path (new structure or legacy flat layout).
    // Mirrors the resolution logic in doFileToExistingRfi / doFileToExistingSub
    // so the link lands in the right place regardless of when the artifact
    // was originally logged.
    let rootPath = spDrivePath(target.spFolderUrl, spLibUrl);
    if (!rootPath) {
      const projFolderName = safeDecodeFolderUrl(selectedProject.projectFolderUrl.split("/").pop());
      const discCode = getDisciplineCode(target.discipline);
      const safeNumber = (target.number || (kind === "rfi" ? "RFI-???" : "SUB-???"))
        .replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-").trim().slice(0, 80);
      rootPath = await ensureSpFolderChain(driveId, token, projFolderName, [kind === "rfi" ? "RFIs" : "Submittals", discCode, safeNumber]);
    }
    // Per-email subfolder under /IN, so multiple emails linked to the same
    // RFI/Sub coexist without colliding on "email.html". Same pattern as the
    // project's main Emails folder.
    const uploadResult = await uploadEmailToArtifactInFolder({
      driveId, libraryUrl: spLibUrl, token, artifactRootPath: rootPath, snapItem,
    });

    // Update the artifact's links[] array to point at the email record.
    // Schema matches the PMS link format (targetSystem/targetType/targetId).
    const linkEntry = {
      id: uid(),
      targetSystem: "pms",
      targetType:   "email",
      targetId:     emailRecord.id,
      label:        "Related correspondence",
      createdAt:    new Date().toISOString(),
    };
    await applyLocalChangeAndSave(selectedProject.id, fresh => {
      const list = kind === "rfi" ? "rfis" : "submittals";
      return {
        ...fresh,
        [list]: (fresh[list] || []).map(x => x.id === targetId ? {
          ...x,
          links: [...((x.links) || []), linkEntry],
        } : x),
      };
    });

    // Audit log: a separate row for the link operation so the reconcile sweep
    // sees the secondary upload as its own filing event. Points at the
    // specific per-email subfolder where the files actually landed.
    void logFilingOp({
      project_id:    selectedProject.id,
      msg_id:        emailRecord.msgId || null,
      operation:     "email-linked-" + kind,
      sp_folder_url: uploadResult.emailFolderUrl,
      files:         (lastAttachmentUploadStats?.uploadedFiles || []),
      email_subject: emailRecord.subject || "",
      status:        "success",
    });

    return { ok: true, label: ` · 📎 linked to ${target.number || (kind === "rfi" ? "RFI" : "Submittal")}` };
  } catch (e) {
    console.warn("[link-to] secondary copy failed:", e.message);
    return { ok: false, label: ` · ⚠ link to RFI/Sub failed: ${e.message.slice(0, 100)}` };
  }
}

// Explicit "🔗 Link" action for the main-view dropdown. Auto-tagging now files the
// email on open, so users no longer click Save SP — which is what used to trigger
// the link as a side-effect. This decouples it: pick a target, click Link, repeat
// (one email can relate to several open RFIs/Subs). Ensures the email record exists
// first so there's an id to cross-link.
async function linkSelectedArtifactFromMain() {
  const sel = document.getElementById("linkToTarget");
  const linkValue = sel?.value || "";
  if (!selectedProject) { setStatus("actionStatus", "error", "Pick a project first."); return; }
  if (!linkValue) { setStatus("actionStatus", "info", "Choose an RFI or Submittal from the dropdown first."); return; }
  // withSaveGuard: this flow writes the project row (via the record save +
  // linkEmailToArtifact) and used to bypass the process-wide save lock — a
  // click during a slow auto-save raced the version counter and produced a
  // phantom "Save conflict" for the user.
  return withSaveGuard("link-artifact", async () => {
    try {
      await ensureInternetMessageId();
      let rec = findSavedEmailRecord(selectedProject, getCurrentMessageRecordId());
      if (!rec) {
        await _doSaveToProjectRecordOnly(true);  // auto-save usually did this on open
        rec = findSavedEmailRecord(selectedProject, getCurrentMessageRecordId());
      }
      if (!rec) { setStatus("actionStatus", "error", "Couldn't save this email to the project — try again."); return; }
      setStatus("actionStatus", "info", "⏳ Linking…");
      const result = await linkEmailToArtifact({ linkValue, emailRecord: rec, snapItem: emailItem });
      if (result.ok) {
        setStatus("actionStatus", "success", "✓ Linked" + (result.label || "") + ". Pick another RFI/Sub to link, or you're done.");
        if (sel) sel.value = "";                 // reset so the next pick is a fresh choice
        try { refreshLinkToTargetDropdown(); } catch {}
        try { refreshLoggedArtifactChips(); } catch {}
      } else {
        setStatus("actionStatus", "error", "✗ Couldn't link" + (result.label || "") + ".");
      }
    } catch (e) {
      setStatus("actionStatus", "error", "✗ " + humanizeError(e));
    }
  }, ["linkArtifactBtn"]);
}

function refreshLinkToTargetDropdown() {
  const row = document.getElementById("linkToRow");
  const sel = document.getElementById("linkToTarget");
  if (!row || !sel) return;
  // Remember the user's previous selection so a UI refresh doesn't blow it
  // away. We restore it at the end if the option still exists.
  const prevValue = sel.value;
  if (!selectedProject) {
    row.style.display = "none";
    sel.innerHTML = '<option value="">— Standalone (no linking) —</option>';
    return;
  }
  const openRfis = (selectedProject.rfis || []).filter(r => RFI_OPEN_STATUSES.has(r?.status || "Open"));
  const openSubs = (selectedProject.submittals || []).filter(s => SUB_OPEN_STATUSES.has(s?.status || "Received"));
  if (openRfis.length === 0 && openSubs.length === 0) {
    row.style.display = "none";
    sel.innerHTML = '<option value="">— Standalone (no linking) —</option>';
    return;
  }
  const opts = ['<option value="">— Standalone (no linking) —</option>'];
  if (openRfis.length) {
    opts.push('<optgroup label="Open RFIs">');
    for (const r of openRfis) {
      const label = `${r.number}${r.title ? " — " + r.title.slice(0, 50) : ""}`;
      opts.push(`<option value="rfi:${r.id}">🔵 ${escHtml(label)}</option>`);
    }
    opts.push('</optgroup>');
  }
  if (openSubs.length) {
    opts.push('<optgroup label="Open Submittals">');
    for (const s of openSubs) {
      const label = `${s.number}${s.description ? " — " + s.description.slice(0, 50) : ""}`;
      opts.push(`<option value="sub:${s.id}">📋 ${escHtml(label)}</option>`);
    }
    opts.push('</optgroup>');
  }
  sel.innerHTML = opts.join("");
  // Restore previous selection if still valid
  if (prevValue && sel.querySelector(`option[value="${prevValue}"]`)) {
    sel.value = prevValue;
  }
  row.style.display = "block";
}

// ── Send to Claude for review (submittal-rfi-review skill) ──────────────────
// Mirrors the PMS jobcard's reviewSeatUrl word-for-word: a prefilled
// claude.ai/new URL that has the user's OWN Claude seat read the just-logged
// RFI/submittal via the Setty PMS connector, review it, and save the suggested
// response/stamp with save_ca_review so it lands back in the PMS for sign-off.
// Same $0 URL hand-off pattern as the Ask Claude menu — no API key, no secrets.
// kind is "rfi" | "sub"; record is the raw rfis[]/submittals[] entry.
function buildCaReviewSeatUrl(kind, record) {
  const project = selectedProject || {};
  const isRFI = kind === "rfi";
  const projLabel = (project.name || "Project") + (project.projectNumber ? " (" + project.projectNumber + ")" : "");
  const subject = (isRFI ? record.title : record.description) || "";
  return "https://claude.ai/new?q=" + encodeURIComponent([
    "Review this " + (isRFI ? "RFI" : "submittal") + " for " + projLabel + ": " + (record.number || "(unnumbered)") + (subject ? " — \"" + subject + "\"" : "") + ".",
    "",
    "Use the Setty PMS connector and the submittal-rfi-review skill: start with get_ca_review_packet for it (one call: it marks the review as under way in the PMS and returns the item, its filed attachments with their text, the sheets it names and the governing spec section; if that tool is not available, call mark_ca_review_started first and then read_rfi_submittal), review it against the current issued drawing set and the governing spec section, then save the suggested " + (isRFI ? "response" : "response and stamp") + ", internal notes, and cost/scope red flags with save_ca_review so they appear in the PMS for my sign-off." + (record.spFolderUrl ? " The contractor's " + (isRFI ? "attachments are" : "cut sheet and attachments are") + " filed in the item's SharePoint folder: " + record.spFolderUrl + " — open it with list_project_documents {projectNumber, folderUrl} (look under IN)" : " The contractor's " + (isRFI ? "attachments" : "cut sheet and attachments") + " are filed in the item's SharePoint folder (read_rfi_submittal returns spFolderUrl; open it with list_project_documents {projectNumber, folderUrl}, look under IN)") + (isRFI ? "." : ", read the cut sheet with read_document and render the marked page with view_drawing DIRECT mode to confirm the MARKED selection — what's circled/highlighted/checked — against the spec and schedule basis of design; the marking is what you're reviewing, not just the notification metadata. Ask me to attach the PDF only if the folder has no cut sheet.") + " If it isn't logged in the PMS yet, backfill it from the filed PDF or notification email first with backload_ca_item." + CA_REVIEWER_QUESTIONS_ASK,
  ].join("\n"));
}
// The reviewer reads the saved review (this pane, the PMS item window, the
// assignment email), not the Claude chat: the chat is usually the person who
// logged the item. Same sentence as the PMS (CA_REVIEWER_QUESTIONS_ASK).
const CA_REVIEWER_QUESTIONS_ASK = " The reviewing engineer will usually not read this chat, only what you save: put every question they have to answer in save_ca_review's reviewerQuestions (they show in the PMS item window and the assignment email), not only in your reply here.";
// Chip-button handler: resolve the artifact by id in the selected project's
// cache and open the review seat. Works for both just-logged and older items.
function openClaudeCaReview(id) {
  if (!selectedProject) return;
  const r = (selectedProject.rfis || []).find(x => x.id === id);
  const s = r ? null : (selectedProject.submittals || []).find(x => x.id === id);
  if (!r && !s) { setStatus("actionStatus", "error", "Could not find that RFI/Submittal in the project cache."); return; }
  sendCaReview(r ? "rfi" : "sub", id);
}
// ── Assign from the chip row ────────────────────────────────────────────────
// Inline picker under the "Logged as" chip: tick the engineers, save
// assignedTo on the item and open the assignment email in Outlook. Policy
// (same as the PMS and the Tracker): the item goes to an engineer with the
// Claude review already on it — no review yet → warn, offer Send to Claude,
// and let the person assign anyway. `force` is the "Assign anyway" re-render.
// assignEmailed {at, by, to[]} on the item: the assignment email was made (the
// PMS and the Tracker write and read the same field; nobody can see Send).
// Returns true once the mark is saved. A refused save is tried again twice
// (after 3 s and 15 s): on 2026-12-23 the database refused saves for a few
// minutes, four emails went out and their marks were lost without a word. The
// caller tells the person when it still could not be saved.
const CA_MARK_RETRY_MS = [3000, 15000];
const CA_MARK_NOT_SAVED = "The email is open in Outlook, but the PMS could not record that it was made (the save failed), so the item will read \"Not emailed yet\". Send the email as usual; when the PMS is saving again, open the item there and use Email, Assign to the team, then discard that second draft.";
async function caMarkAssignEmailed(kind, id, ids) {
  if (!selectedProject || !id || !(ids || []).length) return true;
  const projectId = selectedProject.id;
  const stamp = { at: new Date().toISOString(), by: (msalAccount && (msalAccount.name || msalAccount.username)) || "(unknown)", to: ids };
  for (let attempt = 0; ; attempt++) {
    try {
      await applyLocalChangeAndSave(projectId, (p) => {
        const key = _caListKey(kind);
        // Same rule as the PMS and the Tracker (caStatusAfterEmailed): a submittal
        // still "Received" moves to "Under Review"; any other status, and every
        // RFI, is left as it is.
        p[key] = (p[key] || []).map(r => r.id !== id ? r
          : { ...r, assignEmailed: stamp, ...(kind !== "rfi" && r.status === "Received" ? { status: "Under Review" } : {}) });
        return p;
      });
      return true;
    } catch (e) {
      console.warn("[assign-emailed] not recorded (try " + (attempt + 1) + "):", e.message);
      if (attempt >= CA_MARK_RETRY_MS.length) return false;
      await new Promise(r => setTimeout(r, CA_MARK_RETRY_MS[attempt]));
    }
  }
}
// "sent" | "partial" (someone was assigned after the email) | "none".
function caAssignEmailState(item) {
  const ids = (item && item.assignedTo) || []; const e = item && item.assignEmailed;
  if (!e || !e.at || !ids.length) return { state: "none", date: "" };
  const d = String(e.at).slice(0, 10).split("-");
  return { state: ids.some(id => !(e.to || []).includes(id)) ? "partial" : "sent", date: d.length === 3 ? d[1] + "/" + d[2] : "" };
}
function openChipAssignPanel(kind, id, force) {
  const container = document.getElementById("loggedAsArtifactChips");
  const panel = container && container.querySelector(`[data-assign-panel="${CSS.escape(id)}"]`);
  const record = _caFindRecord(kind, id);
  if (!panel || !record || !selectedProject) return;
  // Second click on the same button folds the panel away.
  if (panel.style.display !== "none" && !force) { panel.style.display = "none"; panel.innerHTML = ""; return; }
  const isRFI = kind === "rfi";
  const team = (selectedProject.teamMembers || []).filter(m => m && (m.name || m.role) && m.id);
  const current = new Set(Array.isArray(record.assignedTo) ? record.assignedTo : []);
  const box = "border:1px solid var(--border-strong);border-radius:8px;padding:8px 10px;margin:4px 0 2px;background:var(--primary-soft);font-size:12px;";
  if (!record.aiReview && !force) {
    const st = caAiState(record);
    const waiting = caAiWaiting(record);
    panel.innerHTML =
      `<div style="${box}border-color:#e0b252;background:var(--warn-bg);color:var(--warn);">` +
        `<div style="margin-bottom:6px;">🤖 No Claude review on this ${isRFI ? "RFI" : "submittal"} yet${waiting ? " (sent " + escHtml(caAgoLabel(st.mins)) + ", still waiting)" : ""}. ` +
        `Send it for review first, so the engineer opens it with the red flags and a drafted ${isRFI ? "answer" : "stamp"} already on it.</div>` +
        `<div style="display:flex;gap:8px;flex-wrap:wrap;">` +
          `<button type="button" data-assign="send" style="background:#374151;color:#fff;border:none;border-radius:6px;padding:4px 10px;font-size:11px;font-weight:600;cursor:pointer;">🤖 ${waiting ? "Re-send to Claude" : "Send to Claude"}</button>` +
          `<button type="button" data-assign="anyway" title="Open the picker without a Claude review on the item" style="background:none;color:var(--warn);border:1px solid #e0b252;border-radius:6px;padding:4px 10px;font-size:11px;font-weight:600;cursor:pointer;">Assign anyway</button>` +
          `<button type="button" data-assign="cancel" style="background:none;color:var(--text-soft);border:none;font-size:11px;cursor:pointer;">Cancel</button>` +
        `</div>` +
      `</div>`;
    panel.style.display = "block";
    panel.querySelector('[data-assign="send"]').onclick = () => { panel.style.display = "none"; panel.innerHTML = ""; sendCaReview(kind, id); };
    panel.querySelector('[data-assign="anyway"]').onclick = () => openChipAssignPanel(kind, id, true);
    panel.querySelector('[data-assign="cancel"]').onclick = () => { panel.style.display = "none"; panel.innerHTML = ""; };
    return;
  }
  const rows = chipAssignRowsHtml(team, current);
  panel.innerHTML =
    `<div style="${box}">` +
      `<div style="display:flex;flex-wrap:wrap;align-items:flex-start;justify-content:space-between;gap:2px 8px;margin-bottom:4px;">` +
        `<div style="font-weight:700;flex:1 1 150px;min-width:0;">Assign ${escHtml(record.number || "")} to ${isRFI ? "(tick everyone who owns the answer)" : "(tick everyone who reviews it)"}</div>` +
        `<button type="button" data-assign="refresh" title="Re-read this project's team from the PMS (after adding someone there)" style="flex:none;background:none;border:none;color:var(--primary);font-size:11px;font-weight:600;cursor:pointer;padding:0;white-space:nowrap;">↻ Refresh team</button>` +
      `</div>` +
      `<div data-assign="list">${rows}</div>` +
      `<div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-top:8px;">` +
        `<button type="button" data-assign="save" ${team.length ? "" : "disabled"} style="background:#1e40af;color:#fff;border:none;border-radius:6px;padding:5px 12px;font-size:11px;font-weight:600;cursor:pointer;">✉ Save & open email</button>` +
        `<button type="button" data-assign="cancel" style="background:none;color:var(--text-soft);border:none;font-size:11px;cursor:pointer;">Cancel</button>` +
        `<span data-assign="note" style="font-size:11px;color:var(--text-soft);">${record.aiReview ? "The email carries the question, the Claude review and the how-to." : "No Claude review on the item, so the email carries the question and the how-to only."}</span>` +
      `</div>` +
    `</div>`;
  panel.style.display = "block";
  panel.querySelector('[data-assign="refresh"]').onclick = () => syncSelectedProjectTeam({ force: true, announce: true });
  // Opening the picker is the moment a stale roster hurts, so re-read it now.
  // The list repaints in place (ticks kept) if the PMS has someone new.
  syncSelectedProjectTeam();
  panel.querySelector('[data-assign="cancel"]').onclick = () => { panel.style.display = "none"; panel.innerHTML = ""; };
  panel.querySelector('[data-assign="save"]').onclick = async (ev) => {
    const btn = ev.currentTarget;
    const ids = [...panel.querySelectorAll('[data-assign="list"] input[type="checkbox"]:checked')].map(c => c.value);
    const note = panel.querySelector('[data-assign="note"]');
    if (!ids.length) { if (note) note.textContent = "Tick at least one person."; return; }
    btn.disabled = true; btn.textContent = "Saving…";
    try {
      await applyLocalChangeAndSave(selectedProject.id, (p) => {
        const key = _caListKey(kind);
        p[key] = (p[key] || []).map(r => r.id === id ? { ...r, assignedTo: ids } : r);
        return p;
      });
    } catch (e) {
      btn.disabled = false; btn.textContent = "✉ Save & open email";
      if (note) note.textContent = "✗ " + (e.message || "Save failed");
      return;
    }
    const fresh = _caFindRecord(kind, id) || record;
    const recips = assigneeRecipients(ids, selectedProject);
    if (!recips.length) {
      setStatus("actionStatus", "success", `Assigned ${fresh.number || ""} — nobody ticked has an email on file, so no draft was opened.`);
      refreshLoggedArtifactChips();
      return;
    }
    const subject = caAssignSubject(isRFI, fresh.number, isRFI ? fresh.title : fresh.description, selectedProject);
    const htmlBody = isRFI
      ? buildRfiAssignmentEmailHtml({ rfi: fresh, project: selectedProject, assignee: recips[0], inFolderUrl: fresh.spFolderUrl })
      : buildSubAssignmentEmailHtml({ sub: fresh, project: selectedProject, assignee: recips[0], inFolderUrl: fresh.spFolderUrl });
    const ok = openComposeDraft({ toList: recips, subject, htmlBody });
    // Say the email is open before the mark is saved: a refused save is retried for up to 18 s.
    if (ok) setStatus("actionStatus", "success", `Assigned ${fresh.number || ""} to ${recips.map(r => r.name).join(", ")} — the email is open in Outlook; read it over and send.`);
    else setStatus("actionStatus", "error", `Assigned ${fresh.number || ""}, but Outlook could not open the draft. Open the item in the PMS and use Email → Assignment there.`);
    if (ok && !(await caMarkAssignEmailed(kind, id, ids))) setStatus("actionStatus", "error", CA_MARK_NOT_SAVED);
    refreshLoggedArtifactChips();
  };
}
// The tick-list inside the assign picker. `checked` is a Set of member ids.
function chipAssignRowsHtml(team, checked) {
  if (!team.length) return `<span style="color:var(--text-soft);">No team members on this project yet — add them in the PMS, then click ↻ Refresh team.</span>`;
  return team.map(m => `<label style="display:flex;align-items:center;gap:6px;margin:2px 0;cursor:pointer;"><input type="checkbox" value="${escHtml(m.id)}"${checked.has(m.id) ? " checked" : ""}> ${staffFaceHtml(m, 20)} ${escHtml(m.name || m.role || "Unnamed")}${m.role && m.name ? ` <span style="color:var(--text-soft);">· ${escHtml(m.role)}</span>` : ""}${m.email ? "" : ` <span style="color:var(--warn);font-size:10px;">(no email on file)</span>`}</label>`).join("");
}
// Repaint every open assign picker from the current roster, keeping the ticks
// the person has already made (a re-read must never undo their choices).
function repaintOpenAssignPanels() {
  const container = document.getElementById("loggedAsArtifactChips");
  if (!container || !selectedProject) return;
  const team = (selectedProject.teamMembers || []).filter(m => m && (m.name || m.role) && m.id);
  for (const list of container.querySelectorAll('[data-assign="list"]')) {
    const checked = new Set([...list.querySelectorAll('input[type="checkbox"]:checked')].map(c => c.value));
    list.innerHTML = chipAssignRowsHtml(team, checked);
    const save = list.parentElement && list.parentElement.querySelector('[data-assign="save"]');
    if (save && save.textContent.indexOf("Saving") < 0) save.disabled = !team.length;
  }
}
// Render the "Logged as RFI-XXX / SUB-XXX" chips on the main view. Chips link
// to the SharePoint folder when one is stored. Open RFIs/Submittals also get
// a "Log Response" / "Log Review" button and a "Send to Claude" review button
// rendered below the chip so the user can finish the workflow in one click.
// Hidden when nothing applies.
// When an RFI/Submittal chip is showing for the current email, the link-to
// dropdown, save buttons, and Log as RFI/Sub buttons become redundant — the
// email is already filed and linked. Hide them. Restoration is automatic:
// the underlying managers (refreshEmailSavedIndicator, refreshLinkToTargetDropdown)
// always run before this on the next item change, setting their own visibility
// before this function gets a chance to override.
function _applyChipPresenceUiToggles(hasChips) {
  if (!hasChips) return; // no-op — let the upstream managers own the visible state
  const ids = ["linkToRow", "logRfiBtn", "logSubBtn"];
  for (const id of ids) {
    const el = document.getElementById(id);
    if (el) el.style.display = "none";
  }
  for (const sel of [".save-row", ".save-row-caption"]) {
    const el = document.querySelector(sel);
    if (el) el.style.display = "none";
  }
  // The green "Logged to project record" card says nothing the chip does not.
  // It stays only while it carries "Have Claude read the attachments" (or the
  // saved read), which is offered nowhere else. Emails with no RFI or
  // submittal chip keep the card as before.
  const card = document.getElementById("saveConfirmation");
  if (card) {
    const shown = (id) => { const el = card.querySelector(id); return !!el && el.style.display !== "none" && el.style.display !== ""; };
    if (!shown("#scReadAttachmentsLink") && !shown("#scClaudeReadLink")) card.style.display = "none";
  }
}
// One email often carries several submittals (a transmittal) or RFIs. The chip
// row hides the "Log as RFI / Submittal" buttons, which used to leave no way to
// log a second item once the first was saved and the pane was back on the main
// view. This row is that way. The kind already logged from this email is
// offered first. Same phase rule as the Log buttons.
function logAnotherRowHtml(artifacts, inCA) {
  if (!inCA || !Array.isArray(artifacts) || artifacts.length === 0) return "";
  const kinds = artifacts.some(a => a.kind === "sub") && !artifacts.some(a => a.kind === "rfi") ? ["sub", "rfi"]
    : artifacts.some(a => a.kind === "rfi") && !artifacts.some(a => a.kind === "sub") ? ["rfi", "sub"]
    : [artifacts[artifacts.length - 1].kind === "rfi" ? "rfi" : "sub", artifacts[artifacts.length - 1].kind === "rfi" ? "sub" : "rfi"];
  const style = "background:none;color:var(--primary);border:1px dashed var(--border-strong);border-radius:6px;padding:4px 10px;font-size:11px;font-weight:600;cursor:pointer;";
  const btn = k => `<button type="button" data-action="${k === "rfi" ? "log-another-rfi" : "log-another-sub"}" title="Opens the ${k === "rfi" ? "RFI" : "submittal"} form again for this same email. The one already logged is not changed." style="${style}">➕ Log another ${k === "rfi" ? "RFI" : "submittal"}</button>`;
  return `<div style="display:flex;align-items:center;flex-wrap:wrap;gap:6px;">` +
    `<span style="font-size:11px;color:var(--text-soft);">More than one in this email?</span>` +
    kinds.map(btn).join("") + `</div>`;
}
function refreshLoggedArtifactChips() {
  try { refreshOpenActionItemChips(); } catch (e) { console.warn("[action-chips]", e.message); }
  const container = document.getElementById("loggedAsArtifactChips");
  if (!container) return;
  if (!selectedProject || !emailItem?.itemId) {
    container.innerHTML = "";
    container.style.display = "none";
    _applyChipPresenceUiToggles(false);
    return;
  }
  const artifacts = getLoggedRfiSubArtifacts(selectedProject);
  if (artifacts.length === 0) {
    container.innerHTML = "";
    container.style.display = "none";
    _applyChipPresenceUiToggles(false);
    return;
  }
  _applyChipPresenceUiToggles(true);
  // Switch container to a column layout so each artifact's chip + (optional)
  // action button stack vertically.
  container.style.display = "flex";
  container.style.flexDirection = "column";
  container.style.gap = "6px";
  // Build per-artifact rows. Each row is chip + optional action button.
  // Action buttons are bound via event delegation below (one listener on the
  // container handles all clicks via data-action attributes).
  const rowsHtml = artifacts.map(a => {
    const dateStr = a.date
      ? new Date(a.date).toLocaleDateString("en-US", { month: "short", day: "numeric" })
      : "earlier";
    const icon = a.kind === "rfi" ? "🔵" : "📋";
    const bg = a.kind === "rfi" ? "#dbeafe" : "#ede9fe";
    const border = a.kind === "rfi" ? "#93c5fd" : "#c4b5fd";
    const color = a.kind === "rfi" ? "#1e3a8a" : "#5b21b6";
    const statusLabel = a.status && a.status !== "Open" && a.status !== "Received"
      ? ` · ${a.status}`
      : "";
    // "Logged as" for the email the RFI/Sub was originally created from;
    // "Linked to" for emails added via the Link to dropdown after the fact.
    const verb = a.relationship === "linked" ? "Linked to" : a.relationship === "assigned" ? "Assignment for" : "Logged as";
    const isOpen = a.kind === "rfi"
      ? RFI_OPEN_STATUSES.has(a.status)
      : SUB_OPEN_STATUSES.has(a.status);
    // "review waiting" only means something while the item is still open. Once
    // it is responded or returned the status is the news, so the chip says
    // only that.
    const label = `${icon} ${verb} ${a.number}${a.title ? " — " + a.title.slice(0, 40) : ""} on ${dateStr}${statusLabel}${a.aiReview && isOpen ? " · 🤖 review waiting" : ""}`;
    const safeLabel = label.replace(/</g, "&lt;").replace(/>/g, "&gt;");
    // Every chip opens the item in the PMS (the SharePoint folder only when the
    // project has no id yet). There is no separate "Open in PMS" link below;
    // the item's folder has its own small link beside the chip.
    const chipUrl = selectedProject.id
      ? PMS_PROJECT_BASE_URL + encodeURIComponent(selectedProject.id) + ":" + (a.kind === "rfi" ? "rfi" : "submittal") + ":" + encodeURIComponent(a.number || "")
      : (a.spFolderUrl || "");
    let chipHtml;
    if (chipUrl) {
      const safeUrl = chipUrl.replace(/"/g, "&quot;");
      chipHtml = `<a href="${safeUrl}" target="_blank" rel="noreferrer" style="display:inline-flex;align-items:center;padding:4px 10px;border-radius:12px;background:${bg};border:1px solid ${border};color:${color};font-size:11px;font-weight:600;text-decoration:none;max-width:100%;box-sizing:border-box;overflow-wrap:anywhere;">${safeLabel}</a>`;
    } else {
      chipHtml = `<span style="display:inline-flex;align-items:center;padding:4px 10px;border-radius:12px;background:${bg};border:1px solid ${border};color:${color};font-size:11px;font-weight:600;max-width:100%;box-sizing:border-box;overflow-wrap:anywhere;">${safeLabel}</span>`;
    }
    // A small link to the item's SharePoint folder, beside the chip (the chip
    // itself opens the item in the PMS). Left out when the chip already is the
    // folder link, or the item has no folder.
    const folderHtml = a.spFolderUrl && a.spFolderUrl !== chipUrl
      ? `<a href="${a.spFolderUrl.replace(/"/g, "&quot;")}" target="_blank" rel="noreferrer" title="Open this ${a.kind === "rfi" ? "RFI" : "submittal"}'s SharePoint folder" style="font-size:11px;font-weight:600;color:var(--primary);text-decoration:none;white-space:nowrap;">📁 Folder</a>`
      : "";
    // Action button — only for open artifacts.
    let actionHtml = "";
    if (isOpen) {
      const action = a.kind === "rfi" ? "log-rfi-response" : "log-sub-review";
      const label  = a.kind === "rfi" ? "📤 Log Response"  : "📤 Log Review";
      const btnColor = a.kind === "rfi" ? "#1e40af" : "#6d28d9";
      const idAttr = a.id.replace(/"/g, "&quot;");
      actionHtml = `<button data-action="${action}" data-id="${idAttr}" style="align-self:flex-start;background:${btnColor};color:white;border:none;border-radius:6px;padding:5px 12px;font-size:11px;font-weight:600;cursor:pointer;margin-left:6px;">${label}</button>` +
        // Once the review is saved the chip says "review waiting" and this button
        // goes: Re-review is inside Log Response / Log Review, on the review itself.
        (a.aiState === "ready" ? "" : `<button data-action="claude-ca-review" data-id="${idAttr}" title="Opens your Claude seat prefilled to review this ${a.kind === "rfi" ? "RFI" : "submittal"} and save a suggested ${a.kind === "rfi" ? "response" : "response + stamp"} back to the PMS" style="align-self:flex-start;background:#374151;color:white;border:none;border-radius:6px;padding:5px 12px;font-size:11px;font-weight:600;cursor:pointer;">${a.aiState === "reviewing" ? "🤖 Claude is reviewing…" : a.aiState === "stalled" ? "⏳ Claude stalled · re-send" : a.aiState === "notstarted" ? "⏳ Claude hasn't started · re-send" : a.aiState === "waiting" ? "⏳ Waiting for Claude · re-send" : "🤖 Send to Claude"}</button>`);
    }
    // Open items also get the assignment action, so the
    // person who logged the item can hand it to an engineer from Outlook once
    // the Claude review is on it (same policy as the PMS and the Tracker).
    let assignHtml = "";
    if (isOpen) {
      const idAttr = a.id.replace(/"/g, "&quot;");
      const assignees = (a.assignedTo || []).map(id => (selectedProject.teamMembers || []).find(m => m.id === id)).filter(Boolean);
      const names = assignees.map(m => m.name || m.role || "").filter(Boolean);
      const who = names.length
        ? `<span style="font-size:11px;color:var(--text-soft);display:inline-flex;align-items:center;gap:4px;">→ <span class="staff-faces">${assignees.slice(0, 4).map(m => staffFaceHtml(m, 18)).join("")}</span>${escHtml(names.join(", "))}</span>`
        : "";
      assignHtml =
        `<div style="display:flex;align-items:center;flex-wrap:wrap;gap:8px;margin-left:4px;">` +
          `<button type="button" data-action="assign-ca" data-kind="${a.kind}" data-id="${idAttr}" title="Pick who answers this ${a.kind === "rfi" ? "RFI" : "submittal"}, save it on the item and open the assignment email in Outlook" style="background:none;color:var(--primary);border:1px solid var(--border-strong);border-radius:6px;padding:4px 10px;font-size:11px;font-weight:600;cursor:pointer;">✉ ${names.length ? "Reassign / email…" : "Assign…"}</button>` +
          who +
          (() => { const st = caAssignEmailState(a);
            return st.state === "sent" ? `<span title="The assignment email was made. This does not show that Send was pressed." style="font-size:11px;font-weight:600;color:var(--success, #15803d);">✉ Emailed ${escHtml(st.date)}</span>`
              : st.state === "partial" ? `<span title="Someone was assigned after the email was made." style="font-size:11px;font-weight:600;color:var(--warn);">✉ Emailed ${escHtml(st.date)}, not everyone</span>`
              : names.length ? `<span style="font-size:11px;color:var(--text-soft);">Not emailed yet</span>` : ""; })() +
        `</div>` +
        `<div data-assign-panel="${idAttr}" style="display:none;flex-basis:100%;min-width:0;"></div>`;
    }
    return `<div style="display:flex;align-items:center;flex-wrap:wrap;gap:6px;">${chipHtml}${folderHtml}${actionHtml}${assignHtml}</div>`;
  });
  container.innerHTML = rowsHtml.join("") +
    logAnotherRowHtml(artifacts, selectedProject.status === "In Construction Administration");
  // Event delegation: one click listener handles all action buttons.
  // Re-binding every refresh is fine since innerHTML wiped previous handlers.
  container.onclick = (ev) => {
    const btn = ev.target.closest("button[data-action]");
    if (!btn) return;
    const action = btn.getAttribute("data-action");
    const id = btn.getAttribute("data-id");
    if (action === "log-rfi-response") openRfiResponseView(id);
    else if (action === "log-sub-review") openSubReviewView(id);
    else if (action === "claude-ca-review") openClaudeCaReview(id);
    else if (action === "assign-ca") openChipAssignPanel(btn.getAttribute("data-kind"), id);
    else if (action === "log-another-rfi") { prefillRfi(); showView("rfiView"); }
    else if (action === "log-another-sub") { prefillSub(); showView("subView"); }
  };
  // Chips present → the email is logged; the portal banner must not offer it again.
  try { renderPortalIntakeBanner(); } catch (e) {}
}
// ── Open action items (project-level) ────────────────────────────────────────
// Friendly short date for UI rows and chips: "Tue 8/18", adding a 2-digit year
// only when it isn't this year ("Tue 8/18/27"). Weekday answers "how soon?" at
// a glance — better than "Aug 18" or a raw ISO "2026-08-07" in tight UI.
// Date-only ISO strings get "T00:00:00" so they parse at LOCAL midnight; bare
// new Date("2026-08-18") is UTC midnight, which renders as the previous day
// (and the wrong weekday) anywhere west of Greenwich. Unparseable → raw string.
function friendlyDate(d) {
  if (!d) return "";
  try {
    const dt = new Date(/^\d{4}-\d{2}-\d{2}$/.test(d) ? d + "T00:00:00" : d);
    if (isNaN(dt)) return String(d);
    let out = dt.toLocaleDateString("en-US", { weekday: "short" }) +
      " " + (dt.getMonth() + 1) + "/" + dt.getDate();
    if (dt.getFullYear() !== new Date().getFullYear()) out += "/" + String(dt.getFullYear()).slice(-2);
    return out;
  } catch { return String(d); }
}
// Surfaces the tagged project's open action items as chips with a "Mark Done"
// button — mirrors refreshLoggedArtifactChips so the user can close items from
// the email they're working. Capped so it stays compact.
const OPEN_ACTION_ITEM_CHIP_CAP = 5;
function isOpenActionItem(n) {
  return !!n && (n.actionItem || n.category === "Action Item") && (n.actionStatus || "open") !== "done";
}
function refreshOpenActionItemChips() {
  const container = document.getElementById("openActionItemChips");
  if (!container) return;
  const open = selectedProject ? (selectedProject.notes || []).filter(isOpenActionItem) : [];
  if (open.length === 0) { container.innerHTML = ""; container.style.display = "none"; return; }
  container.style.display = "flex";
  const shown = open.slice(0, OPEN_ACTION_ITEM_CHIP_CAP);
  const rows = shown.map(n => {
    const task = ((n.body || "").split("\n")[0] || "Action item").slice(0, 56);
    const owner = n.actionOwner || n.owner || "";
    const due = friendlyDate(n.actionDueDate || n.dueDate || "");
    const meta = [owner, due].filter(Boolean).join(" · ");
    const label = ("✅ " + task + (meta ? "  (" + meta + ")" : "")).replace(/</g, "&lt;").replace(/>/g, "&gt;");
    const idAttr = String(n.id).replace(/"/g, "&quot;");
    const chip = `<span style="display:inline-flex;align-items:center;padding:4px 10px;border-radius:12px;background:#fef3c7;border:1px solid #fcd34d;color:#92400e;font-size:11px;font-weight:600;">${label}</span>`;
    const btn = `<button data-action="mark-action-done" data-id="${idAttr}" style="align-self:flex-start;background:#b45309;color:white;border:none;border-radius:6px;padding:5px 12px;font-size:11px;font-weight:600;cursor:pointer;margin-left:6px;">✓ Mark Done</button>`;
    return `<div style="display:flex;align-items:center;flex-wrap:wrap;gap:6px;">${chip}${btn}</div>`;
  });
  if (open.length > shown.length) {
    rows.push(`<div style="font-size:11px;color:#64748b;padding-left:4px;">+${open.length - shown.length} more open (manage in PMS)</div>`);
  }
  container.innerHTML = rows.join("");
  container.onclick = (ev) => {
    const btn = ev.target.closest("button[data-action='mark-action-done']");
    if (btn) void markActionItemDone(btn.getAttribute("data-id"));
  };
}
async function markActionItemDone(noteId) {
  if (!selectedProject || !noteId) return;
  if (saveLockBusy("actionStatus")) return;
  _takeSaveLock("closing an action item");
  setStatus("actionStatus", "info", "⏳ Closing action item…");
  try {
    await applyLocalChangeAndSave(selectedProject.id, fresh => ({
      ...fresh,
      notes: (fresh.notes || []).map(n =>
        n.id === noteId
          ? { ...n, actionStatus: "done", status: "Done", updatedAt: new Date().toISOString() }
          : n),
    }));
    setStatus("actionStatus", "success", "✓ Action item closed.");
    refreshOpenActionItemChips();
  } catch (e) {
    setStatus("actionStatus", "error", "✗ " + humanizeError(e));
  } finally {
    _releaseSaveLock();
  }
}

function refreshEmailSavedIndicator(animate = false) {
  const btnSharePoint = document.getElementById("saveSpBtn");
  const btnRecordOnly = document.getElementById("saveRecordBtn");
  const saveRow = document.querySelector(".save-row");
  const saveCapRow = document.querySelector(".save-row-caption");
  const confirmation = document.getElementById("saveConfirmation");
  if (!btnSharePoint || !btnRecordOnly) return;
  refreshProposalIntakeRow();

  // Default — buttons visible, confirmation hidden. Reset button text/state.
  if (saveRow) saveRow.style.display = "";
  if (saveCapRow) saveCapRow.style.display = "";
  if (confirmation) confirmation.style.display = "none";
  btnSharePoint.disabled = false;
  btnRecordOnly.disabled = false;
  const attCount = emailFileAttachmentCount();
  btnSharePoint.textContent = (attCount && attCount > 0)
    ? `📁 Save to SharePoint · ${attCount} file${attCount > 1 ? "s" : ""}`
    : "📁 Save to SharePoint";
  btnRecordOnly.textContent = "🗂️ Save to Project";

  if (!selectedProject || !emailItem?.itemId) {
    applyEmailFlowEmphasis();
    try { refreshLoggedArtifactChips(); } catch {}
    return;
  }
  const existing = findSavedEmailRecord(selectedProject, getCurrentMessageRecordId());
  if (!existing) {
    applyEmailFlowEmphasis();
    try { refreshLoggedArtifactChips(); } catch {}
    return;
  }
  // The open email is filed to selectedProject → stamp the "filed" chips. Idempotent
  // + guarded so it runs once per item/project; covers the quiet auto-save-on-tag path
  // (which skips recordSaveAndCelebrate), explicit saves, and re-opening filed mail.
  const _stampKey = emailItem.itemId + "|" + selectedProject.id;
  if (_stampKey !== _lastStampedKey) { _lastStampedKey = _stampKey; void stampProjectCategory(selectedProject); }

  // Record is logged. Keep the Save to SharePoint button ONLY when there are
  // attachments not yet filed there; otherwise collapse to the "✓ logged" card.
  const wasFiledToSharePoint = !!existing.spFolderUrl;
  const hasAttachments = !!existing.hasAttachments || (attCount && attCount > 0);
  if (!wasFiledToSharePoint && hasAttachments) {
    applyEmailFlowEmphasis(); // keeps the SharePoint button visible for attachments
    if (confirmation) confirmation.style.display = "none";
    const _by = formatLoggedByName(existing.savedBy);
    setStatus("actionStatus", "success", "✓ Logged" + (_by ? " by " + _by : " to project record") + " — Save attachments to SharePoint below.");
    try { refreshLoggedArtifactChips(); } catch {}
    return;
  }
  // Filed to SharePoint, or nothing to file → collapse into the "✓ logged" card.
  if (saveRow) saveRow.style.display = "none";
  if (saveCapRow) saveCapRow.style.display = "none";

  const savedDate = existing.savedAt
    ? new Date(existing.savedAt).toLocaleDateString("en-US", { month: "short", day: "numeric", year: "numeric" })
    : "earlier";
  const loggedLabels = getLoggedEmailArtifactLabels(selectedProject);

  const primary = wasFiledToSharePoint
    ? "Saved to SharePoint + project record"
    : "Logged to project record";
  const loggedBy = formatLoggedByName(existing.savedBy);
  const secondaryParts = [loggedBy ? `Logged by ${loggedBy} · ${savedDate}` : `Filed ${savedDate}`];
  if (wasFiledToSharePoint && attCount && attCount > 0) {
    secondaryParts.push(`${attCount} file${attCount > 1 ? "s" : ""}`);
  } else if (!wasFiledToSharePoint && attCount && attCount > 0) {
    secondaryParts.push(`${attCount} attachment${attCount > 1 ? "s" : ""} not filed`);
  }
  if (loggedLabels.length) {
    secondaryParts.push(`also logged as ${loggedLabels.join(", ")}`);
  }
  // Append the once-per-day greeting if pending. Cleared after one read so it
  // shows immediately after the save and never again on subsequent re-opens.
  if (_pendingDayGreeting) {
    secondaryParts.push(_pendingDayGreeting);
    _pendingDayGreeting = "";
  }
  // Same pattern for content/age-aware quips — fires once after the save.
  if (_pendingContentQuip) {
    secondaryParts.push(_pendingContentQuip);
    _pendingContentQuip = "";
  }

  if (confirmation) {
    const primaryEl = confirmation.querySelector(".sc-primary");
    const secondaryEl = confirmation.querySelector(".sc-secondary");
    const linkEl = confirmation.querySelector("#scSharePointLink");
    if (primaryEl) primaryEl.textContent = primary;
    if (secondaryEl) secondaryEl.textContent = secondaryParts.join(" · ");
    // SharePoint folder link — surfaces only when the email was actually filed
    // there. openExternalUrl handles Outlook's pop-out semantics; a bare
    // target="_blank" works in Outlook web but not always in desktop.
    if (linkEl) {
      if (wasFiledToSharePoint && existing.spFolderUrl) {
        linkEl.style.display = "inline-flex";
        linkEl.onclick = (e) => { e.preventDefault(); openExternalUrl(existing.spFolderUrl); };
      } else {
        linkEl.style.display = "none";
        linkEl.onclick = null;
      }
    }
    // "Have Claude read the attachments" sits on this card, beside the folder
    // link: only once the files are in SharePoint (Claude reads them there) and
    // only on an awarded project (a pipeline project has the proposal row).
    const readEl = confirmation.querySelector("#scReadAttachmentsLink");
    if (readEl) {
      const projAtDraw = selectedProject;
      if (wasFiledToSharePoint && attCount && attCount > 0 && isProjectAwarded(projAtDraw)) {
        readEl.style.display = "flex";
        readEl.onclick = (e) => { e.preventDefault(); openExternalUrl(attachmentsReadUrl(projAtDraw)); };
        // Has a read been saved beside the attachments already? Looked up
        // after the card is drawn, and again when the pane gets focus back
        // (the person returning from the Claude chat).
        const key = existing.spFolderUrl + "|" + projAtDraw.id;
        if (!_claudeReadCard || _claudeReadCard.key !== key) {
          _claudeReadCard = { key, project: projAtDraw, spFolderUrl: existing.spFolderUrl };
          const savedEl = confirmation.querySelector("#scClaudeReadLink");
          if (savedEl) { savedEl.style.display = "none"; savedEl.onclick = null; }
        }
        void refreshClaudeReadLink(false);
      } else {
        readEl.style.display = "none";
        readEl.onclick = null;
        _claudeReadCard = null;
        void refreshClaudeReadLink(false);
      }
    }
    confirmation.style.display = "flex";
    // Animation only on a fresh save click — silent on email reopen so the card
    // feels like a stable "saved" state, not a celebration that happens twice.
    confirmation.classList.remove("entering");
    if (animate) {
      void confirmation.offsetWidth;
      confirmation.classList.add("entering");
    }
  }

  // Clear the transient status banner — the confirmation card now carries the
  // saved-state message, so showing both would be redundant.
  setStatus("actionStatus", "", "");
  applyPipelineUiRules();
  // Re-apply chip-aware hides last — if an RFI/Sub chip is showing for this
  // email, the save row stays hidden regardless of save state.
  try { refreshLoggedArtifactChips(); } catch {}
}

// Single source of truth for "does this email have file attachments?".
// Returns true / false / null (unknown). null happens in edge cases — e.g.
// compose mode, or clients where neither signal is populated — and callers
// should treat it as "don't bias the UI either way".
//
// `emailItem.hasAttachments` was the original signal but it's not a documented
// Office.js property; it's undefined on some clients, which falsely read as
// "no attachments" and pushed users toward the wrong save button.
function emailLikelyHasAttachments() {
  const item = emailItem;
  if (!item) return null;
  if (item.hasAttachments === true) return true;
  if (Array.isArray(item.attachments)) {
    return item.attachments.some(a =>
      a.attachmentType === Office.MailboxEnums.AttachmentType.File && !a.isInline && !isWordPlaceholderName(a.name)
    );
  }
  return null;
}

// Concrete file count for the SharePoint button label. Returns a number when
// we can read the attachments array, or null when unknown (Office.js timing
// edge cases). null callers should fall back to a generic label rather than
// showing "0 files", which would mislead users about what's being saved.
function emailFileAttachmentCount() {
  const item = emailItem;
  if (!item) return null;
  if (Array.isArray(item.attachments)) {
    return item.attachments.filter(a =>
      a.attachmentType === Office.MailboxEnums.AttachmentType.File && !a.isInline && !isWordPlaceholderName(a.name)
    ).length;
  }
  return null;
}

// Custom folder name override for the next SharePoint save. Cleared after the
// save runs or when the user moves to a different email. Most users never
// touch this — the ✏ rename link in the SharePoint caption is the only entry
// point, so the default subject-based naming stays the path of least resistance.
let _customSpFolderName = "";
// Inline-editor state. window.prompt is blocked in Office add-ins, so the
// rename UI is an inline input that appears inside the pane.
let _renamingSpFolder = false;

// Resolve the current item's subject to a plain STRING. In compose-mode
// appointments (the organizer editing their own meeting) item.subject is an
// async Subject object, not a string — calling string methods on it throws
// "…replace is not a function". loadItemContext resolves the value into the
// #emailSubject element via getAsync, so read that as the source of truth and
// only trust item.subject directly when it's already a string.
function getResolvedItemSubject() {
  if (typeof emailItem?.subject === "string") return emailItem.subject;
  const el = document.getElementById("emailSubject")?.textContent || "";
  return (el && el !== "(Loading…)" && el !== "(No subject)") ? el : "";
}

function _getDefaultSpFolderSubject() {
  return (getResolvedItemSubject() || "No Subject")
    .replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 70);
}

// Opens the inline rename editor by flipping state and re-rendering. The
// editor itself lives in applyEmailFlowEmphasis since it shares the caption
// slot with the static text.
function openSpFolderRenameEditor() {
  _renamingSpFolder = true;
  applyEmailFlowEmphasis();
  // Focus the input on next paint so cursor is ready for typing.
  setTimeout(() => {
    const input = document.getElementById("saveSpRenameInput");
    if (input) { input.focus(); input.select(); }
  }, 0);
}
function commitSpFolderRename(value) {
  _customSpFolderName = (value || "").trim();
  _renamingSpFolder = false;
  applyEmailFlowEmphasis();
}
function cancelSpFolderRename() {
  _renamingSpFolder = false;
  applyEmailFlowEmphasis();
}

// Visibility + emphasis for the twin save buttons.
// SharePoint save is FOR attachments — when there are none, that path doesn't
// apply, so the button (and its caption) are hidden entirely and the layout
// collapses to a single column. When attachments exist, the Project Record
// button is dimmed to nudge toward SharePoint, which writes to BOTH places.
function applyEmailFlowEmphasis() {
  const btnSp = document.getElementById("saveSpBtn");
  const btnRecord = document.getElementById("saveRecordBtn");
  const capSp = document.getElementById("saveSpCaption");
  const capRecord = document.getElementById("saveRecordCaption");
  const row = document.querySelector(".save-row");
  const capRow = document.querySelector(".save-row-caption");
  if (!btnSp || !btnRecord) return;

  // Reset emphasis, visibility, and captions each call so previous state doesn't leak.
  btnSp.classList.remove("btn-deemph");
  btnRecord.classList.remove("btn-deemph");
  btnSp.style.display = "";
  if (capSp) capSp.style.display = "";
  if (capSp) {
    // Caption shows either the default path description, the chosen custom
    // folder name, or an inline editor. Office.js blocks window.prompt(), so
    // renaming must happen via embedded DOM controls, not a native modal.
    capSp.textContent = ""; // reset

    if (_renamingSpFolder) {
      // Inline editor: full-width input stacked over Save/Cancel — comfortable
      // to read and tap, instead of a cramped one-line strip. The YYYY_MM_DD
      // prefix is appended automatically at save-time and everyone knows the
      // convention, so it's not repeated in the UI (tooltip mentions it).
      const input = document.createElement("input");
      input.type = "text";
      input.id = "saveSpRenameInput";
      input.value = _customSpFolderName || _getDefaultSpFolderSubject();
      input.maxLength = 70;
      input.title = "Folder name (the date prefix is added automatically)";
      input.style.cssText = "display:block;width:100%;box-sizing:border-box;font-size:12px;padding:5px 8px;margin:2px 0 6px;border:1px solid var(--primary);border-radius:4px;";
      capSp.appendChild(input);

      const btnRow = document.createElement("div");
      btnRow.style.cssText = "display:flex;gap:6px;align-items:center;";
      capSp.appendChild(btnRow);

      const saveBtn = document.createElement("button");
      saveBtn.type = "button";
      saveBtn.textContent = "Save";
      saveBtn.style.cssText = "font-size:11px;padding:4px 14px;border:none;background:var(--primary);color:#fff;border-radius:4px;cursor:pointer;";
      saveBtn.addEventListener("click", e => {
        e.preventDefault();
        e.stopPropagation();
        commitSpFolderRename(input.value);
      });
      btnRow.appendChild(saveBtn);

      const cancelBtn = document.createElement("button");
      cancelBtn.type = "button";
      cancelBtn.textContent = "Cancel";
      cancelBtn.style.cssText = "font-size:11px;padding:4px 12px;border:1px solid #ccc;background:#fff;color:#555;border-radius:4px;cursor:pointer;";
      cancelBtn.addEventListener("click", e => {
        e.preventDefault();
        e.stopPropagation();
        cancelSpFolderRename();
      });
      btnRow.appendChild(cancelBtn);

      input.addEventListener("keydown", e => {
        if (e.key === "Enter") {
          e.preventDefault();
          commitSpFolderRename(input.value);
        } else if (e.key === "Escape") {
          e.preventDefault();
          cancelSpFolderRename();
        }
      });

      if (_customSpFolderName) {
        const clearBtn = document.createElement("button");
        clearBtn.type = "button";
        clearBtn.textContent = "Clear";
        clearBtn.title = "Revert to email subject as the folder name";
        clearBtn.style.cssText = "font-size:11px;padding:4px 12px;border:1px solid #ccc;background:#fff;color:#a00;border-radius:4px;cursor:pointer;margin-left:auto;";
        clearBtn.addEventListener("click", e => {
          e.preventDefault();
          e.stopPropagation();
          commitSpFolderRename("");
        });
        btnRow.appendChild(clearBtn);
      }
    } else {
      // Prominent, always-visible folder control in the pending state. The old
      // faint underlined link was easy to miss, so show the actual folder name
      // that will be created plus a clearly-tappable Rename button. (The
      // YYYY_MM_DD prefix is added automatically at save time, not shown here.)
      const folderName = _customSpFolderName || _getDefaultSpFolderSubject();
      const wrap = document.createElement("span");
      wrap.style.cssText = "display:inline-flex;align-items:center;flex-wrap:wrap;gap:6px 8px;justify-content:center;";

      const label = document.createElement("span");
      label.style.cssText = "font-size:11px;color:var(--muted);";
      label.appendChild(document.createTextNode("📁 Folder: "));
      const strong = document.createElement("strong");
      strong.style.color = "var(--text)";
      strong.textContent = folderName;
      label.appendChild(strong);
      wrap.appendChild(label);

      const renameBtn = document.createElement("button");
      renameBtn.type = "button";
      renameBtn.id = "saveSpRenameLink";
      renameBtn.textContent = _customSpFolderName ? "✏️ Change name" : "✏️ Rename folder";
      renameBtn.title = "Set a custom folder name (the date prefix is added automatically)";
      renameBtn.style.cssText = "font-size:11px;padding:3px 10px;border:1px solid var(--primary);background:#fff;color:var(--primary);border-radius:4px;cursor:pointer;white-space:nowrap;";
      renameBtn.addEventListener("click", e => {
        e.preventDefault();
        e.stopPropagation();
        openSpFolderRenameEditor();
      });
      wrap.appendChild(renameBtn);
      capSp.appendChild(wrap);
    }
  }
  if (row) row.style.gridTemplateColumns = "1fr";
  if (capRow) capRow.style.gridTemplateColumns = "1fr";
  // "Save to Project" retired (auto-file on tag covers the record). The SharePoint
  // button stays full-width and always available — it files email + attachments
  // into the project folder.
}
// ─── AUTH ─────────────────────────────────────────────────────────────────────
async function doSignIn() {
  setStatus("signInStatus", "info", "⏳ Signing in…");
  try {
    const result = await SettyPaneAuth.signIn(paneAuth, GRAPH_SCOPES);
    msalApp = paneAuth.app;   // signIn swaps in the popup client when the host's sign-in fails
    msalAccount = result.account;
    msalApp.setActiveAccount(msalAccount);
    localStorage.setItem(LAST_ACCOUNT_STORAGE_KEY, msalAccount?.homeAccountId || "");
    await onSignedIn();
  } catch (e) {
    setStatus("signInStatus", "error", "✗ Sign-in failed: " + humanizeError(e));
  }
}
async function doSignOut() {
  await SettyPaneAuth.signOut(paneAuth, msalAccount);
  msalAccount = null;
  msalApp.setActiveAccount(null);
  localStorage.removeItem(LAST_ACCOUNT_STORAGE_KEY);
  selectedProject = null;
  allProjects = [];
  allClients = [];
  showView("signInView");
  updateProjectQuickLinks();
}
async function onSignedIn() {
  showView("mainView");
  // loadProjects() hydrates allProjects from the localStorage cache
  // synchronously (before its first await), so when the cache has data the
  // project selection can be restored immediately — the fresh Supabase fetch
  // keeps running in the background instead of gating the pane for the whole
  // network round trip.
  const freshLoad = loadProjects();
  if (allProjects.length) {
    await restoreProjectSelectionForCurrentEmail();
    updateProjectQuickLinks();
    freshLoad.then(async () => {
      // Re-restore only if nothing got selected from cache — never stomp a
      // selection the user made while the fetch was in flight.
      if (!selectedProject) {
        await restoreProjectSelectionForCurrentEmail();
        updateProjectQuickLinks();
      } else {
        // The selection restored from the cached snapshot — re-point it at
        // the fresh object, otherwise directory/RFI/status checks keep
        // reading pre-fetch data for the rest of the session (e.g. contacts
        // added last session showing as "not on project").
        const freshProj = getProjectById(selectedProject.id);
        if (freshProj && freshProj !== selectedProject) {
          setSelectedProject(freshProj, false);
          // If the participants list is on screen, re-render it with the
          // fresh directory.
          if (document.getElementById("peopleView")?.classList.contains("active")) {
            try { showPeopleView(); } catch {}
          }
        }
      }
      // Fresh allClients may change who counts as "new".
      try { updatePeopleButtonBadge(); } catch {}
    }).catch(() => {});
  } else {
    // Cold start (no cache yet) — nothing to restore from, wait for the fetch.
    await freshLoad;
    await restoreProjectSelectionForCurrentEmail();
    updateProjectQuickLinks();
  }
  // Surface any saves that didn't complete on a previous session.
  try { showPendingFilingBanner(); } catch (e) { console.warn("[filing-queue] banner render failed:", e.message); }
}
// Only escalate a failed silent token acquisition to a popup when MSAL says
// the user actually has to interact (expired session, consent needed). A bare
// catch here used to popup on ANY silent failure — including transient network
// errors — so background flows (auto-save, chip refreshes) could spawn an
// unprompted MSAL popup with no user gesture, or fail cryptically when the
// webview blocked it. Genuine interaction cases (first-time consent for the
// Teams/shared-mail scopes, expired refresh token) still get the popup.
function _msalNeedsInteraction(e) {
  try {
    if (typeof msal !== "undefined" && msal.InteractionRequiredAuthError &&
        e instanceof msal.InteractionRequiredAuthError) return true;
  } catch { /* msal global not exposed — fall through to code check */ }
  const code = String(e?.errorCode || e?.code || "") + " " + String(e?.message || "");
  return /interaction_required|consent_required|login_required|no_tokens_found|no_account_error/i.test(code);
}
async function getToken(forceRefresh = false) {
  const account = msalAccount || msalApp.getActiveAccount() || msalApp.getAllAccounts()[0];
  if (!account) throw new Error("Not signed in");
  msalAccount = account;
  try {
    // forceRefresh bypasses MSAL's cached AT — used after a 401 to recover
    // from server-side token revocation or clock-skew issues that the local
    // cache thinks are still valid.
    const r = await msalApp.acquireTokenSilent({ scopes: GRAPH_SCOPES, account, forceRefresh });
    return r.accessToken;
  } catch (e) {
    if (!_msalNeedsInteraction(e)) throw e;
    const r = await msalApp.acquireTokenPopup({ scopes: GRAPH_SCOPES, account });
    return r.accessToken;
  }
}

// On-demand token for posting channel messages. Kept separate from getToken()
// so ChannelMessage.Send isn't bundled into the default sign-in scopes —
// users see the consent prompt only when they actually click Send-to-Teams.
async function getChannelMessageToken() {
  const account = msalAccount || msalApp.getActiveAccount() || msalApp.getAllAccounts()[0];
  if (!account) throw new Error("Not signed in");
  try {
    const r = await msalApp.acquireTokenSilent({ scopes: CHANNEL_MESSAGE_SCOPES, account });
    return r.accessToken;
  } catch (e) {
    if (!_msalNeedsInteraction(e)) throw e;
    // First call → consent popup. Subsequent silent calls succeed because
    // the consent is cached on the user's MSAL account.
    const r = await msalApp.acquireTokenPopup({ scopes: CHANNEL_MESSAGE_SCOPES, account });
    return r.accessToken;
  }
}
// On-demand token for reading a mailbox shared/delegated to the signed-in user.
// Same lazy-consent pattern as getChannelMessageToken: the Mail.Read.Shared
// prompt fires once, the first time someone scans a colleague's mailbox.
async function getSharedMailToken() {
  const account = msalAccount || msalApp.getActiveAccount() || msalApp.getAllAccounts()[0];
  if (!account) throw new Error("Not signed in");
  try {
    const r = await msalApp.acquireTokenSilent({ scopes: SHARED_MAIL_SCOPES, account });
    return r.accessToken;
  } catch (e) {
    if (!_msalNeedsInteraction(e)) throw e;
    const r = await msalApp.acquireTokenPopup({ scopes: SHARED_MAIL_SCOPES, account });
    return r.accessToken;
  }
}
// ─── SUPABASE ─────────────────────────────────────────────────────────────────
const SB_HEADERS = {
  "apikey": SUPABASE_ANON,
  "Authorization": "Bearer " + SUPABASE_ANON,
  "Content-Type": "application/json",
  "Prefer": "return=minimal",
};

// Shared suite sign-in (setty-auth.js, loaded cross-repo from /setty-pms/).
// Shim keeps the pane fully functional if that script ever fails to load —
// filing must never die on an auth nicety. SB_HEADERS is read at call time
// everywhere, so mutating Authorization covers all ~30 call sites. Taskpanes
// can't full-page redirect, so the pill uses the popup flow (same pattern as
// the pane's existing MSAL popups).
const _settyAuth = window.settyAuth || {
  init: async () => null, onChange() {}, token: () => SUPABASE_ANON,
  isSignedIn: () => false, mountPill() {}, signInPopup: async () => null,
};
const settyAuthReady = _settyAuth.init().catch(() => null).then(() => _syncSettyAuth());
function _syncSettyAuth() { SB_HEADERS.Authorization = "Bearer " + _settyAuth.token(); }
// Top-of-pane banner mirrors the sign-in state. Shown only when setty-auth.js
// loaded (the shim can never sign in, so a banner would be a dead end) and the
// session is gone. Safe to call before the DOM element exists.
function _renderSettyAuthBanner() {
  const el = document.getElementById("settyAuthBanner");
  if (!el) return;
  el.classList.toggle("show", !!window.settyAuth && !_settyAuth.isSignedIn());
}
function _onSettyAuthChange() { _syncSettyAuth(); _renderSettyAuthBanner(); }
_settyAuth.onChange(_onSettyAuthChange);
settyAuthReady.then(_renderSettyAuthBanner);
document.addEventListener("DOMContentLoaded", () => {
  _renderSettyAuthBanner();
  const btn = document.getElementById("settyAuthBannerBtn");
  if (btn) btn.onclick = async () => {
    try { await _settyAuth.signInPopup(); } catch (e) { console.warn("[settyAuth] sign-in failed", e); }
    _renderSettyAuthBanner();
  };
});
_settyAuth.mountPill({ label: "🔐 Sign in", onClick: () => _settyAuth.signInPopup() });
// localStorage cache for the projects/clients picker. Two changes vs prior
// "v2" format:
//   1. Strip projects + clients down to the fields the pane actually reads
//      (picker, status banners, OneNote/Teams display). Nested arrays
//      (rfis/submittals/changeOrders/milestones/emails/notes/links) are NOT
//      cached — they're not used in the pane, and any save flow re-fetches
//      the full project from Supabase via fetchFreshProjectV2 anyway.
//   2. pako-compress before storing. Even after stripping, a busy firm with
//      many clients/contacts can produce 100 KB+ of cache; compression
//      drops it to ~15 KB and pushes the quota ceiling out of reach.
// Cache key bumped to v3 so any stale uncompressed v2 entries are ignored
// (and overwritten on first save).
const PROJECTS_CACHE_KEY = "settyPms:addinProjectsCacheV6"; // V6: action-item notes keep body/status/owner/due (V5 showed done items as open)
const PROJECTS_CACHE_TTL_MS = 24 * 60 * 60 * 1000; // 24h hard limit; revalidate every open

// Cache-strip strategy v2 (aggressive): keep ONLY the fields the add-in reads
// at pane-open time. Everything else is re-fetched from Supabase via the V2
// fresh fetch (already happens in parallel with cache hydration, ~300-800ms).
//
// Previous "soft strip" (remove just bodyHtmlCompressed) was still hitting
// localStorage quota for users with hundreds of emails — the metadata fields
// alone (msgId, subject, savedAt, etc.) add up at scale. Hard whitelist solves
// this permanently: the cache becomes O(KB) regardless of email volume.
//
// Anything the cache DOESN'T have is fine — the freshly-loaded `allProjects`
// from Supabase overwrites the cached version within 1s of pane open. The
// cache exists only so the project picker renders instantly. Save flows
// re-fetch the FULL project from Supabase via fetchFreshProjectV2 before
// mutating, so they never depend on cache completeness.
function _stripProjectForCache(p) {
  if (!p) return p;
  return {
    // Top-level scalars needed everywhere
    id: p.id,
    projectNumber: p.projectNumber,
    name: p.name,
    client: p.client,
    clientName: p.clientName,
    prime: p.prime,
    settyPm: p.settyPm,
    status: p.status,
    archived: p.archived,
    projectFolderUrl: p.projectFolderUrl,
    teamsChannelId: p.teamsChannelId,
    teamsNotificationsEnabled: p.teamsNotificationsEnabled,
    teamsOneNoteUrl: p.teamsOneNoteUrl,
    teamsOneNoteNotebookId: p.teamsOneNoteNotebookId,
    oneNoteNotebookId: p.oneNoteNotebookId,
    // Small directory arrays — needed for assignee dropdowns
    teamMembers: p.teamMembers || [],
    subconsultants: p.subconsultants || [],
    // Slim people lists — only the emails, used by the people picker's
    // "already on this project?" badge during the cache window before the
    // fresh fetch lands. Save flows always re-fetch the full project.
    directory: (p.directory || []).map(d => ({ email: d.email || "" })),
    projectContacts: { pm: ((p.projectContacts?.pm) || []).map(c => ({ email: c.email || "" })) },
    // Nested record arrays — slim each record to ONLY the fields the add-in
    // reads from the cached project. emails[] is empty on the slim-view load
    // (filed-email reads go through ensureProjectEmailMeta) but is kept for
    // the legacy pms_data fallback path, which still carries inline records.
    // refreshOneNoteLinkBanner needs note.{sourceItemId, sourceMessageId,
    // oneNoteUrl}. getLoggedEmailArtifactLabels needs note + milestone +
    // rfi + sub source-id matchers. Pickers need id/number/title/status/etc.
    emails: (p.emails || []).map(e => ({
      id: e.id,
      msgId: e.msgId,
      subject: e.subject,
      from: e.from,
      fromAddress: e.fromAddress,
      date: e.date,
      spFolderUrl: e.spFolderUrl,
      savedAt: e.savedAt,
    })),
    notes: (p.notes || []).map(n => ({
      id: n.id,
      sourceItemId: n.sourceItemId,
      sourceMessageId: n.sourceMessageId,
      sourceCalendarUId: n.sourceCalendarUId,
      oneNoteUrl: n.oneNoteUrl,
      actionItem: n.actionItem,
      category: n.category,
      // Open-action-item chips (refreshOpenActionItemChips) read these. Without
      // them every cached action item looked open and showed no text. Kept to
      // action items and truncated so the cache stays small.
      ...(n.actionItem || n.category === "Action Item" ? {
        body: String(n.body || "").slice(0, 200),
        actionStatus: n.actionStatus,
        actionOwner: n.actionOwner,
        actionDueDate: n.actionDueDate,
      } : {}),
    })),
    milestones: (p.milestones || []).map(m => ({
      id: m.id,
      sourceItemId: m.sourceItemId,
      sourceMessageId: m.sourceMessageId,
      dueDate: m.dueDate,
      name: m.name,
      // Milestone-event card fields: matching an open calendar event to its
      // milestone (calendarEventUid/Id) and rendering its live state during
      // the cache window before the fresh fetch lands. Small; safe to keep.
      type: m.type,
      phase: m.phase,
      fee: m.fee,
      pctComplete: m.pctComplete,
      status: m.status,
      cancelled: m.cancelled,
      calendarEventId: m.calendarEventId,
      calendarEventUid: m.calendarEventUid,
    })),
    rfis: (p.rfis || []).map(r => ({
      id: r.id,
      number: r.number,
      title: r.title,
      status: r.status,
      discipline: r.discipline,
      spFolderUrl: r.spFolderUrl,
      sourceItemId: r.sourceItemId,
      sourceMessageId: r.sourceMessageId,
      // Keep links so the artifact-chip detector can spot emails linked to
      // this RFI after the fact (not just the original source email).
      // Links are small (just metadata) so this doesn't bloat the cache.
      links: r.links || [],
    })),
    submittals: (p.submittals || []).map(s => ({
      id: s.id,
      number: s.number,
      description: s.description,
      status: s.status,
      discipline: s.discipline,
      spFolderUrl: s.spFolderUrl,
      sourceItemId: s.sourceItemId,
      sourceMessageId: s.sourceMessageId,
      links: s.links || [],
    })),
    // Other arrays (changeOrders, attachments, contracts, etc.) — not used at
    // pane-open time, drop entirely. Save flows re-fetch the full project
    // before mutating, so freshness is guaranteed for writes.
  };
}

// Evict prior versions of the projects cache. They occupy localStorage quota
// that may prevent the new (smaller) cache from being writable. Runs on every
// pane open; cheap.
function _pruneStaleProjectsCaches() {
  try {
    const stale = ["settyPms:addinProjectsCache", "settyPms:addinProjectsCacheV2", "settyPms:addinProjectsCacheV3", "settyPms:addinProjectsCacheV4"];
    for (const k of stale) {
      if (k !== PROJECTS_CACHE_KEY && localStorage.getItem(k) != null) {
        try { localStorage.removeItem(k); } catch {}
      }
    }
  } catch {}
}

function loadProjectsCache() {
  _pruneStaleProjectsCaches();
  try {
    const raw = localStorage.getItem(PROJECTS_CACHE_KEY);
    if (!raw) return null;
    // New v3 format: base64-deflate of JSON. If pako isn't loaded yet, fall
    // back gracefully (caller treats null as cache miss).
    if (typeof pako === "undefined") return null;
    let parsed;
    try {
      const binary = atob(raw);
      const bytes = new Uint8Array(binary.length);
      for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
      const json = pako.inflate(bytes, { to: "string" });
      parsed = JSON.parse(json);
    } catch {
      // Malformed entry (could be a stale uncompressed v2 blob that was
      // overwritten under the same key by an older client). Toss it.
      localStorage.removeItem(PROJECTS_CACHE_KEY);
      return null;
    }
    if (!parsed || !Array.isArray(parsed.projects)) return null;
    if (!parsed.savedAt || (Date.now() - parsed.savedAt) > PROJECTS_CACHE_TTL_MS) return null;
    return parsed;
  } catch {
    return null;
  }
}

function saveProjectsCache(projects, clients, versionMap, teamMap) {
  try {
    // Surgical strip: keep all top-level fields and nested arrays, drop only
    // large content fields within each nested record. See _stripProjectForCache
    // for details. Clients aren't stripped (already small).
    const stripped = {
      projects: (projects || []).map(_stripProjectForCache),
      clients:  clients || [],
      versionMap: versionMap || {},
      teamMap: teamMap || {},
      savedAt: Date.now(),
    };
    if (typeof pako === "undefined") {
      // No compressor available — at least don't write the unstripped legacy
      // shape. We could fall back to plain JSON.stringify(stripped) but if
      // the user's localStorage is already near the cap, even that may fail.
      // Better to skip caching this open and pick it up next open when pako
      // (which loads via <script defer>) has arrived.
      console.info("[cache] pako not yet loaded — skipping cache save this cycle");
      return;
    }
    const json = JSON.stringify(stripped);
    const deflated = pako.deflate(json, { level: 6 });
    // Uint8Array → binary string → base64. Batch fromCharCode to avoid stack
    // overflow on large inputs (same pattern used by compressHtmlAddin).
    let binary = "";
    const CHUNK = 0x8000;
    for (let i = 0; i < deflated.length; i += CHUNK) {
      binary += String.fromCharCode.apply(null, deflated.subarray(i, i + CHUNK));
    }
    localStorage.setItem(PROJECTS_CACHE_KEY, btoa(binary));
  } catch (e) {
    // QuotaExceeded is the most likely failure; silently drop. Cache is an
    // optimization, not a correctness requirement.
    console.warn("Projects cache save failed (will work without cache):", e.message);
  }
}

// Page past PostgREST's 1000-row response cap for an arbitrary select, returning
// ALL rows. `pathQuery` must already include its query string AND a stable
// &order=<unique-ish key> so offset paging stays disjoint across pages. Throws on
// the first non-ok page so callers can fall back (e.g. to the legacy pms_data row).
async function sbFetchAllRows(pathQuery, label) {
  const out = [];
  const PAGE = 1000;
  for (let offset = 0; offset < 500000; offset += PAGE) {
    const res = await fetchWithRetry(
      SUPABASE_URL + "/rest/v1/" + pathQuery + "&limit=" + PAGE + "&offset=" + offset,
      { headers: SB_HEADERS }, { label });
    if (!res.ok) throw new Error((label || "sbFetchAllRows") + " HTTP " + res.status);
    const rows = await res.json();
    if (rows && rows.length) out.push(...rows);
    if (!rows || rows.length < PAGE) break;   // last page reached
  }
  return out;
}

// ─── "Can't reach the PMS database" banner ────────────────────────────────────
// Everything the pane shows about a project comes from Supabase. When Supabase
// is down or slow (Nov 18 2026: the project went unhealthy and every request
// hung ~90 s before a 522), the pane used to sit on "Loading…" with no
// explanation. loadProjects() drives this banner: "slow" after a few seconds
// without an answer, "down" once the read has actually failed, hidden again on
// the next successful read (the silent refresh on email switch retries).
const DB_SLOW_BANNER_MS = 8000;
function setDbStatusBanner(state, hasCache) {
  const el = document.getElementById("dbStatusBanner");
  const msg = document.getElementById("dbStatusBannerMsg");
  if (!el || !msg) return;
  el.classList.toggle("show", state === "slow" || state === "down");
  el.classList.toggle("slow", state === "slow");
  if (state === "slow") {
    msg.textContent = "⏳ Still trying to reach the PMS database…";
  } else if (state === "down") {
    msg.textContent = "⚠ Can't reach the PMS database. " +
      (hasCache
        ? "Showing the project list saved on this computer; saving and filing may fail until it is back."
        : "Projects can't load and saving won't work until it is back.") +
      " This is not a problem with your sign-in or this email.";
  }
}
document.addEventListener("DOMContentLoaded", () => {
  const btn = document.getElementById("dbStatusBannerBtn");
  if (btn) btn.onclick = () => { refreshProjectData(); };
});
async function loadProjects() {
  const slowTimer = setTimeout(() => setDbStatusBanner("slow"), DB_SLOW_BANNER_MS);
  try {
    const state = await _loadProjectsInner();
    setDbStatusBanner(state.ok ? "ok" : "down", state.hasCache);
    if (state.ok) void logSentReturns();
  } finally {
    clearTimeout(slowTimer);
  }
}
// Resolves { ok, hasCache }: ok = Supabase answered a project read this call.
async function _loadProjectsInner() {
  await settyAuthReady;   // session header set before the first Supabase read
  // Hydrate from cache instantly (if available) so the pane is responsive
  // even before the fresh fetch returns. The cache holds the *projects array*
  // (post-archived-filter) and the version map; we'll overwrite both when
  // the fresh fetch completes.
  const cached = loadProjectsCache();
  let renderedFromCache = false;
  if (cached) {
    allProjects = cached.projects;
    allClients = cached.clients;
    for (const [id, ver] of Object.entries(cached.versionMap || {})) {
      _projectVersionCache.set(id, ver);
    }
    _projectTeamById = new Map(Object.entries(cached.teamMap || {}));
    renderCompanySuggestions();
    renderedFromCache = true;
  }

  // Prefer V2 (per-project rows). Falls back to legacy pms_data if V2 tables
  // don't exist yet or are empty (pre-migration). Once PMS migrates, V2 is
  // authoritative and the legacy row becomes a static safety net.
  try {
    // Page both reads past the 1000-row cap. pms_projects (≈130) and pms_clients
    // (≈291) are under it today but both grow; an unpaged read would silently drop
    // everything past row 1000 once they cross it. sbFetchAllRows throws on a failed
    // page, so a transient error still lands in the catch below and falls back.
    // pms_projects_slim = pms_projects minus the inline project.emails[] array
    // (~1/3 of the wire size and growing with every filed email). Filed-email
    // reads and writes go to pms_project_emails (ensureProjectEmailMeta,
    // saveProjectEmailRow); save flows re-fetch the same slim row.
    const [pRows, cRows] = await Promise.all([
      sbFetchAllRows("pms_projects_slim?select=id,project,version,team&order=id.asc", "sb loadProjects v2 projects"),
      sbFetchAllRows("pms_clients?select=client&order=id.asc", "sb loadProjects v2 clients"),
    ]);
    if (pRows && cRows) {
      if (pRows && pRows.length > 0) {
        // V2 path
        allProjects = pRows.map(r => r.project).filter(p => p && !p.archived);
        const versionMap = {};
        const teamMap = {};
        for (const r of pRows) {
          _projectVersionCache.set(r.id, r.version);
          versionMap[r.id] = r.version;
          if (r.team) teamMap[r.id] = r.team;
        }
        _projectTeamById = new Map(Object.entries(teamMap));
        allClients = (cRows || []).map(r => r.client).filter(Boolean);
        renderCompanySuggestions();
        // Refresh the cache with the latest data
        saveProjectsCache(allProjects, allClients, versionMap, teamMap);
        // Milestone-event card may have rendered from the slim cache (or not at
        // all, on a first-ever pane open) — re-render from the fresh rows.
        try { renderMilestoneEventCard(); } catch {}
        return { ok: true, hasCache: renderedFromCache };
      }
    }
  } catch (e) {
    console.warn("V2 loadProjects failed, falling back to legacy:", e.message);
    // If we have cached data and the network fetch failed, leave the cache
    // populated and surface a soft warning rather than blowing away the UI.
    if (renderedFromCache) {
      console.info("Working from cached projects (offline or transient error). Saves will revalidate.");
      return { ok: false, hasCache: true };
    }
  }
  // Legacy fallback
  try {
    const res = await fetchWithRetry(SUPABASE_URL + "/rest/v1/pms_data?id=eq.singleton&select=projects,clients", {
      headers: SB_HEADERS,
    }, { label: "sb loadProjects legacy" });
    if (!res.ok) throw new Error("sb loadProjects legacy HTTP " + res.status);
    const rows = await res.json();
    if (!rows || !rows[0]) return { ok: true, hasCache: renderedFromCache };
    allProjects = (rows[0].projects || []).filter(p => !p.archived);
    allClients = rows[0].clients || [];
    renderCompanySuggestions();
    return { ok: true, hasCache: renderedFromCache };
  } catch (e) {
    console.error("Failed to load projects:", e);
    return { ok: false, hasCache: renderedFromCache };
  }
}

// Project data is loaded once when the pane opens (onSignedIn → loadProjects).
// While the pane stays open — pinned across emails — new projects or schedule
// edits made in PMS (or by teammates) never appear until a full reload. These
// two hooks fix that without a reload:
//   • the ↻ button calls refreshProjectData() explicitly, and
//   • loadItemContext() calls maybeAutoRefreshProjects() on each email switch,
//     throttled so rapid switching can't hammer the DB.
// Seeded to "now" at module load so the initial onSignedIn fetch counts as the
// baseline and the first few email switches don't trigger a redundant re-fetch.
let _lastProjectsRefreshAt = Date.now();
let _projectRefreshInFlight = false;
const PROJECTS_AUTO_REFRESH_MS = 3 * 60 * 1000; // silent re-fetch at most once per 3 min

async function refreshProjectData({ silent = false } = {}) {
  if (_projectRefreshInFlight) return;
  _projectRefreshInFlight = true;
  const btn = document.getElementById("refreshProjectsBtn");
  if (btn) btn.classList.add("spinning");
  if (!silent) setStatus("actionStatus", "info", "⏳ Refreshing from PMS…");
  try {
    await loadProjects();               // fresh Supabase fetch; overwrites allProjects + cache
    _lastProjectsRefreshAt = Date.now();
    // Re-point the current selection at the freshly-fetched object so the
    // jobcard, schedule and directory reflect the latest data. Don't re-persist
    // the mapping (second arg false) — we're refreshing data, not re-tagging.
    if (selectedProject) {
      const fresh = getProjectById(selectedProject.id);
      if (fresh) setSelectedProject(fresh, false);
    } else {
      await restoreProjectSelectionForCurrentEmail();
    }
    updateProjectQuickLinks();
    try { updatePeopleButtonBadge(); } catch {}
    if (!silent) setStatus("actionStatus", "success", "✓ Updated from PMS");
  } catch (e) {
    if (!silent) setStatus("actionStatus", "error", "✗ Refresh failed: " + humanizeError(e));
  } finally {
    _projectRefreshInFlight = false;
    if (btn) btn.classList.remove("spinning");
  }
}

// Fire a silent refresh on email switch, but only if it's been a while — keeps
// the pane current for someone who leaves it pinned all day without adding a
// network round-trip to every single email they open.
function maybeAutoRefreshProjects() {
  if (Date.now() - _lastProjectsRefreshAt < PROJECTS_AUTO_REFRESH_MS) return;
  refreshProjectData({ silent: true });
}

// ─── TEAM ROSTER SYNC ───────────────────────────────────────────────────────
// Someone adds a person to the project's team in the PMS, comes back to the
// email, and the pane still shows the old roster: the full refresh above runs
// at most every 3 minutes and only on an email switch. This re-reads just the
// tagged project's row (one small request) when the pane gets focus back, when
// the assign picker opens, and from the picker's "↻ Refresh team" link. Only
// the team-dependent parts repaint, so an open picker keeps its ticks.
const TEAM_SYNC_MIN_GAP_MS = 8000;
let _lastTeamSyncAt = 0;
let _teamSyncInFlight = false;
// True when the two rosters differ in who is on them or in a field the pane
// shows (name, role, email). Order-insensitive; rows without an id are ignored.
function teamRosterChanged(a, b) {
  const key = list => (Array.isArray(list) ? list : [])
    .filter(m => m && typeof m === "object" && m.id)
    .map(m => [m.id, m.name || "", m.role || "", (m.email || "").toLowerCase()].join("\u0001"))
    .sort().join("\u0002");
  return key(a) !== key(b);
}
async function syncSelectedProjectTeam({ force = false, announce = false } = {}) {
  const pid = selectedProject && selectedProject.id;
  if (!pid || _teamSyncInFlight) return false;
  if (!force && Date.now() - _lastTeamSyncAt < TEAM_SYNC_MIN_GAP_MS) return false;
  _teamSyncInFlight = true;
  _lastTeamSyncAt = Date.now();
  if (announce) setStatus("actionStatus", "info", "⏳ Re-reading the team from PMS…");
  try {
    await settyAuthReady;
    if (_signedOutForSaves()) { if (announce) setStatus("actionStatus", "error", "✗ " + SIGNED_OUT_SAVE_MSG); return false; }
    const fresh = await fetchFreshProjectV2(pid);
    // Moved to another project (or cleared the tag) while the read was out.
    if (!fresh || !fresh.project || !selectedProject || selectedProject.id !== pid) return false;
    const changed = teamRosterChanged(selectedProject.teamMembers, fresh.project.teamMembers);
    if (changed) {
      // Take only the roster from the fresh row: everything else on screen was
      // painted from the object we hold, and the full refresh owns the rest.
      const next = { ...selectedProject, teamMembers: fresh.project.teamMembers || [] };
      allProjects = allProjects.map(p => p.id === pid ? next : p);
      selectedProject = next;
      try { renderProjectTeamStrip(); } catch {}
      try { refreshActionItemOwnerOptions(); } catch {}
      try { refreshJoinTeamBanner(); } catch {}
      try { repaintOpenAssignPanels(); } catch {}
    }
    if (announce) setStatus("actionStatus", "success", changed ? "✓ Team updated from PMS" : "✓ Team is already up to date");
    return changed;
  } catch (e) {
    console.warn("[team-sync]", e && e.message);
    if (announce) setStatus("actionStatus", "error", "✗ Could not re-read the team: " + humanizeError(e));
    return false;
  } finally {
    _teamSyncInFlight = false;
  }
}
// Coming back to Outlook from the PMS: the pane regains focus / becomes visible.
if (typeof window !== "undefined" && typeof document !== "undefined") {
  window.addEventListener("focus", () => { syncSelectedProjectTeam(); });
  // Back from the Claude chat: has it saved its read beside the attachments?
  window.addEventListener("focus", () => { if (_claudeReadCard) void refreshClaudeReadLink(false); });
  document.addEventListener("visibilitychange", () => { if (document.visibilityState === "visible") syncSelectedProjectTeam(); });
}

async function saveToSupabase(updatedProjects) {
  await fetchWithRetry(SUPABASE_URL + "/rest/v1/pms_data?id=eq.singleton", {
    method: "PATCH",
    headers: SB_HEADERS,
    body: JSON.stringify({ projects: updatedProjects, updated_at: new Date().toISOString() }),
  }, { label: "sb saveToSupabase" });
}

// ─── V2 SAVE GUARD (per-project rows + optimistic concurrency) ───────────────
// Uses pms_projects (one row per project) instead of pms_data.projects[]. The
// row carries a `version` int incremented on every UPDATE; saves do
// PATCH ... WHERE id=? AND version=? — if 0 rows match, someone else saved
// first and we throw a structured ConflictError that callers can surface.
//
// Falls back gracefully:
//   - If pms_projects doesn't exist or the row doesn't exist (pre-migration),
//     uses the legacy whole-array PATCH path.
//   - If the GET-fresh fails (offline), uses the in-memory cache.

class AddinConflictError extends Error {
  constructor(message, projectId, cloudRow) {
    super(message);
    this.name = "AddinConflictError";
    this.projectId = projectId;
    this.cloudRow = cloudRow;
  }
}

// Per-project version cache so we know what version we last loaded.
// Populated lazily on first fetch.
const _projectVersionCache = new Map();

async function fetchFreshProjectV2(projectId) {
  // pms_projects_slim is the same row without the retired inline emails[] list
  // (up to 1.4 MB on a busy project). Nothing here reads or writes that list any
  // more: filed emails live only in pms_project_emails.
  const url = SUPABASE_URL + "/rest/v1/pms_projects_slim?id=eq." + encodeURIComponent(projectId) + "&select=project,version";
  const res = await fetchWithRetry(url, { headers: SB_HEADERS }, { label: "sb fetchFreshProject", timeoutMs: 45000 });
  if (!res.ok) throw new Error("pms_projects GET HTTP " + res.status);
  const rows = await res.json();
  if (!rows || rows.length === 0) return null; // not migrated yet
  _projectVersionCache.set(projectId, rows[0].version);
  return { project: rows[0].project, version: rows[0].version };
}

// Canonical JSON for value-equality across a Postgres jsonb round-trip (jsonb
// normalizes key order, so plain stringify comparison would false-negative).
// Mirrors JSON.stringify semantics: undefined-valued keys are dropped.
// project.emails is retired: filed emails live only in pms_project_emails, the
// add-in neither reads nor sends the list, and a DB trigger drops the key from
// any save that still carries one (an older pane, the legacy path). Saves and
// equality checks against a fresh fetch therefore use everything EXCEPT emails.
function _projectMinusEmails(p) {
  if (!p || typeof p !== "object") return p;
  const copy = { ...p };
  delete copy.emails;
  return copy;
}

function _canonicalJson(v) {
  if (v === null || typeof v !== "object") return JSON.stringify(v) ?? "null";
  if (Array.isArray(v)) return "[" + v.map(x => _canonicalJson(x === undefined ? null : x)).join(",") + "]";
  return "{" + Object.keys(v).filter(k => v[k] !== undefined).sort()
    .map(k => JSON.stringify(k) + ":" + _canonicalJson(v[k])).join(",") + "}";
}

async function saveProjectRowV2(project, expectedVersion) {
  const url = SUPABASE_URL + "/rest/v1/pms_projects?id=eq." + encodeURIComponent(project.id) +
              "&version=eq." + expectedVersion;
  const res = await fetchWithRetry(url, {
    method: "PATCH",
    headers: { ...SB_HEADERS, "Prefer": "return=representation" },
    body: JSON.stringify({
      // Never send an emails[] list: the add-in stopped keeping one (2026-12-01).
      project: _projectMinusEmails(project),
      version: expectedVersion + 1,
      updated_at: new Date().toISOString(),
    }),
  }, { label: "sb saveProjectRow", timeoutMs: 60000 });
  if (!res.ok) throw new Error("pms_projects PATCH HTTP " + res.status);
  // A 2xx whose BODY then fails to arrive (stall past the request timeout,
  // dropped connection) means the PATCH committed but we can't read the echo.
  // The read happens outside fetchWithRetry, so it is not retried; treat it as
  // "no rows echoed" and let the re-fetch-and-compare below decide, instead of
  // reporting a failed save for a write that landed.
  const result = await res.json().catch(e => {
    console.warn("[saveProjectRow] response body unreadable after " + res.status + ":", e?.message || e);
    return [];
  });
  if (!result || result.length === 0) {
    // version mismatch — re-fetch to give caller something to merge
    const fresh = await fetchFreshProjectV2(project.id);
    // False-conflict detection: this PATCH goes through fetchWithRetry, which
    // retries on network errors — including a connection dropped AFTER the
    // server committed. The retry then matches 0 rows (version already bumped)
    // and looks exactly like a real conflict, telling the user their save
    // failed when it succeeded (and inviting a duplicate re-save). If the
    // cloud is at exactly expected+1 AND holds what we sent, that "conflict"
    // was our own write landing — treat as success. Compared MINUS the
    // emails key: the slim-email trigger rewrites it server-side on every
    // save, so a full-blob compare would never match and this recovery
    // would silently stop working.
    if (fresh && fresh.version === expectedVersion + 1 &&
        _canonicalJson(_projectMinusEmails(fresh.project)) === _canonicalJson(_projectMinusEmails(project))) {
      _projectVersionCache.set(project.id, fresh.version);
      return fresh.version;
    }
    throw new AddinConflictError(
      "Project " + project.id + " was modified by someone else (cloud v" +
      (fresh?.version ?? "?") + ", you had v" + expectedVersion + ")",
      project.id, fresh
    );
  }
  _projectVersionCache.set(project.id, result[0].version);
  return result[0].version;
}

// Pre-migration fallback: legacy whole-array PATCH against pms_data.
async function legacyApplyLocalChangeAndSave(projectId, mutateProject) {
  let freshProjects;
  try {
    const res = await fetchWithRetry(SUPABASE_URL + "/rest/v1/pms_data?id=eq.singleton&select=projects", {
      headers: SB_HEADERS,
    }, { label: "sb legacyApply read" });
    if (!res.ok) throw new Error("HTTP " + res.status);
    const rows = await res.json();
    freshProjects = (rows?.[0]?.projects) || [];
  } catch (e) {
    console.warn("legacyApplyLocalChangeAndSave: re-fetch failed, using cached allProjects:", e.message);
    freshProjects = allProjects;
  }
  const idx = freshProjects.findIndex(p => p.id === projectId);
  // Session can expire between the entry guard and this re-fetch — recheck
  // before blaming the project (signed-out reads come back empty, not 401).
  if (idx < 0 && _signedOutForSaves()) throw new Error(SIGNED_OUT_SAVE_MSG);
  if (idx < 0) throw new Error("Project no longer exists in PMS.");
  const mutated = mutateProject(freshProjects[idx]);
  if (!mutated || !mutated.id) throw new Error("mutator returned invalid project");
  await saveToSupabase(freshProjects.map((p, i) => i === idx ? mutated : p));
  allProjects = allProjects.map(p => p.id === projectId ? mutated : p);
  if (selectedProject && selectedProject.id === projectId) selectedProject = mutated;
  return mutated;
}

// Cached migration-status flag. Once we know V2 is canonical, we never fall
// back to the legacy path — falling back would write a stale projects-array
// snapshot to pms_data, creating a divergent shadow copy that nothing reads
// but might mislead future debugging.
let _migrationKnownComplete = false;

async function _checkAddinMigrationStatus() {
  if (_migrationKnownComplete) return true;
  try {
    const res = await fetchWithRetry(SUPABASE_URL + "/rest/v1/pms_meta?id=eq.migration_status&select=data", { headers: SB_HEADERS }, { label: "sb migration status", maxAttempts: 2 });
    if (!res.ok) return false;
    const rows = await res.json();
    if (rows?.[0]?.data?.v1_complete) {
      _migrationKnownComplete = true;
      return true;
    }
    return false;
  } catch {
    return false;
  }
}

// Post-RLS-flip, a signed-out (anon) token doesn't error — Supabase just
// returns ZERO rows. Every read looks like a deletion and every conditional
// write silently matches nothing, so a signed-out save used to surface as
// "✗ Project no longer exists in PMS" (it existed; the session had expired).
// Guarded on window.settyAuth so the shim (setty-auth.js failed to load)
// keeps the old behavior rather than blocking every save.
function _signedOutForSaves() {
  return !!window.settyAuth && !_settyAuth.isSignedIn();
}
const SIGNED_OUT_SAVE_MSG =
  "You're signed out of the Setty suite, so PMS data can't be read or saved " +
  "(a signed-out session can look like a missing project). Click Sign in in the " +
  "yellow banner at the top of the pane, then try again.";

// Main entry point — used by all save callsites in the add-in.
async function applyLocalChangeAndSave(projectId, mutateProject) {
  if (!projectId) throw new Error("applyLocalChangeAndSave: missing projectId");
  // init() may still be refreshing a stale session — settle it before judging.
  await settyAuthReady;
  if (_signedOutForSaves()) throw new Error(SIGNED_OUT_SAVE_MSG);

  // Try V2 path first
  let fresh;
  let v2FetchFailed = false;
  try {
    fresh = await fetchFreshProjectV2(projectId);
  } catch (e) {
    v2FetchFailed = true;
    console.warn("V2 fetch failed:", e.message);
  }

  if (fresh) {
    // V2 happy path
    const mutated = mutateProject(fresh.project);
    if (!mutated || !mutated.id) throw new Error("mutator returned invalid project");
    try {
      await saveProjectRowV2(mutated, fresh.version);
    } catch (e) {
      if (e instanceof AddinConflictError) {
        throw new Error("⚠ Save conflict: " + e.message + ". Refresh the add-in pane and try again.");
      }
      throw e;
    }
    allProjects = allProjects.map(p => p.id === projectId ? mutated : p);
    if (selectedProject && selectedProject.id === projectId) selectedProject = mutated;
    // Keep the localStorage snapshot in step with this save — otherwise the
    // next pane open hydrates pre-save data and shows it until the fresh
    // fetch lands (and, before the re-point fix in onSignedIn, for the whole
    // session). Best-effort: cache failure never fails the save.
    try {
      const versionMap = {};
      for (const [id, ver] of _projectVersionCache.entries()) versionMap[id] = ver;
      saveProjectsCache(allProjects, allClients, versionMap);
    } catch {}
    return mutated;
  }

  // No V2 row found OR V2 fetch errored. Before falling back to legacy, check
  // whether migration has already happened — if it has, the legacy path would
  // write a stale shadow copy that no one reads. In that case we surface a
  // clear error rather than silently writing to a dead-end table.
  const migrationDone = await _checkAddinMigrationStatus();
  // ORDER MATTERS: v2FetchFailed implies fresh === undefined, so this check
  // must come before the missing-row check — previously the INSERT branch
  // below shadowed it and this "try again" path was unreachable.
  if (migrationDone && v2FetchFailed) {
    // Migration is done but our V2 fetch failed transiently. Don't fall back
    // to legacy — surface the error so the user retries instead of writing
    // to a dead-end table.
    throw new Error("Cloud temporarily unreachable. Wait a few seconds and try again. (V2 fetch failed; not falling back to legacy because the data layer has migrated.)");
  }
  if (migrationDone && !fresh) {
    // Fetch SUCCEEDED but returned no row: the project doesn't exist in V2.
    // The add-in never creates projects, so there is no legitimate INSERT
    // case — this used to POST a skeleton row built from a bare {id}, which
    // resurrected projects deleted in PMS as ghost rows containing only the
    // new note/email (name, number, folder URL, milestones all missing).
    if (_signedOutForSaves()) throw new Error(SIGNED_OUT_SAVE_MSG);
    throw new Error("This project no longer exists in PMS (it may have been deleted). Refresh the pane and pick another project.");
  }

  // Pre-migration: legacy path is still authoritative
  return legacyApplyLocalChangeAndSave(projectId, mutateProject);
}
// This insert IS the save: since 2026-12-01 a filed email is recorded only in
// pms_project_emails (the project row no longer carries an emails[] list).
// Returns { duplicate: true } when this email is already filed to this project
// (someone else, or another pane, got there first), which is a success.
async function saveProjectEmailRow(projectId, emailRecord, savedToSharePoint, conversationId) {
  // No id means no row, and no row now means nothing was filed. This used to
  // return quietly because the inline list still held the email.
  if (!projectId || !emailRecord?.msgId) {
    throw new Error("This email has no message id yet (an unsent draft?), so it can't be filed to the project.");
  }
  // A signed-out token does not error on its own in every case; say why.
  await settyAuthReady;
  if (_signedOutForSaves()) throw new Error(SIGNED_OUT_SAVE_MSG);
  // Phase 6 dual-write: write both slim index fields AND new body/metadata
  // columns. Some fields (to/cc/preview/hasAttachments/attachmentNames/savedBy)
  // are not yet captured upstream in the add-in's emailRecord — they default
  // to empty/false. A future patch can enrich emailRecord at construction time
  // to fill these from the Outlook item; until then add-in saves will have
  // these fields blank in pms_project_emails. PMS-side saves already populate
  // all of them.
  const row = {
    record_id: emailRecord.id,
    project_id: projectId,
    msg_id: emailRecord.msgId,
    conversation_id: conversationId ?? (currentConversationId || null),
    subject: emailRecord.subject || "",
    from_name: emailRecord.from || "",
    from_address: emailRecord.fromAddress || "",
    to_addresses: emailRecord.to || "",
    cc_addresses: emailRecord.cc || "",
    // Explicit direction so Claude can reason about "what we sent" vs "what we received"
    // without inferring from the address. Firm domain (setty.com) sender => outgoing.
    direction: String(emailRecord.fromAddress || "").toLowerCase().endsWith("@setty.com") ? "outgoing" : "incoming",
    email_date: emailRecord.date || null,
    saved_at: emailRecord.savedAt || new Date().toISOString(),
    saved_by: emailRecord.savedBy || null,
    sp_folder_url: emailRecord.spFolderUrl || "",
    saved_to_sharepoint: !!savedToSharePoint,
    body_html_compressed: emailRecord.bodyHtmlCompressed || null,
    body_html_size: emailRecord.bodyHtmlSize || 0,
    body_text: emailRecord.bodyText || "",
    preview: emailRecord.preview || "",
    has_attachments: !!emailRecord.hasAttachments,
    attachment_names: emailRecord.attachmentNames || [],
  };
  // Throws on failure: there is no second copy anywhere, so a failed insert
  // means the email was NOT filed and the caller must say so.
  const res = await fetchWithRetry(SUPABASE_URL + "/rest/v1/" + PROJECT_EMAILS_TABLE, {
    method: "POST",
    headers: { ...SB_HEADERS, Prefer: "return=minimal" },
    body: JSON.stringify(row),
  }, { label: "sb project_emails insert", timeoutMs: 45000 });
  if (!res.ok) {
    const errText = await res.text();
    // (project_id, msg_id) is unique. A clash means the email is already filed
    // here; the old inline list was deduplicated before saving, the table says
    // so with a 409. Refresh the cache so the pane shows the existing record.
    if (res.status === 409 && /pms_project_emails_project_msg_uniq/.test(errText)) {
      try { await ensureProjectEmailMeta(projectId, { force: true }); } catch {}
      return { duplicate: true };
    }
    throw new Error("pms_project_emails POST HTTP " + res.status + ": " + errText.slice(0, 150));
  }
  // Keep the filed-email metadata cache in step with this insert so the
  // saved-indicator, chips and auto-save dedup gate see the new record
  // without a round-trip. If this project's cache was never loaded (its fetch
  // failed, or the save came from a flow that does not warm it), load it now:
  // the pane used to fall back to the project's inline list to find the email
  // it had just saved, and that list no longer exists.
  const _metaCache = _projEmailMetaCache.get(projectId);
  if (!_metaCache || !_metaCache.rows) {
    try { await ensureProjectEmailMeta(projectId, { force: true }); } catch {}
    return;
  }
  _recordEmailMetaLocal(projectId, {
    id: emailRecord.id,
    msgId: emailRecord.msgId,
    conversationId: conversationId ?? (currentConversationId || null),
    subject: emailRecord.subject || "",
    from: emailRecord.from || "",
    fromAddress: emailRecord.fromAddress || "",
    toAddresses: emailRecord.to || "",
    ccAddresses: emailRecord.cc || "",
    date: emailRecord.date || null,
    spFolderUrl: emailRecord.spFolderUrl || "",
    savedAt: emailRecord.savedAt || new Date().toISOString(),
    savedToSharePoint: !!savedToSharePoint,
  });
}

// ─── FILED-EMAIL METADATA (table-backed) ────────────────────────────────────
// Since the slim-load cutover, the bulk project load comes from the
// pms_projects_slim view, which omits the inline project.emails[] array.
// Everything that used to scan project.emails — the saved-email indicator,
// "Logged as RFI/Sub" chips, auto-save's already-filed gate, and the RFI/Sub
// recipient resolvers — now reads a per-project slice of pms_project_emails
// (the authoritative filed-email index: 15k+ rows vs the inline array's
// partial ~5k). Rows are mapped to the inline record field names so the
// matching code is unchanged. Cached per project with a short TTL; updated
// locally on every successful saveProjectEmailRow so gates never lag a save.
const _projEmailMetaCache = new Map(); // projectId -> { rows, at, promise }
const PROJ_EMAIL_META_TTL_MS = 3 * 60 * 1000;

function _mapEmailMetaRow(r) {
  return {
    id: r.record_id,
    msgId: r.msg_id,
    conversationId: r.conversation_id,
    subject: r.subject,
    from: r.from_name,
    fromAddress: r.from_address,
    toAddresses: r.to_addresses,
    ccAddresses: r.cc_addresses,
    date: r.email_date,
    spFolderUrl: r.sp_folder_url,
    savedAt: r.saved_at,
    savedBy: r.saved_by || "",
    savedToSharePoint: !!r.saved_to_sharepoint,
    // The pane's own read of a filed email (names minus signature pictures).
    // Without it a logged email with a PDF looked attachment-free whenever
    // Outlook's live attachment list was not ready, and the Save to
    // SharePoint button vanished.
    hasAttachments: !!r.has_attachments,
  };
}

// Sync accessor used by render-path code. Serves the warmed cache; falls back
// to an inline array only on the legacy pms_data path (pre-V2 safety net).
function _emailRowsFor(project) {
  if (!project) return [];
  const c = _projEmailMetaCache.get(project.id);
  if (c && c.rows) return c.rows;
  return project.emails || [];
}

async function ensureProjectEmailMeta(projectId, { force = false } = {}) {
  if (!projectId) return [];
  const cached = _projEmailMetaCache.get(projectId);
  if (!force && cached) {
    if (cached.rows && Date.now() - cached.at < PROJ_EMAIL_META_TTL_MS) return cached.rows;
    if (cached.promise) return cached.promise;
  }
  const promise = (async () => {
    const rows = await sbFetchAllRows(
      "pms_project_emails?project_id=eq." + encodeURIComponent(projectId) +
      "&select=record_id,msg_id,conversation_id,subject,from_name,from_address,to_addresses,cc_addresses,email_date,sp_folder_url,saved_at,saved_by,saved_to_sharepoint,has_attachments" +
      "&order=email_date.desc.nullslast,record_id.asc",
      "sb projectEmailMeta");
    const mapped = rows.map(_mapEmailMetaRow);
    _projEmailMetaCache.set(projectId, { rows: mapped, at: Date.now() });
    return mapped;
  })();
  // Stale-while-refreshing: keep serving old rows until the new fetch lands.
  _projEmailMetaCache.set(projectId, { rows: cached?.rows, at: cached?.at || 0, promise });
  try {
    return await promise;
  } catch (e) {
    // On failure keep any stale rows (better than nothing); with no rows at
    // all, callers fall back to project.emails / proceed — the DB-side
    // (project_id, msg_id) dedup still guards against double-filing.
    if (cached?.rows) {
      _projEmailMetaCache.set(projectId, { rows: cached.rows, at: cached.at });
      return cached.rows;
    }
    _projEmailMetaCache.delete(projectId);
    console.warn("projectEmailMeta fetch failed for", projectId, e.message);
    return [];
  }
}

// Local upsert after a successful table insert — no-op if the project's
// cache was never loaded (next ensure fetches the row anyway). Replaces any
// existing record for the same email (mirrors the inline replace on the
// SharePoint save path) so spFolderUrl/savedToSharePoint updates take.
function _recordEmailMetaLocal(projectId, rec) {
  const c = _projEmailMetaCache.get(projectId);
  if (!c || !c.rows) return;
  c.rows = c.rows.filter(e => !(e.id === rec.id || (rec.msgId && e.msgId === rec.msgId)));
  c.rows.unshift(rec);
}

// Local field-patch after a successful PATCH to pms_project_emails. The insert
// path has _recordEmailMetaLocal; the UPDATE path had nothing, so a Save-to
// SharePoint on an already-auto-logged email wrote sp_folder_url to the table
// but left this cache holding the pre-save row (spFolderUrl ""). Because
// _emailRowsFor prefers the cache over project.emails, refreshEmailSavedIndicator
// then read wasFiledToSharePoint === false and hid the "Open SharePoint folder"
// link on a save that had in fact succeeded.
function _patchEmailMetaLocal(projectId, msgId, patch) {
  const c = _projEmailMetaCache.get(projectId);
  if (!c || !c.rows || !msgId) return;
  c.rows = c.rows.map(e => (e.msgId === msgId ? { ...e, ...patch } : e));
}

function updateProjectInList(updatedProject) {
  allProjects = allProjects.map(p => p.id === updatedProject.id ? updatedProject : p);
}

// ─── FILING INTEGRITY: AUDIT LOG ─────────────────────────────────────────────
// Every filing operation (Save SP, Log RFI, Log Submittal, Log Note, …) writes
// a row to pms_filing_log so we have a permanent record of WHAT was filed,
// WHERE, and WHETHER VERIFICATION SUCCEEDED. The log is the foundation for
// (a) the reconcile sweep that PMS runs on open and (b) the resume-from-crash
// path in the failed-upload queue.
//
// Logging is fire-and-forget: a logging failure must NEVER block a save. We
// always console.warn but never throw to the caller.
const FILING_LOG_TABLE = "pms_filing_log";
const CLIENT_VERSION_STRING = (typeof window !== "undefined" && window.__appVersion) ? String(window.__appVersion) : "addin";

// ─── NEW-VERSION CHECK ───────────────────────────────────────────────────────
// A pinned pane keeps running the code it loaded until Outlook restarts, which
// can be days. The 2026-12-01 auto-log fix (pin the email and project before
// the first wait) was still not running in some panes on Dec 3: panes loaded
// Nov 18 and Nov 25 kept failing with "Cannot read properties of null
// (reading 'id')". So, at most every 10 minutes when the user moves to another
// email, fetch the live taskpane.html and compare its __appVersion with ours;
// if it changed, offer a reload. Never reloads on its own: a save or sweep may
// be running. Best effort: a failed check changes nothing and is retried later.
const PANE_UPDATE_CHECK_MS = 10 * 60 * 1000;
let _paneUpdateCheckedAt = 0;
let _paneUpdateChecking = false;

function servedPaneVersion(html) {
  const m = /window\.__appVersion\s*=\s*"([^"]+)"/.exec(String(html || ""));
  return m ? m[1] : null;
}

// The reload URL keeps Office's own query (?_host_Info=...; office.js reads it)
// and adds pmsv=<new version> so the WebView cannot serve the old page.
function paneReloadUrl(href, version) {
  const u = new URL(href);
  u.searchParams.set("pmsv", version);
  return u.toString();
}

async function checkForPaneUpdate() {
  const running = String(window.__appVersion || "");
  const now = Date.now();
  if (!running || _paneUpdateChecking || now - _paneUpdateCheckedAt < PANE_UPDATE_CHECK_MS) return;
  _paneUpdateCheckedAt = now;
  _paneUpdateChecking = true;
  try {
    const res = await fetch("taskpane.html?vcheck=" + now, { cache: "no-store" });
    if (!res.ok) return;
    const served = servedPaneVersion(await res.text());
    if (!served || served === running) return;
    const el = document.getElementById("paneUpdateBanner");
    const btn = document.getElementById("paneUpdateBannerBtn");
    if (!el || !btn) return;
    btn.onclick = () => { window.location.replace(paneReloadUrl(window.location.href, served)); };
    el.classList.add("show");
  } catch (e) {
    console.warn("[update-check] skipped:", e?.message || e);
  } finally {
    _paneUpdateChecking = false;
  }
}

function _getCurrentUserEmail() {
  try { return msalAccount?.username || ""; } catch { return ""; }
}

// Write a single audit-log row. `record` shape:
//   {
//     project_id:     "<uuid>",                              // required
//     msg_id:         "<itemId>" | null,
//     operation:      "email-sp" | "rfi-new" | …,            // required
//     sp_folder_url:  "<url>" | null,
//     files:          [{ name, size, sha256, contentType, verified }],
//     email_subject:  "<subject>",
//     status:         "success" | "verified" | "failed" | "partial" | "queued" | "retrying",  // required
//     error:          "<message>" | null,
//     retried:        <int>,
//     client_op_id:   "<id>" | undefined,   // idempotency key, see below
//   }
//
// Idempotency: every row carries a client_op_id (unique index on the table). The
// insert is sent with on_conflict + ignore-duplicates, so re-sending the same id
// is a no-op that still answers 2xx. That makes both the transport retry below
// and flushPendingFilingLogs() safe: a first attempt that landed but whose
// response was lost can no longer produce a second row. Callers that must survive
// a crash (completeFilingIntent) mint the id once and store it with the pending
// row so the re-send reuses it; everyone else gets a fresh id per call, which
// still covers the in-call retry. A deliberate re-file is a new call, so it logs.
function _newFilingOpId() {
  try {
    if (typeof crypto !== "undefined" && crypto.randomUUID) return crypto.randomUUID();
  } catch {}
  return Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 12);
}

async function logFilingOp(record) {
  if (!record || !record.project_id || !record.operation || !record.status) {
    console.warn("[filing-log] dropped malformed record:", record);
    return null;
  }
  const row = {
    project_id:     record.project_id,
    msg_id:         record.msg_id || null,
    operation:      record.operation,
    sp_folder_url:  record.sp_folder_url || null,
    files:          record.files || null,
    email_subject:  record.email_subject || null,
    status:         record.status,
    error:          record.error ? String(record.error).slice(0, 1000) : null,
    user_email:     _getCurrentUserEmail(),
    client_version: CLIENT_VERSION_STRING,
    retried:        record.retried || 0,
    client_op_id:   record.client_op_id || _newFilingOpId(),
  };
  try {
    const body = JSON.stringify(row);
    const res = await fetchWithRetry(SUPABASE_URL + "/rest/v1/" + FILING_LOG_TABLE + "?on_conflict=client_op_id", {
      method: "POST",
      // ignore-duplicates: a row with this client_op_id already exists, so the
      // insert is skipped and PostgREST still answers 201 (treated as success).
      headers: { ...SB_HEADERS, Prefer: "return=minimal,resolution=ignore-duplicates" },
      body,
      // keepalive lets the insert outlive the pane: if the user closes the
      // taskpane (or Outlook navigates) right after a save completes, the
      // browser still delivers the request instead of aborting it. Browsers
      // cap keepalive bodies at 64 KB, so only ask for it when the row fits —
      // a save with hundreds of attachments still logs, just without it.
      keepalive: body.length < 60000,
    }, { label: "sb filing-log insert", maxAttempts: 2 });
    if (!res.ok) {
      const txt = await res.text().catch(() => "");
      console.warn("[filing-log] insert failed:", res.status, txt.slice(0, 200));
      return null;
    }
    return true;
  } catch (e) {
    console.warn("[filing-log] insert threw (non-fatal):", e.message);
    return null;
  }
}

// Convenience: GET recent filing-log rows for a project. Used by the reconcile
// sweep in PMS (not the add-in), but kept here so the row shape stays in sync.
async function fetchRecentFilingLog(projectId, sinceIso) {
  try {
    const sinceClause = sinceIso ? "&created_at=gte." + encodeURIComponent(sinceIso) : "";
    const url = SUPABASE_URL + "/rest/v1/" + FILING_LOG_TABLE +
      "?project_id=eq." + encodeURIComponent(projectId) +
      "&order=created_at.desc" +
      sinceClause +
      "&limit=200";
    const res = await fetchWithRetry(url, { headers: SB_HEADERS }, { label: "sb filing-log fetch", maxAttempts: 2 });
    if (!res.ok) return [];
    return await res.json();
  } catch (e) {
    console.warn("[filing-log] fetch failed:", e.message);
    return [];
  }
}

// ─── FILING INTEGRITY: CRASH-RECOVERY QUEUE ─────────────────────────────────
// localStorage map of saves currently in flight. We can't rely on the audit
// log alone to detect interrupted saves — if the browser/tab crashes between
// the PUT and the log-row insert, no row ever lands. So at the start of every
// save flow we add an entry to this map; on success we delete it. On taskpane
// open, any leftover entries indicate "a save was interrupted — retry it."
//
// Entry shape: { queueId, project_id, project_name, msg_id, operation,
//                email_subject, started_at, attempts,
//                completed_at?, pendingLog? }
//   completed_at + pendingLog mark a save whose UPLOAD finished but whose
//   audit-log row never landed (network blip, pane closed mid-insert). Such
//   an entry is not an interrupted save — nothing needs re-uploading — so it
//   never shows in the "did not complete" banner; flushPendingFilingLogs()
//   re-sends the stored row on the next taskpane open and dequeues it then.
// Map shape: { [queueId]: entry }
//
// One entry per (msg_id, operation): a retry of the same save reuses the
// existing entry's queueId and bumps `attempts`, so a save that failed once
// and then succeeded is dequeued by the success — not left behind as a ghost
// that nags for seven days about an email that was in fact filed.
const FILING_QUEUE_KEY = "settyPms:filingQueue";

function _readFilingQueue() {
  try { return JSON.parse(localStorage.getItem(FILING_QUEUE_KEY) || "{}"); } catch { return {}; }
}
function _writeFilingQueue(q) {
  try { localStorage.setItem(FILING_QUEUE_KEY, JSON.stringify(q)); } catch (e) {
    console.warn("[filing-queue] write failed:", e.message);
  }
}

// Finds the queueId of an existing entry for the same (msg_id, operation) so a
// retry continues that entry instead of minting a sibling. Entries without a
// msg_id (rare — item id unavailable) can't be matched and always get a fresh id.
function _findFilingIntentId(q, msgId, operation) {
  if (!msgId) return null;
  for (const id in q) {
    const e = q[id];
    if (e && e.msg_id === msgId && e.operation === operation) return id;
  }
  return null;
}

function enqueueFilingIntent(entry) {
  if (!entry || !entry.project_id || !entry.operation) return null;
  const q = _readFilingQueue();
  const queueId = entry.queueId
    || _findFilingIntentId(q, entry.msg_id || null, entry.operation)
    || (Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 7));
  // A re-save replaces any completed-but-unlogged marker: the user is filing
  // this email again, so the new attempt's own outcome is what gets logged.
  q[queueId] = {
    queueId,
    project_id:    entry.project_id,
    project_name:  entry.project_name || "",
    msg_id:        entry.msg_id || null,
    operation:     entry.operation,
    email_subject: entry.email_subject || "",
    started_at:    new Date().toISOString(),
    attempts:      (q[queueId]?.attempts || 0) + 1,
  };
  _writeFilingQueue(q);
  return queueId;
}

function dequeueFilingIntent(queueId) {
  if (!queueId) return;
  const q = _readFilingQueue();
  if (q[queueId]) {
    delete q[queueId];
    _writeFilingQueue(q);
  }
}

// Success path for every filing flow: write the audit row, and only THEN
// clear the crash-recovery intent. The old order (fire-and-forget insert,
// then an immediate synchronous dequeue) had a hole the queue was built to
// close: close the pane in that window and neither the log row nor the queue
// entry survives, so a real save left no record anywhere. Now, if the insert
// fails, the entry stays — flagged completed, carrying the row — and is
// re-sent on next open by flushPendingFilingLogs(). Nothing is re-uploaded.
// Returns true when the row landed and the entry was cleared.
async function completeFilingIntent(queueId, record) {
  // Mint the idempotency key here, before the first attempt, so the copy stored
  // in pendingLog on failure carries the same id the failed attempt used. If
  // that attempt actually landed, the re-send is ignored instead of doubling up.
  record = { ...record, client_op_id: record.client_op_id || _newFilingOpId() };
  const logged = await logFilingOp(record);
  if (logged) {
    dequeueFilingIntent(queueId);
    return true;
  }
  if (queueId) {
    const q = _readFilingQueue();
    if (q[queueId]) {
      q[queueId].completed_at = new Date().toISOString();
      q[queueId].pendingLog = record;
      _writeFilingQueue(q);
    }
  }
  return false;
}

// Re-sends audit rows for saves that completed but never got logged (see
// completeFilingIntent). Best-effort and sequential; an entry that still
// won't log stays for the next open, until the 7-day prune.
async function flushPendingFilingLogs() {
  const q = _readFilingQueue();
  const ids = Object.keys(q).filter(id => q[id] && q[id].pendingLog);
  for (const id of ids) {
    const record = { ...q[id].pendingLog, retried: (q[id].pendingLog.retried || 0) + 1 };
    const logged = await logFilingOp(record);
    if (logged) dequeueFilingIntent(id);
  }
}

// Multi-pane safety. The queue lives in localStorage, which every open pane
// shares, but a save only runs in one of them. "Older than N seconds" alone
// can't tell a crashed save from a slow live one (big attachments, VPN), so a
// second pane used to report the first pane's healthy upload as "did not
// complete". A save now stamps heartbeat_at on its entry while it runs, and an
// entry counts as orphaned only when its last sign of life (heartbeat, else
// start) is older than FILING_ORPHAN_AGE_MS. The age is several beats wide so
// a throttled background-pane timer doesn't trip it.
const FILING_HEARTBEAT_MS  = 15 * 1000;
const FILING_ORPHAN_AGE_MS = 2 * 60 * 1000;

// Starts beating for `queueId`; returns a stop function. Only refreshes an entry
// that still exists (a finished save has dequeued it, and a beat must never
// resurrect it) and leaves started_at alone, since dismissFilingIntents and
// retry detection key off it.
function startFilingHeartbeat(queueId) {
  if (!queueId) return () => {};
  const beat = () => {
    const q = _readFilingQueue();
    const e = q[queueId];
    if (!e || e.pendingLog) return;
    e.heartbeat_at = new Date().toISOString();
    _writeFilingQueue(q);
  };
  beat();
  const timer = setInterval(beat, FILING_HEARTBEAT_MS);
  return () => clearInterval(timer);
}

// Returns array of entries with no sign of life for FILING_ORPHAN_AGE_MS
// ("orphaned"): almost certainly a crash from a previous session, not a save
// still running in this pane or another one.
function getOrphanedFilingIntents() {
  const q = _readFilingQueue();
  const now = Date.now();
  const out = [];
  for (const id in q) {
    const entry = q[id];
    if (!entry || entry.pendingLog) continue; // upload finished; only the log row is owed
    const lastAlive = Math.max(
      new Date(entry.started_at).getTime() || 0,
      new Date(entry.heartbeat_at || 0).getTime() || 0
    );
    if (now - lastAlive > FILING_ORPHAN_AGE_MS) out.push(entry);
  }
  return out;
}

// Best-effort: prune entries older than 7 days. They're stale enough that the
// user has presumably moved on; we don't want to nag forever.
function pruneAncientFilingIntents() {
  const q = _readFilingQueue();
  const cutoff = Date.now() - 7 * 24 * 60 * 60 * 1000;
  let changed = false;
  for (const id in q) {
    if (new Date(q[id].started_at).getTime() < cutoff) {
      delete q[id];
      changed = true;
    }
  }
  if (changed) _writeFilingQueue(q);
}

// Dismisses exactly the entries the user was shown, and nothing else.
//   * Entries that only owe an audit-log row (pendingLog) are never dismissed:
//     their upload finished, and the row is re-sent by flushPendingFilingLogs().
//     Wiping them (as the old "Dismiss all" did with an empty queue) silently
//     lost the audit record of a real save.
//   * `started_at` must still match what was rendered. enqueueFilingIntent reuses
//     a queueId for a retry of the same email+operation, so a save the user (or
//     another pane) restarted after the banner drew is a live save now, not the
//     orphan that was on screen, and is left alone.
// Re-reads the queue right before writing so a change made by another pane
// between render and click isn't overwritten with a stale copy.
function dismissFilingIntents(targets) {
  const q = _readFilingQueue();
  let changed = false;
  for (const t of targets) {
    const e = q[t.queueId];
    if (!e || e.pendingLog || e.started_at !== t.started_at) continue;
    delete q[t.queueId];
    changed = true;
  }
  if (changed) _writeFilingQueue(q);
}

// Banner UI: show pending entries on the main view, each with its own dismiss
// (x) plus a Dismiss all. We deliberately don't auto-resume: the user has to
// consciously open the email and click Save again. That avoids surprising
// re-uploads and keeps the recovery path simple (no Graph-only fetch +
// reconstruction logic).
function showPendingFilingBanner() {
  pruneAncientFilingIntents();
  // Saves that finished but never logged: re-send their audit rows in the
  // background. They're excluded from the banner either way.
  flushPendingFilingLogs().catch(e => console.warn("[filing-queue] log flush failed:", e.message));
  renderPendingFilingBanner();
}

function renderPendingFilingBanner() {
  const pending = getOrphanedFilingIntents();
  const banner = document.getElementById("filingPendingBanner");
  if (!banner) {
    // First-time render: inject the banner into the DOM
    const mainView = document.getElementById("mainView");
    if (!mainView) return;
    const el = document.createElement("div");
    el.id = "filingPendingBanner";
    el.style.cssText = "display:none;background:#fef3c7;border:1px solid #f59e0b;color:#78350f;padding:8px 12px;margin:8px 12px;border-radius:6px;font-size:12px;";
    mainView.insertBefore(el, mainView.firstChild);
  }
  const b = document.getElementById("filingPendingBanner");
  if (pending.length === 0) { b.style.display = "none"; return; }
  const target = e => ({ queueId: e.queueId, started_at: e.started_at });
  const lines = pending.slice(0, 5).map(e =>
    `<div style="margin:4px 0;display:flex;gap:6px;align-items:baseline">` +
      `<span style="flex:1">⚠ <strong>${escHtml(e.operation)}</strong> · ${escHtml((e.email_subject || "(no subject)").slice(0, 60))} — interrupted ${_relativeTime(e.started_at)}</span>` +
      `<button type="button" class="filing-banner-dismiss-one" data-qid="${escHtml(e.queueId)}" data-started="${escHtml(e.started_at)}" title="Dismiss this one" aria-label="Dismiss this save" style="font-size:13px;line-height:1;padding:0 5px;border:none;background:transparent;color:#78350f;cursor:pointer">×</button>` +
    `</div>`
  );
  const moreNote = pending.length > 5 ? `<div style="margin-top:4px;opacity:0.7">…and ${pending.length - 5} more</div>` : "";
  b.innerHTML = `
    <div style="font-weight:600;margin-bottom:4px">${pending.length} previous save${pending.length === 1 ? "" : "s"} did not complete</div>
    ${lines.join("")}
    ${moreNote}
    <div style="margin-top:6px;display:flex;gap:8px">
      <button id="filingBannerDismiss" style="font-size:11px;padding:3px 9px;border:1px solid #d97706;background:#fff;border-radius:4px;cursor:pointer">Dismiss all</button>
      <span style="font-size:11px;opacity:0.7;align-self:center">Open the email in Outlook and click Save again to retry.</span>
    </div>
  `;
  b.style.display = "";
  b.querySelectorAll(".filing-banner-dismiss-one").forEach(btn => {
    btn.onclick = () => {
      dismissFilingIntents([{ queueId: btn.dataset.qid, started_at: btn.dataset.started }]);
      renderPendingFilingBanner();
    };
  });
  const dismissBtn = document.getElementById("filingBannerDismiss");
  if (dismissBtn) {
    // Everything that was listed (including the ones past the first 5), not
    // the whole queue.
    dismissBtn.onclick = () => {
      dismissFilingIntents(pending.map(target));
      renderPendingFilingBanner();
    };
  }
}

function _relativeTime(iso) {
  const ms = Date.now() - new Date(iso).getTime();
  if (ms < 60 * 1000) return "just now";
  if (ms < 60 * 60 * 1000) return Math.floor(ms / 60000) + "m ago";
  if (ms < 24 * 60 * 60 * 1000) return Math.floor(ms / 3600000) + "h ago";
  return Math.floor(ms / 86400000) + "d ago";
}

// Active (Mon–Fri) milliseconds between two instants. All of Saturday and
// Sunday (local time) are skipped, so a Friday-evening client email doesn't
// trip the response clock until the equivalent point on Monday. Walks the span
// one local day at a time, counting only weekday segments — handles partial
// first/last days correctly.
function businessMsBetween(from, to) {
  const end = new Date(to).getTime();
  let cursor = new Date(from).getTime();
  if (!(end > cursor)) return 0;
  let total = 0;
  while (cursor < end) {
    const d = new Date(cursor);
    const nextMidnight = new Date(d);
    nextMidnight.setHours(24, 0, 0, 0);
    const segEnd = Math.min(nextMidnight.getTime(), end);
    const day = d.getDay();                 // 0 Sun … 6 Sat
    if (day !== 0 && day !== 6) total += segEnd - cursor;
    cursor = segEnd;
  }
  return total;
}
// A flagged email stays hidden until this much business time has elapsed since
// the latest unanswered client message — "24 hours, minus the weekend".
const RESPONSE_GRACE_MS = 24 * 60 * 60 * 1000;

function getEmailProjectMap() {
  try {
    return JSON.parse(localStorage.getItem(EMAIL_PROJECT_MAP_STORAGE_KEY) || "{}");
  } catch {
    return {};
  }
}
function getConversationProjectMap() {
  try {
    return JSON.parse(localStorage.getItem(EMAIL_CONVO_PROJECT_MAP_STORAGE_KEY) || "{}");
  } catch {
    return {};
  }
}
// Cap the per-email/per-thread tag maps. They accumulate one entry per tagged
// email forever (~150-char REST-id keys) and were never pruned — months of
// heavy filing eventually crowds the localStorage quota the projects cache
// needs, and the only symptom is pane opens quietly getting slow again.
// Plain-object string keys keep insertion order (and JSON round-trips preserve
// it), so the FIRST keys are the oldest tags — drop those. Cloud thread tags
// (pms_email_thread_tags) still restore anything pruned here.
function _pruneMapToCap(map, cap) {
  const keys = Object.keys(map);
  if (keys.length <= cap) return map;
  for (const k of keys.slice(0, keys.length - cap)) delete map[k];
  return map;
}
function saveEmailProjectMap(map) {
  localStorage.setItem(EMAIL_PROJECT_MAP_STORAGE_KEY, JSON.stringify(_pruneMapToCap(map || {}, 2000)));
}
function saveConversationProjectMap(map) {
  localStorage.setItem(EMAIL_CONVO_PROJECT_MAP_STORAGE_KEY, JSON.stringify(_pruneMapToCap(map || {}, 3000)));
}
async function saveSharedConversationProjectTag(conversationId, projectId) {
  if (!conversationId || !projectId) return;
  const payload = {
    conversation_id: conversationId,
    project_id: projectId,
    tagged_by: msalAccount?.username || msalAccount?.name || "unknown",
    updated_at: new Date().toISOString(),
  };
  const url = SUPABASE_URL + "/rest/v1/" + EMAIL_THREAD_TAGS_TABLE + "?on_conflict=conversation_id";
  try {
    const res = await fetch(url, {
      method: "POST",
      headers: { ...SB_HEADERS, "Prefer": "resolution=merge-duplicates,return=minimal" },
      body: JSON.stringify(payload),
    });
    if (!res.ok) {
      const errText = await res.text();
      console.warn("Shared conversation tag save failed:", res.status, errText);
    }
  } catch (e) {
    console.warn("Shared conversation tag save failed:", e);
  }
}
async function clearSharedConversationProjectTag(conversationId) {
  if (!conversationId) return;
  const url = SUPABASE_URL + "/rest/v1/" + EMAIL_THREAD_TAGS_TABLE + "?conversation_id=eq." + encodeURIComponent(conversationId);
  try {
    const res = await fetch(url, { method: "DELETE", headers: { ...SB_HEADERS, Prefer: "return=minimal" } });
    if (!res.ok) {
      const errText = await res.text();
      console.warn("Shared conversation tag clear failed:", res.status, errText);
    }
  } catch (e) {
    console.warn("Shared conversation tag clear failed:", e);
  }
}
async function getSharedConversationProjectId(conversationId) {
  if (!conversationId) return "";
  const url =
    SUPABASE_URL +
    "/rest/v1/" +
    EMAIL_THREAD_TAGS_TABLE +
    "?conversation_id=eq." + encodeURIComponent(conversationId) +
    "&select=project_id&limit=1";
  try {
    const res = await fetch(url, { headers: SB_HEADERS });
    if (!res.ok) return "";
    const rows = await res.json();
    return rows?.[0]?.project_id || "";
  } catch {
    return "";
  }
}

// Returns full thread-tag info including who tagged it. Used by
// restoreProjectSelectionForCurrentEmail to show an attribution banner
// when a colleague tagged this thread (so the user knows their tag
// inheritance came from someone else, not their own past click).
async function getSharedConversationTag(conversationId) {
  if (!conversationId) return null;
  const url =
    SUPABASE_URL +
    "/rest/v1/" +
    EMAIL_THREAD_TAGS_TABLE +
    "?conversation_id=eq." + encodeURIComponent(conversationId) +
    "&select=project_id,tagged_by,updated_at&limit=1";
  try {
    const res = await fetch(url, { headers: SB_HEADERS });
    if (!res.ok) return null;
    const rows = await res.json();
    return rows?.[0] || null;
  } catch {
    return null;
  }
}
// The small line over a project's name in the picker, the suggestions and the
// selected badge. An awarded project shows its number, as it always has. A
// PIPELINE project shows who the pursuit is with ("with BuildCo"): the same
// job can be pursued with several primes, each its own record, and a pursuit
// often has no number yet. Falls back to the client, then the number.
// A company name with punctuation, spacing and legal suffixes (LLP, PC, …)
// removed, and "&" / "+" read as "and", so "Perkins&Will" and "Perkins and
// Will" are one firm. Mirrors companySquash() in SettyPMS.html.
function companySquashName(s) {
  return String(s || "").toLowerCase().replace(/\s*[&+]\s*/g, " and ")
    .replace(/\b(llp|llc|inc|pc|pllc|dpc|corp|co|ltd|pa)\b\.?/g, "")
    .replace(/[^a-z0-9]/g, "");
}
// The ilike pattern that narrows the directory read before the name match.
// It asks for the name's first real word only, because the whole name would
// miss the same firm spelled another way ("&" for "and", a dropped comma).
// The match afterwards decides; this only keeps the read small.
function companyLookupPattern(name) {
  const esc = t => String(t).replace(/\\/g, "\\\\").replace(/[%_*]/g, m => "\\" + m);
  const words = (String(name || "").match(/[A-Za-z0-9]{3,}/g) || []).filter(w => !/^(and|the|llp|llc|inc|pllc|dpc|corp|ltd)$/i.test(w));
  return "*" + esc(words[0] || String(name || "").trim()) + "*";
}
// The PostgREST filter for that read: the pattern against the company's name,
// its legal name and its AKA list (client->>aka is the list as text).
function companyLookupFilter(pattern) {
  const q = '"' + String(pattern).replace(/\\/g, "\\\\").replace(/"/g, '\\"') + '"';
  return "or=" + encodeURIComponent("(client->>name.ilike." + q + ",client->>legalName.ilike." + q + ",client->>aka.ilike." + q + ")");
}
// Which directory row a company name refers to, or undefined for a new company.
function pickDirectoryCompany(rows, target) {
  const list = (rows || []).filter(r => r && r.client && r.client.name);
  const t = String(target || "").trim().toLowerCase();
  const ts = companySquashName(target);
  if (!t) return undefined;
  const others = r => [r.client.legalName].concat(Array.isArray(r.client.aka) ? r.client.aka : []).filter(Boolean);
  return list.find(r => r.client.name.trim().toLowerCase() === t)
    || list.find(r => ts && companySquashName(r.client.name) === ts)
    || list.find(r => ts && others(r).some(a => companySquashName(a) === ts))
    || list.find(r => {
         const n = companySquashName(r.client.name);
         return ts.length >= 3 && n.length >= 3 && (n.startsWith(ts) || ts.startsWith(n));
       });
}
function pipelinePrimeOf(project) {
  if (!project || isProjectAwarded(project)) return "";
  const pick = [project.prime, project.clientName].map(v => String(v || "").trim()).find(v => v && !isSettyFirm(v));
  return pick || "";
}
function projectSmallLabel(project) {
  if (!project) return "";
  const prime = pipelinePrimeOf(project);
  return prime ? "with " + prime : String(project.projectNumber || "");
}
function selectedProjectBadgeLabel(project) {
  if (!project) return "";
  if (isProjectAwarded(project)) return "✓ " + (project.projectNumber ? project.projectNumber + " — " : "") + (project.name || "");
  const prime = pipelinePrimeOf(project);
  return "✓ " + (!prime && project.projectNumber ? project.projectNumber + " — " : "") + (project.name || "") +
    " (Pipeline" + (prime ? " · with " + prime : "") + ")";
}

function isProjectAwarded(project) {
  if (!project) return true;
  const explicit = [project.awarded, project.isAwarded, project.is_awarded].find(v => typeof v === "boolean");
  if (typeof explicit === "boolean") return explicit;

  const statusText = [
    project.awardStatus,
    project.projectStatus,
    project.status,
    project.stage,
    project.phase,
    project.lifecycleStatus,
    project.bidStatus,
  ].find(v => typeof v === "string" && v.trim());

  if (!statusText) return true;
  const normalized = statusText.trim().toLowerCase();
  if (/(awarded|active|construction|in progress|won)/.test(normalized)) return true;
  if (/(pipeline|not awarded|proposal|bidding|bid|pursuit|precon|opportunity|lead)/.test(normalized)) return false;
  return true;
}

// ── Proposal step 1: have Claude read the saved request ─────────────────────
// Every proposal starts by filing the request email to the pipeline project.
// This row then opens the person's own Claude with a prompt that reads the
// email, its thread and the Proposals folder through the Setty PMS connector
// and stages the facts with save_proposal_intake. The field rules live in that
// tool's description (setty-pms proposalIntake.js), so this prompt stays short
// and cannot drift from them. The pane writes nothing: the facts are ticked and
// applied in the PMS (Proposal section, "Set up from the request").
// Pure (proposalIntakeButton.test.mjs slices both functions out).
// saved: the filed-email row for the open email on this project, or null.
// att: where the email's attachments stand (proposalAttachmentStatus):
// { status: "none" | "filed" | "checking" | "nofolder" | "missing", missing: n }.
function proposalIntakeState(project, pipeline, saved, att) {
  if (!project || !pipeline) return { show: false };
  const applied = project.rfpIntake && project.rfpIntake.appliedAt ? String(project.rfpIntake.appliedAt).slice(0, 10) : "";
  if (!saved) {
    return {
      show: true, canRun: false, label: "📥 Have Claude set up the proposal",
      text: "New request? Press Save to Project first. Its attachments go to the project's Proposals folder, then Claude can read it all and fill in the PMS record for you.",
      note: "", noteKind: "", fileLabel: "",
    };
  }
  const a = att || { status: "none", missing: 0 };
  const n = Number(a.missing) || 0;
  let note = "", noteKind = "", fileLabel = "";
  if (a.status === "missing" && n > 0) {
    note = "⚠ " + n + " attachment" + (n > 1 ? "s are" : " is") + " not in the project's Proposals folder yet, so Claude cannot read " + (n > 1 ? "them" : "it") + ".";
    noteKind = "warn";
    fileLabel = "📎 File " + n + " attachment" + (n > 1 ? "s" : "") + " to the Proposals folder";
  } else if (a.status === "nofolder") {
    note = "⚠ This project has no proposal folder yet, so the attachments have nowhere to go. Create it in the PMS (Overview tab, Proposal Folder), then come back to this email.";
    noteKind = "warn";
  } else if (a.status === "filed") {
    note = "✓ The attachments are filed where Claude can read them.";
    noteKind = "ok";
  } else if (a.status === "checking") {
    note = "Checking the Proposals folder for the attachments…";
    noteKind = "info";
  }
  return {
    show: true, canRun: true,
    label: applied ? "📥 Have Claude read the request again" : "📥 Have Claude set up the proposal",
    text: applied
      ? "This project's record was set up from the request on " + applied + ". A new read replaces the staged one; nothing changes until you tick and Apply in the PMS."
      : "This email is saved. Next: Claude reads it and stages the facts (client, dates, contacts, scope) for you to tick in the PMS.",
    note, noteKind, fileLabel,
  };
}
// ── Request attachments → the project's Proposals folder ────────────────────
// A pipeline project has no project folder, so "Save to Project" keeps the
// email text only. The RFP / RFQ is usually an attachment, and Claude can read
// it only from SharePoint, so the files go into the proposal folder the PMS
// made (project.proposalFolderUrl). Rules: the folder is found by GETting that
// link (never assembled), a file already there by that name is never replaced
// or renamed over (it is left and counted as "already there"), and a refused
// upload is named, not swallowed.
// The name a file gets in SharePoint (same cleaning as the email uploader).
function spSafeFileName(name) {
  return String(name || "attachment").replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-").trim() || "attachment";
}
// Pure. names: attachment names as Outlook gives them; existing: names in the
// folder. Signature pictures are left out; a repeated name is filed once.
function proposalAttachmentPlan(names, existing, signatureRe) {
  const have = new Set((existing || []).map(n => String(n || "").toLowerCase()));
  const seen = new Set(), toUpload = [], already = [];
  for (const raw of names || []) {
    const name = String(raw || "").trim();
    if (!name || (signatureRe && signatureRe.test(name))) continue;
    const key = spSafeFileName(name).toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    (have.has(key) ? already : toUpload).push(name);
  }
  return { toUpload, already };
}
// Pure. att status for the row from what is known so far. listing: the
// folder's file names, null while unread, or { error } when it could not be read.
function proposalAttachmentStatus(project, saved, names, listing, signatureRe) {
  const plan = proposalAttachmentPlan(names, [], signatureRe);
  if (!plan.toUpload.length) return { status: "none", missing: 0 };
  if (saved && saved.spFolderUrl) return { status: "filed", missing: 0 };
  if (!project || !project.proposalFolderUrl) return { status: "nofolder", missing: 0 };
  if (!listing) return { status: "checking", missing: 0 };
  if (!Array.isArray(listing)) return { status: "missing", missing: plan.toUpload.length };
  const left = proposalAttachmentPlan(names, listing, signatureRe).toUpload.length;
  return left ? { status: "missing", missing: left } : { status: "filed", missing: 0 };
}
// Pure. The drive-root-relative path of a folder item Graph returned.
function driveItemRootPath(item) {
  const parent = String((item && item.parentReference && item.parentReference.path) || "");
  const i = parent.indexOf("root:");
  if (i < 0 || !item || !item.name) return "";
  let dir = parent.slice(i + 5);
  try { dir = decodeURIComponent(dir); } catch (e) { /* a literal % in a folder name */ }
  return (dir.replace(/\/+$/, "") + "/" + item.name).replace(/^\/+/, "");
}
const _proposalFolders = new Map(); // project id -> { at, driveId, id, path, webUrl, names }
const PROPOSAL_FOLDER_MS = 10 * 60 * 1000;
function openEmailAttachmentNames(item) {
  const it = item || emailItem;
  if (!it || !Array.isArray(it.attachments)) return [];
  return it.attachments
    .filter(a => a.attachmentType === Office.MailboxEnums.AttachmentType.File && !a.isInline)
    .map(a => a.name || "");
}
// The Proposals library on the NYC Projects site (the same id the PMS creates
// proposal folders in, SP_PROPOSALS_DRIVE_ID in SettyPMS.html). Its folders
// sit at the library's root, named by the PMS.
const SP_PROPOSALS_DRIVE_ID = "b!ZARYqukTtE6K1Mpv9bngAehneskb-yNKopp1Ol1X1BD05MwIg6LcTbBQFEDE4JKC";
// Pure. The folder's name: the last segment of its link, decoded.
function proposalFolderNameFromUrl(url) {
  const clean = String(url || "").split(/[?#]/)[0].replace(/\/+$/, "");
  const last = clean.slice(clean.lastIndexOf("/") + 1);
  if (!last || !/^https:\/\//i.test(clean)) return "";
  try { return decodeURIComponent(last); } catch (e) { return last; }
}
// GET the proposal folder behind project.proposalFolderUrl and list its files.
// Looked up by name at the root of the Proposals library, where the PMS makes
// them; a link that points elsewhere is resolved through Graph's shares route.
async function loadProposalFolder(project, token, force) {
  const hit = _proposalFolders.get(project.id);
  if (!force && hit && hit.names && hit.url === project.proposalFolderUrl && Date.now() - hit.at < PROPOSAL_FOLDER_MS) return hit;
  const select = "?$select=id,name,webUrl,folder,parentReference";
  let item = null;
  const name = proposalFolderNameFromUrl(project.proposalFolderUrl);
  if (name) {
    try { item = await graphFetch("GET", "/drives/" + SP_PROPOSALS_DRIVE_ID + "/root:/" + encodeDrivePath(name) + select, null, token); }
    catch (e) { if (!/Graph 404/.test(String(e && e.message))) throw e; }
  }
  if (!item) {
    const b64 = btoa(unescape(encodeURIComponent(String(project.proposalFolderUrl)))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
    try { item = await graphFetch("GET", "/shares/u!" + b64 + "/driveItem" + select, null, token); }
    catch (e) { throw new Error("The project's proposal folder was not found in SharePoint. Check the Proposal Folder link on the project's Overview tab in the PMS. (" + String(e && e.message || e).slice(0, 80) + ")"); }
  }
  if (!item || !item.id || !item.folder) throw new Error("The project's Proposal Folder link does not open a SharePoint folder. Check it on the project's Overview tab in the PMS.");
  const driveId = item.parentReference && item.parentReference.driveId;
  const path = driveItemRootPath(item);
  if (!driveId || !path) throw new Error("Could not work out where the proposal folder is in SharePoint.");
  const names = [];
  let next = "/drives/" + driveId + "/items/" + item.id + "/children?$select=name&$top=200";
  for (let page = 0; next && page < 10; page++) {
    const res = await graphFetch("GET", next, null, token);
    (res && res.value || []).forEach(c => { if (c && c.name) names.push(c.name); });
    const link = res && res["@odata.nextLink"];
    next = link ? link.replace("https://graph.microsoft.com/v1.0", "") : "";
  }
  const out = { at: Date.now(), url: project.proposalFolderUrl, driveId, id: item.id, path, webUrl: item.webUrl || project.proposalFolderUrl, names };
  _proposalFolders.set(project.id, out);
  return out;
}
// One file, never over an existing one. Returns "" when filed, else why not.
// The description written on an attachment the pane files in SharePoint (the
// file's built-in Description field): which email it came with and which
// project, so the file explains itself when found on its own. Plain text, one
// line, at most 400 characters. Pure (attachmentDescription.test.mjs).
// email: { subject, fromName, fromAddr, date }; any may be empty.
function attachmentDescription(project, email, filedBy) {
  const clean = v => String(v == null ? "" : v).replace(/\s+/g, " ").trim();
  const e = email || {};
  const day = v => { const d = v ? new Date(v) : null; return d && !isNaN(d) ? d.toISOString().slice(0, 10) : ""; };
  const subj = clean(e.subject).slice(0, 150);
  const from = clean(e.fromName) && clean(e.fromAddr) && clean(e.fromName).toLowerCase() !== clean(e.fromAddr).toLowerCase()
    ? clean(e.fromName) + " <" + clean(e.fromAddr) + ">"
    : clean(e.fromName) || clean(e.fromAddr);
  const sent = day(e.date);
  const proj = [clean(project && project.projectNumber), clean(project && project.name).slice(0, 80)].filter(Boolean).join(" ");
  const parts = [
    "Attachment to the email " + (subj ? "\"" + subj + "\"" : "(no subject)") + (from ? " from " + from : "") + (sent ? ", " + sent : "") + ".",
    proj ? "Project: " + proj + "." : "",
    "Filed from Outlook" + (clean(filedBy) ? " by " + clean(filedBy) : "") + ".",
  ].filter(Boolean);
  return parts.join(" ").slice(0, 400);
}
// Writes that description on files the pane has just uploaded. It never fails
// a save: the file is already in SharePoint. Returns the names it could not
// stamp, each with the reason, so the caller can say so.
async function stampAttachmentDescriptions(driveId, token, folderPath, names, text) {
  const failed = [];
  for (const name of names || []) {
    try {
      const res = await fetchWithRetry("https://graph.microsoft.com/v1.0/drives/" + driveId + "/root:/" + encodeDrivePath(folderPath + "/" + name), {
        method: "PATCH",
        headers: { "Authorization": "Bearer " + token, "Content-Type": "application/json" },
        body: JSON.stringify({ description: text }),
      }, { label: "graph file description" });
      if (!res.ok) failed.push(name + " (" + (res.status === 403 ? "no permission to edit file details" : "HTTP " + res.status) + ")");
    } catch (e) { failed.push(name + " (" + ((e && e.message) || "network error") + ")"); }
  }
  if (failed.length) console.warn("[file description] not written:", failed.join("; "));
  return failed;
}
// After an email save on an awarded project: stamp the attachments it filed.
// Not awaited by the save (the card should not wait on it); the outcome goes
// to pms_addin_telemetry, where a refusal shows up for everyone at once.
async function stampSavedEmailAttachments(driveId, token, folderPath, names, text, projectId) {
  if (!names.length) return;
  const tel = telemetryBegin("attachment-descriptions", { project_id: projectId });
  const failed = await stampAttachmentDescriptions(driveId, token, folderPath, names, text);
  tel.detail.stamped = names.length - failed.length; tel.detail.failed = failed.length;
  telemetryEnd(tel, failed.length ? "partial" : "ok", failed.length ? new Error(failed.join("; ").slice(0, 300)) : undefined);
}
async function uploadToProposalFolder(folder, token, name, contentType, bytes) {
  const safe = spSafeFileName(name);
  if (bytes.length > SP_SIMPLE_UPLOAD_MAX) {
    // The upload session renames on a clash, so it cannot replace either.
    const ok = await uploadLargeAttachmentToSharePoint(folder.driveId, token, folder.path, safe, contentType, bytes);
    return ok ? "" : "the upload did not complete";
  }
  const res = await fetchWithRetry("https://graph.microsoft.com/v1.0/drives/" + folder.driveId + "/root:/" +
    encodeDrivePath(folder.path + "/" + safe) + ":/content?@microsoft.graph.conflictBehavior=fail", {
    method: "PUT",
    headers: { "Authorization": "Bearer " + token, "Content-Type": contentType || "application/octet-stream" },
    body: bytes,
  }, { label: "graph proposal upload" });
  if (res.ok) return "";
  if (res.status === 409) return "already";
  if (res.status === 403) return "you do not have permission to add files to the Proposals library";
  return "SharePoint answered HTTP " + res.status;
}
// Second way to get an open email's attachment files: straight from the
// mailbox (Graph), for the ones Outlook itself did not hand over. Outlook's
// own call fails on some files (large ones, and some desktop builds) without
// saying why. want: Set of spSafeFileName(name).toLowerCase(). Returns the same
// shape as getOfficeFileAttachments; [] when the mailbox cannot be read.
async function mailboxFileAttachments(item, token, want) {
  try {
    const restId = Office.context.mailbox.convertToRestId(item.itemId, Office.MailboxEnums.RestVersion.v2_0);
    const base = "/me/messages/" + restId + "/attachments";
    const list = await graphFetch("GET", base + "?$select=name,id,contentType,size,isInline&$top=100", null, token, { timeoutMs: 30000 });
    const out = [], seen = new Set();
    for (const a of (list && list.value) || []) {
      const k = spSafeFileName(a.name || "").toLowerCase();
      if (!a.id || a.isInline || !want.has(k) || seen.has(k)) continue;
      if (a["@odata.type"] && a["@odata.type"] !== "#microsoft.graph.fileAttachment") continue;
      seen.add(k);
      try {
        const res = await fetchWithRetry("https://graph.microsoft.com/v1.0" + base + "/" + a.id + "/$value",
          { headers: { "Authorization": "Bearer " + token } }, { label: "proposal attachment $value" });
        if (!res.ok) { console.warn("[proposal-attachments] mailbox download", a.name, res.status); continue; }
        out.push({ name: a.name, contentType: a.contentType || "application/octet-stream", bytes: new Uint8Array(await res.arrayBuffer()) });
      } catch (e) { console.warn("[proposal-attachments] mailbox download failed:", a.name, e && e.message); }
    }
    return out;
  } catch (e) {
    console.warn("[proposal-attachments] mailbox fallback failed:", e && e.message);
    return [];
  }
}
let _proposalFiling = false, _proposalFileMsg = null; // { key, kind, text } shown in the row
// Files the open email's attachments into the proposal folder. item and project
// are captured by the caller, so switching emails mid-upload cannot misfile.
async function fileRequestAttachments(project, item) {
  if (_proposalFiling || !project || !item) return;
  _proposalFiling = true;
  const key = project.id + "|" + item.itemId;
  const say = (kind, text) => { _proposalFileMsg = { key, kind, text }; refreshProposalIntakeRow(); };
  const tel = telemetryBegin("proposal-attachments", { project_id: project.id });
  try {
    if (!project.proposalFolderUrl) throw new Error("This project has no proposal folder yet. Create it in the PMS (Overview tab, Proposal Folder) first.");
    say("info", "⏳ Filing the attachments to the Proposals folder…");
    const token = await getToken();
    const folder = await loadProposalFolder(project, token, true);
    const plan = proposalAttachmentPlan(openEmailAttachmentNames(item), folder.names, SIGNATURE_IMAGE_NAME_RE);
    if (!plan.toUpload.length) { say("ok", "✓ The attachments are already in the Proposals folder."); telemetryEnd(tel, "ok"); return; }
    const want = new Set(plan.toUpload.map(n => spSafeFileName(n).toLowerCase()));
    let files = [];
    try { files = (await getOfficeFileAttachments(item)).filter(f => want.has(spSafeFileName(f.name).toLowerCase())); }
    catch (e) { console.warn("[proposal-attachments] Outlook attachment read failed:", e && e.message); }
    // Anything Outlook did not hand over is fetched from the mailbox instead.
    const have = new Set(files.map(f => spSafeFileName(f.name).toLowerCase()));
    const missing = new Set([...want].filter(k => !have.has(k)));
    if (missing.size) {
      const more = await mailboxFileAttachments(item, token, missing);
      tel.detail.fromMailbox = more.length;
      files = files.concat(more);
    }
    const done = [], failed = [], uploaded = [];
    const got = new Set();
    for (const f of files) {
      const k = spSafeFileName(f.name).toLowerCase();
      if (got.has(k)) continue;
      got.add(k);
      let why;
      try { why = await uploadToProposalFolder(folder, token, f.name, f.contentType, f.bytes); }
      catch (e) { why = (e && e.message) || "the upload failed"; }
      if (why === "" || why === "already") { done.push(f.name); folder.names.push(spSafeFileName(f.name)); }
      else failed.push(f.name + " (" + why + ")");
      if (why === "") uploaded.push(spSafeFileName(f.name));
    }
    // Say on each new file which email it came with. A file that was already
    // in the folder is left as it is.
    const unstamped = await stampAttachmentDescriptions(folder.driveId, token, folder.path, uploaded, attachmentDescription(project, {
      subject: typeof item.subject === "string" ? item.subject : "",
      fromName: item.from && item.from.displayName, fromAddr: item.from && item.from.emailAddress,
      date: item.dateTimeCreated,
    }, msalAccount && (msalAccount.name || msalAccount.username)));
    const stampNote = unstamped.length ? " The file description could not be added to " + unstamped.join("; ") + "." : "";
    plan.toUpload.forEach(n => { if (!got.has(spSafeFileName(n).toLowerCase())) failed.push(n + " (could not get the file from Outlook or the mailbox)"); });
    tel.detail.filed = done.length; tel.detail.failed = failed.length;
    if (failed.length) {
      say("warn", "⚠ " + (done.length ? done.length + " filed. " : "") + "Not filed: " + failed.join("; ") + ". Save " + (failed.length > 1 ? "them" : "it") + " into the Proposals folder by hand." + stampNote);
      telemetryEnd(tel, "partial", new Error(failed.join("; ")));
    } else {
      say("ok", "✓ " + done.length + " attachment" + (done.length > 1 ? "s" : "") + " filed to the Proposals folder. Claude can read " + (done.length > 1 ? "them" : "it") + " now." + stampNote);
      telemetryEnd(tel, "ok");
    }
  } catch (e) {
    say("warn", "⚠ The attachments were not filed: " + humanizeError(e));
    telemetryEnd(tel, "error", e);
  } finally {
    _proposalFiling = false;
    refreshProposalIntakeRow();
  }
}
// ── New opportunity from this email (More actions) ─────────────────────────
// One flow for a request that is not in the PMS yet, assuming it came in one
// email: (1) create the pipeline record, (2) create its Proposals folder,
// (3) save the email and file its attachments there, (4) hand it to Claude to
// read and stage the facts. Steps 1 to 3 run from one button; step 4 is a
// button of its own because a browser only opens Claude on a click.
// "RE: [EXTERNAL] FW: RFQ - Res Hall Master Plan" -> "RFQ - Res Hall Master Plan"
function cleanOpportunityName(subject) {
  let t = String(subject || "").replace(/[\u0000-\u001f\u007f]+/g, " ").trim();
  for (let i = 0; i < 8; i++) {
    const next = t.replace(/^(?:(?:re|fw|fwd)\s*:\s*|\[\s*(?:external|ext)\s*\]\s*:?\s*|external\s*:\s*)/i, "").trim();
    if (next === t) break;
    t = next;
  }
  return t.replace(/\s+/g, " ").slice(0, 140).trim();
}
// "2026 — Res Hall Master Plan": the name the PMS gives a proposal folder
// (createProposalFolder in SettyPMS.html).
function proposalFolderNameFor(name, year) {
  return year + " \u2014 " + (String(name || "Unnamed").replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-").trim().replace(/[. ]+$/, "") || "Unnamed");
}
// A project already in the PMS with this name (spelling aside), or null.
function findOpportunityDuplicate(projects, name) {
  const k = companySquashName(name);
  if (!k) return null;
  return (projects || []).find(p => p && companySquashName(p.name) === k) || null;
}
// The pipeline record. The simple fields mirror newProject() in SettyPMS.html;
// phases stays empty and createdVia marks it, so the PMS fills the default
// schedule on load (withOutlookPursuitDefaults there). Pure: f carries
// { id, name, prime, dueDate, today, by, mkId }.
function newOpportunityRecord(f) {
  const mk = f.mkId;
  return {
    id: f.id, name: f.name, projectNumber: "", projectManager: "", deputyProjectManager: "",
    prime: f.prime || "", projectAddress: "", projectCity: "", projectState: "",
    status: "Proposal Due", proposalDueDate: f.dueDate || "", probability: 50,
    clientName: "", clientContact: "",
    projectContacts: { proposal: [], pm: [], contract: [], accounting: [] },
    contractStatus: "Waiting for NTP/Contract", contractNotes: "", feeType: "Lump Sum",
    primeProjectNumber: "", contractNumber: "", contractDate: "",
    contractFolderUrl: "", projectFolderUrl: "", proposalFolderUrl: "",
    feeCalculatorSubs: [], rfis: [], submittals: [], submittalRegister: [],
    rfiDueDays: 5, submittalDueDays: 10, phaseSubFees: {}, contractExpirationDate: "",
    archived: false, checklists: [], buildingCategory: "Office", squareFootage: 0,
    manualConstructionCost: 0, projectType: "Type II New Construction",
    disciplinePercentOverrides: {}, phases: [], feeScheduleFinalized: false,
    teamMembers: [
      { id: mk(), name: "", role: "Project Manager", rate: 0 },
      { id: mk(), name: "", role: "Deputy Project Manager", rate: 0 },
    ],
    milestones: [], changeOrders: [], invoices: [], startDate: f.today,
    isTaskOrder: false, taskOrderTermContractId: "", taskOrderNumber: "",
    relatedGroup: "", relatedRole: "", scopeContent: "", scopeLocked: false, scopeAuditLog: [],
    proposalFinalized: null, notes: [], oneNoteUrl: "", oneNoteNotebookUrl: "",
    oneNoteNotebookId: "", teamsOneNoteNotebookId: "", teamsOneNoteUrl: "",
    teamsChannelFolderUrl: "", externalLinks: [], clientUploadsFolderUrl: "",
    settyDeliverablesFolderUrl: "", reimbursableBudget: 0, reimbursables: [],
    createdVia: "outlook", createdAt: f.today, createdBy: f.by || "",
  };
}
// The checklist under the button. steps: [{ label, state, note }], state one of
// "todo" | "run" | "ok" | "warn" | "skip". Pure.
function newOppStepsHtml(steps) {
  const icon = { todo: "○", run: "⏳", ok: "✓", warn: "⚠", skip: "–" };
  const color = { todo: "#888", run: "#444", ok: "#1a7f37", warn: "#9a6700", skip: "#888" };
  return steps.map((st, i) =>
    '<div style="display:flex;gap:6px;margin:3px 0;color:' + color[st.state] + ';"><span style="width:16px;flex:none;">' + icon[st.state] + '</span>' +
    '<span><b>' + (i + 1) + '. ' + escHtml(st.label) + '</b>' + (st.note ? '<br/><span style="font-size:12px;">' + escHtml(st.note) + '</span>' : '') + '</span></div>').join("");
}
let _newOppRunning = false;
function refreshNewOppDuplicate() {
  const box = document.getElementById("newOppDup");
  const name = (document.getElementById("newOppName") || {}).value || "";
  if (!box) return;
  const dup = findOpportunityDuplicate(allProjects, name);
  if (!dup) { box.style.display = "none"; box.innerHTML = ""; return; }
  box.innerHTML = "⚠ The PMS already has <b>" + escHtml(dup.name || "") + "</b>" + (dup.projectNumber ? " (" + escHtml(dup.projectNumber) + ")" : "") +
    '. If this email is for that job, <a href="#" id="newOppUseExisting">file it there instead</a>. Pressing the button below creates a second record.';
  box.style.display = "block";
  const a = document.getElementById("newOppUseExisting");
  if (a) a.onclick = e => { e.preventDefault(); setSelectedProject(dup, true); showView("mainView"); };
}
function openNewOpportunity() {
  const g = id => document.getElementById(id);
  const item = emailItem;
  if (!item || isComposeMode() || typeof item.subject !== "string") {
    setStatus("actionStatus", "error", "Open the email the request came in on, then choose New opportunity.");
    return;
  }
  if (_newOppRunning) { showView("newOppView"); return; }
  g("newOppName").value = cleanOpportunityName(item.subject);
  const sender = (item.from && item.from.emailAddress) || "";
  const firm = getClientByEmail(sender);
  g("newOppPrime").value = (firm && firm.name) || "";
  g("newOppDue").value = "";
  setStatus("newOppStatus", "", "");
  g("newOppSteps").style.display = "none"; g("newOppSteps").innerHTML = "";
  ["newOppClaudeBtn", "newOppOpenPmsBtn", "newOppDoneBtn"].forEach(id => { g(id).style.display = "none"; });
  g("newOppGoBtn").style.display = ""; g("newOppGoBtn").disabled = false;
  ["newOppName", "newOppPrime", "newOppDue"].forEach(id => { g(id).disabled = false; });
  refreshNewOppDuplicate();
  showView("newOppView");
}
async function runNewOpportunity() {
  if (_newOppRunning) return;
  const g = id => document.getElementById(id);
  const name = g("newOppName").value.replace(/\s+/g, " ").trim();
  if (!name) { setStatus("newOppStatus", "error", "Give the opportunity a name first."); return; }
  const item = emailItem;
  const genAtStart = itemContextGeneration;
  if (!item || typeof item.subject !== "string") { setStatus("newOppStatus", "error", "Open the request email first."); return; }
  _newOppRunning = true;
  setStatus("newOppStatus", "", "");
  g("newOppGoBtn").disabled = true;
  ["newOppName", "newOppPrime", "newOppDue"].forEach(id => { g(id).disabled = true; });
  const names = openEmailAttachmentNames(item).filter(n => !SIGNATURE_IMAGE_NAME_RE.test(n));
  const steps = [
    { label: "Create the PMS record", state: "todo", note: "" },
    { label: "Create the Proposals folder", state: "todo", note: "" },
    { label: "Save this email", state: "todo", note: "" },
    { label: names.length ? "File " + names.length + " attachment" + (names.length > 1 ? "s" : "") + " for Claude" : "File the attachments", state: "todo", note: "" },
  ];
  const paint = () => { const el = g("newOppSteps"); el.style.display = "block"; el.innerHTML = newOppStepsHtml(steps); };
  const set = (i, state, note) => { steps[i].state = state; steps[i].note = note || ""; paint(); };
  const tel = telemetryBegin("new-opportunity", {});
  let project = null, failed = null;
  try {
    // 1. The record.
    set(0, "run");
    await settyAuthReady;
    if (_signedOutForSaves()) throw new Error(SIGNED_OUT_SAVE_MSG);
    const today = new Date().toISOString().slice(0, 10);
    project = newOpportunityRecord({ id: uid(), name, prime: g("newOppPrime").value.trim(), dueDate: g("newOppDue").value || "", today, by: _getCurrentUserEmail() || "", mkId: uid });
    const res = await fetchWithRetry(SUPABASE_URL + "/rest/v1/pms_projects", {
      method: "POST",
      headers: { ...SB_HEADERS, "Prefer": "return=representation" },
      body: JSON.stringify({ id: project.id, project: _projectMinusEmails(project), version: 1, updated_at: new Date().toISOString(), updated_by: _getCurrentUserEmail() || null }),
    }, { label: "sb new opportunity", timeoutMs: 60000, maxAttempts: 1 });
    if (res.status === 401 || res.status === 403) throw new Error("Your PMS role cannot create projects. Ask an admin for project edit access, or have someone create it in the PMS.");
    if (!res.ok) throw new Error("The PMS did not accept the new record (HTTP " + res.status + ").");
    const rows = await res.json().catch(() => []);
    if (!rows || !rows.length) throw new Error("Your PMS role cannot create projects. Ask an admin for project edit access, or have someone create it in the PMS.");
    tel.project_id = project.id;
    _projectVersionCache.set(project.id, rows[0].version || 1);
    allProjects = [project].concat(allProjects.filter(p => p.id !== project.id));
    set(0, "ok", name);

    // 2. The folder. A failure here does not stop the email from being saved.
    set(1, "run");
    try {
      const token = await getToken();
      const made = await graphFetch("POST", "/drives/" + SP_PROPOSALS_DRIVE_ID + "/root/children",
        { name: proposalFolderNameFor(name, new Date().getFullYear()), folder: {}, "@microsoft.graph.conflictBehavior": "rename" }, token);
      if (!made || !made.webUrl) throw new Error("SharePoint did not return the new folder.");
      project = await applyLocalChangeAndSave(project.id, p => ({ ...p, proposalFolderUrl: made.webUrl }));
      set(1, "ok", made.name || "");
    } catch (e) {
      console.warn("[new-opportunity] folder:", e && e.message);
      set(1, "warn", "Not created: " + humanizeError(e) + " Create it in the PMS (Overview tab, Proposal Folder), then use the File button on this email.");
    }

    // 3. The email. The user may have clicked another email meanwhile: then
    // the record and folder stand, and nothing is filed under the wrong email.
    if (itemContextGeneration !== genAtStart || emailItem !== item) {
      set(2, "warn", "You moved to another email, so this one was not saved. Open the request again, pick " + name + " and press Save to Project.");
      set(3, "skip");
    } else {
      set(2, "run");
      project = allProjects.find(p => p.id === project.id) || project;
      setSelectedProject(project, true);
      await _doSaveToProjectRecordOnly(true);
      await ensureProjectEmailMeta(project.id, { force: true });
      const saved = !!findSavedEmailRecord(project, getCurrentMessageRecordId());
      if (!saved) {
        set(2, "warn", "The email was not saved. Go back and press Save to Project.");
        set(3, "skip");
      } else {
        set(2, "ok", "Saved to the record.");
        // 4. The attachments.
        if (!names.length) set(3, "skip", "This email has no attachments. If the request is a link, save the file into the Proposals folder by hand.");
        else if (!project.proposalFolderUrl) set(3, "warn", "No folder to file into yet (step 2).");
        else {
          set(3, "run");
          await fileRequestAttachments(project, item);
          const m = _proposalFileMsg;
          if (m && m.kind === "ok") set(3, "ok", m.text.replace(/^✓\s*/, ""));
          else set(3, "warn", m ? m.text.replace(/^⚠\s*/, "") : "The attachments were not filed.");
        }
      }
    }
  } catch (e) {
    failed = e;
    const i = steps.findIndex(st => st.state === "run");
    if (i >= 0) set(i, "warn", humanizeError(e));
    setStatus("newOppStatus", "error", "✗ " + humanizeError(e));
  } finally {
    _newOppRunning = false;
    telemetryEnd(tel, failed ? "failed" : steps.some(st => st.state === "warn") ? "partial" : "success", failed);
    if (project && steps[0].state === "ok") {
      g("newOppGoBtn").style.display = "none";
      const emailSaved = steps[2].state === "ok";
      g("newOppClaudeBtn").style.display = emailSaved ? "" : "none";
      g("newOppOpenPmsBtn").style.display = "";
      g("newOppDoneBtn").style.display = "";
      if (emailSaved) setStatus("newOppStatus", "success", "Last step: press the button below. Claude reads the request and stages the client, dates, contacts and scope for you to tick in the PMS.");
      try { refreshProposalIntakeRow(); } catch {}
    } else {
      g("newOppGoBtn").disabled = false;
      ["newOppName", "newOppPrime", "newOppDue"].forEach(id => { g(id).disabled = false; });
    }
  }
}
// email: { subject, from, date } of the open message; any may be "".
function buildProposalIntakeUrl(project, email) {
  const num = project && project.projectNumber ? String(project.projectNumber).trim() : "";
  const name = (project && project.name ? String(project.name).trim() : "") || "this project";
  const label = (num ? num + " " : "") + name;
  const ref = num || name;
  const e = email || {};
  const subj = String(e.subject || "").trim().slice(0, 200);
  const which = subj
    ? "the email \"" + subj + "\"" + (e.from ? " from " + e.from : "") + (e.date ? ", dated " + e.date : "")
    : "the request email";
  return "https://claude.ai/new?q=" + encodeURIComponent([
    "Set up the proposal record for " + label + " in the Setty PMS from the request we received. I just saved " + which + " to the project. Read it and fill in the record so I do not have to type it.",
    "",
    "Use the Setty PMS connector:",
    "1. search_emails for this project (\"" + ref + "\") and read that email and every message in its thread with read_email. Then look in the project's Proposals folder (list_project_documents with library \"Proposals\" and folderMatch set to a distinctive word from the project name) and read any RFP, RFQ, scope of work or addendum there with read_document, end to end. If read_email says an attachment was not filed and it is not in the Proposals folder either, tell me which file to save there and stop.",
    "2. Save what those documents state with save_proposal_intake (projectNumber: \"" + ref + "\"), following that tool's field rules. Never estimate: leave blank what is not stated. It stages the facts for me to tick; it does not change the record. If that tool is not available, say so and I will use the prompt in the PMS instead.",
    "3. Then tell me in a few lines: what the job is, whether a fee is asked for now or only qualifications, what is due and when, and what the documents do not say. Remind me to open the project in the PMS (Proposal section, \"Set up from the request\"), refresh the tab, tick the facts and press Apply.",
  ].join("\n"));
}
// ── Flag a possible add service from the open email ────────────────────────
// Awarded projects only (a pursuit has no contract to add to). Writes ONE line
// to project.addServiceLeads, the list the PMS Add Services page reads
// (addServices.js in setty-pms: same fields as its addLead, source "email").
// A lead is for a person to decide on; it never becomes an add service here.
// Add services are a DESIGN matter: do not offer this from an RFI or
// submittal chip.
const ADD_SERVICE_TITLE_MAX = 160, ADD_SERVICE_NOTE_MAX = 2000;
let _addServiceFlagOpen = false, _addServiceFlagBusy = false, _addServiceFlagMsg = null; // { key, kind, text }

// "RE: FW: Generator" -> "Generator".
function addServiceSubject(subject) {
  let s = String(subject || "").trim();
  for (let i = 0; i < 6; i++) {
    const next = s.replace(/^(re|fw|fwd)\s*:\s*/i, "");
    if (next === s) break;
    s = next;
  }
  return s.slice(0, ADD_SERVICE_TITLE_MAX);
}
// The open lead this email already raised on the project, or null.
function addServiceLeadForEmail(project, messageIds) {
  const ids = (messageIds || []).filter(Boolean);
  if (!project || !ids.length) return null;
  return (Array.isArray(project.addServiceLeads) ? project.addServiceLeads : [])
    .find(l => l && l.emailId && ids.includes(l.emailId) && (l.status || "open") === "open") || null;
}
// What the row shows. awarded = isProjectAwarded(project).
function addServiceFlagState(project, awarded, hasEmail, messageIds) {
  if (!project || !awarded || !hasEmail) return { show: false, flagged: null };
  return { show: true, flagged: addServiceLeadForEmail(project, messageIds) };
}
// The lead to store. email: { subject, from, date: "YYYY-MM-DD", id }.
// ctx: { id, at, by }. Returns { lead } or { error }.
function addServiceLeadFromEmail(input, email, ctx) {
  const title = String((input && input.title) || "").trim().slice(0, ADD_SERVICE_TITLE_MAX);
  if (!title) return { error: "Say in a few words what is being asked for." };
  const fee = +((input && input.estFee) || 0);
  const d = String((email && email.date) || "").split("-");
  const when = d.length === 3 ? d[1] + "/" + d[2] + "/" + d[0] : "";
  const from = String((email && email.from) || "").trim();
  return {
    lead: {
      id: ctx.id,
      title,
      note: String((input && input.note) || "").trim().slice(0, ADD_SERVICE_NOTE_MAX),
      source: "email",
      ref: [from, when].filter(Boolean).join(", ").slice(0, 200),
      estFee: Number.isFinite(fee) && fee > 0 ? fee : 0,
      status: "open",
      at: ctx.at,
      by: ctx.by || "",
      emailId: String((email && email.id) || ""),
    },
  };
}
function _addServiceOpenEmail() {
  const item = (typeof Office !== "undefined" && Office.context && Office.context.mailbox) ? Office.context.mailbox.item : null;
  // Read mode only: a compose item's subject is an async object, not a string.
  if (!item || typeof item.subject !== "string") return null;
  return {
    subject: item.subject,
    from: (item.from && (item.from.displayName || item.from.emailAddress)) || "",
    date: item.dateTimeCreated ? new Date(item.dateTimeCreated).toISOString().slice(0, 10) : "",
    id: getCurrentMessageRecordId(),
  };
}
// "New opportunity from this email" is for a request that is not in the PMS
// yet, so it is offered only while the open email is not saved to the
// selected project. The pane knows an email's saved state per project (the
// project it picked or the person picked); with no project it shows.
function newOpportunityOffered(project, savedRecord) {
  return !(project && savedRecord);
}
function refreshNewOpportunityBtn() {
  const btn = document.getElementById("newOpportunityBtn");
  if (!btn) return;
  let show = true;
  try { show = newOpportunityOffered(selectedProject, selectedProject ? findSavedEmailRecord(selectedProject, getCurrentMessageRecordId()) : null); }
  catch (e) { console.warn("[new-opportunity] button not refreshed:", e && e.message); }
  btn.style.display = show ? "" : "none";
  const hr = btn.nextElementSibling;
  if (hr && hr.tagName === "HR") hr.style.display = show ? "" : "none";
}
function refreshAddServiceFlagRow() {
  const row = document.getElementById("addServiceFlagRow");
  if (!row) return;
  let st = { show: false, flagged: null }, key = "";
  try {
    const email = _addServiceOpenEmail();
    st = addServiceFlagState(selectedProject, !!selectedProject && isProjectAwarded(selectedProject), !!email, getCurrentMessageIdCandidates());
    key = selectedProject && email ? selectedProject.id + "|" + email.id : "";
  } catch (e) { console.warn("[add-service-flag] row not refreshed:", e && e.message); }
  row.style.display = st.show ? "block" : "none";
  if (!st.show) return;
  const btn = document.getElementById("addServiceFlagBtn");
  const form = document.getElementById("addServiceFlagForm");
  const msgEl = document.getElementById("addServiceFlagMsg");
  const link = document.getElementById("addServiceFlagOpenPms");
  const msg = _addServiceFlagMsg && _addServiceFlagMsg.key === key ? _addServiceFlagMsg : null;
  const open = _addServiceFlagOpen && !st.flagged;
  btn.style.display = open || st.flagged ? "none" : "block";
  form.style.display = open ? "block" : "none";
  document.getElementById("addServiceFlagSave").disabled = _addServiceFlagBusy;
  const text = st.flagged
    ? "🚩 Flagged as a possible add service: \"" + st.flagged.title + "\". It is on the project's Add Services list for the project manager to decide."
    : (msg ? msg.text : "");
  msgEl.textContent = text;
  msgEl.style.display = text ? "block" : "none";
  msgEl.style.color = st.flagged ? "#1f6b33" : (msg && msg.kind === "warn" ? "var(--warn)" : "inherit");
  link.style.display = st.flagged ? "inline-block" : "none";
}
function openAddServiceFlagForm() {
  const email = _addServiceOpenEmail();
  if (!selectedProject || !email) return;
  _addServiceFlagOpen = true;
  _addServiceFlagMsg = null;
  document.getElementById("addServiceFlagTitle").value = addServiceSubject(email.subject);
  document.getElementById("addServiceFlagNote").value = "";
  document.getElementById("addServiceFlagFee").value = "";
  refreshAddServiceFlagRow();
  try { document.getElementById("addServiceFlagTitle").focus(); } catch {}
}
async function saveAddServiceFlag() {
  const email = _addServiceOpenEmail();
  if (!selectedProject || !email || _addServiceFlagBusy) return;
  const projectId = selectedProject.id, key = projectId + "|" + email.id;
  const made = addServiceLeadFromEmail({
    title: document.getElementById("addServiceFlagTitle").value,
    note: document.getElementById("addServiceFlagNote").value,
    estFee: document.getElementById("addServiceFlagFee").value,
  }, email, { id: uid(), at: new Date().toISOString(), by: (msalAccount && msalAccount.username) || "" });
  if (made.error) { _addServiceFlagMsg = { key, kind: "warn", text: made.error }; refreshAddServiceFlagRow(); return; }
  _addServiceFlagBusy = true;
  refreshAddServiceFlagRow();
  try {
    const ids = getCurrentMessageIdCandidates();
    await applyLocalChangeAndSave(projectId, (p) => {
      // Someone else flagged this email in the meantime: keep theirs.
      if (addServiceLeadForEmail(p, ids)) return p;
      return { ...p, addServiceLeads: [...(Array.isArray(p.addServiceLeads) ? p.addServiceLeads : []), made.lead] };
    });
    _addServiceFlagOpen = false;
    _addServiceFlagMsg = null;
  } catch (e) {
    // Not saved: say so and keep the form, so the words are not lost.
    _addServiceFlagMsg = { key, kind: "warn", text: "Not saved: " + (e && e.message ? e.message : e) };
  }
  _addServiceFlagBusy = false;
  refreshAddServiceFlagRow();
}

function refreshProposalIntakeRow() {
  // Drawn at the same moments (project picked, email changed, a save landed).
  try { refreshAddServiceFlagRow(); } catch (e) { console.warn("[add-service-flag]", e && e.message); }
  try { refreshNewOpportunityBtn(); } catch (e) { console.warn("[new-opportunity]", e && e.message); }
  const row = document.getElementById("proposalIntakeRow");
  if (!row) return;
  let st = { show: false }, key = "";
  try {
    const project = selectedProject;
    const pipeline = !!project && !isProjectAwarded(project);
    const saved = (pipeline && emailItem && emailItem.itemId) ? findSavedEmailRecord(project, getCurrentMessageRecordId()) : null;
    let att = { status: "none", missing: 0 };
    if (saved) {
      key = project.id + "|" + emailItem.itemId;
      const names = openEmailAttachmentNames(emailItem);
      const hit = _proposalFolders.get(project.id);
      const fresh = hit && hit.url === project.proposalFolderUrl && Date.now() - hit.at < PROPOSAL_FOLDER_MS;
      att = proposalAttachmentStatus(project, saved, names, fresh ? (hit.names || hit) : null, SIGNATURE_IMAGE_NAME_RE);
      if (att.status === "checking") {
        // Read the folder once, then draw again. A failure is kept (as an
        // error entry) so this does not loop; the File button retries.
        getToken().then(t => loadProposalFolder(project, t, true))
          .catch(e => { console.warn("[proposal-intake] folder not read:", e && e.message); _proposalFolders.set(project.id, { at: Date.now(), url: project.proposalFolderUrl, error: String(e && e.message || e) }); })
          .then(() => refreshProposalIntakeRow());
      }
    }
    st = proposalIntakeState(project, pipeline, saved, att);
  } catch (e) { console.warn("[proposal-intake] row not refreshed:", e && e.message); }
  row.style.display = st.show ? "block" : "none";
  if (!st.show) return;
  const btn = document.getElementById("proposalIntakeBtn");
  const fileBtn = document.getElementById("proposalFileBtn");
  const note = document.getElementById("proposalIntakeNote");
  document.getElementById("proposalIntakeText").textContent = st.text;
  if (btn) { btn.textContent = st.label; btn.disabled = !st.canRun; }
  // What the last filing said wins over the computed note for the same email.
  const msg = _proposalFileMsg && _proposalFileMsg.key === key && (_proposalFiling || st.noteKind !== "ok" || _proposalFileMsg.kind === "ok") ? _proposalFileMsg : null;
  const text = msg ? msg.text : st.note, kind = msg ? msg.kind : st.noteKind;
  if (note) {
    note.textContent = text || "";
    note.style.display = text ? "block" : "none";
    note.style.color = kind === "warn" ? "var(--warn)" : kind === "ok" ? "#1f6b33" : "inherit";
  }
  if (fileBtn) {
    fileBtn.textContent = st.fileLabel || "";
    fileBtn.style.display = st.fileLabel && !_proposalFiling ? "block" : "none";
  }
}
function openProposalIntakeChat() {
  if (!selectedProject) return;
  let email = {};
  try {
    const item = Office.context.mailbox.item;
    // Read mode only: a compose item's subject is an async object, not a string.
    if (item && typeof item.subject === "string") {
      email = {
        subject: item.subject,
        from: (item.from && (item.from.displayName || item.from.emailAddress)) || "",
        date: item.dateTimeCreated ? new Date(item.dateTimeCreated).toISOString().slice(0, 10) : "",
      };
    }
  } catch (e) { /* the prompt falls back to "the request email" */ }
  openExternalUrl(buildProposalIntakeUrl(selectedProject, email));
}

function applyPipelineUiRules() {
  const isPipeline = !!selectedProject && !isProjectAwarded(selectedProject);
  const hint = document.getElementById("projectPipelineHint");
  if (hint) {
    if (isPipeline) {
      hint.textContent = "Pipeline project (not awarded yet): post-award actions are disabled.";
      hint.style.display = "block";
    } else {
      hint.textContent = "";
      hint.style.display = "none";
    }
  }
  const keepEnabled = new Set([
    "saveRecordBtn",
    "openDashboardBtn",
    "addParticipantBtn",
  ]);
  const actionButtons = [
    "saveSpBtn",
    "saveRecordBtn",
    "openSpFolderBtn",
    "openExplorerBtn",
    "askClaudeBtn",
    "openDashboardBtn",
    "logNoteBtn",
    "sendToTeamsBtn",
    "newActionItemBtn",
    "logRfiBtn",
    "logSubBtn",
    "manualMilestoneBtn",
    "addParticipantBtn",
  ];
  // Runs UNCONDITIONALLY (no early return on awarded projects): this function
  // is the only thing that re-enables these buttons after a pipeline project
  // disabled them. Previously, switching pipeline → awarded left "Log as
  // Note" and friends dead until the user left and re-opened the email.
  actionButtons.forEach(id => {
    const btn = document.getElementById(id);
    if (!btn) return;
    btn.disabled = isPipeline && !keepEnabled.has(id);
  });
  refreshProposalIntakeRow();
}

function refreshOneNoteLinkBanner() {
  const banner = document.getElementById("oneNoteLinkBanner");
  const anchor = document.getElementById("oneNoteLinkAnchor");
  if (!banner || !anchor) return;
  if (!selectedProject) { banner.style.display = "none"; return; }

  const itemId    = emailItem?.itemId || "";
  const icalUId   = currentItemICalUId || "";
  const notes     = selectedProject.notes || [];

  // Match on personal itemId first (instant), then fall back to iCalUId
  // which is shared across all attendees of the same meeting.
  const note = notes.find(n =>
    n.oneNoteUrl && (
      (itemId  && n.sourceItemId      === itemId)  ||
      (icalUId && n.sourceCalendarUId === icalUId)
    )
  ) || null;

  if (note?.oneNoteUrl) {
    anchor.href = note.oneNoteUrl;
    anchor.textContent = (note.category || "Client Meeting") + " notes — Open in OneNote";
    banner.style.display = "block";
  } else {
    banner.style.display = "none";
  }
}

function getProjectTeamMembers(project) {
  if (!project) return [];
  const rawLists = [
    project.projectTeam,
    project.teamMembers,
    project.team,
    project.internalTeam,
    project.staff,
    project.assignedTeam,
  ].filter(Array.isArray);

  const picked = rawLists.flat().map(member => {
    if (typeof member === "string") return member.trim();
    if (!member || typeof member !== "object") return "";
    return (member.name || member.displayName || member.fullName || member.userName || member.email || "").trim();
  }).filter(Boolean);

  return [...new Set(picked)].sort((a, b) => a.localeCompare(b));
}

function refreshActionItemOwnerOptions() {
  const ownerSelect = document.getElementById("actionItemOwner");
  if (!ownerSelect) return;
  const teamMembers = getProjectTeamMembers(selectedProject);
  const previous = ownerSelect.value || "";
  ownerSelect.innerHTML = '<option value="">— Select team member —</option>'
    + teamMembers.map(name => `<option value="${escHtml(name)}">${escHtml(name)}</option>`).join("");
  if (previous && teamMembers.includes(previous)) ownerSelect.value = previous;
}

// ─── JOIN PROJECT TEAM (self-add) ───────────────────────────────────────────
// Setty staff are normally added to a project's team roster from the Teams tab
// in PMS. When someone opens an email tagged to a project they're not on, the
// add-in offers a one-click "add me". Mirrors PMS's own self-join (My Projects
// → joinProject): the member record is built from the person's row in the
// Staff directory (pms_meta.app_meta.staff — name, default role, rate,
// disciplines), saved through the same fetch-mutate-save path every other
// project edit uses so a concurrent PMS edit can't be clobbered. Anyone signed
// in may self-add — by design.
const JOIN_TEAM_FALLBACK_ROLE = "Engineer";
const JOIN_TEAM_BTN_LABEL = "+ Add me to the team";
// PM / Deputy PM are positional slots on the PMS Team tab, so a self-join
// never claims them (same rule PMS applies); the picker offers Engineer and
// Director plus whatever the person's Staff directory role is.
const JOIN_TEAM_PROTECTED_ROLES = ["Project Manager", "Deputy Project Manager"];
const JOIN_TEAM_ROLE_OPTIONS = ["Engineer", "Director"];
// Same id scheme PMS uses for team members (SettyPMS.html uid()).
function pmsUid() { return Math.random().toString(36).slice(2, 10); }

function myStaffIdentity() {
  const email = (msalAccount?.username || "").trim();
  let name = "";
  try { name = (Office.context.mailbox.userProfile.displayName || "").trim(); } catch {}
  if (!name) name = (msalAccount?.name || "").trim();
  return { email, name };
}
// ── Staff directory + staff photos ──────────────────────────────────────────
// The whole PMS Staff directory (pms_meta.app_meta.staff), fetched once per
// sign-in and shared by the join-team lookup and the staff photos. Resolves to
// the array, or undefined on any failure (signed out, offline) so the next
// call retries.
let _staffDirPromise = null;
let _staffDirEmail = "";
function ensureStaffDirectory() {
  const emailNow = (myStaffIdentity().email || "").toLowerCase();
  if (_staffDirPromise && _staffDirEmail === emailNow) return _staffDirPromise;
  _staffDirEmail = emailNow;
  const p = (async () => {
    try {
      await settyAuthReady;
      if (!window.settyAuth || _signedOutForSaves() || !emailNow) return undefined;
      const res = await fetchWithRetry(SUPABASE_URL + "/rest/v1/pms_meta?id=eq.app_meta&select=data",
        { headers: SB_HEADERS }, { label: "sb staff directory", maxAttempts: 2 });
      if (!res.ok) return undefined;
      const rows = await res.json();
      const staff = rows?.[0]?.data?.staff;
      return Array.isArray(staff) ? staff : undefined;
    } catch { return undefined; }
  })();
  _staffDirPromise = p;
  p.then(list => {
    if (list === undefined) { if (_staffDirPromise === p) _staffDirPromise = null; return; }
    _staffPhotoIndex = buildStaffPhotoIndex(list);
    repaintStaffFaces();
  });
  return p;
}

// A person's photo lives in the public staff-photos bucket; the directory row
// carries its photoPath. Project team rows are copies without one, so they are
// matched back by email, then by name; a name match is refused when both sides
// have an email and they differ. Same rules as staffPhotoPathFor in
// SettyPMS.html (setty-pms repo, staffPhotos.test.mjs).
let _staffPhotoIndex = { byEmail: new Map(), byName: new Map() };
function buildStaffPhotoIndex(staff) {
  const byEmail = new Map(), byName = new Map();
  for (const s of staff || []) {
    if (!s || !s.photoPath) continue;
    const mail = String(s.email || "").trim().toLowerCase();
    const name = String(s.name || "").trim().toLowerCase();
    if (mail && !byEmail.has(mail)) byEmail.set(mail, s.photoPath);
    if (name && !byName.has(name)) byName.set(name, { path: s.photoPath, mail });
  }
  return { byEmail, byName };
}
function staffPhotoPathFor(person, index) {
  const ix = index || _staffPhotoIndex;
  if (!person) return "";
  if (person.photoPath) return person.photoPath;
  const mail = String(person.email || "").trim().toLowerCase();
  if (mail && ix.byEmail.has(mail)) return ix.byEmail.get(mail);
  const hit = ix.byName.get(String(person.name || "").trim().toLowerCase());
  if (!hit || (mail && hit.mail && hit.mail !== mail)) return "";
  return hit.path;
}
function staffInitials(name) {
  return String(name || "").trim().split(/\s+/).filter(Boolean).map(n => n[0]).slice(0, 2).join("").toUpperCase();
}
// HTML for one face: the photo, or initials. Decorative (aria-hidden): the
// name is always written next to it or in the surrounding label.
function staffFaceHtml(person, size) {
  const px = size || 20;
  const path = staffPhotoPathFor(person);
  const initials = escHtml(staffInitials(person && person.name));
  const style = `width:${px}px;height:${px}px;font-size:${Math.max(8, Math.round(px * 0.42))}px;`;
  if (path) {
    const url = SUPABASE_URL + "/storage/v1/object/public/staff-photos/" + String(path).split("/").map(encodeURIComponent).join("/");
    return `<img class="staff-face" src="${escHtml(url)}" alt="" aria-hidden="true" loading="lazy" data-initials="${initials}" style="${style}">`;
  }
  return `<span class="staff-face" aria-hidden="true" style="${style}">${initials}</span>`;
}
// A photo that fails to load turns into the initials circle. One listener for
// the whole pane (error events do not bubble, so it listens in the capture phase).
document.addEventListener("error", (ev) => {
  const img = ev.target;
  if (!img || img.tagName !== "IMG" || !img.classList.contains("staff-face")) return;
  const span = document.createElement("span");
  span.className = "staff-face";
  span.setAttribute("aria-hidden", "true");
  span.setAttribute("style", img.getAttribute("style") || "");
  span.textContent = img.dataset.initials || "";
  img.replaceWith(span);
}, true);

// The project's team as a row of faces under the project name.
function renderProjectTeamStrip() {
  const el = document.getElementById("projectTeamStrip");
  if (!el) return;
  const team = (selectedProject?.teamMembers || []).filter(m => m && String(m.name || "").trim());
  if (!team.length) { el.style.display = "none"; el.innerHTML = ""; return; }
  const MAX = 10;
  const shown = team.slice(0, MAX);
  const names = team.map(m => m.name.trim() + (m.role ? " (" + m.role + ")" : "")).join(", ");
  el.innerHTML =
    `<span style="font-size:11px;color:var(--text-soft);">Team</span>` +
    `<span class="staff-faces" role="img" aria-label="${escHtml("Project team: " + names)}" title="${escHtml(names)}">` +
      shown.map(m => staffFaceHtml(m, 24)).join("") +
    `</span>` +
    (team.length > MAX ? `<span style="font-size:11px;color:var(--text-soft);">+${team.length - MAX}</span>` : "");
  el.style.display = "flex";
}
// The sender's face when the email is from a colleague (@setty.com).
function renderSenderFace() {
  const el = document.getElementById("senderFace");
  if (!el) return;
  const mail = String(emailFromAddress || "").trim().toLowerCase();
  if (!/@setty\.com$/.test(mail)) { el.style.display = "none"; el.innerHTML = ""; return; }
  el.innerHTML = staffFaceHtml({ name: emailFrom || mail.split("@")[0].replace(/[._]+/g, " "), email: mail }, 22);
  el.style.display = "inline-flex";
}
// Repaint everything that shows faces, once the directory (and its photos) lands.
function repaintStaffFaces() {
  try { renderProjectTeamStrip(); } catch (e) { console.warn("[staff-photos] team strip:", e.message); }
  try { renderSenderFace(); } catch (e) { console.warn("[staff-photos] sender:", e.message); }
  try { refreshLoggedArtifactChips(); } catch (e) { console.warn("[staff-photos] chips:", e.message); }
}

// My row in the Staff directory, looked up once per session by sign-in email.
// pms_meta is readable by any authenticated user (pms_meta_select). Any failure
// (signed out, offline) resolves to undefined so the next refresh retries; "not
// in the directory" is a definite null and is cached for the session. Either
// way the join falls back to the Outlook profile name + the default role.
let _myStaffPromise = null;
let _myStaffPromiseEmail = ""; // sign-in email the cached lookup was made for
function ensureMyStaffRecord() {
  // Keyed by the signed-in email: signing out and back in as someone else
  // (without a pane reload) must not reuse the first person's record.
  const emailNow = (myStaffIdentity().email || "").toLowerCase();
  if (_myStaffPromise && _myStaffPromiseEmail === emailNow) return _myStaffPromise;
  _myStaffPromiseEmail = emailNow;
  _myStaffPromise = (async () => {
    try {
      const emailLc = emailNow;
      if (!emailLc) return undefined;
      const staff = await ensureStaffDirectory();
      if (!Array.isArray(staff)) return undefined;
      return staff.find(s => s && (s.email || "").trim().toLowerCase() === emailLc) || null;
    } catch { return undefined; }
  })();
  // Let a transient failure be retried on the next banner refresh.
  const mine = _myStaffPromise;
  mine.then(r => { if (r === undefined && _myStaffPromise === mine) _myStaffPromise = null; });
  return _myStaffPromise;
}
// Role to preselect: the Staff directory default unless it's a protected PM
// slot, else Engineer.
function joinTeamDefaultRole(staffRec) {
  const r = (staffRec?.role || "").trim();
  if (!r || JOIN_TEAM_PROTECTED_ROLES.includes(r)) return JOIN_TEAM_FALLBACK_ROLE;
  return r;
}
// Already on the roster? Email match first (authoritative); fall back to an
// exact name match for legacy member rows that were saved without an email,
// so we never offer to add a duplicate of someone PMS already lists.
function isMeOnProjectTeam(project, me) {
  const emailLc = (me?.email || "").toLowerCase();
  const nameLc = (me?.name || "").toLowerCase();
  return (project?.teamMembers || []).some(m => {
    if (!m || typeof m !== "object") return false;
    const mEmail = (m.email || "").trim().toLowerCase();
    if (emailLc && mEmail) return mEmail === emailLc;
    const mName = (m.name || "").trim().toLowerCase();
    return !!nameLc && mName === nameLc;
  });
}
// `touched` = the user changed the picker since the banner was (re)shown; a
// late staff-directory result then adds the directory role as an option but
// leaves their choice selected instead of resetting it to the default.
function renderJoinTeamRoleOptions(staffRec) {
  const sel = document.getElementById("joinTeamRole");
  const hint = document.getElementById("joinTeamHint");
  if (!sel) return;
  const def = joinTeamDefaultRole(staffRec);
  const touched = sel.dataset.touched === "1";
  const keep = touched ? sel.value : "";
  const options = [...new Set([def, ...JOIN_TEAM_ROLE_OPTIONS, ...(keep ? [keep] : [])])];
  sel.innerHTML = options.map(r => `<option value="${escHtml(r)}">${escHtml(r)}</option>`).join("");
  sel.value = keep || def;
  if (hint) {
    hint.textContent = staffRec
      ? "Joining as " + (staffRec.name || myStaffIdentity().name || "you") + " (Staff directory)."
      : "You're not in the PMS Staff directory yet — joining with your Outlook name.";
  }
}
function refreshJoinTeamBanner() {
  const banner = document.getElementById("joinTeamBanner");
  if (!banner) return;
  try { setStatus("joinTeamStatus", "", ""); } catch {}
  const me = myStaffIdentity();
  // Needs a tagged project, a read-mode item, a known identity, and a session
  // that can actually save. Non-Setty sign-ins never belong on the roster.
  const show = !!selectedProject && !isComposeMode() && !!me.email &&
    isSettyInternalEmail(me.email) && !_signedOutForSaves() &&
    !isMeOnProjectTeam(selectedProject, me);
  banner.style.display = show ? "block" : "none";
  const btn = document.getElementById("joinTeamBtn");
  if (btn) { btn.disabled = false; btn.textContent = JOIN_TEAM_BTN_LABEL; }
  if (!show) return;
  // Their own face in the open seat (photo once the Staff directory lands).
  const face = document.getElementById("joinTeamFace");
  if (face) face.innerHTML = staffFaceHtml(me, 36);
  const sel = document.getElementById("joinTeamRole");
  if (sel) { sel.dataset.touched = ""; sel.onchange = () => { sel.dataset.touched = "1"; }; }
  // Paint the fallback immediately, then the Staff directory default once the
  // (cached) lookup lands — guarded so a project switch mid-fetch can't repaint
  // a banner that's since been hidden.
  renderJoinTeamRoleOptions(null);
  const pid = selectedProject.id;
  void ensureMyStaffRecord().then(rec => {
    if (!rec || !selectedProject || selectedProject.id !== pid) return;
    if (banner.style.display === "none") return;
    renderJoinTeamRoleOptions(rec);
    if (face) face.innerHTML = staffFaceHtml({ ...me, ...rec }, 36);
  });
}
async function joinProjectTeam() {
  const project = selectedProject;
  const me = myStaffIdentity();
  if (!project || !me.email) return;
  const btn = document.getElementById("joinTeamBtn");
  if (btn) { btn.disabled = true; btn.textContent = "adding…"; }
  setStatus("joinTeamStatus", "info", "⏳ Adding you to " + (project.name || "the project") + "…");
  // Read the picker BEFORE awaiting: the banner's own lookup callback may
  // repaint the select while we wait, and the user's choice must win.
  const picked = (document.getElementById("joinTeamRole")?.value || "").trim();
  try {
    const staffRec = (await ensureMyStaffRecord()) || null;
    const role = picked && !JOIN_TEAM_PROTECTED_ROLES.includes(picked) ? picked : joinTeamDefaultRole(staffRec);
    // Same shape PMS's own self-join writes (My Projects → joinProject).
    const member = {
      id: pmsUid(),
      name: (staffRec?.name || "").trim() || me.name || me.email,
      role,
      rate: staffRec?.rate || 0,
      disciplines: Array.isArray(staffRec?.disciplines) ? staffRec.disciplines : [],
      email: (staffRec?.email || "").trim() || me.email,
    };
    let teamSizeBefore = 0, appended = false;
    await applyLocalChangeAndSave(project.id, fresh => {
      // Re-check against the FRESH row: a PM may have added us in PMS since
      // the pane loaded, in which case this is a no-op save.
      if (isMeOnProjectTeam(fresh, me)) return fresh;
      teamSizeBefore = (fresh.teamMembers || []).length;
      appended = true;
      return { ...fresh, teamMembers: [...(fresh.teamMembers || []), member] };
    });
    // applyLocalChangeAndSave swapped selectedProject for the saved copy, so
    // the owner/assignee dropdowns pick up the new member on re-populate.
    refreshActionItemOwnerOptions();
    refreshJoinTeamBanner();
    setStatus("joinTeamStatus", "success", "✓ You're on the " + (project.name || "project") + " team as " + role + ".");
    // Only when we actually wrote the row — a PM beating us to it is a quiet no-op.
    if (appended) celebrateTeamJoin({ project, role, teamSizeBefore, member });
  } catch (e) {
    if (btn) { btn.disabled = false; btn.textContent = JOIN_TEAM_BTN_LABEL; }
    setStatus("joinTeamStatus", "error", "✗ " + humanizeError(e));
  }
}
// ─── JOIN-TEAM EASTER EGGS ──────────────────────────────────────────────────
// A name badge drops in on a lanyard the moment someone adds themselves to a
// team (distinct from the confetti used for save milestones). Most joins
// get a random welcome line; a handful of conditions (first on the roster,
// lucky seventh, a Friday-afternoon join, the rare golden hard hat…) swap in
// a special one. Pure flavor: every branch is wrapped so nothing here can
// ever break the save that just succeeded. Per-device join counter lives in
// localStorage, same approach as the weekly save streak.
const TEAM_JOIN_COUNT_KEY = "setty_pms_team_joins_v1";
const JOIN_TEAM_WELCOME_QUIPS = [
  "🎉 Welcome aboard{name}! Hard hat optional, coffee mandatory.",
  "🏗️ You're on the team{name}. The project just got a little more buildable.",
  "📐 Roster updated. Somewhere, a Gantt chart sighed with relief.",
  "🤝 Welcome to the team{name} — RFIs will find you now.",
  "🧰 Badge printed, locker assigned (metaphorically). Welcome{name}!",
  "🚀 Onboarded in one click. The PM didn't even have to open PMS.",
  "📋 Name on the roster, name on the sign-in sheet. Welcome{name}!",
  "✨ Team +1. Scope creep trembles.",
  "🦺 Safety vest on. Welcome to the project{name}!",
  "🏁 You're in. Let the coordination begin.",
];
const JOIN_TEAM_ROLE_QUIPS = {
  "Director": [
    "🎬 The Director has entered the chat. Places, everyone.",
    "🎩 A Director joins the roster — the project just got executive sponsorship.",
    "🧭 Director on board{name}. Steer true.",
  ],
  "Engineer": [
    "⚙️ Engineer online{name}. Calculations may now commence.",
    "🔩 Another engineer on the job — the margin of safety just improved.",
    "📏 Engineer added. Measure twice, build once.",
  ],
};
function bumpTeamJoinCount() {
  try {
    const n = (parseInt(localStorage.getItem(TEAM_JOIN_COUNT_KEY) || "0", 10) || 0) + 1;
    localStorage.setItem(TEAM_JOIN_COUNT_KEY, String(n));
    return n;
  } catch { return 0; }
}
// Picks the celebration for a join. `now` and `rand` are injectable for tests.
// Returns { pool, gold? } — the pool goes through pickQuip for {name}; gold
// switches the badge to the golden hard hat styling.
function pickJoinTeamEgg(ctx, now = new Date(), rand = Math.random) {
  const role = ctx.role || "";
  const sizeAfter = (ctx.teamSizeBefore || 0) + 1;
  const num = String(ctx.project?.projectNumber || "");
  const joins = ctx.joinCount || 0;
  const hour = now.getHours(), dow = now.getDay();
  // Rare: ~1 in 40 joins gets the golden hard hat (gold confetti).
  if (rand() < 0.025) {
    return { pool: ["🪖 GOLDEN HARD HAT{name}! A 1-in-40 join. Wear it with pride."], gold: true };
  }
  if (ctx.teamSizeBefore === 0) return { pool: ["🚧 First on site{name} — you just founded this team.", "🏕️ Empty roster, no more. The team starts with you{name}."] };
  if (/007/.test(num)) return { pool: ["🕵️ Reporting for duty on project " + num + "{name}. This message will self-file."] };
  if (sizeAfter === 7) return { pool: ["🍀 Lucky number seven{name}. The roster is officially a full week."] };
  if (sizeAfter === 12) return { pool: ["🥚 A full dozen! Twelve on the roster — that's a team with a group chat."] };
  if (sizeAfter === 20) return { pool: ["🏟️ Twenty strong. This isn't a team anymore, it's a department."] };
  if (joins === 5) return { pool: ["🧳 Fifth team joined from this desk. Serial collaborator{name}."] };
  if (joins === 10) return { pool: ["🎪 Ten teams joined. You contain multitudes{name}."] };
  if (joins === 25) return { pool: ["🏅 Twenty-five teams. At this point you ARE the org chart."] };
  if (dow === 5 && hour >= 15) return { pool: ["🎉 Joining a team at " + (hour > 12 ? hour - 12 : hour) + "pm on a Friday. Bold. Respected."] };
  if (hour < 7) return { pool: ["🌅 Early bird{name} — on the roster before the coffee's even brewed."] };
  if (hour >= 19) return { pool: ["🌙 Night shift{name}. The project never sleeps, apparently neither do you."] };
  const rolePool = JOIN_TEAM_ROLE_QUIPS[role];
  if (rolePool && rand() < 0.5) return { pool: rolePool };
  return { pool: JOIN_TEAM_WELCOME_QUIPS };
}
// Initials for the badge avatar: first letter of the first two words of the
// name ("Sara Arias" → "SA"); falls back to the first letter of an email.
function badgeInitials(name) {
  const words = String(name || "").replace(/@.*$/, "").trim().split(/[\s._-]+/).filter(Boolean);
  return words.slice(0, 2).map(w => w[0].toUpperCase()).join("") || "?";
}
// Show the badge (name, role, project, quip). Re-showable: a second join
// mid-animation restarts the drop. Lifts away on its own after ~3.6s.
function showTeamBadge({ name, role, project, quip, gold }) {
  const el = document.getElementById("teamBadge");
  if (!el) return;
  const set = (id, txt) => { const n = document.getElementById(id); if (n) n.textContent = txt || ""; };
  set("teamBadgeInitials", badgeInitials(name));
  set("teamBadgeName", name);
  set("teamBadgeRole", role);
  set("teamBadgeProject", [project?.projectNumber, project?.name].filter(Boolean).join(" — "));
  set("teamBadgeQuip", quip);
  set("teamBadgeStrip", gold ? "🪖 Golden Hard Hat" : "Setty · Project Team");
  el.classList.toggle("gold", !!gold);
  // Force reflow so the drop animation restarts even if one is in flight.
  el.classList.remove("show", "hide");
  void el.offsetWidth;
  el.classList.add("show");
  clearTimeout(showTeamBadge._t);
  showTeamBadge._t = setTimeout(() => {
    el.classList.remove("show");
    el.classList.add("hide");
    showTeamBadge._t = setTimeout(() => el.classList.remove("hide"), 500);
  }, 3600);
}
function celebrateTeamJoin(ctx) {
  try {
    const joinCount = bumpTeamJoinCount();
    const egg = pickJoinTeamEgg({ ...ctx, joinCount });
    showTeamBadge({
      name: ctx.member?.name || myStaffIdentity().name || myStaffIdentity().email,
      role: ctx.role,
      project: ctx.project,
      quip: pickQuip(egg.pool),
      gold: !!egg.gold,
    });
  } catch (e) { console.warn("[join-team] celebration skipped:", e?.message); }
}
async function clearProjectTagForCurrentEmail() {
  // Snapshot BEFORE any await: the prompt/removal below must act on the email
  // and project the user was looking at when they clicked ✕, not whatever is
  // current after the shared-tag round-trip (same race family as the
  // itemContextGeneration guards).
  hideUntagPrompt();
  const prevProject = selectedProject;
  const recMsgId = getCurrentMessageRecordId();
  const msgId = getCurrentMessageRestId();
  if (msgId) {
    const map = getEmailProjectMap();
    if (map[msgId]) {
      delete map[msgId];
      saveEmailProjectMap(map);
    }
  }
  // Use shared key (handles both emails and appointments) so the cross-device
  // tag also gets cleared, not just the email-conversation one.
  const sharedKey = await getCurrentSharedKey();
  if (sharedKey) {
    const convoMap = getConversationProjectMap();
    if (convoMap[sharedKey]) {
      delete convoMap[sharedKey];
      saveConversationProjectMap(convoMap);
    }
    await clearSharedConversationProjectTag(sharedKey);
  }
  setSelectedProject(null, false);
  const filed = (recMsgId && prevProject && _autoFiledLog[recMsgId] &&
                 _autoFiledLog[recMsgId].projectId === prevProject.id) ? _autoFiledLog[recMsgId] : null;
  if (filed) {
    showUntagRemovePrompt(filed, recMsgId);
  } else {
    setStatus("actionStatus", "info", "Project tag cleared. Search and select the correct project.");
  }
}

// Un-tag follow-up: offer to also remove the record the tag auto-created.
// Inline buttons, NOT window.confirm — some Outlook webviews suppress native
// dialogs. Only offered for auto-files recorded this session (see _autoFiledLog).
function showUntagRemovePrompt(filed, recMsgId) {
  const area = document.getElementById("untagPromptArea");
  if (!area) { setStatus("actionStatus", "info", "Project tag cleared. Search and select the correct project."); return; }
  setStatus("actionStatus", "", "");
  area.innerHTML = "";
  const box = document.createElement("div");
  box.style.cssText = "margin:8px 0;padding:10px 12px;border:1px solid #edebe9;border-left:3px solid #0078d4;border-radius:4px;background:#faf9f8;font-size:12.5px;line-height:1.45;";
  const txt = document.createElement("div");
  txt.textContent = 'Also remove the email logged to "' + (filed.projectName || "this project") + '"? It was filed automatically when the tag was set.';
  const row = document.createElement("div");
  row.style.cssText = "display:flex;gap:8px;margin-top:8px;flex-wrap:wrap;";
  const yes = document.createElement("button");
  yes.className = "btn btn-secondary";
  yes.style.minHeight = "32px";
  yes.textContent = "🗑 Remove logged email";
  yes.onclick = async () => {
    hideUntagPrompt();
    setStatus("actionStatus", "info", "⏳ Removing logged email…");
    try {
      await removeAutoFiledEmail(filed.projectId, recMsgId);
      delete _autoFiledLog[recMsgId];
      setStatus("actionStatus", "success", "✓ Tag cleared and logged email removed. Search and select the correct project.");
    } catch (e) {
      setStatus("actionStatus", "error", "✗ Tag cleared, but the logged email could not be removed (" + humanizeError(e) + "). Delete it from that project's Emails tab in PMS.");
    }
  };
  const no = document.createElement("button");
  no.className = "btn btn-ghost";
  no.style.minHeight = "32px";
  no.textContent = "Keep it";
  no.onclick = () => {
    hideUntagPrompt();
    setStatus("actionStatus", "info", 'Tag cleared. The email stays logged to "' + (filed.projectName || "the project") + '" — remove it from the PMS Emails tab if that was a mis-tap.');
  };
  row.appendChild(yes);
  row.appendChild(no);
  box.appendChild(txt);
  box.appendChild(row);
  area.appendChild(box);
  area.style.display = "block";
}
function hideUntagPrompt() {
  const area = document.getElementById("untagPromptArea");
  if (area) { area.style.display = "none"; area.innerHTML = ""; }
}

// Deletes exactly what the quiet auto-save created: the pms_project_emails row
// for (projectId, msgId). SharePoint artifacts are never touched — only the
// explicit Save-to-SharePoint flow creates those, and it is not part of
// auto-filing.
async function removeAutoFiledEmail(projectId, msgId) {
  // A signed-out DELETE matches nothing and looks like success; refuse instead.
  await settyAuthReady;
  if (_signedOutForSaves()) throw new Error(SIGNED_OUT_SAVE_MSG);
  const res = await fetchWithRetry(SUPABASE_URL + "/rest/v1/" + PROJECT_EMAILS_TABLE +
    "?project_id=eq." + encodeURIComponent(projectId) + "&msg_id=eq." + encodeURIComponent(msgId), {
    method: "DELETE",
    headers: { ...SB_HEADERS },
  }, { label: "sb project_emails delete" });
  if (!res.ok) {
    const errText = await res.text();
    throw new Error("pms_project_emails DELETE HTTP " + res.status + ": " + errText.slice(0, 150));
  }
  // Refresh the filed-email metadata cache so the saved-indicator and the
  // auto-save dedup gate stop seeing the removed record.
  try { await ensureProjectEmailMeta(projectId, { force: true }); } catch (e) { /* cache self-heals on TTL */ }
  refreshEmailSavedIndicator();
}

// ── JOBCARD ──────────────────────────────────────────────────────────────────
// Open QA item counts per project number, from pms_qa_findings (status open or
// ready_to_backcheck, the PMS QA Reviews tab's own rule). Flags raised while
// reviewing an RFI or submittal (source rfi / submittal) are left out: the PMS
// keeps them off the punch list (qaIsCaFinding), so counting them showed
// "7 open QA items" on a job whose punch list was empty. Cached for a few
// minutes so flipping between emails on the same job doesn't refetch. Returns
// the cached count (0 until known) and starts a fetch when it is missing or
// stale; when the fetch lands it repaints the card if that project is still
// the one selected. A failed fetch shows nothing rather than a wrong number.
const QA_OPEN_TTL_MS = 5 * 60 * 1000;
const _qaOpenCache = new Map();   // projectNumber -> { count, at, promise }
function qaOpenCountFor(project) {
  const num = String(project?.projectNumber || "").trim();
  if (!num) return 0;
  const c = _qaOpenCache.get(num);
  if (c && !c.promise && Date.now() - c.at < QA_OPEN_TTL_MS) return c.count;
  if (!c?.promise) {
    const promise = sbFetchAllRows(
      "pms_qa_findings?project=eq." + encodeURIComponent(num) +
      "&status=in.(open,ready_to_backcheck)" +
      "&or=(source.is.null,source.not.in.(rfi,submittal))&select=id&order=id.asc",
      "sb qaOpenCount")
      .then(rows => {
        _qaOpenCache.set(num, { count: rows.length, at: Date.now() });
      })
      .catch(e => {
        console.warn("[jobcard] QA count failed for", num, e.message);
        _qaOpenCache.set(num, { count: c?.count || 0, at: Date.now() });
      })
      .then(() => {
        if (String(selectedProject?.projectNumber || "").trim() !== num) return;
        try { renderJobcard(selectedProject); } catch (e) { console.warn("[jobcard] render failed:", e.message); }
      });
    _qaOpenCache.set(num, { count: c?.count || 0, at: c?.at || 0, promise });
  }
  return c?.count || 0;
}

// At-a-glance "what we know about this job" lines, shown inside the green project
// badge. Pure client-side render from the already-loaded project object (status,
// milestones, RFIs, submittals, action-item notes) — no AI, no network call, $0.
function renderJobcard(project) {
  const el = document.getElementById("jobcardBody");
  if (!el) return;
  if (!project) { el.style.display = "none"; el.innerHTML = ""; jobcardAskUrl = ""; return; }

  const esc = (s) => String(s == null ? "" : s).replace(/[&<>"']/g, c =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const today = new Date().toISOString().slice(0, 10);
  const ok = (d) => typeof d === "string" && d >= "2015-01-01" && d <= "2100-12-31";
  const fmt = (d) => esc(friendlyDate(d) || d);

  const liveMs = (project.milestones || []).filter(m =>
    m && ok(m.dueDate) && !m.cancelled && (m.status || "") !== "Completed");
  const allMs = (project.milestones || []).filter(m =>
    m && ok(m.dueDate) && !m.cancelled);
  // Next = soonest still-open milestone strictly ahead of us. Previous = the most
  // recent checkpoint reached, today included (completed or not). Today belongs in
  // Previous — it's been reached — so the boundary is > today / <= today, not
  // >= today / < today, which dropped a milestone dated today from both rows.
  // We dropped the "overdue" count: past milestones rarely get marked Completed,
  // so nearly every job looked perpetually overdue. Next/Previous reads as a clean
  // "where we are" timeline.
  const nextM = liveMs.filter(m => m.dueDate > today)
    .sort((a, b) => String(a.dueDate).localeCompare(String(b.dueDate)))[0] || null;
  const prevM = allMs.filter(m => m.dueDate <= today)
    .sort((a, b) => String(b.dueDate).localeCompare(String(a.dueDate)))[0] || null;

  const actions = (project.notes || []).filter(n =>
    n && (n.actionItem || n.category === "Action Item") && (n.actionStatus || "open") !== "done");
  const nextAction = actions.filter(a => ok(a.actionDueDate))
    .sort((a, b) => String(a.actionDueDate).localeCompare(String(b.actionDueDate)))[0] || null;

  const openRfis = (project.rfis || []).filter(r => RFI_OPEN_STATUSES.has(r?.status || "Open")).length;
  const openSubs = (project.submittals || []).filter(s => SUB_OPEN_STATUSES.has(s?.status || "Received")).length;

  const rows = [];
  if (project.status) {
    rows.push('<div style="margin-bottom:4px;"><button type="button" class="jobcard-open" title="Open this project in the PMS" style="display:inline-block;font-size:11px;font-weight:600;padding:1px 8px;border-radius:10px;background:var(--bg);border:1px solid #b6e3b6;color:var(--success);">' + esc(project.status) + ' \u2197</button></div>');
  }
  const row = (label, valueHtml) =>
    '<div style="display:flex;gap:8px;font-size:12px;line-height:1.45;color:var(--text);margin-top:4px;">' +
    '<span style="color:var(--text-soft);min-width:64px;flex:none;font-weight:600;">' + label + '</span>' +
    '<span style="min-width:0;">' + valueHtml + '</span></div>';

  if (nextM) {
    rows.push(row("Next", esc(nextM.name || "Milestone") + " · due " + fmt(nextM.dueDate)));
  }
  if (prevM) {
    rows.push(row("Previous", esc(prevM.name || "Milestone") + " · " + fmt(prevM.dueDate)));
  }

  if (actions.length > 0) {
    let v = actions.length + " action item" + (actions.length > 1 ? "s" : "");
    if (nextAction) v += " · 1 due " + fmt(nextAction.actionDueDate);
    rows.push(row("Actions", esc(v)));
  }

  if (openRfis > 0 || openSubs > 0) {
    const parts = [];
    if (openRfis > 0) parts.push(openRfis + " RFI" + (openRfis > 1 ? "s" : "") + " open");
    if (openSubs > 0) parts.push(openSubs + " submittal" + (openSubs > 1 ? "s" : "") + " in review");
    rows.push(row("Technical", esc(parts.join(" · "))));
  }

  // Open QA items: findings and review comments in the project's QA Reviews
  // tab that are still open or waiting on a back-check (pms_qa_findings, the
  // same rows and the same "open" rule the PMS tab counts). Fetched in the
  // background; the card repaints when the count lands.
  const qaOpen = qaOpenCountFor(project);
  if (qaOpen > 0) {
    rows.push(row("QA",
      '<button type="button" data-pms-tab="QA Reviews" class="jobcard-qa-link" title="Open the QA Reviews tab in the PMS" style="color:#c4314b;font-weight:700;">' +
      '<span aria-hidden="true" style="display:inline-block;width:14px;height:14px;line-height:14px;text-align:center;border-radius:50%;background:#c4314b;color:#fff;font-size:10px;margin-right:4px;">!</span>' +
      qaOpen + ' open QA item' + (qaOpen > 1 ? 's' : '') + ' \u2192</button>'));
  }

  // Ask Claude about this job — opens the user's OWN Claude (their existing seat) with a
  // prefilled prompt. $0: no API key, no metering, no new service.
  //
  // The connector went live org-wide on 2026-08-05, which changes what this prompt should
  // say. It used to hedge ("if you have the connector enabled... otherwise brief me from
  // the snapshot") because the connector was not approved yet and a connector-first prompt
  // would have come back empty. That hedge now costs us the good answer: told the connector
  // is optional, Claude often settles for the snapshot below instead of reading the actual
  // email and documents, which is the whole point.
  //
  // So: instruct the connector FIRST and name the email explicitly, since correspondence is
  // where the real answer lives. The inline snapshot stays as a fallback for anyone who has
  // not switched the connector on yet, or is on mobile, and it costs nothing to carry.
  const askLines = [
    "Brief me on " + (project.projectNumber ? project.projectNumber + " " : "") +
    (project.name || "this project") +
    ". Tell me what needs my attention, what's at risk, and what to do next.",
    "",
    "Use the Setty PMS connector to answer. Read the recent email history for this project " +
    "first (including anything I still owe a reply on), then the meeting notes and documents, " +
    "and cite the specific emails or files you used.",
    "",
    "Snapshot from our PMS, as a starting point and a fallback if the connector is unavailable:",
  ];
  if (project.status) askLines.push("- Status: " + project.status);
  if (nextM) askLines.push("- Next milestone: " + (nextM.name || "Milestone") + " due " + nextM.dueDate);
  if (prevM) askLines.push("- Previous milestone: " + (prevM.name || "Milestone") + " on " + prevM.dueDate);
  if (actions.length > 0) askLines.push("- Open action items: " + actions.length +
    (nextAction ? " (next due " + nextAction.actionDueDate + ")" : ""));
  if (openRfis > 0) askLines.push("- Open RFIs: " + openRfis);
  if (openSubs > 0) askLines.push("- Submittals in review: " + openSubs);
  if (qaOpen > 0) askLines.push("- Open QA items: " + qaOpen);
  const askPrompt = askLines.join("\n");
  // Ask Claude and Open-in-Explorer moved OUT of the card body into the
  // quick-links action row (2026-08-06 cleanup): the card is informational,
  // the four matching buttons below it are the actions. The URL is stashed
  // for askClaudeAboutSelectedProject.
  jobcardAskUrl = "https://claude.ai/new?q=" + encodeURIComponent(askPrompt);

  el.innerHTML = rows.join("");
  el.style.display = rows.length ? "block" : "none";
}

// One job split over two records: project.caLogProjectId (set on the PMS
// Overview tab) names the one that holds the RFI and submittal log. Opening
// either log form switches to it first. Returns what to tell the person.
function goToCaLogProject() {
  const from = selectedProject;
  const home = from && from.caLogProjectId ? getProjectById(from.caLogProjectId) : null;
  if (!home || home.id === from.id) return "";
  setSelectedProject(home, true);
  const name = p => p.projectNumber || p.name || "";
  return "Switched to " + name(home) + ": RFIs and submittals for " + name(from) + " are logged there.";
}

function setSelectedProject(project, persistForEmail = false) {
  selectedProject = project || null;
  try { refreshAccoladeMeta(); } catch {}   // the open accolade form shows the project it will save with
  try { spAttachProjectChanged(); } catch (e) { console.warn("[sp-attach]", e.message); }   // compose: the file list follows the project
  // Hide phase-inappropriate logging buttons (Log as RFI / Submittal) when
  // the project isn't in CA. Runs every time the selection changes so a
  // status update in PMS naturally flows through on the next selection.
  applyConstructionAdminGuard();
  // Re-render the "Logged as RFI/Sub" chip row — different project may have
  // different artifacts sourced from the same email.
  try { refreshLoggedArtifactChips(); } catch (e) { console.warn("[chips] refresh failed:", e.message); }
  // Warm the table-backed filed-email metadata for this project, then repaint
  // the affordances that read it (saved indicator + RFI/Sub chips render
  // empty-handed above until the rows land). Guarded so a slow fetch for a
  // project the user has already moved off of can't repaint the wrong
  // selection. ensureProjectEmailMeta never throws (degrades internally).
  if (selectedProject) {
    const metaPid = selectedProject.id;
    void ensureProjectEmailMeta(metaPid).then(() => {
      if (!selectedProject || selectedProject.id !== metaPid) return;
      try { refreshLoggedArtifactChips(); } catch {}
      try { refreshEmailSavedIndicator(); } catch {}
    });
  }
  // Re-populate the "Link to" dropdown — open RFIs/Subs differ per project.
  try { refreshLinkToTargetDropdown(); } catch (e) { console.warn("[link-to] refresh failed:", e.message); }
  // The portal banner depends on the project (phase, confirmed platform, already logged).
  try { renderPortalIntakeBanner(); } catch (e) { console.warn("[portal-banner]", e.message); }
  // "N new" count depends on the selected project's directory.
  try { updatePeopleButtonBadge(); } catch {}
  try { renderProjectTeamStrip(); } catch (e) { console.warn("[staff-photos] team strip:", e.message); }
  const badge = document.getElementById("selectedProjectBadge");
  const badgeText = document.getElementById("selectedProjectBadgeText");
  const clearBtn = document.getElementById("clearProjectTagBtn");
  if (badge) {
    if (selectedProject) {
      if (badgeText) {
        badgeText.textContent = selectedProjectBadgeLabel(selectedProject);
      } else {
        badge.textContent = selectedProjectBadgeLabel(selectedProject);
      }
      badge.style.display = "flex";
      if (clearBtn) clearBtn.style.display = "inline";
    } else {
      badge.style.display = "none";
      if (badgeText) badgeText.textContent = "";
      if (clearBtn) clearBtn.style.display = "none";
      if (!badgeText) badge.textContent = "";
    }
  }
  // Once a project is tagged, hide the search box (the badge shows the project +
  // a × to clear). Show it again when there's no selection.
  const searchWrap = document.getElementById("projectSearchWrapper");
  if (searchWrap) searchWrap.style.display = selectedProject ? "none" : "";
  if (persistForEmail && selectedProject) {
    const msgId = getCurrentMessageRestId();
    if (msgId) {
      const map = getEmailProjectMap();
      map[msgId] = selectedProject.id;
      saveEmailProjectMap(map);
    }
    void (async () => {
      // Use the shared key (iCalUId for appointments, conversationId for emails)
      // so the tag is restorable from any device, by any attendee/recipient.
      // Previously this only handled emails — appointments silently skipped
      // the cloud tag write, meaning calendar-event project tags didn't sync.
      const sharedKey = await getCurrentSharedKey();
      if (!sharedKey) return;
      const convoMap = getConversationProjectMap();
      convoMap[sharedKey] = selectedProject.id;
      saveConversationProjectMap(convoMap);
      await saveSharedConversationProjectTag(sharedKey, selectedProject.id);
    })();
  }
  updateProjectQuickLinks();
  try { renderJobcard(selectedProject); } catch (e) { console.warn("[jobcard] render failed:", e.message); }
  refreshActionItemOwnerOptions();
  refreshJoinTeamBanner();
  refreshEmailSavedIndicator();
  refreshOneNoteLinkBanner();
  refreshCalendarStatus();
  applyPipelineUiRules();
  renderProjectSuggestions();
  void renderDateSuggestions();
  // Auto-capture the email to the project log whenever it resolves to a project —
  // explicit tag OR inherited from the conversation tag (restored on open) — so the
  // whole tagged chain gets logged as you read it. Quiet + deduped inside.
  void autoSaveEmailToRecord();
}

// Auto-save the open email to the project log the moment a project is tagged —
// no "save to record" click needed (capture everything; the SharePoint button is
// still used to file attachments down). Read-mode + dedup guarded.
let _autoSavingMsgId = null; // in-flight guard so rapid restores don't double-save
// Session log of quiet auto-files (msgId → {projectId, projectName, at}) so
// clearing a tag can offer to remove the record it auto-created. In-memory on
// purpose: after a pane reload there is no reliable "I auto-filed this" signal
// (the email-meta cache doesn't carry saved_by), and we'd rather skip the offer
// than risk deleting a record a colleague filed deliberately.
const _autoFiledLog = Object.create(null);
async function autoSaveEmailToRecord() {
  try {
    if (!selectedProject) return;
    if (typeof emailItem?.subject !== "string") return; // compose / appointment — skip
    const myGen = itemContextGeneration;
    await ensureInternetMessageId(); // resolve the STABLE id before keying the record (prevents re-log drift)
    const msgId = getCurrentMessageRecordId();
    if (!msgId) return;
    if (_autoSavingMsgId === msgId) return;                    // a save for this email is already running
    // Filed-detection reads the table-backed metadata cache — it MUST be
    // loaded before the "already filed" gate is trusted. With a cold cache
    // every open of a tagged email would look unfiled and re-run a full
    // save cycle (version churn + phantom conflicts); the DB dedup would
    // catch the duplicate, but only after the wasted round-trips.
    await ensureProjectEmailMeta(selectedProject.id);
    if (myGen !== itemContextGeneration) return; // user moved on during fetch
    if (!selectedProject) return;
    if (findSavedEmailRecord(selectedProject, msgId)) {
      // Already filed — but our own sent replies on this thread may not be:
      // the filer logs only the item you OPEN, and nobody opens their own
      // Sent Items (the 7/31 outbound blind spot). Sweep the conversation.
      void backfillCurrentConversationOutbound(selectedProject);
      return;
    }
    // Respect the process-wide save lock. Auto-save used to bypass it and
    // race user-initiated saves on the version counter — both fetch v10, one
    // PATCHes to v11, the other's version=eq.10 matches 0 rows → a phantom
    // "Save conflict" for a save the user did nothing wrong on. Wait for the
    // in-flight save (bounded), then re-check everything that may have changed.
    for (let waited = 0; saveInFlight && waited < 20000; waited += 500) {
      await new Promise(r => setTimeout(r, 500));
    }
    if (saveInFlight) return;                    // still busy — skip; re-attempted on next open
    if (myGen !== itemContextGeneration) return; // user moved on while we waited
    if (!selectedProject) return;
    if (findSavedEmailRecord(selectedProject, msgId)) return; // the save we waited on logged it
    _autoSavingMsgId = msgId;
    _takeSaveLock("the automatic filing of this email"); // hold the lock so a user click can't race US either
    try { await _doSaveToProjectRecordOnly(true); }            // quiet — no celebrate/status
    finally { _releaseSaveLock(); _autoSavingMsgId = null; }
    void backfillCurrentConversationOutbound(selectedProject); // catch our sent replies too
  } catch (e) {
    console.warn("auto-save failed:", e);
  }
}

// ── OUTBOUND CONVERSATION BACKFILL ───────────────────────────────────────────
// The filer logs only the item you OPEN, and nobody opens their own Sent
// Items — so on a tagged thread outbound replies were never logged and the
// record advanced only on inbound mail (diagnosed 2026-07-31; Sara chose
// outbound-only reach 2026-09-06). When a tagged email opens, quietly sweep
// the SAME conversation's Sent Items for unfiled messages and file them.
// The filtered /me/messages query does not reliably include the user's own
// Sent Items (the same mailbox fact isThreadAwaitingReply works around), so
// Sent Items is queried directly — which for outbound-only reach is also the
// cheaper query.
const _backfilledConvos = new Set(); // one sweep per project+conversation per pane session
const BACKFILL_MAX_PER_OPEN = 8;     // bound the quiet Graph + save work per open
async function backfillCurrentConversationOutbound(project) {
  try {
    if (currentItemKind !== "message") return;
    const convId = currentConversationId || await getCurrentConversationId();
    if (convId) await backfillConversationOutbound(project, convId);
  } catch (e) { console.warn("[backfill] convo resolve failed:", e?.message || e); }
}
async function backfillConversationOutbound(project, conversationId) {
  const guardKey = (project?.id || "") + "|" + conversationId;
  try {
    if (!project || !conversationId) return;
    if (_backfilledConvos.has(guardKey)) return;
    _backfilledConvos.add(guardKey);
    const token = await getToken();
    const filter = "conversationId eq '" + conversationId.replace(/'/g, "''") + "'";
    const qs = "?$filter=" + encodeURIComponent(filter) +
      "&$top=50&$select=id,internetMessageId,subject,from,toRecipients,ccRecipients,sentDateTime,receivedDateTime,hasAttachments";
    const sent = await graphFetch("GET", "/me/mailFolders/sentitems/messages" + qs, null, token);
    const withId = (sent?.value || []).filter(m => m.internetMessageId); // no id = draft, unfileable
    if (!withId.length) return;
    await ensureProjectEmailMeta(project.id);
    const unfiled = withId.filter(m => !findSavedEmailRecord(project, m.internetMessageId))
      .slice(0, BACKFILL_MAX_PER_OPEN);
    if (!unfiled.length) return;
    const records = [];
    for (const m of unfiled) {
      // Body per message, best-effort — a record with headers but no body
      // still completes the thread; inline-image embedding is deliberately
      // skipped (these are our own sent messages, SharePoint has originals).
      let bodyHtml = "";
      try {
        const d = await graphFetch("GET", "/me/messages/" + m.id + "?$select=body", null, token);
        bodyHtml = d?.body?.content || "";
      } catch (e) { console.warn("[backfill] body fetch failed:", e?.message || e); }
      records.push(await sentEmailRecord(m, bodyHtml, token));
    }
    // Same save-lock etiquette as auto-save: wait bounded, never race a user
    // save on the version counter. On timeout, drop the guard so a later open
    // of this thread retries.
    for (let waited = 0; saveInFlight && waited < 20000; waited += 500) {
      await new Promise(r => setTimeout(r, 500));
    }
    if (saveInFlight) { _backfilledConvos.delete(guardKey); return; }
    _takeSaveLock("filing your sent replies on this thread");
    const tel = telemetryBegin("email-backfill-sent", { project_id: project.id, detail: { messages: records.length } });
    let telErr = null;
    try {
      let wrote = 0, lastErr = null;
      for (const r of records) {
        // Per-row: one failure shouldn't strand the rest, and
        // saveProjectEmailRow already patches the meta cache.
        try { await saveProjectEmailRow(project.id, r, false, conversationId); wrote++; }
        catch (e) { lastErr = e; console.warn("[backfill] email write failed:", e?.message || e); }
      }
      // These rows are the only record, so nothing written means nothing was
      // filed: throw so the guard is dropped and a later open retries.
      if (!wrote && lastErr) throw lastErr;
    } catch (e) { telErr = e; throw e; }
    finally { _releaseSaveLock(); telemetryEnd(tel, telErr ? "failed" : "success", telErr); }
    console.log("[backfill] filed " + records.length + " sent message(s) from this thread to " + (project.name || project.id));
    setStatus("actionStatus", "success",
      "✓ Also logged " + records.length + " sent repl" + (records.length === 1 ? "y" : "ies") + " from this thread.");
  } catch (e) {
    // Retry on a later open rather than permanently skipping the thread.
    _backfilledConvos.delete(guardKey);
    console.warn("[backfill] failed:", e?.message || e);
  }
}
// The project_emails record for one of the user's own sent messages.
async function sentEmailRecord(m, bodyHtml, token) {
  const from = m.from?.emailAddress || {};
  return {
    id: uid(), msgId: m.internetMessageId,
    subject: m.subject || "",
    from: from.name || "", fromAddress: from.address || "",
    to: (m.toRecipients || []).map(r => r.emailAddress?.address).filter(Boolean).join(", "),
    cc: (m.ccRecipients || []).map(r => r.emailAddress?.address).filter(Boolean).join(", "),
    date: m.sentDateTime || m.receivedDateTime || null,
    bodyText: bodyHtml ? stripHtmlToText(bodyHtml) : "",
    bodyHtmlCompressed: bodyHtml ? compressHtmlAddin(bodyHtml) : "",
    bodyHtmlSize: bodyHtml.length,
    hasAttachments: !!m.hasAttachments,
    attachmentNames: m.hasAttachments ? await attachmentNamesForMessageId("/me", m.id, token) : [],
    spFolderUrl: "", links: [],
    savedAt: new Date().toISOString(),
    savedBy: _getCurrentUserEmail() || "",
    savedToSharePoint: false,
  };
}

// ── SENT RFI RESPONSES / SUBMITTAL REVIEWS ───────────────────────────────────
// The draft "Log response" opens is a NEW email, so the conversation sweep
// above never reaches it once it is sent. The pane cannot see Send either. So
// when it loads, and as the user moves between emails, it looks through the
// last week of Sent Items for the subjects it writes itself and files any that
// are not on their project yet.
const SENT_RETURN_DAYS = 7;
const SENT_RETURN_EVERY_MS = 60 * 1000;
const SENT_RETURN_DONE_KEY = "pmsSentReturnsLogged"; // so a row someone deletes is not filed again
let _sentReturnsAt = 0;

// The project number in a subject this pane wrote, or "".
function sentReturnProjectNumber(subject) {
  const m = /^(?:\[[^\]]+\] For your input|[^·\[\]:]+ (?:Response|Review)) · ([^·]+?)(?: ·|$)/.exec(String(subject || "").trim());
  return m ? m[1].trim() : "";
}

async function logSentReturns() {
  if (!msalAccount || !allProjects.length || Date.now() - _sentReturnsAt < SENT_RETURN_EVERY_MS) return;
  _sentReturnsAt = Date.now();
  try {
    let done = [];
    try { done = JSON.parse(localStorage.getItem(SENT_RETURN_DONE_KEY) || "[]"); } catch { /* start empty */ }
    const token = await getToken();
    const since = new Date(Date.now() - SENT_RETURN_DAYS * 24 * 3600 * 1000).toISOString();
    let path = "/me/mailFolders/sentitems/messages?$filter=" + encodeURIComponent("sentDateTime ge " + since) +
      "&$orderby=" + encodeURIComponent("sentDateTime desc") +
      "&$top=100&$select=id,internetMessageId,conversationId,subject,from,toRecipients,ccRecipients,sentDateTime,hasAttachments";
    const logged = [];
    for (let page = 0; path && page < 5; page++) {
      const data = await graphFetch("GET", path, null, token);
      for (const m of data?.value || []) {
        const number = sentReturnProjectNumber(m.subject).toLowerCase();
        if (!number || !m.internetMessageId || done.includes(m.internetMessageId)) continue;
        const project = allProjects.find(p => String(p.projectNumber || "").trim().toLowerCase() === number);
        if (!project) continue;
        await ensureProjectEmailMeta(project.id);
        if (!findSavedEmailRecord(project, m.internetMessageId)) {
          let bodyHtml = "";
          try { bodyHtml = (await graphFetch("GET", "/me/messages/" + m.id + "?$select=body", null, token))?.body?.content || ""; }
          catch (e) { console.warn("[sent-returns] body fetch failed:", e?.message || e); }
          const record = await sentEmailRecord(m, bodyHtml, token);
          // Never race a user's save; the next look picks it up.
          if (saveInFlight) { _sentReturnsAt = 0; return; }
          _takeSaveLock("logging your sent response");
          try { await saveProjectEmailRow(project.id, record, false, m.conversationId); }
          finally { _releaseSaveLock(); }
          logged.push('"' + m.subject.split(" · ")[0] + '" to ' + (project.name || project.projectNumber));
        }
        done.push(m.internetMessageId);
        try { localStorage.setItem(SENT_RETURN_DONE_KEY, JSON.stringify(done.slice(-200))); } catch { /* looked up again next time */ }
      }
      path = String(data?.["@odata.nextLink"] || "").replace("https://graph.microsoft.com/v1.0", "");
    }
    if (logged.length) setStatus("actionStatus", "success", "✓ Logged your sent " + logged.join(", ") + ".");
  } catch (e) {
    _sentReturnsAt = 0;
    console.warn("[sent-returns] failed:", e?.message || e);
    window.settyReportError?.(e, "logging a sent RFI response or submittal review");
  }
}

// Refreshes the "Calendar event detected" / "Already logged" status message.
// Must be called AFTER selectedProject and currentItemICalUId are both resolved.
function refreshCalendarStatus() {
  if (currentItemKind !== "appointment") return;
  const itemId  = emailItem?.itemId || "";
  const icalUId = currentItemICalUId || "";
  const notes   = selectedProject?.notes || [];
  const logged  = notes.find(n =>
    (itemId  && n.sourceItemId      === itemId)  ||
    (icalUId && n.sourceCalendarUId === icalUId)
  );
  const logNoteBtn = document.getElementById("logNoteBtn");
  if (logged) {
    const loggedLabel = logged.category ? logged.category + " note" : "Note";
    setStatus("actionStatus", "success", "✓ " + loggedLabel + " already logged for this event." + (logged.oneNoteUrl ? " 📓" : ""));
    if (logNoteBtn) logNoteBtn.disabled = true;
  } else {
    setStatus("actionStatus", "info",
      "Calendar event detected: use 'Log as Note' (under More actions) for meetings/site visits and 'Add Participant to Contacts' for attendees.");
    if (logNoteBtn) logNoteBtn.disabled = false;
  }
  try { renderMilestoneEventCard(); } catch (e) { console.warn("milestone card:", e); }
}

// ── PMS milestone event card ─────────────────────────────────────────────────
// When the open calendar event IS a PMS-synced milestone (created by the PMS's
// NYC Shared Calendar sync, or by this add-in's milestone save), show a card
// with the milestone's live PMS state and a one-click "Mark Complete".
// Matching: iCalUId first — mailbox-independent, stamped on the milestone as
// calendarEventUid at sync time — then the exact "[number] name - milestone"
// subject the PMS builds, restricted to milestones that HAVE a synced event so
// an unrelated meeting with a coincidental subject can't match.
function findMilestoneForCurrentEvent() {
  if (currentItemKind !== "appointment") return null;
  const uid = currentItemICalUId || "";
  // Same-mailbox Graph event id — matches milestones synced from THIS mailbox
  // (most were synced by the calendar owner). Most legacy synced milestones
  // carry only calendarEventId, not the mailbox-independent calendarEventUid.
  // currentItemRestId is resolved async (compose mode needs getItemIdAsync);
  // the sync compute below covers read mode before that resolution lands.
  let restId = currentItemRestId || "";
  if (!restId) {
    try {
      if (emailItem?.itemId) restId = Office.context.mailbox.convertToRestId(emailItem.itemId, Office.MailboxEnums.RestVersion.v2_0) || "";
    } catch { /* non-fatal */ }
  }
  if (uid || restId) {
    for (const p of allProjects) {
      const m = (p.milestones || []).find(x => !x.cancelled && (
        (uid && x.calendarEventUid && x.calendarEventUid === uid) ||
        (restId && x.calendarEventId && x.calendarEventId === restId) ||
        // Made from this event with the "Create Non-Billable Milestone" card
        // (createMilestoneFromEvent); iCalUId is the same in every mailbox.
        (uid && x.sourceCalendarUId && x.sourceCalendarUId === uid)
      ));
      if (m) return { project: p, milestone: m };
    }
  }
  // Subject fallback — getResolvedItemSubject also works in compose mode once
  // the async subject fetch has populated the header. TWO event-subject
  // formats exist and must both match:
  //   PMS sync (nycEventSubject):        "[number] name - milestone"
  //   add-in createMilestoneCalendarEvent: "number name — milestone" (em dash)
  const subj = (getResolvedItemSubject() || "").trim();
  if (subj) {
    for (const p of allProjects) {
      const num = p.projectNumber || "";
      const pmsPrefix   = (num ? "[" + num + "] " : "") + (p.name || "Project") + " - ";
      const addinPrefix = (num ? num + " " : "") + (p.name || "") + " — ";
      let rest = "";
      if (subj.startsWith(pmsPrefix)) rest = subj.slice(pmsPrefix.length).trim();
      else if (subj.startsWith(addinPrefix)) rest = subj.slice(addinPrefix.length).trim();
      if (!rest) continue;
      const m = (p.milestones || []).find(x =>
        !x.cancelled && x.calendarEventId && String(x.name || "").trim() === rest);
      if (m) return { project: p, milestone: m };
    }
  }
  return null;
}

function renderMilestoneEventCard() {
  const card = document.getElementById("milestoneEventCard");
  if (!card) return;
  const hit = findMilestoneForCurrentEvent();
  if (!hit) {
    if (currentItemKind === "appointment") { renderCreateMilestoneFromEventCard(card); return; }
    _nbEventFormFor = null;
    card.style.display = "none"; card.innerHTML = ""; return;
  }
  _nbEventFormFor = null;
  const p = hit.project, m = hit.milestone;
  const esc = s => String(s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const pct = Number(m.pctComplete) || 0;
  const done = pct >= 100 || m.status === "Completed";
  const fee = m.type === "billable" && m.fee ? " · $" + Number(m.fee).toLocaleString() : "";
  const projLabel = (p.projectNumber ? p.projectNumber + " — " : "") + (p.name || "");
  card.innerHTML =
    '<div style="margin:8px 0;padding:10px;background:var(--surface);border:1px solid var(--border);border-radius:8px;">' +
      '<div style="font-size:11px;color:var(--text-soft);margin-bottom:2px;">📅 PMS milestone on this event</div>' +
      '<div style="font-size:12px;font-weight:600;color:var(--text);">' + esc(m.name) +
        '<span style="color:var(--text-soft);font-weight:400;">' + esc(fee) + '</span></div>' +
      '<div style="font-size:11px;color:var(--text-soft);margin-bottom:8px;">' + esc(projLabel) + ' · ' + pct + '% complete</div>' +
      (done
        ? '<div style="font-size:12px;font-weight:600;color:var(--success);">✓ Completed in PMS</div>'
        : '<button class="btn btn-primary" id="completeMilestoneBtn" style="width:100%;">✅ Mark Complete in PMS</button>') +
      '<div id="milestoneEventStatus" class="status-msg"></div>' +
    '</div>';
  card.style.display = "block";
  const btn = document.getElementById("completeMilestoneBtn");
  if (btn) btn.onclick = () => void completeMilestoneFromEvent(p.id, m.id);
}

// ── Create a non-billable milestone FROM a calendar event ───────────────────
// A calendar event that is not a PMS milestone gets a "Create Non-Billable
// Milestone" button. The form picks ANY project (not only the one selected in
// the pane), prefills the event's subject and date, and can put the milestone
// on the NYC Shared Calendar. The milestone carries the event's iCalUId as
// sourceCalendarUId, so reopening this event shows the milestone card.
//
// renderMilestoneEventCard runs again whenever the item's async details land;
// _nbEventFormFor (the Office item the open form belongs to) stops those
// re-renders from wiping what the user is typing.
let _nbEventFormFor = null;
let _nbEventProjectId = "";

function appointmentStartIso() {
  const toIso = v => {
    const d = new Date(v);
    if (Number.isNaN(d.getTime())) return "";
    return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0");
  };
  return new Promise(resolve => {
    const st = emailItem?.start;
    if (st && typeof st.getAsync === "function") {
      // Compose mode (organizer editing their own meeting): start is async.
      try { st.getAsync(r => resolve(r.status === Office.AsyncResultStatus.Succeeded ? toIso(r.value) : "")); }
      catch { resolve(""); }
    } else {
      resolve(st ? toIso(st) : "");
    }
  });
}

function renderCreateMilestoneFromEventCard(card) {
  if (_nbEventFormFor && _nbEventFormFor === emailItem) return; // form open: keep it
  _nbEventFormFor = null;
  card.innerHTML =
    '<div style="margin:8px 0;padding:10px;background:var(--surface);border:1px solid var(--border);border-radius:8px;">' +
      '<div style="font-size:11px;color:var(--text-soft);margin-bottom:6px;">📅 This event is not a PMS milestone</div>' +
      '<button class="btn btn-secondary" id="nbFromEventOpenBtn" style="width:100%;margin-bottom:0;">➕ Create Non-Billable Milestone</button>' +
    '</div>';
  card.style.display = "block";
  const btn = document.getElementById("nbFromEventOpenBtn");
  if (btn) btn.onclick = () => void openCreateMilestoneFromEventForm();
}

async function openCreateMilestoneFromEventForm() {
  const card = document.getElementById("milestoneEventCard");
  if (!card) return;
  _nbEventFormFor = emailItem;
  _nbEventProjectId = selectedProject?.id || "";
  const esc = s => escHtml(String(s || ""));
  const inStyle = "width:100%;box-sizing:border-box;background:var(--bg);border:1px solid var(--border-strong);border-radius:5px;color:var(--text);padding:5px 7px;font-size:12px;margin:0 0 8px;";
  const lbl = t => '<div style="font-size:11px;color:var(--text-soft);font-weight:600;margin-bottom:3px;">' + t + '</div>';
  const proj = _nbEventProjectId ? allProjects.find(p => p.id === _nbEventProjectId) : null;
  card.innerHTML =
    '<div style="margin:8px 0;padding:10px;background:var(--surface);border:1px solid var(--border);border-radius:8px;">' +
      '<div style="font-size:12px;font-weight:700;color:var(--text);margin-bottom:8px;">New Non-Billable Milestone</div>' +
      lbl("Project *") +
      '<input type="text" id="nbEvProjSearch" placeholder="Type project name or number…" autocomplete="off" style="' + inStyle + '" value="' + esc(proj ? projectPickLabel(proj) : "") + '"/>' +
      '<div id="nbEvProjList" style="display:none;max-height:160px;overflow-y:auto;border:1px solid var(--border);border-radius:5px;margin:-4px 0 8px;background:var(--bg);"></div>' +
      lbl("Milestone Name *") +
      '<input type="text" id="nbEvName" maxlength="120" style="' + inStyle + '" value="' + esc((getResolvedItemSubject() || "").trim().slice(0, 80)) + '"/>' +
      lbl("Due Date *") +
      '<input type="date" id="nbEvDate" style="' + inStyle + '"/>' +
      lbl("Notes") +
      '<input type="text" id="nbEvNotes" placeholder="Optional…" style="' + inStyle + '"/>' +
      '<label style="display:flex;align-items:center;gap:6px;font-size:12px;color:var(--text);margin:2px 0 2px;cursor:pointer;">' +
        '<input type="checkbox" id="nbEvSync" checked style="margin:0;"/> 📅 Add to the ' + esc(NYC_CAL_NAME) + '</label>' +
      '<div style="font-size:10px;color:var(--text-soft);margin:0 0 8px 20px;">Leave unticked if this event is already on that calendar.</div>' +
      '<div style="display:flex;gap:6px;">' +
        '<button class="btn btn-primary" id="nbEvSaveBtn" style="flex:1;margin-bottom:0;">💾 Save Milestone</button>' +
        '<button class="btn btn-ghost" id="nbEvCancelBtn" style="margin-bottom:0;">Cancel</button>' +
      '</div>' +
      '<div id="nbEvStatus" class="status-msg"></div>' +
    '</div>';
  card.style.display = "block";

  const search = document.getElementById("nbEvProjSearch");
  const list = document.getElementById("nbEvProjList");
  search.oninput = () => {
    _nbEventProjectId = "";
    const q = search.value.trim().toLowerCase();
    if (!q) { list.style.display = "none"; list.innerHTML = ""; return; }
    const hits = (allProjects || []).filter(p => p && !p.archived && (
      (p.name || "").toLowerCase().includes(q) || (p.projectNumber || "").toLowerCase().includes(q))).slice(0, 30);
    list.innerHTML = hits.length
      ? hits.map(p => '<button type="button" data-pid="' + esc(p.id) + '" style="display:block;width:100%;text-align:left;background:transparent;border:none;border-bottom:1px solid var(--border);padding:6px 8px;font-size:12px;color:var(--text);cursor:pointer;">' + esc(projectPickLabel(p)) + '</button>').join("")
      : '<div style="padding:6px 8px;font-size:12px;color:var(--text-soft);">No projects found</div>';
    list.style.display = "block";
  };
  list.onclick = ev => {
    const b = ev.target.closest("button[data-pid]");
    if (!b) return;
    const p = allProjects.find(x => String(x.id) === b.getAttribute("data-pid"));
    if (!p) return;
    _nbEventProjectId = p.id;
    search.value = projectPickLabel(p);
    list.style.display = "none"; list.innerHTML = "";
  };
  document.getElementById("nbEvSaveBtn").onclick = () => void createMilestoneFromEvent();
  document.getElementById("nbEvCancelBtn").onclick = () => { _nbEventFormFor = null; renderMilestoneEventCard(); };

  const iso = await appointmentStartIso();
  const dateEl = document.getElementById("nbEvDate");
  if (dateEl && !dateEl.value && iso) dateEl.value = iso;
  // Compose mode: the subject may land after the form opened.
  const nameEl = document.getElementById("nbEvName");
  if (nameEl && !nameEl.value) nameEl.value = (getResolvedItemSubject() || "").trim().slice(0, 80);
  (search.value ? nameEl : search)?.focus();
}

function projectPickLabel(p) {
  return (p.projectNumber ? p.projectNumber + " — " : "") + (p.name || "");
}

async function createMilestoneFromEvent() {
  const name    = (document.getElementById("nbEvName")?.value || "").trim();
  const dueDate = document.getElementById("nbEvDate")?.value || "";
  const notes   = (document.getElementById("nbEvNotes")?.value || "").trim();
  const sync    = !!document.getElementById("nbEvSync")?.checked;
  const project = _nbEventProjectId ? allProjects.find(p => p.id === _nbEventProjectId) : null;
  if (!project) { setStatus("nbEvStatus", "error", "Pick a project from the list."); return; }
  if (!name)    { setStatus("nbEvStatus", "error", "Please enter a milestone name."); return; }
  if (!dueDate) { setStatus("nbEvStatus", "error", "Please pick a due date."); return; }
  if (saveLockBusy("nbEvStatus")) return;
  _takeSaveLock("saving a milestone");
  const saveBtn = document.getElementById("nbEvSaveBtn");
  if (saveBtn) saveBtn.disabled = true;
  setStatus("nbEvStatus", "info", "⏳ Saving to project…");
  const d = new Date();
  const today = d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0");
  const uid = currentItemICalUId || "";
  const milestone = {
    id:          "addin-" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
    name,
    type:        "non-billable",
    phase:       "NB",
    startDate:   today,
    dueDate,
    pctComplete: 0,
    status:      "Not Started",
    fee:         0,
    notes,
    cancelled:   false,
    ...(uid ? { sourceCalendarUId: uid } : {}),
    ...(emailItem?.itemId ? { sourceItemId: emailItem.itemId } : {}),
  };
  try {
    // Save FIRST, then the calendar event, then patch the eventId in — the
    // same order as doSaveMilestone, so a failed save never leaves an orphan
    // event on the firm-wide calendar.
    await applyLocalChangeAndSave(project.id, fresh => ({
      ...fresh,
      milestones: [...(fresh.milestones || []), milestone],
    }));
    const saved = allProjects.find(p => p.id === project.id) || project;
    const projLabel = projectPickLabel(saved);
    let msg = "✓ Milestone saved to " + projLabel;
    if (sync) {
      setStatus("nbEvStatus", "info", "⏳ Adding to the calendar…");
      const cal = await createMilestoneCalendarEvent(milestone, saved);
      if (cal.success && cal.eventId) {
        try {
          await applyLocalChangeAndSave(project.id, fresh => ({
            ...fresh,
            milestones: (fresh.milestones || []).map(m =>
              m.id === milestone.id ? { ...m, calendarEventId: cal.eventId } : m),
          }));
        } catch (e2) { console.warn("milestone eventId patch failed:", e2.message); }
        msg += " · added to " + (cal.onShared ? NYC_CAL_NAME : "your personal calendar");
      } else {
        msg += " (calendar sync failed: " + (cal.error || "unknown error") + ")";
      }
    }
    _nbEventFormFor = null;
    renderMilestoneEventCard(); // now matches → shows the milestone card
    setStatus("actionStatus", "success", msg);
  } catch (e) {
    if (saveBtn) saveBtn.disabled = false;
    setStatus("nbEvStatus", "error", "✗ " + humanizeError(e));
  } finally {
    _releaseSaveLock();
  }
}

async function completeMilestoneFromEvent(projectId, mid) {
  if (saveLockBusy("milestoneEventStatus")) return;
  _takeSaveLock("marking a milestone complete");
  setStatus("milestoneEventStatus", "info", "⏳ Marking complete…");
  let flaggedInvoice = false;
  try {
    await applyLocalChangeAndSave(projectId, fresh => {
      let found = false;
      const milestones = (fresh.milestones || []).map(m => {
        if (m.id !== mid) return m;
        found = true;
        // pctComplete is the canonical done signal in the PMS; status is
        // derived and must be written alongside it so legacy readers agree.
        const upd = { ...m, pctComplete: 100, status: "Completed" };
        // The add-in has no invoicing UI — flag billable completions so the
        // PMS Schedule tab pops its invoice prompt the next time it opens.
        if (m.type === "billable" && Number(m.fee) > 0 && (Number(m.pctComplete) || 0) < 100) {
          upd.invoicePromptPending = true;
          flaggedInvoice = true;
        }
        return upd;
      });
      if (!found) throw new Error("This milestone is no longer in the project — refresh the pane and try again.");
      return { ...fresh, milestones };
    });
    renderMilestoneEventCard(); // re-render from the saved copy → shows "✓ Completed"
    setStatus("milestoneEventStatus", "success",
      "✓ Marked complete in PMS." + (flaggedInvoice ? " The PMS will offer to log the invoice next time this project is opened." : ""));
  } catch (e) {
    setStatus("milestoneEventStatus", "error", "✗ " + humanizeError(e));
  } finally {
    _releaseSaveLock();
  }
}
async function restoreProjectSelectionForCurrentEmail() {
  // Stale-restore guard: this function awaits Graph + Supabase, and its result
  // APPLIES a selection (which auto-files the open email via setSelectedProject
  // → autoSaveEmailToRecord). If the user has arrowed to a different email while
  // we were fetching, applying the old email's project would silently file the
  // NEW email into the OLD email's project. Capture the generation and bail
  // after every await — the new item runs its own restore.
  const myGen = itemContextGeneration;
  const msgId = getCurrentMessageRestId();
  if (!allProjects.length) return;
  let projectId = "";
  let taggedByOther = null; // colleague who tagged this thread, if any
  let restoredVia = "";     // which path actually found the project (for logging)
  if (msgId) {
    const map = getEmailProjectMap();
    projectId = map[msgId] || "";
    if (projectId) restoredVia = "localStorage-msgId";
  }
  if (!projectId) {
    // Use shared key — iCalUId for appointments, conversationId for emails.
    // Awaits the iCalUId Graph fetch internally for appointments.
    const sharedKey = await getCurrentSharedKey();
    if (myGen !== itemContextGeneration) return; // user moved on
    if (sharedKey) {
      const convoMap = getConversationProjectMap();
      projectId = convoMap[sharedKey] || "";
      if (projectId) restoredVia = "localStorage-sharedKey";
      if (!projectId) {
        const tag = await getSharedConversationTag(sharedKey);
        if (myGen !== itemContextGeneration) return; // user moved on
        projectId = tag?.project_id || "";
        if (projectId) {
          restoredVia = "cloud-sharedKey";
          convoMap[sharedKey] = projectId;
          saveConversationProjectMap(convoMap);
          const myUsername = (msalAccount?.username || "").toLowerCase();
          const taggedBy = (tag?.tagged_by || "").toLowerCase();
          if (taggedBy && taggedBy !== myUsername) {
            taggedByOther = tag.tagged_by;
          }
        }
      }
    }
  }

  // FALLBACK — scan all projects for a note matching this item.
  // The localStorage maps and shared tag table can miss for notes saved before
  // recent fixes (or from a different itemId context — e.g., organizer view
  // vs attendee view, calendar-folder shifts, recurring meeting occurrences).
  // The note itself is the source of truth: if the note exists in a project
  // with sourceItemId or sourceCalendarUId matching the current item, that
  // project IS the right answer regardless of any external mapping.
  if (!projectId) {
    const itemId  = emailItem?.itemId || "";
    const icalUId = currentItemICalUId || "";
    if (itemId || icalUId) {
      for (const p of allProjects) {
        const notes = p.notes || [];
        const matchingNote = notes.find(n =>
          (itemId  && n.sourceItemId      === itemId)  ||
          (icalUId && n.sourceCalendarUId === icalUId)
        );
        if (matchingNote) {
          projectId = p.id;
          restoredVia = "note-scan-" + (matchingNote.sourceItemId === itemId ? "itemId" : "icalUId");
          // Backfill the localStorage map AND the cloud shared tag so future
          // lookups hit the fast path. Self-healing for legacy notes.
          if (msgId) {
            const map = getEmailProjectMap();
            map[msgId] = projectId;
            saveEmailProjectMap(map);
          }
          const sharedKey = currentItemICalUId || (await getCurrentSharedKey());
          if (myGen !== itemContextGeneration) return; // user moved on — don't tag the wrong thread
          if (sharedKey) {
            const convoMap = getConversationProjectMap();
            convoMap[sharedKey] = projectId;
            saveConversationProjectMap(convoMap);
            // Fire-and-forget cloud upsert
            void saveSharedConversationProjectTag(sharedKey, projectId);
          }
          break;
        }
      }
    }
  }

  // FALLBACK — PMS-synced milestone events. If the open appointment IS a
  // milestone's calendar event (matched by iCalUId, same-mailbox event id, or
  // the PMS subject format), its project is the answer even though nothing
  // ever tagged this event. Backfill the maps + cloud shared tag so future
  // opens — anyone's — hit the fast path. Self-healing, same as note-scan.
  if (!projectId && currentItemKind === "appointment") {
    const hit = findMilestoneForCurrentEvent();
    if (hit) {
      projectId = hit.project.id;
      restoredVia = "milestone-event";
      const sharedKey = currentItemICalUId || (await getCurrentSharedKey());
      if (myGen !== itemContextGeneration) return; // user moved on — don't tag the wrong item
      if (sharedKey) {
        const convoMap = getConversationProjectMap();
        convoMap[sharedKey] = projectId;
        saveConversationProjectMap(convoMap);
        // Fire-and-forget cloud upsert
        void saveSharedConversationProjectTag(sharedKey, projectId);
      }
    }
  }

  // The open email's own "Open in the PMS" link (an assignment email, or a
  // reply that quotes one). Read for every message so the item's chip shows
  // whichever way the project was found; it picks the project only when
  // nothing above did.
  {
    const link = await readCaBodyLink();
    if (myGen !== itemContextGeneration) return;
    if (!projectId && link) {
      const p = getProjectById(link.projectId) || allProjects.find(x => x.slug && x.slug === link.projectId);
      if (p) { projectId = p.id; restoredVia = "assignment-link"; }
    }
  }

  // Final stale check before APPLYING anything to the UI/selection. This is
  // the line that matters most: setSelectedProject auto-files the currently
  // open email, so a stale application = wrong-project filing.
  if (myGen !== itemContextGeneration) return;
  if (!projectId) {
    // No tag exists for this thread — surface ranked suggestions instead so
    // users don't always have to type/search. The chip area is hidden by
    // setSelectedProject the moment they pick one.
    renderProjectSuggestions();
    return;
  }
  const project = getProjectById(projectId);
  if (project) {
    console.info("[restore] Restored project via", restoredVia, ":", project.projectNumber || project.name);
    setSelectedProject(project, false);
    if (taggedByOther) {
      const projLabel = (project.projectNumber ? project.projectNumber + " — " : "") + project.name;
      setStatus("actionStatus", "info", "ℹ Auto-tagged to " + projLabel + " by " + taggedByOther + ". If wrong, click ✕ on the project chip to clear and pick another.");
    }
  }
}

// ─── PROJECT SUGGESTION ──────────────────────────────────────────────────────
// Ranks projects by likelihood of being "the project this email is about" using
// signals from the subject, the sender, the project number, and — now that each
// job carries its own directory — how many of that job's contacts are on the
// To/CC line and whether the email came from the job's designated PM contact.
// We *suggest* (never
// auto-apply) — accuracy matters more than saved clicks given multiple active
// projects per client. Tier-1 (existing thread tag) is handled separately by
// restoreProjectSelectionForCurrentEmail.
//
// TUNE: weights below were chosen so that "subject contains a unique acronym"
// or "subject contains 1 distinctive name token" easily clears the threshold,
// but "sender domain matches client" alone does not. Adjust after real-world
// testing if you find the chip suggesting too eagerly or not enough.
const SUGGESTION_WEIGHTS = {
  projectNumberInSubject: 10,
  perNameTokenInSubject:   2,
  acronymInSubject:        3,
  senderDomainMatchClient: 4,
  // Directory signals — the project directory lists who's on each job, so the
  // people on an email can point straight at a project. Scored in
  // directorySignalScore(). TUNE these against real mail; see the SCORING
  // POLICY note there for the "how many is 'lots'?" decision.
  // Set to 1 (not higher) because Setty's contacts often sit on several active
  // jobs at once — so one shared name on CC stays below SUGGESTION_MIN_SCORE
  // and can't surface a job alone; it takes 2+ contacts lining up.
  perDirectoryContactOnThread: 1, // each project contact found on the To/CC line
  senderIsDesignatedPm:        6, // FROM the job's designated PM (moderate: one PM often runs several jobs)
};
const SUGGESTION_MIN_SCORE = 2;
const SUGGESTION_MAX_RESULTS = 3;
// Learned sender→project signal (the same filed-log RPC the sweep uses) cached for
// the SYNCHRONOUS chips (suggestProjects). Loaded once per session by
// ensureSenderSignalCache(); empty until it lands, then read synchronously so each
// email you file makes the chips — not just the sweep — smarter about who files where.
let _senderSignalCache = new Map();
let _senderSignalPromise = null;
// Words to ignore when tokenizing project names and subjects — too generic to
// signal anything ("Project Renovation" matching "Renovation Project" should
// not count as a hit).
const SUGGESTION_STOPWORDS = new Set([
  "the","and","of","for","at","to","a","an","or","by","on","in","with",
  "re","fwd","fw","project","renovation","reno","new","update","updated",
  "phase","building","bldg","floor","fl","st","ave","road","rd",
]);
function suggestionTokenize(s) {
  return (s || "")
    .toLowerCase()
    .replace(/[^\w\s]/g, " ")
    .split(/\s+/)
    .filter(t => t && t.length >= 2 && !SUGGESTION_STOPWORDS.has(t));
}
// Build the set of acronyms that COULD appear in a subject for a given project
// name. For "Queens College ADA": {qc, ca, qca}. We generate every contiguous
// 2+ word slice's initials so "QC" matches even when the project has more words
// after "Queens College".
function suggestionAcronyms(name) {
  const words = (name || "").split(/\s+/).filter(Boolean);
  const out = new Set();
  for (let i = 0; i < words.length; i++) {
    for (let j = i + 2; j <= words.length; j++) {
      const acro = words.slice(i, j).map(w => w.charAt(0).toLowerCase()).join("");
      // Three letters minimum (was two): with every region's projects in the
      // pool, two-letter initials collide with ordinary subject words — "CA"
      // (construction administration), "SD", "PM" — and a lone acronym hit
      // clears SUGGESTION_MIN_SCORE by itself. Applies to the sweep too.
      if (acro.length >= 3 && acro.length <= 6 && /^[a-z]+$/.test(acro)) out.add(acro);
    }
  }
  return out;
}
// Directory-based signal for one project. Two facts about an email point hard
// at a job: how many of the job's OWN contacts are on the To/CC line, and
// whether the email is FROM the job's designated PM contact. Both are computed
// from data already in the cached project (directory[].email + the PM contact).
//
// We deliberately ignore our own firm's addresses — a Setty teammate is on
// every internal thread, so their presence tells us nothing about WHICH job.
//
// KNOWN LIMITATION: a contact who sits on many active jobs (e.g. a county
// facilities director) is less discriminating than one unique to a single job.
// A later refinement could down-weight a contact by how many projects they
// appear on (an inverse-frequency weight); for now every project contact on
// the thread counts equally. Returns the { points, reasons } shape the caller
// already accumulates.
const FIRM_EMAIL_DOMAIN = "@setty.com";
function directorySignalScore(project, participants, senderEmail) {
  const norm = e => (e || "").trim().toLowerCase();
  const isExternal = e => e && !e.endsWith(FIRM_EMAIL_DOMAIN);

  // This job's discriminating contacts: external directory people + the
  // designated PM, with our own firm's addresses filtered out.
  const contactEmails = new Set(
    [
      ...((project.directory || []).map(d => norm(d.email))),
      ...((project.projectContacts?.pm || []).map(c => norm(c.email))),
    ].filter(isExternal)
  );
  if (!contactEmails.size) return { points: 0, reasons: [] };

  // How many of them are on the To/CC line? (The sender is scored separately.)
  const onThread = new Set(
    (participants || [])
      .filter(p => p.label === "To" || p.label === "CC")
      .map(p => norm(p.emailAddress))
      .filter(Boolean)
  );
  let overlap = 0;
  for (const e of contactEmails) if (onThread.has(e)) overlap++;

  // Is the email FROM this job's designated PM contact?
  const pmEmails = new Set((project.projectContacts?.pm || []).map(c => norm(c.email)).filter(Boolean));
  const fromPm = pmEmails.has(norm(senderEmail));

  // ── SCORING POLICY ─────────────────────────────────────────────────────────
  // LINEAR: every project contact on the thread is worth
  // perDirectoryContactOnThread, so "lots of them" stack up. Tuned to Setty's
  // reality (contacts often span several active jobs): one lone contact scores
  // 1 — below SUGGESTION_MIN_SCORE, so it can't surface a job alone — while 2+
  // lining up clears the bar. "From the designated PM" is a moderate nudge (6)
  // that surfaces all of that PM's jobs for you to pick from, since one PM
  // often runs several. Re-tune the weights above if real mail says otherwise.
  let points = 0;
  const reasons = [];
  if (overlap > 0) {
    points += overlap * SUGGESTION_WEIGHTS.perDirectoryContactOnThread;
    reasons.push(overlap === 1 ? "1 project contact on thread"
                               : overlap + " project contacts on thread");
  }
  if (fromPm) {
    points += SUGGESTION_WEIGHTS.senderIsDesignatedPm;
    reasons.push("from project's PM contact");
  }
  return { points, reasons };
}
// ─── CALLER'S REGION (ranking preference) ────────────────────────────────────
// Which office's projects to favour in the chips. Explicit choice first (the
// small selector on the suggestion block, kept in localStorage), else the team
// on the caller's PMS role row, read once per session through
// my_pms_permissions (granted to authenticated; identity comes from the JWT).
// pms_caps_for takes an arbitrary email and is service_role only, so the add-in
// must never call it. my_pms_permissions does not return `team` today, so the
// auto region stays unknown until it does; the manual selector still works.
// Any failure (signed out, no role row, offline) leaves the region unknown and
// the ranking exactly as before. Never restricts what can be searched or filed.
const MY_REGION_KEY = "settyPms:myRegion";
let _myRegionAuto = null;
let _myRegionPromise = null;
function myRegion() {
  try {
    const v = (localStorage.getItem(MY_REGION_KEY) || "").trim().toUpperCase();
    if (v === "ANY") return null;
    if (v) return v;
  } catch {}
  return _myRegionAuto;
}
function setMyRegion(v) {
  try {
    const val = (v || "").trim().toUpperCase();
    if (val) localStorage.setItem(MY_REGION_KEY, val); else localStorage.removeItem(MY_REGION_KEY);
  } catch {}
}
function ensureMyRegion(onReady) {
  if (_myRegionPromise) return _myRegionPromise;
  _myRegionPromise = (async () => {
    try {
      // The RPC reads the caller from the session token, so wait for the
      // session to settle and don't send the anon key (it has no identity).
      await settyAuthReady;
      if (!window.settyAuth || _signedOutForSaves()) return;
      const res = await fetch(SUPABASE_URL + "/rest/v1/rpc/my_pms_permissions", {
        method: "POST", headers: { ...SB_HEADERS, "Content-Type": "application/json", "Prefer": "return=representation" },
        body: "{}",
      });
      if (!res.ok) return;
      let j = await res.json();
      if (Array.isArray(j)) j = j[0];   // a set-returning variant comes back as rows
      const team = j && typeof j === "object" && j.team ? String(j.team).trim().toUpperCase() : "";
      if (team) _myRegionAuto = team;
    } catch { /* unknown region: no preference applied */ }
  })();
  if (typeof onReady === "function") _myRegionPromise.then(onReady);
  return _myRegionPromise;
}
// Regions present in the loaded project list, for the selector.
function knownRegions() {
  return [...new Set([..._projectTeamById.values()].map(t => String(t || "").toUpperCase()).filter(Boolean))].sort();
}

function suggestProjects(subject, senderEmail, participants = emailParticipants) {
  const subj = (subject || "").toLowerCase();
  if (!subj && !senderEmail) return [];
  // Same tokenizer as the sweep: drops the generic AEC / agency words
  // ("hvac", "campus", "dasny") and bare short numbers that matched dates.
  const subjTokens = new Set(sweepTokenize(subj));
  // The caller's region (see myRegion). Text signals from OTHER regions'
  // projects are halved, so a lone name word or acronym from a job in another
  // office cannot clear SUGGESTION_MIN_SCORE on its own; the strong signals
  // (number, client, directory, PM, known sender) are untouched. A ranking
  // preference only — the project search box stays firm-wide.
  const region = myRegion();
  const senderDomain = (senderEmail || "").toLowerCase().split("@")[1] || "";
  const senderClient = senderDomain ? getClientByEmail(senderEmail) : null;
  // Outbound mail loses the sender-company signal — WE are the sender, so
  // getClientByEmail(sender) is null and the +4 never fired (7/31 diagnosis).
  // Recover it from the RECIPIENTS: on mail from a Setty address, each
  // external To/CC recipient's company scores the same way the sender's
  // company scores inbound. Measured over filed outbound mail: this covers
  // ~2,600 of 8,884; the learned-map-on-recipients variant added only 19 more,
  // so it deliberately stays company-match only.
  const recipientClientNames = new Set();
  if (isSettyInternalEmail(senderEmail)) {
    for (const pt of (participants || [])) {
      if (pt.label !== "To" && pt.label !== "CC") continue;
      const c = getClientByEmail(pt.emailAddress || "");
      if (c && c.name) recipientClientNames.add(c.name.toLowerCase().trim());
    }
  }

  const scored = [];
  for (const p of (allProjects || [])) {
    if (!p || p.archived) continue;
    if (!p.name && !p.projectNumber) continue;
    let score = 0;
    const reasons = [];

    // The sweep's matcher: the SAPX number with or without its .00 suffix, or
    // the prime's number. The old bare-digit-run compare never matched a
    // "SAPX256010.00"-form number, so this strongest signal was not firing
    // in the chips at all.
    if (subjectHasProjectId(subj, p)) {
      score += SUGGESTION_WEIGHTS.projectNumberInSubject;
      reasons.push("project # in subject");
    }

    let textPoints = 0;
    const projTokens = sweepTokenize(p.name || "");
    const tokenHits = projTokens.filter(t => subjTokens.has(t));
    if (tokenHits.length) {
      textPoints += tokenHits.length * SUGGESTION_WEIGHTS.perNameTokenInSubject;
      reasons.push(tokenHits.length + " name word" + (tokenHits.length > 1 ? "s" : "") + " match");
    }

    const acros = suggestionAcronyms(p.name || "");
    const acroHit = [...acros].some(a => subjTokens.has(a));
    if (acroHit) {
      textPoints += SUGGESTION_WEIGHTS.acronymInSubject;
      reasons.push("acronym match");
    }
    const team = projectTeamOf(p);
    if (textPoints && region && team && team !== region) {
      textPoints = textPoints / 2;
      reasons.push("other region (" + team + ")");
    }
    score += textPoints;

    if (senderClient && p) {
      const projClient = (p.prime || p.clientName || "").toLowerCase().trim();
      if (projClient && projClient === (senderClient.name || "").toLowerCase().trim()) {
        score += SUGGESTION_WEIGHTS.senderDomainMatchClient;
        reasons.push("sender's company");
      }
    } else if (recipientClientNames.size) {
      const projClient = (p.prime || p.clientName || "").toLowerCase().trim();
      if (projClient && recipientClientNames.has(projClient)) {
        score += SUGGESTION_WEIGHTS.senderDomainMatchClient;
        reasons.push("recipient's company");
      }
    }

    // Directory signals: project contacts on the To/CC line + sender = PM contact.
    const dirSignal = directorySignalScore(p, participants, senderEmail);
    if (dirSignal.points) {
      score += dirSignal.points;
      reasons.push(...dirSignal.reasons);
    }

    if (score >= SUGGESTION_MIN_SCORE) {
      scored.push({ project: p, score, reasons });
    }
  }

  // Fold in the LEARNED sender→project signal (same filed-log data the sweep uses,
  // cached on email open). Beyond boosting an existing subject match, mergeSenderSignal
  // ADDS a candidate for a project this sender reliably files to — so a known sender
  // surfaces the right job even when the subject names no project at all.
  const learned = _senderSignalCache.get((senderEmail || "").trim().toLowerCase());
  if (learned && learned.length) mergeSenderSignal(scored, learned);

  scored.sort((a, b) => b.score - a.score || (a.project.name || "").localeCompare(b.project.name || ""));
  return scored.slice(0, SUGGESTION_MAX_RESULTS);
}

// ─── EMAIL SWEEP (dry-run preview) ────────────────────────────────────────────
// Scans the user's recent mail and classifies each message with suggestProjects:
//   file   → confident single match (project # in subject, OR top score
//            >= SWEEP_AUTOFILE_MIN and beats the runner-up by SWEEP_AUTOFILE_MARGIN)
//   review → plausible but ambiguous (>= SUGGESTION_MIN_SCORE) → human queue
//   skip   → nothing matched
// PREVIEW WRITES NOTHING. It exists to calibrate the thresholds against real mail
// before auto-filing is enabled. Filing + the review queue come next once the
// numbers look right.
const SWEEP_PAGE_SIZE = 250;          // messages per Graph page — a lean $select keeps this well under the 504 ceiling
const SWEEP_TARGET_ACTIONABLE = 300;  // keep paging within one batch until this many file+review surface. Raised from 50 for backfill: each Run & file / Load more now walks far deeper before pausing (older/sparser mail hits the SWEEP_MAX_PAGES_PER_BATCH ceiling instead) — fewer clicks to get through a mailbox
const SWEEP_MAX_PAGES_PER_BATCH = 30; // safety cap: at most 30×250 = 7,500 messages scanned per Preview / Load-more press
const SWEEP_REVIEW_MIN  = 4;   // min name/acronym score to ENTER review (≥2 distinctive signals)

// Common AEC / institutional words that appear across many project names — too
// generic to identify a project alone (data-driven from the filed-email subjects).
const SWEEP_EXTRA_STOPWORDS = new Set([
  "nyc", "ny", "new", "york", "city", "state", "county", "public", "authority", "dormitory",
  "suny", "sucf", "ogs", "dasny", "sca", "cuny", "dcas", "ddc", "dsny", "nycha", "mta",
  "university", "college", "school", "schools", "campus", "hall", "building", "bldg", "center", "centre",
  "design", "services", "service", "engineering", "consulting", "construction", "architectural",
  "replacement", "replace", "upgrade", "upgrades", "improvements", "improvement",
  "rehabilitation", "rehab", "roof", "hvac", "mep", "electrical", "mechanical", "plumbing", "fire", "alarm",
  "study", "feasibility", "assessment", "survey", "report", "garage", "facility", "facilities",
  "department", "dept", "office", "task", "order",
]);
function sweepTokenize(s) {
  // Drop generic words AND short bare numbers ("23", "06") that coincidentally
  // match dates/counts; keep 3+ digit identifiers (280, 292, 578) and alphanumerics (9r).
  return suggestionTokenize(s)
    .filter((t) => !SWEEP_EXTRA_STOPWORDS.has(t))
    .filter((t) => !(/^\d+$/.test(t) && t.length < 3));
}

// Bulk/marketing/automated sender check — no-reply, alerts, ESP & bid/event domains.
function looksPromotional(addr) {
  const a = (addr || "").toLowerCase();
  const local = a.split("@")[0] || "";
  const domain = a.split("@")[1] || "";
  if (/(^|[._-])(no-?reply|do-?not-?reply|donotreply|noreply|newsletter|marketing|mailer|notifications?|alerts?|bounce|invitations?|projecttracker|tracker)([._-]|$)/.test(local)) return true;
  if (/(mailchimp|constantcontact|sendgrid|eventbrite|substack|hubspot|marketo|pardot|sparkpostmail|rsgsv|mcsv|cmail\d|bidnet|nyscr|proest|crewnetwork)/.test(domain)) return true;
  return false;
}

// Is a project ID present in the subject? The SAPX number (full or sans .00
// suffix) OR the client's prime number — both appear in ~7-9% of filed subjects
// and are the strongest possible signal. Guards against junk/short prime values.
function subjectHasProjectId(subjLower, p) {
  // Normalize separators so "2022.37-01" (prime) matches "2022.37.01" in a subject.
  const norm = (s) => s.replace(/[_\-\s]+/g, ".");
  const subjN = norm(subjLower);
  const ids = [];
  const sapx = String(p.projectNumber || "").trim().toLowerCase();
  if (sapx.length >= 5) { ids.push(sapx); ids.push(sapx.split(".")[0]); }
  const prime = String(p.primeProjectNumber || "").trim().toLowerCase();
  if (prime.length >= 5 && /\d/.test(prime)) ids.push(prime);
  return ids.some((id) => id && (subjLower.includes(id) || subjN.includes(norm(id))));
}

// Subject-only project matcher for the sweep. Ignores sender-domain / shared-
// contact signals (noise in a batch). Signals (data-driven from filed emails):
// project ID in subject (strong), DISTINCTIVE name words, acronym.
function sweepSuggest(subject) {
  const subj = (subject || "").toLowerCase();
  if (!subj) return [];
  const subjTokens = new Set(sweepTokenize(subj));
  const scored = [];
  for (const p of (allProjects || [])) {
    if (!p || p.archived || (!p.name && !p.projectNumber)) continue;
    let score = 0;
    const reasons = [];
    if (subjectHasProjectId(subj, p)) {
      score += SUGGESTION_WEIGHTS.projectNumberInSubject; // 10 — near-certain
      reasons.push("project # in subject");
    }
    const hits = sweepTokenize(p.name || "").filter((t) => subjTokens.has(t));
    if (hits.length) {
      score += hits.length * SUGGESTION_WEIGHTS.perNameTokenInSubject;
      reasons.push(hits.length + " name word" + (hits.length > 1 ? "s" : "") + " match");
    }
    if ([...suggestionAcronyms(p.name || "")].some((a) => subjTokens.has(a))) {
      score += SUGGESTION_WEIGHTS.acronymInSubject;
      reasons.push("acronym match");
    }
    if (score >= SUGGESTION_WEIGHTS.perNameTokenInSubject) scored.push({ project: p, score, reasons });
  }
  scored.sort((a, b) => b.score - a.score || (a.project.name || "").localeCompare(b.project.name || ""));
  return scored.slice(0, 3);
}

// To/CC list in the shape suggestProjects expects, from a Graph message.
function sweepParticipants(msg) {
  const out = [];
  for (const r of (msg.toRecipients || [])) {
    const a = r.emailAddress?.address; if (a) out.push({ label: "To", emailAddress: a });
  }
  for (const r of (msg.ccRecipients || [])) {
    const a = r.emailAddress?.address; if (a) out.push({ label: "CC", emailAddress: a });
  }
  return out;
}

// Outbound mail could barely be scored in the sweep: the learned sender map
// rightly excludes internal senders (they span too many jobs to discriminate)
// and the sweep is subject-only — so a sent email with no project # in the
// subject had NO signal at all and was always skipped (the 7/31 outbound
// blind spot). Recover the company signal from the RECIPIENTS, outbound mail
// only: a To/CC recipient whose company is a known client scores that
// client's projects the same +4 the sender's company would score inbound.
// Boost-or-add like mergeSenderSignal. classifySweep still auto-files ONLY on
// a project # in the subject, so a bare recipient-company match can at most
// enter the human review queue, never file by itself.
function applyRecipientClientSignal(candidates, msg) {
  const from = msg?.from?.emailAddress?.address || "";
  if (!isSettyInternalEmail(from)) return candidates;
  const clientNames = new Set();
  for (const pt of sweepParticipants(msg)) {
    const c = getClientByEmail(pt.emailAddress);
    if (c && c.name) clientNames.add(c.name.toLowerCase().trim());
  }
  if (!clientNames.size) return candidates;
  const have = new Map(candidates.map(c => [c.project.id, c]));
  for (const p of (allProjects || [])) {
    if (!p || p.archived || (!p.name && !p.projectNumber)) continue;
    const projClient = (p.prime || p.clientName || "").toLowerCase().trim();
    if (!projClient || !clientNames.has(projClient)) continue;
    const existing = have.get(p.id);
    if (existing) {
      existing.score += SUGGESTION_WEIGHTS.senderDomainMatchClient;
      existing.reasons.push("recipient's company");
    } else {
      candidates.push({ project: p, score: SUGGESTION_WEIGHTS.senderDomainMatchClient, reasons: ["recipient's company"] });
    }
  }
  candidates.sort((a, b) => b.score - a.score || (a.project.name || "").localeCompare(b.project.name || ""));
  return candidates;
}

// Confidence policy (tightened after live testing — auto-file must be near-certain):
//   auto-file ONLY when a project ID (SAPX or client prime #) is in the subject;
//   review only when the name/acronym score clears SWEEP_REVIEW_MIN (≥2 distinctive
//   signals); otherwise skip. A single coincidental word no longer files anything.
function classifySweep(candidates, filterId = null) {
  if (!candidates.length) return { action: "skip" };
  // Project-scoped run ("only this job"): decide solely about the chosen project.
  // Auto-file as much as possible for it — a project # in the subject is decisive;
  // otherwise file when it's a solid match (≥ review min) that no OTHER job outscores.
  // Queue anything plausible-but-uncertain as a maybe, and skip mail that clearly
  // belongs elsewhere (a different job's # in the subject, or no signal for this one).
  if (filterId) {
    const match = candidates.find((c) => c.project && c.project.id === filterId);
    if (!match) return { action: "skip" };                                   // no signal for this job
    const matchHasId = (match.reasons || []).some((r) => r.includes("project #"));
    if (matchHasId) return { action: "file", project: match.project, score: match.score, reasons: match.reasons };
    const otherHasId = candidates.some((c) => c !== match && (c.reasons || []).some((r) => r.includes("project #")));
    if (otherHasId) return { action: "skip" };                               // a DIFFERENT job's # is in the subject
    const best = Math.max(...candidates.map((c) => c.score));
    if (match.score >= SWEEP_REVIEW_MIN && match.score >= best) {             // solid, and nothing outscores it
      return { action: "file", project: match.project, score: match.score, reasons: match.reasons };
    }
    return { action: "review", candidates: [match, ...candidates.filter((c) => c !== match).slice(0, 2)] };
  }
  const top = candidates[0];
  const hasId = (top.reasons || []).some((r) => r.includes("project #"));
  if (hasId) return { action: "file", project: top.project, score: top.score, reasons: top.reasons };
  if (top.score >= SWEEP_REVIEW_MIN) return { action: "review", candidates: candidates.slice(0, 3) };
  return { action: "skip" };
}

// msg_ids already in the email log, so the preview ignores already-filed mail.
async function sweepLoadFiledIds() {
  // PostgREST caps every response at 1000 rows, so a plain ?select=msg_id only ever
  // returned the first 1000 of however many are filed — the rest looked "never filed"
  // and got re-processed (and re-saved, only to be rejected by the unique index) on
  // every run. Page through ALL rows so the dedup set is complete.
  const ids = new Set();
  try {
    const PAGE = 1000;
    for (let offset = 0; offset < 500000; offset += PAGE) {
      // order= gives Postgres a stable row order across pages. Without it,
      // page boundaries can shift under concurrent inserts (the sweep itself
      // inserts rows) and msg_ids silently fall between pages → dedup misses.
      const res = await fetchWithRetry(
        SUPABASE_URL + "/rest/v1/" + PROJECT_EMAILS_TABLE + "?select=msg_id&order=record_id.asc&limit=" + PAGE + "&offset=" + offset,
        { headers: SB_HEADERS }, { label: "sb sweep filed ids" });
      if (!res.ok) break;
      const rows = await res.json();
      for (const r of (rows || [])) if (r.msg_id) ids.add(r.msg_id);
      if (!rows || rows.length < PAGE) break;   // last page reached
    }
  } catch { /* return whatever we gathered */ }
  return ids;
}

// conversation_id -> projectId for threads that already have a filed email, so a
// thread tied to a job auto-files the rest instead of re-surfacing each message.
// Only UNAMBIGUOUS threads (filed to exactly one project) auto-file; a thread
// split across projects is left for normal per-message classification.
async function sweepLoadConvoProjectMap() {
  try {
    const byConv = new Map();
    const PAGE = 1000;                          // page past the 1000-row PostgREST cap
    for (let offset = 0; offset < 500000; offset += PAGE) {
      // Same stable-order rule as sweepLoadFiledIds.
      const res = await fetchWithRetry(
        SUPABASE_URL + "/rest/v1/" + PROJECT_EMAILS_TABLE + "?select=conversation_id,project_id&conversation_id=not.is.null&order=record_id.asc&limit=" + PAGE + "&offset=" + offset,
        { headers: SB_HEADERS }, { label: "sb sweep convo map" });
      if (!res.ok) break;
      const rows = await res.json();
      for (const r of (rows || [])) {
        const c = r.conversation_id;
        if (!c || !r.project_id) continue;
        if (!byConv.has(c)) byConv.set(c, new Set());
        byConv.get(c).add(r.project_id);
      }
      if (!rows || rows.length < PAGE) break;    // last page reached
    }
    const map = new Map();
    for (const [c, set] of byConv) if (set.size === 1) map.set(c, [...set][0]);
    return map;
  } catch { return new Map(); }
}

// Learned sender→project signal from the filed log (RPC sender_project_signals).
// Self-improving: as more emails get filed, more senders become project-specific.
// Fetched once per sweep. Returns Map(lower-address -> [{projectId, n, projects}]).
async function sweepLoadSenderMap() {
  // sender_project_signals RETURNS TABLE, so its RPC response is capped at 1000
  // rows just like a plain table read. The result is one row per sender→project
  // signal; that count climbs as the email backfill adds external senders (ceiling
  // ≈ 2× distinct external senders), so page past the cap instead of trusting one
  // call. PostgREST applies limit/offset/order to a table-valued function's result;
  // the explicit order on a stable key keeps successive pages disjoint.
  const map = new Map();
  try {
    const PAGE = 1000;
    for (let offset = 0; offset < 500000; offset += PAGE) {
      const res = await fetchWithRetry(
        SUPABASE_URL + "/rest/v1/rpc/sender_project_signals?limit=" + PAGE + "&offset=" + offset +
          "&order=from_address.asc,project_id.asc",
        { method: "POST", headers: { ...SB_HEADERS, "Content-Type": "application/json" }, body: "{}" },
        { label: "sb sender signals" });
      if (!res.ok) break;
      const rows = await res.json();
      for (const r of (rows || [])) {
        const addr = (r.from_address || "").toLowerCase();
        if (!addr) continue;
        if (!map.has(addr)) map.set(addr, []);
        map.get(addr).push({ projectId: r.project_id, n: r.n, projects: r.projects });
      }
      if (!rows || rows.length < PAGE) break;   // last page reached
    }
  } catch { /* return whatever we gathered */ }
  return map;
}

// Merge the learned sender signal into a message's subject candidates. A sender
// who historically files to ONE project is strong evidence (even with no subject
// match); two projects is moderate. This is what lets sender-only emails (no
// project name in the subject) still surface for review.
function mergeSenderSignal(candidates, senderProjects) {
  if (!senderProjects || !senderProjects.length) return candidates;
  const byId = new Map(candidates.map((c) => [c.project.id, c]));
  for (const sp of senderProjects) {
    const proj = (allProjects || []).find((p) => p && p.id === sp.projectId);
    if (!proj) continue;
    const boost = sp.projects === 1 ? 8 : 4;
    if (byId.has(sp.projectId)) {
      const c = byId.get(sp.projectId);
      c.score += boost;
      if (!c.reasons.includes("known sender")) c.reasons.push("known sender");
    } else {
      const c = { project: proj, score: boost, reasons: ["known sender"] };
      byId.set(sp.projectId, c);
      candidates.push(c);
    }
  }
  candidates.sort((a, b) => b.score - a.score);
  return candidates;
}

// Load the learned sender→project map ONCE per session and cache it for the
// synchronous chips (suggestProjects). Reuses the sweep's loader. onReady fires
// only on the initial load so the chips can re-rank the moment the signal arrives;
// after that every email reads _senderSignalCache synchronously. Refreshes on
// taskpane reload (so a session's new filings show up next time the pane opens).
function ensureSenderSignalCache(onReady) {
  if (_senderSignalPromise) return _senderSignalPromise;
  _senderSignalPromise = (async () => {
    try { _senderSignalCache = await sweepLoadSenderMap(); }
    catch { _senderSignalCache = new Map(); }
  })();
  if (typeof onReady === "function") _senderSignalPromise.then(onReady);
  return _senderSignalPromise;
}

async function sweepRecentMail() {
  const btn = document.getElementById("sweepRunBtn");
  const statusEl = document.getElementById("sweepStatus");
  const resultsEl = document.getElementById("sweepResults");
  if (!allProjects || !allProjects.length) {
    if (statusEl) statusEl.textContent = "Projects still loading — try again in a moment.";
    return;
  }
  if (btn) btn.disabled = true;
  if (statusEl) statusEl.textContent = "⏳ Scanning " + sweepResolveMailbox().label + " (all folders)…";
  if (resultsEl) resultsEl.innerHTML = "";
  try {
    const r = await sweepResolveScan(true); // fresh batch; paginates to ~target actionable across all folders
    if (statusEl) {
      statusEl.textContent =
        "Scanned " + _sweepTotals.scanned + " in " + _sweepSource.label +
        " · would auto-file " + r.file.length + " · review " + r.review.length +
        " · skip " + _sweepTotals.skip + " · already filed " + _sweepTotals.alreadyFiled +
        (_sweepCursor ? " · more await Run & file" : " · end of mailbox") +
        "  — preview only, nothing saved.";
    }
    const grp = (t) => '<div style="font-weight:600;margin:8px 0 4px;">' + t + "</div>";
    const meta = (t) => '<span style="color:#888;">' + t + "</span>";
    const num = (t) => t ? ' <span style="color:#888;font-family:Consolas,monospace;font-size:11px;">' + sweepEsc(t) + "</span>" : "";
    const rowCss = 'style="padding:4px 0;border-top:1px solid #eee;font-size:12px;"';
    const lines = [];
    if (r.file.length) {
      lines.push(grp("✅ Would auto-file (" + r.file.length + ")"));
      for (const e of r.file) {
        lines.push("<div " + rowCss + "><b>" + sweepEsc(e.project.name || e.project.projectNumber) +
          "</b>" + num(e.project.name ? e.project.projectNumber : "") + " — " + sweepEsc(e.subject) + "<br>" +
          meta(sweepEsc(e.from) + " · " + sweepEsc((e.date || "").slice(0, 10)) + " · score " + e.score) + "</div>");
      }
    }
    if (r.review.length) {
      lines.push(grp("🟡 Needs review (" + r.review.length + ")"));
      for (const e of r.review) {
        const opts = (e.candidates || [])
          .map((c) => sweepEsc(c.project.name || c.project.projectNumber) + " (" + c.score + ")").join(" · ");
        lines.push("<div " + rowCss + ">" + sweepEsc(e.subject) + "<br>" +
          meta(sweepEsc(e.from) + " · " + sweepEsc((e.date || "").slice(0, 10)) + " → " + opts) + "</div>");
      }
    }
    if (resultsEl) resultsEl.innerHTML = lines.join("") || meta("No new emails matched a project — try Load more or a different mailbox.");
  } catch (e) {
    if (statusEl) statusEl.textContent = "✗ " + humanizeError(e);
  } finally {
    if (btn) btn.disabled = false;
    // Preview is stateless: it advanced the shared cursor without filing
    // anything, so a leftover "Load more" would resume PAST the previewed
    // pages and their unfiled matches would be silently skipped. Reset the
    // cursor so the next Run & file starts from the top.
    _sweepCursor = null;
    updateSweepMoreBtn();
  }
}

function renderSweepResults(scanned, b) {
  const statusEl = document.getElementById("sweepStatus");
  const resultsEl = document.getElementById("sweepResults");
  if (statusEl) {
    statusEl.textContent =
      "Scanned " + scanned + " · would auto-file " + b.file.length +
      " · review " + b.review.length + " · skip " + b.skip +
      " · already filed " + b.alreadyFiled + "  — preview only, nothing saved.";
  }
  if (!resultsEl) return;
  const esc = (s) => String(s == null ? "" : s)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const grp = (t) => '<div style="font-weight:600;margin:8px 0 4px;">' + t + "</div>";
  const meta = (t) => '<span style="color:#888;">' + t + "</span>";
  const rowCss = 'style="padding:4px 0;border-top:1px solid #eee;font-size:12px;"';
  const out = [];
  if (b.file.length) {
    out.push(grp("✅ Would auto-file (" + b.file.length + ")"));
    for (const e of b.file) {
      out.push("<div " + rowCss + "><b>" + esc(e.project.projectNumber || e.project.name) + "</b> — " +
        esc(e.subject) + "<br>" + meta(esc(e.from) + " · " + esc(e.date) + " · score " + e.score +
        " (" + esc((e.reasons || []).join(", ")) + ")") + "</div>");
    }
  }
  if (b.review.length) {
    out.push(grp("🟡 Needs review (" + b.review.length + ")"));
    for (const e of b.review) {
      const opts = (e.candidates || [])
        .map((c) => esc(c.project.projectNumber || c.project.name) + " (" + c.score + ")").join(" · ");
      out.push("<div " + rowCss + ">" + esc(e.subject) + "<br>" +
        meta(esc(e.from) + " · " + esc(e.date) + " → " + opts) + "</div>");
    }
  }
  resultsEl.innerHTML = out.join("") || meta("No new emails matched a project.");
}

// ─── EMAIL SWEEP v2: actual filing + review queue ─────────────────────────────
// "Run & file" auto-files the confident bucket and queues ambiguous ones for a
// one-click human confirm. Filing reuses the per-email recipe from
// _doSaveToProjectRecordOnly (getToken → fetch body → compressHtmlAddin) and ALSO
// stores stripped body_text so swept mail is full-text searchable immediately
// (the manual flow leaves body_text empty — that was the backfill root cause).
let _sweepReview = []; // ambiguous items awaiting confirm after a Run & file
const sweepEsc = (s) => String(s == null ? "" : s)
  .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

// ── Review-queue persistence ─────────────────────────────────────────────────
// A pane reload (unpin, Outlook restart, WebView recycle) used to silently
// discard the whole triage queue after a big Run-to-end. The queue is now
// mirrored to localStorage, keyed per target mailbox, as SLIM rows carrying
// only what renderSweepReviewQueue + sweepFileItems actually use. All storage
// access is try/catch'd — if localStorage is unavailable/full we degrade
// silently to the old in-memory-only behavior.
const SWEEP_REVIEW_STORE_PREFIX = "pms_sweep_review::";
const SWEEP_REVIEW_STORE_MAX = 500; // cap stored rows so one giant run can't blow the quota
let _sweepReviewStoreKey = null;    // key for the CURRENT queue's mailbox; null until a run/restore sets it

// "/me" runs share one bucket ("self"); a colleague's mailbox gets its own.
function sweepReviewKeyFor(mb) {
  return SWEEP_REVIEW_STORE_PREFIX +
    (mb && mb.shared ? String(mb.label || "").trim().toLowerCase() : "self");
}
// Slim a review item to the fields render + filing use — drop anything bulky
// and normalize the transient "filing" spinner state back to actionable.
function sweepSlimReviewItem(e) {
  return {
    gid: e.gid, convId: e.convId || "", msgId: e.msgId,
    subject: e.subject, from: e.from, fromAddress: e.fromAddress || "",
    to: e.to || "", cc: e.cc || "", date: e.date || "",
    hasAttachments: !!e.hasAttachments,
    _src: e._src ? { base: e._src.base, shared: !!e._src.shared } : null,
    candidates: (e.candidates || []).filter((c) => c && c.project).map((c) => ({
      score: c.score,
      project: { id: c.project.id, name: c.project.name || "", projectNumber: c.project.projectNumber || "" },
    })),
    _filedTo: (e._filedTo || []).map((f) => ({ id: f.id, name: f.name })),
    _done: e._done === "filing" ? null : (e._done || null),
  };
}
// Write-through mirror of _sweepReview. Called after every queue change (the
// tail of renderSweepReviewQueue — every mutation path re-renders). Clears the
// key once nothing is left to triage.
function sweepPersistReview() {
  if (!_sweepReviewStoreKey) return;
  try {
    const rows = _sweepReview
      .filter((e) => e && e._done !== "skip")
      .slice(0, SWEEP_REVIEW_STORE_MAX)
      .map(sweepSlimReviewItem);
    const pending = rows.filter((e) => !e._done && !(e._filedTo && e._filedTo.length)).length;
    if (!pending) { localStorage.removeItem(_sweepReviewStoreKey); return; }
    localStorage.setItem(_sweepReviewStoreKey, JSON.stringify({ v: 1, savedAt: new Date().toISOString(), rows }));
  } catch (err) { /* storage unavailable/full — stay in-memory only */ }
}
// Pane-load check: if a stored queue with pending items exists, offer a resume
// banner in the sweep block. Empty/unparseable leftovers are tidied up here.
function sweepCheckStoredReview() {
  const banner = document.getElementById("sweepResumeBanner");
  if (!banner) return;
  let key = null, rows = null;
  try {
    const keys = [];
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (k && k.indexOf(SWEEP_REVIEW_STORE_PREFIX) === 0) keys.push(k);
    }
    for (const k of keys) {
      let parsed = null;
      try { parsed = JSON.parse(localStorage.getItem(k) || ""); } catch (_) {}
      const r = parsed && Array.isArray(parsed.rows) ? parsed.rows : null;
      const pending = r ? r.filter((e) => e && !e._done && !(e._filedTo && e._filedTo.length)).length : 0;
      if (!pending) { try { localStorage.removeItem(k); } catch (_) {} continue; } // stale leftover — tidy
      if (!key) { key = k; rows = r; } // first mailbox with pending items wins
    }
  } catch (err) { return; } // storage unavailable — no banner
  if (!key) { banner.style.display = "none"; return; }
  const pending = rows.filter((e) => e && !e._done && !(e._filedTo && e._filedTo.length)).length;
  const mbTag = key.slice(SWEEP_REVIEW_STORE_PREFIX.length);
  const whose = mbTag === "self" ? "your last sweep" : "your last sweep of " + sweepEsc(mbTag);
  banner.innerHTML =
    "📋 Resume review — <b>" + pending + "</b> email" + (pending === 1 ? "" : "s") +
    " from " + whose + " await" + (pending === 1 ? "s" : "") + " triage " +
    '<button type="button" id="sweepResumeBtn" class="watchlist-refresh" style="margin-left:4px;">Resume</button> ' +
    '<button type="button" id="sweepResumeDiscard" class="watchlist-refresh" title="Forget the saved queue — emails already filed stay safe">Discard</button>';
  banner.style.display = "";
  const resume = document.getElementById("sweepResumeBtn");
  if (resume) resume.onclick = () => {
    if (_sweepAutoRunning) return; // never swap the queue out from under a live run
    _sweepReviewStoreKey = key;
    // _restored marks rows whose emails may have moved/been deleted since the
    // sweep — sweepConfirmReview drops them (instead of endless retries) if
    // filing keeps failing.
    _sweepReview = rows.map((e) => ({ ...e, _done: e._done === "filing" ? null : (e._done || null), _restored: true }));
    banner.style.display = "none";
    const s = document.getElementById("sweepStatus");
    if (s) s.textContent = "📋 Restored " + pending + " review item" + (pending === 1 ? "" : "s") + " from your last sweep.";
    renderSweepReviewQueue();
  };
  const discard = document.getElementById("sweepResumeDiscard");
  if (discard) discard.onclick = () => {
    try { localStorage.removeItem(key); } catch (_) {}
    banner.style.display = "none";
  };
}

// ── Mailbox source resolution ────────────────────────────────────────────────
// Empty field (or your own address) → "/me"; a colleague's address → "/users/{addr}"
// so the same scan code can target a departed PM's shared mailbox.
function sweepResolveMailbox() {
  // Restored 2026-06-24. Blank (or "me") → scan your own mailbox via /me.
  // A colleague's address → scan THEIR mailbox via /users/{addr}; shared:true makes
  // sweepResolveScan + sweepFileItems route a Mail.Read.Shared token (not /me's).
  // Needed because the per-item "open their mailbox and file manually" path is
  // blocked by Outlook's "add-in unavailable on shared items" rule.
  const raw = (document.getElementById("sweepMailbox")?.value || "").trim();
  if (!raw || raw.toLowerCase() === "me") {
    return { base: "/me", shared: false, label: "your mailbox" };
  }
  return { base: "/users/" + encodeURIComponent(raw), shared: true, label: raw };
}
// Resolve the optional "only this project" box to a single project {id,label}, or
// null for a whole-mailbox sweep. Exact project number wins; otherwise the first
// number/name substring match. The resolved label is echoed in the scan status so
// a wrong guess is obvious before much is filed.
function sweepResolveProjectFilter() {
  const raw = (document.getElementById("sweepProject")?.value || "").trim().toLowerCase();
  if (!raw) return null;
  const live = (allProjects || []).filter((p) => p && !p.archived && (p.name || p.projectNumber));
  const exact = live.find((p) => (p.projectNumber || "").toLowerCase() === raw);
  const hit = exact || live.find((p) =>
    (p.projectNumber || "").toLowerCase().includes(raw) || (p.name || "").toLowerCase().includes(raw));
  return hit ? { id: hit.id, label: ((hit.projectNumber ? hit.projectNumber + " " : "") + (hit.name || "")).trim() } : null;
}
// Module-level scan source + cursor, shared across Preview / Run & file / Load more.
// _sweepSource carries the messages-collection base ("/me" or "/users/{addr}") and
// the token (a Mail.Read.Shared token for a colleague's mailbox); _sweepCursor is
// the @odata.nextLink for the next batch (null = start fresh or mailbox exhausted).
let _sweepSource = { base: "/me", token: null, label: "your mailbox", shared: false };
let _sweepCursor = null;
let _sweepTotals = { scanned: 0, skip: 0, alreadyFiled: 0, filed: 0 };
// Project-scope filter for the current run: {id,label} when the user typed a job in
// the sweep's "only this project" box, else null (whole-mailbox sweep). Resolved on
// reset, read by sweepScanBatch to file/queue ONLY that job and skip the rest.
let _sweepProjectFilter = null;
// Conversation-level dedup for the current run: convId -> projectId (the thread is
// tied to a job) or "review" (already queued once this run). Reset each fresh run
// so a thread is surfaced/auto-filed ONCE, not per-message. Persists across
// Load-more batches so a long thread doesn't re-appear page after page.
let _sweepConvoSeen = new Map();
// Auto-run ("Run to end") state: _sweepAutoRunning guards against a double start;
// _sweepAutoStop is set by the Stop button and checked between pages and batches.
let _sweepAutoRunning = false;
let _sweepAutoStop = false;
// Dedup datasets (filed msg_ids, thread→project map, sender signal), loaded ONCE
// per run instead of at the start of every batch. The per-batch reload was both
// slow (each set is N/1000 sequential paged requests — hundreds of round trips
// on a deep Run-to-end) and racy (the sweep's own inserts shift page boundaries
// mid-run). sweepFileItems keeps the in-memory sets current as it files.
let _sweepDedup = null;

// Resolve mailbox + token + cursor, then scan one batch. reset=true starts a new
// run from the chosen mailbox; reset=false continues the saved cursor (Load more).
async function sweepResolveScan(reset) {
  if (reset) {
    const mb = sweepResolveMailbox();
    _sweepSource = { base: mb.base, label: mb.label, shared: mb.shared, token: null };
    _sweepCursor = null;
    _sweepTotals = { scanned: 0, skip: 0, alreadyFiled: 0, filed: 0 };
    _sweepConvoSeen = new Map();
    _sweepProjectFilter = sweepResolveProjectFilter(); // null = whole mailbox; else {id,label}
    _sweepDedup = null; // fresh run → fresh dedup snapshot
  }
  if (!_sweepDedup) {
    const [filed, senderMap, convoMap] = await Promise.all([
      sweepLoadFiledIds(), sweepLoadSenderMap(), sweepLoadConvoProjectMap(),
    ]);
    _sweepDedup = { filed, senderMap, convoMap };
  }
  // Refresh the token at the start of EVERY batch (incl. Load more) so a long
  // backfill never carries a stale token into graphFetch's 401 path — which would
  // otherwise retry a shared-mailbox call with the wrong (own-mailbox) token.
  _sweepSource.token = _sweepSource.shared ? await getSharedMailToken() : await getToken();
  const batch = await sweepScanBatch({ base: _sweepSource.base, token: _sweepSource.token, cursor: _sweepCursor });
  _sweepCursor = batch.nextLink; // null once the mailbox is fully walked
  _sweepTotals.scanned += batch.scanned;
  _sweepTotals.skip += batch.skip;
  _sweepTotals.alreadyFiled += batch.alreadyFiled;
  return batch;
}
// Fetch + classify mail into rich items carrying the Graph id + conversationId
// needed to file later. Writes nothing. Paginates within the batch — following
// @odata.nextLink verbatim, per Graph's paging rules — until enough actionable
// items surface (so skipped / already-filed messages no longer cap the run), the
// mailbox is exhausted, or the per-batch page cap is hit. Scans ALL folders
// (incl. Sent): no Focused filter, since a backfill wants the whole mailbox.
async function sweepScanBatch({ base, token, cursor }) {
  // Run-scoped dedup snapshot — loaded once in sweepResolveScan, kept current
  // by sweepFileItems as emails file. (Was reloaded here every batch.)
  const { filed, senderMap, convoMap } = _sweepDedup || { filed: new Set(), senderMap: new Map(), convoMap: new Map() };
  const filterId = _sweepProjectFilter?.id || null; // scoped run → only file/queue this one job
  const out = { scanned: 0, file: [], review: [], skip: 0, alreadyFiled: 0, nextLink: null };
  // First page builds the query; later pages follow the (base-stripped) nextLink.
  let path = cursor || (base + "/messages?$top=" + SWEEP_PAGE_SIZE +
    "&$select=id,internetMessageId,inferenceClassification,conversationId,subject,from,toRecipients,ccRecipients,receivedDateTime,hasAttachments" +
    "&$orderby=receivedDateTime%20desc");
  for (let page = 0; page < SWEEP_MAX_PAGES_PER_BATCH; page++) {
    const data = await graphFetch("GET", path, null, token);
    for (const m of (data?.value || [])) {
      out.scanned++;
      const sender = m.from?.emailAddress?.address || "";
      if (looksPromotional(sender)) { out.skip++; continue; } // newsletters / marketing
      const mid = m.internetMessageId || "";
      // No internetMessageId = a draft (the sweep walks ALL folders). These
      // could never be filed properly: saveProjectEmailRow no-ops without a
      // msgId, yet the item was still counted "filed" and re-appended a slim
      // inline rec to the project row on EVERY run (unbounded drift). Skip.
      if (!mid) { out.skip++; continue; }
      if (filed.has(mid)) { out.alreadyFiled++; continue; }
      const item = {
        gid: m.id, convId: m.conversationId || "", msgId: mid,
        subject: m.subject || "(no subject)",
        from: m.from?.emailAddress?.name || sender, fromAddress: sender,
        to: (m.toRecipients || []).map((r) => r.emailAddress?.address).filter(Boolean).join(", "),
        cc: (m.ccRecipients || []).map((r) => r.emailAddress?.address).filter(Boolean).join(", "),
        date: m.receivedDateTime || "", hasAttachments: !!m.hasAttachments,
      };
      // Conversation-level dedup — one decision per thread, not per message. If the
      // thread is already tied to a job (filed in a past run, or auto-filed earlier
      // this run), file the rest of it there instead of surfacing each message. If
      // it's already queued for review this run, skip the extras so it doesn't pop
      // up over and over.
      if (item.convId) {
        const seen = _sweepConvoSeen.get(item.convId);
        const tiedProj = convoMap.get(item.convId) || (seen && seen !== "review" ? seen : null);
        if (tiedProj) {
          if (filterId && tiedProj !== filterId) { out.skip++; continue; } // scoped run: another job's thread
          const proj = (allProjects || []).find((p) => p && p.id === tiedProj);
          if (proj) {
            _sweepConvoSeen.set(item.convId, tiedProj);
            out.file.push({ ...item, project: proj, score: 99, reasons: ["same thread already filed to this job"] });
            continue;
          }
        }
        if (seen === "review") { out.alreadyFiled++; continue; } // thread already queued once this run
      }
      const verdict = classifySweep(
        applyRecipientClientSignal(mergeSenderSignal(sweepSuggest(m.subject || ""), senderMap.get(sender.toLowerCase())), m),
        filterId);
      if (verdict.action === "skip") { out.skip++; continue; }
      if (verdict.action === "file") {
        if (item.convId) _sweepConvoSeen.set(item.convId, verdict.project.id);
        out.file.push({ ...item, project: verdict.project, score: verdict.score, reasons: verdict.reasons });
      } else {
        if (item.convId) _sweepConvoSeen.set(item.convId, "review");
        out.review.push({ ...item, candidates: verdict.candidates });
      }
    }
    // Live progress so a deep scan doesn't look frozen — refreshes once per page (~250 msgs).
    const _se = document.getElementById("sweepStatus");
    const _scope = _sweepProjectFilter ? " · only " + _sweepProjectFilter.label : "";
    if (_se) _se.textContent = "⏳ Reading mailbox" + _scope + "… " + out.scanned + " scanned · " +
      out.file.length + " to file · " + out.review.length + " to review…";
    const next = data?.["@odata.nextLink"] || null;
    out.nextLink = next ? next.replace("https://graph.microsoft.com/v1.0", "") : null;
    if (!out.nextLink) break;                                                  // mailbox fully walked
    if (_sweepAutoStop) break;                                                 // user hit Stop — cursor preserved so they can resume
    if (out.file.length + out.review.length >= SWEEP_TARGET_ACTIONABLE) break; // enough to act on this batch
    path = out.nextLink;
  }
  return out;
}

// Strip HTML to plain text for searchable body_text (mirrors the server side).
function stripHtmlToText(html) {
  return (html || "")
    .replace(new RegExp("<script[^>]*>[^]*?</script>", "gi"), " ")
    .replace(new RegExp("<style[^>]*>[^]*?</style>", "gi"), " ")
    .replace(new RegExp("<br[^>]*>", "gi"), "\n")
    .replace(new RegExp("</(p|div|tr|li|h[1-6])>", "gi"), "\n")
    .replace(new RegExp("<[^>]+>", "g"), " ")
    .replace(/&nbsp;/gi, " ").replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<").replace(/&gt;/gi, ">")
    .replace(/&#39;/gi, "'").replace(/&apos;/gi, "'").replace(/&quot;/gi, '"')
    .replace(/ +/g, " ").replace(/\n +/g, "\n").trim();
}

// File sweep items to item.projectId: writes the pms_project_emails row (with
// stripped body_text). {filed, failed}.
async function sweepFileItems(items, opts = {}) {
  if (!items.length) return { filed: 0, failed: 0 };
  // Read bodies from whatever mailbox each item was SCANNED from (it._src,
  // snapshotted by sweepRunAndFile) — not whatever the mailbox box says now.
  // Review items can be confirmed long after the run, after the user has
  // changed the box; filing them against the current source 404'd the body
  // fetch and silently saved empty-body records. Tokens are acquired lazily
  // per scope (own vs shared) and cached for the call.
  let _ownTok = null, _sharedTok = null;
  const tokenFor = async (shared) => shared
    ? (_sharedTok || (_sharedTok = await getSharedMailToken()))
    : (_ownTok || (_ownTok = await getToken()));
  let filed = 0, failed = 0;
  let done = 0;
  for (const it of items) {
    // Honor Stop mid-filing (opts.honorStop — set by the run flows, NOT by
    // review-confirm, where a stale flag from a previously stopped run would
    // abort a single-item file). Unfiled remainder is safe: dedup lets the
    // next full run pick these emails up again.
    if (opts.honorStop && _sweepAutoStop) break;
    done++;
    const _fe = document.getElementById("sweepStatus");
    if (_fe) _fe.textContent = "⏳ Filing email " + done + " of " + items.length + "… (" + filed + " saved)";
    try {
      const src = it._src || _sweepSource || { base: "/me", shared: false };
      const base = src.base || "/me";
      const token = await tokenFor(!!src.shared);
      let bodyHtml = "";
      try {
        const d = await graphFetch("GET", base + "/messages/" + it.gid + "?$select=body", null, token);
        bodyHtml = d?.body?.content || "";
        // Restore inline photos: resolve cid: refs to data: URIs so they render
        // in the PMS email log (the single-email path did this; bulk filing did not).
        if (bodyHtml && /src\s*=\s*["']cid:/i.test(bodyHtml)) {
          const imgs = await getInlineImagesForMessageId(base, it.gid, token);
          bodyHtml = await embedInlineImagesFromMap(bodyHtml, imgs);
        }
      } catch (_) { /* body fetch is best-effort */ }
      const rec = {
        id: uid(), msgId: it.msgId,
        subject: it.subject, from: it.from, fromAddress: it.fromAddress,
        to: it.to, cc: it.cc, date: it.date,
        bodyText: bodyHtml ? stripHtmlToText(bodyHtml) : "",
        bodyHtmlCompressed: bodyHtml ? compressHtmlAddin(bodyHtml) : "",
        bodyHtmlSize: bodyHtml.length,
        hasAttachments: it.hasAttachments,
        attachmentNames: it.hasAttachments ? await attachmentNamesForMessageId(base, it.gid, token) : [],
        spFolderUrl: "", links: [],
        savedAt: new Date().toISOString(), savedBy: _getCurrentUserEmail() || "",
        savedToSharePoint: false,
      };
      await saveProjectEmailRow(it.projectId, rec, false, it.convId || null);
      filed++;
      // Keep the run-scoped dedup snapshot current (it's no longer reloaded per
      // batch): mark the msg filed, and keep the thread map honest — filing the
      // same thread to a SECOND project makes it ambiguous, so drop it.
      if (_sweepDedup) {
        if (it.msgId) _sweepDedup.filed.add(it.msgId);
        if (it.convId) {
          const existing = _sweepDedup.convoMap.get(it.convId);
          if (existing && existing !== it.projectId) _sweepDedup.convoMap.delete(it.convId);
          else _sweepDedup.convoMap.set(it.convId, it.projectId);
        }
      }
    } catch (e) {
      console.warn("sweep file failed:", e);
      failed++;
    }
  }
  return { filed, failed };
}

// RUN & FILE — auto-file the confident bucket, queue the ambiguous ones.
async function sweepRunAndFile(reset = true) {
  const btn = document.getElementById("sweepFileBtn");
  const moreBtn = document.getElementById("sweepMoreBtn");
  const statusEl = document.getElementById("sweepStatus");
  if (!allProjects || !allProjects.length) { if (statusEl) statusEl.textContent = "Projects still loading…"; return { ok: false }; }
  // Standalone "Run & file" (not inside a Run-to-end): show Stop so a long scan can be
  // halted — the scan loop already checks _sweepAutoStop between pages.
  const standalone = !_sweepAutoRunning;
  if (standalone) { _sweepAutoStop = false; _setSweepAutoUI(true); }
  if (btn) btn.disabled = true;
  if (moreBtn) moreBtn.disabled = true;
  if (statusEl) statusEl.textContent = reset ? "⏳ Scanning and filing confident matches…" : "⏳ Loading the next batch…";
  try {
    if (reset) {
      _sweepReview = [];
      // Fresh run: point the persisted mirror at THIS run's mailbox and retire
      // any resume offer — the new run supersedes the stored queue.
      _sweepReviewStoreKey = sweepReviewKeyFor(sweepResolveMailbox());
      const banner = document.getElementById("sweepResumeBanner");
      if (banner) banner.style.display = "none";
    }
    const r = await sweepResolveScan(reset);
    // Snapshot the scan source onto every item — review items can be confirmed
    // after the mailbox box changes, and must file from where they were found.
    const src = { base: _sweepSource.base, shared: _sweepSource.shared };
    for (const it of r.file)   { it.projectId = it.project.id; it._src = src; }
    for (const it of r.review) { it._src = src; }
    const { filed, failed } = await sweepFileItems(r.file, { honorStop: true });
    _sweepTotals.filed += filed;
    _sweepReview.push(...r.review);
    const pending = _sweepReview.filter((e) => !e._done && !(e._filedTo && e._filedTo.length)).length;
    if (statusEl) statusEl.textContent =
      "✓ Filed " + _sweepTotals.filed + (failed ? (" · " + failed + " failed this batch") : "") +
      " · " + pending + " to review · scanned " + _sweepTotals.scanned +
      " · skipped " + _sweepTotals.skip + " · already filed " + _sweepTotals.alreadyFiled +
      " · [" + _sweepSource.label + "]" + (_sweepCursor ? " · more available" : " · end of mailbox");
    renderSweepReviewQueue();
    return { ok: true };
  } catch (e) {
    if (statusEl) statusEl.textContent = "✗ " + humanizeError(e);
    return { ok: false };
  } finally {
    if (btn) btn.disabled = false;
    if (standalone) _setSweepAutoUI(false);
    updateSweepMoreBtn();
  }
}
// Show the Load-more button only while the chosen mailbox still has pages left.
function updateSweepMoreBtn() {
  const moreBtn = document.getElementById("sweepMoreBtn");
  if (!moreBtn) return;
  moreBtn.style.display = _sweepCursor ? "" : "none";
  moreBtn.disabled = false;
}

// Swap the run/more buttons for a Stop button while an auto-run is going.
function _setSweepAutoUI(running) {
  for (const id of ["sweepFileBtn", "sweepRunAllBtn", "sweepMoreBtn", "sweepClearBtn"]) {
    const el = document.getElementById(id);
    if (el) el.style.display = running ? "none" : "";
  }
  const stop = document.getElementById("sweepStopBtn");
  if (stop) stop.style.display = running ? "" : "none";
  // While a run is going, warn that a pane unload kills it silently (same
  // failure family as the discarded review queue). Cleared by every finally
  // path that calls _setSweepAutoUI(false).
  const note = document.getElementById("sweepRunNote");
  if (note) note.style.display = running ? "" : "none";
}

// Clear the on-screen sweep results + review list and reset the batch cursor, WITHOUT
// touching the mailbox/project boxes or anything already filed (those are safe in
// pms_project_emails). Replaces "close and reopen the pane for a fresh slate".
function sweepClearResults() {
  if (_sweepAutoRunning) return; // never yank state out from under a live run
  _sweepReview = [];
  sweepPersistReview(); // empty queue → clears the stored mirror for this mailbox
  _sweepCursor = null;
  _sweepTotals = { scanned: 0, skip: 0, alreadyFiled: 0, filed: 0 };
  _sweepConvoSeen = new Map();
  _sweepDedup = null; // next run reloads a fresh dedup snapshot
  const results = document.getElementById("sweepResults");
  if (results) results.innerHTML = "";
  const status = document.getElementById("sweepStatus");
  if (status) status.textContent = "";
  updateSweepMoreBtn();
}

// "Run to end" — keep filing batches until the mailbox is exhausted or the user
// hits Stop. sweepRunAndFile already shows per-page/per-email progress and the
// cumulative totals after each batch, so the numbers climb as it goes. We reassert
// the auto UI after each batch because sweepRunAndFile re-enables the normal
// buttons in its own finally block.
async function sweepAutoRunToEnd() {
  if (_sweepAutoRunning) return;
  _sweepAutoRunning = true;
  _sweepAutoStop = false;
  _setSweepAutoUI(true);
  try {
    let res = await sweepRunAndFile(true);   // first batch — fresh scan from the top
    _setSweepAutoUI(true);
    while (res?.ok && _sweepCursor && !_sweepAutoStop) {
      res = await sweepRunAndFile(false);    // next batch, continuing the cursor
      _setSweepAutoUI(true);
    }
    const s = document.getElementById("sweepStatus");
    if (res && res.ok === false) {
      // A batch errored (e.g. network hiccup) — sweepRunAndFile already painted the
      // "✗ …". Don't tack on a false "reached the end"; the cursor is preserved, so
      // clicking Run to end again resumes from here.
      if (s && /^✗/.test(s.textContent)) s.textContent += "  ·  ⏹ stopped — click “Run to end” again to resume.";
    } else if (s) {
      s.textContent += _sweepAutoStop ? "  ·  ⏹ stopped" : "  ·  ✅ reached the end of the mailbox";
    }
  } catch (e) {
    const s = document.getElementById("sweepStatus");
    if (s) s.textContent = "✗ " + humanizeError(e);
  } finally {
    _sweepAutoRunning = false;
    _setSweepAutoUI(false);
    updateSweepMoreBtn();
  }
}

// Review queue — each ambiguous email gets a button per candidate project. Filing
// to one does NOT close the row: an email can belong to two jobs, so once filed it
// collapses to a ✓ confirmation with "＋ also file to another job", which re-opens
// the candidates to copy the SAME email into a second project. One file resolves
// the item (drops it from the "left" count); Skip dismisses an unmatched one.
function renderSweepReviewQueue() {
  const resultsEl = document.getElementById("sweepResults");
  if (!resultsEl) return;
  const isFiled = (e) => !!(e._filedTo && e._filedTo.length);
  const needsAttention = (e) => !e._done && !isFiled(e);
  const visible = _sweepReview.filter((e) => e._done !== "skip"); // hide skipped; keep ✓ confirmations
  if (!visible.length) {
    resultsEl.innerHTML = '<span style="color:#888;">Review queue clear.</span>';
    sweepPersistReview(); // nothing left to triage → clears the stored mirror
    return;
  }
  const bcss = 'style="margin:2px 4px 2px 0;padding:2px 8px;font-size:12px;cursor:pointer;"';
  const rows = ['<div style="font-weight:600;margin:8px 0 4px;">🟡 Review (' + _sweepReview.filter(needsAttention).length + ' left)</div>'];
  _sweepReview.forEach((e, i) => {
    if (e._done === "skip") return;
    const subjLine = sweepEsc(e.subject) + '<br><span style="color:#888;">' +
      sweepEsc(e.from) + " · " + sweepEsc((e.date || "").slice(0, 10)) + "</span>";
    if (e._done === "filing") {
      rows.push('<div style="padding:6px 0;border-top:1px solid #eee;font-size:12px;">' + subjLine +
        '<br><span style="color:#888;">⏳ filing…</span></div>');
      return;
    }
    const filed = e._filedTo || [];
    const filedNames = filed.map((f) => f.name).join(", ");
    const filedIds = new Set(filed.map((f) => f.id));
    const moreToFile = filed.length < (e.candidates || []).length;
    // Filed and not re-expanded → compact ✓ confirmation + opt-in to copy elsewhere.
    if (filed.length && !e._expand) {
      rows.push('<div style="padding:6px 0;border-top:1px solid #eee;font-size:12px;opacity:0.9;">' + subjLine +
        '<br><span style="color:#107c10;">✓ Filed to ' + sweepEsc(filedNames) + "</span>" +
        (moreToFile ? ' <button type="button" data-sw="expand" data-i="' + i + '" ' + bcss + ">＋ also file to another job</button>" : "") +
        "</div>");
      return;
    }
    // Buttons lead with the project NAME — people recognize "CHCR Grove and New
    // Dorp", not "SAPX226014.00". The number rides along as a muted subtitle so
    // same-named candidates (e.g. two phases of one job) stay distinguishable.
    // A project already filed shows as a disabled green ✓ chip.
    const cands = (e.candidates || []).map((c, ci) => {
      const name = (c.project.name || "").trim();
      const num  = (c.project.projectNumber || "").trim();
      const primary  = name || num;                 // always show something
      const subtitle = (name && num) ? num : "";    // number as a subtitle, never the sole label
      const already  = filedIds.has(c.project.id);
      const style = "margin:2px 4px 2px 0;padding:3px 8px;font-size:12px;text-align:left;line-height:1.25;vertical-align:top;" +
        (already ? "cursor:default;background:#dff6dd;border:1px solid #9fd89f;color:#0b5a0b;" : "cursor:pointer;");
      const opener = already
        ? '<button type="button" disabled style="' + style + '">'
        : '<button type="button" data-sw="file" data-i="' + i + '" data-ci="' + ci + '" style="' + style + '">';
      return opener +
        '<span style="font-weight:600;">' + (already ? "✓ " : "") + sweepEsc(primary) + "</span>" +
        (subtitle ? '<br><span style="color:#888;font-size:11px;font-family:Consolas,monospace;">' + sweepEsc(subtitle) + "</span>" : "") +
        "</button>";
    }).join("");
    const lead = filed.length
      ? '<span style="color:#107c10;">✓ Filed to ' + sweepEsc(filedNames) + "</span> · also file to:"
      : "File to:";
    const tail = filed.length
      ? '<button type="button" data-sw="done" data-i="' + i + '" ' + bcss + ">✓ Done</button>"
      : '<button type="button" data-sw="skip" data-i="' + i + '" ' + bcss + ">Skip</button>";
    rows.push('<div style="padding:6px 0;border-top:1px solid #eee;font-size:12px;">' + subjLine +
      "<br>" + lead + " " + cands + tail + "</div>");
  });
  resultsEl.innerHTML = rows.join("");
  resultsEl.querySelectorAll("button[data-sw]").forEach((b) => {
    b.onclick = () => {
      const i = +b.dataset.i; const e = _sweepReview[i]; if (!e) return;
      switch (b.dataset.sw) {
        case "skip":   e._done = "skip";  renderSweepReviewQueue(); break;
        case "done":   e._expand = false; renderSweepReviewQueue(); break;  // collapse to the ✓ confirmation
        case "expand": e._expand = true;  renderSweepReviewQueue(); break;  // re-open candidates to copy elsewhere
        case "file":   void sweepConfirmReview(i, +b.dataset.ci); break;
      }
    };
  });
  // Write-through: every queue mutation ends in a re-render, so mirroring here
  // keeps localStorage current (pushes during a run, skip/done/confirm in review).
  sweepPersistReview();
}

async function sweepConfirmReview(i, ci) {
  const e = _sweepReview[i];
  if (!e || e._done === "skip" || e._done === "filing") return;
  const proj = e.candidates?.[ci]?.project;
  if (!proj) return;
  e._filedTo = e._filedTo || [];
  if (e._filedTo.some((f) => f.id === proj.id)) return; // don't double-file the same job
  e._done = "filing";
  renderSweepReviewQueue();
  // try/catch so a thrown error (e.g. token acquisition popup blocked) can't
  // leave the row stuck on "⏳ filing…" forever — the _done guard above would
  // then block every retry click until the pane reloads.
  let filed = 0;
  try {
    ({ filed } = await sweepFileItems([{ ...e, projectId: proj.id }]));
  } catch (err) {
    console.warn("review confirm failed:", err);
  }
  e._done = null;
  if (filed) {
    e._failCount = 0;
    e._filedTo.push({ id: proj.id, name: (proj.name || proj.projectNumber || "project") });
    e._expand = false; // collapse to the ✓ confirmation; "＋ also file" re-expands to copy to another job
  } else if (e._restored && (e._failCount = (e._failCount || 0) + 1) >= 2) {
    // A row restored from a previous session may be stale (the email was filed,
    // moved, or deleted since the sweep). After a retry has also failed, drop it
    // from the queue + stored mirror instead of wedging on endless failures.
    e._done = "skip";
    const s = document.getElementById("sweepStatus");
    if (s) s.textContent = "✗ Couldn't file that one — it may have moved since the sweep. Removed it from the review queue.";
  } else {
    const s = document.getElementById("sweepStatus"); if (s) s.textContent = "✗ Filing failed — try again.";
  }
  renderSweepReviewQueue();
}

// The "Region" selector on the suggestion block: explicit choice beats the
// role-row team; "Any" switches the preference off. Options are the regions
// actually present in the project list, so nothing shows until teams load.
function renderRegionSelector() {
  const sel = document.getElementById("suggestionRegion");
  if (!sel) return;
  const regions = knownRegions();
  if (!regions.length) { sel.style.display = "none"; return; }
  let stored = "";
  try { stored = (localStorage.getItem(MY_REGION_KEY) || "").toUpperCase(); } catch {}
  const current = stored || (_myRegionAuto || "");
  const opts = [`<option value="ANY"${current === "ANY" || !current ? " selected" : ""}>Any region</option>`]
    .concat(regions.map(r => `<option value="${escHtml(r)}"${current === r ? " selected" : ""}>${escHtml(r)}</option>`));
  sel.innerHTML = opts.join("");
  sel.style.display = "";
  sel.onchange = () => { setMyRegion(sel.value); renderProjectSuggestions(); };
}
function renderProjectSuggestions() {
  const block = document.getElementById("suggestionBlock");
  const chips = document.getElementById("suggestionChips");
  const labelText = document.getElementById("suggestionLabelText");
  if (!block || !chips) return;
  if (selectedProject) { block.style.display = "none"; chips.innerHTML = ""; return; }

  // First email of the session: load the learned sender signal, then re-rank the
  // chips once it lands (a known sender can surface a job with no subject match).
  // No-op on later calls — the cache is warm and read synchronously by suggestProjects.
  ensureSenderSignalCache(renderProjectSuggestions);
  // Same idea for the caller's region: re-rank once it is known.
  ensureMyRegion(renderProjectSuggestions);

  const subject = (typeof emailItem?.subject === "string") ? emailItem.subject : "";
  const results = suggestProjects(subject, emailFromAddress);
  if (!results.length) { block.style.display = "none"; chips.innerHTML = ""; return; }

  if (labelText) labelText.textContent = results.length === 1 ? "Suggested project" : "Possible projects";
  renderRegionSelector();
  const region = myRegion();
  chips.innerHTML = results.map((r, i) => {
    const team = projectTeamOf(r.project);
    const teamTag = team
      ? `<span class="sc-team${region && team !== region ? " sc-team-other" : ""}" title="Region">${escHtml(team)}</span>`
      : "";
    return `
    <button type="button" class="suggestion-chip" data-id="${escHtml(r.project.id)}">
      <div class="sc-num">${escHtml(projectSmallLabel(r.project))}${teamTag}</div>
      <div class="sc-name">${escHtml(r.project.name || "")}</div>
      <div class="sc-reason">${escHtml(r.reasons.join(" · "))}</div>
    </button>
  `; }).join("");
  chips.querySelectorAll(".suggestion-chip").forEach(el => {
    el.onclick = () => {
      const proj = getProjectById(el.dataset.id);
      if (proj) setSelectedProject(proj, true);
    };
  });
  block.style.display = "block";
}

// ─── RESPONSE-NEEDED CLASSIFIER ──────────────────────────────────────────────
// Scores a CLIENT email by how likely it is to need a reply from us. Same
// weighted-signal shape as suggestProjects(): accumulate points, collect the
// reasons that fired, flag when the total clears RESPONSE_MIN_SCORE. We never
// auto-act — this only decides "is this worth putting on the watchlist".
//
// TUNE: the phrase lists below are the part to adjust after real-world use.
// Setty clients use a mix of blunt and polite phrasing, so MIN_SCORE is low
// (3) — a single softer signal can still flag. Raise it if the panel gets
// noisy; expand RESPONSE_POLITE_PHRASES if soft asks slip through.
const RESPONSE_WEIGHTS = {
  questionMarkInSubject:  4,
  questionMarkInBody:     2,
  interrogativeOpener:    3,
  politeRequest:          2,
  hasDueDate:             3,
  urgencyWord:            2,
  addressedToMe:          2,   // signed-in user is in the To field, not just CC
  namedInSalutation:      3,   // the greeting names the signed-in user — also a hard gate in maybeAddToWatchlist
  exclusionPhrase:       -5,   // explicit opt-out beats inferred signals
};
const RESPONSE_MIN_SCORE = 3;

// Sentence-opening interrogatives — matched only at the start of a sentence so
// a mid-sentence "how" ("…explained how we did it") doesn't count.
const RESPONSE_INTERROGATIVES = [
  "can you", "could you", "would you", "will you", "do you", "are you",
  "is it", "have you", "when ", "what ", "where ", "how ", "why ",
  "which ", "who ",
];
const RESPONSE_POLITE_PHRASES = [
  "please confirm", "please advise", "please let me know", "please send",
  "please provide", "let me know", "let us know", "get back to me",
  "your thoughts", "any update", "awaiting your", "looking forward to your",
  "circle back", "need your",
];
const RESPONSE_URGENCY_WORDS = [
  "asap", "urgent", "time-sensitive", "time sensitive", "by eod",
  "end of day", "no later than", "right away", "first thing",
];
const RESPONSE_EXCLUSIONS = [
  "no response needed", "no reply needed", "no action required",
  "no action needed", "for your records", "just an fyi", "no need to reply",
];

// ── Noise gates (Sara 7/17: newsletters, thanks-notes and cc-only mail were
// drowning the panel — 905 of 1,500 lifetime flags were hand-dismissed). ──

// A chunk containing one of these is NEVER stripped as courtesy, so
// "Thanks! Can you resend the calcs?" keeps its ask.
const RESPONSE_HARD_ASK_RE =
  /\b(can|could|would|will) (you|we)\b|\bplease (send|provide|confirm|advise|review|forward|share|sign|approve|update|complete|return)\b/;

// Courtesy/closure boilerplate — gratitude, sign-offs, and the conditional
// closers clients mirror back at us ("let me know if you have any
// questions"). Chunks matching these carry no ask; the dismissal data showed
// "request phrase" firing 2:1 noise almost entirely from this family.
const RESPONSE_COURTESY_RES = [
  /\bthank(s| you)\b/, /\bappreciate\b/,
  /\b(let (me|us) know|reach out|contact (me|us)|give (me|us) a call)\b.*\bif\b/,
  /\bif you (have|need)\b.*\b(question|concern|anything|assistance|help|issue)/,
  /\bshould you (have|need)\b/, /\bdon'?t hesitate\b/, /\bfeel free\b/,
  /\bhappy to (help|assist|discuss|answer)\b/,
  /\bhave a (great|good|nice|wonderful)\b/, /\bhope (you|this|all|everyone)\b/,
  /\bany questions\??$/,
];

// Bulk/automated senders — the client gate matches by shared DOMAIN, so a
// client org's blast address passes it; the local part is the tell.
const NEWSLETTER_SENDER_RE =
  /^(no-?reply|do-?not-?reply|newsletters?|notifications?|news|updates?|marketing|mailer|bounce|listserv|campaigns?|broadcast|bulletins?|outbox|alerts?|digest)@/;

// System-generated subjects: out-of-office, bounces, read receipts.
const AUTOMATED_SUBJECT_RE =
  /^\s*(automatic reply|auto-?reply|out of office|undeliverable|delivery has failed|read:|recall:)/;

// Newsletter/automation footers in the current message's own text.
const NEWSLETTER_BODY_MARKERS = [
  "unsubscribe", "view this email in your browser", "view in browser",
  "email preferences", "manage preferences", "manage your subscription",
  "you are receiving this email", "do not reply to this",
  "this is an automated", "automatically generated",
];

// Strip URLs so a "?utm=…" query string doesn't read as a question.
function stripUrlsForScan(s) {
  return (s || "").replace(/https?:\/\/\S+/gi, " ");
}

// subject, bodyText: raw strings from the email. emailReceivedDate: Date|string
// used by extractDueDates to resolve year-less dates. Returns the same
// { score, reasons } shape as suggestProjects(), plus a needsReply boolean and
// any ISO dates found (so the watchlist row can store a due date).
function needsResponse(subject, bodyText, emailReceivedDate, opts = {}) {
  const subj = (subject || "").toLowerCase();
  const body = stripUrlsForScan(trimToCurrentMessage(bodyText || "")).toLowerCase();
  let score = 0;
  const reasons = [];
  // A "content signal" is real evidence of an ASK — a question, a request, a
  // deadline. The recipient signals (addressed to you / named in greeting) are
  // NOT content: a thank-you note is still addressed to you. needsReply
  // requires at least one content signal, so recipient signals can only
  // amplify a genuine ask — never originate a flag on their own.
  let contentSignal = false;

  // Chunk the body at sentence boundaries — KEEPING each terminator, so a "?"
  // stays attached to its own sentence — then drop courtesy/closure chunks
  // ("thanks so much", "let me know if you have any questions", "feel free to
  // reach out") unless the chunk also carries a hard ask. Every content
  // signal below scans only what's left, so a thank-you note wrapped in
  // polite boilerplate can no longer flag, while "Thanks! Can you resend the
  // calcs?" still does.
  const chunks = (body.match(/[^.!?\n]+[.!?]?/g) || []).map(s => s.trim()).filter(Boolean);
  const sentences = chunks.filter(s =>
    RESPONSE_HARD_ASK_RE.test(s) || !RESPONSE_COURTESY_RES.some(re => re.test(s)));
  const scanText = sentences.join(" ");

  // Subject "?" only counts on an ORIGINAL subject — on a Re:/Fwd: every
  // message in the thread inherits the "?", including the client's "thanks!".
  if (subj.includes("?") && !/^\s*(re|fw|fwd)\s*:/.test(subj)) {
    score += RESPONSE_WEIGHTS.questionMarkInSubject;
    reasons.push("question in subject");
    contentSignal = true;
  }
  if (scanText.includes("?")) {
    score += RESPONSE_WEIGHTS.questionMarkInBody;
    reasons.push("question in body");
    contentSignal = true;
  }
  // Interrogative openers — start-of-sentence only.
  if (sentences.some(s => RESPONSE_INTERROGATIVES.some(q => s.startsWith(q)))) {
    score += RESPONSE_WEIGHTS.interrogativeOpener;
    reasons.push("direct question");
    contentSignal = true;
  }
  if (RESPONSE_POLITE_PHRASES.some(p => scanText.includes(p) || subj.includes(p))) {
    score += RESPONSE_WEIGHTS.politeRequest;
    reasons.push("request phrase");
    contentSignal = true;
  }
  // Reuse the existing date detector — any due date is a deadline signal.
  const dueDates = extractDueDates(bodyText || "", emailReceivedDate);
  if (dueDates.length) {
    score += RESPONSE_WEIGHTS.hasDueDate;
    reasons.push("mentions a date");
    contentSignal = true;
  }
  if (RESPONSE_URGENCY_WORDS.some(w => scanText.includes(w) || subj.includes(w))) {
    score += RESPONSE_WEIGHTS.urgencyWord;
    reasons.push("urgency");
    contentSignal = true;
  }
  // Recipient signals — computed by the caller (needs the recipient list and
  // the signed-in user's name, which a pure subject+body function can't see).
  // These are boosters only: they add weight but never set contentSignal.
  if (opts.addressedToMe) {
    score += RESPONSE_WEIGHTS.addressedToMe;
    reasons.push("addressed to you");
  }
  if (opts.namedInSalutation) {
    score += RESPONSE_WEIGHTS.namedInSalutation;
    reasons.push("greets you by name");
  }
  if (RESPONSE_EXCLUSIONS.some(x => body.includes(x) || subj.includes(x))) {
    score += RESPONSE_WEIGHTS.exclusionPhrase;
    reasons.push("explicit no-reply");
  }

  return {
    score,
    reasons,
    // Both gates: a genuine ask must be present AND the weighted score must
    // clear the bar. A thank-you note addressed to you fails the first gate.
    needsReply: contentSignal && score >= RESPONSE_MIN_SCORE,
    dueDates: dueDates.map(d => d.iso),
  };
}

// ─── RESPONSE WATCHLIST — DATA LAYER ─────────────────────────────────────────
// A client email that needsResponse() flags gets one row in the shared
// pms_email_watchlist table, keyed on conversationId. Whether the row is still
// "open" is NOT trusted from this table — it's re-verified against Graph at
// render time (isThreadAwaitingReply). The table is just the watchlist.

// Identifies the current user for watchlist ownership. Used for BOTH the
// added_by written on insert and the filter on read, so they always agree —
// the panel only shows emails this user flagged.
function watchlistUserKey() {
  return msalAccount?.username || msalAccount?.name || "unknown";
}

// Looks up THIS user's row for a thread. Rows are keyed (conversation_id,
// added_by), so a colleague's row for the same thread is invisible here — that
// is what lets two people track the same thread independently.
async function getMyWatchlistRow(conversationId) {
  if (!conversationId) return null;
  const url = SUPABASE_URL + "/rest/v1/" + EMAIL_WATCHLIST_TABLE +
    "?conversation_id=eq." + encodeURIComponent(conversationId) +
    "&added_by=eq." + encodeURIComponent(watchlistUserKey()) +
    "&select=conversation_id,status&limit=1";
  try {
    const res = await fetch(url, { headers: SB_HEADERS });
    if (!res.ok) return null;
    const rows = await res.json();
    return rows?.[0] || null;
  } catch { return null; }
}

// True if ANY Setty user's row for this thread is 'dismissed'. Used to honor a
// shared dismiss: once someone clears a thread, it stays cleared for everyone —
// including a colleague who only opens the email afterward.
async function isConversationDismissed(conversationId) {
  if (!conversationId) return false;
  const url = SUPABASE_URL + "/rest/v1/" + EMAIL_WATCHLIST_TABLE +
    "?conversation_id=eq." + encodeURIComponent(conversationId) +
    "&status=eq.dismissed&select=conversation_id&limit=1";
  try {
    const res = await fetch(url, { headers: SB_HEADERS });
    if (!res.ok) return false;
    return ((await res.json())?.length || 0) > 0;
  } catch { return false; }
}

// Inserts a watchlist row only if THIS user isn't already tracking the thread.
// This is what makes the classify-on-open hook safe to fire on every email
// view: re-opening a thread you already dismissed (or that's been answered)
// must NOT resurrect your row, and a thread any colleague has dismissed stays
// dismissed for everyone. Returns true only when a new row was created.
async function addWatchlistEntryIfNew(entry) {
  if (!entry?.conversation_id) return false;
  if (await getMyWatchlistRow(entry.conversation_id)) return false;
  if (await isConversationDismissed(entry.conversation_id)) return false;
  try {
    const res = await fetch(SUPABASE_URL + "/rest/v1/" + EMAIL_WATCHLIST_TABLE, {
      method: "POST",
      headers: { ...SB_HEADERS, "Prefer": "return=minimal" },
      body: JSON.stringify(entry),
    });
    if (!res.ok) {
      console.warn("Watchlist insert failed:", res.status, await res.text());
      return false;
    }
    return true;
  } catch (e) {
    console.warn("Watchlist insert failed:", e);
    return false;
  }
}

async function getWatchlistOpenItems() {
  const url = SUPABASE_URL + "/rest/v1/" + EMAIL_WATCHLIST_TABLE +
    "?status=eq.watching&added_by=eq." + encodeURIComponent(watchlistUserKey()) +
    "&select=*&order=added_at.asc";
  try {
    const res = await fetch(url, { headers: SB_HEADERS });
    if (!res.ok) return [];
    return (await res.json()) || [];
  } catch { return []; }
}

// Updates watchlist rows for a thread. By default only THIS user's row (the
// 'answered' flip is per-row — but behaves as shared because every participant's
// row independently flips on their next Graph check). Pass { allUsers: true } to
// update EVERY Setty row for the thread at once — that's how a dismiss clears the
// flag for every colleague who had the same email flagged, not just the clicker.
async function setWatchlistStatus(conversationId, status, opts = {}) {
  if (!conversationId) return;
  let url = SUPABASE_URL + "/rest/v1/" + EMAIL_WATCHLIST_TABLE +
    "?conversation_id=eq." + encodeURIComponent(conversationId);
  if (!opts.allUsers) {
    url += "&added_by=eq." + encodeURIComponent(watchlistUserKey());
  }
  try {
    await fetch(url, {
      method: "PATCH",
      headers: { ...SB_HEADERS, "Prefer": "return=minimal" },
      body: JSON.stringify({ status, last_checked_at: new Date().toISOString() }),
    });
  } catch (e) { console.warn("Watchlist status update failed:", e); }
}

// The "answered?" check. Asks Graph for the most recent message in the thread:
// if it came from our side, the thread is answered. A reply from ANY Setty
// account — including a colleague's — counts, so a teammate handling it clears
// the item for everyone. Returns { awaiting, since } where `since` is the
// latest message's timestamp (ms) — when awaiting, that's the unanswered client
// message, i.e. when our response clock starts. Falls back to
// { awaiting: true, since: null } when Graph can't tell, so a flagged email
// is never silently lost.
async function isThreadAwaitingReply(conversationId) {
  if (!conversationId) return { awaiting: true, since: null, webLink: null };
  // Fetch the conversation's messages and pick the newest CLIENT-SIDE. We must
  // NOT add $orderby here: Graph rejects $filter + $orderby on /me/messages when
  // they reference different properties (conversationId vs receivedDateTime),
  // returning a 400 — which would land in the catch below and make every thread
  // look permanently unanswered. Sorting in JS sidesteps the limitation.
  const filter = "conversationId eq '" + conversationId.replace(/'/g, "''") + "'";
  const qs = "?$filter=" + encodeURIComponent(filter) +
    "&$top=50&$select=from,receivedDateTime,sentDateTime,webLink";
  try {
    // The filtered /me/messages query does not reliably include the user's own
    // Sent Items — which made every replied-to thread look permanently
    // unanswered. Query Sent Items explicitly and merge; its failure is
    // non-fatal (worst case we're back to the old inbox-only view).
    const [all, sent] = await Promise.all([
      graphFetch("GET", "/me/messages" + qs),
      graphFetch("GET", "/me/mailFolders/sentitems/messages" + qs).catch(() => null),
    ]);
    const sentIds = new Set((sent?.value || []).map(m => m.id));
    const byId = new Map();
    [...(all?.value || []), ...(sent?.value || [])].forEach(m => byId.set(m.id, m));
    const msgs = [...byId.values()];
    if (!msgs.length) return { awaiting: true, since: null, webLink: null };
    const when = m => new Date(m.receivedDateTime || m.sentDateTime || 0).getTime();
    msgs.sort((a, b) => when(b) - when(a));
    const latest = msgs[0];
    const latestSender = (latest.from?.emailAddress?.address || "").toLowerCase();
    const myAddr = (msalAccount?.username || "").toLowerCase();
    // "From us" = it sits in Sent Items (definitionally ours, whatever address
    // it went out under), OR the sender is any Setty account, OR it matches the
    // signed-in address — the last covers replies sent from a personal alias.
    const fromUs = sentIds.has(latest.id) ||
      isSettyInternalEmail(latestSender) ||
      (!!myAddr && latestSender === myAddr);
    return {
      awaiting: !fromUs,
      since: when(latest) || null,
      // The latest message's link + id — used as fallback "open original"
      // targets for rows flagged before web_link/item_id were stored. restId is
      // the Graph id (always returned); the render converts it to an EWS id.
      webLink: latest.webLink || null,
      restId: latest.id || null,
    };
  } catch (e) {
    console.warn("[watchlist] thread check failed:", e?.message || e);
    return { awaiting: true, since: null, webLink: null };   // couldn't tell — keep watching
  }
}

// Classify-on-open hook. Runs when a client email is viewed: scores it, and if
// it looks like it needs a reply, adds it to the watchlist. Best-effort and
// silent — any failure here must never block the rest of the taskpane.
// True when the open email is an RFI/submittal notification or is already logged as
// one — keeps that mail off the response watchlist (it's tracked elsewhere).
function isRfiOrSubmittalEmail() {
  const from = (emailFromAddress || "").toLowerCase();
  if (/procoretech\.com|forma\.autodesk|@kahua\.|e-?builder\.net|newforma/.test(from)) return true;
  const subj = (typeof emailItem?.subject === "string" ? emailItem.subject : "").toLowerCase();
  if (/\brfi\b|\bsubmittal\b|\btransmittal\b|\bsub[\s#-]*\d/.test(subj)) return true;
  try { if (selectedProject && getLoggedRfiSubArtifacts(selectedProject).length > 0) return true; } catch (e) {}
  return false;
}
async function maybeAddToWatchlist(myGen) {
  try {
    if (currentItemKind !== "message" || !emailItem) return;
    const from = (emailFromAddress || "").toLowerCase();
    if (!from) return;
    // Hard gate: never watch internal mail. A reply we owe is ALWAYS to an
    // outside party, so anything from a @setty.com address is out — including a
    // colleague's message inside a thread. This guard comes first because the
    // getClientByEmail domain fallback below could otherwise match a @setty.com
    // sender if a colleague was ever saved under a client's contact record.
    if (isSettyInternalEmail(from)) return;
    // Gate: the sender must be a company on the global client list. This is
    // what keeps automated mail (Microsoft 365 notifications, newsletters,
    // vendors) off the watchlist — getClientByEmail matches a known client by
    // contact address or shared email domain.
    const client = getClientByEmail(emailFromAddress);
    if (!client) return;
    // RFI/submittal mail has its own tracking (logged artifacts + the RFI/Submittal
    // Tracker), so it must never land on the response watchlist — even from a client.
    if (isRfiOrSubmittalEmail()) return;
    // Automated-mail gates: OOF/bounce/receipt subjects and bulk-sender local
    // parts. The client gate above matches by shared DOMAIN, so a client
    // org's blast address ("donotreply@", "outbox@") passes it — a real
    // client ask comes from a real person's address.
    const subjLower = (typeof emailItem.subject === "string" ? emailItem.subject : "").toLowerCase();
    if (AUTOMATED_SUBJECT_RE.test(subjLower)) return;
    if (NEWSLETTER_SENDER_RE.test(from)) return;

    const token = await getToken();
    const html  = await getEmailBodyHtml(token);
    if (myGen !== itemContextGeneration) return;          // user moved on
    const tmp = document.createElement("div");
    tmp.innerHTML = html || "";
    const text = (tmp.innerText || tmp.textContent || "").replace(/\s+/g, " ");

    // Newsletter-footer gate — scans only the CURRENT message's text, so a
    // real reply quoting a newsletter below the signature doesn't get gated.
    const currentText = trimToCurrentMessage(text).toLowerCase();
    if (NEWSLETTER_BODY_MARKERS.some(m => currentText.includes(m))) return;

    // Recipient signals — an email sent directly TO you, or one whose greeting
    // names you, is far more likely to need your reply than a mass CC. Computed
    // here because needsResponse() can't see the recipient list or your name.
    const myAddr = (msalAccount?.username || "").toLowerCase();
    const addressedToMe = !!myAddr &&
      (emailItem.to || []).some(r => (r.emailAddress || "").toLowerCase() === myAddr);
    const myFirstName = (msalAccount?.name || "").trim().split(/\s+/)[0].replace(/[^\w]/g, "");
    const canCheckName = myFirstName.length >= 2;
    const namedInSalutation = canCheckName &&
      new RegExp("\\b" + myFirstName + "\\b", "i").test(text.slice(0, 80));
    // Hard gate: only watch emails whose greeting names the signed-in user.
    // A mass update or group thread that doesn't open with your name is not
    // your reply to owe, however question-shaped its body is. If the account
    // has no usable first name we can't check — fall through to the CC-only
    // gate below rather than silently disabling the watchlist.
    if (canCheckName && !namedInSalutation) return;

    // CC-only gate: if you're not in the To line and not named anywhere in
    // the message, any ask in it is someone else's — skip. Panels are
    // per-user, so the colleague who IS in the To line still gets it flagged
    // on their own pane; a thread nobody at Setty answers still surfaces
    // there after the same 24-business-hour grace.
    const namedAnywhere = myFirstName.length >= 2 &&
      new RegExp("\\b" + myFirstName + "\\b", "i").test(currentText);
    if (!addressedToMe && !namedAnywhere) return;

    const subject = (typeof emailItem.subject === "string") ? emailItem.subject : "";
    const verdict = needsResponse(subject, text, emailItem.dateTimeCreated,
      { addressedToMe, namedInSalutation });
    if (!verdict.needsReply) return;

    const conversationId = await getCurrentConversationId();
    if (!conversationId || myGen !== itemContextGeneration) return;

    // Don't flag a thread Setty has already handled: if the most recent message
    // in the conversation is from a @setty.com address, someone has replied and
    // we owe nothing — so it never goes on the watchlist in the first place. The
    // render-time check still enforces the 24-business-hour grace before a
    // genuinely unanswered thread actually surfaces in the panel.
    const threadState = await isThreadAwaitingReply(conversationId);
    if (myGen !== itemContextGeneration) return;
    if (!threadState.awaiting) return;

    // Best-effort deep link back to this email — lets the panel row reopen the
    // original. Captured here (not at render) because it needs the live item.
    const webLink = await getCurrentMessageWebLink();
    if (myGen !== itemContextGeneration) return;

    const added = await addWatchlistEntryIfNew({
      conversation_id: conversationId,
      subject: subject || "(No subject)",
      client_email: emailFromAddress,
      client_name: client.name || emailFrom || "",
      project_id: selectedProject?.id || null,
      due_date: verdict.dueDates[0] || null,
      score: verdict.score,
      reasons: verdict.reasons,
      web_link: webLink || null,
      item_id: emailItem?.itemId || null,   // EWS id → native open in desktop Outlook
      added_by: watchlistUserKey(),
    });
    if (added) void renderResponseWatchlist();
  } catch (e) {
    console.warn("[watchlist] add check failed:", e?.message || e);
  }
}

// Renders the "needs a reply" panel: fetches open rows, verifies each thread
// against Graph (flipping answered ones to 'answered'), shows the rest oldest
// first. Called on add-in load and from the panel's ↻ button — deliberately
// NOT on every email open, since each render costs one Graph call per item.
let _watchlistRendering = false;
async function renderResponseWatchlist() {
  const block = document.getElementById("responseWatchlistBlock");
  const list  = document.getElementById("responseWatchlistList");
  const count = document.getElementById("responseWatchlistCount");
  if (!block || !list || _watchlistRendering) return;
  _watchlistRendering = true;
  try {
    const open = await getWatchlistOpenItems();
    // Verify each thread in parallel — the open list is small in practice.
    // TODO if it grows past ~15 items: switch to a single Graph $batch request.
    const states = await Promise.all(open.map(r => isThreadAwaitingReply(r.conversation_id)));
    const now = Date.now();
    const stillOpen = [];
    open.forEach((row, i) => {
      const { awaiting, since, webLink, restId } = states[i];
      if (!awaiting) { void setWatchlistStatus(row.conversation_id, "answered"); return; }
      // Awaiting a reply — but hold it back until a full business day (24h minus
      // weekends) has passed without a response. Measure from the latest client
      // message; fall back to when we first flagged it if Graph couldn't date
      // the thread. Below the threshold, the row stays 'watching' — just hidden.
      const startedAt = since ?? new Date(row.added_at).getTime();
      if (businessMsBetween(startedAt, now) < RESPONSE_GRACE_MS) return;
      // Backfill "open original" targets for rows flagged before web_link/item_id
      // were stored, using the latest message from the thread check above. The
      // EWS id (for native desktop open) is converted from the Graph id.
      if (!row.web_link && webLink) row.web_link = webLink;
      if (!row.item_id && restId) {
        try { row.item_id = Office.context.mailbox.convertToEwsId(restId, Office.MailboxEnums.RestVersion.v2_0); } catch { /* keep web_link fallback */ }
      }
      stillOpen.push(row);
    });
    if (!stillOpen.length) { block.style.display = "none"; list.innerHTML = ""; return; }
    if (count) count.textContent = String(stillOpen.length);
    list.innerHTML = stillOpen.map(r => {
      const proj    = getProjectById(r.project_id);
      const reasons = Array.isArray(r.reasons) ? r.reasons.join(" · ") : "";
      const due     = r.due_date
        ? `<span class="wl-due">due ${escHtml(friendlyDate(r.due_date))}</span>`
        : "";
      const subjHtml = (r.web_link || r.item_id)
        ? `<button type="button" class="wl-subject wl-open" data-itemid="${escHtml(r.item_id || "")}" data-url="${escHtml(r.web_link || "")}" title="Open the original email">${escHtml(r.subject || "(No subject)")}</button>`
        : `<div class="wl-subject">${escHtml(r.subject || "(No subject)")}</div>`;
      return `
        <div class="wl-item">
          <div class="wl-main">
            ${subjHtml}
            <div class="wl-meta">${escHtml(r.client_name || r.client_email || "")}${proj ? " · " + escHtml(proj.name) : ""} · flagged ${escHtml(_relativeTime(r.added_at))}</div>
            <div class="wl-reasons">${escHtml(reasons)} ${due}</div>
          </div>
          <button type="button" class="wl-dismiss" data-cid="${escHtml(r.conversation_id)}" title="Not awaiting a reply — dismiss">×</button>
        </div>`;
    }).join("");
    list.querySelectorAll(".wl-open").forEach(el => {
      el.onclick = () => openWatchlistEmail(el.dataset.itemid, el.dataset.url);
    });
    list.querySelectorAll(".wl-dismiss").forEach(el => {
      el.onclick = () => {
        // Optimistic UI: drop the chip immediately so the click feels instant.
        // The Supabase write runs in the background — a dismiss is low-stakes,
        // so we don't block on it or roll back on failure (a failed write just
        // means the chip reappears on the next reload, and the user re-clicks).
        const cid  = el.dataset.cid;
        const item = el.closest(".wl-item");
        if (item) item.remove();
        const remaining = list.querySelectorAll(".wl-item").length;
        if (count) count.textContent = String(remaining);
        if (!remaining) block.style.display = "none";
        // Shared dismiss: clear this thread for every Setty colleague who flagged
        // it, not just me — keeps the panel quiet across the team.
        void setWatchlistStatus(cid, "dismissed", { allUsers: true });
      };
    });
    block.style.display = "block";
  } finally {
    _watchlistRendering = false;
  }
}

// Cached per-item body fetch — avoids re-hitting Graph each time
// renderDateSuggestions runs (e.g., on project re-selection within the same
// email). Keyed on itemContextGeneration so it auto-invalidates when the
// user opens a different email.
let _dateSuggestBodyCache = { gen: -1, text: "" };

// Per-email date dismissals — when the user clicks × on a date chip we
// remember it locally so it doesn't reappear on reload. Stored as
// { [emailId]: ["2026-05-18", ...] } in localStorage. Per-device by design;
// dismissals are UI preference, not project data.
const DISMISSED_DATES_KEY = "setty_pms_dismissed_dates_v1";
function _loadDismissedDatesMap() {
  try {
    const raw = localStorage.getItem(DISMISSED_DATES_KEY);
    return raw ? (JSON.parse(raw) || {}) : {};
  } catch { return {}; }
}
function getDismissedDatesForCurrentEmail() {
  const id = getCurrentMessageRecordId();
  if (!id) return new Set();
  const map = _loadDismissedDatesMap();
  return new Set(map[id] || []);
}
function dismissDateForCurrentEmail(iso) {
  const id = getCurrentMessageRecordId();
  if (!id || !iso) return;
  const map = _loadDismissedDatesMap();
  const list = new Set(map[id] || []);
  list.add(iso);
  map[id] = Array.from(list);
  try { localStorage.setItem(DISMISSED_DATES_KEY, JSON.stringify(map)); } catch {}
}

async function renderDateSuggestions() {
  const block = document.getElementById("dateSuggestionBlock");
  const chips = document.getElementById("dateSuggestionChips");
  const labelText = document.getElementById("dateSuggestionLabelText");
  if (!block || !chips) return;

  // Hide chips when there's no project to attach a milestone to.
  // Also skip in compose-mode appointments and when no email is loaded.
  // Internal emails (from @setty.com) never carry client-facing milestone dates.
  if (!selectedProject || !emailItem || currentItemKind === "appointment") {
    block.style.display = "none"; chips.innerHTML = ""; return;
  }
  if ((emailFromAddress || "").toLowerCase().endsWith("@setty.com")) {
    block.style.display = "none"; chips.innerHTML = ""; return;
  }

  const myGen = itemContextGeneration;
  let text = "";
  if (_dateSuggestBodyCache.gen === myGen) {
    text = _dateSuggestBodyCache.text;
  } else {
    try {
      const token = await getToken();
      const html  = await getEmailBodyHtml(token);
      if (myGen !== itemContextGeneration) return; // user moved on
      const tmp = document.createElement("div");
      tmp.innerHTML = html || "";
      text = (tmp.innerText || tmp.textContent || "").replace(/\s+/g, " ");
      _dateSuggestBodyCache = { gen: myGen, text };
    } catch { return; /* non-fatal — chips just won't show */ }
  }

  // Filter out dates that already correspond to a milestone created from this
  // email (acted-on dismissal, durable across devices) AND dates the user has
  // explicitly dismissed via × (UI preference, per-device).
  const itemId   = emailItem?.itemId || "";
  const sharedId = getCurrentSharedMessageId() || "";
  const usedDates = new Set(
    (selectedProject.milestones || [])
      .filter(m => (itemId && m.sourceItemId === itemId) || (sharedId && m.sourceMessageId === sharedId))
      .map(m => m.dueDate)
      .filter(Boolean)
  );
  const dismissedDates = getDismissedDatesForCurrentEmail();
  const dates = extractDueDates(text, emailItem?.dateTimeCreated)
    .filter(d => !usedDates.has(d.iso) && !dismissedDates.has(d.iso))
    .slice(0, 3);
  if (!dates.length) { block.style.display = "none"; chips.innerHTML = ""; return; }

  if (labelText) labelText.textContent = dates.length === 1 ? "Possible milestone date" : "Possible milestone dates";
  chips.innerHTML = dates.map(d => {
    const friendly = new Date(d.iso + "T12:00:00").toLocaleDateString("en-US", {
      weekday: "short", month: "short", day: "numeric", year: "numeric"
    });
    return `
      <div class="date-chip-row">
        <button type="button" class="suggestion-chip date-chip" data-iso="${escHtml(d.iso)}">
          <span class="sc-date">${escHtml(friendly)}${d.hasKeyword ? ' <span class="pill" style="background:var(--primary-soft);color:var(--primary-hov);border:1px solid #b7daf2;">deadline</span>' : ""}</span>
          <span class="sc-cta">+ Create →</span>
        </button>
        <button type="button" class="chip-dismiss" data-iso="${escHtml(d.iso)}" title="Not a deadline — dismiss" aria-label="Dismiss this date">×</button>
      </div>
    `;
  }).join("");
  chips.querySelectorAll(".suggestion-chip.date-chip").forEach(el => {
    el.onclick = () => openMilestoneFormFromChip(el.dataset.iso);
  });
  chips.querySelectorAll(".chip-dismiss").forEach(el => {
    el.onclick = (e) => {
      e.stopPropagation();
      dismissDateForCurrentEmail(el.dataset.iso);
      void renderDateSuggestions();
    };
  });
  block.style.display = "block";
}

function openMilestoneFormFromChip(iso) {
  showView("datesView");
  const list = document.getElementById("datesList");
  if (list) list.innerHTML = "";
  prefillMilestone(iso);
}

function renderCompanySuggestions() {
  const list = document.getElementById("companyList");
  if (!list) return;
  const companies = [...new Set((allClients || []).map(c => (c.name || "").trim()).filter(Boolean))].sort((a, b) => a.localeCompare(b));
  list.innerHTML = companies.map(name => `<option value="${escHtml(name)}"></option>`).join("");
}
function getClientByEmail(email) {
  if (!email) return null;
  const emailLc = email.toLowerCase();
  const domain = emailLc.includes("@") ? emailLc.split("@")[1] : "";
  return (allClients || []).find(c => {
    const contacts = c.contacts || [];
    if (contacts.some(ct => (ct.email || "").toLowerCase() === emailLc)) return true;
    return !!domain && contacts.some(ct => (ct.email || "").toLowerCase().endsWith("@" + domain));
  }) || null;
}

// ── DIRECTORY-STATUS LOOKUPS (people picker) ─────────────────────────────────
// Exact email matches only — getClientByEmail's domain fallback above is for
// guessing the company on the contact form, not for claiming a person is
// already saved. All checks run against in-memory data (allClients +
// selectedProject), so they cost nothing per render.
function findGlobalContact(email) {
  const emailLc = (email || "").trim().toLowerCase();
  if (!emailLc) return null;
  for (const c of (allClients || [])) {
    const hit = (c.contacts || []).find(ct => (ct.email || "").trim().toLowerCase() === emailLc);
    if (hit) return { client: c, contact: hit };
  }
  return null;
}
// "Already on this job" = in project.directory (contact-save path) OR in the
// project POC list (save-to-project path) — the two places the add-in writes.
function isInProjectDirectory(email) {
  const emailLc = (email || "").trim().toLowerCase();
  if (!emailLc || !selectedProject) return false;
  if ((selectedProject.directory || []).some(d => (d.email || "").trim().toLowerCase() === emailLc)) return true;
  return ((selectedProject.projectContacts?.pm) || []).some(c => (c.email || "").trim().toLowerCase() === emailLc);
}
// "Already on SOME job" — is this email in ANY project's directory or PM list,
// not just the selected one. Memoized against the allProjects reference
// (loadProjects reassigns the array on refresh), so the set rebuilds only when
// the project data changes.
let _allDirEmailsCache = { ref: null, set: new Set() };
function isInAnyProjectDirectory(email) {
  const emailLc = (email || "").trim().toLowerCase();
  if (!emailLc) return false;
  if (_allDirEmailsCache.ref !== allProjects) {
    const set = new Set();
    for (const p of (allProjects || [])) {
      for (const d of (p.directory || [])) {
        const e = (d.email || "").trim().toLowerCase();
        if (e) set.add(e);
      }
      for (const c of ((p.projectContacts?.pm) || [])) {
        const e = (c.email || "").trim().toLowerCase();
        if (e) set.add(e);
      }
    }
    _allDirEmailsCache = { ref: allProjects, set };
  }
  return _allDirEmailsCache.set.has(emailLc);
}
// Setty staff are managed via the project's Teams tab in PMS, not the
// contact directories — so they're excluded from the "new" nudge entirely.
function isSettyInternalEmail(email) {
  return (email || "").trim().toLowerCase().endsWith("@setty.com");
}
// Enrichment opportunity: the SENDER is already filed (global directory or this
// project's directory) but their saved record has NEITHER a title NOR a phone —
// both of which this email's signature can fill in one tap. We require both to
// be blank on purpose: titles scrape unreliably (the parser often grabs the firm
// name), so a title-only gap isn't worth nagging about. Returns the saved record
// when it's enrichable, otherwise null.
function senderNeedsEnrichment() {
  const addr = (emailFromAddress || "").trim().toLowerCase();
  if (!addr) return null;
  // Setty staff are managed via the project's Teams tab, not the contact
  // directories (same exclusion getParticipantDirectoryStatus applies). Never
  // nudge to enrich an internal sender from their signature — even if a stale
  // @setty.com record lingers in a directory from before that rule existed.
  if (isSettyInternalEmail(addr)) return null;
  // Saved/enriched this session — stop nudging immediately, even before the
  // in-memory directory cache reflects the backfilled title/phone.
  if (_sessionSavedContactEmails.has(addr)) return null;
  const rec = findGlobalContact(addr)?.contact
    || (selectedProject?.directory || []).find(d => (d.email || "").trim().toLowerCase() === addr)
    || null;
  if (!rec) return null;
  const noTitle = !(rec.title || "").trim();
  const noPhone = !(rec.phone || "").trim();
  return (noTitle && noPhone) ? rec : null;
}
function getParticipantDirectoryStatus(p) {
  const emailLc = (p?.emailAddress || "").trim().toLowerCase();
  const internal = isSettyInternalEmail(emailLc);
  const sessionSaved = !!emailLc && _sessionSavedContactEmails.has(emailLc);
  const globalHit = internal ? null : findGlobalContact(emailLc);
  const inProject = internal ? false : isInProjectDirectory(emailLc);
  // Filed on SOME job's directory even if not in the global directory or this
  // project — still "known", so it must not read as a brand-new contact. Stops
  // the nudge firing for people you've already got on another project. (inProject
  // ⊂ inAnyProject, but the selected project may be a fresher object than the
  // cached allProjects copy, so check both.)
  const inAnyProject = internal ? false : (inProject || isInAnyProjectDirectory(emailLc));
  // "New" = external, nowhere in the firm's directories, and not just saved
  // this session.
  return { internal, globalHit, inProject, inAnyProject, sessionSaved, isNew: !internal && !globalHit && !inProject && !inAnyProject && !sessionSaved };
}
// Nudge on the main-view button: surface how many of this email's
// participants aren't in any directory yet, BEFORE the user opens the list.
// When there's nothing actionable at all — every participant is Setty staff
// or already filed everywhere relevant — the button disappears entirely.
// "Actionable" includes the global-but-not-on-this-project case, since the
// people view is where the one-click "+ project" add lives.
// Single source of truth for why the main-view button is showing, shared by the
// badge renderer and the click handler so they never disagree about whether
// this is an "enrich the sender from signature" click vs. the participant list.
function peopleButtonMode() {
  const statuses = (emailParticipants || []).map(getParticipantDirectoryStatus);
  const newCount = statuses.filter(s => s.isNew).length;
  // "+ project" only makes sense once the email is tagged to a project — without
  // one there's nowhere to add them, so a global-directory hit alone must NOT
  // keep the button on screen. (Previously this counted regardless of project,
  // which is why the button always showed on untagged emails.)
  const addableToProject = selectedProject
    ? statuses.filter(s => s.globalHit && !s.inProject && !s.sessionSaved).length
    : 0;
  // Even when everyone's already filed, surface the button if the sender's
  // record can be enriched from this email's signature.
  const enrichRec = senderNeedsEnrichment();
  // "Enrich-only" = the signature opportunity is the SOLE reason to show — no new
  // contacts to capture, nothing to add to a project. That's when the button
  // jumps straight to the form and relabels itself.
  const enrichOnly = newCount === 0 && addableToProject === 0 && !!enrichRec;
  return { newCount, addableToProject, enrichRec, enrichOnly };
}
function updatePeopleButtonBadge() {
  const btn = document.getElementById("addParticipantBtn");
  if (!btn) return;
  const { newCount, addableToProject, enrichRec, enrichOnly } = peopleButtonMode();
  // Hidden in compose (nothing filed yet — mirrors applyComposeModeUiGuard)
  // and whenever there's no one actionable.
  const compose = (typeof isComposeMode === "function") && isComposeMode();
  btn.style.display = (!compose && (newCount > 0 || addableToProject > 0 || !!enrichRec)) ? "" : "none";
  // Label: new contacts take priority. When the ONLY reason to show is the
  // signature-enrichment opportunity, say so on the button itself.
  if (newCount > 0) {
    btn.textContent = "👥 Add Participant to Contacts (" + newCount + " new)";
  } else if (enrichOnly) {
    const who = greetingFirstName(enrichRec.name);
    btn.textContent = who
      ? "✍️ Complete " + who + "'s contact from signature"
      : "✍️ Complete a contact from its signature";
  } else {
    btn.textContent = "👥 Add Participant to Contacts";
  }
  // Visually promote the button when there's actually someone to capture or enrich.
  btn.classList.toggle("btn-has-new", newCount > 0 || enrichOnly);
}
// ─── TRANSIENT-FAILURE RETRY HELPER ──────────────────────────────────────────
// Single shared exponential-backoff wrapper. Retries network failures, 429,
// 503, 504. Honors Retry-After if Graph or Supabase provides it. Capped at
// 15s per wait so the taskpane never appears hung.
// A request that never completes (dropped VPN, proxy black hole) used to hang
// the awaiting save — and the process-wide save lock — forever. Abort each
// attempt after timeoutMs (default 2 min; chunk uploads pass more) so it
// becomes a retry, then an error the user can see and act on.
function _timeoutSignal(ms) {
  try {
    if (typeof AbortController === "undefined") return undefined;
    const ac = new AbortController();
    setTimeout(() => ac.abort(new Error("timed out after " + Math.max(1, Math.round(ms / 1000)) + " s")), ms);
    return ac.signal;
  } catch { return undefined; }
}
// Promise wrapper for Office.js callbacks that occasionally never fire
// (getAsync / getAttachmentsAsync / getAllInternetHeadersAsync): resolve with
// the fallback after ms so a save degrades to the Graph path instead of hanging.
function withTimeout(promise, ms, fallback) {
  let t;
  const timer = new Promise(resolve => { t = setTimeout(() => resolve(fallback), ms); });
  return Promise.race([promise, timer]).finally(() => clearTimeout(t));
}
// Bound a best-effort step. Rejects on timeout; the step itself keeps running
// in the background (nothing here is cancellable) but no longer blocks the save.
function _withTimeLimit(promise, ms, label) {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error(label + " timed out after " + Math.round(ms / 1000) + "s")), ms);
    Promise.resolve(promise).then(
      v => { clearTimeout(timer); resolve(v); },
      e => { clearTimeout(timer); reject(e); });
  });
}
// ─── PANE TELEMETRY ──────────────────────────────────────────────────────────
// How long each save in the pane took and where the time went, written to
// pms_addin_telemetry. Before this, a slow or failed log left no trace beyond
// the user's memory of it (the filing log records WHAT was filed, not how
// long it took). One row per operation:
//   steps  named phases the flow timed itself (auto-log only, so far)
//   calls  every fetchWithRetry call made while the op was active, by label —
//          this is what gives RFI / submittal / SharePoint saves step-level
//          timing without instrumenting each flow by hand
// Calls are attributed to the most recently started active op, so a
// background fetch that overlaps a save can show up in its list; read the
// labels. Strictly fire-and-forget: telemetry must never slow, block or fail
// a save, and a missing table (migration not applied) turns it off quietly.
const ADDIN_TELEMETRY_TABLE = "pms_addin_telemetry";
const _telemetryOps = [];
let _telemetryOff = false;
function telemetryBegin(operation, ctx = {}) {
  const op = {
    operation, t0: Date.now(), steps: [], calls: [], done: false,
    project_id: ctx.project_id || null, msg_id: ctx.msg_id || null, detail: ctx.detail || {},
  };
  _telemetryOps.push(op);
  return op;
}
function _telemetryNoteCall(label, ms, status) {
  const op = _telemetryOps[_telemetryOps.length - 1];
  if (!op || op.calls.length >= 80) return;
  op.calls.push({ label: String(label || "fetch").slice(0, 80), ms, status });
}
function _telemetryClose(op) {
  if (!op || op.done) return false;
  op.done = true;
  const i = _telemetryOps.indexOf(op);
  if (i >= 0) _telemetryOps.splice(i, 1);
  return true;
}
// Drop an op without writing a row (deliberate no-op saves).
function telemetryCancel(op) { _telemetryClose(op); }
function telemetryEnd(op, outcome, error) {
  if (!_telemetryClose(op) || _telemetryOff) return;
  try {
    const row = {
      operation: op.operation,
      outcome,
      total_ms: Date.now() - op.t0,
      steps: op.steps,
      calls: op.calls,
      project_id: op.project_id,
      msg_id: op.msg_id ? String(op.msg_id).slice(0, 400) : null,
      detail: op.detail,
      error: error ? String(error.message || error).slice(0, 500) : null,
      client_version: CLIENT_VERSION_STRING,
    };
    // Plain fetch, not fetchWithRetry: no retries for telemetry, and it must
    // not record itself as a call on whatever op is active next.
    fetch(SUPABASE_URL + "/rest/v1/" + ADDIN_TELEMETRY_TABLE, {
      method: "POST",
      headers: { ...SB_HEADERS, Prefer: "return=minimal" },
      body: JSON.stringify(row),
      signal: _timeoutSignal(15000),
    }).then(res => {
      if (res.status === 404) { _telemetryOff = true; console.warn("[telemetry] table not found — off for this session"); }
    }).catch(() => {});
  } catch (e) { console.warn("[telemetry] dropped:", e?.message || e); }
}
async function fetchWithRetry(url, init, opts = {}) {
  const t0 = Date.now();
  let status = -1; // -1 = threw (network error / timeout after all attempts)
  try {
    const res = await _fetchWithRetryInner(url, init, opts);
    status = res.status;
    return res;
  } finally {
    _telemetryNoteCall(opts.label, Date.now() - t0, status);
  }
}
async function _fetchWithRetryInner(url, init, opts = {}) {
  const maxAttempts = opts.maxAttempts ?? 3;
  const label = opts.label || "fetch";
  const timeoutMs = opts.timeoutMs ?? 120000;
  let lastErr;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      const signal = (init && init.signal) || _timeoutSignal(timeoutMs);
      const res = await fetch(url, signal ? { ...init, signal } : init);
      if (res.status === 429 || res.status === 503 || res.status === 504) {
        if (attempt === maxAttempts) return res;
        const retryAfter = parseInt(res.headers.get("Retry-After") || "0", 10);
        const wait = retryAfter > 0
          ? Math.min(15000, retryAfter * 1000)
          : Math.min(15000, 500 * Math.pow(2, attempt));
        console.warn(`[retry:${label}] ${res.status} — waiting ${wait}ms (attempt ${attempt}/${maxAttempts})`);
        await new Promise(r => setTimeout(r, wait));
        continue;
      }
      return res;
    } catch (e) {
      lastErr = e;
      if (attempt === maxAttempts) throw e;
      const wait = Math.min(15000, 500 * Math.pow(2, attempt));
      console.warn(`[retry:${label}] network error — waiting ${wait}ms (attempt ${attempt}/${maxAttempts}): ${e.message}`);
      await new Promise(r => setTimeout(r, wait));
    }
  }
  throw lastErr || new Error(`${label}: exhausted retries`);
}

// ─── GRAPH HELPERS ────────────────────────────────────────────────────────────
async function graphFetch(method, path, body, token, opts = {}) {
  const t = token || await getToken();
  const makeReq = (tok) => fetchWithRetry("https://graph.microsoft.com/v1.0" + path, {
    method,
    headers: {
      "Authorization": "Bearer " + tok,
      "Content-Type": "application/json",
    },
    body: body ? JSON.stringify(body) : undefined,
  }, { label: "graph " + method, timeoutMs: opts.timeoutMs });

  let res = await makeReq(t);
  // 401 → force-refresh token + retry once. Long-running saves (slow VPN,
  // big attachments) can outlive MSAL's ~45 min token TTL — without this
  // refresh, the save fails with a useless "Graph 401" near the end.
  if (res.status === 401) {
    try {
      const fresh = await getToken(true);
      res = await makeReq(fresh);
    } catch { /* fall through to error path below */ }
  }
  if (!res.ok) {
    const err = await res.text();
    throw new Error("Graph " + res.status + ": " + err.slice(0, 200));
  }
  return res.status === 204 ? null : res.json();
}
async function resolveSpIds() {
  // IDs are hardcoded — no Graph API call needed, no Sites.Read.All required.
  return _spIds;
}
// Region settings (pms_regions): which SharePoint library each region's
// project folders go to. Read at most every 5 minutes. Resolves to null when
// they could not be read: signed out the table reads as EMPTY (RLS) and the
// NY row always exists, so an empty list counts as unread too.
let _spRegionsPromise = null, _spRegionsAt = 0;
function loadSpRegions() {
  if (_spRegionsPromise && Date.now() - _spRegionsAt < 5 * 60 * 1000) return _spRegionsPromise;
  _spRegionsAt = Date.now();
  _spRegionsPromise = fetchWithRetry(SUPABASE_URL + "/rest/v1/pms_regions?select=team,enabled,sp_drive_id,sp_library_url",
      { headers: SB_HEADERS }, { label: "pms_regions" })
    .then(r => (r.ok ? r.json() : null))
    .then(rows => (Array.isArray(rows) && rows.length ? rows : null))
    .catch(() => null)
    .then(rows => { if (!rows) _spRegionsPromise = null; return rows; });   // retry next time
  return _spRegionsPromise;
}
// The SharePoint library a project's folder lives in: { driveId, libraryUrl }.
// Its existing folder's library, else its region's own site, else NY: the rule
// in spRegionDrive.js (served by the PMS site, loaded by taskpane.html). Throws
// a readable error when the region settings could not be read and the answer
// is not certainly NY, so nothing is filed into a guessed site.
async function resolveSpIdsFor(project) {
  if (typeof projectSpDriveChecked !== "function") {
    // spRegionDrive.js did not load: only a project already on NY is safe.
    const url = String((project && project.projectFolderUrl) || "");
    if (url && url.startsWith(SP_BASE_URL + "/")) return { driveId: SP_DRIVE_ID_HARDCODED, libraryUrl: SP_BASE_URL };
    throw new Error("Couldn't load the SharePoint site rules. Reload the pane and try again.");
  }
  const regions = await loadSpRegions();
  const pick = projectSpDriveChecked(
    { team: projectTeamOf(project) || "", projectFolderUrl: project && project.projectFolderUrl },
    regions, { driveId: SP_DRIVE_ID_HARDCODED, libraryUrl: SP_BASE_URL });
  return { driveId: pick.driveId, libraryUrl: pick.libraryUrl };
}
// Per-itemId cache for getEmailBodyHtml. Same email saved twice (e.g., retry
// after a transient error) skips the second Graph round-trip — big win on
// retry paths and double-action flows (Save SP then Log as Note in succession).
// Cleared on item switch (loadItemContext).
const _emailBodyCache = new Map();
function clearEmailBodyCache() { _emailBodyCache.clear(); }
// The email's true send date. For ARCHIVED items, emailItem.dateTimeCreated is the
// archive-copy time (a 2021 email can read as 2023), so prefer the internet "Date:"
// header — the real send date Outlook shows. Falls back to dateTimeCreated.
// `itemSnapshot` (optional): the item the caller captured before its awaits,
// as for getEmailBodyHtml.
async function getEmailDateReliable(itemSnapshot) {
  const item = itemSnapshot || emailItem;
  const headerDate = await withTimeout(new Promise(resolve => {
    try {
      if (!item?.getAllInternetHeadersAsync) return resolve("");
      item.getAllInternetHeadersAsync(r => {
        if (r.status !== Office.AsyncResultStatus.Succeeded) return resolve("");
        const m = String(r.value || "").match(/^Date:\s*(.+)$/im);
        resolve(m ? m[1].trim() : "");
      });
    } catch { resolve(""); }
  }), 6000, "");
  if (headerDate) {
    const d = new Date(headerDate);
    if (!isNaN(d.getTime())) return d.toISOString();
  }
  return item?.dateTimeCreated || null;
}

// `itemSnapshot` (optional): the mailbox item captured by the caller before any
// awaits. The save paths pass their snapshot so a fast item-switch mid-save
// can't put a different email's body under the snapshotted header/folder.
// Callers without a snapshot (watchlist, Teams share, date scan) read live.
async function getEmailBodyHtml(token, itemSnapshot) {
  const item = itemSnapshot || Office.context.mailbox.item;
  const msgId = item?.itemId;
  if (msgId && _emailBodyCache.has(msgId)) return _emailBodyCache.get(msgId);

  let body = "";
  // 1) Graph — full-fidelity HTML body.
  try {
    const restId = Office.context.mailbox.convertToRestId(msgId, Office.MailboxEnums.RestVersion.v2_0);
    const data = await graphFetch("GET", "/me/messages/" + restId + "?$select=body", null, token, { timeoutMs: 30000 });
    body = data?.body?.content || "";
  } catch { /* fall through to the Office.js route */ }

  // 2) Office.js fallback — reads the OPEN item's HTML directly, no network, so it
  //    works when the Graph /me/messages fetch fails (the cause of "Email body
  //    could not be retrieved" → empty records). getAsync can fail transiently
  //    right after an item opens, so retry with short backoff.
  if (!body && item?.body?.getAsync) {
    for (let i = 0; i < 3 && !body; i++) {
      body = await withTimeout(new Promise(resolve => {
        try {
          item.body.getAsync(Office.CoercionType.Html, r =>
            resolve(r.status === Office.AsyncResultStatus.Succeeded ? (r.value || "") : ""));
        } catch { resolve(""); }
      }), 8000, "");
      if (!body && i < 2) await new Promise(res => setTimeout(res, 300 * (i + 1)));
    }
  }

  if (body && msgId) _emailBodyCache.set(msgId, body);
  return body;
}

// ── Inline image resolution (for OneNote pages + the PMS email log) ──────────
// Email HTML references embedded images as cid: pointers; the bytes live as
// inline file attachments. OneNote can't read cid: (it needs multipart name:
// parts) and the PMS log needs them as data: URIs — both start from this fetch.
// Everything here is best-effort: on any failure callers keep the original body.
const _inlineImgCache = new Map(); // itemId -> Map<cidLower, {contentType, bytes}>

// List an item's attachments WITHOUT payloads, then fetch bytes for just the
// inline images. The naive `GET /attachments` returns contentBytes — the full
// base64 of EVERY attachment, including the 20MB PDFs that get uploaded
// separately — which was the main cause of slow SharePoint saves ("download
// everything twice"). $select here uses base-attachment properties only;
// contentId lives on the fileAttachment derived type and can't be reliably
// $selected on the base collection, so it comes back with the per-attachment
// GET below (small: inline images only).
const ATT_LIST_SELECT = "?$select=id,name,contentType,size,isInline";
const INLINE_FETCH_CONCURRENCY = 4;
// candidates: [{id}] from the listing. fetchOne(attId) -> full fileAttachment
// (contentBytes + contentId) or null. Returns cid->{contentType,bytes} map.
async function _fetchInlineImageMap(candidates, fetchOne, valueUrlFor, token) {
  const map = new Map();
  for (let i = 0; i < candidates.length; i += INLINE_FETCH_CONCURRENCY) {
    const batch = candidates.slice(i, i + INLINE_FETCH_CONCURRENCY);
    await Promise.all(batch.map(async (c) => {
      try {
        const att = await fetchOne(c.id);
        if (!att) return;
        const cid = String(att.contentId || "").replace(/[<>]/g, "").trim().toLowerCase();
        if (!cid) return;
        let bytes = att.contentBytes ? toBytesFromBase64(att.contentBytes) : null;
        if (!bytes) {
          const r = await fetchWithRetry(valueUrlFor(c.id),
            { headers: { "Authorization": "Bearer " + token } }, { label: "graph inline img $value" });
          if (r.ok) bytes = new Uint8Array(await r.arrayBuffer());
        }
        if (bytes) map.set(cid, { contentType: att.contentType, bytes });
      } catch (e) { console.warn("[inline-img] single fetch failed:", e.message); }
    }));
  }
  return map;
}

async function getInlineImagesForEmail(token) {
  const item = Office.context.mailbox.item;
  const itemId = item?.itemId;
  if (itemId && _inlineImgCache.has(itemId)) return _inlineImgCache.get(itemId);
  try {
    const restId = Office.context.mailbox.convertToRestId(itemId, Office.MailboxEnums.RestVersion.v2_0);
    const attData = await graphFetch("GET", "/me/messages/" + restId + "/attachments" + ATT_LIST_SELECT, null, token);
    const candidates = (attData?.value || []).filter(att =>
      att["@odata.type"] === "#microsoft.graph.fileAttachment" &&
      att.isInline && (att.contentType || "").startsWith("image/"));
    const map = await _fetchInlineImageMap(
      candidates,
      (attId) => graphFetch("GET", "/me/messages/" + restId + "/attachments/" + attId, null, token),
      (attId) => "https://graph.microsoft.com/v1.0/me/messages/" + restId + "/attachments/" + attId + "/$value",
      token
    );
    // Cache ONLY on a successful listing. Caching the empty map from a
    // transient failure used to strip inline images from every subsequent
    // save of this email for the rest of the session.
    if (itemId) _inlineImgCache.set(itemId, map);
    return map;
  } catch (e) {
    console.warn("[inline-img] fetch failed:", e.message);
    return new Map();
  }
}

// Best-effort raster downscale to keep the email log light + fit OneNote's 4MB
// cap. Returns the ORIGINAL bytes if the canvas path is unavailable or doesn't help.
const INLINE_IMG_MAX_DIM = 1500;
async function downscaleInlineImage(bytes, contentType) {
  try {
    if (typeof createImageBitmap !== "function") return { bytes, contentType };
    const bmp = await createImageBitmap(new Blob([bytes], { type: contentType }));
    const longEdge = Math.max(bmp.width, bmp.height);
    const scale = Math.min(1, INLINE_IMG_MAX_DIM / longEdge);
    if (scale >= 1 && bytes.length <= 300000) { if (bmp.close) bmp.close(); return { bytes, contentType }; }
    const w = Math.max(1, Math.round(bmp.width * scale));
    const h = Math.max(1, Math.round(bmp.height * scale));
    let blob;
    if (typeof OffscreenCanvas === "function") {
      const cv = new OffscreenCanvas(w, h);
      cv.getContext("2d").drawImage(bmp, 0, 0, w, h);
      blob = await cv.convertToBlob({ type: "image/jpeg", quality: 0.72 });
    } else {
      const cv = document.createElement("canvas");
      cv.width = w; cv.height = h;
      cv.getContext("2d").drawImage(bmp, 0, 0, w, h);
      blob = await new Promise(res => cv.toBlob(res, "image/jpeg", 0.72));
    }
    if (bmp.close) bmp.close();
    if (!blob) return { bytes, contentType };
    const out = new Uint8Array(await blob.arrayBuffer());
    return out.length < bytes.length ? { bytes: out, contentType: "image/jpeg" } : { bytes, contentType };
  } catch (e) {
    console.warn("[inline-img] downscale failed:", e.message);
    return { bytes, contentType };
  }
}

function _bytesToBase64(bytes) {
  let bin = "";
  for (let i = 0; i < bytes.length; i += 0x8000) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  }
  return btoa(bin);
}

// Run an async replacer over every regex match (String.replace can't await).
async function replaceAsyncAddin(str, regex, asyncFn) {
  const collected = [];
  str.replace(regex, (...a) => { collected.push(a); return ""; });
  const reps = await Promise.all(collected.map(a => asyncFn(...a)));
  let i = 0;
  return str.replace(regex, () => reps[i++]);
}

// Matches src="cid:..." / src='cid:...' (quote-aware via the \1 backreference).
const cidSrcRe = () => /src\s*=\s*(["'])cid:([^"']+)\1/gi;

// Email log: replace cid: refs with downscaled data: URIs so images render in the
// PMS email viewer. Caps total embedded size; anything over stays a cid (the
// full-res original is in SharePoint).
const INLINE_LOG_TOTAL_CAP = 6 * 1024 * 1024;
async function embedInlineImagesAsDataUris(html, token) {
  if (!html || !/src\s*=\s*["']cid:/i.test(html)) return html;
  const imgs = await getInlineImagesForEmail(token);
  if (!imgs || imgs.size === 0) return html;
  let total = 0;
  const done = new Map();
  return await replaceAsyncAddin(html, cidSrcRe(), async (m, q, rawCid) => {
    const cid = String(rawCid).replace(/[<>]/g, "").trim().toLowerCase();
    const img = imgs.get(cid);
    if (!img) return m;
    if (done.has(cid)) return done.get(cid);
    const ds = await downscaleInlineImage(img.bytes, img.contentType);
    if (total + ds.bytes.length > INLINE_LOG_TOTAL_CAP) return m;
    total += ds.bytes.length;
    const rep = `src=${q}data:${ds.contentType};base64,${_bytesToBase64(ds.bytes)}${q}`;
    done.set(cid, rep);
    return rep;
  });
}

// Sweep variant of the inline-image resolver: works on an ARBITRARY message
// (base + Graph id), not the currently-open Office item, so bulk filing can
// restore inline photos too. Skips tiny images (signature logos, <10KB) — they
// only clutter and would slow a big backfill (most emails carry a cid: logo).
// Bodies land in pms_project_emails (the table), not the slimmed inline blob,
// so this stays clear of the write-contention path the defer fix solved.
const INLINE_IMG_MIN_BYTES = 10000;
async function getInlineImagesForMessageId(base, gid, token) {
  try {
    // Same $select strategy as getInlineImagesForEmail — never pull every
    // attachment's contentBytes just to find the inline photos.
    const attData = await graphFetch("GET", base + "/messages/" + gid + "/attachments" + ATT_LIST_SELECT, null, token);
    const candidates = (attData?.value || []).filter(att =>
      att["@odata.type"] === "#microsoft.graph.fileAttachment" &&
      att.isInline && (att.contentType || "").startsWith("image/") &&
      (att.size || 0) > INLINE_IMG_MIN_BYTES);   // skip tiny logos
    return await _fetchInlineImageMap(
      candidates,
      (attId) => graphFetch("GET", base + "/messages/" + gid + "/attachments/" + attId, null, token),
      (attId) => "https://graph.microsoft.com/v1.0" + base + "/messages/" + gid + "/attachments/" + attId + "/$value",
      token
    );
  } catch (e) {
    console.warn("[inline-img sweep] fetch failed:", e.message);
    return new Map();
  }
}

// Embed a pre-fetched cid->bytes map into HTML as downscaled data: URIs. Same
// cap/downscale rules as embedInlineImagesAsDataUris, but takes the map so the
// sweep fetches once per message. cid refs without a (substantial) image stay as-is.
async function embedInlineImagesFromMap(html, imgs) {
  if (!html || !imgs || imgs.size === 0 || !/src\s*=\s*["']cid:/i.test(html)) return html;
  let total = 0;
  const done = new Map();
  return await replaceAsyncAddin(html, cidSrcRe(), async (m, q, rawCid) => {
    const cid = String(rawCid).replace(/[<>]/g, "").trim().toLowerCase();
    const img = imgs.get(cid);
    if (!img) return m;
    if (done.has(cid)) return done.get(cid);
    const ds = await downscaleInlineImage(img.bytes, img.contentType);
    if (total + ds.bytes.length > INLINE_LOG_TOTAL_CAP) return m;
    total += ds.bytes.length;
    const rep = `src=${q}data:${ds.contentType};base64,${_bytesToBase64(ds.bytes)}${q}`;
    done.set(cid, rep);
    return rep;
  });
}

// OneNote: rewrite cid: -> name:imgN and return the binary parts for a multipart
// create-page POST. Honors OneNote's ~4MB request / 30-image limits.
const ONENOTE_TOTAL_CAP = 3.5 * 1024 * 1024;
async function rewriteCidToOneNoteParts(html, imgs) {
  const parts = [];
  if (!html || !imgs || imgs.size === 0) return { html, parts };
  let total = 0, idx = 0;
  const named = new Map();
  const out = await replaceAsyncAddin(html, cidSrcRe(), async (m, q, rawCid) => {
    const cid = String(rawCid).replace(/[<>]/g, "").trim().toLowerCase();
    const img = imgs.get(cid);
    if (!img) return m;
    if (named.has(cid)) return `src=${q}name:${named.get(cid)}${q}`;
    if (parts.length >= 28) return m;
    const ds = await downscaleInlineImage(img.bytes, img.contentType);
    if (total + ds.bytes.length > ONENOTE_TOTAL_CAP) return m;
    total += ds.bytes.length;
    const name = "img" + (idx++);
    named.set(cid, name);
    parts.push({ name, bytes: ds.bytes, contentType: ds.contentType });
    return `src=${q}name:${name}${q}`;
  });
  return { html: out, parts };
}

// ── RELIABLE PLAIN-TEXT BODY ─────────────────────────────────────────────────
// Office's item.body.getAsync fails transiently right after an item opens
// (status Failed, especially in new Outlook / OWA) — the cause of "signature
// extraction only works the second or third time I open the email". Retry
// with short backoff, then fall back to the Graph body (already cached per
// item for the filing flow) stripped to plain text. Returns null when every
// route failed; "" is a genuinely empty body.
async function getBodyTextReliable(item, attempts = 3) {
  for (let i = 0; i < attempts; i++) {
    const text = await withTimeout(new Promise(resolve => {
      try {
        if (!item?.body?.getAsync) return resolve(null);
        item.body.getAsync(Office.CoercionType.Text, r =>
          resolve(r.status === Office.AsyncResultStatus.Succeeded ? (r.value || "") : null));
      } catch { resolve(null); }
    }), 8000, null);
    if (text !== null) return text;
    if (i < attempts - 1) await new Promise(res => setTimeout(res, 300 * (i + 1)));
  }
  // Graph fallback — getEmailBodyHtml reads the CURRENT mailbox item, so only
  // use it if the pane hasn't switched to a different email meanwhile.
  try {
    if (Office.context.mailbox.item?.itemId !== item?.itemId) return null;
    const token = await getToken();
    const html = await getEmailBodyHtml(token);
    if (html) return htmlToPlainText(html);
  } catch (e) {
    console.info("[body] Graph fallback failed:", e.message);
  }
  return null;
}

function htmlToPlainText(html) {
  const t = String(html || "")
    .replace(/<style[\s\S]*?<\/style>/gi, "")
    .replace(/<script[\s\S]*?<\/script>/gi, "")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|div|tr|li|h[1-6]|table)>/gi, "\n")
    .replace(/<[^>]+>/g, "");
  const decoder = document.createElement("textarea");
  decoder.innerHTML = t; // entity decode — tags already stripped above
  return decoder.value.replace(/ /g, " ");
}

// In-memory idempotency cache for OneNote page creation (5-minute TTL).
// Prevents duplicate pages when a 5xx response masks a server-side success
// and the retry loop reposts. Keyed by url + html-prefix hash.
const _addinOneNoteCache = new Map();
const ADDIN_ONENOTE_DEDUP_TTL_MS = 5 * 60 * 1000;
function _hashOneNoteReq(url, html) {
  let h = 2166136261;
  const s = url + "|" + html.slice(0, 2000);
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return (h >>> 0).toString(36);
}

// Phase 3: compress HTML email body to base64 deflate before storing in the
// project record. Identical implementation to PMS so records are interchangeable.
// Logs a clear warning when compression fails non-trivially (i.e., we had real
// HTML to compress but couldn't), so failures don't silently produce empty
// bodyHtmlCompressed fields the user later sees as "Live-fetched only".
// ─── WEEKLY SAVE STREAK ──────────────────────────────────────────────────────
// Variable rewards on round numbers — most saves get the standard "✓ Filed"
// confirmation; only milestone counts (10/25/50/100 per week) trigger the
// celebration. Per-device counter via localStorage; cross-device sync would
// need a Supabase write per save and isn't worth it for a fun nudge.
const SAVE_STREAK_KEY = "setty_pms_save_streak_v1";

// ─── AEC FLAVOR PACK ────────────────────────────────────────────────────────
// Personality strings for the add-in. Goal: rare, varied, AEC-aware.
// Frequent repetition kills the charm, so quips rotate randomly and ambient
// ones fire at low probability (~8%). Plain "⏳ Saving…" is in the saving pool
// so ~1 in 8 saves gets the boring version, which keeps the rest feeling like
// nice surprises rather than wallpaper.
const SAVING_QUIPS = [
  "⏳ Saving…",
  "🏗️ Notarizing the email…",
  "📐 Calibrating documentation gravity…",
  "📁 Filing with extreme precision…",
  "🎯 Threading into the project record…",
  "📋 Asking the project record very politely…",
  "🔧 Tightening a metaphorical bolt…",
  "🗂️ Cross-referencing the master plan…",
];
const EMAIL_OPEN_QUIPS = [
  "*googly eyes* this one looks important",
  "*adjusts hard hat*",
  "*applies clipboard authority*",
  "*measures email* yep, that's definitely an email",
  "*examines metadata thoughtfully*",
  "*target acquired*",
  "*cross-references the master plan*",
  "*tightens a metaphorical bolt*",
  "*nods sagely*",
  "*consults the AIA standard for this exact moment*",
  "*sniffs for change orders*",
];
const MILESTONE_QUIPS_10 = [
  "🎉 10 saved{name}! That's a respectable start.",
  "🎉 10 emails — foundation of project memory laid.",
  "🎉 10 down — documenting like a court reporter on caffeine.",
  "🎉 10 saved! Future-You will send a thank-you note.",
  "🎉 10 emails — measure twice, file once. You're doing both.",
];
const MILESTONE_QUIPS_25 = [
  "🔥 25 this week{name} — strong rhythm!",
  "🔥 25 saved — architects are jealous of your filing game.",
  "🔥 25 emails — the project record gods are pleased.",
  "🔥 25 down — your project history is becoming legendary.",
  "🔥 25 emails — fixing project memory one save at a time.",
];
const MILESTONE_QUIPS_50 = [
  "🚀 50 emails{name} — on a roll!",
  "🚀 50 saved! At this rate you'll need a bigger SharePoint folder.",
  "🚀 50 — basically the project's official scribe at this point.",
  "🚀 50 — *applies extra clipboard authority*",
  "🚀 50 emails! Documentation icon status: confirmed.",
];
const MILESTONE_QUIPS_100 = [
  "🏆 100 emails — legendary week{name}!",
  "🏆 100 saved — you're now the project archivist. Update LinkedIn.",
  "🏆 100 emails — Setty docs hall of fame.",
  "🏆 100 — you've crossed from 'PM' to 'librarian'.",
  "🏆 100 — enough record to write an entire AIA standard.",
];
const STREAK_THRESHOLDS = [
  { count: 10,  pool: MILESTONE_QUIPS_10 },
  { count: 25,  pool: MILESTONE_QUIPS_25 },
  { count: 50,  pool: MILESTONE_QUIPS_50 },
  { count: 100, pool: MILESTONE_QUIPS_100 },
];

// Pep quips fired when a NEW milestone is saved (from a date chip or "New
// Milestone" form). Different vibe than the email-save quips — these are about
// commitment to a future date, so the encouragement leans toward "you got this".
const NEW_MILESTONE_QUIPS = [
  "📌 Locked in — keeping it on point!",
  "🎯 Don't forget about this one!",
  "📅 Milestone pinned — Future-You is grateful.",
  "📐 New dot on the project timeline.",
  "🗓️ Marked. Move with confidence.",
  "⏰ This one's on the radar now.",
  "✅ Date noted, project record updated.",
  "🔔 Milestone in the books.",
];

// Combinatorial silly-word generator (Claude Code style). With ~17 verbs ×
// ~10 nouns × 9 emojis = 1,530+ unique combos, daily users will rarely see
// the same one twice — much fresher than a curated pool alone.
const SILLY_VERBS = [
  "Frobnicating", "Hatching", "Pondering", "Cogitating", "Wrangling",
  "Marinating", "Conjuring", "Reticulating", "Burnishing", "Spelunking",
  "Quibbling", "Caboodling", "Bamboozling", "Filibustering", "Spellbinding",
  "Hornswoggling", "Yarning",
];
const SILLY_NOUNS = [
  "the email", "the metadata", "the project entropy", "the docu-mojo",
  "the timestamps", "the bytes", "the cosmic file order",
  "the project chunkings", "the file vibes", "the AEC ether",
];
const SILLY_EMOJI = ["🛠️", "🪄", "🌀", "🎩", "🧙", "🦴", "🐌", "🪅", "✨"];

function generateSillySavingMessage() {
  const e = SILLY_EMOJI[Math.floor(Math.random() * SILLY_EMOJI.length)];
  const v = SILLY_VERBS[Math.floor(Math.random() * SILLY_VERBS.length)];
  const n = SILLY_NOUNS[Math.floor(Math.random() * SILLY_NOUNS.length)];
  return `${e} ${v} ${n}…`;
}

// First name from the Outlook profile ("Sara Arias" → "Sara") — free
// personalization, no extra permissions. Quips embed "{name}" where ", First"
// reads naturally; if the profile is unavailable the token collapses to "".
function addinFirstName() {
  try {
    const dn = (Office.context.mailbox.userProfile.displayName || "").trim();
    return dn ? dn.split(/\s+/)[0] : "";
  } catch (_) { return ""; }
}
function pickQuip(pool) {
  const n = addinFirstName();
  return pool[Math.floor(Math.random() * pool.length)]
    .replace(/\{name\}/g, n ? ", " + n : "");
}

// Lazy-load canvas-confetti on first celebration. Saves the ~5KB download
// (and parse cost) on every pane open for users who never hit a milestone.
// Browser caches the script after first load, so subsequent celebrations
// are instant. Returns a Promise<boolean> — true when ready, false on load error.
let _confettiLoadPromise = null;
function loadConfetti() {
  if (typeof confetti === "function") return Promise.resolve(true);
  if (_confettiLoadPromise) return _confettiLoadPromise;
  _confettiLoadPromise = new Promise(resolve => {
    const s = document.createElement("script");
    s.src = "https://cdn.jsdelivr.net/npm/canvas-confetti@1.9.3/dist/confetti.browser.min.js";
    s.onload = () => resolve(true);
    s.onerror = () => { _confettiLoadPromise = null; resolve(false); }; // allow retry next time
    document.head.appendChild(s);
  });
  return _confettiLoadPromise;
}

// Saving message picker — ~30% chance of a freshly-generated silly combo,
// otherwise pulls from the curated pool. The dual layer keeps things from
// getting stale even for users who save dozens of emails a day.
function pickSavingMessage() {
  if (Math.random() < 0.3) return generateSillySavingMessage();
  return pickQuip(SAVING_QUIPS);
}

// Time-of-day greeting — first save of the day gets a personalized line
// appended to the post-save card. Each slot has multiple variants so daily
// users see something different. Lunch and afternoon slots include break
// reminders, since those are the hours people actually skip breaks.
const TIME_GREETINGS = {
  morning: [
    "☕ Morning{name} — first file of the day. Strong start.",
    "☕ Filing before 10am{name}? Disciplined.",
    "🌅 Bright and early{name}. Project record blessed.",
  ],
  lateBreakfast: [
    "🥐 Late breakfast filing{name}. Solid.",
    "🥐 Pre-lunch productivity. Building momentum{name}.",
    "🍵 Mid-morning groove{name}. Nice pace.",
  ],
  lunch: [
    "🥪 Lunchtime filing{name} — but eat something too, ok?",
    "🥪 Filing while you eat{name}? AEC heroics. Don't forget the food.",
    "🥗 Lunch-hour documentation{name}. Hydrate too.",
    "🍴 Filing through lunch{name}? At least step away from the screen for 5.",
  ],
  afternoon: [
    "📊 Mid-afternoon focus. Respect{name}.",
    "🧘 Afternoon files going in{name} — also: stand up, stretch, water?",
    "📊 3pm momentum{name}. You've earned a 5-min break soon.",
    "👀 Eyes off the screen for a sec{name}? Then back to it.",
    "☕ Mid-afternoon{name} — second coffee window is officially open.",
  ],
  evening: [
    "🌅 Evening filing{name} — wrapping up clean.",
    "🌅 End-of-day cleanup{name}. Tomorrow-You says thanks.",
    "🌇 Closing the loop on today{name}. Nice.",
  ],
  lateEvening: [
    "🌙 9-to-9 day{name}? Thanks for the dedication.",
    "🌙 Past 7pm{name}? Make sure dinner happened.",
    "🌃 Evening shift respect{name}.",
  ],
  lateNight: [
    "🦉 Filing past 10pm{name} — admirable. Sleep is also good.",
    "🌙 Late shift respect{name}. Set a hard stop?",
    "🦉 The owl hours{name}. Don't let this become a habit.",
  ],
};
function timeOfDayGreeting() {
  const h = new Date().getHours();
  let pool;
  if (h >= 5  && h < 10) pool = TIME_GREETINGS.morning;
  else if (h >= 10 && h < 12) pool = TIME_GREETINGS.lateBreakfast;
  else if (h >= 12 && h < 14) pool = TIME_GREETINGS.lunch;
  else if (h >= 14 && h < 17) pool = TIME_GREETINGS.afternoon;
  else if (h >= 17 && h < 19) pool = TIME_GREETINGS.evening;
  else if (h >= 19 && h < 22) pool = TIME_GREETINGS.lateEvening;
  else if (h >= 22)           pool = TIME_GREETINGS.lateNight;
  else pool = ["🌌 Filing at " + h + ":00? You're a different kind of person. Respect."];
  return pickQuip(pool);
}

const LAST_SAVE_DATE_KEY = "setty_pms_last_save_date_v1";
let _pendingDayGreeting = "";
let _pendingContentQuip = "";

// Content-aware quips — fire on save when the subject contains specific
// keywords. ~30% chance per match so they stay surprising. Active voice
// makes the tool read like it's commenting on the email, not just labeling it.
const CONTENT_AWARE_QUIPS = [
  { pattern: /\basap\b/i,                              quip: "👀 the magic word, archived" },
  { pattern: /\bdeadline\b/i,                          quip: "🎯 deadline noted" },
  { pattern: /\bthank ?you\b|\bthanks\b/i,             quip: "📩 a thank-you, catalogued" },
  { pattern: /\burgent\b|\btime[- ]sensitive\b/i,      quip: "🚨 urgency, archived" },
  { pattern: /\bapprov(ed|al)\b/i,                     quip: "✅ approval, preserved" },
  { pattern: /\brfi\b|\brfi[- ]?\d+\b/i,               quip: "🔵 RFI logged in the official record" },
  { pattern: /\bsubmittal\b/i,                         quip: "📋 submittal, tracked" },
  { pattern: /\bchange order\b|\bco[- ]?\d{2,}\b/i,    quip: "💰 change order, noted" },
  { pattern: /\bdelay(ed)?\b|\bbehind schedule\b/i,    quip: "⏳ delay, on the record" },
  { pattern: /\bmeeting\b/i,                           quip: "🪑 meeting evidence captured" },
  { pattern: /\binvoice\b|\bpayment\b/i,               quip: "💵 financial trail extended" },
  { pattern: /\bsigned?\b|\bsignature\b/i,             quip: "✒️ signed, sealed, filed" },
];
function detectContentQuip(text) {
  if (!text) return "";
  for (const { pattern, quip } of CONTENT_AWARE_QUIPS) {
    if (pattern.test(text)) {
      // 30% probability per match — rare enough to feel discovered, frequent
      // enough that users with relevant emails actually see them.
      return Math.random() < 0.3 ? quip : "";
    }
  }
  return "";
}

// Age-based quip — saving an email older than ~6 months is rare enough to
// always fire when it happens. Plays into the project archivist vibe.
function detectAgeQuip() {
  if (!emailItem?.dateTimeCreated) return "";
  const ageDays = (Date.now() - new Date(emailItem.dateTimeCreated).getTime()) / 86400000;
  if (ageDays >= 180) return "🗿 ancient artifact filed for posterity";
  return "";
}

// Seasonal confetti modifiers — applied on top of the base confetti config
// during celebrations. Snowflakes in December, hearts on Valentine's,
// patriotic on July 4, etc. Returns null on ordinary days so the standard
// confetti palette runs. confetti.shapeFromText was added in v1.6+.
function getSeasonalConfettiOpts() {
  if (typeof confetti !== "function") return null;
  const d = new Date();
  const m = d.getMonth(); // 0-indexed
  const day = d.getDate();
  if (m === 11) {
    // December — snowflakes all month for that holiday vibe.
    return {
      colors: ["#ffffff", "#e3f2fd", "#bbdefb", "#90caf9"],
      shapes: [confetti.shapeFromText({ text: "❄️", scalar: 2 })],
      scalar: 1.6,
    };
  }
  if (m === 0 && day === 1) {
    // New Year's Day — gold/silver/pink/cyan party palette.
    return { colors: ["#ffd700", "#c0c0c0", "#ff6b9d", "#6bd4ff"] };
  }
  if (m === 1 && day === 14) {
    // Valentine's Day — hearts.
    return {
      colors: ["#ff3a7a", "#ff6b9d", "#ffb3c6", "#ffffff"],
      shapes: [confetti.shapeFromText({ text: "❤️", scalar: 2 })],
      scalar: 2,
    };
  }
  if (m === 6 && day === 4) {
    // July 4 — red/white/blue stars.
    return {
      colors: ["#bf0a30", "#ffffff", "#002868"],
      shapes: ["star", "circle"],
    };
  }
  if (m === 9 && day === 31) {
    // Halloween — orange & black.
    return { colors: ["#ff7518", "#000000", "#8a2be2", "#ffd700"] };
  }
  return null;
}
function consumeFirstSaveOfDay() {
  try {
    const today = new Date().toISOString().slice(0, 10);
    const last = localStorage.getItem(LAST_SAVE_DATE_KEY);
    if (last !== today) {
      localStorage.setItem(LAST_SAVE_DATE_KEY, today);
      return true;
    }
  } catch {}
  return false;
}

// Rare ambient observation under the email preview. Low probability (~8%) so
// it lands like a wink, not wallpaper. Skipped for calendar appointments
// (currentItemKind === "appointment") since the vibe doesn't fit.
function maybeShowAecQuip() {
  const line = document.getElementById("aecQuipLine");
  if (!line) return;
  if (!emailItem || currentItemKind === "appointment") {
    line.style.display = "none";
    return;
  }
  if (Math.random() < 0.08) {
    line.textContent = pickQuip(EMAIL_OPEN_QUIPS);
    line.style.display = "block";
  } else {
    line.style.display = "none";
  }
}

function _weekStartISO() {
  // Monday-anchored ISO week. Anyone working a Sun-Sat week feels off-by-one
  // for one day; switch the offset math if the firm prefers Sunday start.
  const d = new Date();
  const day = d.getDay(); // 0=Sun..6=Sat
  const offset = day === 0 ? -6 : 1 - day;
  d.setDate(d.getDate() + offset);
  return d.getFullYear() + "-" + String(d.getMonth()+1).padStart(2,"0") + "-" + String(d.getDate()).padStart(2,"0");
}

// First-ever save gets a one-time over-the-top welcome. Fires exactly once per
// device (localStorage flag), independent of the weekly streak counter. Marks
// the *transition* from "haven't done this yet" → "now I'm a person who does this."
const FIRST_SAVE_KEY = "setty_pms_first_save_done_v1";
function _isFirstSaveEver() {
  try { return !localStorage.getItem(FIRST_SAVE_KEY); } catch { return false; }
}
function _markFirstSaveDone() {
  try { localStorage.setItem(FIRST_SAVE_KEY, "1"); } catch {}
}

// ── PMS "filed" category chips ────────────────────────────────────────────────
// Stamp the OPEN email with TWO Outlook categories when it's filed — a generic
// "Tracked to PMS" status chip + a per-project "📁 <Project>" chip — mirroring the
// Dynamics "Tracked to Dynamics 365" + regarding-record look. Filed mail is then
// visible at a glance in the inbox (desktop + web). Uses the add-in's existing
// ReadWriteMailbox permission (no Graph, no extra consent); open-item only. Needs
// Mailbox requirement set 1.8; no-ops on older clients. Bulk-sweep tagging
// (arbitrary messages → Graph → Mail.ReadWrite re-consent) is a follow-up.
const PMS_TRACKED_CATEGORY = "Tracked to PMS"; // generic status chip
const PMS_TRACKED_COLOR = "Preset7";           // blue
const PMS_PROJECT_PREFIX = "📁 ";              // per-project chip, e.g. "📁 Homeport II"
const PMS_PROJECT_COLOR = "Preset5";           // teal
let _lastStampedKey = ""; // guards the stamp from re-running per item/project view
function _categoriesSupported() {
  try {
    return !!(Office.context.mailbox.item
      && Office.context.requirements
      && Office.context.requirements.isSetSupported("Mailbox", "1.8")
      && Office.context.mailbox.item.categories
      && Office.context.mailbox.masterCategories);
  } catch (e) { return false; }
}
function _officeP(fn) {
  return new Promise((resolve, reject) => {
    try {
      fn(res => {
        if (res && res.status === Office.AsyncResultStatus.Succeeded) resolve(res.value);
        else reject(new Error(res && res.error ? res.error.message : "Office async failed"));
      });
    } catch (e) { reject(e); }
  });
}
async function _ensureAndAddCategory(catName, color) {
  const onItem = await _officeP(cb => Office.context.mailbox.item.categories.getAsync(cb));
  if ((onItem || []).some(c => c.displayName === catName)) return; // already on this item
  const master = await _officeP(cb => Office.context.mailbox.masterCategories.getAsync(cb));
  if (!(master || []).some(c => c.displayName === catName)) {
    // Must exist in the master list (with a color) or newer Outlook won't render it.
    try {
      await _officeP(cb => Office.context.mailbox.masterCategories.addAsync(
        [{ displayName: catName, color: Office.MailboxEnums.CategoryColor[color] }], cb));
    } catch (e) { /* added concurrently / already exists — fine */ }
  }
  await _officeP(cb => Office.context.mailbox.item.categories.addAsync([catName], cb));
}
async function stampProjectCategory(project) {
  if (!project || !_categoriesSupported()) return;
  const label = (project.name || project.projectNumber || "").trim();
  try {
    await _ensureAndAddCategory(PMS_TRACKED_CATEGORY, PMS_TRACKED_COLOR);                    // "Tracked to PMS"
    if (label) await _ensureAndAddCategory(PMS_PROJECT_PREFIX + label, PMS_PROJECT_COLOR);   // "📁 <Project>"
  } catch (e) {
    console.warn("[pms-category] stamp failed:", e.message);
  }
}

function recordSaveAndCelebrate() {
  void stampProjectCategory(selectedProject); // tag the just-filed email with its project chip
  // Check first-save BEFORE bumping the weekly counter so the welcome fires
  // even if this is also weekly-count #1.
  const isFirstEver = _isFirstSaveEver();
  if (isFirstEver) _markFirstSaveDone();

  const weekStart = _weekStartISO();
  let state = { weekStart, count: 0 };
  try {
    const raw = localStorage.getItem(SAVE_STREAK_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && parsed.weekStart === weekStart) state = parsed;
    }
  } catch { /* corrupt storage — start fresh */ }
  state.count = (state.count || 0) + 1;
  try { localStorage.setItem(SAVE_STREAK_KEY, JSON.stringify(state)); } catch {}

  // First save of the day — append a small greeting to the post-save card.
  // Read by refreshEmailSavedIndicator and cleared after one use.
  if (consumeFirstSaveOfDay()) _pendingDayGreeting = timeOfDayGreeting();

  // Content-aware + age-aware quips. Age wins when present — it's a much
  // rarer event (saving a 6+ month old email) and deserves the spotlight.
  const ageQuip = detectAgeQuip();
  const contentQuip = detectContentQuip(emailItem?.subject || "");
  _pendingContentQuip = ageQuip || contentQuip;

  if (isFirstEver) {
    triggerFirstSaveCelebration();
    return; // skip weekly thresholds; first-save is the headline.
  }
  const hit = STREAK_THRESHOLDS.find(t => t.count === state.count);
  if (hit) triggerCelebration(pickQuip(hit.pool));
}

// Fireworks-style burst pattern — two columns of bursts firing alternately for
// 2.5s, then a finale. The mix of star and circle shapes plus larger scalar
// makes it visually distinct from the standard milestone celebration.
function triggerFirstSaveCelebration() {
  const message = "🎊 First save! Welcome to the project record club 🎊";
  const toast = document.getElementById("celebrationToast");
  if (toast) {
    toast.textContent = message;
    toast.classList.remove("show", "first-save");
    void toast.offsetWidth;
    toast.classList.add("show", "first-save");
    clearTimeout(triggerCelebration._t);
    triggerCelebration._t = setTimeout(() => {
      toast.classList.remove("show", "first-save");
    }, 5000);
  }
  // Lazy-load confetti on first celebration. The fireworks pattern starts
  // once it resolves; toast/animation above is unaffected.
  loadConfetti().then(ok => {
    if (!ok || typeof confetti !== "function") return;
    const duration = 2500;
    const animationEnd = Date.now() + duration;
    const seasonal = getSeasonalConfettiOpts() || {};
    const defaults = { startVelocity: 32, spread: 360, ticks: 80, zIndex: 9999, scalar: 1.1, ...seasonal };
    const rand = (min, max) => Math.random() * (max - min) + min;
    const interval = setInterval(() => {
      const timeLeft = animationEnd - Date.now();
      if (timeLeft <= 0) { clearInterval(interval); return; }
      const particleCount = 60 * (timeLeft / duration);
      confetti({ ...defaults, particleCount, origin: { x: rand(0.1, 0.3), y: rand(0, 0.4) } });
      confetti({ ...defaults, particleCount, origin: { x: rand(0.7, 0.9), y: rand(0, 0.4) } });
    }, 200);
    // Big finale a beat after the rolling bursts end — mixed shapes for variety.
    setTimeout(() => {
      confetti({ particleCount: 160, spread: 110, startVelocity: 50, origin: { y: 0.55 }, scalar: 1.3, shapes: ["star", "circle"], ...seasonal });
    }, duration + 80);
  });
}

function triggerCelebration(message) {
  const toast = document.getElementById("celebrationToast");
  if (toast) {
    toast.textContent = message;
    // Force reflow so the .show transition fires even if a previous toast
    // is still in-flight (e.g., rapid back-to-back milestone hits).
    toast.classList.remove("show");
    void toast.offsetWidth;
    toast.classList.add("show");
    clearTimeout(triggerCelebration._t);
    triggerCelebration._t = setTimeout(() => {
      toast.classList.remove("show");
    }, 2800);
  }
  // Lazy-load confetti on first celebration. Toast above is sync; confetti
  // arrives a beat later — actually feels more dramatic.
  loadConfetti().then(ok => {
    if (!ok || typeof confetti !== "function") return;
    // Two bursts a beat apart — feels more alive than one big shot.
    // Seasonal opts layer on top (snowflakes in Dec, hearts on Valentine's, etc.)
    const seasonal = getSeasonalConfettiOpts() || {};
    confetti({ particleCount: 80, spread: 75, startVelocity: 35, origin: { y: 0.55 }, scalar: 0.85, ...seasonal });
    setTimeout(() => confetti({ particleCount: 50, spread: 110, startVelocity: 28, origin: { y: 0.45 }, scalar: 0.7, ...seasonal }), 220);
  });
}

function compressHtmlAddin(html) {
  if (!html) return "";
  if (typeof pako === "undefined") {
    console.warn("compressHtmlAddin: pako library not loaded — email will save with empty bodyHtmlCompressed and require live-fetch on view");
    return "";
  }
  try {
    const deflated = pako.deflate(html, { level: 6 });
    let binary = "";
    const CHUNK = 0x8000;
    for (let i = 0; i < deflated.length; i += CHUNK) {
      binary += String.fromCharCode.apply(null, deflated.subarray(i, i + CHUNK));
    }
    return btoa(binary);
  } catch (e) {
    console.warn("compressHtmlAddin failed for", html.length, "chars:", e);
    return "";
  }
}
// ─── SP / EMAIL HELPERS ──────────────────────────────────────────────────────
const SP_BASE_URL = "https://setty.sharepoint.com/sites/NYCProjects/Project%20Document%20Library";
// decodeURIComponent that tolerates already-decoded URLs. SharePoint folder
// names legitimately carry a literal "%": AEC submission sets are named
// "100% CD", "50% DD", "2024-10-24_Revised 100% CD Submission", and email
// folders inherit the subject line, which is not stripped of "%". Folder
// URLs reach us already decoded on several routes (URLSearchParams.get()
// decodes a ?folder= param once, and the Overview folder box is a free-text
// paste). A second decode then throws URIError("URI malformed") and takes
// the whole caller down. Decode RUNS of well-formed escapes so a bare "%"
// survives, decoding each run as a unit to keep multi-byte sequences
// (%E2%80%93) intact. Returns decodeURIComponent()'s exact result whenever
// that succeeds, so every path that works today is byte-for-byte unchanged.
function safeDecodeFolderUrl(u) {
  const s = String(u || "");
  try { return decodeURIComponent(s); } catch (e) {}
  return s.replace(/(?:%[0-9A-Fa-f]{2})+/g, function (run) {
    try { return decodeURIComponent(run); } catch (e2) { return run; }
  });
}

function encodeDrivePath(path) {
  return String(path || "")
    .split("/")
    .filter(Boolean)
    .map(p => encodeURIComponent(p))
    .join("/");
}
// Create a folder if it is missing. conflictBehavior is "fail": an existing
// folder answers 409 and is left exactly as it is. Never "replace" here: on
// current Graph that can delete the folder and recreate it empty.
// Retries transient failures and logs non-OK responses — a silently failed
// create used to surface later as confusing 404s on the uploads into it.
// Still never throws: the subsequent upload is the authoritative failure signal.
// Throws when SharePoint did not create the folder: a caller that went on
// regardless saved a link to a folder that was never there (two submittals,
// 2026-11-17, every create answered 403).
async function ensureSpFolder(driveId, token, parentPath, name) {
  const safe = spFolderNameSafe(name);
  const status = await _createSpFolder(driveId, token, parentPath, safe);
  const refused = spFolderRefusal(status, safe);
  if (refused) throw new Error(refused);
  return parentPath + "/" + safe;
}
// SharePoint refuses a folder name that ends in a full stop or a space
// (HTTP 400); a subject cut at 60 characters can end in either.
function spFolderNameSafe(name) {
  return String(name == null ? "" : name).replace(/[.\s]+$/, "") || "_";
}
// Why a create call did not leave a folder behind, "" when it did. `status`
// is what _createSpFolder returns. "Graph 403" is the wording humanizeError
// turns into the permission message.
function spFolderRefusal(status, name) {
  if (status === 0 || status === 409 || (status >= 200 && status < 300)) return "";
  if (status === 403) return "SharePoint refused to create the folder: you do not have permission to add files to this project's library (Graph 403)";
  if (status === 404) return "The project's folder was not found in SharePoint, so nothing could be filed";
  if (status === 400) return "SharePoint rejected the folder name \"" + name + "\" (HTTP 400)";
  if (status === -1) return "Could not reach SharePoint to create the folder";
  return "SharePoint could not create the folder (HTTP " + status + ")";
}
// Folders this pane has seen exist (created, or answered 409) in the last ten
// minutes. A save used to re-POST "RFIs" and the discipline folder every time,
// about a second each; a second save in the same sitting now skips them.
const _spFolderKnown = new Map(); // "<driveId>|<lower-case path>" -> time seen
const SP_FOLDER_KNOWN_MS = 10 * 60 * 1000;
function _spFolderKey(driveId, path) { return driveId + "|" + String(path).toLowerCase(); }
function _spFolderIsKnown(driveId, path) {
  const at = _spFolderKnown.get(_spFolderKey(driveId, path));
  return !!at && Date.now() - at < SP_FOLDER_KNOWN_MS;
}
// One create call. Returns the HTTP status (201 created, 409 already there),
// 0 when skipped because the folder is known to exist, -1 when the call threw.
async function _createSpFolder(driveId, token, parentPath, name) {
  const path = parentPath + "/" + name;
  if (_spFolderIsKnown(driveId, path)) return 0;
  try {
    const res = await fetchWithRetry("https://graph.microsoft.com/v1.0/drives/" + driveId + "/root:/" + encodeDrivePath(parentPath) + ":/children", {
      method: "POST",
      headers: { "Authorization": "Bearer " + token, "Content-Type": "application/json" },
      body: JSON.stringify({ name, folder: {}, "@microsoft.graph.conflictBehavior": "fail" }),
    }, { label: "graph ensure folder" });
    if (res.ok || res.status === 409) _spFolderKnown.set(_spFolderKey(driveId, path), Date.now());
    else if (res.status !== 404) console.warn("[sp-folder] create HTTP", res.status, "for", path);
    return res.status;
  } catch (e) { console.warn("[sp-folder] create failed:", name, e.message); return -1; }
}
// Ensure nested folders basePath/names[0]/names[1]/… and return the full path.
// Tries the DEEPEST folder first: on a job that already has RFIs/<discipline>,
// creating RFIs/<discipline>/<number> is one call, not three. Graph answers
// 404 when a parent is missing; then the chain is created top down as before.
async function ensureSpFolderChain(driveId, token, basePath, rawNames) {
  const names = rawNames.map(spFolderNameSafe);
  if (names.length > 1) {
    const parent = [basePath, ...names.slice(0, -1)].join("/");
    const status = await _createSpFolder(driveId, token, parent, names[names.length - 1]);
    if (status === 0 || status === 409 || (status >= 200 && status < 300)) {
      let p = basePath;
      for (const n of names) { p += "/" + n; _spFolderKnown.set(_spFolderKey(driveId, p), Date.now()); }
      return p;
    }
  }
  let p = basePath;
  for (const n of names) p = await ensureSpFolder(driveId, token, p, n);
  return p;
}
// Extract the drive-relative path from a full SharePoint web URL
// inside the given library (the project's, from resolveSpIdsFor; NY by default).
function spDrivePath(spFolderUrl, libraryUrl) {
  const base = String(libraryUrl || SP_BASE_URL).replace(/\/+$/, "") + "/";
  if (!spFolderUrl || !spFolderUrl.startsWith(base)) return null;
  return safeDecodeFolderUrl(spFolderUrl.slice(base.length));
}
// ── ATTACH FROM SHAREPOINT (compose mode) ───────────────────────────────────
// While writing an email, list the tagged project's SharePoint folder and
// attach a file with one click. Dragging a file out of SharePoint's web page
// into classic Outlook does not work (the browser offers a download promise
// that Outlook does not accept), so the file is fetched here and handed to
// Outlook through Office.js. A file too big to attach, or any folder, can go
// in as a link instead.
// The five helpers below are pure; spAttach.test.mjs slices them out by name.
const SP_ATTACH_MAX_BYTES = 20 * 1024 * 1024;   // above this, offer a link
const SP_ATTACH_SHOW_MAX = 300;                 // rows drawn at once
function spAttachEntries(items) {
  const rows = (Array.isArray(items) ? items : [])
    .filter(it => it && it.id && it.name && it.name !== "_pms-metadata.json" && (it.folder || it.file))
    .map(it => ({
      id: it.id, name: String(it.name), isFolder: !!it.folder, size: Number(it.size) || 0,
      webUrl: it.webUrl || "", modified: it.lastModifiedDateTime || "",
    }));
  const cmp = (a, b) => a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: "base" });
  return rows.filter(r => r.isFolder).sort(cmp).concat(rows.filter(r => !r.isFolder).sort(cmp));
}
function spAttachFilter(entries, query) {
  const words = String(query || "").toLowerCase().split(/\s+/).filter(Boolean);
  if (!words.length) return entries;
  return entries.filter(e => { const n = e.name.toLowerCase(); return words.every(w => n.includes(w)); });
}
function spAttachSizeLabel(bytes) {
  const n = Number(bytes) || 0;
  if (n < 1024) return n + " B";
  if (n < 1024 * 1024) return Math.round(n / 1024) + " KB";
  const mb = n / (1024 * 1024);
  return (mb < 10 ? mb.toFixed(1) : String(Math.round(mb))) + " MB";
}
// How a file of this size goes into the email: "base64" (bytes handed to
// Outlook, needs Mailbox 1.8), "url" (Outlook fetches the download link
// itself) or "link" (too big to attach).
function spAttachPlan(size, hasBase64, maxBytes) {
  if ((Number(size) || 0) > maxBytes) return "link";
  return hasBase64 ? "base64" : "url";
}
function spAttachBase64(bytes) {
  let bin = "";
  const CHUNK = 0x8000;
  for (let i = 0; i < bytes.length; i += CHUNK) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + CHUNK));
  return btoa(bin);
}

// What the section is showing. `gen` goes up on every load so a slow listing
// for a folder (or project) the user has left cannot paint over the new one.
const _spAttach = { projectId: null, driveId: "", root: "", sub: [], entries: [], gen: 0, busy: false };
function spAttachOpen() {
  const d = document.getElementById("spAttachSection");
  return !!(d && d.open);
}
function spAttachStatus(type, msg) { setStatus("spAttachStatus", type, msg); }
// The project changed (or was cleared): start again from its top folder.
function spAttachProjectChanged() {
  const pid = selectedProject ? selectedProject.id : null;
  if (pid === _spAttach.projectId) return;
  _spAttach.projectId = pid; _spAttach.driveId = ""; _spAttach.root = ""; _spAttach.sub = []; _spAttach.entries = [];
  _spAttach.gen++;
  const f = document.getElementById("spAttachFilter"); if (f) f.value = "";
  spAttachStatus("", "");
  if (spAttachOpen()) void spAttachLoad(); else spAttachRender();
}
async function spAttachLoad() {
  const myGen = ++_spAttach.gen;
  const project = selectedProject;
  _spAttach.entries = [];
  if (!project) { spAttachRender("Pick a project above to see its SharePoint files."); return; }
  const folderUrl = String(project.projectFolderUrl || "").replace(/\/+$/, "");
  if (!folderUrl) { spAttachRender("This project has no SharePoint folder yet."); return; }
  spAttachRender("Loading…");
  try {
    if (!_spAttach.driveId) {
      const ids = await resolveSpIdsFor(project);
      if (myGen !== _spAttach.gen) return;
      _spAttach.driveId = ids.driveId;
      _spAttach.root = safeDecodeFolderUrl(folderUrl.split("/").pop());
    }
    const path = [_spAttach.root].concat(_spAttach.sub).join("/");
    const items = [];
    let next = "/drives/" + _spAttach.driveId + "/root:/" + encodeDrivePath(path) +
      ":/children?$select=id,name,size,folder,file,webUrl,lastModifiedDateTime&$top=200";
    for (let page = 0; next && page < 10; page++) {
      const data = await graphFetch("GET", next);
      if (myGen !== _spAttach.gen) return;
      for (const it of (data && data.value) || []) items.push(it);
      const link = data && data["@odata.nextLink"];
      next = link ? String(link).replace("https://graph.microsoft.com/v1.0", "") : "";
    }
    _spAttach.entries = spAttachEntries(items);
    spAttachRender(_spAttach.entries.length ? "" : "This folder is empty.");
  } catch (e) {
    if (myGen !== _spAttach.gen) return;
    const msg = String((e && e.message) || e);
    spAttachRender(/Graph 404/.test(msg) ? "This folder was not found in SharePoint. It may have been moved or renamed."
      : /Graph 403/.test(msg) ? "You don't have access to this folder in SharePoint."
      : "Couldn't read the folder: " + msg);
  }
}
// Draw the breadcrumb and the rows. `note` replaces the rows with one line.
function spAttachRender(note) {
  const crumbs = document.getElementById("spAttachCrumbs");
  const list = document.getElementById("spAttachList");
  if (!crumbs || !list) return;
  crumbs.textContent = "";
  if (_spAttach.root) {
    const names = ["Project folder"].concat(_spAttach.sub);
    names.forEach((name, i) => {
      if (i) crumbs.appendChild(document.createTextNode(" › "));
      if (i === names.length - 1) {
        const here = document.createElement("span"); here.textContent = name; crumbs.appendChild(here);
      } else {
        const up = document.createElement("button");
        up.type = "button"; up.className = "sp-attach-crumb"; up.textContent = name;
        up.onclick = () => { _spAttach.sub = _spAttach.sub.slice(0, i); spAttachClearFilter(); void spAttachLoad(); };
        crumbs.appendChild(up);
      }
    });
  }
  list.textContent = "";
  if (note) {
    const n = document.createElement("div"); n.className = "sp-attach-note"; n.textContent = note; list.appendChild(n);
    return;
  }
  const f = document.getElementById("spAttachFilter");
  const shown = spAttachFilter(_spAttach.entries, f ? f.value : "");
  if (!shown.length) {
    const n = document.createElement("div"); n.className = "sp-attach-note"; n.textContent = "Nothing in this folder matches.";
    list.appendChild(n);
    return;
  }
  for (const entry of shown.slice(0, SP_ATTACH_SHOW_MAX)) {
    const row = document.createElement("div"); row.className = "sp-attach-row";
    const main = document.createElement("button");
    main.type = "button"; main.className = "sp-attach-name";
    main.textContent = (entry.isFolder ? "📁 " : "📄 ") + entry.name;
    main.title = entry.isFolder ? "Open this folder" : "Attach " + entry.name + " (" + spAttachSizeLabel(entry.size) + ")";
    main.onclick = entry.isFolder
      ? () => { _spAttach.sub = _spAttach.sub.concat([entry.name]); spAttachClearFilter(); void spAttachLoad(); }
      : () => { void spAttachFile(entry); };
    row.appendChild(main);
    if (!entry.isFolder) {
      const size = document.createElement("span"); size.className = "sp-attach-size"; size.textContent = spAttachSizeLabel(entry.size);
      row.appendChild(size);
    }
    if (entry.webUrl) {
      const link = document.createElement("button");
      link.type = "button"; link.className = "sp-attach-link"; link.textContent = "🔗";
      link.title = "Insert a link instead. Only people with access to this SharePoint folder can open it.";
      link.onclick = () => { void spAttachInsertLink(entry); };
      row.appendChild(link);
    }
    list.appendChild(row);
  }
  if (shown.length > SP_ATTACH_SHOW_MAX) {
    const n = document.createElement("div"); n.className = "sp-attach-note";
    n.textContent = "Showing the first " + SP_ATTACH_SHOW_MAX + " of " + shown.length + ". Type in the filter to narrow it.";
    list.appendChild(n);
  }
}
function spAttachClearFilter() {
  const f = document.getElementById("spAttachFilter"); if (f) f.value = "";
}
// One Office.js compose call as a promise that rejects with Outlook's reason.
function spAttachOfficeCall(run) {
  return new Promise((resolve, reject) => {
    try {
      run(r => {
        if (r && r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value);
        else reject(new Error((r && r.error && r.error.message) || "Outlook refused it"));
      });
    } catch (e) { reject(e); }
  });
}
async function spAttachFile(entry) {
  if (_spAttach.busy) return;
  // The draft being written NOW. Captured before the awaits so a file fetched
  // slowly cannot land in a different draft the user has switched to.
  const item = Office.context.mailbox && Office.context.mailbox.item;
  if (!isComposeMode() || !item) { spAttachStatus("error", "Open a draft (New, Reply or Forward) to attach a file."); return; }
  _spAttach.busy = true;
  spAttachStatus("info", "⏳ Attaching " + entry.name + "…");
  try {
    // Read the file again: the listing can be an hour old and download links expire.
    const meta = await graphFetch("GET", "/drives/" + _spAttach.driveId + "/items/" + entry.id +
      "?$select=id,name,size,webUrl,@microsoft.graph.downloadUrl");
    const url = meta && meta["@microsoft.graph.downloadUrl"];
    const size = Number(meta && meta.size) || entry.size;
    if (!url) throw new Error("SharePoint gave no download link for this file");
    let hasBase64 = false;
    try { hasBase64 = typeof item.addFileAttachmentFromBase64Async === "function" && Office.context.requirements.isSetSupported("Mailbox", "1.8"); } catch {}
    let plan = spAttachPlan(size, hasBase64, SP_ATTACH_MAX_BYTES);
    if (plan === "link") {
      spAttachStatus("error", entry.name + " is " + spAttachSizeLabel(size) + ", too big to attach (limit " +
        spAttachSizeLabel(SP_ATTACH_MAX_BYTES) + "). Click 🔗 beside it to insert a link instead.");
      return;
    }
    if (plan === "base64") {
      try {
        const res = await fetch(url);   // pre-authenticated link: no Authorization header
        if (!res.ok) throw new Error("download HTTP " + res.status);
        const b64 = spAttachBase64(new Uint8Array(await res.arrayBuffer()));
        await spAttachOfficeCall(cb => item.addFileAttachmentFromBase64Async(b64, entry.name, { isInline: false }, cb));
      } catch (e) {
        console.warn("[sp-attach] base64 attach failed, trying the link route:", e && e.message);
        plan = "url";
      }
    }
    if (plan === "url") {
      await spAttachOfficeCall(cb => item.addFileAttachmentAsync(url, entry.name, { isInline: false }, cb));
    }
    spAttachStatus("success", "✓ Attached " + entry.name);
  } catch (e) {
    spAttachStatus("error", "Couldn't attach " + entry.name + ": " + String((e && e.message) || e));
  } finally {
    _spAttach.busy = false;
  }
}
// Put a link to the file or folder at the cursor. The address is the item's
// own webUrl from Graph, never one assembled here.
async function spAttachInsertLink(entry) {
  const item = Office.context.mailbox && Office.context.mailbox.item;
  if (!isComposeMode() || !item || !item.body) { spAttachStatus("error", "Open a draft (New, Reply or Forward) to insert a link."); return; }
  try {
    const html = '<a href="' + escHtml(entry.webUrl) + '">' + escHtml(entry.name) + "</a>&nbsp;";
    try {
      await spAttachOfficeCall(cb => item.body.setSelectedDataAsync(html, { coercionType: Office.CoercionType.Html }, cb));
    } catch (e) {
      // A plain-text draft refuses HTML: write the name and address as text.
      await spAttachOfficeCall(cb => item.body.setSelectedDataAsync(entry.name + ": " + entry.webUrl + " ", { coercionType: Office.CoercionType.Text }, cb));
    }
    spAttachStatus("success", "✓ Link to " + entry.name + " inserted. Only people with access to the folder can open it.");
  } catch (e) {
    spAttachStatus("error", "Couldn't insert the link: " + String((e && e.message) || e));
  }
}
function spAttachSetup() {
  const d = document.getElementById("spAttachSection");
  if (d) d.addEventListener("toggle", () => { if (d.open) void spAttachLoad(); });
  const f = document.getElementById("spAttachFilter");
  if (f) f.addEventListener("input", () => { if (_spAttach.entries.length) spAttachRender(); });
  const r = document.getElementById("spAttachRefresh");
  if (r) r.onclick = () => { void spAttachLoad(); };
}
// Build the email HTML file content from the current emailItem
// `item` is the Office mailbox-item snapshot captured by the caller. Falls
// back to the module global when undefined for legacy callers.
function buildEmailHtml(bodyHtml, item) {
  const src = item || emailItem;
  const esc = (s) => String(s || "").replace(/[&<>"']/g, c =>
    ({ "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&#39;" })[c]);
  const from = src?.from;
  const header = `<div style="font-family:sans-serif;font-size:12px;padding:12px 16px;border-bottom:1px solid #ddd;margin-bottom:16px">
    <strong>Subject:</strong> ${esc(src?.subject)}<br>
    <strong>From:</strong> ${esc(from?.displayName)} &lt;${esc(from?.emailAddress)}&gt;<br>
    <strong>Date:</strong> ${esc(new Date(src?.dateTimeCreated).toLocaleString())}
  </div>`;
  return "<!DOCTYPE html><html><head><meta charset='utf-8'></head><body>" + header + (bodyHtml || "<p style='color:#666;font-style:italic;padding:8px 12px;background:#f5f5f5;border-left:3px solid #ccc;'>No body content &mdash; this email may be a system notification, share invite, or attachment-only message.</p>") + "</body></html>";
}
// Upload email.html + any attachments into targetPath. Returns attachment count.
//
// `itemSnapshot` MUST be the Office mailbox item captured by the caller before
// any awaits. Without it, this function would read the module-level `emailItem`
// global which Office may have silently swapped (pinned-pane item switch),
// causing attachment bytes from a *different* email to be uploaded under the
// current email's folder. That's the worst kind of corruption — looks right,
// is wrong.
async function uploadEmailAndAttachments(driveId, token, targetPath, itemSnapshot) {
  const item = itemSnapshot || emailItem; // fallback for legacy callers
  // uploadedFiles[]: per-file metadata for the audit log. Each successful upload
  // appends { name, size, sha256, contentType, verified }. Phase 2 will populate
  // sha256 + verified once read-back lands.
  // emailHtmlOk: null until the email.html PUT answers, then true / false.
  lastAttachmentUploadStats = { attempted: 0, uploaded: 0, failed: [], uploadedFiles: [], attemptedNames: [], emailHtmlOk: null };
  const stats = lastAttachmentUploadStats;
  const bodyHtml = await getEmailBodyHtml(token, item); // snapshot — see header comment
  // Kick off the email.html upload in parallel with the attachment loop —
  // they don't depend on each other, so why serialize them.
  const emailHtmlPromise = fetch(
    "https://graph.microsoft.com/v1.0/drives/" + driveId + "/root:/" + encodeDrivePath(targetPath) + "/email.html:/content",
    {
      method: "PUT",
      headers: { "Authorization": "Bearer " + token, "Content-Type": "text/html" },
      body: buildEmailHtml(bodyHtml, item),
    }
  ).then(
    (r) => { stats.emailHtmlOk = !!r.ok; if (!r.ok) console.warn("[email.html] upload HTTP", r.status); return r; },
    (e) => { stats.emailHtmlOk = false; console.warn("[email.html] upload failed:", e?.message); return null; }
  );

  // Quick-Win #3: parallelize attachment uploads with bounded concurrency.
  const ATTACHMENT_CONCURRENCY = 3;
  async function uploadInBatches(items, doUpload) {
    const failures = [];
    let succeeded = 0;
    for (let i = 0; i < items.length; i += ATTACHMENT_CONCURRENCY) {
      const batch = items.slice(i, i + ATTACHMENT_CONCURRENCY);
      // Multi-attachment saves can run 30s+ on big files; surface progress in
      // whatever busy-status slot the calling flow already opened so users can
      // tell "working" from "stuck" (and don't re-click Save).
      if (items.length > 1 && _busyStatusElId) {
        setStatus(_busyStatusElId, "info", "⏳ Uploading attachments… " + Math.min(i + batch.length, items.length) + "/" + items.length);
      }
      const results = await Promise.allSettled(batch.map(doUpload));
      results.forEach((r, idx) => {
        const it = batch[idx];
        if (r.status === "fulfilled" && r.value) succeeded++;
        else failures.push((it.name || "attachment") + (r.status === "rejected" ? " (" + (r.reason?.message || "error").slice(0, 60) + ")" : ""));
      });
    }
    return { succeeded, failures };
  }

  // De-collision: within a batch, if two attachments would produce the same
  // sanitized filename (or collide with the reserved "email.html"), suffix
  // the later ones with " (2)", " (3)", etc. Without this, a second image.png
  // would silently overwrite the first.
  function uniquifyNames(names) {
    const taken = new Set(["email.html"]);
    return names.map(rawName => {
      const safe = (rawName || "attachment").replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-").trim() || "attachment";
      if (!taken.has(safe)) { taken.add(safe); return safe; }
      const dot = safe.lastIndexOf(".");
      const stem = dot > 0 ? safe.slice(0, dot) : safe;
      const ext  = dot > 0 ? safe.slice(dot) : "";
      for (let n = 2; n < 1000; n++) {
        const candidate = `${stem} (${n})${ext}`;
        if (!taken.has(candidate)) { taken.add(candidate); return candidate; }
      }
      return safe + "-" + Math.random().toString(36).slice(2, 7); // last resort
    });
  }

  try {
    let count = 0;
    // Prefer Outlook item APIs for attachment bytes; this is the most reliable in add-ins.
    // Critical: pass `item` (the snapshot) — getOfficeFileAttachments would otherwise
    // re-read the module-level emailItem and could pick up a different email's attachments.
    const officeAtts = await getOfficeFileAttachments(item);
    if (officeAtts.length) {
      lastAttachmentUploadStats.attempted = officeAtts.length;
      const uniqueNames = uniquifyNames(officeAtts.map(a => a.name));
      lastAttachmentUploadStats.attemptedNames = uniqueNames;
      const { succeeded, failures } = await uploadInBatches(
        officeAtts,
        async (att) => {
          const finalName = uniqueNames[officeAtts.indexOf(att)];
          // uploadAttachmentToSharePoint records verified metadata into
          // lastAttachmentUploadStats.uploadedFiles itself (Phase 2). No extra
          // push needed here.
          return uploadAttachmentToSharePoint(driveId, token, targetPath, finalName, att.contentType, att.bytes);
        }
      );
      count = succeeded;
      lastAttachmentUploadStats.failed.push(...failures);
      lastAttachmentUploadStats.uploaded = count;
      // Make sure email.html upload completed before returning
      await emailHtmlPromise;
      return count;
    }
    // Fallback to Graph attachment APIs when Office APIs are unavailable.
    const restId = Office.context.mailbox.convertToRestId(item.itemId, Office.MailboxEnums.RestVersion.v2_0);
    const attData = await graphFetch("GET", "/me/messages/" + restId + "/attachments", null, token);
    const fileAtts = (attData?.value || []).filter(att =>
      att["@odata.type"] === "#microsoft.graph.fileAttachment" && !isWordPlaceholderName(att.name) &&
      // Skip small inline images (signature logos, social icons, banners).
      // att.size here is MIME-encoded (~+33%), so 40KB encoded ≈ 30KB raw —
      // comfortably above logo size, below real pasted screenshots/photos.
      !(att.isInline && att.contentType && att.contentType.startsWith("image/") && att.size < 40000));
    lastAttachmentUploadStats.attempted = fileAtts.length;
    const uniqueGraphNames = uniquifyNames(fileAtts.map(a => a.name));
    lastAttachmentUploadStats.attemptedNames = uniqueGraphNames;

    const { succeeded, failures } = await uploadInBatches(fileAtts, async (att) => {
      let bytes = null;
      if (att.contentBytes) {
        const binary = atob(att.contentBytes);
        bytes = new Uint8Array(binary.length);
        for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
      } else if (att.id) {
        const rawRes = await fetchWithRetry(
          "https://graph.microsoft.com/v1.0/me/messages/" + restId + "/attachments/" + att.id + "/$value",
          { headers: { "Authorization": "Bearer " + token } },
          { label: "graph attachment $value" }
        );
        if (!rawRes.ok) {
          throw new Error("download " + rawRes.status);
        }
        bytes = new Uint8Array(await rawRes.arrayBuffer());
      }
      if (!bytes) return false;
      // NOTE: Graph's fileAttachment.size also reports MIME-encoded size, not
      // raw decoded bytes — same trap as Office.js. We log a warning if the
      // numbers look wildly off (could indicate genuine truncation on the
      // $value GET path) but don't reject the upload. Bytes from atob() of a
      // complete contentBytes string are by definition complete.
      if (typeof att.size === "number" && att.size > 0 && bytes.length > att.size + 16) {
        // Decoded bytes shouldn't ever be LARGER than the reported (encoded) size.
        console.warn(`[attachment] suspicious size for ${att.name}: decoded=${bytes.length} graph=${att.size} — uploading anyway`);
      }
      const safeName = uniqueGraphNames[fileAtts.indexOf(att)];
      // uploadAttachmentToSharePoint records verified metadata itself (Phase 2).
      return uploadAttachmentToSharePoint(driveId, token, targetPath, safeName, att.contentType, bytes);
    });
    count = succeeded;
    lastAttachmentUploadStats.failed.push(...failures);
    lastAttachmentUploadStats.uploaded = count;
    await emailHtmlPromise;
    return count;
  } catch (e) {
    console.warn("Attachment upload failed:", e.message);
    lastAttachmentUploadStats.failed.push("Unhandled error: " + e.message);
    try { await emailHtmlPromise; } catch {}
    return 0;
  }
}
// What did NOT reach SharePoint in the last uploadEmailAndAttachments run, as
// one line for the user ("" when everything landed). The RFI / submittal
// flows used to say "filed to SharePoint" without looking at this.
function uploadShortfallNote() {
  const s = lastAttachmentUploadStats;
  if (!s) return "";
  const parts = [];
  const attempted = s.attempted || 0;
  const uploaded = s.uploaded || 0;
  const names = (s.failed || []).slice(0, 2).join("; ");
  if (attempted > uploaded) {
    parts.push((attempted - uploaded) + " of " + attempted + " attachment" + (attempted > 1 ? "s" : "") + " did not upload" + (names ? " (" + names + ")" : ""));
  } else if ((s.failed || []).length) {
    parts.push("the attachments could not be read" + (names ? " (" + names + ")" : ""));
  }
  if (s.emailHtmlOk === false) parts.push("the copy of the email did not upload");
  if (!parts.length) return "";
  const line = parts.join("; ");
  return "⚠ " + line.charAt(0).toUpperCase() + line.slice(1) + ". Open the folder and add what is missing.";
}
// True when `number` is already used by an item in the log (case and spacing
// ignored), so a typed or portal number cannot be issued twice.
function caNumberTaken(items, number) {
  const norm = (v) => String(v || "").replace(/\s+/g, "").toLowerCase();
  const n = norm(number);
  return !!n && (items || []).some((it) => norm(it && it.number) === n);
}
function toBytesFromBase64(base64) {
  const binary = atob(base64 || "");
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}
// `item` MUST be passed in by the caller (a snapshot captured before any
// awaits). Reading the module-level emailItem inside this loop was a
// real-world corruption risk: Office swaps mailbox.item silently when the
// user clicks a different email, and a getAttachmentContentAsync call
// against the new item with an attachment ID from the old item produces
// either an error or — worse — bytes that *look* valid but are wrong.
// Returns only the names of file-type attachments — no byte fetch. Cheap.
// Used by "save to project record only" path where we don't upload anything
// but still want PMS to display the attachment list.
//
// TWO PATHS, in order:
//   1. Office.js getAttachmentsAsync — local, no network. Works most of the time.
//   2. Graph /me/messages/{id}/attachments — fallback when Office.js silently
//      returns 0 attachments despite the email actually having some. This
//      happens in some account configurations and Office versions; mirrors
//      the same fallback uploadEmailAndAttachments uses.
//
// Silent on failure (returns []) since names are metadata, not data.
// Signature pictures Outlook attaches as ordinary files ("image001.png",
// "image.png", "Outlook-hlg1gezs.png"): kept out of an email's recorded
// attachment names (2026-12-02), because they are on almost every email and
// say nothing about it. Only the NAME list: the SharePoint save still uploads
// every file. A real attachment named like this is rare and is the price.
// The optional " (2)" is uniquifyNames' rename of a second picture with the
// same name, which the SharePoint save's recorded names carry.
// "~WRD0000.jpg" (2026-12-28) is the blank placeholder Word leaves in a reply
// for a picture it could not load: not a file anyone attached, and neither
// Outlook nor the mailbox will hand it over, so filing it can only fail.
// The placeholder alone, for the saves that upload every real file (the
// awarded-project save keeps signature pictures; it must not keep this).
const WORD_PLACEHOLDER_NAME_RE = /^~wrd\d{3,5}( \(\d+\))?\.(png|jpe?g|gif|bmp)$/i;
function isWordPlaceholderName(name) {
  return WORD_PLACEHOLDER_NAME_RE.test(String(name || "").trim());
}
const SIGNATURE_IMAGE_NAME_RE = /^(image\d{0,4}|outlook-[a-z0-9]{6,12}|~wrd\d{3,5})( \(\d+\))?\.(png|jpe?g|gif|bmp)$/i;
function isSignatureImageName(name) {
  return SIGNATURE_IMAGE_NAME_RE.test(String(name || "").trim());
}
function withoutSignatureImages(names) {
  return (names || []).filter(n => n && !isSignatureImageName(n));
}
async function getAttachmentNamesOnly(item, token) {
  item = item || emailItem;
  // Try Office.js first
  if (item?.getAttachmentsAsync) {
    const officeNames = await withTimeout(new Promise((resolve) => {
      item.getAttachmentsAsync((res) => {
        if (res.status === Office.AsyncResultStatus.Succeeded) {
          const names = (res.value || [])
            .filter(a => a.attachmentType === Office.MailboxEnums.AttachmentType.File)
            .map(a => a.name)
            .filter(Boolean);
          resolve(names);
        } else {
          resolve([]);
        }
      });
    }), 8000, []);
    // An email whose only files are signature pictures has none worth naming,
    // and the Graph fallback below would find the same pictures.
    if (officeNames.length > 0) return withoutSignatureImages(officeNames);
  }
  // Graph fallback — only if Office.js gave us nothing AND caller provided a token
  if (token && item?.itemId) {
    try {
      const restId = Office.context.mailbox.convertToRestId(item.itemId, Office.MailboxEnums.RestVersion.v2_0);
      const data = await graphFetch("GET", "/me/messages/" + restId + "/attachments?$select=name,contentType,size", null, token, { timeoutMs: 30000 });
      return withoutSignatureImages((data?.value || [])
        .filter(a => a["@odata.type"] === "#microsoft.graph.fileAttachment")
        .map(a => a.name));
    } catch (e) {
      console.warn("Graph attachment list failed:", e.message);
      return [];
    }
  }
  return [];
}

// The same list for ANY mailbox message, by its Graph id: what the mailbox sweep
// and the sent-replies backfill file. Those two paths used to save
// attachmentNames: [] next to hasAttachments: true, so by 2026-12-01 a quarter
// of the emails with attachments (3,495 of 15,218) could not be found by an
// attachment's name. One small request per message that has attachments, names
// only. Inline images (signature logos, pasted screenshots) are left out, as
// the Office.js path above leaves them out. Silent on failure: names are
// metadata, and the email is still filed.
async function attachmentNamesForMessageId(base, graphId, token) {
  if (!graphId || !token) return [];
  try {
    const data = await graphFetch("GET", (base || "/me") + "/messages/" + graphId +
      "/attachments?$select=name,isInline&$top=100", null, token, { timeoutMs: 30000 });
    return withoutSignatureImages((data?.value || [])
      .filter(a => a["@odata.type"] === "#microsoft.graph.fileAttachment" && !a.isInline)
      .map(a => a.name));
  } catch (e) {
    console.warn("Graph attachment list failed:", e?.message || e);
    return [];
  }
}

// ── ATTACHMENT-NAME BACKFILL (2026-12-01) ─────────────────────────────────────
// Until 2026-12-01 the sweep and the sent-replies backfill filed emails with
// has_attachments true and no attachment names: 3,495 rows, all record-only,
// so the connector could not find an email by its attachment. Only the mailbox
// that filed an email can read it again, so each person's pane fills in its
// own rows (saved_by), quietly, a batch at a time, at most every few hours.
// The rows are walked in record_id order with a cursor in localStorage, so an
// email no longer in the mailbox is passed over instead of retried each run;
// the cursor starts again from the top a week after a walk finishes.
const ATTNAME_BACKFILL_KEY = "pms_attname_backfill_v1";
const ATTNAME_BACKFILL_EVERY_MS = 6 * 3600 * 1000;
const ATTNAME_BACKFILL_RESTART_MS = 7 * 24 * 3600 * 1000;
const ATTNAME_BACKFILL_BATCH = 200;
const ATTNAME_BACKFILL_BUDGET_MS = 4 * 60 * 1000;
let _attNameBackfillRunning = false;

function _attNameBackfillState() {
  try { return JSON.parse(localStorage.getItem(ATTNAME_BACKFILL_KEY) || "{}") || {}; } catch { return {}; }
}
function _attNameBackfillSave(st) {
  try { localStorage.setItem(ATTNAME_BACKFILL_KEY, JSON.stringify(st)); } catch {}
}
// Graph's $filter on internetMessageId: the value is quoted, and a quote inside
// it is doubled. Returns the Graph id, or null when the mailbox has no copy.
async function _graphIdForInternetMessageId(internetId, token) {
  const q = "internetMessageId eq '" + String(internetId).replace(/'/g, "''") + "'";
  const data = await graphFetch("GET", "/me/messages?$filter=" + encodeURIComponent(q) + "&$select=id&$top=1",
    null, token, { timeoutMs: 30000 });
  return data?.value?.[0]?.id || null;
}
// The names to store and whether the email has any real attachment. Unlike
// attachmentNamesForMessageId this throws on a Graph failure, so a failed read
// is never saved as "no attachments".
async function _attachmentFactsForGraphId(graphId, token) {
  const data = await graphFetch("GET", "/me/messages/" + graphId + "/attachments?$select=name,isInline&$top=100",
    null, token, { timeoutMs: 30000 });
  const real = (data?.value || []).filter(a => !a.isInline && !isSignatureImageName(a.name));
  return {
    names: real.filter(a => a["@odata.type"] === "#microsoft.graph.fileAttachment").map(a => a.name).filter(Boolean),
    any: real.length > 0,
  };
}
function scheduleAttachmentNameBackfill(delayMs = 45000) {
  setTimeout(() => { void backfillAttachmentNames(); }, delayMs);
}
async function backfillAttachmentNames() {
  const me = (_getCurrentUserEmail() || "").trim();
  if (!me || _attNameBackfillRunning) return;
  // Signed out of the PMS, an update is silently refused by row security (no
  // error, no row changed), which would walk the cursor past every email.
  await settyAuthReady;
  if (!_settyAuth.isSignedIn()) return;
  const st = _attNameBackfillState();
  if (st.user && st.user.toLowerCase() !== me.toLowerCase()) { st.cursor = ""; st.finishedAt = 0; }
  st.user = me;
  const now = Date.now();
  if (st.lastRunAt && now - st.lastRunAt < ATTNAME_BACKFILL_EVERY_MS) return;
  if (st.finishedAt) {
    if (now - st.finishedAt < ATTNAME_BACKFILL_RESTART_MS) return;
    st.cursor = ""; st.finishedAt = 0;
  }
  _attNameBackfillRunning = true;
  st.lastRunAt = now; _attNameBackfillSave(st);
  const tel = telemetryBegin("attachment-backfill", { detail: { checked: 0, updated: 0, not_in_mailbox: 0 } });
  let failErr = null;
  try {
    const rows = await (async () => {
      const res = await fetchWithRetry(SUPABASE_URL + "/rest/v1/" + PROJECT_EMAILS_TABLE +
        "?select=record_id,msg_id&saved_by=ilike." + encodeURIComponent(me.replace(/[%_*]/g, "")) +
        "&has_attachments=is.true&or=(attachment_names.is.null,attachment_names.eq.%5B%5D)" +
        (st.cursor ? "&record_id=gt." + encodeURIComponent(st.cursor) : "") +
        "&order=record_id.asc&limit=" + ATTNAME_BACKFILL_BATCH,
        { headers: { ...SB_HEADERS } }, { label: "sb attachment backfill list", timeoutMs: 30000 });
      if (!res.ok) throw new Error("Supabase " + res.status + ": " + (await res.text()).slice(0, 200));
      return res.json();
    })();
    if (!rows.length) { st.finishedAt = Date.now(); return; }
    const token = await getToken();
    for (const r of rows) {
      if (Date.now() - now > ATTNAME_BACKFILL_BUDGET_MS) break;
      tel.detail.checked++;
      const id = String(r.msg_id || "");
      let graphId = null;
      if (id.startsWith("<")) graphId = await _graphIdForInternetMessageId(id, token);
      if (!graphId) { tel.detail.not_in_mailbox++; st.cursor = r.record_id; continue; }
      const facts = await _attachmentFactsForGraphId(graphId, token);
      const res = await fetchWithRetry(SUPABASE_URL + "/rest/v1/" + PROJECT_EMAILS_TABLE +
        "?record_id=eq." + encodeURIComponent(r.record_id) + "&has_attachments=is.true", {
        method: "PATCH",
        headers: { ...SB_HEADERS, Prefer: "return=representation" },
        body: JSON.stringify({ attachment_names: facts.names, has_attachments: facts.any }),
      }, { label: "sb attachment backfill save", timeoutMs: 30000 });
      if (!res.ok) throw new Error("Supabase " + res.status + ": " + (await res.text()).slice(0, 200));
      // No row back means the write was refused or the row changed under us:
      // stop here, cursor unmoved, rather than pass the email over.
      const back = await res.json().catch(() => []);
      if (!Array.isArray(back) || !back.length) throw new Error("the update changed no row (" + r.record_id + ")");
      tel.detail.updated++;
      st.cursor = r.record_id;
    }
    if (rows.length < ATTNAME_BACKFILL_BATCH && st.cursor === rows[rows.length - 1].record_id) st.finishedAt = Date.now();
  } catch (e) {
    failErr = e;
    console.warn("[attachment-backfill] stopped:", e?.message || e);
  } finally {
    _attNameBackfillSave(st);
    _attNameBackfillRunning = false;
    telemetryEnd(tel, failErr ? "failed" : "success", failErr);
  }
}

async function getOfficeFileAttachments(item) {
  item = item || emailItem;
  if (!item?.getAttachmentsAsync || !item?.getAttachmentContentAsync) return [];
  const atts = await withTimeout(new Promise((resolve, reject) => {
    item.getAttachmentsAsync((res) => {
      if (res.status === Office.AsyncResultStatus.Succeeded) resolve(res.value || []);
      else reject(new Error(res.error?.message || "getAttachmentsAsync failed"));
    });
  }), 10000, Promise.reject(new Error("getAttachmentsAsync did not answer in 10 s")));
  // Word's "~WRD0000.jpg" placeholder is not a file anyone attached: never read or saved.
  const fileAtts = atts.filter(att => att.attachmentType === Office.MailboxEnums.AttachmentType.File && !isWordPlaceholderName(att.name));
  // Fetch attachment bytes with bounded concurrency. This used to be a serial
  // for..await loop — with several attachments (esp. in Outlook on the web,
  // where getAttachmentContentAsync is a network call) the byte fetch was the
  // bottleneck even though the uploads downstream run 3-wide. Results are
  // collected by index so `out` keeps fileAtts order (the uploader's
  // name-uniquifying assumes stable ordering).
  const FETCH_CONCURRENCY = 3;
  const contents = new Array(fileAtts.length).fill(null);
  for (let i = 0; i < fileAtts.length; i += FETCH_CONCURRENCY) {
    const batch = fileAtts.slice(i, i + FETCH_CONCURRENCY);
    await Promise.all(batch.map((att, bi) => withTimeout(new Promise((resolve, reject) => {
      // CRITICAL: use the captured `item`, not the live module global.
      item.getAttachmentContentAsync(att.id, (res) => {
        if (res.status === Office.AsyncResultStatus.Succeeded) resolve(res.value);
        else reject(new Error(res.error?.message || "getAttachmentContentAsync failed"));
      });
    }), 90000, null).then(content => { if (content === null) throw new Error("getAttachmentContentAsync did not answer in 90 s"); contents[i + bi] = content; })
      .catch((e) => { console.warn("Office attachment content failed:", att.name, e.message); })));
  }
  const out = [];
  for (let idx = 0; idx < fileAtts.length; idx++) {
    const att = fileAtts[idx];
    const content = contents[idx];
    if (!content || content.format !== Office.MailboxEnums.AttachmentContentFormat.Base64) continue;
    const bytes = toBytesFromBase64(content.content);
    // Skip small inline images (signature logos, social icons, banners) — same
    // rule as the Graph fallback path. bytes.length is the true raw size here,
    // so the 40KB cutoff is a hair stricter than the Graph path's encoded size,
    // but both reliably catch logos and keep real pasted screenshots/photos.
    if (att.isInline && (att.contentType || "").startsWith("image/") && bytes.length < 40000) continue;
    // NOTE: Office.js's att.size is NOT the raw byte count — it's the
    // MIME-encoded size including base64 transport overhead (~+33%) and headers.
    // So we can't validate decoded bytes against att.size here. The Graph
    // fallback path (the other branch in uploadEmailAndAttachments) DOES get
    // raw byte size from Graph and validates there; that's the right place.
    // For Office.js, getAttachmentContentAsync arrives as one complete base64
    // payload — there's no streaming, so truncation is essentially impossible
    // and additional client-side validation would only produce false negatives.
    out.push({
      name: att.name || "attachment",
      contentType: att.contentType || "application/octet-stream",
      bytes,
    });
  }
  return out;
}
// Graph's simple PUT to /content is capped at 4 MiB. Above that, Graph
// returns 413 (or in some corner cases, just hangs) and the file fails to
// upload. We auto-dispatch to the upload-session API for anything > threshold.
const SP_SIMPLE_UPLOAD_MAX = 4 * 1024 * 1024;          // 4 MiB
const SP_UPLOAD_CHUNK_SIZE = 32 * 320 * 1024;          // 10 MiB — multiple of 320 KiB (Graph requirement).
// Graph recommends 5–10 MiB chunks; the old 1.6 MiB made a 40MB file take ~25
// serial round-trip PUTs. Bigger chunks = far fewer round trips on big files,
// and the per-chunk retry in uploadLargeAttachmentToSharePoint still bounds
// how much a transient failure re-sends.

// ─── INTEGRITY HASHING ───────────────────────────────────────────────────────
// SHA-256 of the local bytes via Web Crypto. Used by the read-back verification
// step to confirm that what SharePoint stored matches what we sent. Returns
// lowercase hex string. Cost on a 5MB file: ~30ms in Chrome.
async function sha256Hex(bytes) {
  if (!bytes || bytes.length === 0) return "";
  const digest = await crypto.subtle.digest("SHA-256", bytes);
  const view = new Uint8Array(digest);
  let hex = "";
  for (let i = 0; i < view.length; i++) hex += view[i].toString(16).padStart(2, "0");
  return hex;
}


// Upload + verify. Strategy (corrected — see comment block below):
//   1. PUT bytes
//   2. Parse PUT response (Graph returns the DriveItem). Verify size matches.
//   3. If size mismatch → re-PUT once (PUT is idempotent — overwrites).
//      If still mismatch → hard error.
//   4. Hash verification is deferred: SharePoint Online computes file hashes
//      asynchronously after upload (often several seconds, sometimes minutes).
//      A synchronous GET-and-compare here would race the indexing pipeline and
//      report false-negatives. The reconcile sweep in PMS handles hash drift
//      detection later, when the hashes have had time to be computed.
//
//   IMPORTANT: We do NOT delete on verify mismatch. The original implementation
//   did and turned a benign indexing race into actual data loss. Re-uploads via
//   PUT overwrite naturally.
//
// What we record into lastAttachmentUploadStats.uploadedFiles:
//   - name, size, contentType (from local bytes — what we tried to send)
//   - sha256 (computed locally — used by the reconcile sweep later)
//   - verifiedAlgo: "size-from-put-response" if size matches the PUT echo
//   - verified: true once size verified
async function uploadAttachmentToSharePoint(driveId, token, targetPath, name, contentType, bytes) {
  const safeName = (name || "attachment").replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-").trim() || "attachment";
  if (bytes && bytes.length > SP_SIMPLE_UPLOAD_MAX) {
    return uploadLargeAttachmentToSharePoint(driveId, token, targetPath, safeName, contentType, bytes);
  }
  let lastErr;
  for (let attempt = 1; attempt <= 2; attempt++) {
    const uploadRes = await fetchWithRetry("https://graph.microsoft.com/v1.0/drives/" + driveId + "/root:/" + encodeDrivePath(targetPath + "/" + safeName) + ":/content", {
      method: "PUT",
      headers: { "Authorization": "Bearer " + token, "Content-Type": contentType || "application/octet-stream" },
      body: bytes,
    }, { label: "graph upload " + safeName });
    if (!uploadRes.ok) {
      console.warn("Attachment upload HTTP failed:", safeName, uploadRes.status);
      return false;
    }
    // Parse the DriveItem out of the PUT response. Graph returns it with size,
    // etag, file (sometimes hashes). This is the only verification source that's
    // immediately consistent — no read-after-write race.
    let item = null;
    try { item = await uploadRes.json(); } catch { /* old Graph versions may return 204 */ }
    // Best-effort size match. If item lacks size (unusual), accept the upload —
    // we'd rather trust the HTTP 200/201 than reject a save on a metadata quirk.
    const remoteSize = item?.size;
    if (typeof remoteSize === "number" && remoteSize !== bytes.length) {
      lastErr = `size mismatch on PUT response: local=${bytes.length} remote=${remoteSize}`;
      console.warn(`[verify] ${safeName} attempt ${attempt}: ${lastErr} — retrying`);
      continue; // retry — next PUT overwrites
    }
    // Compute the local SHA-256 once, async, so the audit log carries an
    // integrity fingerprint the reconcile sweep can later cross-check.
    let localSha256 = null;
    try { localSha256 = await sha256Hex(bytes); } catch { /* non-fatal */ }
    // If the PUT response happened to include hashes (sometimes for small
    // files), opportunistically validate. Otherwise we trust size + the
    // deferred reconcile.
    const hashes = item?.file?.hashes || {};
    let verifiedAlgo = "size-from-put-response";
    let verifiedHash = String(bytes.length);
    if (hashes.sha256Hash && localSha256) {
      const remote = String(hashes.sha256Hash).toUpperCase();
      if (remote !== localSha256.toUpperCase()) {
        lastErr = `sha256 mismatch: local=${localSha256.slice(0,12)}… remote=${remote.slice(0,12)}…`;
        console.warn(`[verify] ${safeName} attempt ${attempt}: ${lastErr} — retrying`);
        continue;
      }
      verifiedAlgo = "sha256";
      verifiedHash = localSha256;
    }
    _recordVerifiedFile(safeName, bytes, contentType, {
      ok: true, algo: verifiedAlgo, localHash: verifiedHash,
      localSha256, // always recorded for later reconcile
    });
    return true;
  }
  console.warn(`[verify] ${safeName} could not be verified after 2 attempts: ${lastErr}`);
  // We *do not* throw or delete. The bytes are on SharePoint (the PUT returned
  // 200). The size mismatch is suspicious but the safer move is to keep the
  // file and let the reconcile sweep flag it.
  _recordVerifiedFile(safeName, bytes, contentType, {
    ok: true, algo: "size-mismatch-tolerated", localHash: String(bytes.length),
    localSha256: null,
  });
  return true;
}

// Record the hash+verify outcome for the most recent uploaded file. Mutates
// the last entry of lastAttachmentUploadStats.uploadedFiles (which was just
// appended by the caller in uploadInBatches) if it matches by name; otherwise
// pushes a fresh entry. The dual-shape covers both the Office and Graph paths.
function _recordVerifiedFile(safeName, bytes, contentType, verify) {
  if (!lastAttachmentUploadStats) return;
  const arr = lastAttachmentUploadStats.uploadedFiles || (lastAttachmentUploadStats.uploadedFiles = []);
  // sha256 prefers the explicit field, falls back to whatever algo carried it.
  const sha256 = verify.localSha256
              || (verify.algo === "sha256" ? verify.localHash : null);
  for (let i = arr.length - 1; i >= 0; i--) {
    if (arr[i].name === safeName) {
      arr[i].sha256 = sha256 || arr[i].sha256 || null;
      arr[i].verifiedAlgo = verify.algo;
      arr[i].verifiedHash = verify.localHash;
      arr[i].verified = verify.algo !== "size-mismatch-tolerated";
      return;
    }
  }
  arr.push({
    name: safeName,
    size: bytes?.length || 0,
    contentType: contentType || null,
    sha256,
    verifiedAlgo: verify.algo,
    verifiedHash: verify.localHash,
    verified: verify.algo !== "size-mismatch-tolerated",
  });
}

// Resumable upload for files > 4 MiB. Creates an upload session and PUTs
// fixed-size chunks with Content-Range headers. Retries each chunk on 5xx
// (the upload-session URL is durable across transient failures). Returns
// true on full success, false on any irrecoverable failure.
async function uploadLargeAttachmentToSharePoint(driveId, token, targetPath, safeName, contentType, bytes) {
  const sessionUrl = "https://graph.microsoft.com/v1.0/drives/" + driveId +
    "/root:/" + encodeDrivePath(targetPath + "/" + safeName) + ":/createUploadSession";
  let sessionRes;
  try {
    sessionRes = await fetchWithRetry(sessionUrl, {
      method: "POST",
      headers: { "Authorization": "Bearer " + token, "Content-Type": "application/json" },
      body: JSON.stringify({
        item: {
          "@microsoft.graph.conflictBehavior": "rename", // safety net on top of uniquifyNames
          name: safeName,
        },
      }),
    }, { label: "graph createUploadSession" });
  } catch (e) {
    console.warn("Large upload session creation failed:", safeName, e.message);
    return false;
  }
  if (!sessionRes.ok) {
    console.warn("Large upload session HTTP", sessionRes.status, "for", safeName);
    return false;
  }
  const session = await sessionRes.json();
  const uploadUrl = session.uploadUrl;
  if (!uploadUrl) {
    console.warn("Large upload session returned no uploadUrl for", safeName);
    return false;
  }

  const total = bytes.length;
  let offset = 0;
  while (offset < total) {
    const end = Math.min(offset + SP_UPLOAD_CHUNK_SIZE, total);
    const chunk = bytes.subarray(offset, end);
    const range = `bytes ${offset}-${end - 1}/${total}`;
    // The upload URL is pre-authenticated by Graph — DO NOT add Authorization
    // header (it returns 401 if you do). fetchWithRetry handles 503/504 here.
    let res;
    try {
      res = await fetchWithRetry(uploadUrl, {
        method: "PUT",
        headers: {
          "Content-Length": String(chunk.length),
          "Content-Range": range,
        },
        body: chunk,
      }, { label: `large upload ${safeName} ${offset}-${end - 1}`, timeoutMs: 300000 });
    } catch (e) {
      console.warn("Chunked upload network error at", range, "for", safeName, "—", e.message);
      // Best-effort cancel so we don't leave a half-built file on SharePoint
      try { await fetch(uploadUrl, { method: "DELETE" }); } catch {}
      return false;
    }
    if (res.status === 202) {
      // Server accepted chunk; continue
      offset = end;
      continue;
    }
    if (res.status === 200 || res.status === 201) {
      // Final chunk — upload complete. Trust the response body (the DriveItem)
      // for size verification. Hashes are computed asynchronously by SharePoint
      // and won't be present here for SP Online — that's fine; the reconcile
      // sweep checks them later when they're available.
      let item = null;
      try { item = await res.json(); } catch { /* tolerate empty body */ }
      const remoteSize = item?.size;
      if (typeof remoteSize === "number" && remoteSize !== bytes.length) {
        console.warn(`[verify] large file ${safeName}: size mismatch local=${bytes.length} remote=${remoteSize} — tolerating; reconcile will flag if persistent`);
      }
      let localSha256 = null;
      try { localSha256 = await sha256Hex(bytes); } catch { /* non-fatal */ }
      _recordVerifiedFile(safeName, bytes, contentType, {
        ok: true,
        algo: (typeof remoteSize === "number" && remoteSize === bytes.length) ? "size-from-chunked-response" : "size-mismatch-tolerated",
        localHash: String(bytes.length),
        localSha256,
      });
      return true;
    }
    // Permanent failure
    const errText = await res.text().catch(() => "");
    console.warn("Chunked upload failed", res.status, "at", range, "for", safeName, errText.slice(0, 120));
    try { await fetch(uploadUrl, { method: "DELETE" }); } catch {}
    return false;
  }
  // If we exit the loop without 200/201, something went wrong — treat as failure.
  console.warn("Chunked upload completed all chunks but never received 200/201 for", safeName);
  return false;
}
// ─── CONCURRENT-SAVE GUARD ────────────────────────────────────────────────────
// Wraps a save function so a second click during the first call's flight is
// ignored rather than launching a parallel save that races the version
// counter and produces phantom errors. Disables the supplied buttons during
// the flight; restores them when finished (success or error). Uses the
// `saveInFlight` module flag as a process-wide lock — only one save of any
// type can run at a time, since they all go through applyLocalChangeAndSave
// and would otherwise race on selectedProject's version.
async function withSaveGuard(name, fn, buttonIds = []) {
  if (saveLockBusy("actionStatus")) return;
  _takeSaveLock(name || "a save");
  const buttons = buttonIds.map(id => document.getElementById(id)).filter(Boolean);
  const wasDisabled = buttons.map(b => b.disabled);
  buttons.forEach(b => { b.disabled = true; });
  try {
    return await fn();
  } finally {
    _releaseSaveLock();
    buttons.forEach((b, i) => { if (!wasDisabled[i]) b.disabled = false; });
  }
}

// ─── SHARED FILING SCAFFOLDING ───────────────────────────────────────────────
// Every filing operation (Log RFI new/existing, Log Submittal new/existing,
// plus eventually Save SP and others) goes through the same boilerplate:
//   - check selectedProject + saveInFlight
//   - snapshot the mailbox item before any await (item-switch race protection)
//   - enqueue a crash-recovery intent in localStorage
//   - set saveInFlight = true
//   - try { runUpload } catch { log failed } finally { saveInFlight = false }
//   - on success, log success + dequeue
//
// Before this helper, that ~30 lines of scaffolding lived in each save flow
// (4× duplication, 5× counting Save SP). Adding the audit log this session
// meant editing 5 places and the risk of missing one. Now there's one place.
//
// runUpload receives { snapItem, statusElement, project } and returns:
//   {
//     sp_folder_url?: string,   // for the audit log
//     files?: array,            // for the audit log (defaults to lastAttachmentUploadStats.uploadedFiles)
//     status?: "success" | "partial",  // audit log status; defaults to "success"
//     error?: string,           // explanation if partial; for the audit log
//     successMessage?: string,  // text shown in the status banner on success
//     skip?: boolean,           // deliberate clean abort: nothing was filed, so dequeue
//                               // the intent and write no audit row
//   }
//
// opts (besides operation / statusElement / startMessage):
//   msgId, emailSubject   Override the audit row's msg_id / email_subject for flows
//                         that aren't keyed to the open email (RFI response and
//                         submittal review use "milestone:<kind>:<id>"; Save SP
//                         uses the stable internet message id). Default: the open
//                         item's id / subject.
//   holdsLock             The caller already holds the saveInFlight lock (Save SP
//                         runs inside withSaveGuard). Skip the lock check and
//                         leave release to the caller.
//
// Throwing from runUpload triggers the error path: status banner shows "✗ ..."
// and a "failed" audit log row is written. The queue entry stays in place so
// it surfaces on next taskpane open as a crash-recovery candidate.
async function withFilingScaffold(opts, runUpload) {
  const { operation, statusElement, startMessage = "⏳ Saving…", holdsLock = false } = opts;
  if (!selectedProject) {
    setStatus(statusElement, "error", "No project selected.");
    return;
  }
  if (!holdsLock && saveLockBusy(statusElement)) return;
  // Snapshot BEFORE any await — protects against item-switch races. The project
  // is snapshotted too: the audit row must name the project the save ran
  // against even if the user switches projects while it is in flight.
  const snapItem = emailItem;
  const project = selectedProject;
  const msgId = opts.msgId !== undefined ? opts.msgId : (snapItem?.itemId || null);
  const emailSubject = opts.emailSubject !== undefined ? opts.emailSubject : (snapItem?.subject || "");
  const queueId = enqueueFilingIntent({
    project_id:    project.id,
    project_name:  project.name || "",
    msg_id:        msgId,
    operation,
    email_subject: emailSubject,
  });
  if (!holdsLock) _takeSaveLock("filing this email (" + operation + ")");
  const stopBeat = startFilingHeartbeat(queueId);
  setStatus(statusElement, "info", startMessage);
  const tel = telemetryBegin(operation, { project_id: project.id, msg_id: msgId });
  let telOutcome = "failed", telErr = null;
  try {
    const result = await runUpload({ snapItem, statusElement, project });
    if (result?.skip) {
      telOutcome = "skip";
      dequeueFilingIntent(queueId);
      return result;
    }
    // The upload is what the user waited on; the audit-row write below is
    // counted in total_ms too, and shows as its own entry in calls.
    telOutcome = result?.status === "partial" || result?.status === "failed" ? result.status : "success";
    telErr = result?.error || null;
    tel.detail.files = Array.isArray(result?.files) ? result.files.length : (lastAttachmentUploadStats?.uploadedFiles || []).length;
    if (result?.successMessage != null) {
      setStatus(statusElement, "success", result.successMessage);
    }
    // Log first, dequeue only once the row landed — see completeFilingIntent.
    await completeFilingIntent(queueId, {
      project_id:    project.id,
      msg_id:        msgId,
      operation,
      email_subject: emailSubject || null,
      sp_folder_url: result?.sp_folder_url || null,
      files:         result?.files !== undefined ? result.files : (lastAttachmentUploadStats?.uploadedFiles || []),
      status:        result?.status || "success",
      error:         result?.error || null,
    });
    return result;
  } catch (e) {
    telOutcome = "failed"; telErr = e;
    setStatus(statusElement, "error", "✗ " + humanizeError(e));
    console.error("[filing:" + operation + "]", e);
    void logFilingOp({
      project_id:    project.id,
      msg_id:        msgId,
      operation,
      email_subject: emailSubject || null,
      status:        "failed",
      error:         e.message,
    });
    // Queue entry intentionally NOT dequeued — surfaces on next open as
    // a previous-save-did-not-complete banner.
  } finally {
    stopBeat();
    if (!holdsLock) _releaseSaveLock();
    if (telOutcome === "skip") telemetryCancel(tel); else telemetryEnd(tel, telOutcome, telErr);
  }
}

// ─── SAVE TO SHAREPOINT ───────────────────────────────────────────────────────
// Update an already-saved email's SharePoint + body fields in pms_project_emails
// (used when Save to SharePoint runs on a record that auto-save created earlier —
// avoids a duplicate row). PATCH by record_id; no unique-constraint dependency.
//
// Both patch helpers return the NUMBER OF ROWS THEY ACTUALLY UPDATED. A PostgREST
// PATCH whose filter matches nothing still answers 200, so "it didn't throw" is not
// evidence the link landed. `select=record_id` keeps return=representation cheap:
// without it the response would echo body_html_compressed for every matched row.
async function patchEmailSpFields(recordId, fields) {
  if (!recordId) return 0;
  const url = SUPABASE_URL + "/rest/v1/" + PROJECT_EMAILS_TABLE +
    "?record_id=eq." + encodeURIComponent(recordId) + "&select=record_id";
  const res = await fetchWithRetry(url, {
    method: "PATCH",
    headers: { ...SB_HEADERS, "Content-Type": "application/json", Prefer: "return=representation" },
    body: JSON.stringify(fields),
  }, { label: "sb project_emails sp-update" });
  if (!res.ok) throw new Error("pms_project_emails PATCH HTTP " + res.status + ": " + (await res.text()).slice(0, 150));
  const updated = await res.json().catch(() => []);
  return Array.isArray(updated) ? updated.length : 0;
}
// Patch by (project_id, msg_id) instead of the surrogate record_id. msg_id is the
// stable business key, so the SharePoint link lands on the correct row even if the
// inline record's id ever drifted — this is the direct cure for "saved to
// SharePoint but the link didn't stick."
async function patchEmailSpFieldsByMsg(projectId, msgId, fields) {
  if (!projectId || !msgId) return 0;
  const url = SUPABASE_URL + "/rest/v1/" + PROJECT_EMAILS_TABLE +
    "?project_id=eq." + encodeURIComponent(projectId) +
    "&msg_id=eq." + encodeURIComponent(msgId) + "&select=record_id";
  const res = await fetchWithRetry(url, {
    method: "PATCH",
    headers: { ...SB_HEADERS, "Content-Type": "application/json", Prefer: "return=representation" },
    body: JSON.stringify(fields),
  }, { label: "sb project_emails sp-update-by-msg" });
  if (!res.ok) throw new Error("pms_project_emails PATCH(by msg) HTTP " + res.status + ": " + (await res.text()).slice(0, 150));
  const updated = await res.json().catch(() => []);
  return Array.isArray(updated) ? updated.length : 0;
}
async function doSaveToSharePoint() {
  return withSaveGuard("save-sp", _doSaveToSharePoint, ["saveSpBtn", "saveRecordBtn"]);
}
async function _doSaveToSharePoint() {
  if (!selectedProject) { setStatus("actionStatus", "error", "Select a project first."); return; }
  if (!selectedProject.projectFolderUrl) { setStatus("actionStatus", "error", "No SharePoint folder on this project. Create one in the PMS first."); return; }
await ensureInternetMessageId(); // STABLE id so existingRecord + the SP patch resolve to the right row
const currentMsgId = getCurrentMessageRecordId();
const existingRecord = findSavedEmailRecord(selectedProject, currentMsgId);
// Read the Link To target up front so we can branch on it BEFORE the
// already-saved short-circuit below. Without this, the link operation
// is silently skipped when the user is adding a link to an email that
// was previously saved standalone.
const earlyLinkValue = (document.getElementById("linkToTarget")?.value || "");
if (existingRecord) {
  // If a Link To target is picked, run JUST the link operation against the
  // existing email record. This is the "I forgot to link the first time"
  // recovery path — the most common reason a user re-clicks Save SP on an
  // already-filed email is to add a link they couldn't pick before.
  if (earlyLinkValue) {
    setStatus("actionStatus", "info", "📎 Linking to RFI/Submittal…");
    const linkSnapItem = emailItem;
    try {
      const linkResult = await linkEmailToArtifact({
        linkValue: earlyLinkValue,
        emailRecord: existingRecord,
        snapItem: linkSnapItem,
      });
      if (linkResult.ok) {
        setStatus("actionStatus", "success", "✓ Linked existing email" + linkResult.label);
      } else {
        setStatus("actionStatus", "error", "✗ Link failed" + (linkResult.label || ""));
      }
    } catch (e) {
      setStatus("actionStatus", "error", "✗ Link failed: " + humanizeError(e));
    }
    // Reset link dropdown so subsequent saves don't re-link
    const linkToEl = document.getElementById("linkToTarget");
    if (linkToEl) linkToEl.value = "";
    try { refreshLoggedArtifactChips(); } catch {}
    try { refreshLinkToTargetDropdown(); } catch {}
    return;
  }
  // Already filed to SharePoint → nothing to upload; just refresh the indicator.
  if (existingRecord.spFolderUrl) { refreshEmailSavedIndicator(); return; }
  // Otherwise this email was logged to the project record (e.g. by auto-save on
  // tag) but never pushed to SharePoint. Fall through to upload the attachments
  // and UPDATE this same record below — don't bail, and don't duplicate the row.
}
  // Snapshot all per-item data SYNCHRONOUSLY before any await. Without this,
  // a fast item-switch (Office swaps mailbox.item silently on pinned panes)
  // mid-save would read fields from the new email — saving the wrong subject,
  // date, sender, or attachments into the current project's folder. The
  // generation counter alone can't protect later sync reads of `emailItem.*`.
  const snapItem = emailItem;
  // Guard against compose-mode appointments where subject is an async object,
  // not a string — a raw object here would blow up the later safeSubject.replace().
  const snapSubject = (typeof snapItem?.subject === "string") ? snapItem.subject : getResolvedItemSubject();
  const snapDate = await getEmailDateReliable(snapItem);
  const snapFromName = snapItem?.from?.displayName || "";
  const snapFromAddr = snapItem?.from?.emailAddress || "";
  // Capture recipients in the same snapshot so an item-switch mid-save can't
  // record one email's TO list under a different email's record. Format
  // matches PMS-side: comma-separated email addresses.
  const snapTo = (snapItem?.to || []).map(r => r.emailAddress).filter(Boolean).join(", ");
  const snapCc = (snapItem?.cc || []).map(r => r.emailAddress).filter(Boolean).join(", ");
  const snapItemId = snapItem?.itemId || "";
  const saveGen = itemContextGeneration; // capture for stale-write detection
  // Read the "Link to RFI/Sub" dropdown synchronously so it can't drift if
  // the user switches projects mid-save.
  const linkToValue = (document.getElementById("linkToTarget")?.value || "");
  // Crash-recovery queue, heartbeat, audit row and failure handling all come
  // from withFilingScaffold (the same path as the RFI / submittal flows). The
  // body below is the save itself and reports its outcome through the return
  // value. withSaveGuard already holds the saveInFlight lock, hence holdsLock.
  await withFilingScaffold({
    operation:    "email-sp",
    statusElement: "actionStatus",
    startMessage: "⏳ " + pickSavingMessage(),
    msgId:        currentMsgId,
    emailSubject: snapSubject,
    holdsLock:    true,
  }, async () => {
    const token = await getToken();
    const { driveId, libraryUrl: spLibUrl } = await resolveSpIdsFor(selectedProject);
    // Phase 3: fetch body HTML once up front so we can both upload to SharePoint
    // AND store the compressed version on the project record.
    // Track body-fetch failure separately so we can surface it in the success
    // message — previously a silent "" fallback meant the user thought everything
    // worked but the email record had no readable body.
    let bodyHtml = await getEmailBodyHtml(token, snapItem);
    const bodyFetchFailed = !bodyHtml || bodyHtml.length === 0;
    // Inline images arrive as cid: refs (bytes live as inline attachments) and
    // don't render in the PMS log — re-embed them as downscaled data: URIs so they
    // show. Best-effort; on failure the original body is kept (SharePoint has the
    // full-res originals regardless).
    if (bodyHtml) {
      try { bodyHtml = await embedInlineImagesAsDataUris(bodyHtml, token); }
      catch (e) { console.warn("[inline-img] log embed failed:", e.message); }
    }
    const compressedBody = bodyHtml ? compressHtmlAddin(bodyHtml) : "";
    const projFolderName = safeDecodeFolderUrl(selectedProject.projectFolderUrl.split("/").pop());
    const d = new Date(snapDate);
    // Folder name = YYYY_MM_DD + (custom name if user set one, else cleaned subject).
    const customCleaned = _customSpFolderName
      ? _customSpFolderName.replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-").replace(/\s+/g, " ").trim().slice(0, 70)
      : "";
    const safeSubject = (snapSubject || "No Subject").replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-").replace(/\s+/g, " ").trim().slice(0, 70);
    const folderTail = customCleaned || safeSubject;
    const emailFolderName = d.getFullYear() + "_" + String(d.getMonth() + 1).padStart(2, "0") + "_" + String(d.getDate()).padStart(2, "0") + " " + folderTail;
    const targetPath  = await ensureSpFolderChain(driveId, token, projFolderName, ["Emails", emailFolderName]);
    // Re-check generation right before destructive writes. If the user has
    // switched to a different item during folder-resolution, abort cleanly
    // rather than continuing with a mix of old-item folder + new-item body.
    if (saveGen !== itemContextGeneration) {
      setStatus("actionStatus", "info", "Save aborted — you switched emails. Click Save again on the email you want to file.");
      // Deliberate abort before any file or record was written: the scaffold
      // clears the intent and writes no audit row, so it can't resurface as a
      // "did not complete" save once its heartbeat lapses.
      return { skip: true };
    }
    // The folder's JSON also says which email this is, for anything that reads
    // the folder later without the PMS record.
    await writeSpMetadataSidecar(driveId, token, targetPath, Object.assign(buildAddinMetadata(selectedProject, "correspondence"), {
      email: { subject: snapSubject || "", from: snapFromName || "", fromAddress: snapFromAddr || "", date: snapDate ? new Date(snapDate).toISOString() : "" },
    }));
    // Pass snapItem so the attachment loop reads from the captured item, not
    // the live module global — protects against item-switch corruption where
    // bytes from a different email could otherwise be filed under this folder.
    const attCount    = await uploadEmailAndAttachments(driveId, token, targetPath, snapItem);
    // Say on each filed attachment which email it came with (the file's
    // Description field in SharePoint). Names are copied now: the stats object
    // is reused by the next save.
    void stampSavedEmailAttachments(driveId, token, targetPath,
      (lastAttachmentUploadStats?.uploadedFiles || []).map(f => f.name).filter(Boolean),
      attachmentDescription(selectedProject, { subject: snapSubject, fromName: snapFromName, fromAddr: snapFromAddr, date: snapDate },
        msalAccount?.name || msalAccount?.username),
      selectedProject?.id);
    const spFolderUrl = spLibUrl + "/" + targetPath.split("/").map(encodeURIComponent).join("/");
    const msgId = currentMsgId;
    // Capture attachment names from the upload stats so PMS displays them on
    // the saved email card. Names are populated by uploadEmailAndAttachments
    // even if some uploads later failed — the email still HAS the attachments.
    const attachmentNames = withoutSignatureImages(lastAttachmentUploadStats?.attemptedNames || []);
    const emailRecord = {
      id: existingRecord ? existingRecord.id : uid(), msgId,
      subject: snapSubject,
      from: snapFromName,
      fromAddress: snapFromAddr,
      to: snapTo,
      cc: snapCc,
      date: snapDate,
      bodyText: bodyHtml ? stripHtmlToText(bodyHtml) : "",
      bodyHtmlCompressed: compressedBody,
      bodyHtmlSize: bodyHtml.length,
      hasAttachments: attachmentNames.length > 0,
      attachmentNames,
      spFolderUrl, links: [],
      savedAt: new Date().toISOString(),
      savedBy: _getCurrentUserEmail() || "",
    };
    // A save where nothing reached SharePoint (the email copy failed and no
    // attachment uploaded, or every attachment failed: a 403 on the library,
    // say) must NOT mark the email as filed. The pane reads a folder link as
    // "already filed" and then ignores Save, so the retry the warning offers
    // would do nothing and the files would never be saved (2026-12-04).
    const _up = lastAttachmentUploadStats || {};
    const filedNothing = !(attCount > 0) &&
      (_up.emailHtmlOk === false || (_up.attempted || 0) > 0);
    if (filedNothing) emailRecord.spFolderUrl = "";
    // If this email was already logged (auto-save) and THIS pass couldn't fetch a
    // body, keep the body the earlier save captured — don't blank it out.
    if (existingRecord && !(emailRecord.bodyHtmlSize > 0)) {
      emailRecord.bodyText = existingRecord.bodyText || emailRecord.bodyText;
      emailRecord.bodyHtmlCompressed = existingRecord.bodyHtmlCompressed || emailRecord.bodyHtmlCompressed;
      emailRecord.bodyHtmlSize = existingRecord.bodyHtmlSize || emailRecord.bodyHtmlSize;
    }
    // The pms_project_emails row written below is the email's only record on the
    // project (the project row itself is not touched), so a failure there is a
    // failed save, not a search-index hiccup.
    let indexSaveFailed = false;
    let spLinkAttachFailed = false;
    try {
      if (existingRecord) {
        // Auto-save already inserted the search-index row; just patch in the
        // SharePoint URL + attachment names (and refresh the body if we got one)
        // so we update that one row instead of inserting a duplicate.
        // Patch by the record's STORED msg_id (not its surrogate id), so the link
        // lands on the right row whether it was keyed by internetMessageId or a
        // legacy REST id.
        const patchMsgId = existingRecord.msgId || currentMsgId;
        const spPatchFields = {
          sp_folder_url: filedNothing ? "" : (spFolderUrl || ""),
          saved_to_sharepoint: !filedNothing,
          attachment_names: attachmentNames || [],
        };
        // Refresh the stored body only when this pass actually fetched one.
        // existingRecord comes from the metadata cache and carries no body, so
        // patching unconditionally blanked a good body whenever Outlook could
        // not hand the body over on the SharePoint save.
        if (emailRecord.bodyHtmlSize > 0) {
          spPatchFields.body_text = emailRecord.bodyText || "";
          spPatchFields.body_html_compressed = emailRecord.bodyHtmlCompressed || null;
          spPatchFields.body_html_size = emailRecord.bodyHtmlSize;
        }
        let matched = await patchEmailSpFieldsByMsg(selectedProject.id, patchMsgId, spPatchFields);
        // A 0-row match means msg_id drifted between the auto-save and now, so the
        // PATCH quietly updated nothing. Retry against the surrogate record_id
        // before giving up: that key can survive an id change the business key
        // did not. This is the "saved to SharePoint but the link didn't stick"
        // failure, now detected instead of assumed away.
        if (matched === 0 && existingRecord.id) {
          console.warn("[sp-link] PATCH by msg_id matched 0 rows; retrying by record_id", patchMsgId);
          matched = await patchEmailSpFields(existingRecord.id, spPatchFields);
        }
        if (matched === 0) {
          // Nothing in pms_project_emails carries the folder URL. Leave the cache
          // untouched so the indicator keeps the link hidden, and tell the user
          // rather than showing a link the project record cannot back up.
          spLinkAttachFailed = true;
          console.warn("[sp-link] no pms_project_emails row updated for", selectedProject.id, patchMsgId);
        } else {
          // Keep the filed-email metadata cache in step with the PATCH. Without
          // this the indicator re-reads the stale cached row and hides the folder
          // link even though the save succeeded.
          _patchEmailMetaLocal(selectedProject.id, patchMsgId, {
            spFolderUrl: filedNothing ? "" : (spFolderUrl || ""),
            savedToSharePoint: !filedNothing,
          });
        }
      } else {
        const wrote = await saveProjectEmailRow(selectedProject.id, emailRecord, !filedNothing);
        if (wrote && wrote.duplicate) {
          // Filed here since the pane last looked (another person or pane):
          // attach the SharePoint folder to that row instead.
          const matched = await patchEmailSpFieldsByMsg(selectedProject.id, emailRecord.msgId, {
            sp_folder_url: filedNothing ? "" : (spFolderUrl || ""),
            saved_to_sharepoint: !filedNothing,
            attachment_names: attachmentNames || [],
          });
          if (matched === 0) spLinkAttachFailed = true;
          else _patchEmailMetaLocal(selectedProject.id, emailRecord.msgId, { spFolderUrl: filedNothing ? "" : (spFolderUrl || ""), savedToSharePoint: !filedNothing });
        }
      }
    } catch (idxErr) {
      console.warn("project_emails write failed:", idxErr);
      indexSaveFailed = true;
    }
    // Optional: if the user picked a "Link to RFI/Sub" target, copy the email
    // into that artifact's /IN folder and add a links[] entry. Best-effort —
    // primary save already succeeded so we never throw out of this branch.
    const linkResult = await linkEmailToArtifact({ linkValue: linkToValue, emailRecord, snapItem });
    const attMsg = attCount ? " + " + attCount + " attachment" + (attCount > 1 ? "s" : "") : "";
    const attempted = lastAttachmentUploadStats?.attempted || 0;

    // Compose status message accounting for ALL partial-failure modes (Issues #6, #7, #8):
    //   - body fetch failed → email.html was uploaded with "(No body)"
    //   - some attachments failed → user sees "X / Y uploaded"
    //   - all attachments failed → error
    //   - search-index write failed → email won't appear in PMS email-search results
    const warnings = [];
    if (bodyFetchFailed) warnings.push("⚠ Email body could not be retrieved from Outlook — saved record will show '(No body)' until you re-save when the email is reachable.");
    if (attempted > 0 && attCount > 0 && attCount < attempted) {
      const failedNames = (lastAttachmentUploadStats?.failed || []).slice(0, 2).join("; ");
      warnings.push("⚠ Only " + attCount + "/" + attempted + " attachments uploaded" + (failedNames ? " (failed: " + failedNames + ")" : "") + ".");
    }
    if (lastAttachmentUploadStats?.emailHtmlOk === false) warnings.push("⚠ The copy of the email (email.html) did not upload. Save again to retry.");
    if (indexSaveFailed) warnings.push("⚠ The files are in SharePoint, but the email was NOT recorded on the project, so it will not show in the PMS. Save again to retry.");
    if (spLinkAttachFailed) warnings.push("⚠ Files are in SharePoint, but the project record link did not attach. Open the folder from the project in PMS, or re-save this email to retry the link.");

    const linkSuffix = linkResult.label || "";
    if (attempted > 0 && attCount === 0) {
      const sample = (lastAttachmentUploadStats?.failed || []).slice(0, 2).join("; ");
      setStatus("actionStatus", "error", "Email saved, but 0/" + attempted + " attachments uploaded. " + (sample ? "Failed: " + sample + ". " : "") + "Try saving again — if it keeps failing, check your connection (VPN?)." + (warnings.length ? " " + warnings.join(" ") : "") + linkSuffix);
    } else if (indexSaveFailed) {
      setStatus("actionStatus", "error", "Saved to SharePoint" + attMsg + " only. " + warnings.join(" ") + linkSuffix);
    } else if (warnings.length > 0) {
      setStatus("actionStatus", "info", "✓ Saved to SharePoint" + attMsg + " and project record. " + warnings.join(" ") + linkSuffix);
    } else if (attempted === 0) {
      setStatus("actionStatus", "info", "Email saved to SharePoint, but no attachments were detected by Outlook/Graph for this message." + linkSuffix);
    } else {
      setStatus("actionStatus", "success", "✓ Saved to SharePoint" + attMsg + " and project record." + linkSuffix);
    }
    // Append to the filing-integrity audit log so PMS can reconcile this save.
    // Status reflects whether the upload was clean or partial — verified flag
    // gets set by Phase 2 read-back once that lands. Written (and awaited) by
    // completeFilingIntent below, after the UI refresh, so the queue entry is
    // only cleared once the row has actually landed.
    // A detached SP link counts as partial: the bytes are filed but the project
    // record can't point at them, which is exactly what a reconcile sweep needs
    // to see. Without this the row would log clean and the miss would be
    // invisible to everything except the user who happened to read the banner.
    const status =
      (attempted > 0 && attCount === 0)            ? "failed" :
      (attempted > 0 && attCount < attempted)      ? "partial" :
      spLinkAttachFailed                           ? "partial" :
      indexSaveFailed                              ? "partial" :
      "success";
    const filingOutcome = {
      sp_folder_url: spFolderUrl,
      files:         (lastAttachmentUploadStats?.uploadedFiles || []),
      status,
      error:         status === "success" ? null : (warnings.join(" ") || `${attCount}/${attempted} uploaded`),
    };
    // One-shot custom name consumed — clear so the next email's save uses
    // subject-default unless explicitly renamed again.
    _customSpFolderName = "";
    // Same one-shot semantics for the Link To target: don't carry over from
    // one save to the next. Refresh chips so the new artifact-source-id
    // chip + the just-linked RFI both show up.
    const linkToEl = document.getElementById("linkToTarget");
    if (linkToEl) linkToEl.value = "";
    try { refreshLoggedArtifactChips(); } catch {}
    try { refreshLinkToTargetDropdown(); } catch {}
    recordSaveAndCelebrate();
    refreshEmailSavedIndicator(true);
    // Save completed without throwing: the scaffold writes the audit row, then
    // clears the crash-recovery queue entry once the row has landed. (Partial
    // successes still dequeue: the user has the status message and a "partial"
    // audit log row; the queue is only for crash recovery.)
    return filingOutcome;
  });
}
// Step tracker for the record-only save. The quiet auto-log used to show one
// unchanging "Logging email to project…" line for as long as it took, so a slow
// save and a hung one looked identical. This names the step in the status once
// the save passes 8s, and keeps per-step timings so a slow save reports where
// the time went instead of leaving everyone guessing.
const LOG_SLOW_MS = 15000;
function _startLogSteps() {
  const t0 = Date.now();
  const timings = [];
  let current = "";
  const ticker = setInterval(() => {
    const el = document.getElementById("actionStatus");
    // Only touch the status while OUR in-progress line is still the one showing.
    if (!current || !el || !(el.textContent || "").includes("Logging email to project")) return;
    const secs = Math.round((Date.now() - t0) / 1000);
    if (secs >= 8) setStatus("actionStatus", "info", "⏳ Logging email to project… still working (" + current + ", " + secs + "s)");
  }, 2000);
  return {
    async run(label, fn) {
      const s0 = Date.now();
      current = label;
      try { return await fn(); }
      finally { timings.push({ label, ms: Date.now() - s0 }); }
    },
    stop() {
      clearInterval(ticker);
      current = "";
      const totalMs = Date.now() - t0;
      const slowest = timings.slice().sort((a, b) => b.ms - a.ms)[0] || null;
      if (totalMs >= LOG_SLOW_MS) {
        console.warn("[log-email] slow save: " + Math.round(totalMs / 1000) + "s — " +
          timings.map(t => t.label + " " + (t.ms / 1000).toFixed(1) + "s").join(", "));
      }
      return { totalMs, slowest, timings };
    },
  };
}
async function doSaveToProjectRecordOnly() {
  return withSaveGuard("save-record", _doSaveToProjectRecordOnly, ["saveSpBtn", "saveRecordBtn"]);
}
async function _doSaveToProjectRecordOnly(quiet = false) {
  if (!selectedProject) { if (!quiet) setStatus("actionStatus", "error", "Select a project first."); return; }
  // Pin the email, the project and the item generation BEFORE any await, as the
  // SharePoint save does. Both globals change when the user clicks another
  // email: the body fetch and image embedding can take 25 s, and reading
  // emailItem.from / selectedProject.id after them crashed on null (29 emails
  // left unfiled, 2026-11-13 to 12-01) or, on a fast switch, could have saved
  // one email's body under another's sender and subject.
  const snapItem = emailItem;
  const projAtSave = selectedProject;
  const genAtStart = itemContextGeneration;
  if (!snapItem) return;
  // Body-only save works regardless of attachments — the visual emphasis (de-emph
  // + caption) is the soft nudge toward SharePoint when attachments exist.
  // No confirm dialog: trust the user's intent, surface the consequence in the
  // post-save card ("3 attachments not filed").
  await ensureInternetMessageId(); // STABLE id before we key/look-up the record
  // The id is read from the live item. If the user moved on during that header
  // read, it may be the next email's id: stop, and let the next open log it.
  if (itemContextGeneration !== genAtStart) return;
  const msgId = getCurrentMessageRecordId();
  if (findSavedEmailRecord(projAtSave, msgId)) {
    refreshEmailSavedIndicator();
    return;
  }
  // Always show an in-progress indicator (even on quiet auto-save) so users don't
  // click off the email mid-capture. Quiet only suppresses the celebration.
  setStatus("actionStatus", "info", quiet ? "⏳ Logging email to project…" : "⏳ " + pickSavingMessage());
  let ok = false;
  let failErr = null;
  const steps = _startLogSteps();
  const tel = telemetryBegin(quiet ? "email-autolog" : "email-record", { project_id: projAtSave.id, msg_id: msgId });
  try {
    // Phase 3: capture and compress body so PMS can render it without a Graph round-trip.
    const token = await steps.run("signing in to Microsoft", () => getToken());
    let bodyHtml = await steps.run("reading the email body", () => getEmailBodyHtml(token, snapItem));
    const bodyFetchFailed = !bodyHtml || bodyHtml.length === 0;
    // Inline images arrive as cid: refs (bytes live as inline attachments) and
    // don't render in the PMS log — re-embed them as downscaled data: URIs so they
    // show. Best-effort; on failure the original body is kept (SharePoint has the
    // full-res originals regardless).
    if (bodyHtml) {
      // Time-boxed: pictures are a nicety, the log entry is not. On timeout the
      // original body (cid: refs) is kept, same as any other embed failure.
      try {
        const srcHtml = bodyHtml;
        bodyHtml = await steps.run("embedding inline images", () =>
          _withTimeLimit(embedInlineImagesAsDataUris(srcHtml, token), 25000, "inline images"));
      }
      catch (e) { console.warn("[inline-img] log embed failed:", e.message); }
    }
    const compressedBody = bodyHtml ? compressHtmlAddin(bodyHtml) : "";
    // Sizes explain most slow logs (big inline images ride in the body).
    tel.detail.body_chars = bodyHtml ? bodyHtml.length : 0;
    tel.detail.body_compressed_chars = compressedBody.length;
    const from = snapItem.from;
    const to = (snapItem.to || []).map(r => r.emailAddress).filter(Boolean).join(", ");
    const cc = (snapItem.cc || []).map(r => r.emailAddress).filter(Boolean).join(", ");
    // Lightweight metadata fetch — names only, no byte download. Tries
    // Office.js first, falls back to Graph if Office.js reports 0 attachments
    // (which it sometimes silently does even when attachments exist).
    const attachmentNames = await steps.run("listing attachments", () => getAttachmentNamesOnly(snapItem, token));
    const emailDate = await steps.run("reading the send date", () => getEmailDateReliable(snapItem));
    const emailRecord = {
      id: uid(), msgId,
      subject: (typeof snapItem.subject === "string" ? snapItem.subject : "") || "",
      from: from?.displayName || "",
      fromAddress: from?.emailAddress || "",
      to,
      cc,
      date: emailDate,
      bodyText: bodyHtml ? stripHtmlToText(bodyHtml) : "",
      bodyHtmlCompressed: compressedBody,
      bodyHtmlSize: bodyHtml.length,
      hasAttachments: attachmentNames.length > 0,
      attachmentNames,
      spFolderUrl: "", links: [],
      savedAt: new Date().toISOString(),
      savedBy: _getCurrentUserEmail() || "",
      savedToSharePoint: false,
    };
    // One write: the pms_project_emails row is the email's record on the
    // project. It throws on failure (caught below as a failed save) and reports
    // an email someone else already filed here as a success.
    await steps.run("saving to the project", () => saveProjectEmailRow(projAtSave.id, emailRecord, false));
    const warnings = [];
    if (bodyFetchFailed) warnings.push("⚠ Email body could not be retrieved from Outlook.");
    if (warnings.length > 0) {
      setStatus("actionStatus", "info", "✓ Saved to project record. " + warnings.join(" "));
    } else if (!quiet) {
      setStatus("actionStatus", "success", "✓ Saved to project record (no SharePoint upload).");
    }
    if (!quiet) recordSaveAndCelebrate();
    refreshEmailSavedIndicator(!quiet);
    ok = true;
    // A request saved to a pipeline project by hand: its attachments go to the
    // proposal folder so Claude can read the RFP. Not on a quiet auto-log (the
    // row's File button covers those), and never awaited: the email is filed.
    if (!quiet && attachmentNames.length > 0 && !isProjectAwarded(projAtSave) && projAtSave.proposalFolderUrl) {
      void fileRequestAttachments(projAtSave, snapItem);
    }
    if (quiet) _autoFiledLog[msgId] = { projectId: projAtSave.id, projectName: projAtSave.name || "", at: Date.now() };
  } catch (e) {
    failErr = e;
    if (!quiet) setStatus("actionStatus", "error", "✗ " + humanizeError(e));
    else console.warn("auto-save record failed:", e);
  } finally {
    // Never strand the "⏳ Logging email to project…" transient as a perpetual
    // spinner. If it's STILL the active status after we finish — a quiet auto-save
    // that failed on a transient conflict (common while a sweep is churning project
    // versions), or a post-save refresh that didn't find the record — resolve it:
    // clear on success, or point at the manual Save button on failure. Guarded on
    // the in-progress text, so real "Saved"/"Logged"/"Auto-tagged" messages survive.
    const took = steps.stop();
    tel.steps = took.timings;
    telemetryEnd(tel, ok ? "success" : "failed", failErr);
    const el = document.getElementById("actionStatus");
    if (el && (el.textContent || "").includes("Logging email to project")) {
      // A slow-but-successful log says so, and names the step that ate the
      // time — otherwise the only trace of a 3-minute save is a user's memory.
      if (ok && took.totalMs >= LOG_SLOW_MS) {
        setStatus("actionStatus", "info", "✓ Logged to project — slower than usual (" + Math.round(took.totalMs / 1000) + "s" +
          (took.slowest ? "; slowest step: " + took.slowest.label + ", " + Math.round(took.slowest.ms / 1000) + "s" : "") + ").");
      }
      else if (ok) setStatus("actionStatus", "", "");
      else setStatus("actionStatus", "info", "Couldn't auto-log this email — reopen it or use 🗂️ Save to Project.");
    }
  }
}
// ─── LOG NOTE ─────────────────────────────────────────────────────────────────
// Categories that get the full meeting-template page (title + metadata table +
// Discussion / Decisions / Action Items sections). These three are structured
// note types where the user types meeting/visit notes; everything else uses
// the email-body builder below — the page IS the email body, with a header.
const MEETING_NOTE_CATEGORIES = ["Client Meeting", "Internal Meeting", "Site Visit"];
function isMeetingNoteCategory(cat) { return MEETING_NOTE_CATEGORIES.includes(cat); }

// Email-body OneNote page — used for non-meeting categories (Site Visit,
// Decision, Issue, Client Communication, Internal, Action Item, General).
// The email body becomes the page content directly, so embedded images and
// formatting survive. Optional user-typed note appears above the body as a
// short "Setty note" header if present.
function buildAddinEmailNotePageHtml(title, category, dateStr, fromName, fromEmail, emailBodyHtml, userNote, project) {
  // Same print-friendly typography as the meeting template — so all add-in
  // OneNote pages read as one consistent document family.
  const NAVY = "#1F3864";
  const TEXT_DARK = "#222";
  const GRAY_BORDER = "#BFBFBF";
  const GRAY_LIGHT = "#F2F2F2";
  const td = "padding:6px 12px;font-size:11pt;border:1px solid " + GRAY_BORDER;
  const th = td + ";font-weight:bold;background:" + GRAY_LIGHT;
  const h2 = "font-family:Calibri,Arial,sans-serif;font-size:14pt;color:" + NAVY +
             ";border-bottom:1px solid " + GRAY_BORDER + ";padding-bottom:2px;margin-top:18px;margin-bottom:8px";

  const dateFmt = dateStr ? new Date(dateStr).toLocaleDateString("en-US", {
    weekday: "long", month: "long", day: "numeric", year: "numeric", hour: "numeric", minute: "2-digit"
  }) : "";
  const fromStr = [fromName, fromEmail ? `&lt;${fromEmail}&gt;` : ""].filter(Boolean).join(" ");
  const safeTitle = escapeOneNoteTextAddin(title);
  const safeUserNote = escapeOneNoteTextAddin(userNote || "");
  const safeFromStr = escapeOneNoteTextAddin(fromStr);
  const safeCategory = escapeOneNoteTextAddin(category || "Note");
  const safeProjNo = escapeOneNoteTextAddin(project?.projectNumber || "");
  const safeProjNm = escapeOneNoteTextAddin(project?.name || "");
  const projSubtitle = (safeProjNo || safeProjNm)
    ? "<div style='font-family:Calibri,Arial,sans-serif;font-size:10.5pt;color:#44546A;letter-spacing:.04em;text-transform:uppercase;margin:0 0 4px'>"
      + safeProjNo + (safeProjNo && safeProjNm ? " · " : "") + safeProjNm + "</div>"
    : "";
  return ""
    + "<div style='max-width:7.5in;font-family:Calibri,Arial,sans-serif;font-size:11pt;color:" + TEXT_DARK + ";line-height:1.5'>"
    + projSubtitle
    + "<h1 style='font-family:Calibri,Arial,sans-serif;font-size:20pt;color:" + NAVY + ";margin:0 0 6px;padding-bottom:6px;border-bottom:2px solid " + NAVY + "'>" + safeCategory + "</h1>"
    + "<div style='font-family:Calibri,Arial,sans-serif;font-size:13pt;font-weight:600;color:" + NAVY + ";margin-bottom:14px'>" + safeTitle + "</div>"
    + "<table style='border-collapse:collapse;width:100%;font-family:Calibri,Arial,sans-serif;margin-bottom:14px'>"
    + (dateFmt ? "<tr><td style='" + th + ";width:120px'>Date</td><td style='" + td + "'>" + dateFmt + "</td></tr>" : "")
    + (fromStr ? "<tr><td style='" + th + ";width:120px'>From</td><td style='" + td + "'>" + safeFromStr + "</td></tr>" : "")
    + "</table>"
    + (userNote ? "<h2 style='" + h2 + "'>Note</h2><p style='font-family:Calibri,Arial,sans-serif;font-size:11pt;margin:0'>" + safeUserNote.replace(/\n/g, "<br>") + "</p>" : "")
    + "<h2 style='" + h2 + "'>Email</h2>"
    + (emailBodyHtml || "<p style='font-family:Calibri,Arial,sans-serif;color:#666;font-style:italic'>(No body content — this email may be a system notification, share invite, or attachment-only message.)</p>")
    + "</div>";
}

function buildAddinMeetingPageHtml(title, category, dateStr, participants, body, project) {
  // Print-friendly typography — mirrors the PMS importer so OneNote pages
  // generated from either side look identical. Calibri 11pt body, navy
  // headings, max-width 7.5in for letter-sized print / paste-to-email.
  const NAVY = "#1F3864";
  const TEXT_DARK = "#222";
  const GRAY_BORDER = "#BFBFBF";
  const GRAY_LIGHT = "#F2F2F2";
  const td = "padding:6px 12px;font-size:11pt;border:1px solid " + GRAY_BORDER;
  const th = td + ";font-weight:bold;background:" + GRAY_LIGHT;
  const h2 = "font-family:Calibri,Arial,sans-serif;font-size:14pt;color:" + NAVY +
             ";border-bottom:1px solid " + GRAY_BORDER + ";padding-bottom:2px;margin-top:18px;margin-bottom:8px";

  // Date is already inside the Notes block ("Start: …"), so no Date row.
  // No H1 / Type / Attendees row — see PMS importer for the reasoning;
  // the cleanedBody preserves the bulleted attendees list.
  const cleanedBody = stripMeetingBoilerplateAddin(body);
  const safeTitle  = escapeOneNoteTextAddin(title);
  const safeProjNo = escapeOneNoteTextAddin(project?.projectNumber || "");
  const safeProjNm = escapeOneNoteTextAddin(project?.name || "");
  const projSubtitle = (safeProjNo || safeProjNm)
    ? "<div style='font-family:Calibri,Arial,sans-serif;font-size:10.5pt;color:#44546A;letter-spacing:.04em;text-transform:uppercase;margin:0 0 4px'>"
      + safeProjNo + (safeProjNo && safeProjNm ? " · " : "") + safeProjNm + "</div>"
    : "";
  return ""
    + "<div style='max-width:7.5in;font-family:Calibri,Arial,sans-serif;font-size:11pt;color:" + TEXT_DARK + ";line-height:1.5'>"
    + projSubtitle
    + "<h1 style='font-family:Calibri,Arial,sans-serif;font-size:20pt;color:" + NAVY + ";margin:0 0 6px;padding-bottom:6px;border-bottom:2px solid " + NAVY + "'>" + (category === "Site Visit" ? "Site Visit" : "Meeting Minutes") + "</h1>"
    + "<div style='font-family:Calibri,Arial,sans-serif;font-size:13pt;font-weight:600;color:" + NAVY + ";margin-bottom:14px'>" + safeTitle + "</div>"
    // Bordered box for meeting details — same visual treatment as the PMS
    // importer. No Notes label / no grey side panel; just a clean polished
    // block aligned to the page margin.
    + (cleanedBody
        ? "<div style='border:1px solid " + GRAY_BORDER + ";background:#FAFAFA;padding:12px 14px;margin-bottom:16px;font-family:Calibri,Arial,sans-serif;font-size:11pt'>"
          + "<pre style='font-family:Calibri,Arial,sans-serif;font-size:11pt;white-space:pre-wrap;margin:0;color:" + TEXT_DARK + "'>" + cleanedBody + "</pre>"
          + "</div>"
        : "")
    + "<h2 style='" + h2 + "'>Discussion</h2><p>&nbsp;</p>"
    + "<h2 style='" + h2 + "'>Decisions</h2><p>&nbsp;</p>"
    + "<h2 style='" + h2 + "'>Action Items</h2>"
    + "<table style='border-collapse:collapse;width:100%;font-family:Calibri,Arial,sans-serif;font-size:11pt;margin-top:6px'>"
    + "<tr style='background:" + NAVY + ";color:#fff'>"
      + "<th style='padding:6px 12px;text-align:left;font-weight:600;border:1px solid " + NAVY + "'>Item</th>"
      + "<th style='padding:6px 12px;text-align:left;font-weight:600;border:1px solid " + NAVY + "'>Owner</th>"
      + "<th style='padding:6px 12px;text-align:left;font-weight:600;border:1px solid " + NAVY + "'>Due</th>"
    + "</tr>"
    + "<tr><td style='" + td + "'>&nbsp;</td><td style='" + td + "'>&nbsp;</td><td style='" + td + "'>&nbsp;</td></tr>"
    + "</table>"
    + "</div>";
}


// Fetch the current Outlook email's HTML body for forwarding. Returns ""
// if no email is selected or the API errors.
function getCurrentEmailBodyHtml() {
  return new Promise(resolve => {
    if (!emailItem?.body?.getAsync) { resolve(""); return; }
    try {
      emailItem.body.getAsync(Office.CoercionType.Html, r => {
        resolve(r.status === Office.AsyncResultStatus.Succeeded ? (r.value || "") : "");
      });
    } catch (e) { resolve(""); }
  });
}

// Send-to-Teams handler. Posts the selected email's subject + body directly
// to the project's Teams channel via Graph (POST .../channels/{id}/messages)
// using the ChannelMessage.Send scope PMS already has for milestone cards.
// No email roundtrip → instant delivery. Trade-off: no "Sent" record in
// Outlook, and file attachments don't transfer (would need a separate
// upload-to-filesFolder + reference flow, deferred for v2).
function getTeamsSentMap() {
  try { return JSON.parse(localStorage.getItem(TEAMS_SENT_MAP_STORAGE_KEY) || "{}"); } catch { return {}; }
}
function markEmailSentToTeams(channelId) {
  const msgId = getCurrentMessageRestId();
  if (!msgId) return;
  const map = getTeamsSentMap();
  map[msgId] = { channelId, teamId: TEAMS_TEAM_ID };
  localStorage.setItem(TEAMS_SENT_MAP_STORAGE_KEY, JSON.stringify(map));
}
function refreshTeamsBtn() {
  const btn = document.getElementById("sendToTeamsBtn");
  if (!btn) return;
  const msgId = getCurrentMessageRestId();
  const state = msgId ? getTeamsSentMap()[msgId] : null;
  if (state?.channelId) {
    const url = `https://teams.microsoft.com/l/channel/${encodeURIComponent(state.channelId)}/_?groupId=${state.teamId}&tenantId=${TEAMS_TENANT_ID}`;
    btn.textContent = "🔗 Open Teams Channel";
    btn.title = "This email was shared to Teams — click to open the channel";
    btn.onclick = () => openExternalUrl(url);
    btn.classList.remove("btn-teams");
    btn.classList.add("btn-teams-sent");
  } else {
    btn.textContent = "💬 Send to Teams Channel";
    btn.title = "";
    btn.onclick = sendToTeamsChannel;
    btn.classList.add("btn-teams");
    btn.classList.remove("btn-teams-sent");
  }
}
async function sendToTeamsChannel() {
  if (!selectedProject) {
    setStatus("actionStatus", "error", "Select a project first.");
    return;
  }
  if (!selectedProject.teamsChannelId) {
    setStatus("actionStatus", "error", "This project doesn't have a Teams channel set up. Configure it in PMS → Overview → Teams Notifications.");
    return;
  }
  if (!emailItem) {
    setStatus("actionStatus", "error", "No email selected to share.");
    return;
  }
  setStatus("actionStatus", "info", "⏳ Posting to Teams channel…");
  try {
    const subject = getResolvedItemSubject() || "(no subject)";
    const fromName  = emailItem.from?.displayName  || "";
    const fromEmail = emailItem.from?.emailAddress || "";
    const fromStr   = [fromName, fromEmail ? `&lt;${fromEmail}&gt;` : ""].filter(Boolean).join(" ");
    const origBody  = await getCurrentEmailBodyHtml();
    const attCount  = Array.isArray(emailItem.attachments) ? emailItem.attachments.length : 0;

    const safeSubject = escapeOneNoteTextAddin(subject);
    const safeFrom    = escapeOneNoteTextAddin(fromStr);
    const messageHtml =
      `<h3 style="margin:0 0 8px">${safeSubject}</h3>` +
      (safeFrom ? `<p style="color:#666;font-size:12px;margin:0 0 8px">From: <strong>${safeFrom}</strong></p>` : "") +
      `<blockquote style="border-left:3px solid #ddd;margin:8px 0;padding:0 0 0 12px">${origBody || "<p><em>(no body)</em></p>"}</blockquote>` +
      (attCount > 0 ? `<p style="color:#888;font-size:11px;font-style:italic">📎 Original email has ${attCount} attachment${attCount === 1 ? "" : "s"} — share separately if needed.</p>` : "") +
      `<p style="color:#888;font-size:11px;font-style:italic">Shared from Outlook via PMS Add-in</p>`;

    // Use the on-demand ChannelMessage.Send token (not the default getToken)
    // so the consent prompt only fires the first time the user posts to a
    // channel — kept out of the regular sign-in scopes.
    const channelToken = await getChannelMessageToken();
    await graphFetch("POST",
      `/teams/${TEAMS_TEAM_ID}/channels/${selectedProject.teamsChannelId}/messages`,
      { subject, body: { contentType: "html", content: messageHtml } },
      channelToken
    );
    markEmailSentToTeams(selectedProject.teamsChannelId);
    refreshTeamsBtn();
    setStatus("actionStatus", "success",
      "✓ Posted to Teams channel" + (attCount > 0 ? ` (${attCount} attachment${attCount === 1 ? "" : "s"} not transferred)` : ""));
  } catch (e) {
    setStatus("actionStatus", "error", "Send-to-Teams failed: " + humanizeError(e));
  }
}

// Strip the trailing "Summary:" / "Action items:" placeholder lines from
// buildMeetingNoteBody's output. Those are auto-generated headers that
// duplicate the Discussion / Action Items sections the OneNote page renders
// below. Keep this mirrored with stripMeetingBoilerplate() in SettyPMS.html.
function stripMeetingBoilerplateAddin(text) {
  if (!text) return "";
  const i = text.search(/\n\s*Summary\s*:/i);
  if (i >= 0) return text.slice(0, i).trim();
  return text.trim();
}

// Convert Graph's dateTime (UTC, often without a trailing Z) into a local
// wall-clock ISO string for use in <meta name="created">. Without this,
// OneNote renders UTC values as-is — a 5:30 PM ET meeting shows as 9:30 PM.
// Same logic / same bug as the PMS importer; keep this in sync with
// toOneNoteCreatedLocal() in SettyPMS.html if either changes.
function toAddinOneNoteCreatedLocal(dtString) {
  if (!dtString) return null;
  const hasZone = /[Zz]|[+\-]\d\d:?\d\d$/.test(dtString);
  const isoUtc = hasZone ? dtString : dtString + "Z";
  const d = new Date(isoUtc);
  if (isNaN(d.getTime())) return null;
  const pad = n => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

// HTML-escape OneNote title / metadata text to prevent breakage on `<`, `&`, etc.
function escapeOneNoteTextAddin(s) {
  return String(s || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

async function createAddinOneNotePage(project, title, body, category, dateStr, emailBodyHtml) {
  const useTeams   = !!project.teamsOneNoteNotebookId;
  const notebookId = project.teamsOneNoteNotebookId || project.oneNoteNotebookId;
  // Route to the correct OneNote namespace based on where the notebook lives.
  // Teams notebooks were created under /groups/{teamId}/onenote — the same ID returns
  // 404 if looked up via /me/onenote because they are different namespaces.
  // Notes.ReadWrite (no .All) is sufficient for the groups endpoint.
  const baseUrl = useTeams
    ? `/groups/${TEAMS_TEAM_ID}/onenote`
    : `/me/onenote`;
  const sectionName = {
    "Client Meeting":       "Client Meetings",
    "Internal Meeting":     "Internal Meetings",
    "Meeting":              "Meetings",
    "Site Visit":           "Site Visits",
    "Client Communication": "Client Communications",
    "Decision":             "Decisions",
    "Issue":                "Issues",
    "Action Item":          "Action Items",
    "Internal":             "Internal Notes",
    "General":              "General Notes",
  }[category] || "General Notes";

  // Race-safe section lookup-or-create: catch 409 if two saves try to create
  // the same section simultaneously, then re-fetch to find the winner.
  const sectionsResp = await graphFetch("GET", `${baseUrl}/notebooks/${notebookId}/sections`);
  let section = (sectionsResp?.value || []).find(s => s.displayName === sectionName);
  if (!section) {
    try {
      section = await graphFetch("POST", `${baseUrl}/notebooks/${notebookId}/sections`, { displayName: sectionName });
    } catch (e) {
      // Another concurrent save may have created the section first — that's fine.
      if (!(e.message || "").match(/409|nameconflict|already exists/i)) {
        // Don't rethrow; fall through to re-fetch
      }
    }
    if (!section?.id) {
      const refetch = await graphFetch("GET", `${baseUrl}/notebooks/${notebookId}/sections`);
      section = (refetch?.value || []).find(s => s.displayName === sectionName);
    }
  }
  if (!section?.id) throw new Error("Could not find or create OneNote section: " + sectionName);

  // Metadata badge header (matches SettyPMS style so pages look consistent).
  // Category badge intentionally omitted — it duplicates the OneNote section
  // name the page already lives in (e.g. "Client Meetings"). Project number
  // stays for at-a-glance identification.
  const safeProjNum = escapeOneNoteTextAddin(project.projectNumber || "");
  const badge = [
    project.projectNumber && `<span style="background:#003865;color:#fff;padding:2px 8px;border-radius:3px;font-size:11px;margin-right:6px">${safeProjNum}</span>`,
  ].filter(Boolean).join("");
  const header = `<div style="border-bottom:2px solid #003865;padding-bottom:8px;margin-bottom:16px;font-family:sans-serif">${badge}</div>`;
  const safeTitle = escapeOneNoteTextAddin(title);
  // Branch: meeting-type categories get the meeting-template page (with
  // Discussion / Decisions / Action Items sections); everything else gets
  // the email-body page where the email IS the content.
  const fromName  = emailItem?.from?.displayName  || "";
  const fromEmail = emailItem?.from?.emailAddress || "";
  // Resolve inline (cid:) images so they render on the OneNote page. OneNote can't
  // read cid: or data: URIs — only public URLs or name: parts backed by binary
  // parts in a multipart POST. Best-effort: on failure we fall back to the plain
  // HTML page (images just won't show, exactly like before this change).
  let oneNoteImgParts = [];
  let emailBodyForNote = emailBodyHtml;
  if (!isMeetingNoteCategory(category) && emailBodyHtml && /src\s*=\s*["']cid:/i.test(emailBodyHtml)) {
    try {
      const imgs = await getInlineImagesForEmail(await getToken());
      const r = await rewriteCidToOneNoteParts(emailBodyHtml, imgs);
      emailBodyForNote = r.html;
      oneNoteImgParts = r.parts;
    } catch (e) { console.warn("[OneNote inline-img] resolve failed:", e.message); }
  }
  const bodyHtml = isMeetingNoteCategory(category)
    ? buildAddinMeetingPageHtml(title, category, dateStr, emailParticipants, body, project)
    : buildAddinEmailNotePageHtml(title, category, dateStr, fromName, fromEmail, emailBodyForNote, body, project);
  // toAddinOneNoteCreatedLocal fixes the UTC-as-local rendering bug; fall
  // back to a fresh local timestamp if dateStr is missing or unparseable.
  const createdMeta = toAddinOneNoteCreatedLocal(dateStr) || toAddinOneNoteCreatedLocal(new Date().toISOString()) || new Date().toISOString();
  const pageHtml = `<!DOCTYPE html><html><head><title>${safeTitle}</title><meta name="created" content="${createdMeta}" /></head><body>${header}${bodyHtml}</body></html>`;

  // POST page with retry on 429/503 + idempotency dedup. Graph throttles
  // OneNote aggressively, and a 5xx response can mask a successful server-
  // side create — without dedup, the retry would post a duplicate page.
  const token = await getToken();
  const url = `https://graph.microsoft.com/v1.0/${baseUrl}/sections/${section.id}/pages`;
  const key = _hashOneNoteReq(url, pageHtml);
  const cached = _addinOneNoteCache.get(key);
  if (cached && (Date.now() - cached.at) < ADDIN_ONENOTE_DEDUP_TTL_MS) {
    console.log("[OneNote-addin] idempotency cache hit — skipping duplicate POST");
    return cached.result;
  }
  const maxAttempts = 3;
  let lastErr;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    // With inline images, send a multipart create-page (HTML "Presentation" part +
    // one binary part per image, referenced as name:imgN). Otherwise plain text/html
    // exactly as before. (Don't set Content-Type for FormData — the browser adds the
    // multipart boundary.)
    let res;
    if (oneNoteImgParts.length) {
      const form = new FormData();
      form.append("Presentation", new Blob([pageHtml], { type: "text/html" }));
      for (const part of oneNoteImgParts) {
        form.append(part.name, new Blob([part.bytes], { type: part.contentType }), part.name);
      }
      res = await fetch(url, { method: "POST", headers: { "Authorization": "Bearer " + token }, body: form });
    } else {
      res = await fetch(url, {
        method: "POST",
        headers: { "Authorization": "Bearer " + token, "Content-Type": "text/html" },
        body: pageHtml,
      });
    }
    if (res.ok) {
      const page = await res.json();
      const result = { id: page.id, webUrl: page.links?.oneNoteWebUrl?.href || page.webUrl || "" };
      _addinOneNoteCache.set(key, { result, at: Date.now() });
      // Prune old entries opportunistically
      if (_addinOneNoteCache.size > 100) {
        const cutoff = Date.now() - 2 * ADDIN_ONENOTE_DEDUP_TTL_MS;
        for (const [k, v] of _addinOneNoteCache) if (v.at < cutoff) _addinOneNoteCache.delete(k);
      }
      return result;
    }
    if (res.status === 429 || res.status === 503) {
      const retryAfter = parseInt(res.headers.get("Retry-After") || "0", 10);
      const wait = retryAfter > 0 ? Math.min(15000, retryAfter * 1000) : Math.min(15000, 1000 * Math.pow(2, attempt));
      console.warn("[OneNote-addin] " + res.status + " — retrying in " + wait + "ms (attempt " + attempt + "/" + maxAttempts + ")");
      await new Promise(r => setTimeout(r, wait));
      lastErr = new Error("OneNote throttled (" + res.status + ")");
      continue;
    }
    const errText = await res.text().catch(() => "");
    throw new Error("OneNote " + res.status + ": " + errText.slice(0, 200));
  }
  throw lastErr || new Error("OneNote page creation failed after " + maxAttempts + " attempts");
}

async function doSaveNote() {
  if (!selectedProject) { setStatus("noteStatus", "error", "No project selected."); return; }
  if (saveLockBusy("noteStatus")) return;
  const category = document.getElementById("noteCategory").value;
  let body = document.getElementById("noteBody").value.trim();
  const isMeeting = isMeetingNoteCategory(category);
  // Site Visit: fold the "staff on site" field into the top of the body so it
  // is recorded on the PMS note AND rendered on the OneNote page (which draws
  // its content from the body). Only read the field for the Site Visit
  // category so a stale value can't leak onto other note types.
  const siteVisitStaff = category === "Site Visit"
    ? (document.getElementById("siteVisitStaff")?.value || "").trim()
    : "";
  if (siteVisitStaff) {
    body = "Staff on site: " + siteVisitStaff + (body ? "\n\n" + body : "");
  }
  // Meeting categories require content — either typed minutes or, for a site
  // visit, the recorded staff. Non-meeting categories use the email body as
  // the OneNote content, so a typed note is optional context above it.
  if (isMeeting && !body) { setStatus("noteStatus", "error", "Note body is empty."); return; }

  // Snapshot per-item identity AND the project/item SYNCHRONOUSLY before any
  // await. The OneNote round-trip can run ~45s (retry backoff); during that
  // window the user can switch projects or emails. Without the snapshots the
  // note record landed on the NEW project while the OneNote page was created
  // in the OLD project's notebook, and the page could embed a different
  // email's body than the note's sourceItemId claims.
  const snapProject = selectedProject;
  const snapItem = emailItem;
  const snapKind = currentItemKind;
  const snapItemId = snapItem?.itemId || "";
  const snapSharedMsgId = getCurrentSharedMessageId() || "";
  const snapICalUId = currentItemICalUId || "";
  const saveGen = itemContextGeneration;

  // Disable immediately so a slow OneNote round-trip can't trigger a double-save.
  const saveNoteBtn = document.getElementById("saveNoteBtn");
  if (saveNoteBtn) saveNoteBtn.disabled = true;
  _takeSaveLock("saving a note");

  // Create a OneNote page for every logged note when a notebook is linked
  let oneNoteUrl = "";
  let oneNoteErr = "";
  const notebookId = snapProject.teamsOneNoteNotebookId || snapProject.oneNoteNotebookId || "";
  if (!notebookId) {
    oneNoteErr = "No OneNote notebook linked to this project — create one in the PMS first.";
  } else {
    setStatus("noteStatus", "info", "⏳ Creating OneNote page…");
    try {
        // Use the subject element text as fallback — already resolved even in compose mode
        const subjectEl = document.getElementById("emailSubject").textContent;
        const resolvedSubject = (subjectEl && subjectEl !== "(Loading…)") ? subjectEl : null;
        const title = (typeof snapItem?.subject === "string" ? snapItem.subject : resolvedSubject)
          || body.split("\n")[0].slice(0, 80) || category;

        // In compose mode snapItem.start is an async Time object — fall back to now
        const apptStart = snapItem?.start && !snapItem.start?.getAsync ? snapItem.start : null;
        const dateStr = snapKind === "appointment"
          ? new Date(apptStart || Date.now()).toISOString()
          : new Date(snapItem?.dateTimeCreated || Date.now()).toISOString();

        // For non-meeting categories, the email body IS the OneNote page
        // content. Fetched once here so embedded data:-URI images and inline
        // formatting carry into OneNote as-is. cid: references may render
        // broken in OneNote since they reference Outlook attachments — most
        // modern Outlook bodies inline images as data URIs, which work.
        let emailBodyHtml = "";
        if (!isMeeting) {
          try {
            const token = await getToken();
            emailBodyHtml = await getEmailBodyHtml(token, snapItem);
          } catch (e) {
            console.warn("[note] body fetch failed:", e.message);
          }
        }

        const page = await createAddinOneNotePage(snapProject, title, body, category, dateStr, emailBodyHtml);
        oneNoteUrl = page.webUrl || "";
      } catch (e) {
        oneNoteErr = e.message;
      }
    }

  setStatus("noteStatus", "info", "⏳ Saving…");
  try {
    const note = {
      id: uid(), body, category, actionItem: false,
      author: msalAccount?.name || msalAccount?.username || "Unknown",
      createdAt: new Date().toISOString(), updatedAt: new Date().toISOString(),
      importedFromEmail: true, links: [],
      // sourceItemId — matches for the person who saved the note (mailbox-specific).
      // sourceCalendarUId — matches for ALL attendees of the same meeting (shared iCal standard ID).
      ...(snapItemId ? { sourceItemId: snapItemId } : {}),
      ...(snapSharedMsgId ? { sourceMessageId: snapSharedMsgId } : {}),
      ...(snapICalUId ? { sourceCalendarUId: snapICalUId } : {}),
      ...(oneNoteUrl ? { oneNoteUrl } : {}),
    };
    await applyLocalChangeAndSave(snapProject.id, fresh => ({
      ...fresh,
      notes: [...(fresh.notes || []), note],
    }));
    // Persist the appointment → project mapping so it auto-restores on next open.
    // Only when the user is still on the SAME item (this is what saveGen is
    // for): the persist path tags the LIVE item's msgId/conversation, so doing
    // it after an item switch would tag a different email with this project.
    if (saveGen === itemContextGeneration) {
      setSelectedProject(snapProject, true);
    }
    const linkEl = document.getElementById("noteOneNoteLink");
    if (oneNoteUrl) {
      setStatus("noteStatus", "success", "✓ Note saved · OneNote page created");
      if (linkEl) linkEl.innerHTML = `<a href="${oneNoteUrl}" target="_blank" style="font-size:12px">📓 Open in OneNote</a>`;
    } else if (oneNoteErr) {
      setStatus("noteStatus", "error", "Note saved, but OneNote failed: " + oneNoteErr);
      if (linkEl) linkEl.innerHTML = "";
    } else {
      setStatus("noteStatus", "success", "✓ Note saved");
      if (linkEl) linkEl.innerHTML = "";
    }
    document.getElementById("noteBody").value = "";
    // saveNoteBtn stays disabled — note is saved, re-clicking would double-create the OneNote page.
    refreshOneNoteLinkBanner();
    refreshCalendarStatus();
    // After a successful save, return the user to the main view. The OneNote
    // link banner is now visible there (refreshOneNoteLinkBanner just ran),
    // showing the linked project + 📓 link. Without this nav, the user is
    // stuck on the note-edit view and has to manually click back to see the
    // result of their save.
    if (oneNoteUrl || !oneNoteErr) {
      // Brief delay so the user can see the success status flash before the
      // view changes — feels like confirmation, not abrupt.
      setTimeout(() => showView("mainView"), 700);
    }
  } catch (e) {
    setStatus("noteStatus", "error", "✗ " + humanizeError(e));
    // Re-enable the button so the user can retry after fixing the error.
    if (saveNoteBtn) saveNoteBtn.disabled = false;
  } finally {
    _releaseSaveLock();
  }
}

// Clear the note view's transient save state every time it's opened. Without
// this, the "✓ Note saved" status, the 📓 OneNote link, and the disabled Save
// button all survive from the previous project — so opening the note view for a
// new project shows it as already-saved, with a link pointing at the old note.
// (The sibling RFI/Sub/Action forms avoid this via their own prefill* resets.)
// The note BODY is intentionally left untouched: it's seeded by loadItemContext
// from the open email/appointment, and clearing it would wipe text the user may
// have typed before navigating away.
// Reveal the "Staff on site visit" field only for the Site Visit category.
// Called on note-view open and whenever the category dropdown changes.
function toggleSiteVisitStaffField() {
  const row = document.getElementById("siteVisitStaffRow");
  if (!row) return;
  const cat = document.getElementById("noteCategory")?.value;
  row.style.display = cat === "Site Visit" ? "" : "none";
}

function resetNoteView() {
  setStatus("noteStatus", "", "");
  const linkEl = document.getElementById("noteOneNoteLink");
  if (linkEl) linkEl.innerHTML = "";
  const saveNoteBtn = document.getElementById("saveNoteBtn");
  if (saveNoteBtn) saveNoteBtn.disabled = false;
  const staff = document.getElementById("siteVisitStaff");
  if (staff) staff.value = "";
  toggleSiteVisitStaffField();
}

function prefillActionItem() {
  const body = document.getElementById("actionItemBody");
  const ownerSelect = document.getElementById("actionItemOwner");
  const dueDate = document.getElementById("actionItemDueDate");
  const teamMembers = getProjectTeamMembers(selectedProject);
  // getResolvedItemSubject: compose-mode appointments expose subject as an
  // async object — a raw .trim() on it throws.
  if (body) body.value = getResolvedItemSubject().trim();
  if (ownerSelect) {
    refreshActionItemOwnerOptions();
    const defaultOwner = [msalAccount?.name, msalAccount?.username, emailFrom]
      .map(v => (v || "").trim())
      .find(v => v && teamMembers.includes(v)) || "";
    ownerSelect.value = defaultOwner;
  }
  if (dueDate) dueDate.value = addBizDays(new Date(), 5);
  // Re-enable the Save button on every entry. doSaveActionItem disables it on
  // save and only re-enables on error, so without this a second action item
  // (re-entered via "New action item") would hit a dead button.
  const saveBtn = document.getElementById("saveActionItemBtn");
  if (saveBtn) saveBtn.disabled = false;
  setStatus("actionItemStatus", "", "");
}

async function doSaveActionItem() {
  if (!selectedProject) { setStatus("actionItemStatus", "error", "No project selected."); return; }
  if (saveLockBusy("actionItemStatus")) return;
  const teamMembers = getProjectTeamMembers(selectedProject);
  const body = document.getElementById("actionItemBody").value.trim();
  const owner = document.getElementById("actionItemOwner").value.trim();
  const dueDate = document.getElementById("actionItemDueDate").value;
  if (!teamMembers.length) {
    setStatus("actionItemStatus", "error", "No project team members found. Add a team in PMS first.");
    return;
  }
  if (!body) { setStatus("actionItemStatus", "error", "Action item is required."); return; }
  if (!owner) { setStatus("actionItemStatus", "error", "Owner is required."); return; }
  if (!teamMembers.includes(owner)) { setStatus("actionItemStatus", "error", "Please select a valid team member."); return; }
  if (!dueDate) { setStatus("actionItemStatus", "error", "Due date is required."); return; }

  const saveBtn = document.getElementById("saveActionItemBtn");
  if (saveBtn) saveBtn.disabled = true;
  _takeSaveLock("saving an action item");
  setStatus("actionItemStatus", "info", "⏳ Saving…");

  try {
    const createdAt = new Date().toISOString();
    const actionNoteBody = `${body}\n\nOwner: ${owner}\nDue: ${dueDate}`;
    const note = {
      id: uid(),
      body: actionNoteBody,
      category: "Action Item",
      actionItem: true,
      actionOwner: owner,
      actionDueDate: dueDate,
      actionStatus: "open",
      author: msalAccount?.name || msalAccount?.username || "Unknown",
      createdAt,
      updatedAt: createdAt,
      importedFromEmail: true,
      links: [],
      ...(emailItem?.itemId ? { sourceItemId: emailItem.itemId } : {}),
      ...(getCurrentSharedMessageId() ? { sourceMessageId: getCurrentSharedMessageId() } : {}),
      ...(currentItemICalUId ? { sourceCalendarUId: currentItemICalUId } : {}),
    };
    await applyLocalChangeAndSave(selectedProject.id, fresh => ({
      ...fresh,
      notes: [...(fresh.notes || []), note],
    }));
    setSelectedProject(selectedProject, true);
    setStatus("actionItemStatus", "success", "✓ Action item saved");
    document.getElementById("actionItemBody").value = "";
    document.getElementById("actionItemOwner").value = "";
    document.getElementById("actionItemDueDate").value = "";
    // Mirror the note-save flow: after a successful save, return the user to
    // the main view (where the open-action-item chips now reflect the new
    // item) instead of stranding them on the entry form. Brief delay so the
    // success status flashes as confirmation before the view changes.
    refreshOpenActionItemChips();
    setTimeout(() => showView("mainView"), 700);
  } catch (e) {
    setStatus("actionItemStatus", "error", "✗ " + humanizeError(e));
    if (saveBtn) saveBtn.disabled = false;
  } finally {
    _releaseSaveLock();
  }
}
// ─── RFI MODE TOGGLE ─────────────────────────────────────────────────────────
// The New / File-to-existing switch is a segmented control; the selected
// side carries aria-selected (styled in CSS) and the matching form shows.
function setRfiMode(mode) {
  document.getElementById("rfiNewForm").style.display      = mode === "new"      ? "" : "none";
  document.getElementById("rfiExistingForm").style.display = mode === "existing" ? "" : "none";
  document.getElementById("rfiModeNew").setAttribute("aria-selected", String(mode === "new"));
  document.getElementById("rfiModeExisting").setAttribute("aria-selected", String(mode === "existing"));
}
function setSubMode(mode) {
  document.getElementById("subNewForm").style.display      = mode === "new"      ? "" : "none";
  document.getElementById("subExistingForm").style.display = mode === "existing" ? "" : "none";
  document.getElementById("subModeNew").setAttribute("aria-selected", String(mode === "new"));
  document.getElementById("subModeExisting").setAttribute("aria-selected", String(mode === "existing"));
}
// Folder + PMS links under the Log Response / Log Review header, so the
// reviewer can open the cut sheet or the full record without leaving the view.
function renderItemLinks(kind, item, project) {
  const el = document.getElementById(kind === "rfi" ? "rfiResponseLinks" : "subReviewLinks");
  if (!el) return;
  const pmsUrl = project && project.id && item && item.number
    ? PMS_PROJECT_BASE_URL + encodeURIComponent(project.id) + ":" + (kind === "rfi" ? "rfi" : "submittal") + ":" + encodeURIComponent(item.number) : "";
  const folder = item && /^https?:/i.test(item.spFolderUrl || "") ? item.spFolderUrl : "";
  el.innerHTML = (folder ? `<a href="${escHtml(folder)}" target="_blank" rel="noreferrer">📂 Folder →</a>` : "") +
                 (pmsUrl ? `<a href="${escHtml(pmsUrl)}" target="_blank" rel="noreferrer">Open in PMS →</a>` : "");
  el.style.display = el.innerHTML ? "flex" : "none";
  // Logging here emails the response; on a platform job the platform's own
  // log still has to be closed. Say so where the person is about to press Log.
  const g = caIssueGuide(project && project.caPortal && project.caPortal.platform, kind === "rfi");
  let note = document.getElementById(el.id + "IssueNote");
  if (!note) { note = document.createElement("div"); note.id = el.id + "IssueNote"; note.style.cssText = "font-size:11px;color:var(--text-soft,#94a3b8);line-height:1.4;margin:-4px 0 10px;"; el.insertAdjacentElement("afterend", note); }
  note.textContent = g.where === "email" ? "" : "This job runs on " + g.where + ". " + g.how;
  note.style.display = note.textContent ? "block" : "none";
}
// File-to-existing pickers: open items first, soonest due first, each with
// its status and due date; closed ones after, under their own heading.
// escHtml on titles: they come from external email subjects.
function renderArtifactPicker(kind) {
  const isRFI = kind === "rfi";
  const sel = document.getElementById(isRFI ? "rfiExistingSelect" : "subExistingSelect");
  const items = (isRFI ? selectedProject?.rfis : selectedProject?.submittals) || [];
  if (!items.length) { sel.innerHTML = `<option value="">No ${isRFI ? "RFIs" : "submittals"} on this project</option>`; return; }
  const openSet = isRFI ? RFI_OPEN_STATUSES : SUB_OPEN_STATUSES;
  const due = r => (r.dueDate || "9999-99-99");
  const short = iso => /^\d{4}-\d{2}-\d{2}/.test(iso || "") ? new Date(iso.slice(0, 10) + "T00:00:00").toLocaleDateString("en-US", { month: "short", day: "numeric" }) : "";
  const label = r => `${escHtml(r.number || "")}${(isRFI ? r.title : r.description) ? " — " + escHtml(String(isRFI ? r.title : r.description).slice(0, 40)) : ""} · ${escHtml(r.status || "")}${r.dueDate ? " · due " + short(r.dueDate) : ""}`;
  const open = items.filter(r => openSet.has(r.status || "")).sort((a, b) => due(a).localeCompare(due(b)));
  const rest = items.filter(r => !openSet.has(r.status || "")).sort((a, b) => String(b.dateReceived || "").localeCompare(String(a.dateReceived || "")));
  const opt = r => `<option value="${escHtml(r.id)}">${label(r)}</option>`;
  sel.innerHTML = (open.length ? `<optgroup label="Open">${open.map(opt).join("")}</optgroup>` : "") +
                  (rest.length ? `<optgroup label="Responded / closed">${rest.map(opt).join("")}</optgroup>` : "");
}
function renderRfiPicker() { renderArtifactPicker("rfi"); }
function renderSubPicker() { renderArtifactPicker("sub"); }
// ─── LOG RFI ──────────────────────────────────────────────────────────────────
// Mirrors the PMS helper of the same name (SettyPMS.html line 156). A project
// is "Setty-prime" when the prime firm name contains "setty" (case-insensitive).
// Used by the add-in to decide whether to offer sub firms as assignment targets.
function isSettyFirm(name) {
  return !!(name && name.toLowerCase().includes("setty"));
}

// Discipline → short folder code. Used by the RFIs/<code>/<RFI-NNN>/IN
// folder structure on SharePoint. Codes follow the standard AEC convention
// (single letter except FP). Unknown disciplines fall back to "GEN" so the
// folder never breaks; the user can later move it manually if needed.
const DISCIPLINE_TO_CODE = {
  "Mechanical":      "M",
  "Electrical":      "E",
  "Plumbing":        "P",
  "Fire Protection": "FP",
  "Technology":      "T",
  "Architectural":   "A",
  "Structural":      "S",
  "Civil":           "C",
  "Multi-Discipline":"MD",
  "Other":           "GEN",
  "General":         "GEN", // legacy value from the old add-in list; kept so old records still resolve
};
function getDisciplineCode(disciplineName) {
  if (!disciplineName) return "GEN";
  return DISCIPLINE_TO_CODE[disciplineName] || "GEN";
}

// Resolve the assignee email + display name from an assignee-dropdown value.
// dropdownValue is "staff:<id>" or "sub:<id>" or "".
// Returns { email, name } or null if not resolvable.
function resolveAssignee(dropdownValue, project) {
  if (!dropdownValue || !project) return null;
  if (dropdownValue.startsWith("staff:")) {
    const staffId = dropdownValue.slice("staff:".length);
    const m = (project.teamMembers || []).find(x => x.id === staffId);
    if (!m) return null;
    return { email: m.email || "", name: m.name || m.role || "Team member", first: greetingFirstName(m.name) };
  }
  if (dropdownValue.startsWith("sub:")) {
    const subId = dropdownValue.slice("sub:".length);
    const s = (project.subconsultants || []).find(x => x.id === subId);
    if (!s) return null;
    return { email: s.email || "", name: s.contact || s.firm || "Subconsultant", first: greetingFirstName(s.contact) };
  }
  return null;
}

// Build the HTML body of an RFI assignment email. Keeps it short and
// professional. The recipient is being asked to respond to an RFI; the email
// gives them the context, the question, and the SharePoint link to the
// incoming RFI folder (so they can grab the attachments / forwarded email).
// The reviewer gets the steps, not just the facts: where the item is (PMS
// deep link), where the files are, where to write, how to issue it, and who
// to tell if it is not theirs. Same wording as the PMS and the Tracker.
// How a response leaves the building depends on the job's CA platform (same
// wording as the PMS and the Tracker).
function caIssueGuide(platform, isRFI) {
  const p = String(platform || "").replace(/\?$/, "");
  if (p === "Procore") return isRFI
    ? { where: "Procore", how: "Reply in Procore (in the PMS): a reply to the Procore notification email, carrying the response, is logged by Procore as the RFI response." }
    : { where: "Procore", how: "Procore submittals are returned in Procore: upload the stamped document and record the response there, then set the status to Returned (or Resubmittal Required)." };
  if (p === "Client Portal") return { where: "the client portal", how: "Return via Portal (in the PMS) writes the " + (isRFI ? "response" : "stamped return") + " into the portal's Deliverables folder." };
  if (p) return { where: p, how: "Post the " + (isRFI ? "response" : "review and stamp") + " in " + p + " so the contractor's log closes there. An email alone does not close " + p + "." };
  return { where: "email", how: "Email the formal " + (isRFI ? "response" : "return") + " to the contractor." };
}
// The short how-to that closes the assignment email (same three steps as the
// PMS and the Tracker). hasAi: is there a Claude review to start from?
function caAssignmentSteps({ kind, item, project, folderUrl, hasAi }) {
  const esc = (s) => String(s || "").replace(/[&<>"']/g, c => ({ "&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;" })[c]);
  const isRFI = kind === "rfi";
  const pm = (project.settyPm || "").trim();
  const li = t => `<li style="margin:0 0 4px">${t}</li>`;
  return `<div style="margin-top:20px;padding-top:14px;border-top:1px solid #E5E7EB;font-size:12px;color:#6B7280;line-height:1.5">` +
    caEmailCaption("How to answer") +
    `<ol style="margin:0 0 8px 18px;padding:0">` +
    li(hasAi ? "Check Claude's suggestion against the current set, red flags first."
             : `Read the ${isRFI ? "question" : "submittal"} and its attachments in the SharePoint folder` + (folderUrl ? "" : ` (no link yet; ask ${esc(pm) || "the sender"})`) + ".") +
    li(isRFI ? "Write your answer in the Response field in the PMS" + (hasAi ? "; Copy into Response starts it from Claude's suggestion" : "") + ". Internal notes never leave the office."
             : "Pick the stamp and write the review comments in the PMS. Internal notes never leave the office.") +
    li(`When it is final, issue it yourself (the Issue it panel shows how; this job uses ${esc(caIssueGuide(project.caPortal && project.caPortal.platform, isRFI).where)}), or press Answer ready and ${esc(pm) || "the CA coordinator"} issues it.`) +
    `</ol>` +
    `Not yours, or the date will not work? Tell ${esc(pm) || "the project manager"} today.</div>`;
}
// The assignment email's subject, word for word the PMS and Tracker one
// (caReviewEmail.js, assignEmail): "RFI Assignment: <number> — <title> · <project>".
// The PMS "pull the reviewer's reply" request finds the email by this subject.
function caAssignSubject(isRFI, number, title, project) {
  return (isRFI ? "RFI" : "Submittal") + " Assignment: " + (number || "") + " \u2014 " + (title || "") + " \u00b7 " + ((project && project.name) || "Project");
}
// Small grey caption above each block of an email.
function caEmailCaption(t) { return `<div style="font-size:11px;color:#6B7280;letter-spacing:.6px;text-transform:uppercase;margin-bottom:6px">${t}</div>`; }
// Questions pasted from Newforma or Procore arrive as one run of text with the
// list items glued on ("…shown for it.- T701 Det. 1…"): one line per item.
function caQuestionHtml(text) {
  const esc = (s) => String(s || "").replace(/[&<>"']/g, c => ({ "&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;" })[c]);
  return esc(String(text || "").trim()).replace(/\n/g, "<br>").replace(/([.;:])[ \t]?[-\u2013\u2022][ \t]+(?=[A-Z0-9])/g, "$1<br>&bull; ");
}
// The whole assignment email, RFI or submittal. Order: what it is and when it
// is due, the two links, the contractor's question, Claude's review, then the
// how-to. One accent (the dark button); no banner, no details table.
function caAssignmentEmailHtml({ kind, item, project, assignee, folderUrl }) {
  const esc = (s) => String(s || "").replace(/[&<>"']/g, c => ({ "&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;" })[c]);
  const isRFI = kind === "rfi";
  const word = isRFI ? "RFI" : "Submittal";
  // "RFI-331" already says what it is; a bare "331" gets the word in front.
  const label = new RegExp("^" + (isRFI ? "rfi" : "sub"), "i").test(String(item.number || "")) ? esc(item.number) : word + " " + esc(item.number);
  const title = isRFI ? (item.title || "") : (item.description || "");
  const question = isRFI ? item.description : (item.fullDescription || "");
  const dot = " &middot; ";
  const via = [item.from && "from " + esc(item.from), item.fromGc && "GC " + esc(item.fromGc), item.fromSub && "sub " + esc(item.fromSub)].filter(Boolean).join(dot);
  const meta = [esc([project.name, project.projectNumber ? "(" + project.projectNumber + ")" : ""].filter(Boolean).join(" ")),
    !isRFI && item.specSection ? "Spec " + esc(item.specSection) : "", esc(item.discipline || ""), via].filter(Boolean).join(dot);
  const dates = [item.dueDate ? "Due back to the contractor " + esc(item.dueDate) : "", item.dateReceived ? "received " + esc(item.dateReceived) : ""].filter(Boolean).join(dot);
  const pmsUrl = project.id ? PMS_PROJECT_BASE_URL + encodeURIComponent(project.id) + ":" + (isRFI ? "rfi" : "submittal") + ":" + encodeURIComponent(item.number || "") : "";
  // Outlook ignores padding on a link, so the colour and padding sit on a table cell.
  const cell = (href, primary, text) => `<td${primary ? ' bgcolor="#111827"' : ""} style="${primary ? "background:#111827;border:1px solid #111827" : "border:1px solid #D1D5DB"};padding:8px 16px">` +
    `<a href="${esc(href)}" style="color:${primary ? "#ffffff" : "#111827"};text-decoration:none;font-size:13px"><span style="color:${primary ? "#ffffff" : "#111827"}">${text}</span></a></td>`;
  const cells = [pmsUrl && cell(pmsUrl, true, "Open in the PMS"), folderUrl && cell(folderUrl, !pmsUrl, "SharePoint folder")].filter(Boolean);
  const buttons = cells.length ? `<table cellspacing="0" cellpadding="0" border="0" style="border-collapse:separate;margin:18px 0"><tr>${cells.join('<td width="8" style="width:8px">&nbsp;</td>')}</tr></table>` : "";
  // The PMS and the Tracker build this email in caReviewEmail.js (loaded from
  // the PMS site in taskpane.html). When it is here the pane uses it, so all
  // three make the same email; only the greeting line is the pane's own. The
  // rest of this function is what is sent if that file did not load.
  const shared = typeof window !== "undefined" && window.CaReviewEmail;
  if (shared && typeof shared.assignEmail === "function") {
    const longDate = (s) => { const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(s || "")); if (!m) return String(s || "");
      return ["January","February","March","April","May","June","July","August","September","October","November","December"][+m[2] - 1] + " " + (+m[3]) + ", " + m[1]; };
    const ai = item.aiReview || null;
    const docs = ai && Array.isArray(ai.docLinks) ? ai.docLinks.filter(Boolean) : [];
    const drivePath = (l) => { const p = String(l.path || "").replace(/^\/+|\/+$/g, "").replace(/\//g, "\\"); const d = String(l.drive || "").trim();
      return /^[A-Za-z]$/.test(d) ? d.toUpperCase() + ":\\" + p : (d ? d + " drive: " : "") + p; };
    const mail = shared.assignEmail({
      isRFI, number: item.number, subject: title, question: isRFI ? item.description : "",
      projectName: project.name, projectNumber: project.projectNumber,
      discipline: [!isRFI && item.specSection ? "Spec " + item.specSection : "", item.discipline || ""].filter(Boolean).join(" \u00b7 "),
      from: item.from, fromGc: item.fromGc, fromSub: item.fromSub,
      dueText: item.dueDate ? longDate(item.dueDate) : "", receivedText: item.dateReceived ? longDate(item.dateReceived) : "",
      deepLink: pmsUrl, spFolderUrl: folderUrl || "", driveRows: [],
      ai, links: [...docs.filter(l => /^https:\/\//i.test(l.url)), ...docs.filter(l => !l.url && l.drive && l.path).map(l => ({ label: l.label, kind: l.kind, path: drivePath(l) }))],
      pmName: (project.settyPm || "").trim(), issueWhere: caIssueGuide(project.caPortal && project.caPortal.platform, isRFI).where,
    });
    return `<p style="font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#111827">Hi${assignee?.first ? " " + esc(assignee.first) : ""},</p>` + mail.html;
  }
  return `<div style="font-family:Segoe UI,Arial,sans-serif;font-size:13px;color:#111827;max-width:680px">` +
    `<p>Hi${assignee?.first ? " " + esc(assignee.first) : ""},</p>` +
    `<div style="font-size:12px;color:#6B7280;margin-bottom:4px">Assigned to you for review</div>` +
    `<div style="font-size:20px;font-weight:600;color:#111827;line-height:1.3">${label} &middot; ${esc(title)}</div>` +
    (dates ? `<div style="font-size:14px;color:#111827;margin:8px 0 2px">${dates}</div>` : "") +
    `<div style="font-size:12px;color:#6B7280">${meta}</div>` +
    buttons +
    (question ? `<div style="margin:18px 0;background:#F6F7F9;padding:14px 16px">${caEmailCaption(isRFI ? "Contractor's question" : "Description")}<div style="font-size:14px;line-height:1.55;color:#111827">${caQuestionHtml(question)}</div></div>` : "") +
    caAiEmailHtml(kind, item.aiReview) +
    caAssignmentSteps({ kind, item, project, folderUrl, hasAi: !!item.aiReview }) +
    `<p style="margin-top:16px">Thanks,<br>${esc(msalAccount?.name || "")}</p>` +
    `</div>`;
}
// Claude review section for the INTERNAL assignment email (same content as
// the Tracker's caAiEmailText(true)). Never used in a draft to a
// subconsultant or contractor: internal notes are included.
function caAiEmailHtml(kind, ai) {
  if (!ai) return "";
  const esc = (s) => String(s || "").replace(/[&<>"']/g, c => ({ "&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;" })[c]);
  const nl = (s) => esc(s).replace(/\n/g, "<br>");
  const isRFI = kind === "rfi";
  const links = Array.isArray(ai.docLinks) ? ai.docLinks.filter(l => l && /^https:\/\//i.test(l.url)) : [];
  const flags = Array.isArray(ai.redFlags) ? ai.redFlags.filter(Boolean) : [];
  const sub = t => `<div style="font-size:12px;color:#6B7280;margin:12px 0 3px">${t}</div>`;
  let h = `<div style="margin:18px 0;border:1px solid #E5E7EB;padding:14px 16px;font-size:13px;line-height:1.5;color:#111827">` +
    caEmailCaption("Claude's review &middot; a suggestion to check, not an answer");
  if (ai.reviewedAgainstSet) h += `<div style="font-size:12px;color:#6B7280">Checked against ${esc(ai.reviewedAgainstSet)}</div>`;
  // Claude's questions for the reviewer lead the section: the reviewer does
  // not read the chat, so this email is where they see them.
  const qs = (Array.isArray(ai.reviewerQuestions) ? ai.reviewerQuestions : []).map(q => String(q || "").trim()).filter(Boolean);
  if (qs.length) h += `<div style="margin:10px 0 4px;border:1px solid #EAB308;background:#FEF9C3;padding:10px 12px">` +
    `<div style="font-size:12px;font-weight:700;margin-bottom:4px">Questions for you &middot; please answer before this goes back</div>` +
    `<ol style="margin:0 0 0 20px;padding:0">${qs.map(q => `<li style="margin:0 0 4px">${nl(q)}</li>`).join("")}</ol></div>`;
  // A red flag is a string (old reviews) or { title, action, sheets, evidence,
  // severity } (current). Never dump the object: render each part as text.
  const flagHtml = (f) => {
    if (typeof f === "string") return nl(f);
    const head = f.title || f.text || f.note || "";
    if (!head && !f.action && !f.evidence) return nl(JSON.stringify(f));
    const sheets = Array.isArray(f.sheets) ? f.sheets.filter(Boolean).join(", ") : "";
    const tag = [f.severity, sheets].filter(Boolean).map(esc).join(" · ");
    return (tag ? `<span style="font-size:11px;color:#6B7280">${tag}</span><br>` : "") +
      nl(head) +
      (f.evidence ? `<br><span style="color:#6B7280">Evidence: ${nl(f.evidence)}</span>` : "") +
      (f.action ? `<br><span style="color:#6B7280">Suggested: ${nl(f.action)}</span>` : "");
  };
  if (flags.length) h += sub("Red flags") + `<ul style="margin:0 0 0 18px;padding:0">${flags.map(f => `<li style="margin:0 0 6px">${flagHtml(f)}</li>`).join("")}</ul>`;
  if (!isRFI && ai.suggestedStamp) h += sub("Suggested stamp") + `<div>${esc(ai.suggestedStamp)}</div>`;
  if (ai.suggestedResponse) h += sub("Suggested " + (isRFI ? "response" : "review comments")) + `<div>${nl(ai.suggestedResponse)}</div>`;
  if (ai.internalNotes) h += sub("Internal notes &middot; verify before returning") + `<div>${nl(ai.internalNotes)}</div>`;
  if (links.length) h += sub("References") + `<div style="font-size:12px">${links.map(l => `<a href="${esc(l.url)}" style="color:#1D4ED8">${l.kind === "spec" ? "Spec " : ""}${esc(l.label || l.url)}</a>`).join(" &middot; ")}</div>`;
  h += `</div>`;
  return h;
}
function buildRfiAssignmentEmailHtml({ rfi, project, assignee, inFolderUrl }) {
  return caAssignmentEmailHtml({ kind: "rfi", item: rfi, project, assignee, folderUrl: inFolderUrl || rfi.spFolderUrl });
}

// Same shape for Submittals. The "review by" framing matches the typical
// submittal workflow (assignee reviews, returns with stamp/comments).
function buildSubAssignmentEmailHtml({ sub, project, assignee, inFolderUrl }) {
  return caAssignmentEmailHtml({ kind: "sub", item: sub, project, assignee, folderUrl: inFolderUrl || sub.spFolderUrl });
}

// ─── DOCX GENERATORS (RFI Response / Submittal Review cover sheets) ─────────
// Layout mirrors the Newforma RFI Transmittal format (two-page structured doc:
// metadata grid + boxed answer with boilerplate notations on page 1, FROM/TO/
// contents tables on page 2). This is a deliberate format choice — the legal
// "General Notations" boilerplate is risk management language that's standard
// in the AEC industry, and the structured TO/FROM blocks make the email an
// auditable artifact.

const DOCX_COLORS = { NAVY: "1e3a8a", RED: "b91c1c", BLUE: "1e40af", GRAY: "475569", LIGHT: "cbd5e1", BOX_BORDER: "94a3b8" };

// Standard "General Notations" boilerplate for RFI responses. Tells the
// contractor that the RFI response is not authorization to incur additional
// cost — they must issue a PCO (Proposed Change Order) for that. This text
// is unchanged across all Setty RFI responses; if it ever needs to evolve,
// only this constant needs updating.
const RFI_GENERAL_NOTATIONS = [
  "This RFI, RFI response, and related correspondence, written, verbal, or other; is not an authorization to proceed with work which requires additional costs. If any RFI reply requires a change to the contract documents, the contractor shall issue for review, a Proposed Change Order (PCO). Additional costs are authorized only after a PCO has been reviewed, and formally issued as an Accepted Change Order (ACO).",
  "If the contractor believes an RFI response has materially changed the contract documents, or would subsequently create conflicts in work, or conflicts in coordination with their own or an associated trade; the contractor must state such concerns formally and promptly, prior to acting upon the RFI response.",
];

// Submittal review boilerplate. Standard "review for general conformance"
// language — Setty's review doesn't relieve the contractor of responsibility
// for accuracy of fabrication, coordination with the work, etc.
const SUB_GENERAL_NOTATIONS = [
  "This review is for general conformance with the design intent of the contract documents only. Markings and comments do not relieve the contractor of responsibility for accuracy of fabrication, dimensions, quantities, coordination with other trades, performance of any equipment, or means and methods of construction.",
  "The contractor is responsible for confirming all dimensions, field conditions, and coordination requirements prior to fabrication or installation. Any deviations from the contract documents must be brought to the Architect/Engineer's attention in writing prior to proceeding.",
];

// Format helper used by both DOCX generators for the metadata grid rows.
// Returns a TableRow with a label cell (gray background, bold blue text)
// and a value cell.
function _docxInfoRow(docxLib, label, value, opts = {}) {
  const { Paragraph, TextRun, TableRow, TableCell, WidthType, ShadingType } = docxLib;
  const labelW = opts.labelW || 1600;
  const valueW = opts.valueW || 3080;
  return new TableRow({
    children: [
      new TableCell({
        width: { size: labelW, type: WidthType.DXA },
        shading: { type: ShadingType.SOLID, color: "f8fafc", fill: "f8fafc" },
        children: [new Paragraph({ spacing: { before: 30, after: 30 }, children: [new TextRun({ text: label, font: "Calibri", size: 16, bold: true, color: DOCX_COLORS.GRAY })] })],
      }),
      new TableCell({
        width: { size: valueW, type: WidthType.DXA },
        children: [new Paragraph({ spacing: { before: 30, after: 30 }, children: [new TextRun({ text: String(value || ""), font: "Calibri", size: 20 })] })],
      }),
    ],
  });
}

// Build the recipients list for the response. Defaults: original RFI sender
// (from rfi.from + email lookup) + any assigned subconsultant POC + the
// responder themselves on the COPIES line. Optional override via opts.
function _resolveRfiResponseRecipients(rfi, project) {
  const recipients = [];
  // Original sender: look up in the filed-email metadata by sourceItemId/sourceMessageId
  if (rfi.sourceItemId || rfi.sourceMessageId) {
    const emailRec = _emailRowsFor(project).find(e =>
      (rfi.sourceItemId && e.msgId === rfi.sourceItemId) ||
      (rfi.sourceMessageId && e.msgId === rfi.sourceMessageId)
    );
    if (emailRec?.fromAddress) {
      recipients.push({ name: emailRec.from || "", company: "", email: emailRec.fromAddress, phone: "" });
    }
  }
  // If no email lookup, fall back to rfi.from as a name-only entry
  if (recipients.length === 0 && rfi.from) {
    recipients.push({ name: rfi.from, company: "", email: "", phone: "" });
  }
  // Assigned subconsultant POC
  if (rfi.subAssigned) {
    const sub = (project.subconsultants || []).find(s => s.id === rfi.subAssigned);
    if (sub) {
      recipients.push({
        name: sub.contact || sub.firm || "",
        company: sub.firm || "",
        email: sub.email || "",
        phone: sub.phone || "",
      });
    }
  }
  return recipients;
}

// Returns a Blob of a DOCX cover sheet for an RFI response. Two-page layout
// matching the Newforma RFI Transmittal format:
//   Page 1: SETTY header, metadata grid (PROJECT / DATE SENT / SUBJECT / RFI ID /
//     TYPE / TRANSMITTAL ID / PURPOSE / VIA), QUESTION section, ANSWER section
//     in a bordered box with "Response (Answered) from", "General Notations"
//     boilerplate, and the response body.
//   Page 2: FROM table (name, company, email, phone), TO table, DESCRIPTION OF
//     CONTENTS table, COPIES section.
async function buildRfiResponseDocx({ rfi, project, response, dateResponded, status, recipients }) {
  if (typeof docx === "undefined" || !docx.Packer) {
    throw new Error("DOCX library not loaded — refresh the taskpane and try again.");
  }
  const lib = docx;
  const {
    Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
    Header, BorderStyle, WidthType, ShadingType, AlignmentType, PageBreak,
  } = lib;

  const projLabel = project.name || "";
  const projNumber = project.projectNumber || "";
  const responder = msalAccount?.name || msalAccount?.username || "";
  const responderEmail = msalAccount?.username || "";
  const dateSent = dateResponded || new Date().toISOString().slice(0, 10);
  const subject = rfi.title || "";
  const rfiId = rfi.number || "";
  const purpose = status === "Responded" ? "Answered" : (status || "Answered");
  // Transmittal ID: a per-project counter would require schema work. For now,
  // use the RFI number + date — auditable enough.
  const transmittalId = `${rfiId}-${dateSent.replace(/-/g, "")}`;
  const via = rfi.receivedVia || "Email";
  const toList = recipients && recipients.length ? recipients : _resolveRfiResponseRecipients(rfi, project);

  // Bullet-point detection: if the response uses "- " or "• " prefixes, treat
  // each line as a bullet so the DOCX renders them as a list. Otherwise plain
  // paragraphs.
  function responseBodyParagraphs() {
    const raw = String(response || "(no response text)").trim();
    const lines = raw.split(/\r?\n/).filter(l => l.trim().length > 0);
    const hasBullets = lines.some(l => /^[-•*]\s+/.test(l.trim()));
    if (!hasBullets) {
      return lines.map(line =>
        new Paragraph({
          spacing: { after: 120 },
          children: [new TextRun({ text: line, font: "Calibri", size: 22 })],
        })
      );
    }
    return lines.map(line => {
      const stripped = line.trim().replace(/^[-•*]\s+/, "");
      return new Paragraph({
        spacing: { after: 100 },
        bullet: { level: 0 },
        children: [new TextRun({ text: stripped, font: "Calibri", size: 22 })],
      });
    });
  }

  function sectionLabel(text) {
    return new Paragraph({
      spacing: { before: 200, after: 80 },
      children: [new TextRun({ text, font: "Calibri", size: 18, bold: true, color: DOCX_COLORS.GRAY })],
    });
  }

  // The "ANSWER" boxed section. The Newforma version puts a bordered box
  // around everything from "Response (Answered) from" through the response
  // body. We approximate with a single-cell table that has visible borders.
  function buildAnswerBox() {
    const innerChildren = [
      // "Response (Answered) from: <name>" with bottom border like the PDF
      new Paragraph({
        spacing: { before: 100, after: 100 },
        border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: DOCX_COLORS.GRAY, space: 1 } },
        children: [new TextRun({ text: `Response (${purpose}) from: ${responder}`, font: "Calibri", size: 22, bold: true })],
      }),
      new Paragraph({
        spacing: { after: 60 },
        children: [new TextRun({ text: "Remarks:", font: "Calibri", size: 18, italics: true, color: DOCX_COLORS.GRAY })],
      }),
      new Paragraph({
        spacing: { before: 100, after: 80 },
        children: [new TextRun({ text: "General Notations:", font: "Calibri", size: 22, bold: true })],
      }),
      ...RFI_GENERAL_NOTATIONS.map(p =>
        new Paragraph({
          spacing: { after: 140 },
          children: [new TextRun({ text: p, font: "Calibri", size: 20 })],
        })
      ),
      new Paragraph({
        spacing: { before: 200, after: 80 },
        children: [new TextRun({ text: "Response:", font: "Calibri", size: 22, bold: true })],
      }),
      ...responseBodyParagraphs(),
      // Signature block — name / company / date
      new Paragraph({
        spacing: { before: 280, after: 0 },
        children: [new TextRun({ text: responder, font: "Calibri", size: 20 })],
      }),
      new Paragraph({
        spacing: { after: 0 },
        children: [new TextRun({ text: "Setty & Associates", font: "Calibri", size: 20 })],
      }),
      new Paragraph({
        spacing: { after: 100 },
        children: [new TextRun({ text: dateSent, font: "Calibri", size: 20 })],
      }),
    ];
    return new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [9360],
      rows: [new TableRow({
        children: [new TableCell({
          width: { size: 9360, type: WidthType.DXA },
          // Visible box border on all sides
          borders: {
            top:    { style: BorderStyle.SINGLE, size: 4, color: DOCX_COLORS.BOX_BORDER },
            bottom: { style: BorderStyle.SINGLE, size: 4, color: DOCX_COLORS.BOX_BORDER },
            left:   { style: BorderStyle.SINGLE, size: 4, color: DOCX_COLORS.BOX_BORDER },
            right:  { style: BorderStyle.SINGLE, size: 4, color: DOCX_COLORS.BOX_BORDER },
          },
          children: innerChildren,
        })],
      })],
    });
  }

  // FROM table (Setty responder) — page 2
  function buildFromTable() {
    const colHeader = (label, w) => new TableCell({
      width: { size: w, type: WidthType.DXA },
      shading: { type: ShadingType.SOLID, color: "f1f5f9", fill: "f1f5f9" },
      children: [new Paragraph({ spacing: { before: 30, after: 30 }, children: [new TextRun({ text: label, font: "Calibri", size: 16, bold: true, color: DOCX_COLORS.GRAY })] })],
    });
    const colData = (text, w) => new TableCell({
      width: { size: w, type: WidthType.DXA },
      children: [new Paragraph({ spacing: { before: 30, after: 30 }, children: [new TextRun({ text: String(text || ""), font: "Calibri", size: 20 })] })],
    });
    return new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2200, 2200, 3300, 1660],
      rows: [
        new TableRow({ tableHeader: true, children: [
          colHeader("NAME", 2200), colHeader("COMPANY", 2200), colHeader("EMAIL", 3300), colHeader("PHONE", 1660),
        ]}),
        new TableRow({ children: [
          colData(responder, 2200), colData("Setty & Associates", 2200), colData(responderEmail, 3300), colData("", 1660),
        ]}),
      ],
    });
  }

  function buildToTable() {
    const colHeader = (label, w) => new TableCell({
      width: { size: w, type: WidthType.DXA },
      shading: { type: ShadingType.SOLID, color: "f1f5f9", fill: "f1f5f9" },
      children: [new Paragraph({ spacing: { before: 30, after: 30 }, children: [new TextRun({ text: label, font: "Calibri", size: 16, bold: true, color: DOCX_COLORS.GRAY })] })],
    });
    const colData = (text, w) => new TableCell({
      width: { size: w, type: WidthType.DXA },
      children: [new Paragraph({ spacing: { before: 30, after: 30 }, children: [new TextRun({ text: String(text || ""), font: "Calibri", size: 20 })] })],
    });
    const rows = [
      new TableRow({ tableHeader: true, children: [
        colHeader("NAME", 2200), colHeader("COMPANY", 2200), colHeader("EMAIL", 3300), colHeader("PHONE", 1660),
      ]}),
    ];
    if (toList.length === 0) {
      rows.push(new TableRow({ children: [
        colData("(no recipients on record)", 2200), colData("", 2200), colData("", 3300), colData("", 1660),
      ]}));
    } else {
      for (const r of toList) {
        rows.push(new TableRow({ children: [
          colData(r.name, 2200), colData(r.company, 2200), colData(r.email, 3300), colData(r.phone, 1660),
        ]}));
      }
    }
    return new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2200, 2200, 3300, 1660],
      rows,
    });
  }

  function buildContentsTable() {
    const colHeader = (label, w) => new TableCell({
      width: { size: w, type: WidthType.DXA },
      shading: { type: ShadingType.SOLID, color: "f1f5f9", fill: "f1f5f9" },
      children: [new Paragraph({ spacing: { before: 30, after: 30 }, children: [new TextRun({ text: label, font: "Calibri", size: 16, bold: true, color: DOCX_COLORS.GRAY })] })],
    });
    const colData = (text, w) => new TableCell({
      width: { size: w, type: WidthType.DXA },
      children: [new Paragraph({ spacing: { before: 30, after: 30 }, children: [new TextRun({ text: String(text || ""), font: "Calibri", size: 20 })] })],
    });
    // Must match the ACTUAL uploaded artifact (submitRfiResponse's safeName) —
    // this table is an auditable transmittal record; it used to reference a
    // "<id> Response <date>.pdf" that never existed.
    const docxFileName = `${(rfi.number || "RFI").replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-")}_Response.docx`;
    return new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [800, 1400, 3760, 1100, 1100, 1200],
      rows: [
        new TableRow({ tableHeader: true, children: [
          colHeader("QTY", 800), colHeader("DATED", 1400), colHeader("TITLE", 3760), colHeader("NUMBER", 1100), colHeader("SCALE", 1100), colHeader("SIZE", 1200),
        ]}),
        new TableRow({ children: [
          colData("1", 800), colData(dateSent, 1400), colData(docxFileName, 3760), colData("", 1100), colData("", 1100), colData("", 1200),
        ]}),
      ],
    });
  }

  const headerBlock = new Header({
    children: [new Paragraph({
      border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: DOCX_COLORS.RED, space: 1 } },
      spacing: { after: 120 },
      children: [
        new TextRun({ text: "SETTY", font: "Calibri", size: 36, bold: true, color: DOCX_COLORS.RED }),
        new TextRun({ text: "                                                                ", font: "Calibri", size: 16 }),
        new TextRun({ text: "RFI Transmittal", font: "Calibri", size: 24, bold: true, color: DOCX_COLORS.NAVY }),
      ],
    })],
  });

  const doc = new Document({
    styles: { default: { document: { run: { font: "Calibri", size: 22 } } } },
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 } } },
      headers: { default: headerBlock },
      children: [
        // Discipline label (matches the "SME" label at the top of Newforma's page 1)
        new Paragraph({
          spacing: { before: 0, after: 200 },
          children: [new TextRun({ text: (rfi.discipline || "").toUpperCase(), font: "Calibri", size: 18, color: DOCX_COLORS.GRAY })],
        }),
        // Metadata grid — 4 columns: LABEL | VALUE | LABEL | VALUE.
        // We build cells directly here rather than via the _docxInfoRow helper
        // because that helper returns a 2-cell row; the grid needs 4 cells per row.
        (function() {
          const labelCell = (text, w) => new TableCell({
            width: { size: w, type: WidthType.DXA },
            shading: { type: ShadingType.SOLID, color: "f8fafc", fill: "f8fafc" },
            children: [new Paragraph({ spacing: { before: 40, after: 40 }, children: [new TextRun({ text, font: "Calibri", size: 16, bold: true, color: DOCX_COLORS.GRAY })] })],
          });
          const valueCell = (text, w) => new TableCell({
            width: { size: w, type: WidthType.DXA },
            children: [new Paragraph({ spacing: { before: 40, after: 40 }, children: [new TextRun({ text: String(text || ""), font: "Calibri", size: 20 })] })],
          });
          const W = [1600, 3080, 1600, 3080];
          return new Table({
            width: { size: 9360, type: WidthType.DXA },
            columnWidths: W,
            rows: [
              new TableRow({ children: [
                labelCell("PROJECT:", W[0]),
                valueCell(`${projLabel}${projNumber ? "\n" + projNumber : ""}`, W[1]),
                labelCell("DATE SENT:", W[2]),
                valueCell(dateSent, W[3]),
              ]}),
              new TableRow({ children: [
                labelCell("SUBJECT:", W[0]),
                valueCell(subject, W[1]),
                labelCell("RFI ID:", W[2]),
                valueCell(rfiId, W[3]),
              ]}),
              new TableRow({ children: [
                labelCell("TYPE:", W[0]),
                valueCell("RFI", W[1]),
                labelCell("TRANSMITTAL ID:", W[2]),
                valueCell(transmittalId, W[3]),
              ]}),
              new TableRow({ children: [
                labelCell("PURPOSE:", W[0]),
                valueCell(purpose, W[1]),
                labelCell("VIA:", W[2]),
                valueCell(via, W[3]),
              ]}),
            ],
          });
        })(),

        sectionLabel("QUESTION:"),
        ...(String(rfi.description || rfi.title || "").trim() ? [
          new Paragraph({
            spacing: { after: 200 },
            indent: { left: 1600 },
            children: [new TextRun({ text: rfi.description || rfi.title || "", font: "Calibri", size: 22 })],
          })
        ] : [
          new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text: " ", font: "Calibri", size: 22 })] }),
        ]),

        sectionLabel("SUGGESTION:"),
        new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text: " ", font: "Calibri", size: 22 })] }),

        sectionLabel("ANSWER:"),
        buildAnswerBox(),

        // Page break before the FROM/TO/CONTENTS tables (page 2)
        new Paragraph({
          children: [new TextRun({ text: "FROM", font: "Calibri", size: 16, color: DOCX_COLORS.GRAY })],
          spacing: { before: 240, after: 60 },
          pageBreakBefore: true,
        }),
        buildFromTable(),

        new Paragraph({
          children: [new TextRun({ text: "TO", font: "Calibri", size: 16, color: DOCX_COLORS.GRAY })],
          spacing: { before: 240, after: 60 },
        }),
        buildToTable(),

        new Paragraph({
          children: [new TextRun({ text: "DESCRIPTION OF CONTENTS", font: "Calibri", size: 16, color: DOCX_COLORS.GRAY })],
          spacing: { before: 240, after: 60 },
        }),
        buildContentsTable(),

        new Paragraph({
          children: [new TextRun({ text: "COPIES:", font: "Calibri", size: 16, color: DOCX_COLORS.GRAY })],
          spacing: { before: 240, after: 60 },
        }),
        new Paragraph({
          spacing: { after: 0 },
          children: [new TextRun({ text: responder, font: "Calibri", size: 20 })],
        }),
      ],
    }],
  });

  return await Packer.toBlob(doc);
}

function _resolveSubReviewRecipients(sub, project) {
  const recipients = [];
  if (sub.sourceItemId || sub.sourceMessageId) {
    const emailRec = _emailRowsFor(project).find(e =>
      (sub.sourceItemId && e.msgId === sub.sourceItemId) ||
      (sub.sourceMessageId && e.msgId === sub.sourceMessageId)
    );
    if (emailRec?.fromAddress) {
      recipients.push({ name: emailRec.from || "", company: "", email: emailRec.fromAddress, phone: "" });
    }
  }
  if (recipients.length === 0 && sub.from) {
    recipients.push({ name: sub.from, company: "", email: "", phone: "" });
  }
  if (sub.subAssigned) {
    const s = (project.subconsultants || []).find(x => x.id === sub.subAssigned);
    if (s) {
      recipients.push({
        name: s.contact || s.firm || "",
        company: s.firm || "",
        email: s.email || "",
        phone: s.phone || "",
      });
    }
  }
  return recipients;
}

// Submittal Review DOCX — same two-page Newforma-style layout as the RFI
// version, with stamp + comments substituted for the answer/response, and
// submittal-appropriate boilerplate.
async function buildSubReviewDocx({ sub, project, comments, stamp, dateReturned, status, recipients }) {
  if (typeof docx === "undefined" || !docx.Packer) {
    throw new Error("DOCX library not loaded — refresh the taskpane and try again.");
  }
  const lib = docx;
  const {
    Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
    Header, BorderStyle, WidthType, ShadingType,
  } = lib;
  const projLabel = project.name || "";
  const projNumber = project.projectNumber || "";
  const reviewer = msalAccount?.name || msalAccount?.username || "";
  const reviewerEmail = msalAccount?.username || "";
  const dateSent = dateReturned || new Date().toISOString().slice(0, 10);
  const subject = sub.description || "";
  const subId = sub.number || "";
  const purpose = stamp || "Reviewed";
  const transmittalId = `${subId}-${dateSent.replace(/-/g, "")}`;
  const via = sub.receivedVia || "Email";
  const toList = recipients && recipients.length ? recipients : _resolveSubReviewRecipients(sub, project);

  const stampColor =
    stamp === "Approved"            ? "059669" :
    stamp === "Approved as Noted"   ? "0891b2" :
    stamp === "Revise and Resubmit" ? "ea580c" :
    stamp === "Rejected"            ? "b91c1c" : DOCX_COLORS.NAVY;

  function commentsBodyParagraphs() {
    const raw = String(comments || "(no comments)").trim();
    const lines = raw.split(/\r?\n/).filter(l => l.trim().length > 0);
    const hasBullets = lines.some(l => /^[-•*]\s+/.test(l.trim()));
    if (!hasBullets) {
      return lines.map(line =>
        new Paragraph({ spacing: { after: 120 }, children: [new TextRun({ text: line, font: "Calibri", size: 22 })] })
      );
    }
    return lines.map(line => {
      const stripped = line.trim().replace(/^[-•*]\s+/, "");
      return new Paragraph({
        spacing: { after: 100 }, bullet: { level: 0 },
        children: [new TextRun({ text: stripped, font: "Calibri", size: 22 })],
      });
    });
  }

  function sectionLabel(text) {
    return new Paragraph({
      spacing: { before: 200, after: 80 },
      children: [new TextRun({ text, font: "Calibri", size: 18, bold: true, color: DOCX_COLORS.GRAY })],
    });
  }

  function buildReviewBox() {
    const innerChildren = [
      new Paragraph({
        spacing: { before: 100, after: 100 },
        border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: DOCX_COLORS.GRAY, space: 1 } },
        children: [new TextRun({ text: `Review (${purpose}) by: ${reviewer}`, font: "Calibri", size: 22, bold: true })],
      }),
      new Paragraph({
        spacing: { after: 100 },
        children: [
          new TextRun({ text: "Stamp: ", font: "Calibri", size: 22, bold: true }),
          new TextRun({ text: (stamp || "—").toUpperCase(), font: "Calibri", size: 22, bold: true, color: stampColor }),
        ],
      }),
      new Paragraph({
        spacing: { after: 60 },
        children: [new TextRun({ text: "Remarks:", font: "Calibri", size: 18, italics: true, color: DOCX_COLORS.GRAY })],
      }),
      new Paragraph({
        spacing: { before: 100, after: 80 },
        children: [new TextRun({ text: "General Notations:", font: "Calibri", size: 22, bold: true })],
      }),
      ...SUB_GENERAL_NOTATIONS.map(p =>
        new Paragraph({ spacing: { after: 140 }, children: [new TextRun({ text: p, font: "Calibri", size: 20 })] })
      ),
      new Paragraph({
        spacing: { before: 200, after: 80 },
        children: [new TextRun({ text: "Comments:", font: "Calibri", size: 22, bold: true })],
      }),
      ...commentsBodyParagraphs(),
      new Paragraph({
        spacing: { before: 280, after: 0 },
        children: [new TextRun({ text: reviewer, font: "Calibri", size: 20 })],
      }),
      new Paragraph({ spacing: { after: 0 }, children: [new TextRun({ text: "Setty & Associates", font: "Calibri", size: 20 })] }),
      new Paragraph({ spacing: { after: 100 }, children: [new TextRun({ text: dateSent, font: "Calibri", size: 20 })] }),
    ];
    return new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [9360],
      rows: [new TableRow({
        children: [new TableCell({
          width: { size: 9360, type: WidthType.DXA },
          borders: {
            top:    { style: BorderStyle.SINGLE, size: 4, color: DOCX_COLORS.BOX_BORDER },
            bottom: { style: BorderStyle.SINGLE, size: 4, color: DOCX_COLORS.BOX_BORDER },
            left:   { style: BorderStyle.SINGLE, size: 4, color: DOCX_COLORS.BOX_BORDER },
            right:  { style: BorderStyle.SINGLE, size: 4, color: DOCX_COLORS.BOX_BORDER },
          },
          children: innerChildren,
        })],
      })],
    });
  }

  // FROM/TO/CONTENTS table builders — same shape as RFI version
  const colHeader = (label, w) => new TableCell({
    width: { size: w, type: WidthType.DXA },
    shading: { type: ShadingType.SOLID, color: "f1f5f9", fill: "f1f5f9" },
    children: [new Paragraph({ spacing: { before: 30, after: 30 }, children: [new TextRun({ text: label, font: "Calibri", size: 16, bold: true, color: DOCX_COLORS.GRAY })] })],
  });
  const colData = (text, w) => new TableCell({
    width: { size: w, type: WidthType.DXA },
    children: [new Paragraph({ spacing: { before: 30, after: 30 }, children: [new TextRun({ text: String(text || ""), font: "Calibri", size: 20 })] })],
  });

  const fromTable = new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [2200, 2200, 3300, 1660],
    rows: [
      new TableRow({ tableHeader: true, children: [colHeader("NAME", 2200), colHeader("COMPANY", 2200), colHeader("EMAIL", 3300), colHeader("PHONE", 1660)] }),
      new TableRow({ children: [colData(reviewer, 2200), colData("Setty & Associates", 2200), colData(reviewerEmail, 3300), colData("", 1660)] }),
    ],
  });

  const toRows = [
    new TableRow({ tableHeader: true, children: [colHeader("NAME", 2200), colHeader("COMPANY", 2200), colHeader("EMAIL", 3300), colHeader("PHONE", 1660)] }),
  ];
  if (toList.length === 0) {
    toRows.push(new TableRow({ children: [colData("(no recipients on record)", 2200), colData("", 2200), colData("", 3300), colData("", 1660)] }));
  } else {
    for (const r of toList) {
      toRows.push(new TableRow({ children: [colData(r.name, 2200), colData(r.company, 2200), colData(r.email, 3300), colData(r.phone, 1660)] }));
    }
  }
  const toTable = new Table({ width: { size: 9360, type: WidthType.DXA }, columnWidths: [2200, 2200, 3300, 1660], rows: toRows });

  // Must match the ACTUAL uploaded artifact (submitSubReview's safeName) —
  // same audit-record rationale as the RFI transmittal table.
  const docxFileName = `${(sub.number || "SUB").replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-")}_Review.docx`;
  const contentsTable = new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [800, 1400, 3760, 1100, 1100, 1200],
    rows: [
      new TableRow({ tableHeader: true, children: [colHeader("QTY", 800), colHeader("DATED", 1400), colHeader("TITLE", 3760), colHeader("NUMBER", 1100), colHeader("SCALE", 1100), colHeader("SIZE", 1200)] }),
      new TableRow({ children: [colData("1", 800), colData(dateSent, 1400), colData(docxFileName, 3760), colData("", 1100), colData("", 1100), colData("", 1200)] }),
    ],
  });

  const doc = new Document({
    styles: { default: { document: { run: { font: "Calibri", size: 22 } } } },
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 } } },
      headers: {
        default: new Header({
          children: [new Paragraph({
            border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: DOCX_COLORS.RED, space: 1 } },
            spacing: { after: 120 },
            children: [
              new TextRun({ text: "SETTY", font: "Calibri", size: 36, bold: true, color: DOCX_COLORS.RED }),
              new TextRun({ text: "                                                                ", font: "Calibri", size: 16 }),
              new TextRun({ text: "Submittal Transmittal", font: "Calibri", size: 24, bold: true, color: DOCX_COLORS.NAVY }),
            ],
          })],
        }),
      },
      children: [
        new Paragraph({
          spacing: { before: 0, after: 200 },
          children: [new TextRun({ text: (sub.discipline || "").toUpperCase(), font: "Calibri", size: 18, color: DOCX_COLORS.GRAY })],
        }),
        // Metadata grid
        (function() {
          const labelCell = (text, w) => new TableCell({
            width: { size: w, type: WidthType.DXA },
            shading: { type: ShadingType.SOLID, color: "f8fafc", fill: "f8fafc" },
            children: [new Paragraph({ spacing: { before: 40, after: 40 }, children: [new TextRun({ text, font: "Calibri", size: 16, bold: true, color: DOCX_COLORS.GRAY })] })],
          });
          const valueCell = (text, w) => new TableCell({
            width: { size: w, type: WidthType.DXA },
            children: [new Paragraph({ spacing: { before: 40, after: 40 }, children: [new TextRun({ text: String(text || ""), font: "Calibri", size: 20 })] })],
          });
          const W = [1600, 3080, 1600, 3080];
          return new Table({
            width: { size: 9360, type: WidthType.DXA },
            columnWidths: W,
            rows: [
              new TableRow({ children: [
                labelCell("PROJECT:", W[0]), valueCell(`${projLabel}${projNumber ? "\n" + projNumber : ""}`, W[1]),
                labelCell("DATE SENT:", W[2]), valueCell(dateSent, W[3]),
              ]}),
              new TableRow({ children: [
                labelCell("SUBJECT:", W[0]), valueCell(subject, W[1]),
                labelCell("SUBMITTAL ID:", W[2]), valueCell(subId, W[3]),
              ]}),
              new TableRow({ children: [
                labelCell("SPEC SECTION:", W[0]), valueCell(sub.specSection || "", W[1]),
                labelCell("TRANSMITTAL ID:", W[2]), valueCell(transmittalId, W[3]),
              ]}),
              new TableRow({ children: [
                labelCell("STAMP:", W[0]),
                new TableCell({
                  width: { size: W[1], type: WidthType.DXA },
                  children: [new Paragraph({
                    spacing: { before: 40, after: 40 },
                    children: [new TextRun({ text: (stamp || "—").toUpperCase(), font: "Calibri", size: 22, bold: true, color: stampColor })],
                  })],
                }),
                labelCell("VIA:", W[2]), valueCell(via, W[3]),
              ]}),
            ],
          });
        })(),

        sectionLabel("DESCRIPTION:"),
        new Paragraph({
          spacing: { after: 200 },
          indent: { left: 1600 },
          children: [new TextRun({ text: sub.fullDescription || sub.description || "", font: "Calibri", size: 22 })],
        }),

        sectionLabel("REVIEW:"),
        buildReviewBox(),

        new Paragraph({
          spacing: { before: 240, after: 60 },
          pageBreakBefore: true,
          children: [new TextRun({ text: "FROM", font: "Calibri", size: 16, color: DOCX_COLORS.GRAY })],
        }),
        fromTable,
        new Paragraph({ spacing: { before: 240, after: 60 }, children: [new TextRun({ text: "TO", font: "Calibri", size: 16, color: DOCX_COLORS.GRAY })] }),
        toTable,
        new Paragraph({ spacing: { before: 240, after: 60 }, children: [new TextRun({ text: "DESCRIPTION OF CONTENTS", font: "Calibri", size: 16, color: DOCX_COLORS.GRAY })] }),
        contentsTable,
        new Paragraph({ spacing: { before: 240, after: 60 }, children: [new TextRun({ text: "COPIES:", font: "Calibri", size: 16, color: DOCX_COLORS.GRAY })] }),
        new Paragraph({ children: [new TextRun({ text: reviewer, font: "Calibri", size: 20 })] }),
      ],
    }],
  });
  return await Packer.toBlob(doc);
}

// Open a new compose window with prefilled recipient, subject, and HTML body.
// Uses the Office.js mailbox API (works in all Outlook clients, unlike mailto:).
// Best-effort — if the API isn't available or fails, we log and return false
// so callers can surface "draft couldn't be opened — open Outlook and forward
// manually" rather than silently failing.
// toEmail/toName (one person) or toList [{email,name}] (several); ccList optional.
function openComposeDraft({ toEmail, toName, toList, ccList, subject, htmlBody, attachments }) {
  try {
    if (!Office?.context?.mailbox?.displayNewMessageForm) return false;
    const rec = r => ({ displayName: r.name || r.email, emailAddress: r.email });
    const toRecipients = (toList && toList.length) ? toList.filter(r => r && r.email).map(rec)
      : (toEmail ? [{ displayName: toName || toEmail, emailAddress: toEmail }] : []);
    const ccRecipients = (ccList || []).filter(r => r && r.email).map(rec);
    const form = { toRecipients, subject: subject || "", htmlBody: htmlBody || "" };
    if (ccRecipients.length) form.ccRecipients = ccRecipients;
    if (attachments && attachments.length) form.attachments = attachments;
    Office.context.mailbox.displayNewMessageForm(form);
    return true;
  } catch (e) {
    console.warn("[draft] displayNewMessageForm failed:", e.message);
    return false;
  }
}

// Populate the Assigned-To dropdown for the currently-selected project.
// Internal team always appears. Subconsultants appear only when Setty is the
// prime, since otherwise the user wouldn't be the one assigning RFIs to subs.
// Option value encodes the kind so doSaveRfi can route the write correctly:
//   "staff:<id>"  → assignedTo = [staffId]
//   "sub:<id>"    → subAssigned = subId
// Assignees are a checkbox list (several people can own an answer, as in the
// PMS modal); the sub firm is a separate select shown only when Setty is prime.
function populateAssignees(kind) {
  const box = document.getElementById(kind === "rfi" ? "rfiAssignedTo" : "subAssignedTo");
  const hint = document.getElementById(kind === "rfi" ? "rfiAssignHint" : "subAssignHint");
  const subWrap = document.getElementById(kind === "rfi" ? "rfiSubWrap" : "subSubWrap");
  const subSel = document.getElementById(kind === "rfi" ? "rfiSubAssigned" : "subSubAssigned");
  if (!box) return;
  const project = selectedProject;
  const team = (project?.teamMembers || []).filter(m => m && (m.name || m.role) && m.id);
  const subs = (project?.subconsultants || []).filter(s => s && (s.firm || s.name) && s.id);
  const isPrime = isSettyFirm(project?.prime || "");
  box.innerHTML = team.length
    ? team.map(m => `<label><input type="checkbox" value="${escHtml(m.id)}"> ${escHtml(m.name || m.role || "Unnamed")}${m.role && m.name ? ` <span class="hint">· ${escHtml(m.role)}</span>` : ""}</label>`).join("")
    : `<span class="empty">No team members on this project — add them in the PMS.</span>`;
  if (subSel) subSel.innerHTML = '<option value="">— none —</option>' + subs.map(s => `<option value="${escHtml(s.id)}">${escHtml(s.firm || s.name)}${s.contact ? " · " + escHtml(s.contact) : ""}</option>`).join("");
  if (subWrap) subWrap.style.display = (isPrime && subs.length) ? "" : "none";
  if (hint) hint.textContent = team.length ? (kind === "rfi" ? "(tick everyone who owns the answer)" : "(tick everyone who reviews it)") : "";
}
function populateRfiAssigneeDropdown() { populateAssignees("rfi"); }
// Ticked staff ids and the chosen sub id for a form.
function readAssignees(kind) {
  const box = document.getElementById(kind === "rfi" ? "rfiAssignedTo" : "subAssignedTo");
  const subSel = document.getElementById(kind === "rfi" ? "rfiSubAssigned" : "subSubAssigned");
  return { staff: box ? [...box.querySelectorAll('input[type="checkbox"]:checked')].map(c => c.value) : [], sub: (subSel && subSel.value) || "" };
}
function clearAssignees(kind) {
  const box = document.getElementById(kind === "rfi" ? "rfiAssignedTo" : "subAssignedTo");
  const subSel = document.getElementById(kind === "rfi" ? "rfiSubAssigned" : "subSubAssigned");
  if (box) box.querySelectorAll('input[type="checkbox"]').forEach(c => { c.checked = false; });
  if (subSel) subSel.value = "";
}
// Everyone ticked who has an email on file, for the assignment draft.
function assigneeRecipients(staffIds, project) {
  return (staffIds || []).map(id => (project?.teamMembers || []).find(m => m.id === id)).filter(m => m && m.email)
    .map(m => ({ email: m.email, name: m.name || m.role || "Team member", first: greetingFirstName(m.name) }));
}

// Tiny HTML-escape for the dropdown <option> labels. Subconsultant firm names
// and contact names can technically contain & < > if someone enters them oddly;
// escape defensively rather than trust the values.
function escHtml(s) {
  return String(s || "").replace(/[&<>"']/g, c => ({ "&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;" })[c]);
}

// ── CA SHARED RULES (begin) ─────────────────────────────────────────────────
// Mirrored from SettyPMS.html (caNumberValue / caNextNumber / caWithNewItem)
// so an item logged from Outlook gets the same number and due date the PMS
// would give it. Keep these in step with the PMS; caIntakeRules.test.mjs
// slices this block out of the file and checks it.
function caNumberValue(num) {
  const m = String(num == null ? "" : num).match(/(\d+)(?:\.\d+)?\s*$/);
  return m ? parseInt(m[1], 10) : null;
}
// Next log number: one past the highest ever used (items in the log plus the
// project's high-water mark, which remembers deleted and voided ones). The old
// rule, count + 1, reissued a number after a delete.
function caNextNumber(items, type, highWater) {
  let max = +highWater || 0;
  (items || []).forEach(it => { const n = caNumberValue(it && it.number); if (n != null && n > max) max = n; });
  return (type === "rfi" ? "RFI-" : "SUB-") + String(max + 1).padStart(3, "0");
}
function caBumpHighWater(project, type, number) {
  const hw = { ...((project && project.caNumberHighWater) || {}) };
  hw[type] = Math.max(+hw[type] || 0, caNumberValue(number) || 0);
  return hw;
}
// Review period per project (the PMS fields), with the firm defaults.
// A resubmittal (rev > 0) only has its corrections to check: shorter period.
function caDueDays(project, kind, rev) {
  if (kind !== "rfi" && rev > 0) return +(project && project.resubmittalDueDays) || 5;
  return kind === "rfi" ? (+(project && project.rfiDueDays) || 5) : (+(project && project.submittalDueDays) || 10);
}
// A stamp that sends the submittal back means the ball is in the contractor's court.
// Same rule as statusForStamp in setty-pms caStatus.js (the PMS and Tracker
// use that file): change both together.
function subStatusForStamp(stamp) {
  return (stamp === "Revise and Resubmit" || stamp === "Rejected") ? "Resubmittal Required" : "Returned";
}
// Record number for a portal item, the way the Tracker's import names them:
// Procore / Kahua RFI #2218 → RFI-2218 (short ones zero-padded, RFI-091);
// spec-based submittal ids keep their revision (233400-001-0); Forma's bare
// numbers become SUB-012.
function portalItemNumber(kind, item) {
  const ext = String(item.extNum || "").trim();
  if (kind === "rfi") return "RFI-" + ext.replace(/^(\d+)/, m => m.padStart(3, "0"));
  return /[-.]/.test(ext) ? ext + "-" + (item.rev || 0) : "SUB-" + ext.padStart(3, "0");
}
// Emails out of a "a@x.com; b@y.com" list, lower-cased, de-duplicated (primeCa.parseEmails).
function parseEmailList(text) {
  const seen = new Set(), out = [];
  for (const m of String(text || "").match(/[^\s;,<>"']+@[^\s;,<>"']+\.[a-z]{2,}/gi) || []) { const a = m.toLowerCase(); if (!seen.has(a)) { seen.add(a); out.push(a); } }
  return out;
}
// { to, cc } for an outgoing response: the contractor (extraTo) first, then the
// project's distribution list for that kind (project.caDistribution[type]);
// an address never appears twice and To wins over Cc (primeCa.distributionFor).
function caDistributionFor(project, type, extraTo) {
  const d = ((project && project.caDistribution) || {})[type] || {};
  const to = parseEmailList([...(extraTo || []), d.to || ""].join(";"));
  const cc = parseEmailList(d.cc || "").filter(a => !to.includes(a));
  return { to, cc };
}
// Working-day arithmetic on YYYY-MM-DD, either direction (primeCa.addWorkdays).
function addWorkdaysISO(day, n) {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(day || "")); if (!m) return "";
  const d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])); const step = n < 0 ? -1 : 1; let left = Math.abs(n);
  while (left > 0) { d.setUTCDate(d.getUTCDate() + step); const w = d.getUTCDay(); if (w !== 0 && w !== 6) left--; }
  return d.toISOString().slice(0, 10);
}
// The sub's own deadline: 2 working days before the contractor's, never
// earlier than the next working day (primeCa.subDueDefault).
function subDueDefault(contractorDue, today) {
  const floor = addWorkdaysISO(today, 1);
  if (!/^\d{4}-\d{2}-\d{2}/.test(String(contractorDue || ""))) return floor;
  const d = addWorkdaysISO(contractorDue, -2);
  return d < floor ? floor : d;
}
// ── CA SHARED RULES (end) ───────────────────────────────────────────────────

// ── PORTAL NOTIFICATION PREFILL ─────────────────────────────────────────────
// A Procore / Forma / Newforma / Kahua notification used to be typed by hand:
// the Procore number was lost, the item got the next hand number, and the
// Tracker then showed the same item as NEW to import. Now the shared parsers
// read the email, the main view offers "Log as RFI" with the fields filled,
// and the saved record carries the portal number and vendor so the Tracker,
// the PMS ("Reply in Procore") and the automatic intake all recognise it.
let portalEvent = null;        // { vendor, kind, item } for the open email, or null
let pendingPortalMeta = null;  // set when a form was prefilled from portalEvent; consumed by the save
// The "Came through" select uses the vendor names, so a hand-logged portal
// item records the same intake.vendor the parsers would.
const PORTAL_VENDORS = ["Procore", "Autodesk Forma", "Newforma", "Kahua"];
const PORTAL_VIA = { "Procore": "Procore", "Autodesk Forma": "Autodesk Forma", "Newforma": "Newforma", "Kahua": "Kahua" };
const PORTAL_PLATFORM = { "Procore": "Procore", "Autodesk Forma": "Autodesk Build", "Newforma": "Newforma", "Kahua": "Kahua" };
window.addEventListener("caintake-ready", () => {
  if (emailItem && currentItemKind === "message" && !isComposeMode()) void detectPortalEvent(itemContextGeneration);
});
async function detectPortalEvent(myGen) {
  portalEvent = null;
  renderPortalIntakeBanner();
  const CI = window.CaIntake;
  if (!CI || !emailItem || currentItemKind !== "message") return;
  const subject = getResolvedItemSubject();
  const from = (emailFromAddress || "").toLowerCase();
  const gate = v => v.match.source === "." ? /^\s*(RFI|Submittal)\s+(Forwarded|Responded to and Closed)\s*:/i.test(subject) : (v.match.test(from) || v.match.test(subject));
  if (!(CI.VENDORS || []).some(gate)) return;          // not a portal sender: no body fetch
  const body = await getBodyTextReliable(emailItem);
  if (myGen !== itemContextGeneration) return;         // the user moved to another email
  const email = {
    record_id: emailItem.itemId || "", subject, from_name: emailFrom || "", from_address: emailFromAddress || "",
    email_date: emailItem.dateTimeCreated ? new Date(emailItem.dateTimeCreated).toISOString() : new Date().toISOString(),
    body_text: body || "", sp_folder_url: "",
  };
  for (const v of CI.VENDORS) {
    if (!gate(v)) continue;
    let ev = null;
    try { ev = v.parse(email); } catch (e) { ev = null; }
    if (!ev) continue;
    let item = null;
    try { item = (CI.collapse([ev], v.kind) || [])[0] || null; } catch (e) { item = null; }
    if (!item) continue;
    portalEvent = { vendor: v.vendor, kind: v.kind, item };
    break;
  }
  renderPortalIntakeBanner();
}
function renderPortalIntakeBanner() {
  const el = document.getElementById("portalIntakeBanner");
  if (!el) return;
  const hide = () => { el.style.display = "none"; el.innerHTML = ""; };
  if (!portalEvent || !emailItem || currentItemKind !== "message") return hide();
  // Already logged or linked from this email: the chip row says so.
  try { if (selectedProject && getLoggedRfiSubArtifacts(selectedProject).length > 0) return hide(); } catch (e) {}
  // Same phase rule as the Log as RFI / Submittal buttons.
  if (selectedProject && selectedProject.status !== "In Construction Administration") return hide();
  const { vendor, kind, item } = portalEvent;
  const noun = kind === "rfi" ? "RFI" : "submittal";
  const title = (item.title || "").slice(0, 70);
  const confirmedSame = !!(selectedProject && selectedProject.caPortal && selectedProject.caPortal.platform && selectedProject.caPortal.platform === PORTAL_PLATFORM[vendor]);
  el.innerHTML =
    `<div class="suggestion-label">📨 Looks like a ${escHtml(vendor)} ${noun} #${escHtml(String(item.extNum || ""))}${title ? " — " + escHtml(title) : ""}</div>` +
    (selectedProject
      ? `<button type="button" class="btn ${kind === "rfi" ? "btn-blue" : "btn-purple"}" id="portalLogBtn" style="margin-bottom:${confirmedSame ? "6px" : "0"};">${kind === "rfi" ? "🔵" : "📋"} Log as ${noun} with these details</button>` +
        (confirmedSame
          ? `<div style="font-size:11px;color:var(--text-soft);line-height:1.4;">This project's platform is confirmed as ${escHtml(selectedProject.caPortal.platform)}, so the Tracker imports these on its own. Log here only if you need it in the log right now.</div>`
          : "")
      : `<div style="font-size:11px;color:var(--text-soft);">Pick the project above, then log it from here with the fields filled in.</div>`);
  el.style.display = "block";
  const btn = document.getElementById("portalLogBtn");
  if (btn) btn.onclick = () => {
    if (kind === "rfi") { prefillRfi(); applyPortalPrefill("rfi"); showView("rfiView"); }
    else { prefillSub(); applyPortalPrefill("sub"); showView("subView"); }
  };
}
// Fill the New RFI / New Submittal form from the parsed portal item. Runs
// after prefillRfi/prefillSub (which reset the form and start the async body
// seed, guarded to never overwrite a non-empty field, so what is set here wins).
function applyPortalPrefill(kind) {
  if (!portalEvent || portalEvent.kind !== (kind === "rfi" ? "rfi" : "submittal")) return;
  const { vendor, item } = portalEvent;
  const CI = window.CaIntake;
  const set = (id, v) => { const e = document.getElementById(id); if (e && v != null && v !== "") e.value = v; };
  const guess = CI && CI.inferDiscipline ? (CI.inferDiscipline({ specSection: item.specSection || "", title: item.title || "", question: item.question || "" }, kind === "rfi" ? "rfi" : "submittal") || "") : "";
  if (kind === "rfi") {
    set("rfiNumber", portalItemNumber("rfi", item));
    set("rfiTitle", item.title);
    set("rfiFrom", item.from);
    set("rfiDescription", (item.question || "").trim());
    set("rfiDue", item.dueDate);
    set("rfiReceivedVia", PORTAL_VIA[vendor] || "Other");
    if (guess) { set("rfiDiscipline", guess); applyAssigneeSuggestion("rfi"); }
    const hint = document.getElementById("rfiDueHint"); if (hint && item.dueDate) hint.textContent = "(from the " + vendor + " notification)";
    { const m = document.getElementById("rfiMore"); if (m) m.open = true; }
  } else {
    set("subNumber", portalItemNumber("submittal", item));
    set("subDesc", item.title);
    set("subSpec", item.specSection);
    set("subFrom", item.ballInCourt);
    set("subDue", item.dueDate);
    set("subReceivedVia", PORTAL_VIA[vendor] || "Other");
    if (guess) { set("subDiscipline", guess); applyAssigneeSuggestion("sub"); }
    const hint = document.getElementById("subDueHint"); if (hint && item.dueDate) hint.textContent = "(from the " + vendor + " notification)";
    { const m = document.getElementById("subMore"); if (m) m.open = true; }
  }
  pendingPortalMeta = { vendor, kind: portalEvent.kind, extNum: String(item.extNum || ""), status: item.status || "", rev: item.rev || 0, stamp: item.stamp || "" };
}
// What the saved record carries when it came from a portal notification:
// the portal's own number (so the Tracker matches it instead of importing a
// twin) and the vendor (so the PMS offers "Reply in Procore"). A person
// logged it, so it is NOT an unreviewed intake item.
function portalRecordFields(kind, receivedVia) {
  const m = pendingPortalMeta;
  if (!m || m.kind !== (kind === "rfi" ? "rfi" : "submittal")) {
    // Typed by hand but marked as coming through a portal: record the vendor
    // (no portal number is known), so the PMS still knows where it lives.
    return PORTAL_VENDORS.includes(receivedVia) ? { intake: { vendor: receivedVia, at: new Date().toISOString(), by: "outlook-addin" } } : {};
  }
  const out = { extNumber: m.extNum, intake: { vendor: m.vendor, at: new Date().toISOString(), by: "outlook-addin" } };
  if (m.status) out.status = m.status;
  if (kind !== "rfi") { out.resubNumber = m.rev || 0; if (m.stamp) out.stamp = m.stamp; }
  return out;
}

// Next auto number for the selected project — same rule as the PMS
// (caNextNumber): highest number ever used + 1, never count + 1. A
// contractor-assigned number just overwrites the field.
function nextAutoRfiNumber() {
  return caNextNumber(selectedProject?.rfis || [], "rfi", (selectedProject?.caNumberHighWater || {}).rfi);
}

// Seed a description textarea with the email's plain-text body. Async —
// Office hands the body back on a callback — so the fill is guarded: only
// applied if the field is still empty when the text arrives (never overwrite
// something the user started typing) and only if the pinned pane hasn't
// switched to a different email mid-fetch. Quoted reply history is cut at the
// first "From:" / "On … wrote:" marker since an RFI/submittal description
// wants the new ask, not the whole thread.
function seedDescriptionFromEmailBody(fieldId, maxChars = 600) {
  const item = emailItem;
  void (async () => {
    const raw = await getBodyTextReliable(item);
    if (!raw) return;
    if (emailItem !== item) return;
    const el = document.getElementById(fieldId);
    if (!el || el.value.trim()) return;
    let text = raw.replace(/\r\n/g, "\n").trim();
    const cut = text.search(/\n\s*(From:|-{3,}\s*Original Message|On .{10,80} wrote:)/i);
    if (cut > 0) text = text.slice(0, cut).trim();
    if (text.length > maxChars) text = text.slice(0, maxChars).trimEnd() + "…";
    if (text) el.value = text;
  })();
}

// ── GREETING NAME (begin) ───────────────────────────────────────────────────
// First name for "Hi …,". Mirrors greetingFirstName in setty-pms
// (greetingName.js, used by SettyPMS.html, transmittal.html and Newsletter.html):
// change both together. About a third of PMS contacts are stored "Last, First"
// ("Rama, Monica", often "Bermudez , James"); credential/suffix comma parts
// ("John Smith, PE", "Kurt Bedore, Jr.") are not names. Returns "" when there is
// no usable name (or only an email address), so the caller picks the fallback.
const NAME_SUFFIX_RE = /^(jr|sr|ii|iii|iv|pe|p\.?e|ra|r\.?a|aia|leed( ap)?|pmp|esq|ph\.?d|mba|ncarb|cem|cxa|bcxa|cpd|ccm|fpe|se|s\.?e)\.?$/i;
function greetingFirstName(name) {
  const s = String(name == null ? "" : name).replace(/<[^>]*>/g, " ").trim();
  if (/@/.test(s)) return "";
  const parts = s.split(",").map(x => x.trim()).filter(x => x && !NAME_SUFFIX_RE.test(x));
  if (!parts.length) return "";
  const given = parts.length >= 2 ? parts[1] : parts[0];
  const words = given.replace(/^(mr|mrs|ms|miss|mx|dr)\.?\s+/i, "").split(/\s+/);
  return (words[0] || "").replace(/[.,;:]+$/, "");
}
// ── GREETING NAME (end) ─────────────────────────────────────────────────────

// ── ASSIGNEE SUGGESTION (begin) ─────────────────────────────────────────────
// Who to tick when an RFI / submittal form opens. The CA team logs the item
// and assigns it to the engineer for its discipline, so the suggestion is the
// team member(s) whose discipline matches the item's:
//   - a member matches when `disciplines` (or the older single `discipline`)
//     lists it, or their role names it ("Electrical Engineer");
//   - managers (PM, deputy PM, director, president, CA specialist) are not
//     suggested by discipline: on most teams they carry every discipline;
//   - one or two matches are ticked; three or more are left for the person to
//     pick (ticking a whole department assigns it to nobody);
//   - no match falls back to the project's PM, as before.
// Pure: caIntakeRules.test.mjs slices this block out and checks it.
const ASSIGN_DISCIPLINE_WORDS = {
  "mechanical": /mech|hvac/i, "electrical": /elec/i, "plumbing": /plumb/i,
  "fire protection": /fire/i, "technology": /technolog|low.?voltage|telecom|\bav\b/i,
};
const ASSIGN_MANAGER_ROLE = /project manager|director|president|principal|ca specialist/i;
function suggestAssignees(project, discipline) {
  const team = ((project && project.teamMembers) || []).filter(m => m && m.id);
  const want = String(discipline || "").trim().toLowerCase();
  const pmName = String((project && project.settyPm) || "").trim().toLowerCase();
  const pm = pmName ? team.find(m => String(m.name || "").trim().toLowerCase() === pmName) : null;
  const fallback = (basis) => ({ ids: pm ? [pm.id] : [], basis: pm ? basis : "none", matches: 0 });
  const word = ASSIGN_DISCIPLINE_WORDS[want];
  if (!want || !word) return fallback("pm");   // no discipline yet, or Multi-Discipline / Other
  const listed = (m) => [...(Array.isArray(m.disciplines) ? m.disciplines : []), m.discipline].some(d => String(d || "").trim().toLowerCase() === want);
  const matches = team.filter(m => !ASSIGN_MANAGER_ROLE.test(String(m.role || "")) && (listed(m) || word.test(String(m.role || ""))));
  if (!matches.length) return fallback("pm-no-match");
  if (matches.length > 2) return { ids: [], basis: "many", matches: matches.length };
  return { ids: matches.map(m => m.id), basis: "discipline", matches: matches.length };
}
// ── ASSIGNEE SUGGESTION (end) ───────────────────────────────────────────────

// Tick the suggestion for the form's current discipline and say where it came
// from. Runs when the form opens and again when the discipline changes, but
// never once the person has ticked or unticked someone themselves.
function applyAssigneeSuggestion(kind, reset) {
  const box = document.getElementById(kind === "rfi" ? "rfiAssignedTo" : "subAssignedTo");
  const hint = document.getElementById(kind === "rfi" ? "rfiAssignHint" : "subAssignHint");
  if (!box) return;
  if (reset) box.dataset.touched = "";
  if (box.dataset.touched) return;
  const discipline = document.getElementById(kind === "rfi" ? "rfiDiscipline" : "subDiscipline")?.value || "";
  const s = suggestAssignees(selectedProject, discipline);
  const boxes = [...box.querySelectorAll('input[type="checkbox"]')];
  boxes.forEach(c => { c.checked = s.ids.includes(c.value); });
  if (!hint || !boxes.length) return;
  hint.textContent =
    s.basis === "discipline" ? `(suggested for ${discipline}: change if wrong)` :
    s.basis === "many" ? `(${s.matches} ${discipline} people on this team: tick who owns it)` :
    s.basis === "pm-no-match" ? `(no ${discipline} engineer on the team list: PM ticked)` :
    s.basis === "pm" ? "(PM ticked: pick a discipline for a suggestion, or tick who owns it)" :
    (kind === "rfi" ? "(tick everyone who owns the answer)" : "(tick everyone who reviews it)");
}

// The GC and trade sub on the RFI / submittal forms (fromGc / fromSub, the
// fields the PMS item window fills in). The GC opens filled with the project's
// GC: the one most often recorded on its items, else a directory company
// marked General Contractor or Construction Manager. Both boxes suggest this
// project's companies.
function caProjectCompanies(p) {
  const out = []; const seen = new Set();
  const add = n => { const v = String(n || "").trim(); const k = v.toLowerCase(); if (v && !seen.has(k)) { seen.add(k); out.push(v); } };
  if (!p) return out;
  [...(p.rfis || []), ...(p.submittals || [])].forEach(x => { if (x) { add(x.fromGc); add(x.fromSub); } });
  (p.directory || []).forEach(d => add(d && d.company));
  [p.prime, p.clientName, p.owner].forEach(add);
  return out;
}
function caDefaultGc(p) {
  if (!p) return "";
  const n = {};
  [...(p.rfis || []), ...(p.submittals || [])].forEach(x => { if (x && x.fromGc) n[x.fromGc] = (n[x.fromGc] || 0) + 1; });
  const used = Object.keys(n).sort((a, b) => n[b] - n[a])[0];
  if (used) return used;
  const isGc = t => /^(general contractor|construction manager)$/i.test(String(t || "").trim());
  const types = p.directoryCompanyTypes || {};
  const hit = (p.directory || []).find(d => d && d.company && (isGc(d.type) || isGc(types[d.company]) || isGc(types[String(d.company).trim().toLowerCase()])));
  return hit ? String(hit.company).trim() : "";
}
function prefillCaCompanies(prefix) {
  const dl = document.getElementById("caCompanyList");
  if (dl) dl.innerHTML = caProjectCompanies(selectedProject).map(c => `<option value="${escHtml(c)}"></option>`).join("");
  const gc = document.getElementById(prefix + "FromGc"); if (gc) gc.value = caDefaultGc(selectedProject);
  const sb = document.getElementById(prefix + "FromSub"); if (sb) sb.value = "";
}
function prefillRfi() {
  prefillCaCompanies("rfi");
  // getResolvedItemSubject guards against the compose-mode async Subject object
  // (a raw emailItem.subject here saved "[object Object]" as the RFI title).
  document.getElementById("rfiTitle").value = getResolvedItemSubject();
  { const n = document.getElementById("rfiNumber"); n.value = n.dataset.auto = nextAutoRfiNumber(); }
  document.getElementById("rfiDescription").value = "";
  document.getElementById("rfiNotes").value = "";
  // Reset to Email default — most add-in-filed RFIs come via email since the
  // user is in Outlook. They can override per-RFI if the original source was
  // Procore/ACC/etc.
  document.getElementById("rfiReceivedVia").value = "Email";
  { const m = document.getElementById("rfiMore"); if (m) m.open = false; }
  pendingPortalMeta = null;
  // Due date from the project's own review period (the PMS field), editable.
  { const d = document.getElementById("rfiDue"); if (d) d.value = addBizDays(new Date(), caDueDays(selectedProject, "rfi")); }
  { const h = document.getElementById("rfiDueHint"); if (h) h.textContent = "(from the project's RFI review period)"; }
  // Discipline is required (it decides the SharePoint folder); guess it from
  // the subject with the shared rules, the way the Tracker does.
  { const d = document.getElementById("rfiDiscipline"); const CI = window.CaIntake;
    d.value = (CI && CI.inferDiscipline) ? (CI.inferDiscipline({ title: getResolvedItemSubject() }, "rfi") || "") : ""; }
  populateRfiAssigneeDropdown();
  clearAssignees("rfi");
  applyAssigneeSuggestion("rfi", true);
  seedDescriptionFromEmailBody("rfiDescription");
  setRfiMode("new");
  renderRfiPicker();
}
async function doSaveRfi() {
  const title = document.getElementById("rfiTitle").value.trim();
  if (!title) { setStatus("rfiStatus", "error", "Title is required."); return; }
  // Read DOM fields synchronously (no awaits yet) so they're captured before
  // any item-switch race or async drift.
  const userEnteredNumber = (document.getElementById("rfiNumber")?.value || "").trim();
  const description = (document.getElementById("rfiDescription")?.value || "").trim();
  const discipline = document.getElementById("rfiDiscipline").value;
  if (!discipline) { setStatus("rfiStatus", "error", "Pick a discipline — it decides which SharePoint folder the RFI files under."); document.getElementById("rfiDiscipline").focus(); return; }
  const dueEntered = (document.getElementById("rfiDue")?.value || "").trim();
  const fromField = document.getElementById("rfiFrom").value.trim();
  const notesField = document.getElementById("rfiNotes").value.trim();
  const receivedVia = (document.getElementById("rfiReceivedVia")?.value || "Email");
  const portalFields = portalRecordFields("rfi", receivedVia);
  const picked = readAssignees("rfi");
  const assignedToStaff = picked.staff;
  const subAssigned = picked.sub;
  const numberUntouched = !userEnteredNumber || userEnteredNumber === (document.getElementById("rfiNumber")?.dataset.auto || "");
  const filed = await withFilingScaffold(
    { operation: "rfi-new", statusElement: "rfiStatus" },
    async ({ snapItem }) => {
      // Re-fetch fresh project data so the auto-number (if the user didn't
      // override) reflects what's actually in the cloud — not the add-in's
      // possibly-stale cache.
      let freshProject = selectedProject;
      try {
        const res = await fetch(
          SUPABASE_URL + "/rest/v1/pms_projects?id=eq." + encodeURIComponent(selectedProject.id) + "&select=project",
          { headers: SB_HEADERS, signal: _timeoutSignal(20000) }
        );
        if (res.ok) {
          const rows = await res.json();
          if (rows?.[0]?.project) freshProject = rows[0].project;
        }
      } catch { /* fall back to cache; logged in applyLocalChangeAndSave too */ }

      const existingRfis = freshProject.rfis || [];
      const autoNum = caNextNumber(existingRfis, "rfi", (freshProject.caNumberHighWater || {}).rfi);
      // An untouched auto number follows the cloud (someone may have logged
      // one since the form opened). A typed or portal number is kept, but
      // never issued twice: both items would file into one SharePoint folder.
      const rfiNumber = numberUntouched ? autoNum : userEnteredNumber;
      if (!numberUntouched && caNumberTaken(existingRfis, rfiNumber)) {
        setStatus("rfiStatus", "error", rfiNumber + " is already in this project's RFI log. To add this email to it, use \"File to existing RFI\" above. To log a new RFI, change the number.");
        return { skip: true };
      }
      const discCode = getDisciplineCode(discipline);
      const received = new Date();

      // Build the new folder structure: <projFolder>/RFIs/<discCode>/<RFI-NNN>/IN/<date subject>
      // The per-email subfolder under /IN means multiple emails to the same RFI
      // coexist without colliding on "email.html". The RFI root URL is what
      // gets stored on the record so PMS navigation lands at the RFI level.
      let spFolderUrl = "";    // RFI root URL (stored on the record)
      let inFolderWebUrl = ""; // /IN folder URL (for the assignment email body link)
      let emailFolderUrl = ""; // specific per-email subfolder (for audit log)
      let spUploadError = "";
      let uploadWarning = "";  // attachments / email copy that did not land
      if (freshProject.projectFolderUrl) {
        try {
          const token = await getToken();
          const { driveId, libraryUrl: spLibUrl } = await resolveSpIdsFor(freshProject);
          const projFolderName = safeDecodeFolderUrl(freshProject.projectFolderUrl.split("/").pop());
          const safeRfiNumber = rfiNumber.replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-").trim().slice(0, 80);
          const rfiPath  = await ensureSpFolderChain(driveId, token, projFolderName, ["RFIs", discCode, safeRfiNumber]);
          // The sidecar rides alongside the upload instead of ahead of it (it never throws).
          const sidecar = writeSpMetadataSidecar(driveId, token, rfiPath, buildAddinMetadata(freshProject, "rfi"));
          // Upload via the shared helper — per-email subfolder, real error
          // propagation. Throws on actual upload failure so we know.
          const uploadResult = await uploadEmailToArtifactInFolder({
            driveId, libraryUrl: spLibUrl, token, artifactRootPath: rfiPath, snapItem,
          });
          await sidecar;
          spFolderUrl    = spLibUrl + "/" + rfiPath.split("/").map(encodeURIComponent).join("/");
          inFolderWebUrl = uploadResult.inFolderUrl;
          emailFolderUrl = uploadResult.emailFolderUrl;
          uploadWarning  = uploadShortfallNote();
        } catch (e) {
          console.warn("RFI SP upload failed:", e.message);
          spUploadError = e.message;
        }
      }

      const rfi = {
        id: uid(), number: rfiNumber, title,
        description,
        discipline,
        from: fromField,
        fromGc: (document.getElementById("rfiFromGc")?.value || "").trim(),
        fromSub: (document.getElementById("rfiFromSub")?.value || "").trim(),
        receivedVia,
        dateReceived: received.toISOString().slice(0, 10),
        dueDate: dueEntered || addBizDays(received, caDueDays(freshProject, "rfi")),
        status: "Open",
        notes: notesField,
        assignedTo: assignedToStaff,
        subAssigned,
        spFolderUrl, links: [],
        // Source linkage — lets the main view show a "Logged as RFI" chip when
        // the user returns to this email. Mirrors the pattern used for notes.
        sourceItemId:     snapItem?.itemId || "",
        sourceMessageId:  getCurrentSharedMessageId() || "",
        sourceCalendarUId: currentItemICalUId || "",
        createdAt: new Date().toISOString(),
        // Portal number + vendor when the form was filled from a notification.
        ...portalFields,
      };
      await applyLocalChangeAndSave(selectedProject.id, fresh => ({
        ...fresh,
        rfis: [...(fresh.rfis || []), rfi],
        caNumberHighWater: caBumpHighWater(fresh, "rfi", rfi.number),
      }));
      pendingPortalMeta = null;

      // Prepare the assignment draft to everyone ticked (and the sub, if
      // routed) but do NOT open it yet: policy is Claude review first, then the
      // engineer. The done block offers "Send to Claude" and then "Email the
      // assignees" (showArtifactDone), so the person logging sends it after the
      // review is on the item. Failure is non-fatal — the RFI is logged regardless.
      const recips = assigneeRecipients(assignedToStaff, freshProject);
      const subRec = subAssigned ? resolveAssignee("sub:" + subAssigned, freshProject) : null;
      if (subRec && subRec.email) recips.push(subRec);
      const assignee = recips[0] || (assignedToStaff.length || subAssigned ? { email: "", name: "" } : null);
      let assignDraft = null;
      if (recips.length) {
        const subjectLine = caAssignSubject(true, rfiNumber, title, freshProject);
        const htmlBody = buildRfiAssignmentEmailHtml({
          rfi, project: freshProject, assignee: recips[0], inFolderUrl: inFolderWebUrl || spFolderUrl,
        });
        assignDraft = { toList: recips, subject: subjectLine, htmlBody };
      }

      // Clear the form for the next entry
      document.getElementById("rfiTitle").value = "";
      document.getElementById("rfiNumber").value = "";
      document.getElementById("rfiDescription").value = "";
      document.getElementById("rfiNotes").value = "";
      clearAssignees("rfi");
      document.getElementById("rfiReceivedVia").value = "Email";

      // Refresh the "Logged as RFI" chip so the main view reflects the new state
      // when the user navigates back from the RFI form.
      try { refreshLoggedArtifactChips(); } catch {}
    try { refreshLinkToTargetDropdown(); } catch {}

      const baseMsg = "✓ " + rfiNumber + " logged" + (spFolderUrl ? " · filed to SharePoint" : "");
      const draftMsg = assignee?.email ? "" : (assignee ? " · ⚠ assignee has no email on file" : "");
      const errMsg = (spUploadError ? ` · ⚠ SP upload failed: ${spUploadError.slice(0, 120)}` : "") + (uploadWarning ? " · " + uploadWarning : "");
      return {
        // sp_folder_url points at the per-email subfolder so the reconcile
        // sweep checks the right place. Falls back to the RFI root, then null,
        // depending on which step succeeded.
        sp_folder_url:  emailFolderUrl || spFolderUrl || null,
        status:         emailFolderUrl && !uploadWarning ? "success" : "partial",
        error:          emailFolderUrl ? (uploadWarning || null) : (spUploadError || "RFI logged without SharePoint upload"),
        successMessage: baseMsg + draftMsg + errMsg,
        // For the done block on the main view (showArtifactDone).
        done: { kind: "rfi", number: rfiNumber, folderUrl: spFolderUrl, assignDraft, assigneeNoEmail: !!(assignee && !assignee.email), spUploadError, uploadWarning, projectId: freshProject.id || selectedProject.id },
      };
    }
  );
  return filed && filed.skip ? undefined : filed;
}
// Upload an email + its attachments INTO an RFI/Submittal's /IN folder, using
// a per-email subfolder so multiple emails coexist without colliding on
// "email.html". Matches the structure the project's main Emails folder uses.
//
// Returns { emailPath, emailFolderUrl, inPath, inFolderUrl, attCount } so
// callers can audit-log the precise upload location AND store the artifact
// root URL on the record (for navigation).
//
// Throws on creation failure so callers can surface the real error instead
// of silently filing a "logged without SharePoint upload" status.
async function uploadEmailToArtifactInFolder({ driveId, libraryUrl, token, artifactRootPath, snapItem }) {
  const libBase = String(libraryUrl || SP_BASE_URL).replace(/\/+$/, "");
  if (!artifactRootPath) throw new Error("artifactRootPath missing");
  const inPath = await ensureSpFolder(driveId, token, artifactRootPath, "IN");
  // Per-email subfolder. Format mirrors the project Emails folder:
  // "YYYY-MM-DD <sanitized subject>". Capped at 60 chars to keep the path
  // length comfortably under SharePoint's 400-char URL ceiling.
  const dateObj = new Date(snapItem?.dateTimeCreated || Date.now());
  const datePart = dateObj.getFullYear() + "-" +
                   String(dateObj.getMonth() + 1).padStart(2, "0") + "-" +
                   String(dateObj.getDate()).padStart(2, "0");
  // snapItem.subject can be an async Subject object on compose-mode
  // appointments — an unguarded .replace() here crashed mid-RFI-filing AFTER
  // the folder tree was created. Fall back to the resolved live subject.
  const rawSubject = (typeof snapItem?.subject === "string")
    ? snapItem.subject
    : getResolvedItemSubject();
  const subject = (rawSubject || "Email")
    .replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 60);
  const emailFolderName = (datePart + " " + subject).trim() || (datePart + " Email");
  const emailPath = await ensureSpFolder(driveId, token, inPath, emailFolderName);
  const attCount = await uploadEmailAndAttachments(driveId, token, emailPath, snapItem);
  return {
    emailPath,
    emailFolderUrl: libBase + "/" + emailPath.split("/").map(encodeURIComponent).join("/"),
    inPath,
    inFolderUrl:    libBase + "/" + inPath.split("/").map(encodeURIComponent).join("/"),
    attCount,
  };
}

// ─── LOG RFI RESPONSE ────────────────────────────────────────────────────────
// Opens the response view for a specific RFI. Pre-fills today's date and the
// current default status ("Responded"). The button that calls this is rendered
// by refreshLoggedArtifactChips when an RFI matching the current email is open.
let _activeResponseRfiId = "";
// ─── CLAUDE CA REVIEW PANEL (aiReview) ───────────────────────────────────────
// Closes the review loop inside Outlook. When Claude's seat saves a review via
// save_ca_review (started from the chip's Send to Claude button, or from the
// PMS), the record carries an `aiReview` block: suggested response (+ stamp
// for submittals), internal notes, red flags, references. The PMS detail
// modal lets the human accept/dismiss it; this panel mirrors that inside the
// Log Response / Log Review views so the whole motion — log → send to Claude
// → accept → return — never leaves the add-in. Same invariants as the PMS:
// accepting APPENDS to the field (never clobbers half-written text) and is
// idempotent; dismissing clears the block after a confirm; nothing here ever
// sends, stamps, or returns anything by itself.

// Outcome of a Claude CA-review suggestion once the reviewer logs the
// response/review: where the FINAL text landed relative to the SUGGESTED one.
// Ported verbatim from the PMS (classifyAiReviewOutcome) so both ends feed the
// same pms_ca_review_feedback ledger with the same semantics.
function classifyAiReviewOutcome(suggested, final) {
  const norm = s => String(s || "").replace(/\s+/g, " ").trim();
  const a = norm(suggested), b = norm(final);
  if (!a || !b) return "replaced";
  if (a === b) return "accepted";
  if (b.includes(a)) return "edited";
  const words = s => new Set(s.toLowerCase().match(/[a-z0-9][a-z0-9.'-]{2,}/g) || []);
  const wa = words(a), wb = words(b);
  if (!wa.size) return "replaced";
  let kept = 0;
  wa.forEach(w => { if (wb.has(w)) kept++; });
  return kept / wa.size >= 0.5 ? "edited" : "replaced";
}

// Red-flag severity palette — same meanings as the PMS QA_SEV_COLOR, with the
// PMS theme vars resolved to their hex values (the add-in has its own theme).
const CA_SEV_COLOR = { "life-safety": "#e5534b", "agency": "#d4a72c", "cost": "#e8a03c", "rfi-bait": "#58a6ff", "polish": "#8b949e" };

function _caListKey(kind) { return kind === "rfi" ? "rfis" : "submittals"; }
// ── Claude review request state ─────────────────────────────────────────────
// "Send to Claude" only opens a Claude tab, so the click records
// aiReviewRequested {at, by} on the item (the PMS and the Tracker write the
// same field) and the state is derived: none → waiting (sent, nothing back) →
// stale (nothing back after CA_AI_STALE_MIN; usually the Claude tab was closed
// before Enter, or the chat stalled) → ready (aiReview.at newer than the request).
// Three stamps, five states. aiReviewStarted is written by the connector's
// mark_ca_review_started (the review skill's first call), so "reviewing" means
// Claude really has the item; "notstarted" after CA_AI_NOT_STARTED_MIN means
// the request never reached Claude; "stalled" after CA_AI_STALE_MIN of
// reviewing means the chat hung part way.
const CA_AI_NOT_STARTED_MIN = 5, CA_AI_STALE_MIN = 30;
function caAiState(item) {
  const req = item && item.aiReviewRequested, st = item && item.aiReviewStarted, ai = item && item.aiReview;
  const t = x => x ? (Date.parse(x.at || "") || 0) : 0;
  const reqAt = t(req), stAt = t(st), aiAt = t(ai);
  const mins = from => Math.max(0, Math.round((Date.now() - from) / 60000));
  const by = String((req && req.by) || "");
  if (stAt > aiAt && stAt >= reqAt) { const m = mins(stAt); return { state: m >= CA_AI_STALE_MIN ? "stalled" : "reviewing", mins: m, by }; }
  if (reqAt > aiAt) { const m = mins(reqAt); return { state: m >= CA_AI_NOT_STARTED_MIN ? "notstarted" : "waiting", mins: m, by }; }
  return { state: ai ? "ready" : "none" };
}
function caAiWaiting(item) { const st = caAiState(item).state; return st !== "ready" && st !== "none"; }
function caAgoLabel(m) { return m < 1 ? "just now" : m < 60 ? m + " min ago" : Math.round(m / 60) + " h ago"; }
function caWhoName() {
  try {
    const a = window.settyAuth;
    if (!a || !a.isSignedIn || !a.isSignedIn()) return "";
    return String((a.displayName && a.displayName()) || (a.email && a.email()) || "").trim();
  } catch (e) { return ""; }
}
// Record the request on the item (version-guarded save through the usual
// path). Best-effort: the Claude tab is already open; a failed stamp only
// means no ⏳ until the next try.
async function markCaReviewRequested(kind, id) {
  if (!selectedProject || !selectedProject.id) return false;
  const key = _caListKey(kind);
  const stamp = { at: new Date().toISOString(), by: caWhoName() || "(unknown)" };
  try {
    await applyLocalChangeAndSave(selectedProject.id, fresh => ({
      ...fresh,
      [key]: (fresh[key] || []).map(x => x.id === id ? { ...x, aiReviewRequested: stamp } : x),
    }));
    const rec = _caFindRecord(kind, id); if (rec) rec.aiReviewRequested = stamp;
    return true;
  } catch (e) { console.warn("[aiReview request] not recorded:", e.message); return false; }
}
// One entry point for every "Send to Claude" button: open the seat first (a
// click-synchronous open stays out of pop-up blockers), then stamp and
// refresh whatever is showing the item.
function sendCaReview(kind, id) {
  const record = _caFindRecord(kind, id);
  if (!record) { setStatus("actionStatus", "error", "Could not find that RFI/Submittal in the project cache."); return; }
  openExternalUrl(buildCaReviewSeatUrl(kind, record));
  void markCaReviewRequested(kind, id).then(() => {
    try { renderCaAiReviewPanel(kind, id); } catch (e) {}
    try { refreshLoggedArtifactChips(); } catch (e) {}
    startCaWaitPoll(kind, id);
  });
}
// While the response / review view shows an item that is waiting on Claude,
// look every 20 s and swap the panel in when the review lands.
let _caWaitTimer = null;
function startCaWaitPoll(kind, id) {
  if (_caWaitTimer) { clearInterval(_caWaitTimer); _caWaitTimer = null; }
  const rec = _caFindRecord(kind, id);
  if (!rec || !caAiWaiting(rec)) return;
  const active = () => kind === "rfi" ? _activeResponseRfiId === id : _activeReviewSubId === id;
  _caWaitTimer = setInterval(async () => {
    if (!active()) { clearInterval(_caWaitTimer); _caWaitTimer = null; return; }
    const fresh = await refreshCaRecordFromCloud(kind, id);
    if (fresh && caAiState(fresh).state === "ready") {
      clearInterval(_caWaitTimer); _caWaitTimer = null;
      renderCaAiReviewPanel(kind, id);
      setStatus(kind === "rfi" ? "rfiResponseStatusMsg" : "subReviewStatusMsg", "success", "🤖 Claude review ready — see the panel above.");
    }
  }, 20000);
}
function _caFindRecord(kind, id) { return ((selectedProject || {})[_caListKey(kind)] || []).find(x => x.id === id) || null; }
function _caPanelEl(kind) { return document.getElementById(kind === "rfi" ? "rfiAiReviewPanel" : "subAiReviewPanel"); }
function _caStatusElId(kind) { return kind === "rfi" ? "rfiResponseStatusMsg" : "subReviewStatusMsg"; }
function _caRespEl(kind) { return document.getElementById(kind === "rfi" ? "rfiResponseText" : "subReviewComments"); }
function _caWhyInputId(kind) { return kind === "rfi" ? "caAiWhyRfi" : "caAiWhySub"; }

// Feedback loop (pms_ca_review_feedback): record the suggested vs the final
// text, the stamps, and the reviewer's optional one-line "why", so the review
// skill can read what gets edited (search_review_feedback). Same RPC and body
// shape as the PMS modal. Fire-and-forget: never blocks or fails the save.
// Dedup via signature so a dismiss followed by a submit (or a re-submit of the
// same text) doesn't write the same row twice from this pane.
let _caFeedbackSig = "";
function recordCaReviewFeedback(kind, record, outcome, finalText, finalStamp, why) {
  const ai = record?.aiReview;
  if (!ai || !ai.suggestedResponse || !selectedProject) return;
  const isRFI = kind === "rfi";
  const body = {
    p_project: selectedProject.projectNumber || selectedProject.name || "",
    p_project_name: selectedProject.name || null,
    p_item_type: isRFI ? "rfi" : "submittal",
    p_item_number: String(record.number || ""),
    p_item_subject: (isRFI ? record.title : record.description) || null,
    p_discipline: record.discipline || null,
    p_ai_at: ai.at ? String(ai.at) : "",
    p_ai_by: ai.by || null,
    p_suggested_response: ai.suggestedResponse,
    p_final_response: finalText || "",
    p_suggested_stamp: isRFI ? null : (ai.suggestedStamp || null),
    p_final_stamp: isRFI ? null : (finalStamp || null),
    p_outcome: outcome,
    p_why: String(why || "").trim() || null,
  };
  if (!body.p_project || !body.p_item_number) return;
  const sig = JSON.stringify([record.id, outcome, body.p_final_response, body.p_final_stamp, body.p_why]);
  if (sig === _caFeedbackSig) return;
  _caFeedbackSig = sig;
  fetchWithRetry(SUPABASE_URL + "/rest/v1/rpc/pms_ca_review_feedback_record", {
    method: "POST", headers: SB_HEADERS, body: JSON.stringify(body),
  }, { label: "sb caReviewFeedback", maxAttempts: 2 })
    .catch(e => console.warn("[aiReview feedback] not recorded:", e && e.message));
}

// Re-fetch the project's RFI/submittal lists from the cloud and merge them
// into the local cache, so a review Claude saved AFTER the pane loaded shows
// up. Returns the fresh record (or null). Best-effort: errors just keep the
// cached copy.
async function refreshCaRecordFromCloud(kind, id) {
  if (!selectedProject) return null;
  try {
    const fresh = await fetchFreshProjectV2(selectedProject.id);
    if (!fresh || !fresh.project) return null;
    selectedProject = {
      ...selectedProject,
      rfis: fresh.project.rfis || [],
      submittals: fresh.project.submittals || [],
    };
    allProjects = allProjects.map(p => p.id === selectedProject.id ? selectedProject : p);
    return _caFindRecord(kind, id);
  } catch (e) {
    console.warn("[aiReview refresh]", e.message);
    return null;
  }
}

// Dismiss = clear the aiReview block off the record (cloud save), after the
// same confirm the PMS uses, recording "dismissed" feedback first. QA Reviews
// rows the review already created are untouched (same as the PMS).
async function dismissCaAiReview(kind, id) {
  const record = _caFindRecord(kind, id);
  if (!record || !record.aiReview) return;
  if (!window.confirm("Dismiss Claude's review? The suggested response, internal notes, and red flags on this record will be cleared. Any red flags already tracked in QA Reviews stay there.")) return;
  const respEl = _caRespEl(kind);
  const stampVal = kind === "sub" ? (document.getElementById("subReviewStamp")?.value || null) : null;
  recordCaReviewFeedback(kind, record, "dismissed", respEl ? respEl.value : "", stampVal,
    document.getElementById(_caWhyInputId(kind))?.value);
  try {
    const key = _caListKey(kind);
    await applyLocalChangeAndSave(selectedProject.id, fresh => ({
      ...fresh,
      [key]: (fresh[key] || []).map(x => {
        if (x.id !== id) return x;
        const { aiReview, ...rest } = x;
        return rest;
      }),
    }));
    renderCaAiReviewPanel(kind, id);
  } catch (e) {
    setStatus(_caStatusElId(kind), "error", "Could not dismiss the review: " + e.message);
  }
}

// Append-accept into the response/comments field. Idempotent: if the field
// already contains the suggestion, do nothing — a double-click can't paste
// the same paragraph twice (same guard as the PMS).
function acceptCaAiResponse(kind, id) {
  const record = _caFindRecord(kind, id);
  const suggestion = (record?.aiReview?.suggestedResponse || "").trim();
  const el = _caRespEl(kind);
  if (!suggestion || !el) return;
  const cur = el.value.trim();
  if (cur.includes(suggestion)) return;
  el.value = cur ? cur + "\n\n" + suggestion : suggestion;
  renderCaAiReviewPanel(kind, id); // flips the button to "Added"
}

function acceptCaAiStamp(id) {
  const record = _caFindRecord("sub", id);
  const stamp = record?.aiReview?.suggestedStamp;
  const sel = document.getElementById("subReviewStamp");
  if (!stamp || !sel) return;
  if (![...sel.options].some(o => o.value === stamp)) return; // unknown stamp — leave the human's choice alone
  sel.value = stamp;
  renderCaAiReviewPanel("sub", id);
}

// Render the panel into the view's container. Two states:
//  - no aiReview on the record → compact prompt with Send to Claude + a
//    "check again" refresh (covers "I just sent it, is the review back?").
//  - aiReview present → the PMS modal's panel, add-in sized: meta header,
//    marked selection (subs), red flags, suggested response/stamp with
//    accept buttons, internal notes (display-only here — the add-in's forms
//    have no internal-notes field), optional "what changed & why" input,
//    Dismiss + Re-review.
function renderCaAiReviewPanel(kind, id) {
  const esc0 = escHtml;
  const panel = _caPanelEl(kind);
  if (!panel) return;
  const record = _caFindRecord(kind, id);
  // Accept-button clicks re-render the panel — carry the optional "why" text
  // across so it isn't wiped mid-thought.
  const prevWhy = document.getElementById(_caWhyInputId(kind))?.value || "";
  panel.innerHTML = "";
  if (!record) return;
  const ai = record.aiReview || null;
  const isRFI = kind === "rfi";

  const wrap = document.createElement("div");
  wrap.style.cssText = "border:1px solid " + (ai ? "#4f8ff0" : "var(--border-strong,#475569)") +
    ";border-radius:8px;padding:10px 12px;margin-bottom:12px;font-size:12px;color:var(--text,#e2e8f0);";

  if (!ai) {
    const st = caAiState(record);
    const waiting = caAiWaiting(record);
    if (waiting) wrap.style.borderColor = st.state === "reviewing" ? "#4f8ff0" : "#d4a72c";
    const ago = esc0(caAgoLabel(st.mins));
    const lead = st.state === "reviewing"
      ? `🤖 Claude is reviewing — started ${ago}. It usually takes a few minutes; this panel updates on its own when the review lands.`
      : st.state === "stalled"
        ? `⏳ Claude started this review ${ago} and has not finished. The chat probably stalled: type "continue" in that Claude tab, or re-send.`
      : st.state === "notstarted"
        ? `⏳ Sent to Claude ${ago} and Claude has not started it. Usually the Claude tab was closed before the request was sent: press Enter in that tab, or re-send.`
      : st.state === "waiting"
        ? `⏳ Sent to Claude${st.by ? " by " + esc0(st.by) : ""} ${ago}. Waiting for Claude to pick it up — this panel updates on its own.`
        : `🤖 No Claude review on this ${isRFI ? "RFI" : "submittal"} yet.`;
    wrap.innerHTML =
      `<div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">` +
      `<span style="color:var(--text-soft,#94a3b8);flex:1 1 200px;">${lead}</span>` +
      `<button data-ca="send" style="background:#374151;color:#fff;border:none;border-radius:6px;padding:4px 10px;font-size:11px;font-weight:600;cursor:pointer;">${waiting ? "Re-send" : "Send to Claude for review"}</button>` +
      `<button data-ca="check" style="background:none;color:var(--primary,#60a5fa);border:1px solid var(--border-strong,#475569);border-radius:6px;padding:4px 10px;font-size:11px;font-weight:600;cursor:pointer;">⟳ Check for review</button>` +
      `<span data-ca-note style="color:var(--text-soft,#94a3b8);font-size:11px;"></span>` +
      `</div>`;
    wrap.querySelector('[data-ca="send"]').onclick = () => sendCaReview(kind, id);
    wrap.querySelector('[data-ca="check"]').onclick = async (ev) => {
      const btn = ev.currentTarget; btn.disabled = true; btn.textContent = "⏳ Checking…";
      const fresh = await refreshCaRecordFromCloud(kind, id);
      if (fresh?.aiReview) { renderCaAiReviewPanel(kind, id); return; }
      btn.disabled = false; btn.textContent = "⟳ Check for review";
      const note = wrap.querySelector("[data-ca-note]");
      if (note) note.textContent = "No review yet — Claude may still be working. Check again in a minute.";
    };
    panel.appendChild(wrap);
    return;
  }

  const esc = escHtml;
  const meta = [ai.by ? "by " + ai.by : "", ai.at ? String(ai.at).slice(0, 10) : ""].filter(Boolean).join(" · ");
  const aiLinks = Array.isArray(ai.docLinks) ? ai.docLinks.filter(l => l && /^https:\/\//i.test(l.url)) : [];
  const setLink = (aiLinks.find(l => l.kind === "set") || {}).url || null;
  const setHtml = ai.reviewedAgainstSet
    ? (setLink ? ` · vs <a href="${esc(setLink)}" target="_blank" rel="noreferrer" style="color:var(--primary,#60a5fa);">${esc(ai.reviewedAgainstSet)}</a>` : " · vs " + esc(ai.reviewedAgainstSet))
    : "";

  let h = `<div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:4px;">` +
    `<span style="font-weight:700;font-size:13px;">🤖 Claude review</span>` +
    `<span style="font-size:10.5px;color:var(--text-soft,#94a3b8);">${esc(meta)}${setHtml}</span>` +
    `<span style="flex:1"></span>` +
    (ai.ledgerReviewId ? `<span style="font-size:10.5px;color:#34d399;">Tracked in QA Reviews</span>` : "") +
    `<button data-ca="rereview" style="background:none;color:var(--primary,#60a5fa);border:1px solid var(--border-strong,#475569);border-radius:6px;padding:3px 8px;font-size:10.5px;font-weight:600;cursor:pointer;">Re-review</button>` +
    `<button data-ca="dismiss" style="background:none;color:var(--text-soft,#94a3b8);border:1px solid var(--border-strong,#475569);border-radius:6px;padding:3px 8px;font-size:10.5px;font-weight:600;cursor:pointer;">Dismiss</button>` +
    `</div>` +
    `<div style="font-size:11px;color:var(--text-soft,#94a3b8);margin-bottom:10px;">Suggestions for your sign-off — accepting copies text into the fields below; nothing was sent, stamped, or returned.</div>`;

  // Claude's questions for the reviewer, first: the reviewer does not read
  // the chat, so they are saved on the review (aiReview.reviewerQuestions).
  const reviewerQs = (Array.isArray(ai.reviewerQuestions) ? ai.reviewerQuestions : []).map(q => String(q || "").trim()).filter(Boolean);
  if (reviewerQs.length) {
    h += `<div data-ca="questions" style="margin-bottom:10px;border:1px solid #d4a72c;border-left:4px solid #d4a72c;border-radius:6px;padding:8px 10px;">` +
      `<div style="font-size:10.5px;font-weight:700;text-transform:uppercase;letter-spacing:.05em;color:#d4a72c;margin-bottom:4px;">Questions for the reviewer — answer before this goes back</div>` +
      `<ol style="margin:0 0 0 18px;padding:0;line-height:1.5;">${reviewerQs.map(q => `<li style="margin:0 0 4px;white-space:pre-wrap;">${esc(q)}</li>`).join("")}</ol></div>`;
  }

  if (!isRFI && ai.markedSelection) {
    const ms = ai.markedSelection;
    h += `<div style="margin-bottom:10px;border:1px solid ${ms.confirmed ? "var(--border-strong,#475569)" : "#d4a72c"};border-radius:6px;padding:8px 10px;">` +
      `<div style="font-size:10.5px;font-weight:700;text-transform:uppercase;letter-spacing:.05em;color:var(--text-soft,#94a3b8);margin-bottom:4px;">Marked selection on the cut sheet${ms.confirmed ? "" : " — needs your eyes"}</div>`;
    if (ms.confirmed) {
      h += `<div style="line-height:1.5;">${ms.product ? "<b>" + esc(ms.product) + ":</b> " : ""}${esc(ms.model || "(model not stated)")}` +
        (Array.isArray(ms.options) && ms.options.length ? `<div style="color:var(--text-soft,#94a3b8);margin-top:2px;">Options: ${esc(ms.options.join(", "))}</div>` : "") +
        (ms.markType || ms.location ? `<div style="font-size:10.5px;color:var(--text-soft,#94a3b8);margin-top:3px;">${esc([ms.markType && ms.markType + " mark", ms.location].filter(Boolean).join(" · "))}</div>` : "") +
        (ms.note ? `<div style="font-size:10.5px;color:var(--text-soft,#94a3b8);margin-top:3px;">${esc(ms.note)}</div>` : "") +
        `</div>`;
    } else {
      h += `<div style="color:#d4a72c;line-height:1.5;">${esc(ms.note || "No single selection could be confirmed from the cut sheet — verify what was submitted before returning.")}</div>`;
    }
    h += `</div>`;
  }

  if (Array.isArray(ai.redFlags) && ai.redFlags.length > 0) {
    h += `<div style="margin-bottom:10px;">` +
      `<div style="font-size:10.5px;font-weight:700;text-transform:uppercase;letter-spacing:.05em;color:var(--text-soft,#94a3b8);margin-bottom:6px;">Red flags — ${ai.redFlags.length}</div>` +
      ai.redFlags.map(f => {
        const sheetFor = (label) => {
          const t = String(label || "").toLowerCase();
          const hit = aiLinks.find(l => { const k = String(l.label || "").toLowerCase(); return k && (t === k || t.startsWith(k + " ")); });
          return hit ? hit.url : null;
        };
        const sheets = Array.isArray(f.sheets) ? f.sheets.map(sh => {
          const u = sheetFor(sh);
          return u ? `<a href="${esc(u)}" target="_blank" rel="noreferrer" style="color:var(--primary,#60a5fa);">${esc(sh)}</a>` : esc(sh);
        }).join(" · ") : "";
        return `<div style="border-left:3px solid ${CA_SEV_COLOR[f.severity] || "var(--border-strong,#475569)"};border-radius:4px;padding:6px 10px;margin-bottom:6px;">` +
          `<div style="font-size:10px;margin-bottom:2px;">` +
          (f.severity ? `<span style="font-weight:700;text-transform:uppercase;color:${CA_SEV_COLOR[f.severity] || "inherit"};">${esc(f.severity)}</span> ` : "") +
          sheets + `</div>` +
          `<div style="line-height:1.5;">${esc(f.title || "")}</div>` +
          (f.evidence ? `<div style="font-size:11px;color:var(--text-soft,#94a3b8);margin-top:3px;white-space:pre-wrap;">${esc(f.evidence)}</div>` : "") +
          (f.action ? `<div style="font-size:11px;color:var(--text-soft,#94a3b8);margin-top:3px;">Suggested: ${esc(f.action)}</div>` : "") +
          `</div>`;
      }).join("") +
      `</div>`;
  }

  if (ai.suggestedResponse) {
    const respEl = _caRespEl(kind);
    const applied = !!respEl && respEl.value.includes(ai.suggestedResponse.trim());
    h += `<div style="margin-bottom:10px;">` +
      `<div style="display:flex;align-items:center;gap:8px;margin-bottom:4px;flex-wrap:wrap;">` +
      `<span style="font-size:10.5px;font-weight:700;text-transform:uppercase;letter-spacing:.05em;color:var(--text-soft,#94a3b8);">Suggested ${isRFI ? "response" : "review comments"}</span>` +
      `<button data-ca="accept-resp" ${applied ? "disabled" : ""} style="background:${applied ? "none" : "var(--primary,#2563eb)"};color:${applied ? "var(--text-soft,#94a3b8)" : "#fff"};border:${applied ? "1px solid var(--border-strong,#475569)" : "none"};border-radius:6px;padding:3px 10px;font-size:10.5px;font-weight:600;cursor:${applied ? "default" : "pointer"};">${applied ? "Added" : "Copy into " + (isRFI ? "Response" : "Comments")}</button>` +
      `</div>` +
      `<div style="line-height:1.5;white-space:pre-wrap;border:1px solid var(--border,#334155);border-radius:6px;padding:8px 10px;">${esc(ai.suggestedResponse)}</div>` +
      `</div>` +
      `<input id="${_caWhyInputId(kind)}" type="text" placeholder="What did you change and why? (optional — recorded on submit; the review skill reads it before the next draft)" style="width:100%;font-size:11px;margin-bottom:10px;" />`;
  }

  if (!isRFI && ai.suggestedStamp) {
    const sel = document.getElementById("subReviewStamp");
    const stampApplied = !!sel && sel.value === ai.suggestedStamp;
    h += `<div style="margin-bottom:10px;display:flex;align-items:center;gap:8px;flex-wrap:wrap;">` +
      `<span style="font-size:10.5px;font-weight:700;text-transform:uppercase;letter-spacing:.05em;color:var(--text-soft,#94a3b8);">Suggested stamp</span>` +
      `<span style="font-weight:700;">${esc(ai.suggestedStamp)}</span>` +
      `<button data-ca="accept-stamp" ${stampApplied ? "disabled" : ""} style="background:none;color:${stampApplied ? "var(--text-soft,#94a3b8)" : "var(--primary,#60a5fa)"};border:1px solid var(--border-strong,#475569);border-radius:6px;padding:3px 10px;font-size:10.5px;font-weight:600;cursor:${stampApplied ? "default" : "pointer"};">${stampApplied ? "Applied" : "Use this stamp"}</button>` +
      `</div>`;
  }

  if (ai.internalNotes) {
    h += `<div style="margin-bottom:4px;">` +
      `<div style="font-size:10.5px;font-weight:700;text-transform:uppercase;letter-spacing:.05em;color:var(--text-soft,#94a3b8);margin-bottom:4px;">Internal notes — verify before returning (never included in the return email)</div>` +
      `<div style="font-size:11.5px;line-height:1.5;white-space:pre-wrap;color:var(--text-soft,#94a3b8);border:1px solid var(--border,#334155);border-radius:6px;padding:8px 10px;">${esc(ai.internalNotes)}</div>` +
      `</div>`;
  }

  if (aiLinks.length) {
    h += `<div style="font-size:11px;margin-top:6px;"><span style="font-weight:700;text-transform:uppercase;letter-spacing:.05em;color:var(--text-soft,#94a3b8);">References</span> ` +
      aiLinks.map(l => `<a href="${esc(l.url)}" target="_blank" rel="noreferrer" style="color:var(--primary,#60a5fa);margin-left:8px;text-decoration:none;">${esc((l.kind === "spec" ? "Spec " : "") + (l.label || "link"))} ↗</a>`).join(" ") +
      `</div>`;
  }
  if (ai.coverage) h += `<div style="font-size:10.5px;color:var(--text-soft,#94a3b8);font-style:italic;margin-top:4px;">Coverage: ${esc(ai.coverage)}</div>`;

  wrap.innerHTML = h;
  const whyEl = wrap.querySelector("#" + _caWhyInputId(kind));
  if (whyEl && prevWhy) whyEl.value = prevWhy;
  const on = (selAttr, fn) => { const b = wrap.querySelector(`[data-ca="${selAttr}"]`); if (b) b.onclick = fn; };
  on("rereview", () => sendCaReview(kind, record.id));
  on("dismiss", () => { void dismissCaAiReview(kind, id); });
  on("accept-resp", () => acceptCaAiResponse(kind, id));
  on("accept-stamp", () => acceptCaAiStamp(id));
  panel.appendChild(wrap);
}

// After the submit flows save the final response/review, record how the
// suggestion fared (accepted / edited / replaced) plus the optional "why".
function _recordCaOutcomeOnSubmit(kind, record, finalText, finalStamp) {
  try {
    const ai = record?.aiReview;
    if (!ai?.suggestedResponse || !String(finalText || "").trim()) return;
    recordCaReviewFeedback(kind, record,
      classifyAiReviewOutcome(ai.suggestedResponse, finalText),
      finalText, finalStamp,
      document.getElementById(_caWhyInputId(kind))?.value);
  } catch (e) { console.warn("[aiReview feedback]", e.message); }
}

// ── "Answer ready - hand to CA" ──────────────────────────────────────────────
// The engineer's answer is final but someone in CA issues it. Saves the text
// (and stamp) and sets answerReady {at, by} on the item, the same field the
// PMS item window and the Tracker set. Status and dates do not change, no
// DOCX is made and no draft opens. The database emails the CA group when the
// field appears (setty-pms migration 20261223100000); the pane sends nothing.
function caAnswerReadyPatch(kind, item, text, stamp, who, nowIso) {
  const isRFI = kind === "rfi";
  if (!item) return { error: (isRFI ? "RFI" : "Submittal") + " not found. Refresh and try again." };
  const open = isRFI ? RFI_OPEN_STATUSES.has(item.status || "Open") : SUB_OPEN_STATUSES.has(item.status || "Received");
  if (!open) return { error: "This item is already " + (item.status || "closed") + ", so there is nothing to hand over." };
  const body = String(text || "").trim();
  if (isRFI && !body) return { error: "Enter the response text first." };
  if (!isRFI && !body && !(stamp && stamp !== "\u2014")) return { error: "Pick a stamp or enter review comments first." };
  const answerReady = { at: nowIso, by: who || "(unknown)" };
  return { patch: isRFI ? { response: body, answerReady } : { stamp: stamp || "\u2014", comments: body, answerReady } };
}
// The line under the button: who handed it over, while the item is still open.
function caAnswerReadyNote(kind, item) {
  const ar = item && item.answerReady;
  if (!ar || !ar.at) return "";
  const open = kind === "rfi" ? RFI_OPEN_STATUSES.has(item.status || "Open") : SUB_OPEN_STATUSES.has(item.status || "Received");
  if (!open) return "";
  const mins = Math.max(0, Math.round((Date.now() - (Date.parse(ar.at) || Date.now())) / 60000));
  return "\u2713 Ready to issue: handed to CA by " + (ar.by || "the engineer") + " " + caAgoLabel(mins) + ".";
}
function renderCaAnswerReadyNote(kind, item) {
  const el = document.getElementById(kind === "rfi" ? "rfiAnswerReadyNote" : "subAnswerReadyNote");
  if (el) el.textContent = caAnswerReadyNote(kind, item);
}
async function handCaAnswerToCa(kind) {
  const isRFI = kind === "rfi";
  const statusEl = _caStatusElId(kind);
  const id = isRFI ? _activeResponseRfiId : _activeReviewSubId;
  const key = _caListKey(kind);
  const item = (selectedProject?.[key] || []).find(x => x.id === id);
  const text = _caRespEl(kind)?.value || "";
  const stamp = isRFI ? "" : (document.getElementById("subReviewStamp")?.value || "");
  const made = caAnswerReadyPatch(kind, item, text, stamp, caWhoName(), new Date().toISOString());
  if (made.error) { setStatus(statusEl, "error", made.error); return; }
  const btn = document.getElementById(isRFI ? "rfiAnswerReadyBtn" : "subAnswerReadyBtn");
  if (btn) btn.disabled = true;
  setStatus(statusEl, "", "\u23F3 Saving\u2026");
  try {
    await applyLocalChangeAndSave(selectedProject.id, fresh => ({
      ...fresh,
      [key]: (fresh[key] || []).map(x => x.id === id ? { ...x, ...made.patch } : x),
    }));
    const rec = _caFindRecord(kind, id); if (rec) Object.assign(rec, made.patch);
    renderCaAnswerReadyNote(kind, { ...item, ...made.patch });
    setStatus(statusEl, "success", "\u2713 " + (item.number || "Item") + " saved and handed to CA. The CA group (settyca@setty.com) gets an email. Nothing was sent to the contractor.");
  } catch (e) {
    setStatus(statusEl, "error", "Not saved: " + humanizeError(e));
  } finally {
    if (btn) btn.disabled = false;
  }
}

function openRfiResponseView(rfiId) {
  const rfi = (selectedProject?.rfis || []).find(r => r.id === rfiId);
  if (!rfi) { setStatus("rfiResponseStatusMsg", "error", "RFI not found."); return; }
  _activeResponseRfiId = rfiId;
  // Pre-fill the header chip + form defaults
  document.getElementById("rfiResponseHeader").textContent =
    `${rfi.number}${rfi.title ? " — " + rfi.title : ""}`;
  renderItemLinks("rfi", rfi, selectedProject);
  document.getElementById("rfiResponseText").value = rfi.response || "";
  document.getElementById("rfiResponseDate").value = new Date().toISOString().slice(0, 10);
  document.getElementById("rfiResponseStatus").value = "Responded";
  // Who the draft will open to, shown before the click: the contractor who
  // sent it (or the routed sub), plus the project's distribution list on
  // prime jobs. Editable.
  fillResponseRecipients("rfi", rfi, selectedProject);
  renderCaAnswerReadyNote("rfi", rfi);
  openCaPdfPanel("rfi", rfi);
  { const sel = document.getElementById("rfiPendingSub");
    const subs = (selectedProject?.subconsultants || []).filter(s => s && s.id);
    sel.innerHTML = '<option value="">— choose —</option>' + subs.map(s => `<option value="${escHtml(s.id)}">${escHtml(s.firm || s.name || "")}${s.contact ? " · " + escHtml(s.contact) : ""}</option>`).join("");
    if (rfi.subAssigned) sel.value = rfi.subAssigned;
    document.getElementById("rfiPendingSubWrap").style.display = "none"; }
  setStatus("rfiResponseStatusMsg", "", "");
  // Claude review panel: render from cache instantly, then re-fetch from the
  // cloud so a review saved after the pane loaded appears without a reopen.
  // Blank any leftover "why" text from a previously-opened item first — the
  // re-render carry-over below is per-item, not per-session.
  { const w = document.getElementById(_caWhyInputId("rfi")); if (w) w.value = ""; }
  renderCaAiReviewPanel("rfi", rfiId);
  void refreshCaRecordFromCloud("rfi", rfiId).then(() => {
    if (_activeResponseRfiId === rfiId) { renderCaAiReviewPanel("rfi", rfiId); startCaWaitPoll("rfi", rfiId); }
  });
  showView("rfiResponseView");
}

// ── LOG RESPONSE / LOG REVIEW AS ONE PDF ─────────────────────────────────────
// The rules are in caReturnPdf.js; this is the pane's side of it: the panel
// where the person ticks what goes behind the cover page, and the Office and
// Graph calls that fetch those files. kind "rfi" | "sub".
const _caPdf = { rfi: null, sub: null };
const CA_PDF_EL = { rfi: "rfiPdfPanel", sub: "subPdfPanel" };

// Why a PDF cannot be made here, or "" when it can.
function caPdfUnavailable(project) {
  if (!window.CaReturnPdf || !window.PortalReturnDoc || !window.ResponsePdf) return "Part of the pane did not load, so no PDF can be made. Close the pane and open it again.";
  if (!project?.projectFolderUrl) return "This project has no SharePoint folder, so no PDF can be made. Create the folder in the PMS first.";
  return "";
}

// The files attached to the email that is open now, read only when ticked. The
// item is captured, so a later click on another email cannot swap the file.
function caPdfEmailFiles() {
  const item = emailItem;
  if (!item || isComposeMode() || !Array.isArray(item.attachments)) return [];
  return item.attachments
    .filter(a => a.attachmentType === Office.MailboxEnums.AttachmentType.File && !a.isInline && !isWordPlaceholderName(a.name))
    .map(a => ({
      key: "mail:" + a.id, name: a.name, size: a.size, where: "This email",
      bytes: () => new Promise((resolve, reject) => {
        if (!item.getAttachmentContentAsync) { reject(new Error("This Outlook cannot read attachments. Save " + a.name + " and add it from your computer.")); return; }
        item.getAttachmentContentAsync(a.id, res => {
          if (res.status !== Office.AsyncResultStatus.Succeeded || res.value.format !== Office.MailboxEnums.AttachmentContentFormat.Base64) {
            reject(new Error("Outlook could not read " + a.name + ". Open the email it is attached to and try again."));
            return;
          }
          resolve(toBytesFromBase64(res.value.content));
        });
      }),
    }));
}

// The files in the item's SharePoint folder and one level of subfolders (IN and
// the dated folders inside it, two levels).
async function caPdfSpFiles(project, record) {
  if (!record?.spFolderUrl) return [];
  const { driveId, libraryUrl } = await resolveSpIdsFor(project);
  const root = spDrivePath(record.spFolderUrl, libraryUrl);
  if (!root) return [];
  const found = [];
  const walk = async (path, label, depth) => {
    const data = await graphFetch("GET", "/drives/" + driveId + "/root:/" + encodeDrivePath(path) + ":/children?$select=id,name,size,file,folder&$top=200");
    for (const k of data?.value || []) {
      if (k.file) found.push({
        key: "sp:" + k.id, name: k.name, size: k.size, where: label,
        bytes: async () => {
          const res = await fetch("https://graph.microsoft.com/v1.0/drives/" + driveId + "/items/" + k.id + "/content", { headers: { Authorization: "Bearer " + await getToken() } });
          if (!res.ok) throw new Error(k.name + " could not be opened from SharePoint (" + res.status + ").");
          return new Uint8Array(await res.arrayBuffer());
        },
      });
      else if (k.folder && depth < 2 && found.length < 60) await walk(path + "/" + k.name, label + " / " + k.name, depth + 1);
    }
  };
  await walk(root, "SharePoint", 0);
  return found;
}

function caPdfStampKey() { return "pmsReviewStamp:" + (selectedProject?.id || ""); }
// Shared with the PMS page (same web origin): one remembered place per project.
function caPdfStampSaved() {
  try {
    const v = JSON.parse(localStorage.getItem(caPdfStampKey()) || "null");
    if (v && typeof v === "object") return { on: v.on !== false, page: Math.max(1, Math.floor(Number(v.page) || 2)), place: String(v.place || "lower-right") };
  } catch { /* start from the default */ }
  return { on: true, page: 2, place: "lower-right" };
}

function openCaPdfPanel(kind, record) {
  const el = document.getElementById(CA_PDF_EL[kind]);
  if (!el) return;
  const project = selectedProject;
  const why = caPdfUnavailable(project);
  const st = { id: record.id, on: !why, files: caPdfEmailFiles(), picked: [], loading: !why, note: why, stamp: caPdfStampSaved() };
  _caPdf[kind] = st;
  renderCaPdfPanel(kind);
  if (why) return;
  caPdfSpFiles(project, record)
    .then(list => { st.files = window.CaReturnPdf.choices(st.files, list, window.ResponsePdf.isOwnReturnName); })
    .catch(e => { st.note = "Could not list the SharePoint folder: " + humanizeError(e); })
    .finally(() => { st.loading = false; if (_caPdf[kind] === st) renderCaPdfPanel(kind); });
}

function renderCaPdfPanel(kind) {
  const el = document.getElementById(CA_PDF_EL[kind]);
  const st = _caPdf[kind];
  if (!el || !st) return;
  const usable = !caPdfUnavailable(selectedProject);
  const rows = st.files.map((f, i) => {
    const at = st.picked.indexOf(f.key);
    const ok = !!(window.CaReturnPdf && window.CaReturnPdf.fileKind(f.name));
    return `<label class="pdf-file"><input type="checkbox" data-i="${i}"${at >= 0 ? " checked" : ""}${ok ? "" : " disabled"}>
      <b>${at >= 0 ? at + 1 : ""}</b><span>${escHtml(f.name)} <span class="hint">${escHtml(f.where)}${ok ? "" : " · not a PDF or Word file"}</span></span></label>`;
  }).join("");
  const stamp = kind === "sub" && st.picked.length ? `
    <label class="pdf-file"><input type="checkbox" data-stamp="on"${st.stamp.on ? " checked" : ""}><span>Add the Setty review stamp</span></label>
    ${st.stamp.on ? `<div class="pdf-stamp">on page <input type="number" min="1" data-stamp="page" value="${st.stamp.page}"> behind the cover,
      <select data-stamp="place">${(window.ResponsePdf?.STAMP_PLACES || []).map(p => `<option value="${p}"${p === st.stamp.place ? " selected" : ""}>${escHtml(window.ResponsePdf.STAMP_PLACE_LABELS[p])}</option>`).join("")}</select></div>` : ""}` : "";
  el.innerHTML = `
    <label class="pdf-file"><input type="checkbox" data-pdf="on"${st.on ? " checked" : ""}${usable ? "" : " disabled"}><span><b>Make one PDF and attach it to the draft</b></span></label>
    ${st.on ? `
      <div class="btn-caption">Setty's form is the cover page. Tick what goes behind it, in the order you want.</div>
      ${rows || (st.loading ? "" : `<div class="btn-caption">No files on this email or in the item's SharePoint folder.</div>`)}
      ${st.loading ? `<div class="btn-caption">⏳ Looking in SharePoint…</div>` : ""}
      <div class="btn-caption">From your computer: <input type="file" data-local="1" accept=".pdf,.doc,.docx" multiple></div>
      ${stamp}` : ""}
    ${st.note ? `<div class="btn-caption">${escHtml(st.note)}</div>` : ""}`;
  el.onchange = ev => {
    const t = ev.target;
    if (t.dataset.pdf) st.on = t.checked;
    else if (t.dataset.local) {
      for (const file of t.files || []) {
        const key = "local:" + file.name + ":" + file.size;
        if (st.files.some(f => f.key === key)) continue;
        st.files.push({ key, name: file.name, size: file.size, where: "Your computer", bytes: async () => new Uint8Array(await file.arrayBuffer()) });
        if (window.CaReturnPdf.fileKind(file.name)) st.picked.push(key);
      }
    } else if (t.dataset.stamp) {
      if (t.dataset.stamp === "on") st.stamp.on = t.checked;
      else if (t.dataset.stamp === "page") st.stamp.page = Math.max(1, Math.floor(Number(t.value) || 1));
      else st.stamp.place = t.value;
      try { localStorage.setItem(caPdfStampKey(), JSON.stringify(st.stamp)); } catch { /* not remembered */ }
    } else if (t.dataset.i !== undefined) {
      const key = st.files[Number(t.dataset.i)].key;
      st.picked = st.picked.filter(k => k !== key).concat(t.checked ? [key] : []);
    }
    renderCaPdfPanel(kind);
  };
}

let _caPdfLibPromise = null;
function caPdfLib() {
  if (window.PDFLib?.PDFDocument) return Promise.resolve(window.PDFLib);
  if (!_caPdfLibPromise) {
    _caPdfLibPromise = new Promise((resolve, reject) => {
      const el = document.createElement("script");
      el.src = window.ResponsePdf.PDF_LIB_URL; el.integrity = window.ResponsePdf.PDF_LIB_INTEGRITY; el.crossOrigin = "anonymous";
      el.onload = () => window.PDFLib?.PDFDocument ? resolve(window.PDFLib) : reject(new Error("The PDF library loaded but did not start."));
      el.onerror = () => { _caPdfLibPromise = null; el.remove(); reject(new Error("The PDF library could not be downloaded. Try again.")); };
      document.head.appendChild(el);
    });
  }
  return _caPdfLibPromise;
}

let _caLogo = null;
async function caPdfLogo() {
  if (_caLogo) return _caLogo;
  try {
    const res = await fetch("https://smartias.github.io/setty-pms/setty-logo.png");
    if (res.ok) _caLogo = new Uint8Array(await res.arrayBuffer());
  } catch { /* the form prints the name in red instead */ }
  return _caLogo;
}

// What this press of the button makes: null = no PDF (the box is unticked, or
// the question is going to a sub), else the picks and the stamp.
function caPdfChoice(kind, id, forSub) {
  const st = _caPdf[kind];
  if (!st || st.id !== id || !st.on || forSub) return null;
  const picks = st.picked.map(k => st.files.find(f => f.key === k)).filter(Boolean)
    .map(f => ({ name: f.name, kind: window.CaReturnPdf.fileKind(f.name), bytes: f.bytes }));
  return { picks, stamp: kind === "sub" && st.stamp.on && picks.length ? { page: st.stamp.page, place: st.stamp.place } : null };
}

async function caBuildReturnPdf(kind, item, project, date, choice, driveId, outPath, statusId) {
  const staff = await ensureStaffDirectory();
  const made = await window.CaReturnPdf.build({
    D: window.PortalReturnDoc, R: window.ResponsePdf, pdfLib: caPdfLib, logo: caPdfLogo,
    fetch: (url, init) => fetchWithRetry(url, init, { label: "graph return pdf", timeoutMs: 300000 }),
    getToken, encodePath: encodeDrivePath,
    status: msg => setStatus(statusId, "info", "⏳ " + msg),
    report: (e, what) => window.settyReportError?.(e, what),
  }, {
    type: kind === "rfi" ? "rfi" : "submittal", item, project, date, me: myStaffIdentity(), staff,
    driveId, outPath, picks: choice.picks, stamp: choice.stamp,
  });
  made.driveId = driveId;
  // Outlook fetches the attachment itself, from SharePoint's short-lived link.
  if (made.size <= window.CaReturnPdf.ATTACH_MAX_BYTES) {
    try {
      const meta = await graphFetch("GET", "/drives/" + driveId + "/items/" + made.itemId + "?$select=id,@microsoft.graph.downloadUrl");
      made.downloadUrl = meta?.["@microsoft.graph.downloadUrl"] || "";
    } catch (e) { console.warn("[return-pdf] no download link:", e.message); }
  }
  return made;
}

// The draft Outlook opens often arrives without the PDF: it only takes an
// attachment link of up to 2,048 characters, and SharePoint's download links
// run longer. So the PDF is remembered, and the pane in the draft shows a
// button that hands Outlook the file itself. Kept for a day, one at a time.
const CA_PDF_PENDING_KEY = "pmsPendingReturnPdf";
function caPendingPdfRead() {
  try {
    const p = JSON.parse(localStorage.getItem(CA_PDF_PENDING_KEY) || "null");
    return p && p.driveId && p.itemId && p.name && Date.now() - p.at < 24 * 3600 * 1000 ? p : null;
  } catch { return null; }
}
function caPendingPdfSave(pdf) {
  try { localStorage.setItem(CA_PDF_PENDING_KEY, JSON.stringify({ driveId: pdf.driveId, itemId: pdf.itemId, name: pdf.fileName, at: Date.now() })); }
  catch { /* the person attaches it from SharePoint instead */ }
}
function caPendingPdfClear() {
  try { localStorage.removeItem(CA_PDF_PENDING_KEY); } catch { /* it expires */ }
  const box = document.getElementById("returnPdfAttach");
  if (box) box.style.display = "none";
}

// The button, in a draft only. A draft that already carries the file does not
// get offered it again.
function renderPendingReturnPdf() {
  const box = document.getElementById("returnPdfAttach");
  if (!box) return;
  const pending = caPendingPdfRead();
  const item = Office.context.mailbox && Office.context.mailbox.item;
  if (!pending || !item || !isComposeMode()) { box.style.display = "none"; return; }
  const show = () => {
    document.getElementById("returnPdfAttachBtn").textContent = "📎 Attach " + pending.name;
    setStatus("returnPdfAttachStatus", "", "");
    box.style.display = "";
  };
  if (!item.getAttachmentsAsync) { show(); return; }
  item.getAttachmentsAsync(res => {
    const has = res && res.status === Office.AsyncResultStatus.Succeeded && (res.value || []).some(a => a.name === pending.name);
    if (has) box.style.display = "none"; else show();
  });
}

async function attachPendingReturnPdf() {
  const pending = caPendingPdfRead();
  // The draft being written NOW, captured before the awaits.
  const item = Office.context.mailbox && Office.context.mailbox.item;
  if (!pending || !item || !isComposeMode()) return;
  const btn = document.getElementById("returnPdfAttachBtn");
  if (btn) btn.disabled = true;
  setStatus("returnPdfAttachStatus", "info", "⏳ Attaching…");
  try {
    if (typeof item.addFileAttachmentFromBase64Async !== "function") throw new Error("this Outlook cannot attach it from the pane");
    const meta = await graphFetch("GET", "/drives/" + pending.driveId + "/items/" + pending.itemId + "?$select=id,@microsoft.graph.downloadUrl");
    const url = meta && meta["@microsoft.graph.downloadUrl"];
    if (!url) throw new Error("SharePoint gave no download link");
    const res = await fetch(url);   // pre-authenticated link: no Authorization header
    if (!res.ok) throw new Error("download HTTP " + res.status);
    const b64 = spAttachBase64(new Uint8Array(await res.arrayBuffer()));
    await spAttachOfficeCall(cb => item.addFileAttachmentFromBase64Async(b64, pending.name, { isInline: false }, cb));
    caPendingPdfClear();
    setStatus("actionStatus", "success", "✓ Attached " + pending.name + ". Open it and check it before you send.");
  } catch (e) {
    setStatus("returnPdfAttachStatus", "error", "Couldn't attach it: " + String((e && e.message) || e) + ". Use 📎 Attach from SharePoint, or drag it into the draft from the OUT folder.");
  } finally {
    if (btn) btn.disabled = false;
  }
}

// The draft, with the PDF on it when there is one. If Outlook refuses the
// attachment the draft still opens, and the status line says to attach it.
function caOpenReturnDraft(draft, pdf) {
  if (pdf) caPendingPdfSave(pdf);
  if (pdf?.downloadUrl && openComposeDraft({ ...draft, attachments: [{ type: "file", name: pdf.fileName, url: pdf.downloadUrl }] })) {
    return { opened: true, attached: true };
  }
  return { opened: openComposeDraft(draft), attached: false };
}

function caPdfDoneText(pdf, draft) {
  return " · " + pdf.fileName + " saved in /OUT" +
    (pdf.attached.length ? " with " + pdf.attached.length + " file" + (pdf.attached.length === 1 ? "" : "s") + " behind the cover" : " (cover page only)") +
    (draft.attached ? " · ✉️ Draft opened: check the PDF is attached and opens before you send"
      : " · ⚠ The PDF is not on the draft yet: open the Setty pane in the draft and press 📎 Attach");
}

// Submit the response: make the PDF (or the DOCX cover sheet), upload it to the RFI's /OUT folder,
// update the project record, and open a prefilled email back to the RFI sender.
// Status flips to whatever the user picked (default "Responded").
async function submitRfiResponse() {
  const rfiId = _activeResponseRfiId;
  if (!rfiId) { setStatus("rfiResponseStatusMsg", "error", "No RFI selected."); return; }
  const rfi = (selectedProject?.rfis || []).find(r => r.id === rfiId);
  if (!rfi) { setStatus("rfiResponseStatusMsg", "error", "RFI no longer in cache. Refresh and try again."); return; }

  // Synchronous DOM reads
  const responseText = (document.getElementById("rfiResponseText")?.value || "").trim();
  const dateResponded = (document.getElementById("rfiResponseDate")?.value || new Date().toISOString().slice(0, 10));
  const newStatus = (document.getElementById("rfiResponseStatus")?.value || "Responded");
  if (!responseText) {
    setStatus("rfiResponseStatusMsg", "error", "Enter the response text first.");
    return;
  }

  // Routing to a sub: the sub must be named so the PMS can show who holds the
  // ball and when their answer is due (subRouting, as the PMS modal writes it).
  const pendingSubId = newStatus === "Pending Sub Response" ? (document.getElementById("rfiPendingSub")?.value || "") : "";
  if (newStatus === "Pending Sub Response" && !pendingSubId) {
    setStatus("rfiResponseStatusMsg", "error", "Pick the subconsultant the question goes to.");
    return;
  }
  const toList = parseEmailList(document.getElementById("rfiResponseTo")?.value).map(e => ({ email: e, name: "" }));
  const ccList = parseEmailList(document.getElementById("rfiResponseCc")?.value).map(e => ({ email: e, name: "" }));
  const submitBtn = document.getElementById("submitRfiResponseBtn");
  const pdfChoice = caPdfChoice("rfi", rfi.id, !!pendingSubId);
  if (submitBtn) submitBtn.disabled = true;
  // Queue intent, heartbeat, audit row and error handling come from
  // withFilingScaffold. This isn't tied to the open email, so the audit row is
  // keyed to the RFI. The button is re-enabled however the scaffold exits.
  await withFilingScaffold({
    operation:     "rfi-response",
    statusElement: "rfiResponseStatusMsg",
    startMessage:  "⏳ Generating response…",
    msgId:         "milestone:rfi-response:" + rfi.id,
    emailSubject:  `${rfi.number} Response`,
  }, async () => {
    // 1. Build the DOCX cover sheet
    const docxBlob = pdfChoice ? null : await buildRfiResponseDocx({
      rfi, project: selectedProject, response: responseText, dateResponded, status: newStatus,
    });

    // 2. Resolve OUT folder path. If the RFI was filed with the new structure
    // its spFolderUrl points at the RFI root; if it predates the new structure
    // the folder will simply be flat — either way, OUT is created inside.
    let outFolderWebUrl = "";
    let docxUploaded = true; // false when the cover sheet PUT to /OUT failed
    let outFolderError = "";  // why the OUT folder could not be made, if so
    let inFolderWebUrl = "";
    let pdf = null;
    if (selectedProject?.projectFolderUrl) {
      const token = await getToken();
      const { driveId, libraryUrl: spLibUrl } = await resolveSpIdsFor(selectedProject);
      // ALWAYS construct the new-structure path for response OUT regardless of
      // where the RFI was originally filed. Legacy RFIs (logged before the
      // RFIs/<DiscCode>/RFI-NNN convention) keep their spFolderUrl pointing
      // at the old flat folder, but the response transmittal should land in
      // the canonical new path so the team can find it predictably. The new
      // discipline-coded path is created if it doesn't exist.
      const projFolderName = safeDecodeFolderUrl(selectedProject.projectFolderUrl.split("/").pop());
      const discCode = getDisciplineCode(rfi.discipline);
      const safeRfiNumber = (rfi.number || "RFI-???").replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-").trim().slice(0, 80);
      // A refused folder must not stop the response being logged: it is
      // reported as "did not reach SharePoint" and no link is kept.
      try {
        const outPath = await ensureSpFolderChain(driveId, token, projFolderName, ["RFIs", discCode, safeRfiNumber, "OUT"]);
        const rfiRootPath = outPath.slice(0, -"/OUT".length);
        // /IN is referenced for the email link, not created here — if no IN
        // folder exists yet (e.g. PMS-only filings), the chip link 404s, which
        // is the honest signal.
        const inPath = rfiRootPath + "/IN";

        if (pdfChoice) {
          pdf = await caBuildReturnPdf("rfi", { ...rfi, response: responseText }, selectedProject, dateResponded, pdfChoice, driveId, outPath, "rfiResponseStatusMsg");
        } else {
          // Upload the DOCX to OUT via the verified attachment path so it gets the
          // same integrity guarantees as everything else.
          const safeName = `${(rfi.number || "RFI").replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-")}_Response.docx`;
          const bytes = new Uint8Array(await docxBlob.arrayBuffer());
          docxUploaded = !!(await uploadAttachmentToSharePoint(
            driveId, token, outPath, safeName,
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            bytes
          ));
        }

        outFolderWebUrl = spLibUrl + "/" + outPath.split("/").map(encodeURIComponent).join("/");
        inFolderWebUrl  = spLibUrl + "/" + inPath.split("/").map(encodeURIComponent).join("/");
      } catch (e) {
        // Nothing is recorded yet. A return that was to carry files must not
        // be logged and drafted without them.
        if (pdfChoice) throw new Error("No PDF was made and nothing was logged. " + humanizeError(e) + " Try again, or untick \"Make one PDF\" to log without it.");
        console.warn("[out-folder] not filed:", e.message);
        outFolderError = humanizeError(e);
        docxUploaded = false;
      }
    }

    // 4. Update the RFI record in Supabase
    const today = new Date().toISOString().slice(0, 10);
    const subObj = pendingSubId ? (selectedProject.subconsultants || []).find(s => s.id === pendingSubId) : null;
    const routing = pendingSubId ? { subAssigned: pendingSubId, subRouting: { subId: pendingSubId, firm: (subObj && (subObj.firm || subObj.name)) || "", sentAt: today, dueDate: subDueDefault(rfi.dueDate, today), respondedAt: "" } } : {};
    await applyLocalChangeAndSave(selectedProject.id, fresh => ({
      ...fresh,
      rfis: (fresh.rfis || []).map(r => r.id === rfi.id ? {
        ...r,
        response: responseText,
        // Routed to a sub: nothing has gone back to the contractor yet, so no
        // responded date (it is set when the answer is actually issued).
        ...(newStatus === "Pending Sub Response" ? {} : { dateResponded }),
        status: newStatus,
        ...(pdf ? { responseDoc: { at: new Date().toISOString(), by: myStaffIdentity().name, fileName: pdf.fileName, fileUrl: pdf.fileUrl, attached: pdf.attached, ...(pdf.stampedOn ? { stampPage: pdf.stampedOn } : {}) } } : {}),
        ...routing,
        // Issued (or closed): the hand-off to CA is done. JSON drops the key.
        ...(RFI_OPEN_STATUSES.has(newStatus) ? {} : { answerReady: undefined }),
      } : r),
    }));
    // Claude-review feedback ledger: how the final response compares to the
    // suggestion (fire-and-forget; skipped when there is no aiReview).
    _recordCaOutcomeOnSubmit("rfi", rfi, responseText, null);

    // 5. Audit-log the response generation (written by the scaffold on return).
    // Re-using the filing log so PMS reconcile sees the OUT folder activity and
    // can verify the docx is there.
    const filingOutcome = {
      sp_folder_url: outFolderWebUrl || null,
      files:         docxUploaded ? [{ name: pdf ? pdf.fileName : `${rfi.number}_Response.docx`, verified: true, distributionKind: "save-sp" }] : [],
      status:        outFolderWebUrl && docxUploaded ? "success" : "partial",
      error:         !outFolderWebUrl ? (outFolderError || "RFI response logged without SharePoint upload") : (docxUploaded ? null : "Cover sheet DOCX did not upload to OUT"),
    };

    // 6. Open the draft to the recipients shown in the form (the user saw and
    // could edit them before clicking), with the distribution list in Cc.
    const subjectLine = pendingSubId
      ? `[${rfi.number}] For your input · ${selectedProject.projectNumber || ""} · ${rfi.title || ""}`.trim()
      : `${rfi.number} Response · ${selectedProject.projectNumber || ""} · ${rfi.title || ""}`.trim();
    const htmlBody = _buildRfiResponseEmailHtml({ rfi, project: selectedProject, response: responseText, dateResponded, outFolderUrl: pdf ? "" : outFolderWebUrl, inFolderUrl: pdf ? "" : inFolderWebUrl, status: newStatus })
    const draft = caOpenReturnDraft({ toList, ccList, subject: subjectLine, htmlBody }, pdf);

    setStatus("rfiResponseStatusMsg", "success",
      `✓ ${rfi.number} response logged (status: ${newStatus})` +
      (pdf ? caPdfDoneText(pdf, draft) : outFolderWebUrl ? (docxUploaded ? " · DOCX in /OUT" : " · ⚠ DOCX did not upload") : "") +
      (outFolderError ? " · ⚠ Not filed to SharePoint: " + outFolderError : "") +
      (!pdf && draft.opened ? " · ✉️ Draft opened" : ""));

    // Refresh the main view's chip so it reflects the new status (Responded).
    // Slight delay so the success message is visible before nav.
    setTimeout(() => {
      try { refreshLoggedArtifactChips(); } catch {}
    try { refreshLinkToTargetDropdown(); } catch {}
      showView("mainView");
      // This view is about to disappear, so a failed cover sheet is repeated
      // on the main view where it stays.
      if (pdf && !draft.attached) setStatus("actionStatus", "error", "⚠ " + rfi.number + " response is logged and " + pdf.fileName + " is saved, but it is not on the draft yet. Open the Setty pane in the draft and press 📎 Attach before you send.");
      if (outFolderWebUrl && !docxUploaded) setStatus("actionStatus", "error", "⚠ " + rfi.number + " response is logged, but the cover sheet did not upload to the OUT folder. The draft email links to that folder, so check the folder before you send it.");
    }, pdf ? 6000 : 1500);
    return filingOutcome;
  }).finally(() => {
    if (submitBtn) submitBtn.disabled = false;
  });
}

// Prefill the Send to / Cc boxes of a Log Response / Log Review view: the
// contractor who sent the item (or the routed sub) in To, the project's
// distribution list for that kind (caDistribution, kept in the PMS on prime
// jobs) in Cc, and a hint saying where the guess came from.
function fillResponseRecipients(kind, item, project) {
  const isRFI = kind === "rfi";
  const guess = isRFI ? _guessEmailForRfi(item, project) : _guessEmailForSub(item, project);
  const dist = caDistributionFor(project, isRFI ? "rfi" : "submittal", guess && guess.email ? [guess.email] : []);
  const toEl = document.getElementById(isRFI ? "rfiResponseTo" : "subReviewTo");
  const ccEl = document.getElementById(isRFI ? "rfiResponseCc" : "subReviewCc");
  const hint = document.getElementById(isRFI ? "rfiResponseToHint" : "subReviewToHint");
  if (toEl) toEl.value = dist.to.join("; ");
  if (ccEl) ccEl.value = dist.cc.join("; ");
  if (hint) hint.textContent = guess && guess.email
    ? "(" + (guess.name ? guess.name + ", " : "") + "who sent it in" + (dist.cc.length ? "; Cc from the project's distribution list" : "") + " — edit if wrong)"
    : "(no sender on file — type the contractor's address)";
}
// Best-effort recipient resolver for an RFI response. Prefers an explicit
// from-address on the source email; falls back to the assignee. Returns
// { email, name } or null.
function _guessEmailForRfi(rfi, project) {
  // If the original was logged from an email, we may have its from-address on
  // the email record. Filed-email metadata rows have msgId → from/fromAddress.
  if (rfi.sourceItemId || rfi.sourceMessageId) {
    const emailRec = _emailRowsFor(project).find(e =>
      (rfi.sourceItemId && e.msgId === rfi.sourceItemId) ||
      (rfi.sourceMessageId && e.msgId === rfi.sourceMessageId)
    );
    if (emailRec?.fromAddress) return { email: emailRec.fromAddress, name: emailRec.from || "" };
  }
  // Fall back to assignee (if a sub) — useful when we're sending the response
  // through the sub who originally received it.
  if (rfi.subAssigned) {
    const sub = (project.subconsultants || []).find(s => s.id === rfi.subAssigned);
    if (sub?.email) return { email: sub.email, name: sub.contact || sub.firm || "" };
  }
  // Internal staff don't usually receive RFI responses externally, so we skip
  // them. The user can type the recipient themselves in the draft.
  return null;
}

function _buildRfiResponseEmailHtml({ rfi, project, response, dateResponded, outFolderUrl, inFolderUrl, status }) {
  const esc = (s) => String(s || "").replace(/[&<>"']/g, c => ({ "&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;" })[c]);
  const projLabel = [project.projectNumber, project.name].filter(Boolean).join(" ");
  const responderName = msalAccount?.name || msalAccount?.username || "";
  const dateDisplay = dateResponded || new Date().toISOString().slice(0, 10);
  const purpose = status === "Responded" ? "Answered" : (status || "Answered");
  const senderId = rfi.number || "";

  // Format response as bullet list if the user used "- " / "• " / "* " line
  // prefixes; otherwise render line breaks as <br>.
  function formatResponse(text) {
    const raw = String(text || "").trim();
    const lines = raw.split(/\r?\n/).filter(l => l.trim().length > 0);
    const hasBullets = lines.some(l => /^[-•*]\s+/.test(l.trim()));
    if (!hasBullets) {
      return lines.map(l => esc(l)).join("<br>");
    }
    return "<ul style='margin:6px 0 6px 18px;padding:0'>" +
      lines.map(l => {
        const stripped = l.trim().replace(/^[-•*]\s+/, "");
        return `<li style='margin-bottom:4px'>${esc(stripped)}</li>`;
      }).join("") +
      "</ul>";
  }

  const responseHtml = formatResponse(response);
  const generalNotationsHtml = RFI_GENERAL_NOTATIONS.map(p => `<p style="margin:8px 0">${esc(p)}</p>`).join("");

  // Recipients block — best-effort from rfi.from + assignee/sub
  const recipients = _resolveRfiResponseRecipients(rfi, project);
  const toBlock = recipients.length
    ? recipients.map(r => {
        const company = r.company ? ` (${esc(r.company)})` : "";
        return esc(r.name) + company;
      }).join("; ")
    : esc(rfi.from || "(no recipient on record)");

  const senderName = recipients[0]?.name || rfi.from || "";
  const senderCompany = recipients[0]?.company || "";

  return `
<div style="font-family: Calibri, Arial, sans-serif; font-size: 14px; color: #1f2937;">

  <p style="margin:6px 0"><strong>Project:</strong> ${esc(projLabel)}</p>

  <p style="margin:14px 0 8px 0; font-weight:bold;">Notification about RFI ${esc(rfi.title || "")}</p>

  <p style="margin:6px 0">This email contains the response for an RFI.</p>

  <hr style="border:none; border-top:1px solid #e5e7eb; margin:18px 0">

  <p style="margin:6px 0; font-weight:bold; font-size:16px;">Answer</p>

  <p style="margin:10px 0"><strong>Response (${esc(purpose)}) from:</strong> ${esc(responderName)}</p>

  <p style="margin:10px 0 4px 0"><strong>Remarks:</strong></p>

  <p style="margin:10px 0; font-weight:bold;">General Notations:</p>
  ${generalNotationsHtml}

  <p style="margin:14px 0 4px 0; font-weight:bold;">Response:</p>
  <div style="margin-left:6px">${responseHtml}</div>

  <p style="margin:20px 0 4px 0">${esc(responderName)}<br>
  Setty &amp; Associates<br>
  ${esc(dateDisplay)}</p>

  <hr style="border:none; border-top:1px solid #e5e7eb; margin:18px 0">

  <p style="margin:6px 0; font-weight:bold;">RFI Info</p>
  <p style="margin:4px 0"><strong>To:</strong> ${toBlock}</p>
  <p style="margin:4px 0"><strong>From:</strong> ${esc(senderName)}${senderCompany ? " (" + esc(senderCompany) + ")" : ""}</p>
  <p style="margin:4px 0"><strong>Purpose:</strong> ${esc(purpose)}</p>
  <p style="margin:4px 0"><strong>Sender ID:</strong> ${esc(senderId)}</p>
  <p style="margin:4px 0"><strong>Expiration Date:</strong> None</p>

  ${outFolderUrl || inFolderUrl ? `
    <hr style="border:none; border-top:1px solid #e5e7eb; margin:18px 0">
    <p style="margin:6px 0; font-weight:bold;">Transferred Files / Links</p>
    ${outFolderUrl ? `<p style="margin:4px 0"><a href="${esc(outFolderUrl)}">📁 RFI Response folder (OUT) — cover sheet DOCX</a></p>` : ""}
    ${""/* client does not need a link back to what they sent — IN folder still created, just not linked here */}
  ` : ""}

</div>
  `.trim();
}

async function doFileToExistingRfi() {
  const rfiId = document.getElementById("rfiExistingSelect").value;
  if (!rfiId) { setStatus("rfiExistingStatus", "error", "Select an RFI."); return; }
  const rfi = (selectedProject?.rfis || []).find(r => r.id === rfiId);
  if (!rfi) { setStatus("rfiExistingStatus", "error", "RFI not found."); return; }
  return withFilingScaffold(
    { operation: "rfi-existing", statusElement: "rfiExistingStatus", startMessage: "⏳ Filing email…" },
    async ({ snapItem }) => {
      const token = await getToken();
      const { driveId, libraryUrl: spLibUrl } = await resolveSpIdsFor(selectedProject);
      // Resolve the RFI's root folder. If the RFI predates the new structure,
      // rfi.spFolderUrl points at the old flat folder; creating IN + per-email
      // subfolders inside still works.
      let rfiRootPath = spDrivePath(rfi.spFolderUrl, spLibUrl);
      if (!rfiRootPath) {
        if (!selectedProject.projectFolderUrl) throw new Error("No SharePoint folder on this project. Create one in the PMS first.");
        const projFolderName = safeDecodeFolderUrl(selectedProject.projectFolderUrl.split("/").pop());
        const discCode = getDisciplineCode(rfi.discipline);
        const safeRfiNumber = (rfi.number || "RFI-???").replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-").trim().slice(0, 80);
        rfiRootPath    = await ensureSpFolderChain(driveId, token, projFolderName, ["RFIs", discCode, safeRfiNumber]);
      }
      // Per-email subfolder under /IN so multiple filed emails coexist.
      const uploadResult = await uploadEmailToArtifactInFolder({
        driveId, libraryUrl: spLibUrl, token, artifactRootPath: rfiRootPath, snapItem,
      });
      const attCount = uploadResult.attCount;
      let finalUrl = rfi.spFolderUrl;
      if (!rfi.spFolderUrl) {
        finalUrl = spLibUrl + "/" + rfiRootPath.split("/").map(encodeURIComponent).join("/");
        await applyLocalChangeAndSave(selectedProject.id, fresh => ({
          ...fresh,
          rfis: (fresh.rfis || []).map(r => r.id === rfi.id ? { ...r, spFolderUrl: finalUrl } : r),
        }));
      }
      const attMsg = attCount ? " + " + attCount + " attachment" + (attCount > 1 ? "s" : "") : "";
      const attempted = lastAttachmentUploadStats?.attempted || 0;
      const shortfall = uploadShortfallNote();
      const status =
        (attempted > 0 && attCount === 0)       ? "failed" :
        (attempted > 0 && attCount < attempted) ? "partial" :
        "success";
      return {
        // sp_folder_url points at the per-email subfolder so reconcile finds
        // the files in the right place.
        sp_folder_url:  uploadResult.emailFolderUrl,
        status:         status === "success" && shortfall ? "partial" : status,
        error:          shortfall || null,
        successMessage: "✓ Filed to " + rfi.number + " · IN" + attMsg + (shortfall ? " · " + shortfall : ""),
      };
    }
  );
}
// ─── LOG SUBMITTAL ────────────────────────────────────────────────────────────
// Populate the Submittal assignee dropdown — same logic as RFI: team always,
// subs only when Setty is prime. Option values use the same "staff:<id>" /
// "sub:<id>" encoding so resolveAssignee handles both.
function populateSubAssigneeDropdown() { populateAssignees("sub"); }

function nextAutoSubNumber() {
  return caNextNumber(selectedProject?.submittals || [], "submittal", (selectedProject?.caNumberHighWater || {}).submittal);
}

function prefillSub() {
  prefillCaCompanies("sub");
  // Same compose-mode guard as prefillRfi.
  document.getElementById("subDesc").value = getResolvedItemSubject();
  { const n = document.getElementById("subNumber"); n.value = n.dataset.auto = nextAutoSubNumber(); }
  document.getElementById("subFullDescription").value = "";
  document.getElementById("subNotes").value = "";
  document.getElementById("subReceivedVia").value = "Email";
  { const m = document.getElementById("subMore"); if (m) m.open = false; }
  pendingPortalMeta = null;
  { const d = document.getElementById("subDue"); if (d) d.value = addBizDays(new Date(), caDueDays(selectedProject, "submittal")); }
  { const h = document.getElementById("subDueHint"); if (h) h.textContent = "(from the project's submittal review period)"; }
  { const d = document.getElementById("subDiscipline"); const CI = window.CaIntake;
    d.value = (CI && CI.inferDiscipline) ? (CI.inferDiscipline({ title: getResolvedItemSubject() }, "submittal") || "") : ""; }
  populateSubAssigneeDropdown();
  clearAssignees("sub");
  applyAssigneeSuggestion("sub", true);
  seedDescriptionFromEmailBody("subFullDescription");
  setSubMode("new");
  renderSubPicker();
}
async function doSaveSub() {
  const desc = document.getElementById("subDesc").value.trim();
  if (!desc) { setStatus("subStatus", "error", "Description is required."); return; }
  // Sync DOM reads before any await
  const userEnteredNumber = (document.getElementById("subNumber")?.value || "").trim();
  const fullDescription = (document.getElementById("subFullDescription")?.value || "").trim();
  const specSection = document.getElementById("subSpec").value.trim();
  const discipline = document.getElementById("subDiscipline").value;
  if (!discipline) { setStatus("subStatus", "error", "Pick a discipline — it decides which SharePoint folder the submittal files under."); document.getElementById("subDiscipline").focus(); return; }
  const dueEntered = (document.getElementById("subDue")?.value || "").trim();
  const fromField = document.getElementById("subFrom").value.trim();
  const notesField = document.getElementById("subNotes").value.trim();
  const receivedVia = (document.getElementById("subReceivedVia")?.value || "Email");
  const portalFields = portalRecordFields("sub", receivedVia);
  const picked = readAssignees("sub");
  const assignedToStaff = picked.staff;
  const subAssigned = picked.sub;
  const numberUntouched = !userEnteredNumber || userEnteredNumber === (document.getElementById("subNumber")?.dataset.auto || "");
  const filed = await withFilingScaffold(
    { operation: "sub-new", statusElement: "subStatus" },
    async ({ snapItem }) => {
      // Re-fetch so submittal numbering reflects current cloud state.
      let freshProject = selectedProject;
      try {
        const res = await fetch(
          SUPABASE_URL + "/rest/v1/pms_projects?id=eq." + encodeURIComponent(selectedProject.id) + "&select=project",
          { headers: SB_HEADERS, signal: _timeoutSignal(20000) }
        );
        if (res.ok) {
          const rows = await res.json();
          if (rows?.[0]?.project) freshProject = rows[0].project;
        }
      } catch { /* fall back to cache */ }

      const existing = freshProject.submittals || [];
      const autoNum = caNextNumber(existing, "submittal", (freshProject.caNumberHighWater || {}).submittal);
      // Same rule as doSaveRfi: untouched auto number follows the cloud, a
      // typed or portal number is never issued twice.
      const subNumber = numberUntouched ? autoNum : userEnteredNumber;
      if (!numberUntouched && caNumberTaken(existing, subNumber)) {
        setStatus("subStatus", "error", subNumber + " is already in this project's submittal log. To add this email to it, use \"File to existing submittal\" above. To log a new submittal, change the number.");
        return { skip: true };
      }
      const discCode = getDisciplineCode(discipline);
      const received = new Date();

      // New folder structure: <projFolder>/Submittals/<discCode>/<SUB-NNN>/IN/<date subject>
      let spFolderUrl = "";
      let inFolderWebUrl = "";
      let emailFolderUrl = "";
      let spUploadError = "";
      let uploadWarning = "";
      if (freshProject.projectFolderUrl) {
        try {
          const token = await getToken();
          const { driveId, libraryUrl: spLibUrl } = await resolveSpIdsFor(freshProject);
          const projFolderName = safeDecodeFolderUrl(freshProject.projectFolderUrl.split("/").pop());
          const safeSubNumber = subNumber.replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-").trim().slice(0, 80);
          const subPath  = await ensureSpFolderChain(driveId, token, projFolderName, ["Submittals", discCode, safeSubNumber]);
          const sidecar = writeSpMetadataSidecar(driveId, token, subPath, buildAddinMetadata(freshProject, "submittal"));
          const uploadResult = await uploadEmailToArtifactInFolder({
            driveId, libraryUrl: spLibUrl, token, artifactRootPath: subPath, snapItem,
          });
          await sidecar;
          spFolderUrl    = spLibUrl + "/" + subPath.split("/").map(encodeURIComponent).join("/");
          inFolderWebUrl = uploadResult.inFolderUrl;
          emailFolderUrl = uploadResult.emailFolderUrl;
          uploadWarning  = uploadShortfallNote();
        } catch (e) {
          console.warn("Submittal SP upload failed:", e.message);
          spUploadError = e.message;
        }
      }

      const sub = {
        id: uid(), number: subNumber,
        specSection,
        description: desc,
        fullDescription, // longer free-form text (the new field)
        discipline,
        from: fromField,
        fromGc: (document.getElementById("subFromGc")?.value || "").trim(),
        fromSub: (document.getElementById("subFromSub")?.value || "").trim(),
        receivedVia,
        dateReceived: received.toISOString().slice(0, 10),
        dueDate: dueEntered || addBizDays(received, caDueDays(freshProject, "submittal", portalRecordFields("submittal", receivedVia).resubNumber)),
        status: "Received",
        stamp: "—", resubNumber: 0,
        notes: notesField,
        assignedTo: assignedToStaff,
        subAssigned,
        spFolderUrl, links: [],
        sourceItemId:      snapItem?.itemId || "",
        sourceMessageId:   getCurrentSharedMessageId() || "",
        sourceCalendarUId: currentItemICalUId || "",
        createdAt: new Date().toISOString(),
        ...portalFields,
      };
      await applyLocalChangeAndSave(selectedProject.id, fresh => ({
        ...fresh,
        submittals: [...(fresh.submittals || []), sub],
        caNumberHighWater: caBumpHighWater(fresh, "submittal", sub.number),
      }));
      pendingPortalMeta = null;

      // Prepare the assignment draft but do not open it yet (Claude review
      // first — see the RFI branch and showArtifactDone).
      const recips = assigneeRecipients(assignedToStaff, freshProject);
      const subRec = subAssigned ? resolveAssignee("sub:" + subAssigned, freshProject) : null;
      if (subRec && subRec.email) recips.push(subRec);
      const assignee = recips[0] || (assignedToStaff.length || subAssigned ? { email: "", name: "" } : null);
      let assignDraft = null;
      if (recips.length) {
        const subjectLine = caAssignSubject(false, subNumber, desc, freshProject);
        const htmlBody = buildSubAssignmentEmailHtml({
          sub, project: freshProject, assignee: recips[0], inFolderUrl: inFolderWebUrl || spFolderUrl,
        });
        assignDraft = { toList: recips, subject: subjectLine, htmlBody };
      }

      document.getElementById("subDesc").value = "";
      document.getElementById("subSpec").value = "";
      document.getElementById("subNumber").value = "";
      document.getElementById("subFullDescription").value = "";
      document.getElementById("subNotes").value = "";
      clearAssignees("sub");
      document.getElementById("subReceivedVia").value = "Email";

      try { refreshLoggedArtifactChips(); } catch {}
    try { refreshLinkToTargetDropdown(); } catch {}

      const baseMsg = "✓ " + subNumber + " logged" + (spFolderUrl ? " · filed to SharePoint" : "");
      const draftMsg = assignee && !assignee.email ? " · ⚠ assignee has no email on file" : "";
      const errMsg = (spUploadError ? ` · ⚠ SP upload failed: ${spUploadError.slice(0, 120)}` : "") + (uploadWarning ? " · " + uploadWarning : "");
      return {
        sp_folder_url:  emailFolderUrl || spFolderUrl || null,
        status:         emailFolderUrl && !uploadWarning ? "success" : "partial",
        error:          emailFolderUrl ? (uploadWarning || null) : (spUploadError || "Submittal logged without SharePoint upload"),
        successMessage: baseMsg + draftMsg + errMsg,
        done: { kind: "submittal", number: subNumber, folderUrl: spFolderUrl, assignDraft, assigneeNoEmail: !!(assignee && !assignee.email), spUploadError, uploadWarning, projectId: freshProject.id || selectedProject.id },
      };
    }
  );
  return filed && filed.skip ? undefined : filed;
}

// "Log" vs "Log & add another": a single transmittal email often carries several
// RFIs/Subs. doSaveRfi/doSaveSub return the filing result on success (undefined on a
// validation bail or error) and leave the form cleared but on-screen. So on a plain
// Log we return to the main view; on "& add another" we stay put, re-seed the next
// auto-number, and nudge for the next entry. One source email → many artifacts.
async function saveArtifactThen(kind, another) {
  const isRfi = kind === "rfi";
  const r = isRfi ? await doSaveRfi() : await doSaveSub();
  if (!r) return; // validation failed or save errored — stay on the form, keep input
  if (another) {
    const numEl = document.getElementById(isRfi ? "rfiNumber" : "subNumber");
    if (numEl) numEl.value = numEl.dataset.auto = isRfi ? nextAutoRfiNumber() : nextAutoSubNumber();
    applyAssigneeSuggestion(isRfi ? "rfi" : "sub", true);
    const statusId = isRfi ? "rfiStatus" : "subStatus";
    const noun = isRfi ? "RFI" : "submittal";
    setStatus(statusId, "success", (r.successMessage || "✓ Logged") + ` · enter the next ${noun}, or ← Back when done.`);
  } else {
    // Back on the main view: a done block with the number, where it went and
    // links (folder, PMS item), above the chip row whose "🤖 Send to Claude"
    // button is the natural next step.
    try { showArtifactDone(r.done, r.successMessage); } catch {}
    showView("mainView");
  }
}
// The done state after logging. Text is escaped; links are built from URLs we
// made ourselves. Hidden again when the user moves to another email.
function showArtifactDone(d, fallbackMsg) {
  const el = document.getElementById("artifactDone");
  if (!el) return;
  if (!d) { if (fallbackMsg) setStatus("actionStatus", "success", fallbackMsg); return; }
  const noun = d.kind === "rfi" ? "RFI" : "Submittal";
  const pmsUrl = d.projectId ? PMS_PROJECT_BASE_URL + encodeURIComponent(d.projectId) + ":" + (d.kind === "rfi" ? "rfi" : "submittal") + ":" + encodeURIComponent(d.number || "") : "";
  const bits = [];
  bits.push(d.folderUrl ? "filed to SharePoint" : (d.spUploadError ? "logged, but the SharePoint upload failed" : "logged (no SharePoint folder on this project)"));
  if (d.assigneeNoEmail) bits.push("assignee has no email on file");
  const linkStyle = "font-size:12px;font-weight:600;color:var(--primary);text-decoration:none;margin-right:12px;";
  el.innerHTML =
    `<div style="display:flex;align-items:center;gap:8px;">` +
      `<span style="font-size:18px;color:var(--success);font-weight:700;">✓</span>` +
      `<div style="min-width:0;">` +
        `<div style="font-size:13px;font-weight:700;color:var(--success);">${/^(RFI|SUB)-/i.test(d.number || "") ? "" : escHtml(noun) + " "}${escHtml(d.number || "")} logged</div>` +
        `<div style="font-size:11px;color:var(--text-soft);">${escHtml(bits.join(" · "))}${d.spUploadError ? " — " + escHtml(String(d.spUploadError).slice(0, 120)) : ""}</div>` +
        (d.uploadWarning ? `<div style="font-size:11px;color:#b45309;font-weight:600;margin-top:2px;">${escHtml(d.uploadWarning)}</div>` : "") +
      `</div>` +
    `</div>` +
    `<div style="margin-top:6px;">` +
      (d.folderUrl ? `<a href="${escHtml(d.folderUrl)}" target="_blank" rel="noreferrer" style="${linkStyle}">📂 Folder →</a>` : "") +
      (pmsUrl ? `<a href="${escHtml(pmsUrl)}" target="_blank" rel="noreferrer" style="${linkStyle}">Open in PMS →</a>` : "") +
      (d.assignDraft
        ? `<button type="button" id="artifactDoneEmailBtn" style="background:#1e40af;color:#fff;border:none;border-radius:6px;padding:5px 12px;font-size:11px;font-weight:600;cursor:pointer;margin-right:8px;">✉ Email the assignees</button>`
        : "") +
      `<span style="font-size:11px;color:var(--text-soft);">${d.assignDraft
        ? "Policy: 🤖 “Send to Claude” below first, then email the assignees so they open it with the review on it."
        : "🤖 “Send to Claude” below drafts the " + (d.kind === "rfi" ? "response" : "review") + ", then ✉ Assign… hands it to an engineer."}</span>` +
    `</div>`;
  el.style.display = "block";
  // The assignment draft is prepared at log time but opened only on request
  // (Claude review first). Stays on the done block until the next log.
  const emailBtn = document.getElementById("artifactDoneEmailBtn");
  if (emailBtn && d.assignDraft) emailBtn.onclick = () => {
    // Rebuilt at click time: the draft was prepared at log time, before the
    // Claude review, and the policy is to email after the review lands.
    let draft = d.assignDraft;
    try {
      const rec = (selectedProject && selectedProject.id === d.projectId)
        ? ((selectedProject[d.kind === "rfi" ? "rfis" : "submittals"] || []).find(x => x.number === d.number) || null) : null;
      if (rec && rec.aiReview) {
        const args = { project: selectedProject, assignee: draft.toList[0], inFolderUrl: d.folderUrl || rec.spFolderUrl };
        draft = { ...draft, htmlBody: d.kind === "rfi" ? buildRfiAssignmentEmailHtml({ rfi: rec, ...args }) : buildSubAssignmentEmailHtml({ sub: rec, ...args }) };
      }
    } catch (e) { console.warn("[assign-draft] rebuild failed:", e.message); }
    const ok = openComposeDraft(draft);
    if (ok) { try { const rec = (selectedProject[d.kind === "rfi" ? "rfis" : "submittals"] || []).find(x => x.number === d.number); if (rec) caMarkAssignEmailed(d.kind === "rfi" ? "rfi" : "sub", rec.id, rec.assignedTo || []).then(saved => { if (!saved) setStatus("actionStatus", "error", CA_MARK_NOT_SAVED); }); } catch (e) { console.warn("[assign-emailed]", e.message); } }
    emailBtn.disabled = true;
    emailBtn.textContent = ok ? "✉ Draft opened" : "✉ Could not open a draft";
  };
}
function hideArtifactDone() { const el = document.getElementById("artifactDone"); if (el) { el.style.display = "none"; el.innerHTML = ""; } }
// ─── LOG SUBMITTAL REVIEW ────────────────────────────────────────────────────
let _activeReviewSubId = "";
function openSubReviewView(subId) {
  const sub = (selectedProject?.submittals || []).find(s => s.id === subId);
  if (!sub) { setStatus("subReviewStatusMsg", "error", "Submittal not found."); return; }
  _activeReviewSubId = subId;
  document.getElementById("subReviewHeader").textContent =
    `${sub.number}${sub.description ? " — " + sub.description : ""}`;
  renderItemLinks("sub", sub, selectedProject);
  const stampEl = document.getElementById("subReviewStamp");
  stampEl.value = (sub.stamp && sub.stamp !== "—") ? sub.stamp : "Approved";
  document.getElementById("subReviewComments").value = sub.comments || "";
  document.getElementById("subReviewDate").value = new Date().toISOString().slice(0, 10);
  // Status follows the stamp (Revise and Resubmit / Rejected → Resubmittal
  // Required); the select stays editable for the odd case.
  document.getElementById("subReviewStatus").value = subStatusForStamp(stampEl.value);
  fillResponseRecipients("sub", sub, selectedProject);
  renderCaAnswerReadyNote("sub", sub);
  openCaPdfPanel("sub", sub);
  setStatus("subReviewStatusMsg", "", "");
  // Claude review panel — same pattern as openRfiResponseView.
  { const w = document.getElementById(_caWhyInputId("sub")); if (w) w.value = ""; }
  renderCaAiReviewPanel("sub", subId);
  void refreshCaRecordFromCloud("sub", subId).then(() => {
    if (_activeReviewSubId === subId) { renderCaAiReviewPanel("sub", subId); startCaWaitPoll("sub", subId); }
  });
  showView("subReviewView");
}

async function submitSubReview() {
  const subId = _activeReviewSubId;
  if (!subId) { setStatus("subReviewStatusMsg", "error", "No submittal selected."); return; }
  const sub = (selectedProject?.submittals || []).find(s => s.id === subId);
  if (!sub) { setStatus("subReviewStatusMsg", "error", "Submittal no longer in cache."); return; }

  const stamp = (document.getElementById("subReviewStamp")?.value || "—");
  const comments = (document.getElementById("subReviewComments")?.value || "").trim();
  const dateReturned = (document.getElementById("subReviewDate")?.value || new Date().toISOString().slice(0, 10));
  const newStatus = (document.getElementById("subReviewStatus")?.value || "Returned");

  const toList = parseEmailList(document.getElementById("subReviewTo")?.value).map(e => ({ email: e, name: "" }));
  const ccList = parseEmailList(document.getElementById("subReviewCc")?.value).map(e => ({ email: e, name: "" }));
  const submitBtn = document.getElementById("submitSubReviewBtn");
  const pdfChoice = caPdfChoice("sub", sub.id, false);
  if (submitBtn) submitBtn.disabled = true;
  // See submitRfiResponse: scaffolded, keyed to the submittal, not the open email.
  await withFilingScaffold({
    operation:     "sub-review",
    statusElement: "subReviewStatusMsg",
    startMessage:  "⏳ Generating review…",
    msgId:         "milestone:sub-review:" + sub.id,
    emailSubject:  `${sub.number} Review`,
  }, async () => {
    const docxBlob = pdfChoice ? null : await buildSubReviewDocx({
      sub, project: selectedProject, comments, stamp, dateReturned, status: newStatus,
    });

    let outFolderWebUrl = "";
    let docxUploaded = true; // false when the cover sheet PUT to /OUT failed
    let outFolderError = "";  // why the OUT folder could not be made, if so
    let inFolderWebUrl = "";
    let pdf = null;
    if (selectedProject?.projectFolderUrl) {
      const token = await getToken();
      const { driveId, libraryUrl: spLibUrl } = await resolveSpIdsFor(selectedProject);
      // ALWAYS construct the new-structure path for review OUT regardless of
      // where the submittal was originally filed. Matches the RFI Log Response
      // behavior — review transmittal lands at Submittals/<DiscCode>/SUB-NNN/OUT/.
      const projFolderName = safeDecodeFolderUrl(selectedProject.projectFolderUrl.split("/").pop());
      const discCode = getDisciplineCode(sub.discipline);
      const safeSubNumber = (sub.number || "SUB-???").replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-").trim().slice(0, 80);
      // A refused folder must not stop the response being logged: it is
      // reported as "did not reach SharePoint" and no link is kept.
      try {
        const outPath = await ensureSpFolderChain(driveId, token, projFolderName, ["Submittals", discCode, safeSubNumber, "OUT"]);
        const subRootPath = outPath.slice(0, -"/OUT".length);
        const inPath  = subRootPath + "/IN";

        if (pdfChoice) {
          pdf = await caBuildReturnPdf("sub", { ...sub, comments, stamp }, selectedProject, dateReturned, pdfChoice, driveId, outPath, "subReviewStatusMsg");
        } else {
          const safeName = `${(sub.number || "SUB").replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-")}_Review.docx`;
          const bytes = new Uint8Array(await docxBlob.arrayBuffer());
          docxUploaded = !!(await uploadAttachmentToSharePoint(
            driveId, token, outPath, safeName,
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            bytes
          ));
        }

        outFolderWebUrl = spLibUrl + "/" + outPath.split("/").map(encodeURIComponent).join("/");
        inFolderWebUrl  = spLibUrl + "/" + inPath.split("/").map(encodeURIComponent).join("/");
      } catch (e) {
        // Nothing is recorded yet. A return that was to carry files must not
        // be logged and drafted without them.
        if (pdfChoice) throw new Error("No PDF was made and nothing was logged. " + humanizeError(e) + " Try again, or untick \"Make one PDF\" to log without it.");
        console.warn("[out-folder] not filed:", e.message);
        outFolderError = humanizeError(e);
        docxUploaded = false;
      }
    }

    await applyLocalChangeAndSave(selectedProject.id, fresh => ({
      ...fresh,
      submittals: (fresh.submittals || []).map(s => s.id === sub.id ? {
        ...s,
        stamp,
        comments,
        dateReturned,
        status: newStatus,
        ...(pdf ? { responseDoc: { at: new Date().toISOString(), by: myStaffIdentity().name, fileName: pdf.fileName, fileUrl: pdf.fileUrl, attached: pdf.attached, ...(pdf.stampedOn ? { stampPage: pdf.stampedOn } : {}) } } : {}),
        ...(SUB_OPEN_STATUSES.has(newStatus) ? {} : { answerReady: undefined }),
      } : s),
    }));
    // Claude-review feedback ledger — see submitRfiResponse.
    _recordCaOutcomeOnSubmit("sub", sub, comments, stamp);

    const filingOutcome = {
      sp_folder_url: outFolderWebUrl || null,
      files:         docxUploaded ? [{ name: pdf ? pdf.fileName : `${sub.number}_Review.docx`, verified: true, distributionKind: "save-sp" }] : [],
      status:        outFolderWebUrl && docxUploaded ? "success" : "partial",
      error:         !outFolderWebUrl ? (outFolderError || "Submittal review logged without SharePoint upload") : (docxUploaded ? null : "Cover sheet DOCX did not upload to OUT"),
    };

    // The draft opens to the recipients shown in the form (seen and editable
    // before the click), with the distribution list in Cc.
    const subjectLine = `${sub.number} Review · ${selectedProject.projectNumber || ""} · ${sub.description || ""}`.trim();
    const htmlBody = _buildSubReviewEmailHtml({
      sub, project: selectedProject, stamp, comments, dateReturned,
      outFolderUrl: pdf ? "" : outFolderWebUrl, inFolderUrl: pdf ? "" : inFolderWebUrl,
      status: newStatus,
    });
    const draft = caOpenReturnDraft({ toList, ccList, subject: subjectLine, htmlBody }, pdf);

    setStatus("subReviewStatusMsg", "success",
      `✓ ${sub.number} review logged (stamp: ${stamp})` +
      (pdf ? caPdfDoneText(pdf, draft) : outFolderWebUrl ? (docxUploaded ? " · DOCX in /OUT" : " · ⚠ DOCX did not upload") : "") +
      (outFolderError ? " · ⚠ Not filed to SharePoint: " + outFolderError : "") +
      (!pdf && draft.opened ? " · ✉️ Draft opened" : ""));

    setTimeout(() => {
      try { refreshLoggedArtifactChips(); } catch {}
    try { refreshLinkToTargetDropdown(); } catch {}
      showView("mainView");
      // See submitRfiResponse: repeat a failed cover sheet where it stays.
      if (pdf && !draft.attached) setStatus("actionStatus", "error", "⚠ " + sub.number + " review is logged and " + pdf.fileName + " is saved, but it is not on the draft yet. Open the Setty pane in the draft and press 📎 Attach before you send.");
      if (outFolderWebUrl && !docxUploaded) setStatus("actionStatus", "error", "⚠ " + sub.number + " review is logged, but the cover sheet did not upload to the OUT folder. The draft email links to that folder, so check the folder before you send it.");
    }, pdf ? 6000 : 1500);
    return filingOutcome;
  }).finally(() => {
    if (submitBtn) submitBtn.disabled = false;
  });
}

function _guessEmailForSub(sub, project) {
  if (sub.sourceItemId || sub.sourceMessageId) {
    const emailRec = _emailRowsFor(project).find(e =>
      (sub.sourceItemId && e.msgId === sub.sourceItemId) ||
      (sub.sourceMessageId && e.msgId === sub.sourceMessageId)
    );
    if (emailRec?.fromAddress) return { email: emailRec.fromAddress, name: emailRec.from || "" };
  }
  if (sub.subAssigned) {
    const s = (project.subconsultants || []).find(x => x.id === sub.subAssigned);
    if (s?.email) return { email: s.email, name: s.contact || s.firm || "" };
  }
  return null;
}

function _buildSubReviewEmailHtml({ sub, project, stamp, comments, dateReturned, outFolderUrl, inFolderUrl, status }) {
  const esc = (s) => String(s || "").replace(/[&<>"']/g, c => ({ "&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;" })[c]);
  const projLabel = [project.projectNumber, project.name].filter(Boolean).join(" ");
  const reviewerName = msalAccount?.name || msalAccount?.username || "";
  const dateDisplay = dateReturned || new Date().toISOString().slice(0, 10);
  const purpose = stamp || "Reviewed";
  const subId = sub.number || "";
  const stampColor =
    stamp === "Approved"            ? "#059669" :
    stamp === "Approved as Noted"   ? "#0891b2" :
    stamp === "Revise and Resubmit" ? "#ea580c" :
    stamp === "Rejected"            ? "#b91c1c" : "#1e3a8a";

  function formatBody(text) {
    const raw = String(text || "").trim();
    const lines = raw.split(/\r?\n/).filter(l => l.trim().length > 0);
    const hasBullets = lines.some(l => /^[-•*]\s+/.test(l.trim()));
    if (!hasBullets) return lines.map(l => esc(l)).join("<br>");
    return "<ul style='margin:6px 0 6px 18px;padding:0'>" +
      lines.map(l => {
        const stripped = l.trim().replace(/^[-•*]\s+/, "");
        return `<li style='margin-bottom:4px'>${esc(stripped)}</li>`;
      }).join("") + "</ul>";
  }
  const commentsHtml = formatBody(comments);
  const generalNotationsHtml = SUB_GENERAL_NOTATIONS.map(p => `<p style="margin:8px 0">${esc(p)}</p>`).join("");

  const recipients = _resolveSubReviewRecipients(sub, project);
  const toBlock = recipients.length
    ? recipients.map(r => esc(r.name) + (r.company ? ` (${esc(r.company)})` : "")).join("; ")
    : esc(sub.from || "(no recipient on record)");
  const senderName = recipients[0]?.name || sub.from || "";
  const senderCompany = recipients[0]?.company || "";

  return `
<div style="font-family: Calibri, Arial, sans-serif; font-size: 14px; color: #1f2937;">

  <p style="margin:6px 0"><strong>Project:</strong> ${esc(projLabel)}</p>

  <p style="margin:14px 0 8px 0; font-weight:bold;">Notification about Submittal ${esc(sub.description || "")}</p>

  <p style="margin:6px 0">This email contains the review for a submittal.</p>

  <hr style="border:none; border-top:1px solid #e5e7eb; margin:18px 0">

  <p style="margin:6px 0; font-weight:bold; font-size:16px;">Review</p>

  <p style="margin:10px 0"><strong>Review (${esc(purpose)}) by:</strong> ${esc(reviewerName)}</p>

  <p style="margin:10px 0"><strong>Stamp:</strong> <span style="color:${stampColor};font-weight:bold;text-transform:uppercase">${esc(stamp || "—")}</span></p>

  <p style="margin:10px 0 4px 0"><strong>Remarks:</strong></p>

  <p style="margin:10px 0; font-weight:bold;">General Notations:</p>
  ${generalNotationsHtml}

  ${comments ? `
    <p style="margin:14px 0 4px 0; font-weight:bold;">Comments:</p>
    <div style="margin-left:6px">${commentsHtml}</div>
  ` : ""}

  <p style="margin:20px 0 4px 0">${esc(reviewerName)}<br>
  Setty &amp; Associates<br>
  ${esc(dateDisplay)}</p>

  <hr style="border:none; border-top:1px solid #e5e7eb; margin:18px 0">

  <p style="margin:6px 0; font-weight:bold;">Submittal Info</p>
  <p style="margin:4px 0"><strong>To:</strong> ${toBlock}</p>
  <p style="margin:4px 0"><strong>From:</strong> ${esc(senderName)}${senderCompany ? " (" + esc(senderCompany) + ")" : ""}</p>
  <p style="margin:4px 0"><strong>Purpose:</strong> ${esc(purpose)}</p>
  <p style="margin:4px 0"><strong>Sender ID:</strong> ${esc(subId)}</p>
  ${sub.specSection ? `<p style="margin:4px 0"><strong>Spec Section:</strong> ${esc(sub.specSection)}</p>` : ""}

  ${outFolderUrl || inFolderUrl ? `
    <hr style="border:none; border-top:1px solid #e5e7eb; margin:18px 0">
    <p style="margin:6px 0; font-weight:bold;">Transferred Files / Links</p>
    ${outFolderUrl ? `<p style="margin:4px 0"><a href="${esc(outFolderUrl)}">📁 Submittal Review folder (OUT) — cover sheet DOCX</a></p>` : ""}
    ${""/* client does not need a link back to what they sent — IN folder still created, just not linked here */}
  ` : ""}

</div>
  `.trim();
}

async function doFileToExistingSub() {
  const subId = document.getElementById("subExistingSelect").value;
  if (!subId) { setStatus("subExistingStatus", "error", "Select a submittal."); return; }
  const sub = (selectedProject?.submittals || []).find(s => s.id === subId);
  if (!sub) { setStatus("subExistingStatus", "error", "Submittal not found."); return; }
  return withFilingScaffold(
    { operation: "sub-existing", statusElement: "subExistingStatus", startMessage: "⏳ Filing email…" },
    async ({ snapItem }) => {
      const token = await getToken();
      const { driveId, libraryUrl: spLibUrl } = await resolveSpIdsFor(selectedProject);
      // Resolve the submittal's root folder; new structure or legacy flat layout
      // both work — creating IN inside an existing folder is safe.
      let subRootPath = spDrivePath(sub.spFolderUrl, spLibUrl);
      if (!subRootPath) {
        if (!selectedProject.projectFolderUrl) throw new Error("No SharePoint folder on this project. Create one in the PMS first.");
        const projFolderName = safeDecodeFolderUrl(selectedProject.projectFolderUrl.split("/").pop());
        const discCode = getDisciplineCode(sub.discipline);
        const safeSubNumber = (sub.number || "SUB-???").replace(/[\u0000-\u001f\u007f]+/g, " ").replace(/[\\/:*?"<>|]/g, "-").trim().slice(0, 80);
        subRootPath    = await ensureSpFolderChain(driveId, token, projFolderName, ["Submittals", discCode, safeSubNumber]);
      }
      // Per-email subfolder under /IN so multiple filed emails coexist.
      const uploadResult = await uploadEmailToArtifactInFolder({
        driveId, libraryUrl: spLibUrl, token, artifactRootPath: subRootPath, snapItem,
      });
      const attCount = uploadResult.attCount;
      let finalUrl = sub.spFolderUrl;
      if (!sub.spFolderUrl) {
        finalUrl = spLibUrl + "/" + subRootPath.split("/").map(encodeURIComponent).join("/");
        await applyLocalChangeAndSave(selectedProject.id, fresh => ({
          ...fresh,
          submittals: (fresh.submittals || []).map(s => s.id === sub.id ? { ...s, spFolderUrl: finalUrl } : s),
        }));
      }
      const attMsg = attCount ? " + " + attCount + " attachment" + (attCount > 1 ? "s" : "") : "";
      const attempted = lastAttachmentUploadStats?.attempted || 0;
      const shortfall = uploadShortfallNote();
      const status =
        (attempted > 0 && attCount === 0)       ? "failed" :
        (attempted > 0 && attCount < attempted) ? "partial" :
        "success";
      return {
        // Audit log points at the per-email subfolder so reconcile finds files there.
        sp_folder_url:  uploadResult.emailFolderUrl,
        status:         status === "success" && shortfall ? "partial" : status,
        error:          shortfall || null,
        successMessage: "✓ Filed to " + sub.number + " · IN" + attMsg + (shortfall ? " · " + shortfall : ""),
      };
    }
  );
}
// ─── CALENDAR HELPERS ─────────────────────────────────────────────────────────
// Which calendar milestone events go to. Same rule as the PMS web app
// (nycCalendarMatch): the calendar named exactly "NYC Shared Calendar", else
// the one calendar owned by Sara whose name says NYC (a sharee may rename
// their local copy). Several candidates = refuse and name them.
//
// This used to be the first calendar whose name contained "nyc" or "shared".
// On 11/3 "The Future of Work with Microsoft AI Roadshow - NYC" (an event
// calendar Outlook had added to Sara's list) came first, and four milestones
// across three projects were filed there while the add-in said "synced to
// NYC Shared Calendar". The old sessionStorage key is dropped so a tab that
// cached that calendar re-resolves.
const NYC_CAL_NAME      = "NYC Shared Calendar";
const NYC_CAL_OWNER     = "sara.arias@setty.com";
const NYC_CAL_CACHE_KEY = "setty_addin_cal_v2";
let _nycCalendar      = null;   // { id, name } once resolved
let _nycCalendarError = null;   // why the last resolve refused (ambiguous), for the caller's message
function pickNycCalendar(cals) {
  const want  = NYC_CAL_NAME.toLowerCase();
  const exact = cals.filter(c => (c.name || "").trim().toLowerCase() === want);
  if (exact.length === 1) return { cal: exact[0], ambiguous: [] };
  if (exact.length > 1)   return { cal: null, ambiguous: exact.map(c => c.name) };
  const loose = cals.filter(c => (c.owner?.address || "").toLowerCase() === NYC_CAL_OWNER && /nyc/i.test(c.name || ""));
  if (loose.length === 1) return { cal: loose[0], ambiguous: [] };
  return { cal: null, ambiguous: loose.map(c => c.name) };
}
async function getNYCCalendarId() {
  if (_nycCalendar) return _nycCalendar.id;
  try { sessionStorage.removeItem("setty_addin_cal_id"); } catch {}
  try {
    const cached = JSON.parse(sessionStorage.getItem(NYC_CAL_CACHE_KEY) || "null");
    if (cached && cached.id) { _nycCalendar = cached; return cached.id; }
  } catch {}
  _nycCalendarError = null;
  try {
    const token = await getToken();
    const data  = await graphFetch("GET", "/me/calendars?$top=50", null, token);
    const { cal, ambiguous } = pickNycCalendar(data?.value || []);
    if (ambiguous.length) {
      _nycCalendarError = "more than one calendar could be the " + NYC_CAL_NAME + " (" +
        ambiguous.map(n => '"' + n + '"').join(", ") + "); nothing was put on a calendar. Ask Sara to rename or remove the extra one.";
      return null;
    }
    if (cal) {
      _nycCalendar = { id: cal.id, name: cal.name };
      try { sessionStorage.setItem(NYC_CAL_CACHE_KEY, JSON.stringify(_nycCalendar)); } catch {}
    }
  } catch {}
  return _nycCalendar ? _nycCalendar.id : null;
}
async function createMilestoneCalendarEvent(milestone, project) {
  // All-day events need exclusive end = start + 1 day
  const endD = new Date(milestone.dueDate + "T12:00:00");
  endD.setDate(endD.getDate() + 1);
  const endStr = endD.getFullYear() + "-" + String(endD.getMonth()+1).padStart(2,"0") + "-" + String(endD.getDate()).padStart(2,"0");
  const prefix  = project.projectNumber ? project.projectNumber + " " : "";
  const subject = prefix + project.name + " — " + milestone.name;
  const pmName  = (project.settyPm || "").trim();
  const event = {
    subject,
    isAllDay: true,
    // Surface the PM on the calendar's Location line so a glance at the day
    // view shows who owns the milestone. Graph's `location` is an object.
    ...(pmName ? { location: { displayName: "PM: " + pmName } } : {}),
    // No reminder — these are reference markers on the calendar, not things to
    // be alerted about. Must be explicit: omitting it lets Graph apply the
    // mailbox's default reminder, which was spamming everyone.
    isReminderOn: false,
    start: { dateTime: milestone.dueDate + "T00:00:00", timeZone: "Eastern Standard Time" },
    end:   { dateTime: endStr          + "T00:00:00", timeZone: "Eastern Standard Time" },
    categories: ["PMS Milestone"],
  };
  try {
    const token = await getToken();
    // Carry the source email's body into the event so the calendar entry has
    // the context it came from. Best-effort: skipped for manual entries,
    // appointments, or if the body can't be fetched (getEmailBodyHtml → "").
    try {
      const bodyHtml = (currentItemKind === "message") ? await getEmailBodyHtml(token) : "";
      if (bodyHtml) {
        const srcSubject = (emailItem?.subject || "").trim();
        const srcFrom    = (emailFrom || emailFromAddress || "").trim();
        const header = (srcSubject || srcFrom)
          ? `<p style="margin:0 0 8px"><b>From email:</b> ${escHtml(srcSubject)}${srcFrom ? " — " + escHtml(srcFrom) : ""}</p><hr>`
          : "";
        event.body = { contentType: "HTML", content: header + bodyHtml };
      }
    } catch { /* body is a nice-to-have; never block the event on it */ }
    const calId = await getNYCCalendarId();
    if (!calId && _nycCalendarError) return { success: false, error: _nycCalendarError };
    const path  = calId ? "/me/calendars/" + calId + "/events" : "/me/events";
    const res   = await graphFetch("POST", path, event, token);
    return { success: true, eventId: res?.id, onShared: !!calId };
  } catch(e) {
    return { success: false, error: e.message };
  }
}
// Create OR move a milestone's NYC-shared calendar event to its dueDate, from pure
// milestone data (no email body — unlike createMilestoneCalendarEvent, which files
// FROM an email). Used by the billable-schedule editor. Returns {success, eventId}.
async function syncMilestoneCalendar(milestone, project) {
  if (!milestone.dueDate) return { success: false, error: "no due date" };
  try {
    const endD = new Date(milestone.dueDate + "T12:00:00");
    endD.setDate(endD.getDate() + 1);
    const endStr = endD.getFullYear() + "-" + String(endD.getMonth()+1).padStart(2,"0") + "-" + String(endD.getDate()).padStart(2,"0");
    const start = { dateTime: milestone.dueDate + "T00:00:00", timeZone: "Eastern Standard Time" };
    const end   = { dateTime: endStr          + "T00:00:00", timeZone: "Eastern Standard Time" };
    const token = await getToken();
    const calId = await getNYCCalendarId();
    if (!calId && _nycCalendarError) return { success: false, error: _nycCalendarError };
    if (milestone.calendarEventId) {
      // Move the existing event in place — keep its subject/body, just shift dates.
      const path = (calId ? "/me/calendars/" + calId + "/events/" : "/me/events/") + milestone.calendarEventId;
      await graphFetch("PATCH", path, { isAllDay: true, start, end }, token);
      return { success: true, eventId: milestone.calendarEventId };
    }
    const prefix = project.projectNumber ? project.projectNumber + " " : "";
    const pmName = (project.settyPm || "").trim();
    const event = {
      subject: prefix + project.name + " — " + milestone.name,
      isAllDay: true,
      ...(pmName ? { location: { displayName: "PM: " + pmName } } : {}),
      isReminderOn: false,
      start, end,
      categories: ["PMS Milestone"],
    };
    const path = calId ? "/me/calendars/" + calId + "/events" : "/me/events";
    const res = await graphFetch("POST", path, event, token);
    return { success: true, eventId: res?.id };
  } catch (e) { return { success: false, error: e.message }; }
}
// ─── DUE DATE EXTRACTOR ───────────────────────────────────────────────────────
// Strip Outlook reply chains so we don't surface dates from older messages
// quoted inside a forward. First marker past the first ~50 chars wins —
// the threshold prevents truncating an email whose first line happens to
// start with "On Monday, …".
function trimToCurrentMessage(text) {
  if (!text) return "";
  const markers = [
    /\bFrom:\s+\S[\s\S]{0,200}?\bSent:/i,    // Outlook header block
    /\bOn\s+[\s\S]{1,120}?wrote:/i,           // "On Tue, May 6 ... wrote:"
    /-{3,}\s*Original Message\s*-{3,}/i,
    /_{20,}/,
  ];
  let cutoff = text.length;
  for (const re of markers) {
    const m = re.exec(text);
    if (m && m.index > 50 && m.index < cutoff) cutoff = m.index;
  }
  return text.slice(0, cutoff);
}

function extractDueDates(rawText, emailReceivedDate) {
  const text = trimToCurrentMessage(rawText);
  const results = [];
  const seen    = new Set();
  const refDate = emailReceivedDate ? new Date(emailReceivedDate) : new Date();
  const MONTHS_LONG  = ["January","February","March","April","May","June","July","August","September","October","November","December"];
  const MONTHS_SHORT = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  const DAYS         = ["Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"];
  function isValidDateParts(year, month1, day) {
    const d = new Date(year, month1 - 1, day);
    return d.getFullYear() === year && d.getMonth() === (month1 - 1) && d.getDate() === day;
  }
  function toISO(year, month1, day) {
    const y = year < 100 ? 2000 + year : year;
    if (!isValidDateParts(y, month1, day)) return "";
    return y + "-" + String(month1).padStart(2,"0") + "-" + String(day).padStart(2,"0");
  }
  function resolveYearlessMonthDay(month1, day) {
    const refYear = refDate.getFullYear();
    const candidates = [refYear, refYear + 1].map(y => toISO(y, month1, day)).filter(Boolean);
    if (!candidates.length) return "";
    const refMid = new Date(refDate.getFullYear(), refDate.getMonth(), refDate.getDate(), 12, 0, 0, 0);
    const best = candidates.find(iso => {
      const d = new Date(iso + "T12:00:00");
      return d >= refMid;
    });
    return best || candidates[0];
  }
  function addResult(iso, display, idx) {
    if (seen.has(iso)) return;
    const d   = new Date(iso + "T12:00:00");
    const now = new Date(); now.setDate(now.getDate() - 30);
    const cap = new Date(); cap.setFullYear(cap.getFullYear() + 3);
    if (d < now || d > cap) return;
    const ctxStart = Math.max(0, idx - 120);
    const ctxEnd   = Math.min(text.length, idx + display.length + 80);
    let ctx = text.slice(ctxStart, ctxEnd).replace(/\s+/g, " ").trim();
    if (ctxStart > 0) ctx = "…" + ctx;
    if (ctxEnd < text.length) ctx += "…";
    const before     = text.slice(Math.max(0, idx - 150), idx).toLowerCase();
    const hasKeyword = /\b(due|deadline|by|no later than|nlt|ntp|submit|required|respond|return|need|complete|deliver|before|expected|must have|scheduled|target)\b/.test(before);
    seen.add(iso);
    results.push({ iso, display, ctx, hasKeyword });
  }
  let m;
  // Long month name with optional year: "March 15, 2026" / "May 18th" / "May 18"
  // Year-optional was the missing case — "May 18th" without a year is the dominant
  // form in AEC email; year is implied by the email's received date.
  const p1 = /\b(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{1,2})(?:st|nd|rd|th)?(?:,?\s+(\d{4}))?\b/gi;
  while ((m = p1.exec(text))) {
    const mo = MONTHS_LONG.findIndex(x => x.toLowerCase() === m[1].toLowerCase()) + 1;
    const dy = +m[2];
    if (m[3]) {
      addResult(toISO(+m[3], mo, dy), m[0], m.index);
    } else {
      const iso = resolveYearlessMonthDay(mo, dy);
      if (iso) addResult(iso, m[0] + "  (" + iso + ")", m.index);
    }
  }
  // Short month name with optional year: "Mar 15, 2026" / "Mar. 15" / "Sep 8"
  const p2 = /\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\.?\s+(\d{1,2})(?:st|nd|rd|th)?(?:,?\s+(\d{4}))?\b/gi;
  while ((m = p2.exec(text))) {
    const mo = MONTHS_SHORT.findIndex(x => x.toLowerCase() === m[1].toLowerCase()) + 1;
    const dy = +m[2];
    if (m[3]) {
      addResult(toISO(+m[3], mo, dy), m[0], m.index);
    } else {
      const iso = resolveYearlessMonthDay(mo, dy);
      if (iso) addResult(iso, m[0] + "  (" + iso + ")", m.index);
    }
  }
  // Day-first with optional year: "15 March 2026" / "18 May"
  const p3 = /\b(\d{1,2})(?:st|nd|rd|th)?\s+(January|February|March|April|May|June|July|August|September|October|November|December)(?:\s+(\d{4}))?\b/gi;
  while ((m = p3.exec(text))) {
    const mo = MONTHS_LONG.findIndex(x => x.toLowerCase() === m[2].toLowerCase()) + 1;
    const dy = +m[1];
    if (m[3]) {
      addResult(toISO(+m[3], mo, dy), m[0], m.index);
    } else {
      const iso = resolveYearlessMonthDay(mo, dy);
      if (iso) addResult(iso, m[0] + "  (" + iso + ")", m.index);
    }
  }
  // Slash notation: "3/15/2026" or "03/15/26"
  const p4 = /\b(\d{1,2})\/(\d{1,2})\/(\d{2,4})\b/g;
  while ((m = p4.exec(text))) {
    const mo = +m[1], dy = +m[2], yr = +m[3];
    if (mo >= 1 && mo <= 12 && dy >= 1 && dy <= 31) {
      const iso = toISO(yr, mo, dy);
      if (iso) addResult(iso, m[0], m.index);
    }
  }
  // Slash notation without year: "4/22"
  const p4b = /\b(\d{1,2})\/(\d{1,2})(?!\/)\b/g;
  while ((m = p4b.exec(text))) {
    const mo = +m[1], dy = +m[2];
    if (mo >= 1 && mo <= 12 && dy >= 1 && dy <= 31) {
      const iso = resolveYearlessMonthDay(mo, dy);
      if (iso) addResult(iso, m[0] + "  (" + iso + ")", m.index);
    }
  }
  // ISO: "2026-03-15"
  const p5 = /\b(20\d{2})-(\d{2})-(\d{2})\b/g;
  while ((m = p5.exec(text))) addResult(m[0], m[0], m.index);
  // Relative weekday: "next Friday" / "this Thursday"
  const p6 = /\b(next|this)\s+(Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday)\b/gi;
  while ((m = p6.exec(text))) {
    const target = DAYS.findIndex(d => d.toLowerCase() === m[2].toLowerCase());
    const d      = new Date(refDate);
    let   delta  = target - d.getDay();
    if (m[1].toLowerCase() === "next" || delta <= 0) delta += 7;
    d.setDate(d.getDate() + delta);
    const iso = d.getFullYear() + "-" + String(d.getMonth()+1).padStart(2,"0") + "-" + String(d.getDate()).padStart(2,"0");
    addResult(iso, m[0] + "  (" + iso + ")", m.index);
  }
  // Weekday + ordinal day: "Tuesday the 29th" / "Tue the 29th" / "Tuesday 29th"
  const p7 = /\b(?:Mon(?:day)?|Tue(?:s(?:day)?)?|Wed(?:nesday)?|Thu(?:rs(?:day)?)?|Fri(?:day)?|Sat(?:urday)?|Sun(?:day)?)\s+(?:the\s+)?(\d{1,2})(?:st|nd|rd|th)\b/gi;
  while ((m = p7.exec(text))) {
    const day = +m[1];
    if (day < 1 || day > 31) continue;
    let found = "";
    for (let i = 0; i <= 12; i++) {
      const y = refDate.getFullYear() + Math.floor((refDate.getMonth() + i) / 12);
      const mo = ((refDate.getMonth() + i) % 12) + 1;
      const iso = toISO(y, mo, day);
      if (!iso) continue;
      const d = new Date(iso + "T12:00:00");
      const refMid = new Date(refDate.getFullYear(), refDate.getMonth(), refDate.getDate(), 12, 0, 0, 0);
      if (d >= refMid) { found = iso; break; }
    }
    if (found) addResult(found, m[0] + "  (" + found + ")", m.index);
  }
  // Bare weekday: "Friday", "by Tue", "ready Wed" — resolve to next future occurrence.
  // Skips matches already covered by p6 (next/this) or p7 (weekday + ordinal day),
  // and skips trailing "wrote:" footers (still possible if trimToCurrentMessage missed one).
  const p8 = /\b(Mon(?:day)?|Tue(?:s(?:day)?)?|Wed(?:nesday)?|Thu(?:rs(?:day)?)?|Fri(?:day)?|Sat(?:urday)?|Sun(?:day)?)\b/gi;
  while ((m = p8.exec(text))) {
    const before = text.slice(Math.max(0, m.index - 10), m.index).toLowerCase();
    if (/\b(next|this|last|on)\s+$/.test(before)) continue;
    const after = text.slice(m.index + m[0].length, m.index + m[0].length + 60);
    if (/^\s+(?:the\s+)?\d{1,2}(?:st|nd|rd|th)\b/.test(after)) continue; // "Tuesday the 29th"
    if (/wrote:/i.test(after) && /^,?\s+\w{3,}\s+\d{1,2}/.test(after)) continue; // "Mon, May 6, 2025 ... wrote:"
    const word   = m[1];
    const target = DAYS.findIndex(d => d.toLowerCase().startsWith(word.toLowerCase().slice(0, 3)));
    if (target < 0) continue;
    const d = new Date(refDate);
    let delta = target - d.getDay();
    if (delta <= 0) delta += 7;
    d.setDate(d.getDate() + delta);
    const iso = d.getFullYear() + "-" + String(d.getMonth()+1).padStart(2,"0") + "-" + String(d.getDate()).padStart(2,"0");
    addResult(iso, m[0] + "  (" + iso + ")", m.index);
  }
  // Sort priority: future dates first (past milestones aren't actionable),
  // then keyword-matched, then chronological. With the top-3 slice in the
  // chip render, future dates naturally crowd out past ones.
  const todayISO = new Date().toISOString().slice(0, 10);
  return results.sort((a, b) => {
    const aFuture = a.iso >= todayISO;
    const bFuture = b.iso >= todayISO;
    if (aFuture !== bFuture) return aFuture ? -1 : 1;
    if (a.hasKeyword !== b.hasKeyword) return a.hasKeyword ? -1 : 1;
    return a.iso.localeCompare(b.iso);
  });
}
// (A duplicate, weaker escHtml used to live here — function-declaration
// hoisting made it silently WIN over the 5-char version defined earlier,
// removing single-quote escaping file-wide. Deleted; one escHtml now.)
async function showDatesView() {
  showView("datesView");
  document.getElementById("milestoneForm").style.display = "none";
  const list = document.getElementById("datesList");
  list.innerHTML = '<p style="color:#64748b;font-size:12px;text-align:center;padding:16px 0;">⏳ Scanning email…</p>';
  try {
    const token = await getToken();
    const html  = await getEmailBodyHtml(token);
    const tmp   = document.createElement("div");
    tmp.innerHTML = html;
    const text = (tmp.innerText || tmp.textContent || "").replace(/\s+/g, " ");
    const dates = extractDueDates(text, emailItem?.dateTimeCreated);
    if (!dates.length) {
      list.innerHTML = '<p style="color:#64748b;font-size:12px;text-align:center;padding:20px 0;">No due dates found in this email.</p>';
      return;
    }
    list.innerHTML = dates.map((d, i) => `
      <div class="date-card">
        <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:5px;">
          <span style="font-size:13px;font-weight:700;color:${d.hasKeyword ? "#60b4ff" : "#e2e8f0"};">${escHtml(d.display)}</span>
          ${d.hasKeyword ? '<span style="font-size:10px;background:#1e3a5f;color:#60b4ff;padding:1px 7px;border-radius:4px;flex-shrink:0;">deadline</span>' : ""}
        </div>
        <div style="font-size:11px;color:#64748b;line-height:1.5;margin-bottom:8px;font-style:italic;">${escHtml(d.ctx)}</div>
        <button class="btn btn-blue" style="padding:5px 12px;font-size:11px;margin-bottom:0;"
          onclick="prefillMilestone('${d.iso}')">➕ Use this date</button>
      </div>
    `).join("");
  } catch(e) {
    list.innerHTML = `<p style="color:#f87171;font-size:12px;">Error: ${escHtml(e.message)}</p>`;
  }
}
function prefillMilestone(iso) {
  document.getElementById("milestoneDate").value = iso;
  document.getElementById("milestoneName").value = getResolvedItemSubject().slice(0, 80);
  document.getElementById("milestoneStatus").className = "status-msg";
  document.getElementById("milestoneStatus").textContent = "";
  const form = document.getElementById("milestoneForm");
  form.style.display = "block";
  form.scrollIntoView({ behavior: "smooth", block: "nearest" });
}
// ── Billable schedule (add-in) ───────────────────────────────────────────────
// Lists the project's billable milestones below New Milestone and lets the user
// adjust due date + % complete (fee is read-only — editing fee amounts belongs to
// the PMS fee-schedule lock). A manual date edit pins dueDateManual so a later PMS
// rebuild won't clobber it, matching the PMS convention.
function renderBillableSchedule() {
  const body = document.getElementById("billableScheduleBody");
  if (!body) return;
  const ms = selectedProject
    ? (selectedProject.milestones || []).filter(m => m.type === "billable" && !m.cancelled)
    : [];
  if (ms.length === 0) {
    body.innerHTML = `<p style="color:var(--text-soft);font-size:12px;margin:0;">No billable milestones. Finalize the fee schedule in PMS first.</p>`;
    return;
  }
  ms.sort((a, b) => String(a.dueDate || "").localeCompare(String(b.dueDate || "")));
  const inStyle = "background:var(--bg);border:1px solid var(--border-strong);border-radius:5px;color:var(--text);padding:4px 6px;font-size:12px;margin:0;";
  body.innerHTML = ms.map(m => {
    const idAttr = String(m.id).replace(/"/g, "&quot;");
    const name = String(m.name || m.phase || "Billable").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    const fee = m.fee ? "$" + Number(m.fee).toLocaleString() : "";
    const pct = Number(m.pctComplete || 0);
    const due = m.dueDate || "";
    return `<div data-mid="${idAttr}" style="margin-bottom:8px;padding:8px;background:var(--surface);border:1px solid var(--border);border-radius:6px;">
      <div style="font-size:12px;font-weight:600;color:var(--text);margin-bottom:6px;">${name}${fee ? ` <span style="color:var(--success);font-weight:700;">${fee}</span>` : ""}</div>
      <div style="display:flex;gap:12px;align-items:center;flex-wrap:wrap;">
        <label style="font-size:11px;color:var(--text-soft);display:flex;align-items:center;gap:4px;">Due <input type="date" data-field="dueDate" value="${due}" style="width:140px;${inStyle}"/></label>
        <label style="font-size:11px;color:var(--text-soft);display:flex;align-items:center;gap:4px;">% Complete <input type="number" min="0" max="100" step="5" data-field="pctComplete" value="${pct}" style="width:64px;${inStyle}"/></label>
      </div>
    </div>`;
  }).join("");
  body.onchange = (ev) => {
    const input = ev.target.closest("input[data-field]");
    if (!input) return;
    const row = input.closest("[data-mid]");
    const mid = row && row.getAttribute("data-mid");
    if (!mid) return;
    const field = input.getAttribute("data-field");
    let value = input.value;
    if (field === "pctComplete") value = Math.max(0, Math.min(100, Number(value) || 0));
    void saveBillableMilestoneField(mid, field, value);
  };
}
async function saveBillableMilestoneField(mid, field, value) {
  if (!selectedProject || !mid) return;
  if (saveLockBusy("billableScheduleStatus")) return;
  _takeSaveLock("saving the billing schedule");
  setStatus("billableScheduleStatus", "info", "⏳ Saving…");
  try {
    // Save the field FIRST, then sync the calendar. The old order created the
    // event before the save — a save failure (version conflict during sweep
    // churn) lost the fresh eventId, so the next date edit created a DUPLICATE
    // event on the firm-wide NYC calendar instead of moving the first one.
    if (field === "dueDate") setStatus("billableScheduleStatus", "info", "⏳ Saving + syncing calendar…");
    await applyLocalChangeAndSave(selectedProject.id, fresh => ({
      ...fresh,
      milestones: (fresh.milestones || []).map(m =>
        m.id === mid
          ? { ...m, [field]: value, ...(field === "dueDate" ? { dueDateManual: true } : {}) }
          : m),
    }));
    let calNote = "";
    if (field === "dueDate" && value) {
      // selectedProject was refreshed by the save above, so this milestone
      // already carries the new date (and its calendarEventId if it has one).
      const m = (selectedProject.milestones || []).find(x => x.id === mid) || {};
      const calRes = await syncMilestoneCalendar(m, selectedProject);
      calNote = calRes.success ? " · calendar synced" : " · calendar sync failed";
      if (calRes.success && calRes.eventId && !m.calendarEventId) {
        // New event — record its id so future edits MOVE it instead of
        // creating another. Best-effort: the milestone itself is saved.
        try {
          await applyLocalChangeAndSave(selectedProject.id, fresh => ({
            ...fresh,
            milestones: (fresh.milestones || []).map(x =>
              x.id === mid ? { ...x, calendarEventId: calRes.eventId } : x),
          }));
        } catch (e2) { console.warn("milestone eventId patch failed:", e2.message); }
      }
    }
    setStatus("billableScheduleStatus", "success", "✓ Updated" + calNote + ".");
  } catch (e) {
    setStatus("billableScheduleStatus", "error", "✗ " + humanizeError(e));
    renderBillableSchedule(); // revert inputs to last saved state
  } finally {
    _releaseSaveLock();
  }
}
function toggleBillableSchedule() {
  const body = document.getElementById("billableScheduleBody");
  const toggle = document.getElementById("billableScheduleToggle");
  if (!body || !toggle) return;
  const isOpen = body.style.display !== "none";
  if (isOpen) {
    body.style.display = "none";
    toggle.textContent = "▸ Billable Schedule";
  } else {
    renderBillableSchedule();
    body.style.display = "block";
    toggle.textContent = "▾ Billable Schedule";
  }
}

function showManualMilestoneForm() {
  showView("datesView");
  // Billable schedule starts collapsed each time (clutter-free); expand to edit.
  const _bsBody = document.getElementById("billableScheduleBody");
  const _bsTog = document.getElementById("billableScheduleToggle");
  if (_bsBody) _bsBody.style.display = "none";
  if (_bsTog) _bsTog.textContent = "▸ Billable Schedule";
  const list = document.getElementById("datesList");
  if (list) list.innerHTML = '<p style="color:#64748b;font-size:12px;text-align:center;padding:16px 0;">Manual mode: enter milestone details below.</p>';
  const defaultDate = new Date();
  const iso = defaultDate.getFullYear() + "-" + String(defaultDate.getMonth() + 1).padStart(2, "0") + "-" + String(defaultDate.getDate()).padStart(2, "0");
  prefillMilestone(iso);
}
async function doSaveMilestone() {
  const name    = document.getElementById("milestoneName").value.trim();
  const dueDate = document.getElementById("milestoneDate").value;
  if (!name)    { setStatus("milestoneStatus", "error", "Please enter a milestone name."); return; }
  if (!dueDate) { setStatus("milestoneStatus", "error", "Please select a date."); return; }
  if (!selectedProject) { setStatus("milestoneStatus", "error", "Select a project first (go back)."); return; }
  if (saveLockBusy("milestoneStatus")) return;
  _takeSaveLock("saving a milestone");
  setStatus("milestoneStatus", "info", "⏳ Saving…");
  try {
    // Build the milestone first; sync calendar; then save via V2 path.
    // Previously this function PATCHed pms_data.projects directly, which
    // post-migration is a dead-end table — every milestone created here was
    // silently lost. Now uses applyLocalChangeAndSave like every other save.
    const milestone = {
      id:          "addin-" + Date.now().toString(36) + Math.random().toString(36).slice(2,6),
      name,
      type:        "non-billable",
      phase:       "",
      dueDate,
      pctComplete: 0,
      fee:         0,
      notes:       "From email: " + getResolvedItemSubject(),
      cancelled:   false,
      ...(emailItem?.itemId ? { sourceItemId: emailItem.itemId } : {}),
      ...(getCurrentSharedMessageId() ? { sourceMessageId: getCurrentSharedMessageId() } : {}),
    };
    // Save FIRST, then create the calendar event, then patch the eventId in.
    // The old order (event first) meant a save failure + user retry produced
    // duplicate all-day events on the firm-wide NYC calendar.
    setStatus("milestoneStatus", "info", "⏳ Saving to project…");
    await applyLocalChangeAndSave(selectedProject.id, fresh => ({
      ...fresh,
      milestones: [...(fresh.milestones || []), milestone],
    }));

    setStatus("milestoneStatus", "info", "⏳ Syncing to calendar…");
    const calResult = await createMilestoneCalendarEvent(milestone, selectedProject);
    if (calResult.success && calResult.eventId) {
      milestone.calendarEventId = calResult.eventId;
      // Best-effort: record the event id so later date edits MOVE this event
      // rather than creating another. The milestone itself is already saved.
      try {
        await applyLocalChangeAndSave(selectedProject.id, fresh => ({
          ...fresh,
          milestones: (fresh.milestones || []).map(m =>
            m.id === milestone.id ? { ...m, calendarEventId: calResult.eventId } : m),
        }));
      } catch (e2) { console.warn("milestone eventId patch failed:", e2.message); }
    }

    const projLabel = (selectedProject.projectNumber ? selectedProject.projectNumber + " — " : "") + selectedProject.name;
    const pep = pickQuip(NEW_MILESTONE_QUIPS);
    const calLabel = calResult.onShared ? "NYC Shared Calendar" : "your personal calendar";
    const successMsg = calResult.success
      ? pep + " Saved to " + projLabel + " · synced to " + calLabel
      : pep + " Saved to " + projLabel + " (calendar sync failed: " + calResult.error + ")";
    setStatus("milestoneStatus", "success", successMsg);
    // Auto-return to the main pane after a beat — staying on a bare status +
    // back button cost an extra click on every milestone save. The success
    // message carries over to the main status slot so it isn't lost.
    setTimeout(() => {
      // Skip if the user already navigated somewhere else in the meantime.
      if (!document.getElementById("datesView")?.classList.contains("active")) return;
      const form = document.getElementById("milestoneForm");
      if (form) form.style.display = "none";
      setStatus("milestoneStatus", "", "");
      showView("mainView");
      setStatus("actionStatus", "success", successMsg);
    }, 1200);
  } catch(e) {
    setStatus("milestoneStatus", "error", "✗ " + humanizeError(e));
  } finally {
    _releaseSaveLock();
  }
}
// ─── PEOPLE PICKER ────────────────────────────────────────────────────────────
// Tracks emails saved as contacts during the current pane session — used to
// mark them with a ✓ when the user returns to the participant list after
// saving, so they can immediately move on to the next person without losing
// their place. Cleared per-email in loadItemContext.
const _sessionSavedContactEmails = new Set();
// Where the contact form should return to on Back / after save. Defaults to the
// participant list; the enrich-from-main shortcut sets it to "mainView" so the
// user lands back where they started with the (now-cleared) nudge.
let _contactReturnView = "peopleView";
// Main-view button click: when the button exists only to enrich the sender from
// their signature, skip the participant list and open their form directly.
// Otherwise behave as before and show the list.
function onAddParticipantClick() {
  const { enrichOnly } = peopleButtonMode();
  if (enrichOnly) {
    const senderAddr = (emailFromAddress || "").trim().toLowerCase();
    const sender = (emailParticipants || []).find(p => (p.emailAddress || "").trim().toLowerCase() === senderAddr);
    if (sender) {
      _contactReturnView = "mainView";
      prefillContactFromParticipant(sender);
      return;
    }
  }
  _contactReturnView = "peopleView";
  showPeopleView();
}
// After a contact save, return where the user came from. From the enrich-from-
// main shortcut that's the main screen; the badge refresh clears the nudge
// (the sender is now in _sessionSavedContactEmails). From the list it's the list,
// preserving the "work through several participants" flow.
function returnAfterContactSave() {
  if (_contactReturnView === "mainView") {
    showView("mainView");
    updatePeopleButtonBadge();
  } else {
    showPeopleView();
  }
}
function showPeopleView() {
  // Rows opened from here return to the list (not main) — the enrich-from-main
  // shortcut overrides this before opening the form.
  _contactReturnView = "peopleView";
  const list = document.getElementById("participantList");
  // Setty staff are managed via the project's Teams tab in PMS — leave them
  // out of the list entirely instead of rendering inert rows.
  const externalRows = (emailParticipants || [])
    .map((p, i) => ({ p, i, st: getParticipantDirectoryStatus(p) }))
    .filter(r => !r.st.internal);
  if (!externalRows.length) {
    list.innerHTML = '<p style="font-size:12px;color:var(--text-soft);">No external participants on this email.</p>';
  } else {
    const labelColor = { From: "#c50f1f", To: "#0f6cbd", CC: "#0e6d5c", Required: "#0f6cbd", Optional: "#616161", Organizer: "#c50f1f" };
    const labelBg    = { From: "#fde7e9", To: "#eaf3fb", CC: "#e0f5f0", Required: "#eaf3fb", Optional: "#f3f2f1", Organizer: "#fde7e9" };
    // Sort the people worth capturing to the top: unknown first, then known-
    // globally-but-new-to-this-project, then fully filed. Stable within
    // groups (From/To/CC order preserved via original index).
    const rows = externalRows;
    const rank = r => r.st.isNew ? 0 : (r.st.globalHit && !r.st.inProject && !r.st.sessionSaved ? 1 : 2);
    rows.sort((a, b) => rank(a) - rank(b) || a.i - b.i);
    list.innerHTML = rows.map(({ p, i, st }) => {
      const fullyFiled = st.sessionSaved || st.inProject;
      let statusHtml = "";
      if (st.sessionSaved) {
        statusHtml = '<span class="pill added">✓ Added</span>';
      } else if (st.inProject) {
        statusHtml = '<span class="pill added" title="Already in this project\'s directory">✓ On project</span>';
      } else if (st.globalHit) {
        const company = escHtml(st.globalHit.client?.name || "directory");
        statusHtml = `<span class="pill added company" title="Already in the global directory under ${company}">✓ ${company}</span>`
          + (selectedProject
            ? `<button type="button" class="quick-add-proj" data-idx="${i}" title="Add to ${escHtml(selectedProject.name || "this project")}'s directory — no retyping">+ project</button>`
            : "");
      } else {
        statusHtml = '<span class="pill" style="background:var(--primary);color:#fff;" title="Not in any directory yet — click the row to add">+ Add</span>';
      }
      return `
      <div class="participant-row${fullyFiled ? ' added' : ''}" data-idx="${i}"${fullyFiled ? ' style="opacity:0.8;"' : ''}>
        <div class="participant-id">
          <div style="font-size:13px;font-weight:600;color:var(--text);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">
            ${escHtml(p.displayName || p.emailAddress)}
          </div>
          ${p.displayName && p.displayName !== p.emailAddress ? `<div style="font-size:11px;color:var(--text-soft);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">
            ${escHtml(p.emailAddress || "")}
          </div>` : ""}
        </div>
        ${statusHtml}
        <span class="pill" style="background:${labelBg[p.label]||'var(--surface-2)'};color:${labelColor[p.label]||'var(--text-soft)'};">
          ${escHtml(p.label || "")}
        </span>
      </div>`;
    }).join("");
    list.querySelectorAll(".participant-row").forEach(el => {
      // data-idx is the participant's index in emailParticipants (assigned
      // before the internal-staff filter), so lookups stay correct.
      el.onclick = () => prefillContactFromParticipant(emailParticipants[+el.dataset.idx]);
    });
    list.querySelectorAll(".quick-add-proj").forEach(btn => {
      btn.onclick = (e) => {
        e.stopPropagation();
        quickAddToProjectDirectory(+btn.dataset.idx, btn);
      };
    });
    // Nudge: the sender is already filed but their record has neither title nor
    // phone — this email's signature can fill both in one tap. Skipped when
    // another action just posted a status (e.g. quick-add success).
    const senderRec = senderNeedsEnrichment();
    const statusEl = document.getElementById("peopleStatus");
    if (senderRec && statusEl && !statusEl.textContent) {
      setStatus("peopleStatus", "info", "💡 " + (senderRec.name || emailFrom || "The sender") + "'s saved contact has no title or phone — tap their row to fill it from this email's signature.");
    }
  }
  updatePeopleButtonBadge();
  showView("peopleView");
}

// One-click "+ project": the person is already in the global directory, so
// copy their existing record into the selected project's directory without
// making the user re-type anything on the contact form.
async function quickAddToProjectDirectory(idx, btnEl) {
  const p = emailParticipants[idx];
  const hit = findGlobalContact(p?.emailAddress || "");
  if (!hit || !selectedProject) return;
  if (btnEl) { btnEl.disabled = true; btnEl.textContent = "adding…"; }
  const ct = hit.contact;
  const dirEntry = {
    id: uid(),
    name: ct.name || p.displayName || "",
    title: ct.title || "",
    email: ct.email || p.emailAddress || "",
    phone: ct.phone || "",
    company: hit.client?.name || "",
    type: "Other",
    addedAt: new Date().toISOString(),
    addedBy: msalAccount?.username || "",
    addedFromEmail: emailItem?.itemId || "",
    notes: "",
  };
  const emailLc = (dirEntry.email || "").toLowerCase();
  try {
    await applyLocalChangeAndSave(selectedProject.id, fresh => {
      const dir = fresh.directory || [];
      if (emailLc && dir.some(d => (d.email || "").toLowerCase() === emailLc)) return fresh;
      return { ...fresh, directory: [...dir, dirEntry] };
    });
    setStatus("peopleStatus", "success", "✓ Added " + (dirEntry.name || dirEntry.email) + " to " + (selectedProject.name || "project") + " directory.");
    // Re-render: applyLocalChangeAndSave updated selectedProject locally, so
    // the row flips to "✓ On project" and re-sorts on its own.
    showPeopleView();
  } catch (e) {
    if (btnEl) { btnEl.disabled = false; btnEl.textContent = "+ project"; }
    setStatus("peopleStatus", "error", "✗ " + humanizeError(e));
  }
}
function prefillContactFromParticipant(p) {
  const matchedClient = getClientByEmail(p.emailAddress || "");
  // Known contact → show what's already on file, so opening the form doubles
  // as a record check. Signature parsing then fills only what's still blank.
  const existing = findGlobalContact(p.emailAddress || "")?.contact || null;
  document.getElementById("contactName").value    = existing?.name  || p.displayName || "";
  document.getElementById("contactTitle").value   = existing?.title || "";
  document.getElementById("contactCompany").value = matchedClient?.name || "";
  document.getElementById("contactEmail").value   = p.emailAddress || "";
  document.getElementById("contactPhone").value   = existing?.phone || "";
  setStatus("contactStatus", "", "");
  maybePrefillFromSignature(p);
  showView("contactView");
}

// ── SIGNATURE PARSING (title + phone prefill) ────────────────────────────────
// When the person being added is the SENDER, their signature block is at the
// bottom of this email — scrape title and phone from it so the contact form
// is a confirm, not a typing exercise. To/CC participants are skipped: their
// signatures only appear in quoted history (if at all), and pulling a title
// from the wrong person's signature is worse than leaving the field blank.
function maybePrefillFromSignature(p) {
  const pAddr = (p?.emailAddress || "").trim().toLowerCase();
  const senderAddr = (emailFromAddress || "").trim().toLowerCase();
  if (!pAddr || pAddr !== senderAddr) return;
  const item = emailItem;
  void (async () => {
    const bodyText = await getBodyTextReliable(item);
    if (bodyText === null) { console.info("[signature] body unavailable after retries — prefill skipped"); return; }
    if (emailItem !== item) return; // pinned pane switched emails mid-fetch
    // Bail if the form has moved on to a different person meanwhile.
    const emailField = document.getElementById("contactEmail");
    if (!emailField || (emailField.value || "").trim().toLowerCase() !== pAddr) return;
    const company = document.getElementById("contactCompany")?.value || "";
    const sig = parseSenderSignature(bodyText, p.displayName || emailFrom || "", company);
    const titleEl = document.getElementById("contactTitle");
    const phoneEl = document.getElementById("contactPhone");
    if (sig.title && titleEl && !titleEl.value.trim()) titleEl.value = sig.title;
    if (sig.phone && phoneEl && !phoneEl.value.trim()) phoneEl.value = sig.phone;
  })();
}

// Job-title vocabulary for the fallback scan. AEC-heavy on purpose — extend
// this list if a common title at your consultants/GCs slips through.
const SIGNATURE_TITLE_WORDS = /\b(engineer|architect|manager|director|principal|president|vice president|associate|designer|coordinator|administrator|estimator|superintendent|partner|owner|founder|specialist|consultant|surveyor|planner|drafter|technician|officer|executive|chief|lead|vp|ceo|coo|cfo|pm|leed)\b/i;
const SIGNATURE_PHONE_RE = /(\+?\d{1,2}[\s.\-])?(\(\d{3}\)|\d{3})[\s.\-]?\d{3}[\s.\-]?\d{4}(\s?(x|ext\.?)\s?\d{1,5})?/;

function parseSenderSignature(bodyText, senderName, companyName) {
  const out = { title: "", phone: "" };
  let text = (bodyText || "").replace(/\r\n/g, "\n");
  // Only the current message — signatures in quoted history belong to other
  // people (or older versions of this one).
  const cut = text.search(/\n\s*(From:|-{3,}\s*Original Message|On .{10,80} wrote:)/i);
  if (cut > 0) text = text.slice(0, cut);
  // Signature = the tail of the message.
  const lines = text.split("\n").map(l => l.trim()).filter(Boolean).slice(-15);
  if (!lines.length) return out;

  const companyLc = (companyName || "").trim().toLowerCase();
  const nameTokens = (senderName || "").toLowerCase().split(/[\s,]+/).filter(t => t.length > 1 && !/^(jr|sr|ii|iii|iv|pe|aia|leed)\.?$/.test(t));
  const isNameLine  = l => { const lc = l.toLowerCase(); return nameTokens.length >= 1 && nameTokens.filter(t => lc.includes(t)).length >= Math.min(2, nameTokens.length); };
  const isNoiseLine = l => /@/.test(l) || /\b(www\.|https?:)/i.test(l) || SIGNATURE_PHONE_RE.test(l);
  const isCompanyLine = l => !!companyLc && l.toLowerCase().includes(companyLc);
  const titleOk = l => l.length >= 3 && l.length <= 70 && /[a-z]/i.test(l) && !isNoiseLine(l) && !isCompanyLine(l) && !isNameLine(l);
  // Multi-part lines ("Senior PM | RPH Architects") — judge each segment.
  const titleFromLine = l => {
    for (const seg of l.split(/\s*[|•·]\s*/)) {
      if (titleOk(seg)) return seg.trim();
    }
    return "";
  };

  // Primary: the line right after the sender's name in the signature block
  // (Name / Title / Company is the overwhelmingly common layout). Search from
  // the bottom up so a "Hi Bob," greeting line can't be mistaken for the sig.
  for (let i = lines.length - 1; i >= 0 && !out.title; i--) {
    if (!isNameLine(lines[i])) continue;
    for (const next of [lines[i + 1], lines[i + 2]]) {
      if (!next) break;
      const t = titleFromLine(next);
      if (t) { out.title = t; break; }
    }
    break; // bottom-most name line is the signature; don't keep walking up
  }
  // Fallback: any tail line that uses job-title vocabulary.
  if (!out.title) {
    for (const l of lines) {
      const t = titleFromLine(l);
      if (t && SIGNATURE_TITLE_WORDS.test(t)) { out.title = t; break; }
    }
  }

  // Phone: prefer cell/mobile, then direct, then anything. Label is whatever
  // short tag precedes the number ("C:", "Cell", "M.", "Direct") — a line can
  // carry several numbers ("T 212… | C 917…"), so every match is scored.
  let best = null;
  for (const l of lines) {
    const re = new RegExp(SIGNATURE_PHONE_RE.source, "g");
    let m;
    while ((m = re.exec(l)) !== null) {
      const prefix = l.slice(0, m.index).toLowerCase();
      const score = /\b(c|cell|m|mob|mobile)[.: )]*$/.test(prefix) ? 3
                  : /\b(d|direct|dd)[.: )]*$/.test(prefix) ? 2 : 1;
      if (!best || score > best.score) best = { value: m[0].trim(), score };
    }
  }
  if (best) out.phone = best.value;
  return out;
}
function projectPmsUrl(project) {
  if (!project) return "";
  if (project.pmsUrl) {
    // Normalize legacy links to the current hosted PMS path.
    return project.pmsUrl
      .replace("https://settypms.com/", "https://smartias.github.io/setty-pms/SettyPMS/");
  }
  if (project.slug) return PMS_PROJECT_BASE_URL + encodeURIComponent(project.slug);
  if (project.id) return PMS_PROJECT_BASE_URL + encodeURIComponent(project.id);
  return PMS_DASHBOARD_URL;
}
// Hide the SharePoint, OneNote and Teams actions for a project that has none of that
// set up, so nobody clicks into a dead end. All three read fields that
// _stripProjectForCache already keeps. With no project selected nothing is hidden
// (the buttons show disabled, as before) so the layout does not jump when one is picked.
// Hiding uses the .integration-off class, separate from .disabled and style.display,
// which applyPipelineUiRules / applyEmailFlowEmphasis / refreshEmailSavedIndicator own.
function updateIntegrationButtons() {
  const p = selectedProject;
  const off = (el, hide) => { if (el) el.classList.toggle("integration-off", !!hide); };
  const noSp    = !!p && !p.projectFolderUrl;
  const noNote  = !!p && !(p.teamsOneNoteNotebookId || p.oneNoteNotebookId);
  const noTeams = !!p && !p.teamsChannelId;
  off(document.getElementById("saveSpBtn"), noSp);
  // The row and caption exist only for the SharePoint button (Save to Project is retired
  // and hidden), so they go with it. The "no SharePoint folder" hint stays visible.
  off(document.querySelector(".save-row"), noSp);
  off(document.querySelector(".save-row-caption"), noSp);
  off(document.getElementById("logNoteBtn"), noNote);
  off(document.getElementById("sendToTeamsBtn"), noTeams);
}
function spFolderHintWanted(project) {
  return !!project && isProjectAwarded(project) && !project.projectFolderUrl;
}
function updateProjectQuickLinks() {
  const spBtn = document.getElementById("openSpFolderBtn");
  const wrap = document.getElementById("projectQuickLinks");
  const spHint = document.getElementById("projectSpFolderHint");
  if (!spBtn) return;
  spBtn.disabled = !selectedProject?.projectFolderUrl;
  const expBtn = document.getElementById("openExplorerBtn");
  if (expBtn) expBtn.disabled = !selectedProject?.projectFolderUrl;
  const askBtn = document.getElementById("askClaudeBtn");
  if (askBtn) askBtn.disabled = !selectedProject;
  if (wrap) wrap.style.display = selectedProject ? "grid" : "none";
  // Pre-emptive hint when the selected project has no SharePoint folder yet.
  // Catches the user before they click "Save to SharePoint" and hit the
  // existing block-on-click error. AWARDED projects only: a pipeline project
  // gets its project folder at award, so on a pursuit the hint is noise.
  if (spHint) {
    spHint.style.display = spFolderHintWanted(selectedProject) ? "block" : "none";
  }
  updateIntegrationButtons();
  applyPipelineUiRules();
}
// `tab` (optional) is a PMS tab name, e.g. "QA Reviews": the PMS reads
// #project:<id>:tab:<encoded name> and opens the project on that tab (an older
// PMS build just opens the project). Only added to a #project: link; a legacy
// pmsUrl or the dashboard fallback opens as it is.
function openSelectedProjectInPms(tab) {
  if (!selectedProject) { setStatus("actionStatus", "error", "Select a project first."); return; }
  let url = projectPmsUrl(selectedProject);
  if (!url) { setStatus("actionStatus", "error", "No PMS URL is available for this project."); return; }
  if (typeof tab === "string" && tab && /#project:[^:]+$/.test(url)) url += ":tab:" + encodeURIComponent(tab);
  openExternalUrl(url);
}
function openSelectedProjectSpFolder() {
  if (!selectedProject) { setStatus("actionStatus", "error", "Select a project first."); return; }
  if (!selectedProject.projectFolderUrl) { setStatus("actionStatus", "error", "No SharePoint folder URL is set on this project."); return; }
  openExternalUrl(selectedProject.projectFolderUrl);
}
// The project's LOCAL synced folder. The task pane can only open http/https
// (openBrowserWindow rejects custom protocols), so this routes through the
// PMS's bridge page, which fires the settypms: handler from the real browser.
// Machines without the handler get the bridge page's setup pointers and
// copy-path fallback instead of a dead end.
function openSelectedProjectExplorer() {
  if (!selectedProject) { setStatus("actionStatus", "error", "Select a project first."); return; }
  if (!selectedProject.projectFolderUrl) { setStatus("actionStatus", "error", "No SharePoint folder URL is set on this project."); return; }
  // Same folder-name extraction as the filing paths: last URL segment,
  // tolerant decode (folder names legitimately carry a literal %).
  const name = safeDecodeFolderUrl(String(selectedProject.projectFolderUrl).replace(/\/+$/, "").split("/").pop() || "").trim();
  if (!name) { setStatus("actionStatus", "error", "Could not read the folder name from this project's SharePoint URL."); return; }
  openExternalUrl("https://smartias.github.io/setty-pms/explorer-bridge/open.html?folder=" + encodeURIComponent(name));
}
// Ask Claude menu — mirrors the PMS jobcard's AskClaudeMenu, scoped to what
// makes sense inside Outlook: briefing, respond-to-THIS-email (the add-in's
// advantage: it knows the open message), meeting prep, open items log,
// billing sheet.
// Proposal drafting stays in the PMS Scope tab. Each entry is a prefilled
// claude.ai/new URL whose first line is the trigger phrasing of the matching
// claude.ai skill; still just the $0 URL hand-off pattern.
// The reads Claude saved beside an email's attachments ("Claude read -
// <date>.md", written by the chat the card's link opens), newest first. Pure
// (claudeReadOnCard.test.mjs). children: the folder's Graph items.
function claudeReadFiles(children) {
  return (children || [])
    .filter(c => c && !c.folder && /^claude read\b.*\.md$/i.test(String(c.name || "")))
    .map(c => ({ name: c.name, webUrl: c.webUrl || "", at: c.lastModifiedDateTime || c.createdDateTime || "" }))
    .sort((a, b) => String(b.at).localeCompare(String(a.at)));
}
// What the saved-email card says about them: "" when there are none.
function claudeReadLabel(files) {
  if (!files || !files.length) return "";
  const d = files[0].at ? new Date(files[0].at) : null;
  const day = d && !isNaN(d) ? " " + d.toLocaleDateString("en-US", { month: "short", day: "numeric", year: "numeric" }) : "";
  return "📝 Claude's read is saved" + day + (files.length > 1 ? " (" + files.length + " reads)" : "") + ": open it →";
}
// Looks in the email's own SharePoint folder. A failed look leaves the card
// as it was (it is only a look); the reason goes to the console.
const _claudeReads = new Map(); // spFolderUrl -> { at, files }
const CLAUDE_READ_MS = 60000;
async function loadClaudeReads(project, spFolderUrl, force) {
  const hit = _claudeReads.get(spFolderUrl);
  if (!force && hit && Date.now() - hit.at < CLAUDE_READ_MS) return hit.files;
  try {
    const { driveId, libraryUrl } = await resolveSpIdsFor(project);
    const path = spDrivePath(spFolderUrl, libraryUrl);
    if (!path) return [];
    const res = await graphFetch("GET", "/drives/" + driveId + "/root:/" + encodeDrivePath(path) + ":/children?$select=name,webUrl,folder,lastModifiedDateTime&$top=200");
    const files = claudeReadFiles(res && res.value);
    _claudeReads.set(spFolderUrl, { at: Date.now(), files });
    return files;
  } catch (e) {
    console.warn("[claude read] could not list the email folder:", e && e.message);
    return hit ? hit.files : [];
  }
}
// The file a saved read becomes: "Claude read - <the day it was saved>.md" in
// the person's own date, and " (2)", " (3)" when that name is taken. Never
// the name of a file already in the folder. Pure (claudeReadOnCard.test.mjs).
function claudeReadFileName(createdAt, takenNames) {
  const d = createdAt ? new Date(createdAt) : new Date();
  const ok = d && !isNaN(d) ? d : new Date();
  const day = ok.getFullYear() + "-" + String(ok.getMonth() + 1).padStart(2, "0") + "-" + String(ok.getDate()).padStart(2, "0");
  const taken = new Set((takenNames || []).map(n => String(n || "").toLowerCase()));
  const base = "Claude read - " + day;
  for (let n = 1; n < 50; n++) {
    const name = base + (n > 1 ? " (" + n + ")" : "") + ".md";
    if (!taken.has(name.toLowerCase())) return name;
  }
  return base + " (" + Date.now() + ").md";
}
// Reads Claude saved for this email (the connector's save_email_read, table
// pms_email_reads) that are not in SharePoint yet: write each one into the
// email's folder with the person's own access and mark the row filed. The
// connector cannot do this itself (its SharePoint consent is read-only).
// Never replaces a file: the name is checked against the folder first and the
// upload itself is conflictBehavior=fail. Returns { filed, waiting }: waiting
// counts reads that are saved in the PMS but could not be filed just now.
const _claudeReadFiling = new Map(); // spFolderUrl -> the filing in flight
function fileSavedClaudeReads(card) {
  const running = _claudeReadFiling.get(card.spFolderUrl);
  if (running) return running;
  const run = (async () => {
    let rows = [];
    try {
      const res = await fetchWithRetry(SUPABASE_URL + "/rest/v1/pms_email_reads?sp_folder_url=eq." + encodeURIComponent(card.spFolderUrl) +
        "&filed_at=is.null&select=id,body,created_at&order=created_at.asc&limit=10", { headers: SB_HEADERS }, { label: "claude reads" });
      if (!res.ok) return { filed: 0, waiting: 0 }; // the table is not there yet, or no access: nothing to file
      rows = await res.json();
    } catch (e) { console.warn("[claude read] could not ask the PMS for saved reads:", e && e.message); return { filed: 0, waiting: 0 }; }
    if (!rows || !rows.length) return { filed: 0, waiting: 0 };
    let filed = 0;
    try {
      const { driveId, libraryUrl } = await resolveSpIdsFor(card.project);
      const path = spDrivePath(card.spFolderUrl, libraryUrl);
      if (!path) throw new Error("could not read the folder's path from its link");
      const listing = await graphFetch("GET", "/drives/" + driveId + "/root:/" + encodeDrivePath(path) + ":/children?$select=name&$top=200");
      if (!listing) throw new Error("the email's folder was not found in SharePoint");
      const taken = (listing.value || []).map(c => c.name);
      const token = await getToken();
      let who = "";
      try { who = (_settyAuth.email && _settyAuth.email()) || ""; } catch (e) { /* filed_by stays blank */ }
      for (const row of rows) {
        const name = claudeReadFileName(row.created_at, taken);
        const put = await fetchWithRetry("https://graph.microsoft.com/v1.0/drives/" + driveId + "/root:/" + encodeDrivePath(path + "/" + name) +
          ":/content?@microsoft.graph.conflictBehavior=fail", {
          method: "PUT", headers: { "Authorization": "Bearer " + token, "Content-Type": "text/markdown" },
          body: String(row.body || "") + "\n",
        }, { label: "graph upload " + name });
        if (!put.ok) throw new Error("SharePoint answered " + put.status + " for " + name);
        let item = null;
        try { item = await put.json(); } catch (e) { /* the file is there; the link is optional */ }
        taken.push(name);
        filed++;
        const mark = await fetchWithRetry(SUPABASE_URL + "/rest/v1/pms_email_reads?id=eq." + encodeURIComponent(row.id) + "&filed_at=is.null", {
          method: "PATCH", headers: SB_HEADERS,
          body: JSON.stringify({ filed_at: new Date().toISOString(), filed_by: who, file_name: name, file_url: (item && item.webUrl) || "" }),
        }, { label: "claude read filed" });
        // The file is in SharePoint but the PMS does not know: stop, so the
        // next look does not file the same read a second time unnoticed.
        if (!mark.ok) throw new Error("the read was filed as " + name + ", but the PMS did not record that (" + mark.status + ")");
      }
    } catch (e) {
      console.warn("[claude read] could not file a saved read:", e && e.message);
      try { window.settyReportError?.(e, "file Claude's saved read to SharePoint"); } catch (e2) { /* reporting is best effort */ }
      return { filed, waiting: rows.length - filed, error: (e && e.message) || "unknown" };
    }
    return { filed, waiting: 0 };
  })();
  _claudeReadFiling.set(card.spFolderUrl, run);
  run.then(() => _claudeReadFiling.delete(card.spFolderUrl), () => _claudeReadFiling.delete(card.spFolderUrl));
  return run;
}
// Draws (or hides) the card's "Claude's read is saved" link. key guards
// against the person having moved to another email while SharePoint answered.
let _claudeReadCard = null; // { key, project, spFolderUrl } of the card on screen
async function refreshClaudeReadLink(force) {
  const el = document.getElementById("scClaudeReadLink");
  const readEl = document.getElementById("scReadAttachmentsLink");
  const card = _claudeReadCard;
  if (!el) return;
  if (!card) { el.style.display = "none"; el.onclick = null; return; }
  // First file any read the connector saved for this email, then look.
  const now = Date.now();
  let filing = { filed: 0, waiting: 0 };
  if (force || !card.askedAt || now - card.askedAt > CLAUDE_READ_MS) {
    card.askedAt = now;
    filing = await fileSavedClaudeReads(card);
    card.waiting = filing.waiting;
  }
  const files = await loadClaudeReads(card.project, card.spFolderUrl, force || filing.filed > 0);
  if (_claudeReadCard !== card) return;
  const label = claudeReadLabel(files);
  if (card.waiting) {
    // Saved in the PMS, not in SharePoint: say so, and a press tries again.
    el.textContent = "📝 Claude's read is saved in the PMS, but could not be filed to SharePoint. Try again →";
    el.style.display = "flex";
    el.onclick = (e) => { e.preventDefault(); void refreshClaudeReadLink(true); };
  }
  else if (!label) { el.style.display = "none"; el.onclick = null; }
  else {
    el.textContent = label;
    el.style.display = "flex";
    el.onclick = (e) => { e.preventDefault(); if (files[0].webUrl) openExternalUrl(files[0].webUrl); else openExternalUrl(card.spFolderUrl); };
  }
  if (readEl) readEl.textContent = (label || card.waiting) ? "📎 Have Claude read the attachments again →" : "📎 Have Claude read the attachments →";
}
// The sentence that tells Claude which email is open (read mode only).
function openEmailLead() {
  // Current email context. Read mode only: compose items expose subject as an
  // async OBJECT, not a string — same guard as the compose-subject crash fixes.
  let emailLead = "I'll paste the email or chain below, or give you the sender and subject so you " +
    "can find it in the project's filed email history.";
  try {
    const item = Office.context.mailbox.item;
    const subj = item && typeof item.subject === "string" ? item.subject.trim() : "";
    if (subj) {
      const fromName = (item.from && (item.from.displayName || item.from.emailAddress)) || "";
      const recvd = item.dateTimeCreated ? new Date(item.dateTimeCreated).toISOString().slice(0, 10) : "";
      emailLead = "The email is \"" + subj + "\"" + (fromName ? " from " + fromName : "") +
        (recvd ? ", dated " + recvd : "") + ". Find it and the rest of its thread in the " +
        "project's filed email history (search the subject with RE/FW stripped); if it isn't " +
        "filed I'll paste it.";
    }
  } catch (e) { /* keep the generic lead */ }
  return emailLead;
}
// The "read this email's attachments" chat for the open email (the saved-email
// card's link). Signature pictures are left out of the list.
function attachmentsReadUrl(project) {
  const label = (project.projectNumber ? project.projectNumber + " " : "") + (project.name || "this project");
  let names = [];
  try { names = proposalAttachmentPlan(openEmailAttachmentNames(emailItem), [], SIGNATURE_IMAGE_NAME_RE).toUpload; } catch (e) { /* the prompt works without the names */ }
  return "https://claude.ai/new?q=" + encodeURIComponent(attachmentReadPromptLines(label, openEmailLead(), names).join("\n"));
}
// "Have Claude read the attachments" (the saved-email card, awarded projects): Claude
// opens the attachments filed with the email and says what each one is and
// what it asks of us, then saves that read with the connector's
// save_email_read (one row in pms_email_reads). The connector cannot write to
// SharePoint in production, so THIS pane files the read beside the
// attachments as "Claude read - <date>.md" (fileSavedClaudeReads). Pure
// (askClaudeAttachments.test.mjs).
// names: the open email's file attachments, signature pictures already out.
function attachmentReadPromptLines(label, emailLead, names) {
  const list = (names || []).map(n => String(n || "").trim()).filter(Boolean).slice(0, 15);
  return [
    "Read the attachments on an email for " + label + " and tell me what they are and what needs doing.",
    "",
    emailLead,
    list.length ? "Its attachments: " + list.join("; ") + "." : "",
    "",
    "Use the Setty PMS connector: find the email with search_emails and open it with read_email, " +
    "then read every filed attachment end to end with read_document (view_drawing for a drawing). " +
    "If read_email says an attachment was not filed, name it and tell me to press Save to " +
    "SharePoint on that email in Outlook, or to attach the file here; do not guess at its contents.",
    "",
    "Then give me, for each attachment: what it is (and its date or revision), what it changes or " +
    "asks of Setty, and any date it sets. After that: what needs action and by when, and how it " +
    "fits what the project record already has (an open RFI or submittal, a meeting decision, the " +
    "current drawing set). Flag anything touching scope, fee, schedule or construction cost for " +
    "my judgment. Quote the page or sheet for each point, and say \"not stated\" where a document " +
    "is silent. If read_email lists earlier reads of this email (claudeReads), or its folder holds a " +
    "\"Claude read\" file, read them first and say what is new.",
    "",
    "Two kinds of attachment belong in a PMS log, and logging is my decision. If an attachment is " +
    "REVIEW COMMENTS on Setty's drawings or specifications (an agency, owner, architect or peer " +
    "comment log, a DrChecks export, a marked-up set), say so, with who the comments are from, " +
    "which set they are on and how many there are, and ask me whether to log them in the project's " +
    "QA log. If an attachment is a CONSTRUCTION COST ESTIMATE, say so, with who prepared it, its " +
    "date, the phase it prices and its total, and ask me whether to review and log it. Ask each " +
    "as a plain yes or no question at the end of your answer and log nothing until I say yes. On " +
    "yes: comments go in with record_qa_findings (kind \"comment-log\", one row per comment, the " +
    "reviewer's words unchanged); a cost estimate starts with get_cost_estimate_packet and follows " +
    "the cost estimate review from there. Whatever I answer, name those attachments in the saved " +
    "read below as \"comments, not logged yet\" or \"cost estimate, not logged yet\" (or as logged), " +
    "so the next person knows.",
    "",
    "Last, save your read so it is there next time: save_email_read with the email's recordId and " +
    "the read as Markdown, starting with the email's subject, sender and date and the names of the " +
    "files you read. The Outlook pane then files it beside the attachments as a \"Claude read\" file " +
    "the next time I open that email there. If the save is refused, say so and give me the read here. " +
    "Apart from that read, and a log I said yes to above, change nothing: do not call " +
    "upload_document, do not log or change anything else in the PMS, and do not touch any file.",
  ].filter((l, i, arr) => l !== "" || arr[i - 1] !== "");
}
function buildAskClaudeMenuEntries() {
  const project = selectedProject;
  const label = (project.projectNumber ? project.projectNumber + " " : "") + (project.name || "this project");
  const promptUrl = lines => "https://claude.ai/new?q=" + encodeURIComponent(lines.join("\n"));

  const emailLead = openEmailLead();

  const emailResponseUrl = () => promptUrl([
    "Help me respond to an email on " + label + ".",
    "",
    emailLead,
    "",
    "Before drafting, reconstruct the thread with the Setty PMS connector: read the earlier " +
    "messages (especially the last one we sent) and check whether someone already replied. " +
    "Pull the record behind the topic: meeting minutes decisions, RFIs or submittals, and any " +
    "documents it references. Then give me: what they're actually asking, the relevant history " +
    "with sources, a recommended reply I can edit and send myself, and next steps beyond the " +
    "reply. Flag anything touching scope, fee, or schedule commitments for my judgment " +
    "instead of answering it for me.",
  ]);

  const meetingPrepUrl = () => promptUrl([
    "Prep me for my next meeting on " + label + ".",
    "",
    "Use the Setty PMS connector. Find the most recent meeting minutes for this project " +
    "(search by content, not folder path), read the recent email threads behind each likely " +
    "agenda item, and check open RFIs, submittals, action items, and upcoming milestones. " +
    "Then give me a meeting prep brief: where each item stands with sources cited, decisions " +
    "already made, open questions to raise in the meeting, and anything carried from the last " +
    "meeting that could get dropped. If you can't find evidence on something, say \"no record " +
    "found\" rather than guessing.",
  ]);

  const openItemsUrl = () => promptUrl([
    "Prepare the open items and design assumptions log for " + label + " ahead of our next deliverable.",
    "",
    "Use the Setty PMS connector: pull the open action items and anything assumed or awaited " +
    "from other disciplines in the recent emails and meeting notes. Check the project files too: " +
    "coordination drawings received, client comment files, and our latest outgoing drawing set. " +
    "This is a design-coordination log, so leave out RFIs and submittals. If a log was issued " +
    "before, update that one (same item numbers) and use the newest files to bring each item's " +
    "status up to date. Produce the standard Setty Open Items & Design Assumptions Log workbook.",
  ]);

  const billingUrl = () => promptUrl([
    "Build the billing sheet for " + label + ".",
    "",
    "Use the Setty PMS connector: start with the project's billing record, then read the " +
    "contract and filed emails for what the client requires of an invoice (content, format, " +
    "where and when it goes, any changes they asked for). Cover the work completed this cycle, " +
    "the hours position on any hourly or not-to-exceed work, unpaid invoices, and additional " +
    "services or change orders the client has not approved. Name the source of every line and " +
    "mark anything you could not find as NOT FOUND IN THE RECORD rather than guessing. I may " +
    "paste or attach the aging report or a timesheet export if amounts or hours matter.",
  ]);
  const entries = [
    { icon: "💬", title: "Ask about this job", desc: "Briefing: what needs attention, risks, next steps", url: () => jobcardAskUrl },
    { icon: "✉️", title: "Help me respond to this email", desc: "Thread history, recommended reply, next steps", url: emailResponseUrl },
    { icon: "📅", title: "Prep my next meeting", desc: "Per-item status, decisions, open questions, sources", url: meetingPrepUrl },
    { icon: "✅", title: "Build the open items log", desc: "Assumptions and awaited items for the next deliverable", url: openItemsUrl },
    { icon: "🧾", title: "Build the billing sheet", desc: "Invoice instructions, work this cycle, unpaid invoices, unapproved changes", url: billingUrl },
  ];
  // Work-in-the-folder — the one entry that is NOT a chat. Mirrors the PMS
  // jobcard: routes through the bridge page (task panes can only open https)
  // with verb=cowork, which fires settypms:cowork → a Claude Code session IN
  // the synced project folder. Same folder-name extraction as
  // openSelectedProjectExplorer; machines without the handler get the bridge
  // page's setup pointers instead of a dead end.
  const coworkName = safeDecodeFolderUrl(String(project.projectFolderUrl || "").replace(/\/+$/, "").split("/").pop() || "").trim();
  if (coworkName) entries.push({
    icon: "📁", title: "Work in the project folder",
    desc: "Opens Claude Code inside the synced folder to work on the actual files",
    url: () => "https://smartias.github.io/setty-pms/explorer-bridge/open.html?verb=cowork&folder=" + encodeURIComponent(coworkName),
  });
  return entries;
}

function closeAskClaudeMenu() {
  const m = document.getElementById("askClaudeMenu");
  if (m) m.remove();
  document.removeEventListener("mousedown", askClaudeMenuAway, true);
}
function askClaudeMenuAway(e) {
  const m = document.getElementById("askClaudeMenu");
  if (m && !m.contains(e.target) && e.target.id !== "askClaudeBtn") closeAskClaudeMenu();
}

function askClaudeAboutSelectedProject() {
  if (!selectedProject || !jobcardAskUrl) { setStatus("actionStatus", "error", "Select a project first."); return; }
  if (document.getElementById("askClaudeMenu")) { closeAskClaudeMenu(); return; }
  const btn = document.getElementById("askClaudeBtn");
  const rect = btn.getBoundingClientRect();
  const menu = document.createElement("div");
  menu.id = "askClaudeMenu";
  menu.style.cssText = "position:fixed;left:" + Math.max(4, Math.round(rect.left)) + "px;top:" +
    Math.round(rect.bottom + 4) + "px;z-index:5000;background:var(--bg);border:1px solid var(--border-strong);" +
    "border-radius:6px;padding:4px;min-width:240px;max-width:300px;box-shadow:0 6px 20px rgba(0,0,0,0.25);";
  buildAskClaudeMenuEntries().forEach(entry => {
    const row = document.createElement("div");
    row.style.cssText = "padding:8px 10px;border-radius:4px;cursor:pointer;font-size:12px;color:var(--text);";
    row.onmouseover = () => { row.style.background = "var(--border)"; };
    row.onmouseout = () => { row.style.background = "transparent"; };
    row.onclick = () => { closeAskClaudeMenu(); openExternalUrl(entry.url()); };
    const title = document.createElement("div");
    title.style.cssText = "font-weight:600;margin-bottom:2px;";
    title.textContent = entry.icon + " " + entry.title;
    const desc = document.createElement("div");
    desc.style.cssText = "font-size:10px;color:var(--text-soft);";
    desc.textContent = entry.desc;
    row.appendChild(title); row.appendChild(desc);
    menu.appendChild(row);
  });
  document.body.appendChild(menu);
  // Keep the panel on-screen in the narrow taskpane.
  const mw = menu.getBoundingClientRect().width;
  if (rect.left + mw > window.innerWidth - 4) menu.style.left = Math.max(4, window.innerWidth - mw - 4) + "px";
  document.addEventListener("mousedown", askClaudeMenuAway, true);
}
function openPmsDashboard() {
  openExternalUrl(PMS_DASHBOARD_URL);
}
function openExternalUrl(url) {
  if (!url) return;
  try {
    if (Office?.context?.ui?.openBrowserWindow) {
      Office.context.ui.openBrowserWindow(url);
      return;
    }
  } catch (e) {
    console.warn("openBrowserWindow failed, falling back to window.open:", e);
  }
  window.open(url, "_blank");
}
// Opens the original email behind a watchlist row. Prefers Outlook's native
// message form so desktop users stay in their client; falls back to the web
// link (OWA in a browser) when there's no item id or the native call fails.
function openWatchlistEmail(itemId, webLink) {
  if (itemId) {
    try {
      if (Office?.context?.mailbox?.displayMessageForm) {
        Office.context.mailbox.displayMessageForm(itemId);
        return;
      }
    } catch (e) {
      console.warn("displayMessageForm failed, falling back to web link:", e);
    }
  }
  if (webLink) openExternalUrl(webLink);
}
function normalizeEmail(v) {
  return (v || "").trim().toLowerCase();
}
function contactExistsInList(list, email, name) {
  const targetEmail = normalizeEmail(email);
  const targetName = (name || "").trim().toLowerCase();
  return (list || []).some(c => {
    const cEmail = normalizeEmail(c.email);
    const cName = (c.name || "").trim().toLowerCase();
    if (targetEmail && cEmail && cEmail === targetEmail) return true;
    return !targetEmail && !!targetName && cName === targetName;
  });
}
async function doSaveContact() {
  const name    = document.getElementById("contactName").value.trim();
  const title   = document.getElementById("contactTitle").value.trim();
  const company = document.getElementById("contactCompany").value.trim();
  const email   = document.getElementById("contactEmail").value.trim();
  const phone   = document.getElementById("contactPhone").value.trim();
  const saveTo  = document.getElementById("contactSaveTo").value;
  if (!name && !email) { setStatus("contactStatus", "error", "Name or email required."); return; }
  if (saveLockBusy("contactStatus")) return;
  _takeSaveLock("saving a contact");
  setStatus("contactStatus", "info", "⏳ Saving…");
  let resolvedCompany = ""; // which company the contact actually landed under (for the success message)
  try {
    if (saveTo === "client") {
      // V2: write to pms_clients (per-client rows). Previously this PATCHed
      // pms_data.clients (legacy singleton blob), which post-migration is
      // never re-read by PMS — so the contact silently disappeared. Now we
      // upsert the client row directly.
      //
      // Company resolution order:
      //   1. what the user typed in the Company field
      //   2. an existing directory company whose contacts share this email's
      //      domain — prevents auto-creating a company named after the PERSON
      //      when the field is blank (June 2026: "Kunwar Rana" became a
      //      Global Directory company even though Code Green already held
      //      @codegreen.com contacts)
      //   3. the person's name (legacy last resort)
      const domainClient = !company ? getClientByEmail(email) : null;
      const targetCompany = (company || domainClient?.name || name).trim();
      // Per-contact role removed from the schema (was redundant once company
      // discipline + per-project relationship were split). `lastContacted` is
      // stamped here so every Outlook-driven capture auto-updates recency —
      // the field no longer needs manual entry in PMS.
      const today = new Date().toISOString().slice(0, 10);
      const contact = { id: uid(), name, title, email, phone, lastContacted: today };
      // Find existing client by exact (case-insensitive) name match.
      // Narrow server-side with ilike so we don't download the whole clients
      // table on every contact save — escape LIKE metacharacters so names
      // containing % _ * match literally, and wrap in wildcards so DB names
      // with stray whitespace padding still come back. The .find() below
      // remains the authority (same trim/lowercase equality as before).
      // The read also looks in the company's other names (legalName, aka), so
      // "SCA" finds the School Construction Authority. If the server refuses
      // that wider filter, the name-only read still runs.
      const pat = companyLookupPattern(targetCompany);
      const base = SUPABASE_URL + "/rest/v1/pms_clients?select=id,client,version&";
      let all = await fetch(base + companyLookupFilter(pat), { headers: SB_HEADERS });
      if (!all.ok) all = await fetch(base + "client->>name=ilike." + encodeURIComponent(pat), { headers: SB_HEADERS });
      if (!all.ok) throw new Error("pms_clients GET HTTP " + all.status);
      const rows = await all.json();
      // Exact name, then the same firm spelled another way, then one of its
      // other names, then prefix containment ("OGS" ≈ "OGS - New York
      // State"). Exact-only matching is what created the second OGS row in
      // the Global Directory (June 2026).
      const existing = pickDirectoryCompany(rows, targetCompany);
      resolvedCompany = existing?.client?.name || targetCompany;
      if (existing) {
        const ec = existing.client;
        ec.contacts = ec.contacts || [];
        const dupIdx = ec.contacts.findIndex(c => {
          const e = (c.email || "").trim().toLowerCase();
          const n = (c.name || "").trim().toLowerCase();
          const targetE = (email || "").trim().toLowerCase();
          const targetN = (name || "").trim().toLowerCase();
          if (targetE && e && e === targetE) return true;
          return !targetE && targetN && n === targetN;
        });
        if (dupIdx >= 0) {
          // Don't duplicate — bump lastContacted, and backfill any fields the
          // existing record is missing (older contacts predate signature
          // extraction, so title/phone are often blank). Existing values
          // always win: this enriches, never overwrites.
          ec.contacts = ec.contacts.map((c, i) => i === dupIdx ? {
            ...c,
            name:  c.name  || name,
            title: c.title || title,
            phone: c.phone || phone,
            lastContacted: today,
          } : c);
        } else {
          ec.contacts = [...ec.contacts, contact];
        }
        // Optimistic-version PATCH
        const patchUrl = SUPABASE_URL + "/rest/v1/pms_clients?id=eq." + encodeURIComponent(existing.id) +
                         "&version=eq." + existing.version;
        const res = await fetch(patchUrl, {
          method: "PATCH",
          headers: { ...SB_HEADERS, "Prefer": "return=representation" },
          body: JSON.stringify({ client: ec, version: existing.version + 1, updated_at: new Date().toISOString() }),
        });
        if (!res.ok) throw new Error("pms_clients PATCH HTTP " + res.status);
        const result = await res.json();
        if (!result || result.length === 0) throw new Error("Client modified by someone else. Retry from Outlook.");
        // Sync the in-memory directory with what we just persisted. allClients is
        // loaded once per session (and cached), NOT refetched per email — without
        // this, findGlobalContact keeps returning the stale, pre-enrichment record,
        // so the signature nudge re-fires every time the email is reopened even
        // though the title/phone are now saved.
        const _cid = ec.id || existing.id;
        const _savedLc = (email || "").trim().toLowerCase();
        let _synced = false;
        allClients = (allClients || []).map(c => {
          if (_synced) return c;
          const idHit = _cid && c?.id === _cid;
          const emailHit = _savedLc && (c?.contacts || []).some(x => (x.email || "").trim().toLowerCase() === _savedLc);
          if (idHit || emailHit) { _synced = true; return ec; }
          return c;
        });
        if (!_synced) allClients = [...(allClients || []), ec];
        renderCompanySuggestions();
      } else {
        // New client — INSERT. Discipline `types` left empty; the user
        // categorizes in PMS Global Directory (multi-choice picker).
        const newClient = { id: uid(), name: targetCompany, types: [], contacts: [contact], address: "" };
        const res = await fetch(SUPABASE_URL + "/rest/v1/pms_clients", {
          method: "POST",
          headers: SB_HEADERS,
          body: JSON.stringify({ id: newClient.id, client: newClient, version: 1, updated_at: new Date().toISOString() }),
        });
        if (!res.ok) throw new Error("pms_clients POST HTTP " + res.status);
        // Update in-memory cache so subsequent UI references see the new client
        allClients = [...(allClients || []), newClient];
        renderCompanySuggestions();
      }
      // Also append to the tagged project's per-project directory if a project
      // is currently selected. PMS Directory tab reads project.directory and
      // merges with auto-rolled POCs/subs, so this lands the contact directly
      // in the project's "people on this job" list. Failure here is non-fatal —
      // the global client save already succeeded.
      if (selectedProject) {
        const emailLc = (email || "").toLowerCase();
        // Per-project role left as "Other" — the user assigns the right
        // role (Prime / Client / SUB to Setty / etc.) in PMS Directory tab.
        const dirEntry = {
          id: uid(),
          name,
          title,
          email,
          phone,
          company: targetCompany,
          type: "Other",
          addedAt: new Date().toISOString(),
          addedBy: msalAccount?.username || "",
          addedFromEmail: emailItem?.itemId || "",
          notes: "",
        };
        try {
          await applyLocalChangeAndSave(selectedProject.id, fresh => {
            const dir = fresh.directory || [];
            // Already on this project? Backfill only the blank fields (enrich,
            // never overwrite) so a captured title/phone reaches the project's
            // directory too — not just the global one. Without this, the
            // project "people on this job" entry stays blank and the enrichment
            // nudge keeps re-firing for project-filed senders.
            const existingIdx = emailLc ? dir.findIndex(d => (d.email || "").toLowerCase() === emailLc) : -1;
            if (existingIdx >= 0) {
              const cur = dir[existingIdx];
              if ((cur.title || "").trim() && (cur.phone || "").trim()) return fresh; // nothing to fill
              const nextDir = dir.slice();
              nextDir[existingIdx] = {
                ...cur,
                name:  cur.name  || name,
                title: cur.title || title,
                phone: cur.phone || phone,
              };
              return { ...fresh, directory: nextDir };
            }
            // No email to dedup on → allow the add (user can clean up later; the
            // alternative is silently dropping otherwise-valid entries).
            return { ...fresh, directory: [...dir, dirEntry] };
          });
        } catch (dirErr) {
          // Non-fatal; the client save already succeeded.
          console.warn("[directory] append failed:", dirErr);
        }
      }
    } else {
      if (!selectedProject) { setStatus("contactStatus", "error", "Select a project first."); return; }
      const poc = { id: uid(), name, title, email, phone };
      // V2: per-project save with version check via applyLocalChangeAndSave.
      // Already routes through pms_projects with optimistic concurrency.
      await applyLocalChangeAndSave(selectedProject.id, fresh => {
        const projectContacts = { ...(fresh.projectContacts || {}) };
        const pm = projectContacts.pm || [];
        if (contactExistsInList(pm, email, name)) {
          // Throw to abort the save and tell user it's a no-op
          throw new Error("__DUP__");
        }
        projectContacts.pm = [...pm, poc];
        return { ...fresh, projectContacts };
      });
    }
    // Mark this email as added-this-session so the participant list shows ✓
    // when we return there. Then bounce straight back to the list — the user
    // is almost always working through several participants in sequence.
    const savedEmailKey = (email || "").toLowerCase();
    if (savedEmailKey) _sessionSavedContactEmails.add(savedEmailKey);
    // resolvedCompany may differ from what was typed (domain match or
    // normalized-name match) — show where the contact ACTUALLY landed so a
    // silent redirect is never invisible to the user.
    const destLabel = saveTo === "client"
      ? (resolvedCompany || company || name)
      : ((selectedProject?.projectNumber ? selectedProject.projectNumber + " — " : "") + (selectedProject?.name || "project POC"));
    // When saved to a client AND a project is tagged, the contact also lands
    // in the project's directory — surface that in the success message so users
    // know it's findable in PMS without having to check.
    const alsoInDirectory = saveTo === "client" && selectedProject;
    const dirSuffix = alsoInDirectory ? " · added to " + (selectedProject.name || "project") + " directory." : "";
    setStatus("actionStatus", "success", "✓ Saved " + (name || email) + " to " + destLabel + "." + dirSuffix);
    setStatus("contactStatus", "", "");
    returnAfterContactSave();
    return;
  } catch (e) {
    if (e.message === "__DUP__") {
      // Treat dup as a benign success for the "add another" flow — mark them
      // as ✓ and return to the list rather than stranding the user on the form.
      const savedEmailKey = (email || "").toLowerCase();
      if (savedEmailKey) _sessionSavedContactEmails.add(savedEmailKey);
      setStatus("actionStatus", "info", "Already in this project's POC list — no duplicate added.");
      setStatus("contactStatus", "", "");
      returnAfterContactSave();
      return;
    }
    setStatus("contactStatus", "error", "✗ " + humanizeError(e));
  } finally {
    _releaseSaveLock();
  }
}
// ─── PMS METADATA HELPERS (mirrors SettyPMS.html metadata schema) ─────────────
function buildAddinMetadata(project, docType) {
  return {
    projectNumber: project.projectNumber || "",
    projectName:   project.name          || "",
    client:        project.prime || project.clientName || "",
    docType,
    date:          new Date().toISOString().slice(0, 10),
    createdBy:     msalAccount?.name || msalAccount?.username || "Unknown",
    source:        "outlook-addin",
    phase:         "",
    tags:          [],
    _schema:       "pms-v1",
  };
}
// Non-fatal — sidecar failure never blocks the primary save
async function writeSpMetadataSidecar(driveId, token, folderPath, metadata) {
  try {
    await fetch("https://graph.microsoft.com/v1.0/drives/" + driveId + "/root:/" + encodeDrivePath(folderPath + "/_pms-metadata.json") + ":/content", {
      method: "PUT",
      headers: { "Authorization": "Bearer " + token, "Content-Type": "application/json" },
      body: JSON.stringify(metadata, null, 2),
    });
  } catch (e) { console.warn("PMS metadata sidecar:", e.message); }
}

// ─── HELPERS ──────────────────────────────────────────────────────────────────
function uid() {
  return "addin-" + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
}
function addBizDays(date, days) {
  const d = new Date(date);
  let added = 0;
  while (added < days) {
    d.setDate(d.getDate() + 1);
    if (d.getDay() !== 0 && d.getDay() !== 6) added++;
  }
  return d.toISOString().slice(0, 10);
}
function showView(id) {
  // Hide loading spinner on first real view
  const loading = document.getElementById("loadingView");
  if (loading) loading.style.display = "none";
  ["signInView","mainView","noteView","actionItemView","rfiView","subView","rfiResponseView","subReviewView","datesView","peopleView","contactView","followupsView","newOppView"].forEach(v => {
    const el = document.getElementById(v);
    if (el) el.classList.toggle("active", v === id);
  });
}
// Fallback: if Office.onReady never fires (browser preview / load failure),
// replace spinner with a plain message after 5 seconds
setTimeout(() => {
  const loading = document.getElementById("loadingView");
  if (loading && loading.style.display !== "none") {
    loading.innerHTML = '<p style="color:#94a3b8;font-size:12px;text-align:center;padding:0 16px;">Open this add-in from Outlook.<br/>To sideload, use the manifest.xml file.</p>';
  }
}, 5000);
// While a "⏳ …" busy message is showing, this holds its element id so the
// attachment upload loop can push progress updates ("2/5") into the same slot.
let _busyStatusElId = null;

function setStatus(elId, type, msg) {
  const el = document.getElementById(elId);
  if (!el) return;
  el.className = "status-msg" + (msg ? " show " + type : "");
  // "⏳" prefix = busy message. Swap the static emoji for the animated
  // spinner so users can tell a working save from a stuck one — every
  // existing call site opts in just by keeping the emoji convention.
  if (msg && msg.startsWith("⏳")) {
    el.textContent = msg.slice(1).trim();
    const spin = document.createElement("span");
    spin.className = "spinner";
    spin.style.cssText = "vertical-align:-2px;margin-right:6px;";
    el.prepend(spin);
    _busyStatusElId = elId;
  } else {
    el.textContent = msg;
    if (_busyStatusElId === elId) _busyStatusElId = null;
  }
}

// Map raw API/SDK failures to plain-language guidance. The raw message still
// goes to the console for debugging — the line the user sees should say what
// happened and what to DO, never an HTTP status or a JSON dump.
function humanizeError(err) {
  const raw = (err?.message || String(err || "")).trim();
  console.warn("[error shown to user]", raw);
  const m = raw.toLowerCase();
  if (m.includes("graph 401") || m.includes("interaction_required") || m.includes("login_required") || m.includes("not signed in"))
    return "Your session expired — open \"More actions\" at the bottom of the pane, click Sign out, then sign back in and retry.";
  if (m.includes("graph 403"))
    return "You don't have permission for that SharePoint location — check your access with IT.";
  if (m.includes("graph 404"))
    return "Outlook hasn't synced this message to the cloud yet — wait a few seconds and retry.";
  if (m.includes("graph 429") || m.includes("graph 503") || m.includes("graph 504"))
    return "Microsoft is throttling requests right now — wait a moment and retry.";
  // Setty-suite (Supabase) sign-out — distinct from the MSAL/Graph branch
  // above: the fix is the Sign in banner, not Outlook's Sign out/Sign in cycle.
  if (m.includes("signed out of the setty suite"))
    return "You're signed out — click Sign in in the yellow banner at the top of the pane, then retry.";
  if (m.includes("save conflict") || m.includes("modified by someone else"))
    return "Someone else updated this project at the same moment. Retry — the add-in re-reads the latest version before saving.";
  // Supabase down: Cloudflare answers 52x (often with a whole HTML error page
  // as the body). Never show that page to the user.
  if (/\bhttp 5\d\d\b/.test(m) || /error code 5\d\d|<!doctype html|<html/.test(m))
    return "Can't reach the PMS database right now — wait a few minutes and retry. This is not a problem with your sign-in.";
  if (m.includes("failed to fetch") || m.includes("networkerror") || m.includes("network error") || m.includes("load failed"))
    return "Network hiccup — check your connection (VPN?) and retry.";
  if (m.includes("quota"))
    return "Browser storage is full — the save went through, but offline caching is paused.";
  // Unknown failure: show the message but capped so a stray API body can't
  // flood the status line.
  return raw.length > 160 ? raw.slice(0, 160) + "…" : raw;
}

// ─── QUICK TEXT + EMAIL TEMPLATES ─────────────────────────────────────────────
// Clipboard-based: each button copies its template text so the user can paste
// it into a reply. No Outlook compose API needed — works in read mode without
// any manifest scope changes. Templates carry [Project Name] tokens which get
// replaced from selectedProject when one is selected.
const QUICK_TEMPLATES = {
  // Short one-liners
  "ack":               () => "Received, we will take a look and get back to you.",
  "attached":          () => "Please find the attached. Let me know if you have any questions.",
  "checking-schedule": () => "We will take a look at our schedule and get back to you.",
  "fee-schedule":      () => formatFeeScheduleSnippet(selectedProject),
  // Long form templates — verbatim from PMS EMAIL_TEMPLATES (SettyPMS.html).
  "schedule-update":   () => fillProjectTokens(TPL_SCHEDULE_UPDATE,   selectedProject),
  "intro":             () => fillProjectTokens(TPL_PROJECT_INTRO,     selectedProject),
  "onhold":            () => fillProjectTokens(TPL_PROJECT_ONHOLD,    selectedProject),
  "sitesurvey":        () => fillProjectTokens(TPL_SITE_SURVEY,       selectedProject),
};

const TPL_SCHEDULE_UPDATE = `Dear [Client Contact],

I hope this message finds you well. I wanted to take a moment to share the current project schedule for [Project Name], along with our anticipated milestone dates. Keeping you informed and aligned throughout the project is a priority for our team, and we want to ensure you have full visibility into where things stand.

Below is a summary of the key project milestones:

[Schedule]

Please note that these dates represent our current projections and may be subject to adjustment based on project conditions, design coordination needs, or information received. We will keep you informed of any changes as they arise.

If you have any questions about the schedule, would like to discuss timeline adjustments, or need additional detail on any of the upcoming milestones, please don't hesitate to reach out. We're here to support a smooth and successful project delivery.

Thank you for your continued partnership — we truly value the opportunity to work with you on this project.

Warm regards,
[Your Name]
[Your Title]
Setty
[Phone Number] | [Email Address]`;

const TPL_PROJECT_INTRO = `Dear [Client Contact],

On behalf of our entire team, we would like to thank you for the opportunity to work with you on the [Project Name] project. We are excited to be part of the team and look forward to supporting the project's success from start to finish.

I will be serving as the Project Manager and primary point of contact for the project. Please feel free to reach out to me directly with any questions, coordination items, or project-related needs as we move forward.

Below is the core project team and their respective disciplines:

[Team Members]

Our goal is to provide responsive communication, proactive coordination, and a smooth project experience throughout the duration of the work.

If at any time you have questions, concerns, or need additional assistance, please also feel free to contact Sara Arias or Danny Kang. They are always available to help ensure the project continues moving successfully and that any concerns are addressed promptly.

We appreciate the opportunity to work with you and look forward to a successful collaboration.

Warm regards,
[Your Name]
[Your Title]
Setty
[Phone Number] | [Email Address]`;

const TPL_PROJECT_ONHOLD = `Dear [Client Contact],

I hope you are doing well.

At this time, work on the [Project Name] project is currently on hold pending receipt of the following information/items:

  • [Outstanding Item #1]
  • [Outstanding Item #2]
  • [Outstanding Item #3]

These items are required in order for our team to proceed with the next phase of work and maintain coordination with the project schedule.

Once the requested information is received, we will resume work promptly and provide an updated schedule for remaining deliverables as needed.

Please let us know if you would like to discuss any of the outstanding items or if there are any questions regarding the information required.

Thank you,
[Your Name]
[Title]
Setty
[Phone Number] | [Email Address]`;

const TPL_SITE_SURVEY = `Dear [Client Contact],

Our team would like to schedule our site survey for the [Project Name] project. The pre-design site survey is a critical step for our team; it's crucial that we begin our work with the most accurate and complete view of the existing systems. Below are some of the critical components of our site visit to keep in mind as we schedule the work.

1 – Existing Plans:
Before our team visits the site, we want to verify first that we have every available existing Mechanical, Electrical, Plumbing and Fire Protection Drawing, especially any that might contain riser and one line diagrams and mechanical spaces. If there are any studies, maintenance records or other documentation on the existing systems that could be made available to us to review prior to being onsite, that will be incredibly valuable. In addition, if you have an "AS-BUILT" architectural plan and RCP from any recent site verification work, please share that with us — we can use it to take field notes and denote any critical dimensions. If sufficient existing information is not available, we should discuss options for additional site investigation time for this project and the limits of our investigations.

2 – Limits of Investigation:
Please note, we will not be doing any invasive investigations, such as opening floors and walls or electrical panel covers, testing equipment or tracing. Our team will do limited above-the-ceiling verification only if the ceilings are accessible and a ladder is made available for our use. If the team feels that this project warrants a higher degree of detail, we should discuss options for follow-up invasive field investigation or specialty field documentation options, such as 3D scanning.

3 – On-Site Access:
Our team will need access to all mechanical, electrical and plumbing utility spaces and possibly the roof. Ideally, a maintenance or facilities person who is familiar with the systems can be made available to walk with us, let us in to the needed spaces, and answer our questions while our team is on site.

Warm regards,
[Your Name]
[Your Title]
Setty
[Phone Number] | [Email Address]`;

// Replace [Project Name] / [Project Number] / [Client Contact] tokens when a
// project is selected. Other tokens (e.g. [Your Name]) are left as-is for the
// user to fill in by hand.
function fillProjectTokens(text, project) {
  if (!project) return text;
  return text
    .replace(/\[Project Name\]/g,   project.name || "[Project Name]")
    .replace(/\[Project Number\]/g, project.projectNumber || "[Project Number]");
}

// Build a "Here is the current Fee Schedule" block from project.phases.
// Phases come from PMS as { code, name, fee }; only billable rows are listed
// (matches how the PMS surfaces the fee schedule in its invoice tooling).
function formatFeeScheduleSnippet(project) {
  const intro = "Here is the current Fee Schedule";
  if (!project) {
    return intro + ":\n\n[Select a project in the add-in to auto-fill the fee schedule.]";
  }
  const phases = (project.phases || []).filter(p => p.billable !== false && (p.fee || 0) > 0);
  if (!phases.length) {
    return `${intro} for ${project.name || project.projectNumber || ""}:\n\n[Fee schedule has not been finalized yet in PMS.]`;
  }
  const lines = phases.map(p => {
    const fee = "$" + Math.round(p.fee || 0).toLocaleString();
    return `  • ${p.name || p.code}: ${fee}`;
  });
  const total = phases.reduce((a, p) => a + (p.fee || 0), 0);
  const totalStr = "$" + Math.round(total).toLocaleString();
  const header = project.projectNumber
    ? `${intro} for ${project.projectNumber} – ${project.name || ""}:`
    : `${intro}:`;
  return `${header}\n\n${lines.join("\n")}\n\nTotal: ${totalStr}`;
}

async function copyTemplateToClipboard(key, btnEl) {
  const builder = QUICK_TEMPLATES[key];
  if (!builder) return;
  const text = builder();
  try {
    await navigator.clipboard.writeText(text);
    showQuickStatus(`✓ Copied — paste into your email (Ctrl+V)`, "success");
    // Brief visual confirmation on the button itself — matches the "Copied ✓"
    // affordance the PMS TemplatesPanel uses for the same kind of action.
    if (btnEl) {
      const orig = btnEl.textContent;
      btnEl.textContent = "✓ Copied";
      setTimeout(() => { btnEl.textContent = orig; }, 1200);
    }
  } catch (e) {
    showQuickStatus("Copy failed: " + e.message, "error");
  }
}

function showQuickStatus(msg, type) {
  const el = document.getElementById("quickTextStatus");
  if (!el) return;
  el.textContent = msg;
  el.style.display = "block";
  el.style.padding = "6px 10px";
  el.style.marginTop = "6px";
  el.style.borderRadius = "4px";
  el.style.fontSize = "11px";
  if (type === "success") {
    el.style.background = "#e6f4ea";
    el.style.color = "#137333";
    el.style.border = "1px solid #b6e3b6";
  } else {
    el.style.background = "#fce8e6";
    el.style.color = "#a50e0e";
    el.style.border = "1px solid #f1b0b0";
  }
  // Auto-hide after 2.5s — non-modal, just a confirmation toast.
  clearTimeout(showQuickStatus._t);
  showQuickStatus._t = setTimeout(() => { el.style.display = "none"; }, 2500);
}

// ─── OUTGOING FOLLOW-UPS ────────────────────────────────────────────────────
// Things we asked someone for and are waiting on (a signed contract or add service,
// a payment, an answer). Backed by pms_followups (setty-pms migration
// 20261013120000), read and written straight through PostgREST with the signed-in
// Setty session: RLS limits every row to its owner, so there is no owner filter
// to forget here. Rows come from "Track this email" or from the sender flagging a
// message in Sent Items (fuSyncFlagged). Nothing here sends mail.
const FOLLOWUPS_TABLE = "pms_followups";
const FU_KINDS = { signature: "Signature", payment: "Payment", info: "Info request", approval: "Approval", general: "General" };
// Days between reminders per kind. Mirrors FOLLOWUP_CADENCE_DAYS in setty-pms
// supabase/functions/pms-mcp/followups.ts: keep the two in step.
const FU_CADENCE_DAYS = { signature: [5, 5, 5], payment: [3, 12, 15], info: [3, 4, 5], approval: [5, 7, 7], general: [5, 7, 7] };
const FU_DAY_MS = 86400000;
let _fuRows = [];

function fuNextAfter(kind, fromIso, reminderCount) {
  const steps = FU_CADENCE_DAYS[kind] || FU_CADENCE_DAYS.general;
  const i = Math.min(Math.max(reminderCount || 0, 0), steps.length - 1);
  return new Date(Date.parse(fromIso) + steps[i] * FU_DAY_MS).toISOString();
}
// Best guess only; the person confirms in the Track box. Mirrors guessKind in followups.ts.
function fuGuessKind(subject, attachmentNames) {
  const t = [subject || "", ...(attachmentNames || [])].join(" ").toLowerCase().replace(/[^a-z0-9]+/g, " ");
  if (/\binvoice\b|\bpayment\b|\bpast due\b|\bremittance\b|\bpay app\b/.test(t)) return "payment";
  if (/\bagreement\b|\bcontract\b|\badd(itional)? service\b|\bauthorization\b|\bsign(ed|ature)?\b|\bcarf\b/.test(t)) return "signature";
  if (/\bapproval\b|\bapprove\b|\bsubmittal\b/.test(t)) return "approval";
  if (/\bplease (confirm|send|provide)\b|\bneed(ed)?\b|\brequest(ing)?\b/.test(t)) return "info";
  return "general";
}
// Email claim of the Setty session. RLS keys on it, so without it nothing can be saved.
function fuCallerEmail() {
  try {
    const tok = _settyAuth.token();
    if (!_settyAuth.isSignedIn() || !tok || tok === SUPABASE_ANON) return "";
    const b = tok.split(".")[1].replace(/-/g, "+").replace(/_/g, "/");
    const c = JSON.parse(decodeURIComponent(escape(atob(b + "===".slice((b.length + 3) % 4)))));
    return String(c.email || c.preferred_username || "").toLowerCase();
  } catch { return ""; }
}
function fuHeaders() { return Object.assign({}, SB_HEADERS, { "Prefer": "return=representation" }); }
async function fuRest(method, pathQuery, body) {
  const res = await fetchWithRetry(SUPABASE_URL + "/rest/v1/" + pathQuery, {
    method, headers: fuHeaders(), body: body === undefined ? undefined : JSON.stringify(body),
  }, { label: "followups " + method });
  if (!res.ok) throw new Error("Follow-ups " + method + " " + res.status + ": " + (await res.text()).slice(0, 200));
  return res.status === 204 ? [] : res.json();
}
function fuDays(iso) { return Math.max(0, Math.floor((Date.now() - Date.parse(iso)) / FU_DAY_MS)); }

function fuFillKindSelect() {
  const sel = document.getElementById("fuKind");
  if (!sel || sel.options.length) return;
  Object.entries(FU_KINDS).forEach(([k, label]) => sel.add(new Option(label, k)));
}
function fuKindChanged() {
  const kind = document.getElementById("fuKind").value;
  document.getElementById("fuDays").value = (FU_CADENCE_DAYS[kind] || FU_CADENCE_DAYS.general)[0];
}
function fuIsMailItem() { return !!emailItem && !emailItem.start; } // appointments have .start

async function openFollowupsView() {
  fuFillKindSelect();
  showView("followupsView");
  const box = document.getElementById("fuTrackBox");
  if (box) box.style.display = fuIsMailItem() ? "block" : "none";
  if (fuIsMailItem()) {
    const k = fuGuessKind(emailItem.subject, []);
    document.getElementById("fuKind").value = k;
    fuKindChanged();
  }
  if (!fuCallerEmail()) {
    setStatus("followupsStatus", "error", "Sign in to Setty (the pill at the top of the pane) to use follow-ups.");
    document.getElementById("followupsList").innerHTML = "";
    return;
  }
  setStatus("followupsStatus", "", "");
  await fuLoadAndRender();
}

async function fuLoadAndRender() {
  const list = document.getElementById("followupsList");
  try {
    _fuRows = await fuRest("GET", FOLLOWUPS_TABLE + "?select=*&status=in.(open,snoozed)&order=next_followup_at.asc.nullsfirst&limit=200");
  } catch (e) {
    setStatus("followupsStatus", "error", "✗ " + humanizeError(e));
    return;
  }
  if (!_fuRows.length) {
    list.innerHTML = '<p style="font-size:12px;color:#64748b;">Nothing outstanding. Flag a sent message in Outlook and tap Sync, or track the open email above.</p>';
    return;
  }
  list.innerHTML = _fuRows.map(fuCardHtml).join("");
  list.querySelectorAll("[data-fu]").forEach(btn => {
    btn.onclick = () => fuAction(Number(btn.dataset.id), btn.dataset.fu);
  });
}
function fuCardHtml(r) {
  const now = Date.now();
  const next = r.next_followup_at ? Date.parse(r.next_followup_at) : null;
  const due = next !== null && next <= now;
  const overdue = due && now - next > 2 * FU_DAY_MS;
  const age = r.sent_at ? "Sent " + fuDays(r.sent_at) + "d ago" : "";
  const nextTxt = next === null ? "" : (due ? "Reminder due" : "Next reminder " + new Date(next).toLocaleDateString());
  const resolveLabel = { signature: "✓ Signed", payment: "✓ Paid", info: "✓ Answered", approval: "✓ Approved", general: "✓ Done" }[r.kind] || "✓ Done";
  return '<div class="fu-card' + (overdue ? " fu-overdue" : due ? " fu-due" : "") + '">' +
    '<div class="fu-subject">' + escHtml(r.label ? r.label + ": " + r.subject : r.subject) + '</div>' +
    '<div class="fu-meta"><span class="fu-chip">' + escHtml(FU_KINDS[r.kind] || r.kind) + '</span>' +
      (r.project_number ? escHtml(r.project_number) + " · " : "") +
      escHtml([r.counterpart_name || r.counterpart_email, age, nextTxt].filter(Boolean).join(" · ")) +
      (r.amount ? " · $" + Number(r.amount).toLocaleString() : "") + '</div>' +
    '<div class="fu-actions">' +
      '<button data-fu="reminded" data-id="' + r.id + '" title="Record that you sent a reminder; schedules the next one">Reminded</button>' +
      '<button data-fu="snooze3" data-id="' + r.id + '">Snooze 3d</button>' +
      '<button data-fu="snooze7" data-id="' + r.id + '">Snooze 1w</button>' +
      '<button class="fu-done" data-fu="resolved" data-id="' + r.id + '">' + resolveLabel + '</button>' +
      '<button data-fu="dismissed" data-id="' + r.id + '" title="No longer needed">Dismiss</button>' +
    '</div></div>';
}
async function fuAction(id, action) {
  const row = _fuRows.find(r => r.id === id);
  if (!row) return;
  const nowIso = new Date().toISOString();
  const who = fuCallerEmail();
  let patch;
  if (action === "resolved" || action === "dismissed") {
    const how = action === "dismissed" ? "No longer needed"
      : { signature: "Signed copy received", payment: "Paid", info: "Answered", approval: "Approved", general: "Done" }[row.kind] || "Done";
    patch = { status: action, resolution: how, resolved_at: nowIso, resolved_by: who };
  } else if (action === "reminded") {
    const count = (row.reminder_count || 0) + 1;
    const next = fuNextAfter(row.kind, nowIso, count);
    patch = { status: "snoozed", reminder_count: count, last_reminded_at: nowIso, snoozed_until: next, next_followup_at: next };
  } else {
    const next = new Date(Date.now() + (action === "snooze7" ? 7 : 3) * FU_DAY_MS).toISOString();
    patch = { status: "snoozed", snoozed_until: next, next_followup_at: next };
  }
  try {
    await fuRest("PATCH", FOLLOWUPS_TABLE + "?id=eq." + id, patch);
    await fuLoadAndRender();
  } catch (e) {
    setStatus("followupsStatus", "error", "✗ " + humanizeError(e));
  }
}

async function fuTrackCurrentEmail() {
  const who = fuCallerEmail();
  if (!who) { setStatus("followupsStatus", "error", "Sign in to Setty first."); return; }
  if (!fuIsMailItem()) return;
  setStatus("followupsStatus", "info", "⏳ Tracking…");
  try {
    const msgId = await ensureInternetMessageId();
    if (msgId) {
      const dup = await fuRest("GET", FOLLOWUPS_TABLE + "?select=id&internet_message_id=eq." + encodeURIComponent(msgId));
      if (dup.length) { setStatus("followupsStatus", "success", "Already tracked."); await fuLoadAndRender(); return; }
    }
    const kind = document.getElementById("fuKind").value;
    const days = Math.max(1, Number(document.getElementById("fuDays").value) || (FU_CADENCE_DAYS[kind] || [5])[0]);
    const sentAt = emailItem.dateTimeCreated ? new Date(emailItem.dateTimeCreated).toISOString() : new Date().toISOString();
    const amt = document.getElementById("fuAmount").value;
    const to = (Array.isArray(emailItem.to) && emailItem.to[0]) || emailItem.from || {};
    await fuRest("POST", FOLLOWUPS_TABLE, {
      kind, label: document.getElementById("fuLabel").value.trim() || null,
      subject: emailItem.subject || "(No subject)",
      project_number: selectedProject?.projectNumber || null,
      counterpart_name: to.displayName || null, counterpart_email: to.emailAddress || null,
      amount: amt === "" ? null : Number(amt),
      internet_message_id: msgId || null, conversation_id: (await getCurrentConversationId()) || null,
      sent_at: sentAt, next_followup_at: new Date(Date.now() + days * FU_DAY_MS).toISOString(),
      source: "manual", owner_email: who, created_by: who,
    });
    document.getElementById("fuLabel").value = "";
    document.getElementById("fuAmount").value = "";
    setStatus("followupsStatus", "success", "✓ Tracking. Reminder in " + days + " day" + (days > 1 ? "s" : "") + ".");
    await fuLoadAndRender();
  } catch (e) {
    setStatus("followupsStatus", "error", "✗ " + humanizeError(e));
  }
}

// Pull messages the sender flagged in Sent Items into the list. The flag's due date
// becomes the first reminder. Items already tracked (any status) are left alone, so
// resolving or dismissing one is never undone by the next sync.
async function fuSyncFlagged(userClicked) {
  const who = fuCallerEmail();
  if (!who) { setStatus("followupsStatus", "error", "Sign in to Setty first."); return; }
  if (userClicked) setStatus("followupsStatus", "info", "⏳ Checking flagged sent mail…");
  try {
    const data = await graphFetch("GET",
      "/me/mailFolders/sentitems/messages?$filter=" + encodeURIComponent("flag/flagStatus eq 'flagged'") +
      "&$select=id,internetMessageId,conversationId,subject,toRecipients,sentDateTime,flag&$top=50", null);
    const msgs = (data?.value || []).filter(m => m.internetMessageId);
    if (!msgs.length) { setStatus("followupsStatus", "success", "No flagged sent mail found."); await fuLoadAndRender(); return; }
    const inList = "(" + msgs.map(m => '"' + m.internetMessageId.replace(/"/g, '\\"') + '"').join(",") + ")";
    const have = new Set((await fuRest("GET", FOLLOWUPS_TABLE + "?select=internet_message_id&internet_message_id=in." + encodeURIComponent(inList)))
      .map(r => r.internet_message_id));
    const fresh = msgs.filter(m => !have.has(m.internetMessageId));
    // Best effort: tie each message to a project through the email log.
    const projByMsg = {};
    try {
      const rows = await fuRest("GET", PROJECT_EMAILS_TABLE + "?select=msg_id,project_id&msg_id=in." + encodeURIComponent(inList));
      rows.forEach(r => { const p = getProjectById(r.project_id); if (p?.projectNumber) projByMsg[r.msg_id] = p.projectNumber; });
    } catch {}
    const toAdd = fresh.map(m => {
      const kind = fuGuessKind(m.subject, []);
      const sentAt = m.sentDateTime ? new Date(m.sentDateTime).toISOString() : new Date().toISOString();
      const d = m.flag?.dueDateTime;
      // Graph returns the flag due date as a UTC dateTimeTimeZone without an offset.
      const flagDue = d?.dateTime ? new Date(/[zZ]|[+-]\d\d:?\d\d$/.test(d.dateTime) ? d.dateTime : d.dateTime + "Z").toISOString() : null;
      const to = m.toRecipients?.[0]?.emailAddress || {};
      return {
        kind, subject: m.subject || "(No subject)", project_number: projByMsg[m.internetMessageId] || null,
        counterpart_name: to.name || null, counterpart_email: to.address || null,
        internet_message_id: m.internetMessageId, message_id: m.id, conversation_id: m.conversationId || null,
        sent_at: sentAt, flag_due_at: flagDue, next_followup_at: flagDue || fuNextAfter(kind, sentAt, 0),
        source: "outlook_flag", owner_email: who, created_by: who,
      };
    });
    if (toAdd.length) await fuRest("POST", FOLLOWUPS_TABLE, toAdd);
    setStatus("followupsStatus", "success", toAdd.length ? "✓ Added " + toAdd.length + " flagged message" + (toAdd.length > 1 ? "s" : "") + "." : "Already up to date.");
    await fuLoadAndRender();
  } catch (e) {
    setStatus("followupsStatus", "error", "✗ " + humanizeError(e));
  }
}

// ─── SAVE AS ACCOLADE ─────────────────────────────────────────────────────────
// Turns a thank-you email into an entry on the Accolade-O-Meter wall
// (Accolades.html in setty-pms; table pms_accolades). It saves the same row the
// page's own form does, as the signed-in person (the insert policy checks
// created_by against the Setty sign-in), with source "manual" so the person
// saving it gets the spotter points. The email's conversation id goes in
// email_thread_key: the table allows one accolade per thread, so the page's
// filed-email review won't offer it again, and saving the same thread twice is
// refused (409) rather than doubled. The people named get the instant email
// from the database trigger, exactly as from the page.
const ACCOLADES_PAGE_URL = "https://smartias.github.io/setty-pms/Accolades.html";

// The praise itself: the newest message only, without quoted history or a
// trailing signature dash line, whitespace collapsed, capped for the wall.
function accoladeQuoteFrom(text) {
  const lines = String(text || "").replace(/\r\n?/g, "\n").split("\n");
  const out = [];
  for (const line of lines) {
    const t = line.trim();
    if (/^(from|sent|to|subject):\s/i.test(t) && out.length) break;
    if (/^-{2,}\s*(original message)?\s*-*$/i.test(t) && out.length) break;
    if (/^_{5,}$/.test(t) && out.length) break;
    if (/^on .+ wrote:$/i.test(t)) break;
    if (t.startsWith(">")) continue;
    out.push(t);
  }
  const q = out.join(" ").replace(/\s+/g, " ").trim();
  return q.length > 1200 ? q.slice(0, 1197).trimEnd() + "…" : q;
}

// Who the praise was probably for: the staff on the To line other than the
// sender (then Cc when nobody on To is staff), else the person saving it.
// A starting guess the person edits, never saved without them pressing Save.
function accoladeGuessPeople(to, cc, fromEmail, staff, me) {
  const byEmail = new Map();
  for (const p of staff || []) {
    const e = String(p?.email || "").trim().toLowerCase();
    if (e && p.name && !p.inactive) byEmail.set(e, String(p.name).trim());
  }
  const from = String(fromEmail || "").trim().toLowerCase();
  const pick = (list) => {
    const out = [], seen = new Set();
    for (const r of list || []) {
      const e = String(r?.emailAddress || "").trim().toLowerCase();
      if (!e || e === from || seen.has(e) || !byEmail.has(e)) continue;
      seen.add(e); out.push(byEmail.get(e));
    }
    return out;
  };
  let names = pick(to);
  if (!names.length) names = pick(cc);
  if (!names.length && me && me.name) names = [me.name];
  return names.slice(0, 8);
}

// The names typed in the box, matched to the staff list by name
// (case-insensitive). A name not on the list is kept with no email, which the
// wall accepts (it scores under the typed name and gets no email).
function accoladeResolvePeople(text, staff) {
  const byName = new Map();
  for (const p of staff || []) {
    const n = String(p?.name || "").trim();
    if (n && p.email) byName.set(n.toLowerCase(), { name: n, email: String(p.email).trim().toLowerCase() });
  }
  const out = [], seen = new Set();
  for (const raw of String(text || "").split(/[,;\n]/)) {
    const n = raw.trim();
    if (!n || seen.has(n.toLowerCase())) continue;
    seen.add(n.toLowerCase());
    out.push(byName.get(n.toLowerCase()) || { name: n, email: "" });
  }
  return out.slice(0, 25);
}

// Webmail domains say nothing about a company, so a sender on one is matched
// to a client only by their exact address.
const ACCOLADE_PUBLIC_DOMAINS = new Set(["gmail.com", "yahoo.com", "hotmail.com", "outlook.com", "live.com", "aol.com", "icloud.com", "msn.com", "comcast.net", "verizon.net"]);

// The sender's company, from the PMS client list: the client that has this
// exact address as a contact, else (company domains only) the client with a
// contact at the same domain. "" when nothing matches or the sender is Setty.
function accoladeSenderCompany(email, clients) {
  const e = String(email || "").trim().toLowerCase();
  if (!e.includes("@")) return "";
  const domain = e.split("@")[1];
  if (domain === "setty.com") return "";
  const has = (c, test) => (c?.contacts || []).some(ct => test(String(ct?.email || "").trim().toLowerCase()));
  const exact = (clients || []).find(c => has(c, x => x === e));
  if (exact) return String(exact.name || "").trim();
  if (ACCOLADE_PUBLIC_DOMAINS.has(domain)) return "";
  const byDomain = (clients || []).find(c => has(c, x => x.endsWith("@" + domain)));
  return byDomain ? String(byDomain.name || "").trim() : "";
}

// What the accolade will record as its source and project, for the two lines
// shown above the form. Same values saveAccolade sends.
function accoladeMeta(from, project, clients) {
  const email = String(from?.emailAddress || "").trim().toLowerCase();
  const name = String(from?.displayName || "").trim() || email;
  const internal = /@setty\.com$/.test(email);
  const company = internal ? "" : accoladeSenderCompany(email, clients);
  return {
    internal,
    fromName: name,
    company,
    projectNumber: project?.projectNumber || "",
    projectName: project?.name || "",
  };
}

function refreshAccoladeMeta() {
  const el = document.getElementById("accoladeMeta");
  const form = document.getElementById("accoladeForm");
  if (!el || !form || form.style.display === "none") return;
  const m = accoladeMeta((emailItem || Office.context.mailbox.item)?.from, selectedProject, allClients);
  el.textContent = "";
  const line = (label, value, none) => {
    const div = document.createElement("div");
    const b = document.createElement("b"); b.textContent = label + ": ";
    div.appendChild(b);
    if (value) div.appendChild(document.createTextNode(value));
    else { const s = document.createElement("span"); s.className = "accolade-none"; s.textContent = none; div.appendChild(s); }
    el.appendChild(div);
  };
  line("From", m.fromName ? m.fromName + (m.company ? ", " + m.company : "") + (m.internal ? " (Setty)" : " (client)") : "", "unknown sender");
  line("Project", [m.projectNumber, m.projectName].filter(Boolean).join(" — "), "none. Pick the project at the top of the pane to attach it");
}

function closeAccoladeForm() {
  const form = document.getElementById("accoladeForm");
  if (form) form.style.display = "none";
  setStatus("accoladeStatus", "", "");
}

async function openAccoladeForm() {
  const form = document.getElementById("accoladeForm");
  if (!form) return;
  if (form.style.display !== "none") { closeAccoladeForm(); return; }
  form.style.display = "";
  setStatus("accoladeStatus", "", "");
  refreshAccoladeMeta();
  const item = emailItem || Office.context.mailbox.item;
  const quoteEl = document.getElementById("accoladeQuote");
  const peopleEl = document.getElementById("accoladePeople");
  quoteEl.value = ""; peopleEl.value = "";
  const [text, staff] = await Promise.all([
    getBodyTextReliable(item).catch(() => null),
    ensureStaffDirectory().catch(() => undefined),
  ]);
  if ((emailItem || Office.context.mailbox.item) !== item) return;   // moved to another email meanwhile
  quoteEl.value = accoladeQuoteFrom(text || "");
  const list = document.getElementById("accoladeStaffList");
  if (list) {
    list.textContent = "";
    for (const p of staff || []) {
      if (!p?.name || p.inactive) continue;
      const o = document.createElement("option"); o.value = String(p.name).trim(); list.appendChild(o);
    }
  }
  peopleEl.value = accoladeGuessPeople(item?.to, item?.cc, item?.from?.emailAddress, staff, myStaffIdentity()).join(", ");
  quoteEl.focus();
}

async function saveAccolade() {
  const btn = document.getElementById("accoladeSave");
  const item = emailItem || Office.context.mailbox.item;
  if (_signedOutForSaves()) { setStatus("accoladeStatus", "error", SIGNED_OUT_SAVE_MSG); return; }
  // The insert policy checks created_by against the Setty sign-in's email, so
  // take it from there; the Outlook account is only the fallback.
  const me = myStaffIdentity();
  try { const e = (_settyAuth.email && _settyAuth.email()) || ""; if (e) me.email = e; } catch {}
  const quote = document.getElementById("accoladeQuote").value.trim();
  const staff = await ensureStaffDirectory().catch(() => undefined);
  const people = accoladeResolvePeople(document.getElementById("accoladePeople").value, staff);
  if (quote.length < 3) { setStatus("accoladeStatus", "error", "Add what they said."); return; }
  if (!people.length) { setStatus("accoladeStatus", "error", "Add who earned it."); return; }
  if (!me.email) { setStatus("accoladeStatus", "error", "Couldn't tell who you are. Sign in again and retry."); return; }
  const meta = accoladeMeta(item?.from, selectedProject, allClients);
  const created = item?.dateTimeCreated ? new Date(item.dateTimeCreated) : new Date();
  const day = created.getFullYear() + "-" + String(created.getMonth() + 1).padStart(2, "0") + "-" + String(created.getDate()).padStart(2, "0");
  const row = {
    kind: meta.internal ? "internal" : "client",
    quote,
    recipients: people.map(p => p.name),
    recipient_emails: people.map(p => p.email),
    from_name: meta.fromName || null,
    from_company: meta.company || null,
    project_number: meta.projectNumber || null,
    project_name: meta.projectName || null,
    received_on: day,
    source: "manual",
    email_thread_key: item?.conversationId || null,
    created_by: me.email.toLowerCase(),
    created_by_name: me.name || null,
  };
  btn.disabled = true;
  setStatus("accoladeStatus", "info", "⏳ Saving…");
  try {
    await settyAuthReady;
    const res = await fetch(SUPABASE_URL + "/rest/v1/pms_accolades", { method: "POST", headers: SB_HEADERS, body: JSON.stringify(row) });
    if (res.status === 409) { setStatus("accoladeStatus", "info", "This email is already on the wall."); return; }
    if (res.status === 401 || res.status === 403) { setStatus("accoladeStatus", "error", SIGNED_OUT_SAVE_MSG); return; }
    if (!res.ok) throw new Error("HTTP " + res.status + " " + (await res.text()).slice(0, 160));
    const first = people[0].name.split(/\s+/)[0];
    setStatus("accoladeStatus", "success", "🏆 On the wall. " + (people.some(p => p.email) ? first + (people.length > 1 ? " and the others get" : " gets") + " an email." : ""));
    const status = document.getElementById("accoladeStatus");
    const link = document.createElement("a");
    link.href = "#"; link.textContent = " See it →";
    link.onclick = (ev) => {
      ev.preventDefault();
      if (Office?.context?.ui?.openBrowserWindow) Office.context.ui.openBrowserWindow(ACCOLADES_PAGE_URL);
      else window.open(ACCOLADES_PAGE_URL, "_blank");
    };
    status.appendChild(link);
  } catch (e) {
    setStatus("accoladeStatus", "error", "Couldn't save it: " + (e?.message || e));
  } finally {
    btn.disabled = false;
  }
}

function wireAccoladeForm() {
  const toggle = document.getElementById("accoladeToggle");
  if (!toggle) return;
  toggle.onclick = () => { void openAccoladeForm(); };
  document.getElementById("accoladeCancel").onclick = closeAccoladeForm;
  document.getElementById("accoladeSave").onclick = () => { void saveAccolade(); };
}

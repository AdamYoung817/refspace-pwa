(() => {
  "use strict";

  const STORAGE_KEYS = {
    config: "refspace_config_v1",
    cache: "refspace_cache_v1",
    theme: "refspace_theme_v1",
    seen: "refspace_seen_v1",
    notifs: "refspace_notifs_v1",
  };

  const DEFAULT_SHEET_URL = "";

  const STATUS_OPTIONS = ["", "To Read", "Reading", "Read", "Key Ref"];
  const PAGE_SIZE = 60;

  const state = {
    config: { scriptUrl: "", token: "" },
    papers: [],
    filtered: [],
    spreadsheetUrl: DEFAULT_SHEET_URL,
    syncedAt: "",
    isLive: false,
    isSyncing: false,
    query: "",
    scope: "kw_abs", // default: Keywords & Notes + Abstract
    filterStatus: "",
    filterType: "",
    filterJournal: "",
    filterYear: "",
    filterPdf: "",
    filterKeyword: "",
    filterNewIds: null, // Set of paperIds when filtering main list to newly added papers
    sortBy: "date_desc",
    expandAllAbs: false,
    expandedAbs: new Set(),
    editingKw: null, // { paperId, index }
    rowSync: new Map(), // paperId -> { state: 'saving'|'saved'|'error', msg, retryFn }
    seenIds: new Set(),
    notifications: [], // [{ id, citationKey, title, journal, publishDate, pdfUrl, doiLink, keywords, discoveredAt, read }]
    upload: {
      targetPaper: null,
      file: null,
      arrayBuffer: null,
      extracted: null,
      matchedPaper: null,
      forceNew: false,
    },
    visibleCount: PAGE_SIZE,
    deferredInstallPrompt: null,
  };

  // DOM refs
  const $ = (id) => document.getElementById(id);
  const el = {
    syncMeta: $("syncMeta"),
    uploadPdfBtn: $("uploadPdfBtn"),
    notifBtn: $("notifBtn"),
    notifBadge: $("notifBadge"),
    themeToggleBtn: $("themeToggleBtn"),
    themeColorMeta: $("themeColorMeta"),
    openSheetLink: $("openSheetLink"),
    installBtn: $("installBtn"),
    syncBtn: $("syncBtn"),
    settingsBtn: $("settingsBtn"),
    bannerSettingsBtn: $("bannerSettingsBtn"),
    previewBanner: $("previewBanner"),
    searchInput: $("searchInput"),
    clearSearchBtn: $("clearSearchBtn"),
    scopeKwAbs: $("scopeKwAbs"),
    scopeAll: $("scopeAll"),
    filterStatus: $("filterStatus"),
    filterType: $("filterType"),
    filterJournal: $("filterJournal"),
    filterYear: $("filterYear"),
    filterPdf: $("filterPdf"),
    sortBy: $("sortBy"),
    toggleAllAbsBtn: $("toggleAllAbsBtn"),
    resetFiltersBtn: $("resetFiltersBtn"),
    resultCount: $("resultCount"),
    activeKeywordFilter: $("activeKeywordFilter"),
    paperList: $("paperList"),
    loadMoreWrap: $("loadMoreWrap"),
    loadMoreBtn: $("loadMoreBtn"),
    showAllBtn: $("showAllBtn"),
    emptyState: $("emptyState"),
    emptyResetBtn: $("emptyResetBtn"),
    uploadModal: $("uploadModal"),
    uploadTitle: $("uploadTitle"),
    closeUploadBtn: $("closeUploadBtn"),
    uploadTargetBanner: $("uploadTargetBanner"),
    uploadDropzone: $("uploadDropzone"),
    uploadFileInput: $("uploadFileInput"),
    uploadProgress: $("uploadProgress"),
    uploadReviewWrap: $("uploadReviewWrap"),
    uploadMatchNotice: $("uploadMatchNotice"),
    uploadFilenamePreview: $("uploadFilenamePreview"),
    uploadNewFields: $("uploadNewFields"),
    upTitle: $("upTitle"),
    upAuthors: $("upAuthors"),
    upCiteKey: $("upCiteKey"),
    upJournal: $("upJournal"),
    upDoi: $("upDoi"),
    upDate: $("upDate"),
    upType: $("upType"),
    upStatus: $("upStatus"),
    upAbstract: $("upAbstract"),
    upKeywords: $("upKeywords"),
    uploadChooseOtherBtn: $("uploadChooseOtherBtn"),
    cancelUploadBtn: $("cancelUploadBtn"),
    confirmUploadBtn: $("confirmUploadBtn"),
    notifModal: $("notifModal"),
    notifUnreadSummary: $("notifUnreadSummary"),
    closeNotifBtn: $("closeNotifBtn"),
    filterNewInListBtn: $("filterNewInListBtn"),
    markAllReadBtn: $("markAllReadBtn"),
    clearNotifBtn: $("clearNotifBtn"),
    notifList: $("notifList"),
    settingsModal: $("settingsModal"),
    closeSettingsBtn: $("closeSettingsBtn"),
    cancelSettingsBtn: $("cancelSettingsBtn"),
    saveSettingsBtn: $("saveSettingsBtn"),
    disconnectBtn: $("disconnectBtn"),
    scriptUrlInput: $("scriptUrlInput"),
    scriptTokenInput: $("scriptTokenInput"),
    settingsFeedback: $("settingsFeedback"),
    toast: $("toast"),
  };

  // ---------- Helpers ----------

  function paperId(p) {
    return (p.citationKey || p.title || String(p.rowNumber || "")).toLowerCase();
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function safeHttpUrl(url) {
    const s = String(url || "").trim();
    return /^https?:\/\//i.test(s) ? s : "";
  }

  function parseQueryTerms(q) {
    const terms = [];
    const re = /"([^"]+)"|(\S+)/g;
    let m;
    while ((m = re.exec(q || "")) !== null) {
      const t = (m[1] || m[2] || "").trim().toLowerCase();
      if (t) terms.push(t);
    }
    return terms;
  }

  function escapeRegExp(s) {
    return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }

  function highlightText(text, terms) {
    const raw = String(text || "");
    if (!terms || !terms.length || !raw) return escapeHtml(raw);
    const unique = [...new Set(terms)].sort((a, b) => b.length - a.length);
    const re = new RegExp(`(${unique.map(escapeRegExp).join("|")})`, "gi");
    let out = "";
    let last = 0;
    let m;
    while ((m = re.exec(raw)) !== null) {
      if (m.index > last) out += escapeHtml(raw.slice(last, m.index));
      out += `<mark>${escapeHtml(m[0])}</mark>`;
      last = m.index + m[0].length;
    }
    if (last < raw.length) out += escapeHtml(raw.slice(last));
    return out;
  }

  function formatSyncTime(iso) {
    if (!iso) return "";
    try {
      const d = new Date(iso);
      if (Number.isNaN(d.getTime())) return "";
      return d.toLocaleString(undefined, {
        month: "short",
        day: "numeric",
        hour: "2-digit",
        minute: "2-digit",
      });
    } catch {
      return "";
    }
  }

  let toastTimer = null;
  function showToast(msg, isError = false) {
    el.toast.textContent = msg;
    el.toast.classList.toggle("err", Boolean(isError));
    el.toast.classList.remove("hidden");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.toast.classList.add("hidden"), isError ? 4500 : 2800);
  }

  function extractYear(dateStr) {
    const m = String(dateStr || "").match(/(19|20)\d{2}/);
    return m ? m[0] : "";
  }

  function dateSortTuple(dateStr) {
    const parts = String(dateStr || "").split("-");
    const y = parseInt(parts[0], 10) || 0;
    const mo = parseInt(parts[1], 10) || 0;
    const da = parseInt(parts[2], 10) || 0;
    return y * 10000 + mo * 100 + da;
  }

  // ---------- Theme (Daylight / Night) ----------

  function applyTheme(theme) {
    const mode = theme === "dark" ? "dark" : "light";
    document.documentElement.dataset.theme = mode;
    try {
      localStorage.setItem(STORAGE_KEYS.theme, mode);
    } catch {}
    if (el.themeToggleBtn) {
      el.themeToggleBtn.textContent = mode === "dark" ? "☀ Daylight" : "☾ Night";
      el.themeToggleBtn.title =
        mode === "dark" ? "Switch to Daylight mode" : "Switch to Night mode";
    }
    if (el.themeColorMeta) {
      el.themeColorMeta.setAttribute("content", mode === "dark" ? "#0f172a" : "#1f3864");
    }
  }

  function initTheme() {
    let saved = "";
    try {
      saved = localStorage.getItem(STORAGE_KEYS.theme) || "";
    } catch {}
    applyTheme(saved === "dark" ? "dark" : "light");
  }

  // ---------- Storage ----------

  function loadConfig() {
    try {
      const raw = localStorage.getItem(STORAGE_KEYS.config);
      if (raw) {
        const parsed = JSON.parse(raw);
        state.config = {
          scriptUrl: String(parsed.scriptUrl || "").trim(),
          token: String(parsed.token || "").trim(),
        };
      }
    } catch {
      state.config = { scriptUrl: "", token: "" };
    }
    state.isLive = Boolean(state.config.scriptUrl && state.config.token);
  }

  function saveConfig(scriptUrl, token) {
    state.config = {
      scriptUrl: String(scriptUrl || "").trim(),
      token: String(token || "").trim(),
    };
    state.isLive = Boolean(state.config.scriptUrl && state.config.token);
    if (state.isLive) {
      localStorage.setItem(STORAGE_KEYS.config, JSON.stringify(state.config));
    } else {
      localStorage.removeItem(STORAGE_KEYS.config);
    }
  }

  function saveCache() {
    try {
      localStorage.setItem(
        STORAGE_KEYS.cache,
        JSON.stringify({
          spreadsheetUrl: state.spreadsheetUrl,
          syncedAt: state.syncedAt,
          isLive: state.isLive,
          papers: state.papers,
        })
      );
    } catch {
      // Ignore storage quota errors
    }
  }

  function loadCache() {
    try {
      const raw = localStorage.getItem(STORAGE_KEYS.cache);
      if (!raw) return false;
      const parsed = JSON.parse(raw);
      if (!Array.isArray(parsed.papers) || !parsed.papers.length) return false;
      state.papers = parsed.papers;
      state.spreadsheetUrl = parsed.spreadsheetUrl || DEFAULT_SHEET_URL;
      state.syncedAt = parsed.syncedAt || "";
      return true;
    } catch {
      return false;
    }
  }

  // ---------- In-App Notifications ----------

  function loadNotifications() {
    try {
      const seenRaw = localStorage.getItem(STORAGE_KEYS.seen);
      if (seenRaw) {
        const arr = JSON.parse(seenRaw);
        if (Array.isArray(arr)) state.seenIds = new Set(arr);
      }
      const notifsRaw = localStorage.getItem(STORAGE_KEYS.notifs);
      if (notifsRaw) {
        const arr = JSON.parse(notifsRaw);
        if (Array.isArray(arr)) state.notifications = arr;
      }
    } catch {
      state.seenIds = new Set();
      state.notifications = [];
    }
  }

  function saveNotifications() {
    try {
      localStorage.setItem(STORAGE_KEYS.seen, JSON.stringify([...state.seenIds]));
      localStorage.setItem(STORAGE_KEYS.notifs, JSON.stringify(state.notifications.slice(0, 100)));
    } catch {}
  }

  function isRecentAiDaily(paper) {
    const kws = paper.keywords || [];
    const hasAiDaily = kws.some((k) => k.toLowerCase() === "ai-daily");
    if (!hasAiDaily) return false;
    const addedTag = kws.find((k) => /^added:\d{4}-\d{2}-\d{2}$/i.test(k));
    if (!addedTag) return true;
    const dt = new Date(addedTag.slice(6) + "T00:00:00Z");
    if (Number.isNaN(dt.getTime())) return true;
    const ageDays = (Date.now() - dt.getTime()) / (1000 * 60 * 60 * 24);
    return ageDays <= 7;
  }

  function recordNewPapersFromSync(papers) {
    const isFirstBaseline = state.seenIds.size === 0;
    const byId = new Map();
    for (const p of papers) {
      byId.set(paperId(p), p);
    }

    // Refresh metadata on any existing notification items (e.g. if user added PDF later)
    for (const n of state.notifications) {
      const live = byId.get(n.id);
      if (live) {
        n.pdfUrl = live.pdfUrl || "";
        n.doiLink = live.doiLink || n.doiLink;
        n.keywords = live.keywords || n.keywords;
      }
    }

    const newlyAdded = [];
    const nowIso = new Date().toISOString();
    const existingNotifIds = new Set(state.notifications.map((n) => n.id));

    for (const p of papers) {
      const id = paperId(p);
      if (!id) continue;
      if (isFirstBaseline) {
        state.seenIds.add(id);
        // On a brand-new device, still surface recent AI-daily papers (last 7 days)
        if (isRecentAiDaily(p) && !existingNotifIds.has(id)) {
          newlyAdded.push(p);
        }
      } else if (!state.seenIds.has(id)) {
        state.seenIds.add(id);
        if (!existingNotifIds.has(id)) {
          newlyAdded.push(p);
        }
      }
    }

    if (newlyAdded.length) {
      const items = newlyAdded.map((p) => ({
        id: paperId(p),
        citationKey: p.citationKey || "",
        title: p.title || "(Untitled)",
        journal: p.journal || "",
        publishDate: p.publishDate || "",
        pdfUrl: p.pdfUrl || "",
        doiLink: p.doiLink || "",
        keywords: p.keywords || [],
        discoveredAt: nowIso,
        read: false,
      }));
      state.notifications = [...items, ...state.notifications].slice(0, 100);
    }

    saveNotifications();
    renderNotifBadge();
    return newlyAdded.length;
  }

  function unreadNotifCount() {
    return state.notifications.reduce((acc, n) => acc + (n.read ? 0 : 1), 0);
  }

  function renderNotifBadge() {
    const unread = unreadNotifCount();
    el.notifBadge.textContent = unread > 99 ? "99+" : String(unread);
    el.notifBadge.classList.toggle("hidden", unread === 0);
    el.notifBtn.classList.toggle("has-unread", unread > 0);
  }

  function openNotifModal() {
    renderNotifModal();
    el.notifModal.classList.remove("hidden");
  }

  function closeNotifModal() {
    el.notifModal.classList.add("hidden");
  }

  function renderNotifModal() {
    const unread = unreadNotifCount();
    el.notifUnreadSummary.textContent = unread
      ? `${unread} unread · ${state.notifications.length} total`
      : state.notifications.length
      ? `All caught up · ${state.notifications.length} recent`
      : "No newly added papers yet";

    el.markAllReadBtn.disabled = unread === 0;
    el.clearNotifBtn.disabled = state.notifications.length === 0;
    el.filterNewInListBtn.classList.toggle("hidden", state.notifications.length === 0);

    if (!state.notifications.length) {
      el.notifList.innerHTML =
        '<div class="notif-empty">When new papers are added to <strong>Literature_Library</strong> (by your daily grabber or manually) and synced, they will appear here.</div>';
      return;
    }

    const frag = document.createDocumentFragment();
    for (const item of state.notifications) {
      const div = document.createElement("div");
      div.className = `notif-item ${item.read ? "" : "unread"}`;

      const pdfHref = safeHttpUrl(item.pdfUrl);
      const doiHref = safeHttpUrl(item.doiLink);
      const when = formatSyncTime(item.discoveredAt);
      const awaitingBadge = !pdfHref ? '<span class="notif-tag pdf-needed">Awaiting PDF</span>' : "";

      div.innerHTML = `
        <div class="notif-item-head">
          <button type="button" class="notif-paper-btn">
            ${item.read ? "" : '<span class="notif-dot" aria-hidden="true"></span>'}${escapeHtml(item.title)}
          </button>
        </div>
        <div class="notif-item-meta">
          ${item.journal ? `<span class="meta-journal">${escapeHtml(item.journal)}</span>` : ""}
          ${item.publishDate ? `<span>${escapeHtml(item.publishDate)}</span>` : ""}
          ${when ? `<span>Synced ${escapeHtml(when)}</span>` : ""}
          ${awaitingBadge}
        </div>
        <div class="notif-item-actions">
          ${pdfHref ? `<a class="doi-link" href="${escapeHtml(pdfHref)}" target="_blank" rel="noopener noreferrer">Open PDF ↗</a>` : '<button type="button" class="link-btn notif-upload-pdf">↑ Upload PDF</button>'}
          ${doiHref ? `<a class="doi-link" href="${escapeHtml(doiHref)}" target="_blank" rel="noopener noreferrer">DOI ↗</a>` : ""}
          ${item.read ? "" : '<button type="button" class="link-btn mark-one-read">Mark read</button>'}
        </div>
      `;

      div.querySelector(".notif-paper-btn").addEventListener("click", () => {
        item.read = true;
        saveNotifications();
        renderNotifBadge();
        closeNotifModal();
        jumpToPaper(item.id);
      });

      const upBtn = div.querySelector(".notif-upload-pdf");
      if (upBtn) {
        upBtn.addEventListener("click", () => {
          const livePaper = state.papers.find((p) => paperId(p) === item.id) || null;
          closeNotifModal();
          openUploadModal(livePaper);
        });
      }

      const markOne = div.querySelector(".mark-one-read");
      if (markOne) {
        markOne.addEventListener("click", () => {
          item.read = true;
          saveNotifications();
          renderNotifBadge();
          renderNotifModal();
        });
      }

      frag.appendChild(div);
    }

    el.notifList.innerHTML = "";
    el.notifList.appendChild(frag);
  }

  function jumpToPaper(id) {
    // Clear filters so target paper is guaranteed visible
    state.query = "";
    state.filterStatus = "";
    state.filterType = "";
    state.filterJournal = "";
    state.filterYear = "";
    state.filterPdf = "";
    state.filterKeyword = "";
    state.filterNewIds = null;
    el.searchInput.value = "";
    el.filterStatus.value = "";
    el.filterType.value = "";
    el.filterJournal.value = "";
    el.filterYear.value = "";
    el.filterPdf.value = "";
    state.expandedAbs.add(id);

    applyFiltersAndRender();
    const idx = state.filtered.findIndex((p) => paperId(p) === id);
    if (idx >= state.visibleCount) {
      state.visibleCount = idx + 10;
      renderPaperList(parseQueryTerms(state.query));
    }
    const card = document.querySelector(`.paper-item[data-pid="${CSS.escape(id)}"]`);
    if (card) {
      card.scrollIntoView({ behavior: "smooth", block: "center" });
      card.classList.add("just-focused");
      setTimeout(() => card.classList.remove("just-focused"), 2400);
    }
  }

  // ---------- Apps Script Two-Way Sync ----------

  async function apiGet(action) {
    const url = new URL(state.config.scriptUrl);
    url.searchParams.set("action", action);
    url.searchParams.set("token", state.config.token);
    url.searchParams.set("_t", String(Date.now()));
    const res = await fetch(url.toString(), { method: "GET", redirect: "follow" });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    if (!data || !data.ok) throw new Error((data && data.error) || "Sync request failed");
    return data;
  }

  async function apiPost(payload) {
    // Send as text/plain to avoid CORS OPTIONS preflight against Google Apps Script
    const res = await fetch(state.config.scriptUrl, {
      method: "POST",
      redirect: "follow",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({ ...payload, token: state.config.token }),
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    if (!data || !data.ok) throw new Error((data && data.error) || "Update failed");
    return data;
  }

  async function syncFromSheet({ silent = false } = {}) {
    if (!state.isLive) {
      openSettingsModal();
      return;
    }
    if (state.isSyncing) return;

    state.isSyncing = true;
    el.syncBtn.disabled = true;
    el.syncBtn.textContent = "Syncing...";
    updateHeaderMeta("Syncing with Google Sheets...");

    try {
      const prevCount = state.papers.length;
      const data = await apiGet("list");
      state.papers = Array.isArray(data.papers) ? data.papers : [];
      state.spreadsheetUrl = data.spreadsheetUrl || state.spreadsheetUrl || DEFAULT_SHEET_URL;
      state.syncedAt = data.syncedAt || new Date().toISOString();
      updateSheetLink();
      const newlyDiscovered = recordNewPapersFromSync(state.papers);
      saveCache();
      populateFilterOptions();
      applyFiltersAndRender();
      updateHeaderMeta();

      if (newlyDiscovered > 0) {
        showToast(
          `${newlyDiscovered} new paper${newlyDiscovered === 1 ? "" : "s"} added — click 🔔 New to review`
        );
      } else if (!silent) {
        const diff = state.papers.length - prevCount;
        const delta =
          prevCount > 0 && diff !== 0
            ? ` (${diff > 0 ? "+" : ""}${diff} paper${Math.abs(diff) === 1 ? "" : "s"})`
            : "";
        showToast(`Synced ${state.papers.length} papers from Google Sheets${delta}`);
      }
    } catch (err) {
      updateHeaderMeta(`Sync error: ${err.message}`, true);
      showToast(`Sync failed: ${err.message}`, true);
    } finally {
      state.isSyncing = false;
      el.syncBtn.disabled = false;
      el.syncBtn.textContent = "Sync";
    }
  }

  async function updatePaperKeywords(paper, nextKeywords) {
    const id = paperId(paper);
    const cleaned = nextKeywords.map((k) => String(k || "").trim()).filter(Boolean);
    paper.keywords = cleaned;
    saveCache();

    if (!state.isLive) {
      state.rowSync.set(id, { state: "saved", msg: "Saved locally (connect Settings to sync)" });
      applyFiltersAndRender({ keepVisibleCount: true });
      return;
    }

    state.rowSync.set(id, { state: "saving", msg: "Syncing to sheet..." });
    applyFiltersAndRender({ keepVisibleCount: true });

    try {
      const res = await apiPost({
        action: "update_keywords",
        citationKey: paper.citationKey,
        title: paper.title,
        keywords: cleaned,
      });
      if (Array.isArray(res.keywords)) {
        paper.keywords = res.keywords;
      }
      state.syncedAt = res.updatedAt || new Date().toISOString();
      saveCache();
      state.rowSync.set(id, { state: "saved", msg: "Synced to sheet ✓" });
      updateHeaderMeta();
      applyFiltersAndRender({ keepVisibleCount: true });
      setTimeout(() => {
        const cur = state.rowSync.get(id);
        if (cur && cur.state === "saved") {
          state.rowSync.delete(id);
          renderRowSyncState(id);
        }
      }, 2600);
    } catch (err) {
      state.rowSync.set(id, {
        state: "error",
        msg: `Sync failed: ${err.message}`,
        retryFn: () => updatePaperKeywords(paper, cleaned),
      });
      applyFiltersAndRender({ keepVisibleCount: true });
      showToast(`Could not sync keywords: ${err.message}`, true);
    }
  }

  async function updatePaperStatus(paper, nextStatus) {
    const id = paperId(paper);
    paper.status = nextStatus;
    saveCache();

    if (!state.isLive) {
      state.rowSync.set(id, { state: "saved", msg: "Saved locally" });
      applyFiltersAndRender({ keepVisibleCount: true });
      return;
    }

    state.rowSync.set(id, { state: "saving", msg: "Updating status..." });
    renderRowSyncState(id);

    try {
      const res = await apiPost({
        action: "update_status",
        citationKey: paper.citationKey,
        title: paper.title,
        status: nextStatus,
      });
      state.syncedAt = res.updatedAt || new Date().toISOString();
      saveCache();
      state.rowSync.set(id, { state: "saved", msg: "Status synced ✓" });
      updateHeaderMeta();
      renderRowSyncState(id);
      setTimeout(() => {
        const cur = state.rowSync.get(id);
        if (cur && cur.state === "saved") {
          state.rowSync.delete(id);
          renderRowSyncState(id);
        }
      }, 2200);
    } catch (err) {
      state.rowSync.set(id, {
        state: "error",
        msg: `Status sync failed`,
        retryFn: () => updatePaperStatus(paper, nextStatus),
      });
      renderRowSyncState(id);
      showToast(`Status sync failed: ${err.message}`, true);
    }
  }

  // ---------- Filters & Sorting ----------

  function populateFilterOptions() {
    const types = new Map();
    const journals = new Map();
    const years = new Map();

    for (const p of state.papers) {
      if (p.type) types.set(p.type, (types.get(p.type) || 0) + 1);
      if (p.journal) journals.set(p.journal, (journals.get(p.journal) || 0) + 1);
      const yr = extractYear(p.publishDate);
      if (yr) years.set(yr, (years.get(yr) || 0) + 1);
    }

    const fillSelect = (selectEl, defaultLabel, entries, currentVal) => {
      selectEl.innerHTML = `<option value="">${defaultLabel}</option>`;
      for (const [val, count] of entries) {
        const opt = document.createElement("option");
        opt.value = val;
        opt.textContent = `${val} (${count})`;
        selectEl.appendChild(opt);
      }
      selectEl.value = currentVal && entries.some(([v]) => v === currentVal) ? currentVal : "";
    };

    fillSelect(
      el.filterType,
      "All Types",
      [...types.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])),
      state.filterType
    );
    fillSelect(
      el.filterJournal,
      "All Journals",
      [...journals.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])),
      state.filterJournal
    );
    fillSelect(
      el.filterYear,
      "All Years",
      [...years.entries()].sort((a, b) => b[0].localeCompare(a[0])),
      state.filterYear
    );
  }

  function applyFiltersAndRender({ keepVisibleCount = false } = {}) {
    const terms = parseQueryTerms(state.query);
    const kwFilterLower = state.filterKeyword.toLowerCase();

    const matched = state.papers.filter((p) => {
      if (state.filterStatus === "__EMPTY__" && p.status) return false;
      if (state.filterStatus && state.filterStatus !== "__EMPTY__" && p.status !== state.filterStatus) {
        return false;
      }
      if (state.filterType && p.type !== state.filterType) return false;
      if (state.filterJournal && p.journal !== state.filterJournal) return false;
      if (state.filterYear && extractYear(p.publishDate) !== state.filterYear) return false;
      if (state.filterPdf === "has" && !safeHttpUrl(p.pdfUrl)) return false;
      if (state.filterPdf === "missing" && safeHttpUrl(p.pdfUrl)) return false;
      if (kwFilterLower) {
        const hasKw = (p.keywords || []).some((k) => k.toLowerCase() === kwFilterLower);
        if (!hasKw) return false;
      }
      if (state.filterNewIds && !state.filterNewIds.has(paperId(p))) {
        return false;
      }

      if (terms.length) {
        const kwAbsHaystack = `${(p.keywords || []).join(" ")} ${p.abstract || ""}`.toLowerCase();
        const haystack =
          state.scope === "all"
            ? `${kwAbsHaystack} ${p.title || ""} ${p.authors || ""} ${p.journal || ""} ${p.citationKey || ""} ${p.doiLink || ""} ${p.publishDate || ""}`.toLowerCase()
            : kwAbsHaystack;
        for (const t of terms) {
          if (!haystack.includes(t)) return false;
        }
      }
      return true;
    });

    matched.sort((a, b) => {
      if (state.sortBy === "date_desc") {
        return (
          dateSortTuple(b.publishDate) - dateSortTuple(a.publishDate) ||
          (a.citationKey || "").localeCompare(b.citationKey || "")
        );
      }
      if (state.sortBy === "date_asc") {
        return (
          dateSortTuple(a.publishDate) - dateSortTuple(b.publishDate) ||
          (a.citationKey || "").localeCompare(b.citationKey || "")
        );
      }
      if (state.sortBy === "cite_asc") {
        return (a.citationKey || "").localeCompare(b.citationKey || "");
      }
      if (state.sortBy === "title_asc") {
        return (a.title || "").localeCompare(b.title || "");
      }
      return 0;
    });

    state.filtered = matched;
    if (!keepVisibleCount) {
      state.visibleCount = PAGE_SIZE;
    }

    renderControlsState();
    renderPaperList(terms);
  }

  function renderControlsState() {
    const hasFilters = Boolean(
      state.query.trim() ||
        state.filterStatus ||
        state.filterType ||
        state.filterJournal ||
        state.filterYear ||
        state.filterPdf ||
        state.filterKeyword ||
        state.filterNewIds
    );
    el.clearSearchBtn.classList.toggle("hidden", !state.query);
    el.resetFiltersBtn.classList.toggle("hidden", !hasFilters);

    const total = state.papers.length;
    const shown = state.filtered.length;
    el.resultCount.textContent =
      shown === total
        ? `${total} papers`
        : `Showing ${shown} of ${total} papers`;

    if (state.filterKeyword) {
      el.activeKeywordFilter.innerHTML = `Keyword: <strong>${escapeHtml(state.filterKeyword)}</strong> <button type="button" id="clearKwFilterBtn" aria-label="Remove keyword filter">×</button>`;
      el.activeKeywordFilter.classList.remove("hidden");
      $("clearKwFilterBtn").addEventListener("click", () => {
        state.filterKeyword = "";
        applyFiltersAndRender();
      });
    } else if (state.filterNewIds) {
      el.activeKeywordFilter.innerHTML = `Filter: <strong>Newly added papers</strong> <button type="button" id="clearKwFilterBtn" aria-label="Remove new papers filter">×</button>`;
      el.activeKeywordFilter.classList.remove("hidden");
      $("clearKwFilterBtn").addEventListener("click", () => {
        state.filterNewIds = null;
        applyFiltersAndRender();
      });
    } else {
      el.activeKeywordFilter.classList.add("hidden");
      el.activeKeywordFilter.innerHTML = "";
    }

    el.toggleAllAbsBtn.textContent = state.expandAllAbs ? "Collapse abstracts" : "Expand abstracts";
  }

  function updateHeaderMeta(overrideText = "", isError = false) {
    el.previewBanner.classList.toggle("hidden", state.isLive);
    el.syncMeta.classList.remove("is-live", "is-error");

    if (overrideText) {
      el.syncMeta.textContent = overrideText;
      if (isError) el.syncMeta.classList.add("is-error");
      return;
    }

    if (state.isLive) {
      el.syncMeta.classList.add("is-live");
      const when = formatSyncTime(state.syncedAt);
      el.syncMeta.textContent = when
        ? `Live sync · ${state.papers.length} papers · ${when}`
        : `Live sync · ${state.papers.length} papers`;
    } else {
      el.syncMeta.textContent = state.papers.length ? `Cached · ${state.papers.length} papers` : "Not connected — open Settings";
    }
  }


  function updateSheetLink() {
    const href = safeHttpUrl(state.spreadsheetUrl);
    if (href) {
      el.openSheetLink.href = href;
      el.openSheetLink.classList.remove("hidden");
    } else {
      el.openSheetLink.href = "#";
      el.openSheetLink.classList.add("hidden");
    }
  }

  function renderRowSyncState(id) {
    const node = document.querySelector(`.row-sync-state[data-pid="${CSS.escape(id)}"]`);
    if (!node) return;
    const info = state.rowSync.get(id);
    if (!info) {
      node.textContent = "";
      node.className = "row-sync-state";
      return;
    }
    node.className = `row-sync-state ${info.state}`;
    if (info.state === "error" && info.retryFn) {
      node.innerHTML = `${escapeHtml(info.msg)} <button type="button" class="link-btn retry-row-btn">Retry</button>`;
      node.querySelector(".retry-row-btn").addEventListener("click", info.retryFn);
    } else {
      node.textContent = info.msg;
    }
  }

  // ---------- Rendering ----------

  function renderPaperList(terms) {
    const list = state.filtered;
    if (!list.length) {
      el.paperList.innerHTML = "";
      el.paperList.classList.add("hidden");
      el.loadMoreWrap.classList.add("hidden");
      el.emptyState.classList.remove("hidden");
      const msgEl = el.emptyState.querySelector("p");
      if (!state.isLive && !state.papers.length) {
        if (msgEl) msgEl.textContent = "Connect your Google Sheets Apps Script in Settings to load your library.";
        el.emptyResetBtn.textContent = "Open Settings";
        el.emptyResetBtn.dataset.mode = "settings";
      } else {
        if (msgEl) msgEl.textContent = "No papers match your current search or filters.";
        el.emptyResetBtn.textContent = "Clear search & filters";
        el.emptyResetBtn.dataset.mode = "reset";
      }
      return;
    }

    el.paperList.classList.remove("hidden");
    el.emptyState.classList.add("hidden");

    const slice = list.slice(0, state.visibleCount);
    const frag = document.createDocumentFragment();

    for (const p of slice) {
      frag.appendChild(buildPaperNode(p, terms));
    }

    el.paperList.innerHTML = "";
    el.paperList.appendChild(frag);

    const remaining = list.length - slice.length;
    if (remaining > 0) {
      el.loadMoreWrap.classList.remove("hidden");
      el.loadMoreBtn.textContent = `Load ${Math.min(PAGE_SIZE, remaining)} more (${remaining} remaining)`;
      el.showAllBtn.textContent = `Show all ${list.length}`;
    } else {
      el.loadMoreWrap.classList.add("hidden");
    }
  }

  function buildPaperNode(paper, terms) {
    const id = paperId(paper);
    const article = document.createElement("article");
    article.className = "paper-item";
    article.dataset.pid = id;

    const highlightAll = state.scope === "all" ? terms : [];
    const titleHtml = highlightText(paper.title || "(Untitled)", highlightAll);

    // Citation Key with clickable Google Drive PDF link (+ delete button) or inline ↑ PDF button when missing
    const pdfHref = safeHttpUrl(paper.pdfUrl);
    const ckLabel = escapeHtml(paper.citationKey || "Open PDF");
    const citeHtml = pdfHref
      ? `<span class="pdf-link-group"><a class="pdf-link" href="${escapeHtml(pdfHref)}" target="_blank" rel="noopener noreferrer" title="Open PDF in Google Drive">PDF · ${ckLabel} ↗</a><button type="button" class="pdf-del-btn" title="Delete PDF (moves Drive PDF to Trash &amp; unlinks Citation Key)" aria-label="Delete PDF">×</button></span>`
      : `<span class="cite-plain" title="No Google Drive PDF linked yet">${ckLabel}</span><button type="button" class="inline-upload-btn" title="Upload PDF, verify match, auto-rename to Storage, and link">↑ PDF</button>`;

    const isReview = String(paper.type || "").toLowerCase() === "review";
    const typeHtml = paper.type
      ? `<span class="type-badge ${isReview ? "is-review" : ""}">${escapeHtml(paper.type)}</span>`
      : "";

    const statusOpts =
      paper.status && !STATUS_OPTIONS.includes(paper.status)
        ? [...STATUS_OPTIONS, paper.status]
        : STATUS_OPTIONS;
    const statusOptionsHtml = statusOpts
      .map((opt) => {
        const selected = opt === (paper.status || "") ? "selected" : "";
        const label = opt || "Status…";
        return `<option value="${escapeHtml(opt)}" ${selected}>${escapeHtml(label)}</option>`;
      })
      .join("");

    // Meta line: Authors · Journal · Publish Date · DOI Link
    const metaParts = [];
    if (paper.authors) {
      metaParts.push(`<span>${highlightText(paper.authors, highlightAll)}</span>`);
    }
    if (paper.journal) {
      metaParts.push(`<span class="meta-journal">${highlightText(paper.journal, highlightAll)}</span>`);
    }
    if (paper.publishDate) {
      metaParts.push(`<span>${escapeHtml(paper.publishDate)}</span>`);
    }
    const doiHref = safeHttpUrl(paper.doiLink);
    if (doiHref) {
      const shortDoi = doiHref.replace(/^https?:\/\/(dx\.)?doi\.org\//i, "doi:");
      metaParts.push(
        `<a class="doi-link" href="${escapeHtml(doiHref)}" target="_blank" rel="noopener noreferrer">${escapeHtml(shortDoi)} ↗</a>`
      );
    } else if (paper.doiLink) {
      metaParts.push(`<span>${escapeHtml(paper.doiLink)}</span>`);
    }

    // Abstract: auto-expand if search terms match inside abstract
    const absLower = (paper.abstract || "").toLowerCase();
    const absMatched = terms.length > 0 && terms.some((t) => absLower.includes(t));
    const isAbsExpanded = state.expandAllAbs || state.expandedAbs.has(id) || absMatched;
    const absHtml = paper.abstract
      ? `
        <div class="abstract-wrap">
          <div class="abstract-text ${isAbsExpanded ? "" : "clamped"}">${highlightText(paper.abstract, terms)}</div>
          <button type="button" class="abstract-toggle">${isAbsExpanded ? "Hide abstract" : "Show full abstract"}</button>
        </div>
      `
      : "";

    // Keywords & Notes chips
    const kws = paper.keywords || [];
    const kwChipsHtml = kws
      .map((kw, idx) => {
        const isEditing =
          state.editingKw && state.editingKw.paperId === id && state.editingKw.index === idx;
        const isLongNote = kw.length >= 55 || kw.includes("\n");

        if (isEditing) {
          return `
            <form class="kw-edit-form" data-kw-index="${idx}">
              <input type="text" class="kw-edit-input" value="${escapeHtml(kw)}" aria-label="Edit keyword or note" />
              <button type="submit" class="btn btn-sm btn-primary">Save</button>
              <button type="button" class="btn btn-sm btn-ghost kw-edit-cancel">Cancel</button>
            </form>
          `;
        }

        return `
          <span class="kw-chip ${isLongNote ? "is-note" : ""}" data-kw-index="${idx}">
            <span class="kw-text" title="${isLongNote ? "Note" : "Click to filter by this keyword"}">${highlightText(kw, terms)}</span>
            <span class="kw-actions">
              <button type="button" class="kw-act-btn edit" title="Edit" aria-label="Edit keyword or note">✎</button>
              <button type="button" class="kw-act-btn del" title="Remove" aria-label="Remove keyword or note">×</button>
            </span>
          </span>
        `;
      })
      .join("");

    const syncInfo = state.rowSync.get(id);
    const syncClass = syncInfo ? `row-sync-state ${syncInfo.state}` : "row-sync-state";
    const syncText = syncInfo ? escapeHtml(syncInfo.msg) : "";

    article.innerHTML = `
      <div class="paper-head">
        <h2 class="paper-title">${titleHtml}</h2>
        <div class="paper-badges">
          ${citeHtml}
          ${typeHtml}
          <select class="status-select" data-status="${escapeHtml(paper.status || "")}" aria-label="Status">
            ${statusOptionsHtml}
          </select>
        </div>
      </div>
      <div class="paper-meta">${metaParts.join('<span class="meta-sep">·</span>')}</div>
      ${absHtml}
      <div class="kw-section">
        <div class="kw-list">${kwChipsHtml}</div>
        <form class="kw-add-form">
          <input
            type="text"
            class="kw-add-input"
            placeholder="+ Add keyword or note (Enter to save & sync)..."
            aria-label="Add keyword or note"
          />
          <button type="submit" class="btn btn-sm btn-ghost">Add</button>
          <span class="${syncClass}" data-pid="${escapeHtml(id)}">${syncText}</span>
        </form>
      </div>
    `;

    // Wire events
    const inlineUpBtn = article.querySelector(".inline-upload-btn");
    if (inlineUpBtn) {
      inlineUpBtn.addEventListener("click", () => openUploadModal(paper));
    }
    const delPdfBtn = article.querySelector(".pdf-del-btn");
    if (delPdfBtn) {
      delPdfBtn.addEventListener("click", () => handleDeletePdf(paper, delPdfBtn));
    }

    const statusSelect = article.querySelector(".status-select");
    statusSelect.addEventListener("change", () => {
      const val = statusSelect.value;
      statusSelect.dataset.status = val;
      updatePaperStatus(paper, val);
    });

    const absToggle = article.querySelector(".abstract-toggle");
    if (absToggle) {
      absToggle.addEventListener("click", () => {
        const textEl = article.querySelector(".abstract-text");
        const nowClamped = textEl.classList.toggle("clamped");
        if (nowClamped) {
          state.expandedAbs.delete(id);
          absToggle.textContent = "Show full abstract";
        } else {
          state.expandedAbs.add(id);
          absToggle.textContent = "Hide abstract";
        }
      });
    }

    // Wire keyword chip filter / edit / delete
    article.querySelectorAll(".kw-chip").forEach((chip) => {
      const idx = parseInt(chip.dataset.kwIndex, 10);
      const kwVal = (paper.keywords || [])[idx];

      chip.querySelector(".kw-text").addEventListener("click", () => {
        if (kwVal && kwVal.length < 55) {
          state.filterKeyword = state.filterKeyword.toLowerCase() === kwVal.toLowerCase() ? "" : kwVal;
          applyFiltersAndRender();
        }
      });

      chip.querySelector(".edit").addEventListener("click", () => {
        state.editingKw = { paperId: id, index: idx };
        applyFiltersAndRender({ keepVisibleCount: true });
        const input = document.querySelector(`.paper-item[data-pid="${CSS.escape(id)}"] .kw-edit-input`);
        if (input) {
          input.focus();
          input.select();
        }
      });

      chip.querySelector(".del").addEventListener("click", () => {
        if (kwVal && kwVal.length >= 55 && !window.confirm("Remove this note from the paper and Google Sheet?")) {
          return;
        }
        const next = (paper.keywords || []).filter((_, i) => i !== idx);
        state.editingKw = null;
        updatePaperKeywords(paper, next);
      });
    });

    // Wire active inline edit form
    const editForm = article.querySelector(".kw-edit-form");
    if (editForm) {
      const idx = parseInt(editForm.dataset.kwIndex, 10);
      const editInput = editForm.querySelector(".kw-edit-input");
      editForm.addEventListener("submit", (e) => {
        e.preventDefault();
        const val = editInput.value.trim();
        const next = [...(paper.keywords || [])];
        if (!val) {
          next.splice(idx, 1);
        } else {
          next[idx] = val;
        }
        state.editingKw = null;
        updatePaperKeywords(paper, next);
      });
      editForm.querySelector(".kw-edit-cancel").addEventListener("click", () => {
        state.editingKw = null;
        applyFiltersAndRender({ keepVisibleCount: true });
      });
      editInput.addEventListener("keydown", (e) => {
        if (e.key === "Escape") {
          state.editingKw = null;
          applyFiltersAndRender({ keepVisibleCount: true });
        }
      });
    }

    // Wire add keyword/note form
    const addForm = article.querySelector(".kw-add-form");
    const addInput = addForm.querySelector(".kw-add-input");
    addForm.addEventListener("submit", (e) => {
      e.preventDefault();
      const val = addInput.value.trim();
      if (!val) return;
      addInput.value = "";
      const next = [...(paper.keywords || []), val];
      updatePaperKeywords(paper, next);
    });

    if (syncInfo && syncInfo.state === "error" && syncInfo.retryFn) {
      renderRowSyncState(id);
    }

    return article;
  }

  // ---------- PDF Upload, Metadata Extraction & Rename ----------

  function normDoiStr(d) {
    return String(d || "").replace(/^https?:\/\/(dx\.)?doi\.org\//i, "").trim().toLowerCase();
  }

  function normTitleStr(t) {
    return String(t || "").trim().toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
  }

  function titleTokenSimilarity(t1, t2) {
    const tok = (s) =>
      new Set(
        normTitleStr(s)
          .split(" ")
          .filter((w) => w.length > 2)
      );
    const a = tok(t1);
    const b = tok(t2);
    if (!a.size || !b.size) return 0;
    let inter = 0;
    for (const w of a) {
      if (b.has(w)) inter++;
    }
    const jaccard = inter / (a.size + b.size - inter);
    const containment = inter / Math.min(a.size, b.size);
    return Math.max(jaccard, Math.min(a.size, b.size) >= 4 ? 0.85 * containment : jaccard);
  }

  function checkTargetPdfMatch(targetPaper, extracted) {
    const targetDoi = normDoiStr(targetPaper.doiLink);
    const pdfDoi = normDoiStr(extracted.doiLink);
    if (targetDoi && pdfDoi) {
      if (targetDoi === pdfDoi) {
        return { status: "verified", reason: `DOI verified (${pdfDoi})` };
      }
      return {
        status: "mismatch",
        reason: `PDF DOI (${pdfDoi}) does not match expected DOI (${targetDoi}).`,
      };
    }
    const sim = titleTokenSimilarity(targetPaper.title, extracted.title);
    if (sim >= 0.55) {
      return { status: "verified", reason: "Title verified against target row" };
    }
    if (extracted.title && extracted.title.length >= 12) {
      return {
        status: "mismatch",
        reason: `PDF title ("${extracted.title}") does not appear to match this paper.`,
      };
    }
    return {
      status: "unverified",
      reason: "Could not read a DOI or clear title from this PDF (may be scanned). Verify manually before uploading.",
    };
  }

  function findExistingPaperMatch(extracted) {
    const doi = normDoiStr(extracted.doiLink);
    const title = normTitleStr(extracted.title);
    for (const p of state.papers) {
      if (doi && normDoiStr(p.doiLink) === doi) return p;
      if (title && title.length >= 16 && (normTitleStr(p.title) === title || titleTokenSimilarity(p.title, extracted.title) >= 0.78)) {
        return p;
      }
    }
    return null;
  }

  function resetUploadState(targetPaper = null) {
    state.upload = {
      targetPaper: targetPaper || null,
      file: null,
      arrayBuffer: null,
      extracted: null,
      matchedPaper: targetPaper || null,
      matchCheck: null,
      forceNew: false,
    };
    el.uploadFileInput.value = "";
    el.uploadProgress.classList.add("hidden");
    el.uploadReviewWrap.classList.add("hidden");
    el.uploadDropzone.classList.remove("hidden");
    el.uploadChooseOtherBtn.classList.add("hidden");
    el.confirmUploadBtn.classList.add("hidden");
    el.confirmUploadBtn.disabled = false;

    if (targetPaper) {
      el.uploadTitle.textContent = "Attach PDF to Existing Paper";
      el.uploadTargetBanner.innerHTML = `<span>Attaching to <strong>${escapeHtml(targetPaper.citationKey)}</strong> — ${escapeHtml(targetPaper.title)}</span>`;
      el.uploadTargetBanner.classList.remove("hidden");
    } else {
      el.uploadTitle.textContent = "Upload PDF to Ref_space/Storage";
      el.uploadTargetBanner.classList.add("hidden");
      el.uploadTargetBanner.innerHTML = "";
    }
  }

  function openUploadModal(targetPaper = null) {
    resetUploadState(targetPaper);
    el.uploadModal.classList.remove("hidden");
  }

  function closeUploadModal() {
    el.uploadModal.classList.add("hidden");
  }

  function setUploadProgress(msg, kind = "") {
    el.uploadProgress.textContent = msg;
    el.uploadProgress.className = `settings-feedback ${kind}`;
    el.uploadProgress.classList.remove("hidden");
  }

  function updateUploadFilenamePreview() {
    const u = state.upload;
    const isAttach = Boolean(u.matchedPaper && !u.forceNew);
    const ck = isAttach ? u.matchedPaper.citationKey : el.upCiteKey.value.trim();
    const title = isAttach ? u.matchedPaper.title : el.upTitle.value.trim();
    el.uploadFilenamePreview.textContent = window.RefSpacePDF.sanitizeFilenamePreview(ck, title);
  }

  function renderUploadReview() {
    const u = state.upload;
    const isAttach = Boolean(u.matchedPaper && !u.forceNew);

    el.uploadDropzone.classList.add("hidden");
    el.uploadReviewWrap.classList.remove("hidden");
    el.uploadChooseOtherBtn.classList.remove("hidden");
    el.confirmUploadBtn.classList.remove("hidden");

    if (isAttach) {
      const mp = u.matchedPaper;
      const chk = u.matchCheck;
      el.uploadMatchNotice.className = "upload-match-banner";

      if (u.targetPaper && chk && chk.status === "mismatch") {
        el.uploadMatchNotice.classList.add("is-mismatch");
        const detectedTitle = (u.extracted && u.extracted.title) || (u.file && u.file.name) || "Unknown";
        const detectedDoi = (u.extracted && u.extracted.doiLink) ? ` (${u.extracted.doiLink})` : "";
        el.uploadMatchNotice.innerHTML = `
          <span><strong>⚠️ Possible wrong PDF!</strong> ${escapeHtml(chk.reason)}<br/>Detected: <em>${escapeHtml(detectedTitle)}</em>${escapeHtml(detectedDoi)}. Double-check before uploading, or choose another PDF.</span>
        `;
        el.confirmUploadBtn.textContent = "Upload Anyway & Link";
      } else if (u.targetPaper && chk && chk.status === "unverified") {
        el.uploadMatchNotice.classList.add("is-warn");
        el.uploadMatchNotice.innerHTML = `
          <span><strong>Note:</strong> ${escapeHtml(chk.reason)} Will save into <code>Ref_space/Storage</code> under <code>${escapeHtml(mp.citationKey)}</code>.</span>
        `;
        el.confirmUploadBtn.textContent = "Upload & Link PDF";
      } else {
        el.uploadMatchNotice.classList.add("is-verified");
        const switchHtml = !u.targetPaper
          ? '<button type="button" class="link-btn" id="switchToNewPaperBtn">Add as separate new paper instead</button>'
          : "";
        const verifyNote = chk && chk.reason ? ` (${escapeHtml(chk.reason)})` : "";
        el.uploadMatchNotice.innerHTML = `
          <span><strong>✓ Verified match:</strong> <code>${escapeHtml(mp.citationKey)}</code>${verifyNote}. Will rename &amp; save into <code>Ref_space/Storage</code> and link its Citation Key.</span>
          ${switchHtml}
        `;
        el.confirmUploadBtn.textContent = "Upload & Link PDF";
      }

      el.uploadMatchNotice.classList.remove("hidden");
      const swBtn = $("switchToNewPaperBtn");
      if (swBtn) {
        swBtn.addEventListener("click", () => {
          u.forceNew = true;
          renderUploadReview();
        });
      }
      el.uploadNewFields.classList.add("hidden");
    } else {
      el.uploadMatchNotice.className = "upload-match-banner hidden";
      el.uploadNewFields.classList.remove("hidden");
      el.confirmUploadBtn.textContent = "Upload PDF & Add to Library";
    }

    updateUploadFilenamePreview();
  }

  async function handlePdfFileSelected(file) {
    if (!file) return;
    if (!/\.pdf$/i.test(file.name) && file.type !== "application/pdf") {
      setUploadProgress("Please select a valid .pdf file.", "err");
      return;
    }
    const maxBytes = 35 * 1024 * 1024;
    if (file.size > maxBytes) {
      setUploadProgress(
        `This PDF is ${(file.size / 1024 / 1024).toFixed(1)} MB (Apps Script supports up to ~35 MB). Please drop it into Ref_space/Storage manually.`,
        "err"
      );
      return;
    }

    state.upload.file = file;
    el.uploadDropzone.classList.add("hidden");
    el.uploadReviewWrap.classList.add("hidden");
    el.confirmUploadBtn.classList.add("hidden");

    try {
      const existingKeys = new Set(state.papers.map((p) => (p.citationKey || "").toLowerCase()).filter(Boolean));
      const result = await window.RefSpacePDF.lookupMetadata(file, existingKeys, (msg) => {
        setUploadProgress(msg);
      });

      state.upload.arrayBuffer = result.arrayBuffer;
      state.upload.extracted = result.extracted;
      state.upload.matchedPaper = state.upload.targetPaper || findExistingPaperMatch(result.extracted);
      state.upload.matchCheck = state.upload.targetPaper
        ? checkTargetPdfMatch(state.upload.targetPaper, result.extracted)
        : state.upload.matchedPaper
        ? { status: "verified", reason: "Auto-matched in Literature_Library" }
        : null;
      state.upload.forceNew = false;

      // Populate editable form fields (used for new papers or if user switches to new)
      const ex = result.extracted;
      el.upTitle.value = ex.title || "";
      el.upAuthors.value = ex.authors || "";
      el.upCiteKey.value = ex.citationKey || "";
      el.upJournal.value = ex.journal || "";
      el.upDoi.value = ex.doiLink || "";
      el.upDate.value = ex.publishDate || "";
      el.upType.value = ex.type || "Article";
      el.upStatus.value = ex.status || "To Read";
      el.upAbstract.value = ex.abstract || "";
      el.upKeywords.value = "";

      el.uploadProgress.classList.add("hidden");
      renderUploadReview();
    } catch (err) {
      el.uploadDropzone.classList.remove("hidden");
      setUploadProgress(`Failed to read PDF: ${err.message}`, "err");
    }
  }

  async function handleConfirmUploadPdf() {
    if (!state.isLive) {
      setUploadProgress("Connect your Google Apps Script URL & PIN in Settings first to upload PDFs to Storage & Literature_Library.", "err");
      return;
    }
    const u = state.upload;
    if (!u.arrayBuffer) {
      setUploadProgress("No PDF loaded yet.", "err");
      return;
    }

    const isAttach = Boolean(u.matchedPaper && !u.forceNew);
    let paperPayload;
    let targetCitationKey = "";

    if (isAttach) {
      targetCitationKey = u.matchedPaper.citationKey;
      paperPayload = {
        title: u.matchedPaper.title,
        authors: (u.extracted && u.extracted.authors) || "",
        doiLink: u.matchedPaper.doiLink || (u.extracted && u.extracted.doiLink) || "",
        journal: (u.extracted && u.extracted.journal) || "",
        publishDate: (u.extracted && u.extracted.publishDate) || "",
        citationKey: u.matchedPaper.citationKey,
        abstract: (u.extracted && u.extracted.abstract) || "",
      };
    } else {
      const title = el.upTitle.value.trim();
      const citeKey = el.upCiteKey.value.trim();
      if (!title || !citeKey) {
        setUploadProgress("Title and Citation Key are required.", "err");
        return;
      }
      const kws = el.upKeywords.value
        .split(/[;,]/)
        .map((s) => s.trim())
        .filter(Boolean);
      paperPayload = {
        title,
        authors: el.upAuthors.value.trim(),
        doiLink: el.upDoi.value.trim(),
        journal: el.upJournal.value.trim(),
        publishDate: el.upDate.value.trim(),
        citationKey: citeKey,
        status: el.upStatus.value,
        type: el.upType.value || "Article",
        abstract: el.upAbstract.value.trim(),
        keywords: kws,
      };
    }

    el.confirmUploadBtn.disabled = true;
    el.uploadChooseOtherBtn.disabled = true;
    setUploadProgress("Uploading renamed PDF to Ref_space/Storage & updating Literature_Library...");

    try {
      const pdfBase64 = window.RefSpacePDF.arrayBufferToBase64(u.arrayBuffer);
      const res = await apiPost({
        action: "upload_pdf",
        mode: isAttach ? "attach" : "add_or_attach",
        targetCitationKey,
        pdfBase64,
        paper: paperPayload,
      });

      state.syncedAt = res.updatedAt || new Date().toISOString();

      if (res.mode === "attached") {
        const target =
          u.matchedPaper ||
          state.papers.find((p) => (p.citationKey || "").toLowerCase() === (res.citationKey || "").toLowerCase());
        if (target) {
          target.pdfUrl = res.pdfUrl;
          if (res.backfilled && typeof res.backfilled === "object") {
            for (const [k, v] of Object.entries(res.backfilled)) {
              if (v && !target[k]) target[k] = v;
            }
          } else if (res.abstractUpdated && paperPayload.abstract) {
            target.abstract = paperPayload.abstract;
          }
          // Refresh any notification item for this paper too
          const tid = paperId(target);
          for (const n of state.notifications) {
            if (n.id === tid) n.pdfUrl = res.pdfUrl;
          }
          saveNotifications();
        }
        saveCache();
        applyFiltersAndRender({ keepVisibleCount: true });
        updateHeaderMeta();
        closeUploadModal();
        showToast(`Saved "${res.fileName}" to Storage & linked ✓`);
      } else {
        const addedPaper = {
          rowNumber: res.rowNumber,
          ...(res.paper || paperPayload),
          citationKey: res.citationKey || paperPayload.citationKey,
          pdfUrl: res.pdfUrl,
        };
        state.papers.unshift(addedPaper);
        state.seenIds.add(paperId(addedPaper));
        saveNotifications();
        saveCache();
        populateFilterOptions();
        updateHeaderMeta();
        closeUploadModal();
        jumpToPaper(paperId(addedPaper));
        showToast(`Saved "${res.fileName}" to Storage & added to Library ✓`);
      }
    } catch (err) {
      const msg = String(err.message || err);
      if (/Unsupported action/i.test(msg)) {
        setUploadProgress(
          "Your deployed Apps Script is an older version. Paste the latest Code.gs into Google Sheets → Extensions → Apps Script, deploy a New version (and approve Drive permission), then retry.",
          "err"
        );
      } else {
        setUploadProgress(`Upload failed: ${msg}`, "err");
      }
    } finally {
      el.confirmUploadBtn.disabled = false;
      el.uploadChooseOtherBtn.disabled = false;
    }
  }

  async function handleDeletePdf(paper, btnEl) {
    if (!state.isLive) {
      showToast("Connect Google Apps Script in Settings first to delete Drive PDFs.", true);
      return;
    }
    const label = paper.citationKey || paper.title || "this paper";
    const ok = window.confirm(
      `Delete PDF for "${label}"?\n\nThis will move the PDF in Ref_space/Storage to Google Drive Trash and remove the PDF link from Citation Key (the paper row and your notes stay in Literature_Library).`
    );
    if (!ok) return;

    const id = paperId(paper);
    if (btnEl) btnEl.disabled = true;
    state.rowSync.set(id, { state: "saving", msg: "Removing PDF..." });
    renderRowSyncState(id);

    try {
      const res = await apiPost({
        action: "delete_pdf",
        citationKey: paper.citationKey,
        title: paper.title,
        pdfUrl: paper.pdfUrl,
      });
      paper.pdfUrl = "";
      for (const n of state.notifications) {
        if (n.id === id) n.pdfUrl = "";
      }
      state.syncedAt = res.updatedAt || new Date().toISOString();
      saveNotifications();
      saveCache();
      state.rowSync.set(id, { state: "saved", msg: "PDF deleted & unlinked ✓" });
      applyFiltersAndRender({ keepVisibleCount: true });
      updateHeaderMeta();
      showToast(
        res.trashed
          ? `Moved PDF for ${label} to Google Drive Trash & unlinked ✓`
          : `Unlinked PDF for ${label} ✓`
      );
      setTimeout(() => {
        const cur = state.rowSync.get(id);
        if (cur && cur.state === "saved") {
          state.rowSync.delete(id);
          renderRowSyncState(id);
        }
      }, 2600);
    } catch (err) {
      const msg = String(err.message || err);
      state.rowSync.delete(id);
      renderRowSyncState(id);
      if (btnEl) btnEl.disabled = false;
      if (/Unsupported action/i.test(msg)) {
        showToast("Please redeploy the latest Code.gs as a New version to enable Delete PDF.", true);
      } else {
        showToast(`Could not delete PDF: ${msg}`, true);
      }
    }
  }

  // ---------- Settings Modal ----------

  function openSettingsModal() {
    el.scriptUrlInput.value = state.config.scriptUrl || "";
    el.scriptTokenInput.value = state.config.token || "";
    el.settingsFeedback.classList.add("hidden");
    el.disconnectBtn.classList.toggle("hidden", !state.isLive);
    el.settingsModal.classList.remove("hidden");
    el.scriptUrlInput.focus();
  }

  function closeSettingsModal() {
    el.settingsModal.classList.add("hidden");
  }

  function setSettingsFeedback(msg, ok = false) {
    el.settingsFeedback.textContent = msg;
    el.settingsFeedback.className = `settings-feedback ${ok ? "ok" : "err"}`;
    el.settingsFeedback.classList.remove("hidden");
  }

  async function handleSaveSettings() {
    const scriptUrl = el.scriptUrlInput.value.trim();
    const token = el.scriptTokenInput.value.trim();

    if (!scriptUrl || !/^https:\/\/script\.google\.com\/.+\/exec/i.test(scriptUrl)) {
      setSettingsFeedback("Please enter a valid Google Apps Script Web App URL (ending in /exec).");
      return;
    }
    if (!token) {
      setSettingsFeedback("Please enter the Secret PIN / Passphrase matching API_SECRET in Code.gs.");
      return;
    }

    el.saveSettingsBtn.disabled = true;
    el.saveSettingsBtn.textContent = "Testing...";
    el.settingsFeedback.classList.add("hidden");

    const prevConfig = { ...state.config };
    saveConfig(scriptUrl, token);

    try {
      const ping = await apiGet("ping");
      setSettingsFeedback(`Connected to "${ping.sheetName}" (${ping.rows} rows). Syncing...`, true);
      await syncFromSheet({ silent: true });
      showToast(`Connected & synced ${state.papers.length} papers`);
      closeSettingsModal();
    } catch (err) {
      saveConfig(prevConfig.scriptUrl, prevConfig.token);
      setSettingsFeedback(`Connection failed: ${err.message}`);
    } finally {
      el.saveSettingsBtn.disabled = false;
      el.saveSettingsBtn.textContent = "Save & Sync";
    }
  }

  // ---------- Bootstrap ----------

  function bindGlobalEvents() {
    let searchDebounce = null;
    el.searchInput.addEventListener("input", () => {
      state.query = el.searchInput.value;
      clearTimeout(searchDebounce);
      searchDebounce = setTimeout(() => applyFiltersAndRender(), 120);
    });

    el.clearSearchBtn.addEventListener("click", () => {
      state.query = "";
      el.searchInput.value = "";
      el.searchInput.focus();
      applyFiltersAndRender();
    });

    [el.scopeKwAbs, el.scopeAll].forEach((btn) => {
      btn.addEventListener("click", () => {
        state.scope = btn.dataset.scope;
        el.scopeKwAbs.classList.toggle("active", state.scope === "kw_abs");
        el.scopeAll.classList.toggle("active", state.scope === "all");
        el.searchInput.placeholder =
          state.scope === "kw_abs"
            ? 'Search keywords, notes, and abstracts... (e.g. NIAC 316L or "contour method")'
            : "Search title, authors, journal, citation key, keywords, notes, and abstracts...";
        applyFiltersAndRender();
      });
    });

    el.filterStatus.addEventListener("change", () => {
      state.filterStatus = el.filterStatus.value;
      applyFiltersAndRender();
    });
    el.filterType.addEventListener("change", () => {
      state.filterType = el.filterType.value;
      applyFiltersAndRender();
    });
    el.filterJournal.addEventListener("change", () => {
      state.filterJournal = el.filterJournal.value;
      applyFiltersAndRender();
    });
    el.filterYear.addEventListener("change", () => {
      state.filterYear = el.filterYear.value;
      applyFiltersAndRender();
    });
    el.filterPdf.addEventListener("change", () => {
      state.filterPdf = el.filterPdf.value;
      applyFiltersAndRender();
    });
    el.sortBy.addEventListener("change", () => {
      state.sortBy = el.sortBy.value;
      applyFiltersAndRender();
    });

    el.toggleAllAbsBtn.addEventListener("click", () => {
      state.expandAllAbs = !state.expandAllAbs;
      if (!state.expandAllAbs) state.expandedAbs.clear();
      applyFiltersAndRender({ keepVisibleCount: true });
    });

    const resetAll = () => {
      state.query = "";
      state.filterStatus = "";
      state.filterType = "";
      state.filterJournal = "";
      state.filterYear = "";
      state.filterPdf = "";
      state.filterKeyword = "";
      state.filterNewIds = null;
      el.searchInput.value = "";
      el.filterStatus.value = "";
      el.filterType.value = "";
      el.filterJournal.value = "";
      el.filterYear.value = "";
      el.filterPdf.value = "";
      applyFiltersAndRender();
    };
    el.resetFiltersBtn.addEventListener("click", resetAll);
    el.emptyResetBtn.addEventListener("click", () => {
      if (el.emptyResetBtn.dataset.mode === "settings") openSettingsModal();
      else resetAll();
    });

    el.loadMoreBtn.addEventListener("click", () => {
      state.visibleCount += PAGE_SIZE;
      renderPaperList(parseQueryTerms(state.query));
    });
    el.showAllBtn.addEventListener("click", () => {
      state.visibleCount = state.filtered.length;
      renderPaperList(parseQueryTerms(state.query));
    });

    // Upload PDF modal events
    el.uploadPdfBtn.addEventListener("click", () => openUploadModal(null));
    el.closeUploadBtn.addEventListener("click", closeUploadModal);
    el.cancelUploadBtn.addEventListener("click", closeUploadModal);
    el.uploadModal.addEventListener("click", (e) => {
      if (e.target === el.uploadModal) closeUploadModal();
    });
    el.uploadDropzone.addEventListener("click", () => el.uploadFileInput.click());
    el.uploadDropzone.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        el.uploadFileInput.click();
      }
    });
    el.uploadFileInput.addEventListener("change", () => {
      if (el.uploadFileInput.files && el.uploadFileInput.files[0]) {
        handlePdfFileSelected(el.uploadFileInput.files[0]);
      }
    });
    el.uploadDropzone.addEventListener("dragover", (e) => {
      e.preventDefault();
      el.uploadDropzone.classList.add("dragover");
    });
    el.uploadDropzone.addEventListener("dragleave", () => {
      el.uploadDropzone.classList.remove("dragover");
    });
    el.uploadDropzone.addEventListener("drop", (e) => {
      e.preventDefault();
      el.uploadDropzone.classList.remove("dragover");
      const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) handlePdfFileSelected(file);
    });
    el.uploadChooseOtherBtn.addEventListener("click", () => resetUploadState(state.upload.targetPaper));
    el.upTitle.addEventListener("input", updateUploadFilenamePreview);
    el.upCiteKey.addEventListener("input", updateUploadFilenamePreview);
    el.confirmUploadBtn.addEventListener("click", handleConfirmUploadPdf);

    el.notifBtn.addEventListener("click", openNotifModal);
    el.closeNotifBtn.addEventListener("click", closeNotifModal);
    el.notifModal.addEventListener("click", (e) => {
      if (e.target === el.notifModal) closeNotifModal();
    });
    el.filterNewInListBtn.addEventListener("click", () => {
      const unreadIds = state.notifications.filter((n) => !n.read).map((n) => n.id);
      const targetIds = unreadIds.length ? unreadIds : state.notifications.map((n) => n.id);
      state.filterNewIds = new Set(targetIds);
      state.filterKeyword = "";
      closeNotifModal();
      applyFiltersAndRender();
    });
    el.markAllReadBtn.addEventListener("click", () => {
      for (const n of state.notifications) n.read = true;
      saveNotifications();
      renderNotifBadge();
      renderNotifModal();
    });
    el.clearNotifBtn.addEventListener("click", () => {
      state.notifications = [];
      state.filterNewIds = null;
      saveNotifications();
      renderNotifBadge();
      renderNotifModal();
      applyFiltersAndRender();
    });

    el.themeToggleBtn.addEventListener("click", () => {
      const current = document.documentElement.dataset.theme === "dark" ? "dark" : "light";
      applyTheme(current === "dark" ? "light" : "dark");
    });

    el.syncBtn.addEventListener("click", () => syncFromSheet());
    el.settingsBtn.addEventListener("click", openSettingsModal);
    el.bannerSettingsBtn.addEventListener("click", openSettingsModal);
    el.closeSettingsBtn.addEventListener("click", closeSettingsModal);
    el.cancelSettingsBtn.addEventListener("click", closeSettingsModal);
    el.saveSettingsBtn.addEventListener("click", handleSaveSettings);
    el.disconnectBtn.addEventListener("click", () => {
      saveConfig("", "");
      updateHeaderMeta();
      closeSettingsModal();
      showToast("Disconnected from live Google Sheet (local preview mode)");
    });
    el.settingsModal.addEventListener("click", (e) => {
      if (e.target === el.settingsModal) closeSettingsModal();
    });

    // Keyboard shortcuts: "/" focuses search, "Escape" closes modals
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape") {
        if (!el.uploadModal.classList.contains("hidden")) {
          closeUploadModal();
          return;
        }
        if (!el.notifModal.classList.contains("hidden")) {
          closeNotifModal();
          return;
        }
        if (!el.settingsModal.classList.contains("hidden")) {
          closeSettingsModal();
          return;
        }
      }
      if (
        e.key === "/" &&
        document.activeElement &&
        !["INPUT", "TEXTAREA", "SELECT"].includes(document.activeElement.tagName)
      ) {
        e.preventDefault();
        el.searchInput.focus();
      }
    });

    // PWA install prompt
    window.addEventListener("beforeinstallprompt", (e) => {
      e.preventDefault();
      state.deferredInstallPrompt = e;
      el.installBtn.classList.remove("hidden");
    });

    el.installBtn.addEventListener("click", async () => {
      if (!state.deferredInstallPrompt) return;
      state.deferredInstallPrompt.prompt();
      await state.deferredInstallPrompt.userChoice;
      state.deferredInstallPrompt = null;
      el.installBtn.classList.add("hidden");
    });
  }

  async function init() {
    initTheme();
    loadConfig();
    loadNotifications();
    bindGlobalEvents();

    // Register Service Worker for PWA installability & offline shell caching (HTTP/HTTPS only)
    if ("serviceWorker" in navigator && /^https?:$/i.test(window.location.protocol)) {
      navigator.serviceWorker.register("./sw.js").catch(() => {});
    }

    // 1. Load instant local cache, embedded snapshot.js (works even on file://), or snapshot.json
    const hadCache = loadCache();
    if (!hadCache) {
      let snap = window.__REFSPACE_SNAPSHOT__ || null;

      if (snap && Array.isArray(snap.papers)) {
        state.papers = snap.papers;
        state.spreadsheetUrl = snap.spreadsheetUrl || DEFAULT_SHEET_URL;
        state.syncedAt = snap.syncedAt || "";
      } else {
        state.papers = [];
      }
    }

    updateSheetLink();
    if (state.papers.length) {
      recordNewPapersFromSync(state.papers);
    } else {
      renderNotifBadge();
    }
    populateFilterOptions();
    applyFiltersAndRender();
    updateHeaderMeta();

    // 2. If connected to Google Apps Script, automatically sync latest rows from Google Sheets
    if (state.isLive) {
      syncFromSheet({ silent: true });
    }
  }

  init();
})();

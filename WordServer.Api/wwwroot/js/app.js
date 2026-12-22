(() => {
  const STORAGE_KEY = "wordsystem_web_session";
  const ZOOM_LEVELS = [75, 90, 100, 115, 130];
  const MAX_IMPORT_BYTES = 104_857_600; // 100 MB
  const BASE64_DISPLAY_LIMIT = 200;
  const CC_DEBOUNCE_MS = 150;
  const MAX_LATEX_DEPTH = 32;

  const state = {
    apiKey: "",
    user: null,
    mode: "templates", // "templates" | "documents"
    search: "",
    categoryId: "",
    categories: [],
    items: [],
    selectedId: null,
    selectedItem: null,
    isEditing: false,
    isDirty: false,
    isSaving: false,
    draft: null,
    activePara: null, // { para, pEl, editSpan }
    ccDraft: null, // live draft while filling Content Controls form outside full edit mode
    ccDirty: false,
    jsonDirty: true,
    viewMode: "visual", // "visual" | "json"
    jsonSubMode: "full", // "full" | "columns"
    inspTab: "passport", // "passport" | "check" | "history"
    zoomIdx: 2, // 100%
    showFields: true,
    showHeadersFooters: true,
    versions: [],
    comments: [],
    diffData: null,
    diffMode: "versions", // "versions" | "beforeAfter"
    autoFixPreview: null,
    batchMode: "json", // "json" | "csv"
    batchRows: []
  };

  let searchTimer = null;
  let toastTimer = null;
  let ccRenderTimer = null;
  let listAbortController = null;
  let itemAbortController = null;

  // DOM references
  const authSection = document.getElementById("authSection");
  const appSection = document.getElementById("appSection");
  const topbarDocContext = document.getElementById("topbarDocContext");
  const topbarDocTitle = document.getElementById("topbarDocTitle");
  const topbarDocId = document.getElementById("topbarDocId");
  const userChip = document.getElementById("userChip");
  const userLabel = document.getElementById("userLabel");
  const userRole = document.getElementById("userRole");
  const logoutBtn = document.getElementById("logoutBtn");

  const tabLoginPass = document.getElementById("tabLoginPass");
  const tabApiKey = document.getElementById("tabApiKey");
  const loginForm = document.getElementById("loginForm");
  const apiKeyForm = document.getElementById("apiKeyForm");
  const usernameInput = document.getElementById("usernameInput");
  const passwordInput = document.getElementById("passwordInput");
  const apiKeyInput = document.getElementById("apiKeyInput");
  const authError = document.getElementById("authError");

  const modeTemplatesBtn = document.getElementById("modeTemplatesBtn");
  const modeDocumentsBtn = document.getElementById("modeDocumentsBtn");
  const templatesCount = document.getElementById("templatesCount");
  const documentsCount = document.getElementById("documentsCount");
  const searchForm = document.getElementById("searchForm");
  const searchInput = document.getElementById("searchInput");
  const clearSearchBtn = document.getElementById("clearSearchBtn");
  const categoryFilterWrap = document.getElementById("categoryFilterWrap");
  const categorySelect = document.getElementById("categorySelect");
  const openImportBtn = document.getElementById("openImportBtn");
  const searchStatus = document.getElementById("searchStatus");
  const itemsList = document.getElementById("itemsList");

  const cardPlaceholder = document.getElementById("cardPlaceholder");
  const documentCard = document.getElementById("documentCard");
  const viewVisualBtn = document.getElementById("viewVisualBtn");
  const viewJsonBtn = document.getElementById("viewJsonBtn");
  const visualTools = document.getElementById("visualTools");
  const jsonTools = document.getElementById("jsonTools");

  const zoomOutBtn = document.getElementById("zoomOutBtn");
  const zoomInBtn = document.getElementById("zoomInBtn");
  const zoomLabel = document.getElementById("zoomLabel");
  const toggleFieldsInput = document.getElementById("toggleFieldsInput");
  const toggleHfInput = document.getElementById("toggleHfInput");
  const editToggleBtn = document.getElementById("editToggleBtn");
  const editActionGroup = document.getElementById("editActionGroup");
  const saveEditBtn = document.getElementById("saveEditBtn");
  const cancelEditBtn = document.getElementById("cancelEditBtn");
  const editModeBanner = document.getElementById("editModeBanner");
  const dirtyBadge = document.getElementById("dirtyBadge");
  const exportDocxBtn = document.getElementById("exportDocxBtn");
  const printBtn = document.getElementById("printBtn");

  // Formatting toolbar refs
  const formatBar = document.getElementById("formatBar");
  const fmtStyleSelect = document.getElementById("fmtStyleSelect");
  const fmtBoldBtn = document.getElementById("fmtBoldBtn");
  const fmtItalicBtn = document.getElementById("fmtItalicBtn");
  const fmtAlignBtns = Array.from(document.querySelectorAll("#formatBar [data-align]"));
  const fmtInsertFormulaBtn = document.getElementById("fmtInsertFormulaBtn");
  const fmtHint = document.getElementById("fmtHint");

  const jsonFullBtn = document.getElementById("jsonFullBtn");
  const jsonDbColsBtn = document.getElementById("jsonDbColsBtn");
  const jsonSizeInfo = document.getElementById("jsonSizeInfo");
  const copyJsonBtn = document.getElementById("copyJsonBtn");
  const downloadJsonBtn = document.getElementById("downloadJsonBtn");

  const visualView = document.getElementById("visualView");
  const pagesHost = document.getElementById("pagesHost");
  const jsonView = document.getElementById("jsonView");
  const jsonFullContainer = document.getElementById("jsonFullContainer");
  const jsonPre = document.getElementById("jsonPre");
  const jsonColumnsContainer = document.getElementById("jsonColumnsContainer");

  // Inspector refs
  const inspectorEmpty = document.getElementById("inspectorEmpty");
  const inspectorContent = document.getElementById("inspectorContent");
  const inspTabPassportBtn = document.getElementById("inspTabPassportBtn");
  const inspTabCheckBtn = document.getElementById("inspTabCheckBtn");
  const inspTabHistoryBtn = document.getElementById("inspTabHistoryBtn");
  const inspCommentsCount = document.getElementById("inspCommentsCount");
  const inspPanePassport = document.getElementById("inspPanePassport");
  const inspPaneCheck = document.getElementById("inspPaneCheck");
  const inspPaneHistory = document.getElementById("inspPaneHistory");

  const inspTitle = document.getElementById("inspTitle");
  const inspDesc = document.getElementById("inspDesc");
  const inspEditFields = document.getElementById("inspEditFields");
  const editTitleInput = document.getElementById("editTitleInput");
  const editDescInput = document.getElementById("editDescInput");
  const inspCategoryRow = document.getElementById("inspCategoryRow");
  const inspCategorySelect = document.getElementById("inspCategorySelect");
  const createDocFromTplBtn = document.getElementById("createDocFromTplBtn");
  const batchGenerateBtn = document.getElementById("batchGenerateBtn");
  const deleteItemBtn = document.getElementById("deleteItemBtn");
  const inspMetaList = document.getElementById("inspMetaList");

  const inspCcSection = document.getElementById("inspCcSection");
  const inspCcForm = document.getElementById("inspCcForm");
  const ccCreateDocBtn = document.getElementById("ccCreateDocBtn");
  const ccSaveBtn = document.getElementById("ccSaveBtn");

  const inspOutlineSection = document.getElementById("inspOutlineSection");
  const inspOutlineList = document.getElementById("inspOutlineList");
  const inspPartitionsSection = document.getElementById("inspPartitionsSection");
  const inspPartitionsList = document.getElementById("inspPartitionsList");
  const inspHfSection = document.getElementById("inspHfSection");
  const inspHfList = document.getElementById("inspHfList");
  const inspStatsList = document.getElementById("inspStatsList");

  const runCheckBtn = document.getElementById("runCheckBtn");
  const checkResultsBox = document.getElementById("checkResultsBox");
  const afFixWhitespaceInput = document.getElementById("afFixWhitespaceInput");
  const afFixIntroInput = document.getElementById("afFixIntroInput");
  const afAddSectionsInput = document.getElementById("afAddSectionsInput");
  const afAnonymizePiiInput = document.getElementById("afAnonymizePiiInput");
  const runAutoFixPreviewBtn = document.getElementById("runAutoFixPreviewBtn");
  const versionsList = document.getElementById("versionsList");
  const commentForm = document.getElementById("commentForm");
  const commentInput = document.getElementById("commentInput");
  const addCommentBtn = document.getElementById("addCommentBtn");
  const commentsList = document.getElementById("commentsList");

  // Create Document modal refs
  const createDocModal = document.getElementById("createDocModal");
  const closeCreateDocModalBtn = document.getElementById("closeCreateDocModalBtn");
  const cancelCreateDocBtn = document.getElementById("cancelCreateDocBtn");
  const createDocForm = document.getElementById("createDocForm");
  const createDocTitleInput = document.getElementById("createDocTitleInput");
  const createDocIdInput = document.getElementById("createDocIdInput");
  const createDocDescInput = document.getElementById("createDocDescInput");
  const createDocError = document.getElementById("createDocError");
  const submitCreateDocBtn = document.getElementById("submitCreateDocBtn");

  // Import modal refs
  const importModal = document.getElementById("importModal");
  const closeImportModalBtn = document.getElementById("closeImportModalBtn");
  const cancelImportBtn = document.getElementById("cancelImportBtn");
  const importForm = document.getElementById("importForm");
  const dropZone = document.getElementById("dropZone");
  const importFileInput = document.getElementById("importFileInput");
  const importFileInfo = document.getElementById("importFileInfo");
  const importNameInput = document.getElementById("importNameInput");
  const importDescInput = document.getElementById("importDescInput");
  const importCategorySelect = document.getElementById("importCategorySelect");
  const importError = document.getElementById("importError");
  const submitImportBtn = document.getElementById("submitImportBtn");

  // Diff modal refs
  const diffModal = document.getElementById("diffModal");
  const closeDiffModalBtn = document.getElementById("closeDiffModalBtn");
  const closeDiffFooterBtn = document.getElementById("closeDiffFooterBtn");
  const diffModalTitle = document.getElementById("diffModalTitle");
  const diffModalSubtitle = document.getElementById("diffModalSubtitle");
  const diffSelectors = document.getElementById("diffSelectors");
  const diffFromSelect = document.getElementById("diffFromSelect");
  const diffToSelect = document.getElementById("diffToSelect");
  const diffReloadBtn = document.getElementById("diffReloadBtn");
  const diffOnlyChangesInput = document.getElementById("diffOnlyChangesInput");
  const autoFixDiffBanner = document.getElementById("autoFixDiffBanner");
  const diffSummaryBar = document.getElementById("diffSummaryBar");
  const diffModalBody = document.getElementById("diffModalBody");
  const applyAutoFixBtn = document.getElementById("applyAutoFixBtn");

  // Batch Generate modal refs
  const batchModal = document.getElementById("batchModal");
  const closeBatchModalBtn = document.getElementById("closeBatchModalBtn");
  const cancelBatchBtn = document.getElementById("cancelBatchBtn");
  const batchForm = document.getElementById("batchForm");
  const batchModalSubtitle = document.getElementById("batchModalSubtitle");
  const batchFieldsBox = document.getElementById("batchFieldsBox");
  const batchFieldsChips = document.getElementById("batchFieldsChips");
  const batchTabJsonBtn = document.getElementById("batchTabJsonBtn");
  const batchTabCsvBtn = document.getElementById("batchTabCsvBtn");
  const batchPaneJson = document.getElementById("batchPaneJson");
  const batchPaneCsv = document.getElementById("batchPaneCsv");
  const batchJsonInput = document.getElementById("batchJsonInput");
  const batchCsvDropZone = document.getElementById("batchCsvDropZone");
  const batchCsvFileInput = document.getElementById("batchCsvFileInput");
  const batchCsvFileInfo = document.getElementById("batchCsvFileInfo");
  const batchDownloadSampleCsvBtn = document.getElementById("batchDownloadSampleCsvBtn");
  const batchPreviewWrap = document.getElementById("batchPreviewWrap");
  const batchPreviewCount = document.getElementById("batchPreviewCount");
  const batchPreviewCols = document.getElementById("batchPreviewCols");
  const batchPreviewTable = document.getElementById("batchPreviewTable");
  const batchFileNameInput = document.getElementById("batchFileNameInput");
  const batchRegisterDocsInput = document.getElementById("batchRegisterDocsInput");
  const batchError = document.getElementById("batchError");
  const submitBatchBtn = document.getElementById("submitBatchBtn");

  // Lightbox & Toast refs
  const toastEl = document.getElementById("toast");
  const imgLightbox = document.getElementById("imgLightbox");
  const lightboxImg = document.getElementById("lightboxImg");
  const lightboxCaption = document.getElementById("lightboxCaption");
  const lightboxCloseBtn = document.getElementById("lightboxCloseBtn");

  function showToast(message, isError = false) {
    clearTimeout(toastTimer);
    toastEl.textContent = message;
    toastEl.classList.toggle("toast-error", isError);
    toastEl.classList.remove("hidden");
    toastTimer = setTimeout(() => {
      toastEl.classList.add("hidden");
    }, isError ? 4200 : 2800);
  }

  function deepClone(obj) {
    return JSON.parse(JSON.stringify(obj));
  }

  function getActiveItem() {
    if (state.isEditing && state.draft) return state.draft;
    if (state.ccDraft) return state.ccDraft;
    return state.selectedItem;
  }

  function showAuthError(msg) {
    authError.textContent = msg;
    authError.classList.remove("hidden");
  }

  function clearAuthError() {
    authError.textContent = "";
    authError.classList.add("hidden");
  }

  function saveSession() {
    sessionStorage.setItem(STORAGE_KEY, JSON.stringify({
      apiKey: state.apiKey,
      user: state.user
    }));
  }

  function abortPendingRequests() {
    if (listAbortController) {
      listAbortController.abort();
      listAbortController = null;
    }
    if (itemAbortController) {
      itemAbortController.abort();
      itemAbortController = null;
    }
  }

  function clearSession() {
    abortPendingRequests();
    clearTimeout(ccRenderTimer);
    sessionStorage.removeItem(STORAGE_KEY);
    state.apiKey = "";
    state.user = null;
    state.items = [];
    state.selectedId = null;
    state.selectedItem = null;
    state.jsonDirty = true;
    exitEditModeState();
    topbarDocContext.classList.add("hidden");
  }

  function exitEditModeState() {
    state.isEditing = false;
    state.isDirty = false;
    state.isSaving = false;
    state.draft = null;
    state.activePara = null;
    state.ccDraft = null;
    state.ccDirty = false;
  }

  function confirmDiscardIfDirty() {
    if (!(state.isEditing && state.isDirty) && !state.ccDirty) return true;
    return window.confirm("Есть несохранённые изменения. Закрыть без сохранения?");
  }

  async function apiFetch(url, options = {}) {
    const headers = Object.assign({ "Accept": "application/json" }, options.headers || {});
    if (state.apiKey) {
      headers["X-API-Key"] = state.apiKey;
    }
    const response = await fetch(url, Object.assign({}, options, { headers }));
    if (response.status === 401 && url !== "/api/auth/login" && url !== "/api/auth/validate") {
      clearSession();
      renderAuthState();
      showAuthError("Сессия истекла или API-ключ недействителен. Выполните вход повторно.");
      throw new Error("Unauthorized");
    }
    return response;
  }

  function renderAuthState() {
    const loggedIn = Boolean(state.apiKey);
    authSection.classList.toggle("hidden", loggedIn);
    appSection.classList.toggle("hidden", !loggedIn);
    userChip.classList.toggle("hidden", !loggedIn);
    if (!loggedIn) {
      topbarDocContext.classList.add("hidden");
    } else {
      userLabel.textContent = state.user?.fullName || state.user?.user || "Пользователь";
      userRole.textContent = state.user?.role ? `· ${state.user.role}` : "";
    }
  }

  async function loadCategoriesAndCounts(opts = {}) {
    const isUnfiltered = !state.search.trim() && !(state.mode === "templates" && state.categoryId);
    const skipTemplates = Boolean(opts.skipActiveList && state.mode === "templates" && isUnfiltered);
    const skipDocuments = Boolean(opts.skipActiveList && state.mode === "documents" && isUnfiltered);

    try {
      const [catResp, tplResp, docResp] = await Promise.all([
        apiFetch("/api/management/categories"),
        skipTemplates ? Promise.resolve(null) : apiFetch("/api/templates"),
        skipDocuments ? Promise.resolve(null) : apiFetch("/api/documents")
      ]);

      if (catResp.ok) {
        const cats = await catResp.json();
        state.categories = Array.isArray(cats) ? cats : [];
        renderCategoryOptions();
      }
      if (tplResp && tplResp.ok) {
        const tpls = await tplResp.json();
        templatesCount.textContent = String(Array.isArray(tpls) ? tpls.length : 0);
      }
      if (docResp && docResp.ok) {
        const docs = await docResp.json();
        documentsCount.textContent = String(Array.isArray(docs) ? docs.length : 0);
      }
    } catch {
      // ignore initial metadata errors
    }
  }

  function renderCategoryOptions() {
    const populateSelect = (sel, emptyLabel) => {
      sel.innerHTML = "";
      const opt0 = document.createElement("option");
      opt0.value = "";
      opt0.textContent = emptyLabel;
      sel.appendChild(opt0);
      for (const c of state.categories) {
        const opt = document.createElement("option");
        opt.value = String(c.id);
        opt.textContent = c.name;
        sel.appendChild(opt);
      }
    };

    populateSelect(categorySelect, "Все категории шаблонов");
    populateSelect(importCategorySelect, "Без категории");
    populateSelect(inspCategorySelect, "Без категории");

    categorySelect.value = state.categoryId;
    if (state.mode === "templates" && state.selectedItem) {
      inspCategorySelect.value = state.selectedItem.categoryId ? String(state.selectedItem.categoryId) : "";
    }
  }

  async function loadList(preferredId = null) {
    if (listAbortController) {
      listAbortController.abort();
    }
    const controller = new AbortController();
    listAbortController = controller;
    const { signal } = controller;

    itemsList.innerHTML = "";
    const loading = document.createElement("div");
    loading.className = "empty-note";
    loading.textContent = "Загрузка реестра из БД...";
    itemsList.appendChild(loading);

    const query = state.search.trim();
    clearSearchBtn.classList.toggle("hidden", !query);
    categoryFilterWrap.classList.toggle("hidden", state.mode !== "templates");

    const params = new URLSearchParams();
    if (query) params.set("search", query);
    if (state.mode === "templates" && state.categoryId) {
      params.set("categoryId", state.categoryId);
    }

    const base = state.mode === "templates" ? "/api/templates" : "/api/documents";
    const qs = params.toString();
    const url = qs ? `${base}?${qs}` : base;

    try {
      const resp = await apiFetch(url, { signal });
      if (signal.aborted || listAbortController !== controller) return;
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      const data = await resp.json();
      if (signal.aborted || listAbortController !== controller) return;
      state.items = Array.isArray(data) ? data : [];

      if (query) {
        searchStatus.textContent = `Найдено в БД по «${query}»: ${state.items.length}`;
      } else if (state.mode === "templates" && state.categoryId) {
        searchStatus.textContent = `В выбранной категории: ${state.items.length}`;
      } else {
        searchStatus.textContent = state.mode === "templates"
          ? `Всего шаблонов в БД: ${state.items.length}`
          : `Всего документов в БД: ${state.items.length}`;
      }

      if (!query && !state.categoryId) {
        if (state.mode === "templates") templatesCount.textContent = String(state.items.length);
        else documentsCount.textContent = String(state.items.length);
      }

      renderList();

      if (state.items.length > 0) {
        const targetId = preferredId || state.selectedId;
        const existing = state.items.find(x => x.id === targetId);
        await selectItem(existing ? existing.id : state.items[0].id, { skipDirtyCheck: true });
      } else {
        clearSelectedCard();
      }
    } catch (err) {
      if (err.name === "AbortError" || signal.aborted || err.message === "Unauthorized") return;
      itemsList.innerHTML = "";
      const errEl = document.createElement("div");
      errEl.className = "empty-note";
      errEl.textContent = `Ошибка загрузки: ${err.message}`;
      itemsList.appendChild(errEl);
    }
  }

  function clearSelectedCard() {
    if (itemAbortController) {
      itemAbortController.abort();
      itemAbortController = null;
    }
    clearTimeout(ccRenderTimer);
    state.selectedId = null;
    state.selectedItem = null;
    state.versions = [];
    state.comments = [];
    state.jsonDirty = true;
    jsonPre.innerHTML = "";
    jsonColumnsContainer.innerHTML = "";
    exitEditModeState();
    documentCard.classList.add("hidden");
    cardPlaceholder.classList.remove("hidden");
    inspectorContent.classList.add("hidden");
    inspectorEmpty.classList.remove("hidden");
    topbarDocContext.classList.add("hidden");
  }

  function extractSearchSnippet(item, term) {
    if (!term) return null;
    const raw = JSON.stringify(item);
    const idx = raw.toLowerCase().indexOf(term.toLowerCase());
    if (idx < 0) return null;
    const start = Math.max(0, idx - 34);
    const end = Math.min(raw.length, idx + term.length + 52);
    let snippet = raw.slice(start, end).replace(/[\r\n\t]+/g, " ");
    if (start > 0) snippet = "…" + snippet;
    if (end < raw.length) snippet = snippet + "…";
    return snippet;
  }

  function renderList() {
    itemsList.innerHTML = "";
    if (!state.items.length) {
      const empty = document.createElement("div");
      empty.className = "empty-note";
      empty.textContent = state.search
        ? "По этому запросу в JSON в БД ничего не найдено."
        : "Записи отсутствуют.";
      itemsList.appendChild(empty);
      return;
    }

    const term = state.search.trim();

    for (const item of state.items) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "reg-item" + (item.id === state.selectedId ? " selected" : "");
      btn.addEventListener("click", () => selectItem(item.id));

      const title = document.createElement("div");
      title.className = "reg-item-title";
      appendHighlightedText(title, item.name || item.title || item.id, term);

      const sub = document.createElement("div");
      sub.className = "reg-item-sub";

      const idSpan = document.createElement("span");
      idSpan.className = "reg-item-id";
      appendHighlightedText(idSpan, item.id, term);
      sub.appendChild(idSpan);

      const dateSpan = document.createElement("span");
      dateSpan.textContent = formatShortDate(item.updatedAt || item.createdAt);
      sub.appendChild(dateSpan);

      btn.appendChild(title);
      btn.appendChild(sub);

      if (term) {
        const snippet = extractSearchSnippet(item, term);
        if (snippet) {
          const snipEl = document.createElement("div");
          snipEl.className = "reg-item-snippet";
          appendHighlightedText(snipEl, snippet, term);
          btn.appendChild(snipEl);
        }
      }

      itemsList.appendChild(btn);
    }
  }

  async function selectItem(id, opts = {}) {
    if (!opts.skipDirtyCheck && id !== state.selectedId && !confirmDiscardIfDirty()) {
      return;
    }

    if (itemAbortController) {
      itemAbortController.abort();
    }
    const controller = new AbortController();
    itemAbortController = controller;
    const { signal } = controller;

    clearTimeout(ccRenderTimer);
    exitEditModeState();
    state.selectedId = id;
    state.jsonDirty = true;
    checkResultsBox.classList.add("hidden");
    checkResultsBox.innerHTML = "";
    renderList();

    const url = state.mode === "templates"
      ? `/api/templates/${encodeURIComponent(id)}`
      : `/api/documents/${encodeURIComponent(id)}`;

    try {
      const resp = await apiFetch(url, { signal });
      if (signal.aborted || itemAbortController !== controller) return;
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      const fetchedItem = await resp.json();
      if (signal.aborted || itemAbortController !== controller) return;
      state.selectedItem = fetchedItem;
      renderSelectedItem();
      await loadHistoryAndComments(id, signal);
    } catch (err) {
      if (err.name === "AbortError" || signal.aborted || err.message === "Unauthorized") return;
      clearSelectedCard();
    }
  }

  function markDirty() {
    if (!state.isEditing) return;
    state.isDirty = true;
    state.jsonDirty = true;
    dirtyBadge.classList.remove("hidden");
  }

  function enterEditMode() {
    const base = getActiveItem();
    if (!base || state.isEditing) return;
    state.draft = deepClone(base);
    state.ccDraft = null;
    state.isEditing = true;
    state.isDirty = state.ccDirty;
    state.ccDirty = false;
    state.viewMode = "visual";
    renderSelectedItem();
  }

  function cancelEditMode() {
    if (!confirmDiscardIfDirty()) return;
    exitEditModeState();
    renderSelectedItem();
  }

  function updateParagraphTextLossless(para, newText) {
    para.text = newText;
    const hasImages = Array.isArray(para.runs) && para.runs.some(r => r.image && r.image.base64Data);
    const hasFields = Array.isArray(para.runs) && para.runs.some(r => r.fieldCode);
    const hasMath = Array.isArray(para.runs) && para.runs.some(r => r.mathLatex);
    para.isEmpty = (!newText.trim() && !hasImages && !hasFields && !hasMath) ? true : null;

    if (Array.isArray(para.runs) && para.runs.length > 0) {
      const preservedSpecial = [];
      let templateRun = null;

      for (const r of para.runs) {
        if ((r.image && r.image.base64Data) || r.fieldCode || r.mathLatex) {
          preservedSpecial.push(r.mathLatex ? Object.assign({}, r) : Object.assign({}, r, { text: "" }));
        } else if (!templateRun) {
          templateRun = r;
        }
      }

      const nextRuns = [];
      for (const nr of preservedSpecial) {
        nextRuns.push(nr);
      }

      if (newText.length > 0 || preservedSpecial.length === 0) {
        const textRun = templateRun ? Object.assign({}, templateRun) : {};
        delete textRun.image;
        delete textRun.fieldCode;
        delete textRun.mathLatex;
        delete textRun.mathDisplay;
        textRun.text = newText;
        nextRuns.push(textRun);
      }

      para.runs = nextRuns;
    }
  }

  function syncDraftBeforeSave(draft) {
    if (!draft) return draft;
    draft.content = draft.content || {};

    const syncTablePlainRows = (tbl) => {
      if (!tbl || !Array.isArray(tbl.structuredRows) || tbl.structuredRows.length === 0) return;
      tbl.rows = tbl.structuredRows.map(row =>
        (row.cells || []).map(cell =>
          (cell.paragraphs || [])
            .map(p => p.text || "")
            .filter(t => t.trim().length > 0)
            .join("\n")
        )
      );
    };

    if (Array.isArray(draft.content.blocks) && draft.content.blocks.length > 0) {
      const flatParas = [];
      const flatTables = [];

      for (const blk of draft.content.blocks) {
        const type = (blk?.type || "paragraph").toLowerCase();
        if (type === "paragraph" && blk.paragraph) {
          if (blk.paragraph.isEmpty !== true || blk.paragraph.contentControl) {
            flatParas.push(blk.paragraph);
          }
        } else if (type === "table" && blk.table) {
          syncTablePlainRows(blk.table);
          flatTables.push(blk.table);
        }
      }

      draft.content.paragraphs = flatParas;
      draft.content.tables = flatTables;
    } else if (Array.isArray(draft.content.tables)) {
      for (const tbl of draft.content.tables) {
        syncTablePlainRows(tbl);
      }
    }

    return draft;
  }

  async function savePayloadToServer(payloadToSave) {
    if (!payloadToSave || state.isSaving) return;

    const isTemplate = state.mode === "templates";
    syncDraftBeforeSave(payloadToSave);

    const url = isTemplate
      ? `/api/templates/${encodeURIComponent(payloadToSave.id)}`
      : `/api/documents/${encodeURIComponent(payloadToSave.id)}`;

    state.isSaving = true;
    saveEditBtn.disabled = true;
    ccSaveBtn.disabled = true;
    saveEditBtn.textContent = "Сохранение...";

    try {
      const resp = await apiFetch(url, {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payloadToSave)
      });

      const text = await resp.text();
      let payload = null;
      try { payload = text ? JSON.parse(text) : null; } catch { /* non-json */ }

      if (!resp.ok) {
        throw new Error(payload?.error || `HTTP ${resp.status}`);
      }

      state.selectedItem = payload || payloadToSave;
      exitEditModeState();

      const idx = state.items.findIndex(x => x.id === state.selectedItem.id);
      if (idx >= 0) {
        if (isTemplate) {
          state.items[idx] = Object.assign({}, state.items[idx], {
            name: state.selectedItem.name,
            description: state.selectedItem.description,
            categoryId: state.selectedItem.categoryId,
            updatedAt: state.selectedItem.updatedAt || new Date().toISOString()
          });
        } else {
          state.items[idx] = Object.assign({}, state.items[idx], {
            title: state.selectedItem.title,
            version: state.selectedItem.metadata?.version || state.items[idx].version,
            updatedAt: new Date().toISOString()
          });
        }
      }

      renderList();
      renderSelectedItem();
      await loadHistoryAndComments(state.selectedItem.id);

      const ver = state.selectedItem.metadata?.version;
      showToast(isTemplate
        ? "Изменения шаблона сохранены в БД (JSON обновлён)."
        : `Документ сохранён в БД${ver ? ` (v${ver})` : ""}.`);
    } catch (err) {
      if (err.message !== "Unauthorized") {
        showToast(`Ошибка сохранения: ${err.message}`, true);
      }
    } finally {
      state.isSaving = false;
      saveEditBtn.disabled = false;
      ccSaveBtn.disabled = false;
      saveEditBtn.textContent = "Сохранить";
    }
  }

  async function saveEdits() {
    if (!state.isEditing || !state.draft || state.isSaving) return;

    const isTemplate = state.mode === "templates";
    const titleTrimmed = editTitleInput.value.trim();
    if (!titleTrimmed) {
      showToast("Название не может быть пустым.", true);
      editTitleInput.focus();
      return;
    }

    if (isTemplate) {
      state.draft.name = titleTrimmed;
      state.draft.description = editDescInput.value.trim();
    } else {
      state.draft.title = titleTrimmed;
      state.draft.metadata = state.draft.metadata || {};
      state.draft.metadata.description = editDescInput.value.trim();
    }

    await savePayloadToServer(state.draft);
  }

  function applyEditControlsState() {
    editToggleBtn.classList.toggle("hidden", state.isEditing);
    editActionGroup.classList.toggle("hidden", !state.isEditing);
    editModeBanner.classList.toggle("hidden", !state.isEditing);
    formatBar.classList.toggle("hidden", !state.isEditing || state.viewMode !== "visual");
    dirtyBadge.classList.toggle("hidden", !state.isEditing || !state.isDirty);

    inspTitle.classList.toggle("hidden", state.isEditing);
    inspDesc.classList.toggle("hidden", state.isEditing || !inspDesc.textContent);
    inspEditFields.classList.toggle("hidden", !state.isEditing);
    syncFormatBarWithActiveParagraph();
  }

  function setActiveParagraph(para, pEl, editSpan) {
    state.activePara = { para, pEl, editSpan };
    syncFormatBarWithActiveParagraph();
  }

  const RUN_STYLE_PROPS = [
    "fontName",
    "fontSize",
    "bold",
    "italic",
    "underline",
    "allCaps",
    "colorHex",
    "letterSpacingPt"
  ];

  function isEditableTextRun(r) {
    return Boolean(r && !(r.image && r.image.base64Data) && !r.fieldCode && !r.mathLatex);
  }

  function cloneRunStyleProps(run) {
    const out = {};
    if (!run) return out;
    for (const k of RUN_STYLE_PROPS) {
      if (run[k] !== undefined && run[k] !== null) {
        out[k] = run[k];
      }
    }
    return out;
  }

  function runStyleEquals(a, b) {
    for (const k of RUN_STYLE_PROPS) {
      const va = a && a[k] !== undefined ? a[k] : null;
      const vb = b && b[k] !== undefined ? b[k] : null;
      if (va !== vb) return false;
    }
    return true;
  }

  function mergeAdjacentTextRuns(runs) {
    const nonEmpty = [];
    for (const r of runs || []) {
      const txt = String(r?.text ?? "");
      if (txt.length === 0) continue;
      const item = Object.assign(cloneRunStyleProps(r), { text: txt });
      if (nonEmpty.length > 0 && runStyleEquals(nonEmpty[nonEmpty.length - 1], item)) {
        nonEmpty[nonEmpty.length - 1].text += item.text;
      } else {
        nonEmpty.push(item);
      }
    }
    if (nonEmpty.length === 0) {
      const fallbackStyle = runs && runs.length > 0 ? cloneRunStyleProps(runs[0]) : {};
      return [Object.assign(fallbackStyle, { text: "" })];
    }
    return nonEmpty;
  }

  function getParagraphTextRuns(para) {
    if (!para) return [{ text: "" }];
    if (Array.isArray(para.runs) && para.runs.length > 0) {
      const textRuns = para.runs
        .filter(isEditableTextRun)
        .map(r => Object.assign(cloneRunStyleProps(r), { text: String(r.text ?? "") }));
      if (textRuns.length > 0) return textRuns;
      const hasMath = para.runs.some(r => r.mathLatex);
      if (hasMath) return [{ text: "" }];
      return [{ text: String(para.text ?? "") }];
    }
    return [{ text: String(para.text ?? "") }];
  }

  function replaceParagraphTextRunsKeepingSpecial(para, newTextRuns) {
    const mergedTextRuns = mergeAdjacentTextRuns(newTextRuns);
    const fullText = mergedTextRuns.map(r => r.text || "").join("");
    para.text = fullText;

    const existingRuns = Array.isArray(para.runs) ? para.runs : [];
    const hasImages = existingRuns.some(r => r.image && r.image.base64Data);
    const hasFields = existingRuns.some(r => r.fieldCode);
    const hasMath = existingRuns.some(r => r.mathLatex);
    const hasSpecial = hasImages || hasFields || hasMath;
    para.isEmpty = (!fullText.trim() && !hasSpecial) ? true : null;

    if (!hasSpecial) {
      para.runs = mergedTextRuns;
      return;
    }

    const leadingSpecial = [];
    const trailingSpecial = [];
    let seenEditable = false;
    for (const r of existingRuns) {
      if (isEditableTextRun(r)) {
        seenEditable = true;
      } else if (!seenEditable) {
        leadingSpecial.push(r);
      } else {
        trailingSpecial.push(r);
      }
    }

    const effectiveTextRuns = fullText.length > 0 ? mergedTextRuns : [];
    para.runs = [...leadingSpecial, ...effectiveTextRuns, ...trailingSpecial];
  }

  function getEffectiveRunProp(run, para, pEl, propName) {
    if (run && typeof run[propName] === "boolean") {
      return run[propName];
    }
    if (pEl) {
      const cs = window.getComputedStyle(pEl);
      if (propName === "bold") {
        const fw = parseInt(cs.fontWeight, 10);
        if (!Number.isNaN(fw)) return fw >= 600;
        return cs.fontWeight === "bold" || cs.fontWeight === "bolder";
      }
      if (propName === "italic") {
        return cs.fontStyle === "italic" || cs.fontStyle === "oblique";
      }
    }
    if (propName === "bold") {
      return detectHeadingLevel(para) > 0;
    }
    return false;
  }

  function getNodeTextLengthInEditable(node, isFirstChildOfBlock = true) {
    if (!node) return 0;
    if (node.nodeType === Node.TEXT_NODE) {
      return (node.nodeValue || "").replace(/\r\n/g, "\n").length;
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return 0;
    const tag = node.tagName;
    if (tag === "BR") return 1;
    let total = 0;
    const isBlock = tag === "DIV" || tag === "P";
    if (isBlock && !isFirstChildOfBlock) total += 1;
    const children = node.childNodes;
    if (isBlock && children.length === 1 && children[0].nodeType === Node.ELEMENT_NODE && children[0].tagName === "BR") {
      return total;
    }
    for (let i = 0; i < children.length; i++) {
      total += getNodeTextLengthInEditable(children[i], i === 0);
    }
    return total;
  }

  function computeOffsetInRoot(rootEl, targetContainer, targetOffset) {
    const walkState = { pos: 0, found: false, result: 0 };

    function visit(node, isFirstChild) {
      if (walkState.found || !node) return;

      if (node === targetContainer) {
        if (node.nodeType === Node.TEXT_NODE) {
          const slice = (node.nodeValue || "").slice(0, targetOffset).replace(/\r\n/g, "\n");
          walkState.result = walkState.pos + slice.length;
        } else {
          const children = node.childNodes;
          const limit = Math.min(targetOffset, children.length);
          for (let i = 0; i < limit; i++) {
            walkState.pos += getNodeTextLengthInEditable(children[i], i === 0);
          }
          walkState.result = walkState.pos;
        }
        walkState.found = true;
        return;
      }

      if (node.nodeType === Node.TEXT_NODE) {
        walkState.pos += (node.nodeValue || "").replace(/\r\n/g, "\n").length;
        return;
      }

      if (node.nodeType !== Node.ELEMENT_NODE) return;

      const tag = node.tagName;
      if (tag === "BR") {
        walkState.pos += 1;
        return;
      }

      const isBlock = node !== rootEl && (tag === "DIV" || tag === "P");
      if (isBlock && !isFirstChild) {
        walkState.pos += 1;
      }

      const children = node.childNodes;
      if (isBlock && children.length === 1 && children[0].nodeType === Node.ELEMENT_NODE && children[0].tagName === "BR") {
        if (children[0] === targetContainer) {
          walkState.result = walkState.pos;
          walkState.found = true;
        }
        return;
      }

      for (let i = 0; i < children.length; i++) {
        visit(children[i], i === 0);
        if (walkState.found) return;
      }
    }

    visit(rootEl, true);
    return walkState.found ? walkState.result : null;
  }

  function getSelectionOffsetsInElement(rootEl) {
    if (!rootEl) return null;
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return null;
    const range = sel.getRangeAt(0);
    if (!rootEl.contains(range.startContainer) || !rootEl.contains(range.endContainer)) {
      return null;
    }
    const start = computeOffsetInRoot(rootEl, range.startContainer, range.startOffset);
    const end = computeOffsetInRoot(rootEl, range.endContainer, range.endOffset);
    if (start === null || end === null) return null;
    return start <= end ? { start, end } : { start: end, end: start };
  }

  function resolveDomPointForOffset(rootEl, targetOffset, preferNextOnBoundary) {
    let pos = 0;
    let fallback = { node: rootEl, offset: rootEl.childNodes.length };
    let matched = null;

    function visit(node, isFirstChild) {
      if (matched || !node) return;

      if (node.nodeType === Node.TEXT_NODE) {
        const len = (node.nodeValue || "").length;
        if (targetOffset < pos + len || (targetOffset === pos + len && !preferNextOnBoundary)) {
          matched = { node, offset: Math.max(0, Math.min(len, targetOffset - pos)) };
          return;
        }
        fallback = { node, offset: len };
        pos += len;
        return;
      }

      if (node.nodeType !== Node.ELEMENT_NODE) return;

      const tag = node.tagName;
      if (tag === "BR") {
        const parent = node.parentNode;
        const idx = parent ? Array.prototype.indexOf.call(parent.childNodes, node) : 0;
        if (targetOffset <= pos) {
          matched = { node: parent || rootEl, offset: idx };
          return;
        }
        if (targetOffset === pos + 1 && !preferNextOnBoundary) {
          matched = { node: parent || rootEl, offset: idx + 1 };
          return;
        }
        fallback = { node: parent || rootEl, offset: idx + 1 };
        pos += 1;
        return;
      }

      const isBlock = node !== rootEl && (tag === "DIV" || tag === "P");
      if (isBlock && !isFirstChild) {
        if (targetOffset <= pos) {
          matched = { node, offset: 0 };
          return;
        }
        pos += 1;
      }

      const children = node.childNodes;
      for (let i = 0; i < children.length; i++) {
        visit(children[i], i === 0);
        if (matched) return;
      }
    }

    visit(rootEl, true);
    return matched || fallback;
  }

  function restoreSelectionOffsetsInElement(rootEl, start, end) {
    if (!rootEl) return;
    const safeStart = Math.max(0, start);
    const safeEnd = Math.max(safeStart, end);
    const isRange = safeStart < safeEnd;

    const startPt = resolveDomPointForOffset(rootEl, safeStart, isRange);
    const endPt = isRange ? resolveDomPointForOffset(rootEl, safeEnd, false) : startPt;

    try {
      rootEl.focus({ preventScroll: true });
    } catch {
      rootEl.focus();
    }

    const sel = window.getSelection();
    if (!sel) return;
    const range = document.createRange();
    range.setStart(startPt.node, startPt.offset);
    range.setEnd(endPt.node, endPt.offset);
    sel.removeAllRanges();
    sel.addRange(range);
  }

  function renderEditableRunsIntoSpan(editSpan, para) {
    editSpan.innerHTML = "";
    const textRuns = getParagraphTextRuns(para);
    const runsToRender = textRuns.length > 0 ? textRuns : [{ text: "" }];

    for (const run of runsToRender) {
      const segSpan = document.createElement("span");
      segSpan.dataset.runSeg = "1";
      segSpan.dataset.runStyle = JSON.stringify(cloneRunStyleProps(run));
      applyRunStyleToSpan(segSpan, run);

      const text = String(run.text ?? "").replace(/\r\n/g, "\n");
      const lines = text.split("\n");
      for (let i = 0; i < lines.length; i++) {
        if (i > 0) {
          segSpan.appendChild(document.createElement("br"));
        }
        if (lines[i].length > 0 || lines.length === 1) {
          segSpan.appendChild(document.createTextNode(lines[i]));
        }
      }

      editSpan.appendChild(segSpan);
    }
  }

  function syncParagraphRunsFromEditSpan(para, editSpan) {
    if (!para || !editSpan) return;
    const collected = [];
    let hasEmittedContent = false;

    function walk(node, inheritedStyle, isFirstChild) {
      if (!node) return;

      if (node.nodeType === Node.TEXT_NODE) {
        const val = (node.nodeValue || "").replace(/\r\n/g, "\n");
        if (val.length > 0) {
          collected.push(Object.assign({}, inheritedStyle, { text: val }));
          hasEmittedContent = true;
        }
        return;
      }

      if (node.nodeType !== Node.ELEMENT_NODE) return;

      const tag = node.tagName;
      if (tag === "BR") {
        collected.push(Object.assign({}, inheritedStyle, { text: "\n" }));
        hasEmittedContent = true;
        return;
      }

      const style = Object.assign({}, inheritedStyle);
      if (node !== editSpan) {
        if (node.dataset && node.dataset.runStyle) {
          try {
            const parsed = JSON.parse(node.dataset.runStyle);
            Object.assign(style, cloneRunStyleProps(parsed));
          } catch {
            // ignore invalid dataset json
          }
        } else {
          const fw = node.style?.fontWeight;
          if (fw === "bold" || fw === "bolder" || parseInt(fw, 10) >= 600) style.bold = true;
          else if (fw === "normal" || (fw && parseInt(fw, 10) <= 400)) style.bold = false;

          const fs = node.style?.fontStyle;
          if (fs === "italic" || fs === "oblique") style.italic = true;
          else if (fs === "normal") style.italic = false;
        }

        if (tag === "B" || tag === "STRONG") style.bold = true;
        if (tag === "I" || tag === "EM") style.italic = true;
        if (tag === "U") style.underline = true;
      }

      const isBlock = node !== editSpan && (tag === "DIV" || tag === "P");
      if (isBlock && !isFirstChild && hasEmittedContent) {
        collected.push(Object.assign({}, style, { text: "\n" }));
      }

      const children = node.childNodes;
      if (isBlock && children.length === 1 && children[0].nodeType === Node.ELEMENT_NODE && children[0].tagName === "BR") {
        hasEmittedContent = true;
        return;
      }

      for (let i = 0; i < children.length; i++) {
        walk(children[i], style, i === 0);
      }
    }

    const firstTemplate = getParagraphTextRuns(para)[0];
    const baseStyle = firstTemplate ? cloneRunStyleProps(firstTemplate) : {};
    walk(editSpan, baseStyle, true);

    replaceParagraphTextRunsKeepingSpecial(para, collected);
  }

  function insertPlainTextAtSelection(rootEl, plainText) {
    const normalized = String(plainText || "").replace(/\r\n/g, "\n");
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || !rootEl.contains(sel.getRangeAt(0).startContainer)) {
      rootEl.appendChild(document.createTextNode(normalized));
      return;
    }

    const range = sel.getRangeAt(0);
    range.deleteContents();

    const frag = document.createDocumentFragment();
    const lines = normalized.split("\n");
    let lastNode = null;
    for (let i = 0; i < lines.length; i++) {
      if (i > 0) {
        lastNode = document.createElement("br");
        frag.appendChild(lastNode);
      }
      if (lines[i].length > 0 || lines.length === 1) {
        lastNode = document.createTextNode(lines[i]);
        frag.appendChild(lastNode);
      }
    }

    range.insertNode(frag);
    if (lastNode) {
      const nextRange = document.createRange();
      if (lastNode.nodeType === Node.TEXT_NODE) {
        nextRange.setStart(lastNode, lastNode.nodeValue.length);
      } else {
        nextRange.setStartAfter(lastNode);
      }
      nextRange.collapse(true);
      sel.removeAllRanges();
      sel.addRange(nextRange);
    }
  }

  function sliceTextRunsForRange(textRuns, selStart, selEnd) {
    const slices = [];
    let cursor = 0;
    for (const run of textRuns) {
      const txt = String(run.text ?? "");
      const runStart = cursor;
      const runEnd = cursor + txt.length;
      cursor = runEnd;

      if (txt.length === 0) continue;

      const cuts = [runStart, runEnd];
      if (selStart > runStart && selStart < runEnd) cuts.push(selStart);
      if (selEnd > runStart && selEnd < runEnd) cuts.push(selEnd);
      cuts.sort((a, b) => a - b);

      for (let i = 0; i < cuts.length - 1; i++) {
        const a = cuts[i];
        const b = cuts[i + 1];
        if (b <= a) continue;
        const pieceText = txt.slice(a - runStart, b - runStart);
        const inSelection = a >= selStart && b <= selEnd;
        slices.push({
          run: Object.assign(cloneRunStyleProps(run), { text: pieceText }),
          inSelection
        });
      }
    }
    return slices;
  }

  function getParaFormattingState(para, pEl = null, editSpan = null) {
    const lvl = detectHeadingLevel(para);
    const styleVal = lvl === 1 ? "Heading1" : lvl === 2 ? "Heading2" : lvl === 3 ? "Heading3" : "Normal";
    const align = para.alignment || "Left";
    const textRuns = getParagraphTextRuns(para);
    const sel = editSpan ? getSelectionOffsetsInElement(editSpan) : null;

    if (sel && sel.start < sel.end) {
      const selectedSlices = sliceTextRunsForRange(textRuns, sel.start, sel.end).filter(s => s.inSelection);
      if (selectedSlices.length > 0) {
        const bold = selectedSlices.every(s => getEffectiveRunProp(s.run, para, pEl, "bold"));
        const italic = selectedSlices.every(s => getEffectiveRunProp(s.run, para, pEl, "italic"));
        const selectedText = selectedSlices.map(s => s.run.text).join("");
        return { styleVal, align, bold, italic, selectedText };
      }
    }

    const nonEmptyRuns = textRuns.filter(r => (r.text || "").length > 0);
    const targetRuns = nonEmptyRuns.length > 0 ? nonEmptyRuns : textRuns;
    const bold = targetRuns.length > 0 ? targetRuns.every(r => getEffectiveRunProp(r, para, pEl, "bold")) : false;
    const italic = targetRuns.length > 0 ? targetRuns.every(r => getEffectiveRunProp(r, para, pEl, "italic")) : false;
    return { styleVal, align, bold, italic, selectedText: "" };
  }

  function syncFormatBarWithActiveParagraph() {
    if (!state.activePara || !state.isEditing) {
      fmtStyleSelect.value = "Normal";
      fmtBoldBtn.classList.remove("active");
      fmtItalicBtn.classList.remove("active");
      fmtAlignBtns.forEach(b => b.classList.remove("active"));
      fmtHint.textContent = "Выберите абзац на листе для форматирования";
      return;
    }

    const { para, pEl, editSpan } = state.activePara;
    const fmt = getParaFormattingState(para, pEl, editSpan);
    fmtStyleSelect.value = fmt.styleVal;
    fmtBoldBtn.classList.toggle("active", fmt.bold);
    fmtItalicBtn.classList.toggle("active", fmt.italic);
    fmtAlignBtns.forEach(b => b.classList.toggle("active", b.dataset.align === fmt.align));
    if (fmt.selectedText) {
      const trimmed = fmt.selectedText.trim();
      const snippet = trimmed.slice(0, 28);
      fmtHint.textContent = snippet
        ? `Выделено: «${snippet}${trimmed.length > 28 ? "…" : ""}»`
        : "Выделен фрагмент текста";
    } else {
      const preview = (para.text || "").trim().slice(0, 28);
      fmtHint.textContent = preview ? `Активный абзац: «${preview}${para.text.trim().length > 28 ? "…" : ""}»` : "Активный абзац";
    }
  }

  function applyParagraphStyleFromToolbar(newStyle) {
    if (!state.activePara) {
      showToast("Сначала кликните по абзацу на листе.", true);
      return;
    }
    const { para, pEl } = state.activePara;
    para.style = newStyle;
    para.outlineLevel = newStyle === "Heading1" ? 1 : newStyle === "Heading2" ? 2 : newStyle === "Heading3" ? 3 : null;
    pEl.classList.remove("doc-heading-1", "doc-heading-2", "doc-heading-3");
    if (para.outlineLevel === 1) pEl.classList.add("doc-heading-1");
    else if (para.outlineLevel === 2) pEl.classList.add("doc-heading-2");
    else if (para.outlineLevel === 3) pEl.classList.add("doc-heading-3");
    markDirty();
    syncFormatBarWithActiveParagraph();
  }

  function applyParagraphAlignmentFromToolbar(align) {
    if (!state.activePara) {
      showToast("Сначала кликните по абзацу на листе.", true);
      return;
    }
    const { para, pEl } = state.activePara;
    para.alignment = align;
    const map = { Left: "left", Center: "center", Right: "right", Justify: "justify" };
    pEl.style.textAlign = map[align] || "left";
    markDirty();
    syncFormatBarWithActiveParagraph();
  }

  function toggleParagraphRunPropFromToolbar(propName) {
    if (!state.activePara) {
      showToast("Сначала кликните по абзацу на листе.", true);
      return;
    }
    const { para, pEl, editSpan } = state.activePara;
    if (editSpan) {
      syncParagraphRunsFromEditSpan(para, editSpan);
    }

    const sel = editSpan ? getSelectionOffsetsInElement(editSpan) : null;
    const textRuns = getParagraphTextRuns(para);

    if (sel && sel.start < sel.end) {
      const slices = sliceTextRunsForRange(textRuns, sel.start, sel.end);
      const selectedSlices = slices.filter(s => s.inSelection);
      if (selectedSlices.length > 0) {
        const allHaveProp = selectedSlices.every(s => getEffectiveRunProp(s.run, para, pEl, propName));
        const nextVal = !allHaveProp;
        for (const s of selectedSlices) {
          s.run[propName] = nextVal;
        }
        replaceParagraphTextRunsKeepingSpecial(para, slices.map(s => s.run));
        if (editSpan) {
          renderEditableRunsIntoSpan(editSpan, para);
          restoreSelectionOffsetsInElement(editSpan, sel.start, sel.end);
        }
        markDirty();
        syncFormatBarWithActiveParagraph();
        return;
      }
    }

    // No active selection range -> toggle property across the entire paragraph
    const nonEmptyRuns = textRuns.filter(r => (r.text || "").length > 0);
    const checkRuns = nonEmptyRuns.length > 0 ? nonEmptyRuns : textRuns;
    const allHaveProp = checkRuns.length > 0 && checkRuns.every(r => getEffectiveRunProp(r, para, pEl, propName));
    const nextVal = !allHaveProp;
    const updatedRuns = textRuns.map(r => Object.assign(cloneRunStyleProps(r), {
      text: r.text || "",
      [propName]: nextVal
    }));
    replaceParagraphTextRunsKeepingSpecial(para, updatedRuns);

    if (editSpan) {
      renderEditableRunsIntoSpan(editSpan, para);
      if (sel) {
        restoreSelectionOffsetsInElement(editSpan, sel.start, sel.end);
      }
    }
    markDirty();
    syncFormatBarWithActiveParagraph();
  }

  function insertFormulaIntoDraft() {
    if (!state.isEditing || !state.draft) return;
    const sample = "\\max\\left(\\log_{\\left|\\frac{num}{10}\\right|+2}\\left(\\frac{1-num}{\\sin(x+num)}\\right), \\left|\\frac{\\cos(\\ln(x))}{num}\\right|\\right)";
    const latex = window.prompt("Введите формулу в формате LaTeX (например, \\frac{a+b}{c} или \\sqrt{x^2+1}):", sample);
    if (!latex || !latex.trim()) return;

    const cleanLatex = latex.trim();
    const formulaPara = {
      style: "Normal",
      text: cleanLatex,
      alignment: "Center",
      runs: [{ text: cleanLatex, mathLatex: cleanLatex, mathDisplay: true }]
    };

    state.draft.content = state.draft.content || {};
    if (Array.isArray(state.draft.content.blocks) && state.draft.content.blocks.length > 0) {
      let insertAt = state.draft.content.blocks.length;
      if (state.activePara) {
        const idx = state.draft.content.blocks.findIndex(b => b.paragraph === state.activePara.para);
        if (idx >= 0) insertAt = idx + 1;
      }
      state.draft.content.blocks.splice(insertAt, 0, { type: "paragraph", paragraph: formulaPara });
    } else {
      state.draft.content.paragraphs = state.draft.content.paragraphs || [];
      let insertAt = state.draft.content.paragraphs.length;
      if (state.activePara) {
        const idx = state.draft.content.paragraphs.indexOf(state.activePara.para);
        if (idx >= 0) insertAt = idx + 1;
      }
      state.draft.content.paragraphs.splice(insertAt, 0, formulaPara);
    }

    markDirty();
    renderSelectedItem();
    showToast("Математическая формула добавлена.");
  }

  function applyInspectorTab() {
    inspTabPassportBtn.classList.toggle("active", state.inspTab === "passport");
    inspTabCheckBtn.classList.toggle("active", state.inspTab === "check");
    inspTabHistoryBtn.classList.toggle("active", state.inspTab === "history");

    inspPanePassport.classList.toggle("hidden", state.inspTab !== "passport");
    inspPaneCheck.classList.toggle("hidden", state.inspTab !== "check");
    inspPaneHistory.classList.toggle("hidden", state.inspTab !== "history");
  }

  function getJsonSnapshotItem() {
    const item = getActiveItem();
    if (!item) return null;
    return (state.isEditing || state.ccDirty) ? syncDraftBeforeSave(deepClone(item)) : item;
  }

  function ensureJsonRendered() {
    if (state.viewMode !== "json" || !state.jsonDirty) return;
    const snapshot = getJsonSnapshotItem();
    if (!snapshot) return;
    renderJsonViews(snapshot);
    state.jsonDirty = false;
  }

  function renderSelectedItem() {
    const item = getActiveItem();
    if (!item) return;

    cardPlaceholder.classList.add("hidden");
    documentCard.classList.remove("hidden");
    inspectorEmpty.classList.add("hidden");
    inspectorContent.classList.remove("hidden");

    const titleText = item.name || item.title || item.id;
    topbarDocTitle.textContent = titleText;
    topbarDocId.textContent = item.id;
    topbarDocContext.classList.remove("hidden");

    const { outline, stats } = renderPages(item);
    renderInspector(item, outline, stats);
    state.jsonDirty = true;
    applyEditControlsState();
    applyInspectorTab();
    applyViewMode();
    applyZoom();
    applyFieldsVisibility();
    applyHfVisibility();
  }

  // Collect all unique Content Controls across body, tables, and headers/footers
  function collectContentControls(item) {
    const map = new Map();

    const register = (cc, para) => {
      if (!cc || !para) return;
      const label = (cc.alias || cc.tag || "").trim();
      if (!label) return;
      const key = label.toLowerCase();
      if (!map.has(key)) {
        map.set(key, {
          key,
          label,
          value: para.text || cc.placeholderText || "",
          targets: []
        });
      }
      map.get(key).targets.push(para);
    };

    const scanBlocks = (blocks) => {
      if (!Array.isArray(blocks)) return;
      for (const blk of blocks) {
        if (blk?.paragraph?.contentControl) {
          register(blk.paragraph.contentControl, blk.paragraph);
        }
        if (blk?.table?.structuredRows) {
          for (const row of blk.table.structuredRows) {
            for (const cell of row.cells || []) {
              const cellCc = cell.contentControl;
              for (const p of cell.paragraphs || []) {
                const effCc = p.contentControl || cellCc;
                if (effCc) register(effCc, p);
              }
            }
          }
        }
        if (blk?.sectionBreak?.headersFooters) {
          scanHf(blk.sectionBreak.headersFooters);
        }
      }
    };

    const scanHf = (hf) => {
      if (!hf) return;
      scanBlocks(hf.header?.blocks);
      scanBlocks(hf.firstPageHeader?.blocks);
      scanBlocks(hf.footer?.blocks);
      scanBlocks(hf.firstPageFooter?.blocks);
    };

    scanBlocks(item?.content?.blocks);
    if (Array.isArray(item?.content?.paragraphs)) {
      for (const p of item.content.paragraphs) {
        if (p?.contentControl) register(p.contentControl, p);
      }
    }
    scanHf(item?.settings?.headersFooters);

    return Array.from(map.values());
  }

  function updateContentControlDom(ccKey, newValue) {
    const allSlots = pagesHost.querySelectorAll("[data-cc-text-key]");
    let matched = 0;
    const term = state.search.trim();

    for (const slot of allSlots) {
      if (slot.dataset.ccTextKey !== ccKey) continue;
      matched++;
      const displayText = newValue || (state.isEditing ? "" : (slot.dataset.ccPlaceholder || ""));
      if (state.isEditing || !term) {
        slot.textContent = displayText;
      } else {
        slot.innerHTML = "";
        appendHighlightedText(slot, displayText, term);
      }
    }

    // Remove secondary text runs collapsed by updateParagraphTextLossless
    const extraSlots = pagesHost.querySelectorAll("[data-cc-extra-key]");
    for (const extra of extraSlots) {
      if (extra.dataset.ccExtraKey === ccKey) {
        extra.remove();
      }
    }

    return matched > 0;
  }

  function renderContentControlsForm(item) {
    const fields = collectContentControls(item);
    if (fields.length === 0) {
      inspCcSection.classList.add("hidden");
      return;
    }

    inspCcSection.classList.remove("hidden");
    const isTemplate = state.mode === "templates";
    ccCreateDocBtn.classList.toggle("hidden", !isTemplate);
    ccSaveBtn.textContent = isTemplate ? "Сохранить в шаблон" : "Сохранить поля в БД";

    inspCcForm.innerHTML = "";
    for (const field of fields) {
      const wrap = document.createElement("div");
      wrap.className = "cc-field-item";

      const lbl = document.createElement("label");
      lbl.className = "cc-field-label";
      lbl.textContent = field.label;

      const input = document.createElement("input");
      input.type = "text";
      input.className = "cc-field-input";
      input.value = field.value;
      input.dataset.ccKey = field.key;

      input.addEventListener("input", () => {
        // Ensure we mutate a draft clone, never state.selectedItem directly
        if (!state.isEditing && !state.ccDraft) {
          state.ccDraft = deepClone(state.selectedItem);
        }
        const active = getActiveItem();
        const liveFields = collectContentControls(active);
        const match = liveFields.find(f => f.key === field.key);
        if (match) {
          for (const targetPara of match.targets) {
            updateParagraphTextLossless(targetPara, input.value);
          }
        }
        if (state.isEditing) markDirty();
        else state.ccDirty = true;
        state.jsonDirty = true;

        // Fast targeted DOM update of matching data-cc-key nodes without rebuilding all A4 pages
        const updatedInPlace = updateContentControlDom(field.key, input.value);

        clearTimeout(ccRenderTimer);
        ccRenderTimer = setTimeout(() => {
          if (!updatedInPlace) {
            renderPages(active);
            applyFieldsVisibility();
            applyHfVisibility();
          }
          if (state.viewMode === "json") {
            ensureJsonRendered();
          }
        }, CC_DEBOUNCE_MS);
      });

      wrap.appendChild(lbl);
      wrap.appendChild(input);
      inspCcForm.appendChild(wrap);
    }
  }

  function mergeHeadersFooters(prevHf, nextHf) {
    if (!prevHf && !nextHf) return null;
    if (!nextHf) return prevHf;
    if (!prevHf) return nextHf;
    return {
      header: nextHf.header || prevHf.header || null,
      firstPageHeader: nextHf.firstPageHeader || prevHf.firstPageHeader || null,
      footer: nextHf.footer || prevHf.footer || null,
      firstPageFooter: nextHf.firstPageFooter || prevHf.firstPageFooter || null
    };
  }

  function splitIntoPages(item) {
    const content = item.content || {};
    const settings = item.settings || {};

    if (Array.isArray(content.blocks) && content.blocks.length > 0) {
      let curSetup = settings.pageSetup || null;
      let curHf = settings.headersFooters || null;

      const pages = [{
        pageSetup: curSetup,
        headersFooters: curHf,
        isFirstPageOfSection: true,
        sectionNote: null,
        items: []
      }];

      content.blocks.forEach((block, blockIndex) => {
        const type = (block?.type || "paragraph").toLowerCase();
        if (type === "pagebreak") {
          pages.push({
            pageSetup: curSetup,
            headersFooters: curHf,
            isFirstPageOfSection: false,
            sectionNote: null,
            items: []
          });
        } else if (type === "sectionbreak") {
          const sb = block.sectionBreak || {};
          curSetup = sb.pageSetup || curSetup;
          curHf = mergeHeadersFooters(curHf, sb.headersFooters);
          const note = sb.pageSetup
            ? `Новый раздел (${sb.breakType || "NextPage"} · поля ${formatMargins(sb.pageSetup)})`
            : `Новый раздел (${sb.breakType || "NextPage"})`;
          pages.push({
            pageSetup: curSetup,
            headersFooters: curHf,
            isFirstPageOfSection: true,
            sectionNote: note,
            items: []
          });
        } else {
          pages[pages.length - 1].items.push({ block, blockIndex, legacyParaIndex: null });
        }
      });

      while (pages.length > 1 && pages[pages.length - 1].items.length === 0) {
        pages.pop();
      }
      return { isBlockBased: true, pages };
    }

    const items = [];
    const paragraphs = Array.isArray(content.paragraphs) ? content.paragraphs : [];
    const tables = Array.isArray(content.tables) ? content.tables : [];

    const firstIsHeading = paragraphs.length > 0 && /heading1|заголовок 1/i.test(paragraphs[0].style || "");
    if (!state.isEditing && !content.suppressAutoTitle && !firstIsHeading && (item.title || item.name)) {
      items.push({
        block: { type: "paragraph", paragraph: { style: "Heading1", text: item.title || item.name } },
        blockIndex: null,
        legacyParaIndex: null,
        isAutoTitle: true
      });
    }

    paragraphs.forEach((p, pIdx) => {
      items.push({
        block: { type: "paragraph", paragraph: p },
        blockIndex: null,
        legacyParaIndex: pIdx
      });
    });

    for (const t of tables) {
      items.push({
        block: { type: "table", table: t },
        blockIndex: null,
        legacyParaIndex: null
      });
    }

    return {
      isBlockBased: false,
      pages: [{
        pageSetup: settings.pageSetup || null,
        headersFooters: settings.headersFooters || null,
        isFirstPageOfSection: true,
        sectionNote: null,
        items
      }]
    };
  }

  function toRoman(num) {
    if (!num || num < 1) return String(num);
    const map = [
      [1000, "M"], [900, "CM"], [500, "D"], [400, "CD"],
      [100, "C"], [90, "XC"], [50, "L"], [40, "XL"],
      [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"]
    ];
    let n = num;
    let out = "";
    for (const [val, sym] of map) {
      while (n >= val) {
        out += sym;
        n -= val;
      }
    }
    return out;
  }

  function formatPageNumber(pageNum, pageSetup) {
    const fmt = (pageSetup?.pageNumberFormat || "").toLowerCase();
    if (fmt === "upperroman") return toRoman(pageNum);
    if (fmt === "lowerroman") return toRoman(pageNum).toLowerCase();
    return String(pageNum);
  }

  function renderHeaderFooterRegion(part, kind, pageCtx) {
    if (!part) return null;
    const blocks = Array.isArray(part.blocks) ? part.blocks : [];
    const hasShowPageNum = Boolean(part.showPageNumber);
    if (blocks.length === 0 && !hasShowPageNum) return null;

    const region = document.createElement(kind === "header" ? "header" : "footer");
    region.className = kind === "header" ? "a4-header" : "a4-footer";

    const isLegacyStaticPageNum = kind === "footer"
      && !hasShowPageNum
      && pageCtx.totalPages > 1
      && blocks.length === 1
      && blocks[0].type === "paragraph"
      && (blocks[0].paragraph?.text || "").trim() === "1"
      && !(blocks[0].paragraph?.runs || []).some(r => r.image || r.fieldCode);

    if (isLegacyStaticPageNum) {
      const p = document.createElement("p");
      p.className = "doc-paragraph page-num-line";
      const alignMap = { Left: "left", Center: "center", Right: "right", Justify: "center" };
      p.style.textAlign = alignMap[blocks[0].paragraph?.alignment] || "center";
      p.textContent = formatPageNumber(pageCtx.pageNumber, pageCtx.pageSetup);
      region.appendChild(p);
      return region;
    }

    let renderedPageField = false;
    for (const blk of blocks) {
      const type = (blk?.type || "paragraph").toLowerCase();
      if (type === "paragraph" && blk.paragraph) {
        const hasPageField = (blk.paragraph.runs || []).some(r => r.fieldCode && /page/i.test(r.fieldCode));
        if (hasPageField) renderedPageField = true;
        region.appendChild(renderParagraph(blk.paragraph, pageCtx, {
          allowEdit: state.isEditing && !hasPageField
        }));
      } else if (type === "table" && blk.table) {
        region.appendChild(renderTable(blk.table, pageCtx));
      }
    }

    if (hasShowPageNum && !renderedPageField) {
      const numP = document.createElement("p");
      numP.className = "doc-paragraph page-num-line";
      const alignMap = { Left: "left", Center: "center", Right: "right" };
      numP.style.textAlign = alignMap[part.pageNumberAlignment] || "center";
      numP.textContent = formatPageNumber(pageCtx.pageNumber, pageCtx.pageSetup);
      region.appendChild(numP);
    }

    return region;
  }

  function insertParagraphInDraft(afterBlockIndex, afterLegacyIndex) {
    if (!state.isEditing || !state.draft) return;
    state.draft.content = state.draft.content || {};
    const newPara = { style: "Normal", text: "Новый абзац" };

    if (Array.isArray(state.draft.content.blocks) && state.draft.content.blocks.length > 0) {
      const newBlock = { type: "paragraph", paragraph: newPara };
      if (typeof afterBlockIndex === "number" && afterBlockIndex >= 0) {
        state.draft.content.blocks.splice(afterBlockIndex + 1, 0, newBlock);
      } else {
        state.draft.content.blocks.push(newBlock);
      }
    } else {
      state.draft.content.paragraphs = state.draft.content.paragraphs || [];
      if (typeof afterLegacyIndex === "number" && afterLegacyIndex >= 0) {
        state.draft.content.paragraphs.splice(afterLegacyIndex + 1, 0, newPara);
      } else {
        state.draft.content.paragraphs.push(newPara);
      }
    }

    markDirty();
    renderSelectedItem();
  }

  function deleteParagraphFromDraft(blockIndex, legacyIndex) {
    if (!state.isEditing || !state.draft) return;
    if (typeof blockIndex === "number" && Array.isArray(state.draft.content?.blocks)) {
      state.draft.content.blocks.splice(blockIndex, 1);
    } else if (typeof legacyIndex === "number" && Array.isArray(state.draft.content?.paragraphs)) {
      state.draft.content.paragraphs.splice(legacyIndex, 1);
    }
    markDirty();
    renderSelectedItem();
  }

  function renderPages(item) {
    pagesHost.innerHTML = "";
    const settings = item.settings || {};
    const { pages } = splitIntoPages(item);
    const isMultiPage = pages.length > 1;
    const outline = [];
    let headingCounter = 0;
    let ccCount = 0;
    let tableCount = 0;
    let paragraphCount = 0;
    let imageCount = 0;

    pages.forEach((page, pageIdx) => {
      const pageCtx = {
        pageNumber: pageIdx + 1,
        totalPages: pages.length,
        pageSetup: page.pageSetup
      };

      const wrapper = document.createElement("div");
      wrapper.className = "sheet-wrapper";

      const caption = document.createElement("div");
      caption.className = "sheet-caption";
      const leftCap = document.createElement("span");
      leftCap.textContent = `Страница ${pageIdx + 1} из ${pages.length}`;
      const rightCap = document.createElement("span");
      rightCap.textContent = page.sectionNote || (page.pageSetup ? `Поля: ${formatMargins(page.pageSetup)}` : "Лист A4");
      caption.appendChild(leftCap);
      caption.appendChild(rightCap);
      wrapper.appendChild(caption);

      const sheet = document.createElement("article");
      sheet.className = "a4-sheet" + (isMultiPage ? " multi-page" : "");
      sheet.style.fontFamily = settings.font ? `"${settings.font}", Georgia, serif` : `"Times New Roman", serif`;
      sheet.style.fontSize = `${Math.max(11, Math.min(18, settings.fontSize || 12))}pt`;

      if (page.pageSetup) {
        applySheetMargins(sheet, page.pageSetup);
      }

      const hf = page.headersFooters;
      const useFirstPageHf = Boolean(page.isFirstPageOfSection && page.pageSetup?.differentFirstPage);
      const activeHeader = hf ? (useFirstPageHf ? hf.firstPageHeader : hf.header) : null;
      const activeFooter = hf ? (useFirstPageHf ? hf.firstPageFooter : hf.footer) : null;

      const headerEl = renderHeaderFooterRegion(activeHeader, "header", pageCtx);
      if (headerEl) sheet.appendChild(headerEl);

      const bodyEl = document.createElement("div");
      bodyEl.className = "a4-body";

      if (page.items.length === 0) {
        const empty = document.createElement("div");
        empty.className = "empty-note";
        empty.textContent = "Содержимое документа пусто.";
        bodyEl.appendChild(empty);
      } else {
        for (const entry of page.items) {
          const blk = entry.block;
          const type = (blk?.type || "paragraph").toLowerCase();
          if (type === "paragraph" && blk.paragraph) {
            paragraphCount++;
            if (blk.paragraph.contentControl) ccCount++;
            const paraImgs = countParagraphImages(blk.paragraph);
            imageCount += paraImgs;
            const headingLvl = detectHeadingLevel(blk.paragraph);
            const canEditPara = state.isEditing && !entry.isAutoTitle;

            const pEl = renderParagraph(blk.paragraph, pageCtx, { allowEdit: canEditPara });
            if (headingLvl && blk.paragraph.text && blk.paragraph.text.trim()) {
              const anchorId = `doc-heading-${++headingCounter}`;
              pEl.id = anchorId;
              outline.push({
                id: anchorId,
                level: headingLvl,
                text: blk.paragraph.text.trim()
              });
            }

            if (canEditPara) {
              const rowWrap = document.createElement("div");
              rowWrap.className = "para-edit-row";
              rowWrap.appendChild(pEl);

              const actions = document.createElement("div");
              actions.className = "para-actions";

              const addBtn = document.createElement("button");
              addBtn.type = "button";
              addBtn.className = "para-act-btn";
              addBtn.title = "Добавить абзац ниже";
              addBtn.textContent = "+";
              addBtn.addEventListener("click", () => insertParagraphInDraft(entry.blockIndex, entry.legacyParaIndex));
              actions.appendChild(addBtn);

              if (paraImgs === 0) {
                const delBtn = document.createElement("button");
                delBtn.type = "button";
                delBtn.className = "para-act-btn del";
                delBtn.title = "Удалить абзац";
                delBtn.textContent = "×";
                delBtn.addEventListener("click", () => deleteParagraphFromDraft(entry.blockIndex, entry.legacyParaIndex));
                actions.appendChild(delBtn);
              }

              rowWrap.appendChild(actions);
              bodyEl.appendChild(rowWrap);
            } else {
              bodyEl.appendChild(pEl);
            }
          } else if (type === "table" && blk.table) {
            tableCount++;
            ccCount += countTableContentControls(blk.table);
            imageCount += countTableImages(blk.table);
            bodyEl.appendChild(renderTable(blk.table, pageCtx));
          } else if (type === "toc" && blk.toc) {
            bodyEl.appendChild(renderToc(blk.toc));
          }
        }
      }

      if (state.isEditing && pageIdx === pages.length - 1) {
        const addBar = document.createElement("div");
        addBar.className = "add-para-bar";
        const addEndBtn = document.createElement("button");
        addEndBtn.type = "button";
        addEndBtn.className = "tool-btn";
        addEndBtn.textContent = "+ Добавить абзац в конец";
        addEndBtn.addEventListener("click", () => insertParagraphInDraft(null, null));
        addBar.appendChild(addEndBtn);
        bodyEl.appendChild(addBar);
      }

      sheet.appendChild(bodyEl);

      const footerEl = renderHeaderFooterRegion(activeFooter, "footer", pageCtx);
      if (footerEl) sheet.appendChild(footerEl);

      wrapper.appendChild(sheet);
      pagesHost.appendChild(wrapper);
    });

    return {
      outline,
      stats: {
        pages: pages.length,
        blocks: Array.isArray(item.content?.blocks) ? item.content.blocks.length : 0,
        paragraphs: paragraphCount,
        tables: tableCount,
        images: imageCount,
        contentControls: ccCount
      }
    };
  }

  function countParagraphImages(p) {
    if (!Array.isArray(p?.runs)) return 0;
    return p.runs.filter(r => r.image && r.image.base64Data).length;
  }

  function countTableImages(table) {
    let count = 0;
    for (const row of table?.structuredRows || []) {
      for (const cell of row.cells || []) {
        for (const p of cell.paragraphs || []) {
          count += countParagraphImages(p);
        }
      }
    }
    return count;
  }

  function applySheetMargins(sheet, ps) {
    const scale = 0.85;
    const clamp = (pt, fallback) =>
      typeof pt === "number" ? `${Math.max(28, Math.min(96, Math.round(pt * scale)))}px` : fallback;
    sheet.style.paddingTop = clamp(ps.marginTopPt, "46px");
    sheet.style.paddingRight = clamp(ps.marginRightPt, "48px");
    sheet.style.paddingBottom = clamp(ps.marginBottomPt, "46px");
    sheet.style.paddingLeft = clamp(ps.marginLeftPt, "72px");
  }

  function detectHeadingLevel(p) {
    if (p.outlineLevel >= 1 && p.outlineLevel <= 3) return p.outlineLevel;
    const st = (p.style || "").toLowerCase();
    if (st.includes("heading1") || st.includes("заголовок 1")) return 1;
    if (st.includes("heading2") || st.includes("заголовок 2")) return 2;
    if (st.includes("heading3") || st.includes("заголовок 3")) return 3;
    return 0;
  }

  function countTableContentControls(table) {
    let count = 0;
    for (const row of table.structuredRows || []) {
      for (const cell of row.cells || []) {
        if (cell.contentControl) count++;
        for (const p of cell.paragraphs || []) {
          if (p.contentControl) count++;
        }
      }
    }
    return count;
  }

  function attachInlineTextEditor(el, initialText, onChange, opts = {}) {
    el.contentEditable = "true";
    el.spellcheck = true;
    el.classList.add("editable-text");
    el.dataset.originalText = initialText;

    el.addEventListener("paste", (e) => {
      e.preventDefault();
      const plain = (e.clipboardData || window.clipboardData).getData("text/plain") || "";
      insertPlainTextAtSelection(el, plain);
      const value = (el.innerText || "").replace(/\r\n/g, "\n").replace(/\n$/, "");
      onChange(value);
      markDirty();
      if (opts.onSelectionUpdate) opts.onSelectionUpdate();
    });

    el.addEventListener("input", () => {
      const value = (el.innerText || "").replace(/\r\n/g, "\n").replace(/\n$/, "");
      onChange(value);
      markDirty();
      if (opts.onSelectionUpdate) opts.onSelectionUpdate();
    });

    if (opts.onShortcut) {
      el.addEventListener("keydown", (e) => {
        if ((e.ctrlKey || e.metaKey) && !e.altKey) {
          const k = (e.key || "").toLowerCase();
          if (e.code === "KeyB" || k === "b") {
            e.preventDefault();
            opts.onShortcut("bold");
          } else if (e.code === "KeyI" || k === "i") {
            e.preventDefault();
            opts.onShortcut("italic");
          }
        }
      });
    }
  }

  function renderParagraph(p, pageCtx = null, opts = {}) {
    const el = document.createElement("p");
    el.className = "doc-paragraph";

    const lvl = detectHeadingLevel(p);
    if (lvl === 1) el.classList.add("doc-heading-1");
    else if (lvl === 2) el.classList.add("doc-heading-2");
    else if (lvl === 3) el.classList.add("doc-heading-3");

    if (p.alignment) {
      const map = { Left: "left", Center: "center", Right: "right", Justify: "justify" };
      if (map[p.alignment]) el.style.textAlign = map[p.alignment];
    }
    if (typeof p.lineSpacingMultiple === "number" && p.lineSpacingMultiple > 0) {
      el.style.lineHeight = String(p.lineSpacingMultiple);
    }
    if (typeof p.firstLineIndentPt === "number" && p.firstLineIndentPt > 0) {
      el.style.textIndent = `${Math.min(p.firstLineIndentPt, 54)}pt`;
    }
    if (typeof p.leftIndentPt === "number" && p.leftIndentPt > 0) {
      el.style.marginLeft = `${Math.min(p.leftIndentPt, 72)}pt`;
    }

    const effectiveCc = p.contentControl || opts.inheritedCc || null;
    const effectiveCcKey = effectiveCc ? (effectiveCc.alias || effectiveCc.tag || "").trim().toLowerCase() : "";
    if (effectiveCcKey) {
      el.dataset.ccKey = effectiveCcKey;
    }

    const hasRuns = Array.isArray(p.runs) && p.runs.length > 0;
    const hasImages = hasRuns && p.runs.some(r => r.image && r.image.base64Data);
    const hasFields = hasRuns && p.runs.some(r => r.fieldCode);
    const hasMath = hasRuns && p.runs.some(r => r.mathLatex);
    const isEmpty = !hasRuns && !hasImages && !hasFields && !hasMath && (!p.text || !p.text.trim());

    if (isEmpty && !effectiveCc && !opts.allowEdit) {
      el.classList.add("empty-para");
      return el;
    }

    const target = p.contentControl ? createContentControlWrapper(p.contentControl) : el;
    if (p.contentControl) el.appendChild(target);

    if (p.listNumbering?.displayLabel) {
      const numSpan = document.createElement("span");
      numSpan.textContent = `${p.listNumbering.displayLabel} `;
      numSpan.style.fontWeight = "600";
      target.appendChild(numSpan);
    }

    if (opts.allowEdit) {
      if (hasRuns) {
        for (const run of p.runs) {
          if (run.image && run.image.base64Data) {
            appendImageElement(target, run.image);
          }
          if (run.mathLatex) {
            target.appendChild(renderMathFormulaElement(run, true, p));
          }
          if (run.fieldCode) {
            const fSpan = document.createElement("span");
            fSpan.textContent = resolveFieldText(run.fieldCode, pageCtx);
            target.appendChild(fSpan);
          }
        }
      }

      const currentText = hasMath && (!p.runs || !p.runs.some(r => !r.mathLatex && !r.image && !r.fieldCode && r.text))
        ? ""
        : (p.text || "");

      if ((!hasImages && !hasMath) || currentText.trim().length > 0 || effectiveCcKey) {
        const editSpan = document.createElement("span");
        editSpan.style.display = "inline-block";
        editSpan.style.minWidth = "24px";
        if (effectiveCcKey) {
          editSpan.dataset.ccTextKey = effectiveCcKey;
          if (effectiveCc?.placeholderText) editSpan.dataset.ccPlaceholder = effectiveCc.placeholderText;
        }

        renderEditableRunsIntoSpan(editSpan, p);
        attachInlineTextEditor(editSpan, currentText, () => {
          syncParagraphRunsFromEditSpan(p, editSpan);
        }, {
          onSelectionUpdate: () => {
            if (state.activePara && state.activePara.editSpan === editSpan) {
              syncFormatBarWithActiveParagraph();
            }
          },
          onShortcut: (propName) => {
            setActiveParagraph(p, el, editSpan);
            toggleParagraphRunPropFromToolbar(propName);
          }
        });
        editSpan.addEventListener("focus", () => setActiveParagraph(p, el, editSpan));
        editSpan.addEventListener("click", () => setActiveParagraph(p, el, editSpan));
        editSpan.addEventListener("mouseup", () => setActiveParagraph(p, el, editSpan));
        editSpan.addEventListener("keyup", () => {
          if (state.activePara && state.activePara.editSpan === editSpan) {
            syncFormatBarWithActiveParagraph();
          }
        });
        target.appendChild(editSpan);
      }

      return el;
    }

    const term = state.search.trim();
    if (hasRuns) {
      let ccSlotAssigned = false;
      for (const run of p.runs) {
        const span = appendRun(target, run, term, pageCtx);
        if (effectiveCcKey && span && !run.image && !run.fieldCode && !run.mathLatex) {
          if (!ccSlotAssigned) {
            span.dataset.ccTextKey = effectiveCcKey;
            if (effectiveCc?.placeholderText) span.dataset.ccPlaceholder = effectiveCc.placeholderText;
            ccSlotAssigned = true;
          } else {
            span.dataset.ccExtraKey = effectiveCcKey;
          }
        }
      }
      if (effectiveCcKey && !ccSlotAssigned) {
        const slot = document.createElement("span");
        slot.dataset.ccTextKey = effectiveCcKey;
        if (effectiveCc?.placeholderText) slot.dataset.ccPlaceholder = effectiveCc.placeholderText;
        const firstStyledRun = p.runs.find(r => !r.image && !r.fieldCode && !r.mathLatex);
        if (firstStyledRun) applyRunStyleToSpan(slot, firstStyledRun);
        appendHighlightedText(slot, p.text || effectiveCc?.placeholderText || "", term);
        target.appendChild(slot);
      }
    } else if (effectiveCcKey) {
      const slot = document.createElement("span");
      slot.dataset.ccTextKey = effectiveCcKey;
      if (effectiveCc?.placeholderText) slot.dataset.ccPlaceholder = effectiveCc.placeholderText;
      appendHighlightedText(slot, p.text || effectiveCc?.placeholderText || "", term);
      target.appendChild(slot);
    } else {
      appendHighlightedText(target, p.text || p.contentControl?.placeholderText || "", term);
    }

    return el;
  }

  function createContentControlWrapper(cc) {
    const wrap = document.createElement("span");
    wrap.className = "cc-wrap";
    const label = (cc.alias || cc.tag || "").trim();
    if (label) {
      wrap.dataset.ccKey = label.toLowerCase();
      const tag = document.createElement("span");
      tag.className = "cc-label";
      tag.textContent = label;
      wrap.appendChild(tag);
    }
    return wrap;
  }

  function openImageLightbox(src, caption) {
    lightboxImg.src = src;
    lightboxImg.alt = caption || "Изображение";
    lightboxCaption.textContent = caption || "Просмотр изображения";
    imgLightbox.classList.remove("hidden");
  }

  function closeImageLightbox() {
    imgLightbox.classList.add("hidden");
    lightboxImg.src = "";
  }

  function resolveFieldText(fieldCode, pageCtx) {
    if (!fieldCode) return "";
    const code = fieldCode.trim().toUpperCase();
    if (code.includes("NUMPAGES")) {
      return pageCtx ? String(pageCtx.totalPages) : "1";
    }
    if (code.includes("PAGE")) {
      return pageCtx ? formatPageNumber(pageCtx.pageNumber, pageCtx.pageSetup) : "1";
    }
    return "";
  }

  function appendImageElement(parent, imageDto) {
    const img = document.createElement("img");
    img.className = "doc-img";
    const dataUrl = `data:${imageDto.contentType || "image/png"};base64,${imageDto.base64Data}`;
    img.src = dataUrl;
    const altName = imageDto.name || "Встроенное изображение";
    img.alt = altName;
    img.title = `${altName} (нажмите, чтобы увеличить)`;
    if (imageDto.widthPt) {
      img.style.width = `${Math.min(imageDto.widthPt, 500)}pt`;
    }
    img.addEventListener("click", () => openImageLightbox(dataUrl, altName));
    parent.appendChild(img);
  }

  function applyRunStyleToSpan(span, run) {
    if (run.bold === true) span.style.fontWeight = "700";
    else if (run.bold === false) span.style.fontWeight = "400";
    if (run.italic === true) span.style.fontStyle = "italic";
    else if (run.italic === false) span.style.fontStyle = "normal";
    if (run.underline) span.style.textDecoration = "underline";
    if (run.allCaps) span.style.textTransform = "uppercase";
    if (run.fontName) span.style.fontFamily = `"${run.fontName}", serif`;
    if (typeof run.fontSize === "number" && run.fontSize > 0) {
      span.style.fontSize = `${Math.max(8, Math.min(26, run.fontSize))}pt`;
    }
    if (run.colorHex && /^[0-9a-fA-F]{6}$/.test(run.colorHex)) {
      span.style.color = `#${run.colorHex}`;
    }
  }

  // Offline LaTeX/OMML Mathematical Formula Renderer (zero external CDN required)
  const LATEX_SYMBOLS = {
    alpha: "α", beta: "β", gamma: "γ", delta: "δ", Delta: "Δ",
    epsilon: "ε", varepsilon: "ε", theta: "θ", lambda: "λ", mu: "μ",
    pi: "π", sigma: "σ", Sigma: "Σ", phi: "φ", omega: "ω", Omega: "Ω",
    infty: "∞", pm: "±", mp: "∓", cdot: "·", times: "×", div: "÷",
    le: "≤", leq: "≤", ge: "≥", geq: "≥", ne: "≠", neq: "≠",
    approx: "≈", equiv: "≡", in: "∈", notin: "∉", subset: "⊂",
    to: "→", rightarrow: "→", leftarrow: "←", Leftrightarrow: "⇔",
    partial: "∂", nabla: "∇", forall: "∀", exists: "∃",
    "{": "{", "}": "}", "|": "|", ",": "\u2009", ";": "\u2004", " ": "\u00A0"
  };

  const LATEX_OPERATORS = new Set([
    "max", "min", "log", "ln", "lg", "sin", "cos", "tan", "tg", "ctg",
    "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "exp", "lim", "abs", "det", "mod"
  ]);

  const LATEX_BIGOPS = { sum: "∑", prod: "∏", int: "∫", oint: "∮" };

  function renderMathFormulaElement(run, editable = false, parentPara = null) {
    const isDisplay = Boolean(run.mathDisplay);
    const wrap = document.createElement("span");
    wrap.className = "math-expr " + (isDisplay ? "math-display" : "math-inline");
    wrap.title = editable
      ? `LaTeX: ${run.mathLatex} (кликните для редактирования формулы)`
      : `Формула (LaTeX): ${run.mathLatex}`;

    const nodes = parseLatexExpr(run.mathLatex || run.text || "");
    wrap.appendChild(nodes);

    if (editable) {
      wrap.style.cursor = "pointer";
      wrap.classList.add("editable-text");
      wrap.addEventListener("click", (e) => {
        e.stopPropagation();
        const edited = window.prompt("Изменить формулу (LaTeX):", run.mathLatex || "");
        if (edited === null || !edited.trim()) return;
        run.mathLatex = edited.trim();
        run.text = edited.trim();
        if (parentPara && (!parentPara.runs || parentPara.runs.length === 1)) {
          parentPara.text = edited.trim();
        }
        markDirty();
        renderSelectedItem();
      });
    }

    return wrap;
  }

  function parseLatexExpr(src, depth = 0) {
    const text = String(src || "");
    if (depth >= MAX_LATEX_DEPTH) {
      return document.createTextNode(text);
    }
    const parser = { s: text, i: 0 };
    return parseLatexSequence(parser, null, depth);
  }

  function skipWs(p) {
    while (p.i < p.s.length && /\s/.test(p.s[p.i])) p.i++;
  }

  function readBracedOrAtom(p, depth = 0) {
    skipWs(p);
    if (p.i >= p.s.length) return document.createDocumentFragment();
    if (p.s[p.i] === "{") {
      p.i++;
      const frag = parseLatexSequence(p, "}", depth + 1);
      if (p.s[p.i] === "}") p.i++;
      return frag;
    }
    return parseSingleAtom(p, depth + 1);
  }

  function readRawBraced(p) {
    skipWs(p);
    if (p.s[p.i] !== "{") return "";
    p.i++;
    let depth = 1;
    const start = p.i;
    while (p.i < p.s.length && depth > 0) {
      if (p.s[p.i] === "{") depth++;
      else if (p.s[p.i] === "}") depth--;
      p.i++;
    }
    return p.s.slice(start, p.i - 1);
  }

  function readCommandName(p) {
    p.i++; // skip '\'
    if (p.i >= p.s.length) return "";
    if (!/[a-zA-Z]/.test(p.s[p.i])) {
      return p.s[p.i++];
    }
    const start = p.i;
    while (p.i < p.s.length && /[a-zA-Z]/.test(p.s[p.i])) p.i++;
    return p.s.slice(start, p.i);
  }

  function parseSingleAtom(p, depth = 0) {
    skipWs(p);
    if (p.i >= p.s.length) return document.createDocumentFragment();

    if (depth >= MAX_LATEX_DEPTH) {
      return document.createTextNode(p.s[p.i++] || "");
    }

    const ch = p.s[p.i];
    if (ch === "{") {
      p.i++;
      const frag = parseLatexSequence(p, "}", depth + 1);
      if (p.s[p.i] === "}") p.i++;
      return frag;
    }

    if (ch === "\\") {
      const cmd = readCommandName(p);

      if (cmd === "frac") {
        const num = readBracedOrAtom(p, depth + 1);
        const den = readBracedOrAtom(p, depth + 1);
        const frac = document.createElement("span");
        frac.className = "m-frac";
        const numEl = document.createElement("span");
        numEl.className = "m-num";
        numEl.appendChild(num);
        const denEl = document.createElement("span");
        denEl.className = "m-den";
        denEl.appendChild(den);
        frac.appendChild(numEl);
        frac.appendChild(denEl);
        return frac;
      }

      if (cmd === "sqrt") {
        skipWs(p);
        let degFrag = null;
        if (p.s[p.i] === "[") {
          p.i++;
          degFrag = parseLatexSequence(p, "]", depth + 1);
          if (p.s[p.i] === "]") p.i++;
        }
        const body = readBracedOrAtom(p, depth + 1);
        const sq = document.createElement("span");
        sq.className = "m-sqrt";
        if (degFrag) {
          const degEl = document.createElement("span");
          degEl.className = "m-sqrt-deg";
          degEl.appendChild(degFrag);
          sq.appendChild(degEl);
        }
        const rad = document.createElement("span");
        rad.className = "m-sqrt-rad";
        rad.textContent = "√";
        const bodyEl = document.createElement("span");
        bodyEl.className = "m-sqrt-body";
        bodyEl.appendChild(body);
        sq.appendChild(rad);
        sq.appendChild(bodyEl);
        return sq;
      }

      if (cmd === "left") {
        skipWs(p);
        let leftDelim = p.s[p.i++] || "(";
        if (leftDelim === "\\" && p.i < p.s.length) leftDelim = p.s[p.i++];
        const inner = parseLatexSequence(p, "\\right", depth + 1);
        let rightDelim = ")";
        if (p.s.startsWith("\\right", p.i)) {
          p.i += 6;
          skipWs(p);
          rightDelim = p.s[p.i++] || ")";
          if (rightDelim === "\\" && p.i < p.s.length) rightDelim = p.s[p.i++];
        }
        const wrap = document.createElement("span");
        wrap.className = "m-delim-wrap";
        if (leftDelim !== ".") wrap.appendChild(makeDelimEl(leftDelim));
        wrap.appendChild(inner);
        if (rightDelim !== ".") wrap.appendChild(makeDelimEl(rightDelim));
        return wrap;
      }

      if (cmd === "overline" || cmd === "bar") {
        const body = readBracedOrAtom(p, depth + 1);
        const span = document.createElement("span");
        span.className = "m-overline";
        span.appendChild(body);
        return span;
      }

      if (cmd === "vec" || cmd === "hat" || cmd === "tilde") {
        const body = readBracedOrAtom(p, depth + 1);
        const span = document.createElement("span");
        span.appendChild(body);
        span.appendChild(document.createTextNode(cmd === "vec" ? "\u20D7" : cmd === "hat" ? "\u0302" : "\u0303"));
        return span;
      }

      if (cmd === "operatorname" || cmd === "text" || cmd === "mathrm") {
        const txt = readRawBraced(p);
        const span = document.createElement("span");
        span.className = "m-op";
        span.textContent = txt;
        return span;
      }

      if (cmd === "begin") {
        const env = readRawBraced(p);
        const endToken = `\\end{${env}}`;
        const endIdx = p.s.indexOf(endToken, p.i);
        const rawInner = endIdx >= 0 ? p.s.slice(p.i, endIdx) : p.s.slice(p.i);
        p.i = endIdx >= 0 ? endIdx + endToken.length : p.s.length;

        const rowParts = rawInner.split("\\\\").map(r => r.split("&"));
        const maxCols = Math.max(1, ...rowParts.map(r => r.length));
        const wrap = document.createElement("span");
        wrap.className = "m-delim-wrap";
        wrap.appendChild(makeDelimEl("("));
        const grid = document.createElement("span");
        grid.className = "m-matrix";
        grid.style.gridTemplateColumns = `repeat(${maxCols}, auto)`;
        for (const r of rowParts) {
          for (let c = 0; c < maxCols; c++) {
            const cell = document.createElement("span");
            cell.appendChild(parseLatexExpr((r[c] || "").trim(), depth + 1));
            grid.appendChild(cell);
          }
        }
        wrap.appendChild(grid);
        wrap.appendChild(makeDelimEl(")"));
        return wrap;
      }

      if (LATEX_BIGOPS[cmd]) {
        const span = document.createElement("span");
        span.className = "m-bigop";
        span.textContent = LATEX_BIGOPS[cmd];
        return span;
      }

      if (LATEX_OPERATORS.has(cmd)) {
        const span = document.createElement("span");
        span.className = "m-op";
        span.textContent = cmd;
        return span;
      }

      if (Object.prototype.hasOwnProperty.call(LATEX_SYMBOLS, cmd)) {
        return document.createTextNode(LATEX_SYMBOLS[cmd]);
      }

      const fallback = document.createElement("span");
      fallback.className = "m-op";
      fallback.textContent = cmd;
      return fallback;
    }

    p.i++;
    if (/[a-zA-Z]/.test(ch)) {
      // Group consecutive multi-letter identifiers like "num" or "abs" cleanly
      let word = ch;
      while (p.i < p.s.length && /[a-zA-Z]/.test(p.s[p.i])) {
        word += p.s[p.i++];
      }
      const span = document.createElement("span");
      span.className = LATEX_OPERATORS.has(word.toLowerCase()) ? "m-op" : "m-var";
      span.textContent = word;
      return span;
    }

    if (ch === "-") return document.createTextNode(" − ");
    if (ch === "+") return document.createTextNode(" + ");
    if (ch === "=") return document.createTextNode(" = ");
    if (ch === ",") return document.createTextNode(", ");
    return document.createTextNode(ch);
  }

  function makeDelimEl(sym) {
    if (sym === "|") {
      const bar = document.createElement("span");
      bar.className = "m-delim-bar";
      return bar;
    }
    const d = document.createElement("span");
    d.className = "m-delim";
    d.textContent = sym;
    return d;
  }

  function consumeLatexPlainUntilStop(p, stopToken) {
    const start = p.i;
    if (!stopToken) {
      p.i = p.s.length;
      return document.createTextNode(p.s.slice(start));
    }

    if (stopToken === "}") {
      let balance = 1;
      while (p.i < p.s.length) {
        const c = p.s[p.i];
        if (c === "\\" && p.i + 1 < p.s.length) {
          p.i += 2;
          continue;
        }
        if (c === "{") balance++;
        else if (c === "}") {
          balance--;
          if (balance === 0) break;
        }
        p.i++;
      }
      return document.createTextNode(p.s.slice(start, p.i));
    }

    if (stopToken === "\\right") {
      let balance = 1;
      while (p.i < p.s.length) {
        if (p.s.startsWith("\\left", p.i)) {
          balance++;
          p.i += 5;
          continue;
        }
        if (p.s.startsWith("\\right", p.i)) {
          balance--;
          if (balance === 0) break;
          p.i += 6;
          continue;
        }
        p.i++;
      }
      return document.createTextNode(p.s.slice(start, p.i));
    }

    while (p.i < p.s.length) {
      if (stopToken.length === 1 && p.s[p.i] === stopToken) break;
      if (stopToken.length > 1 && p.s.startsWith(stopToken, p.i)) break;
      p.i++;
    }
    return document.createTextNode(p.s.slice(start, p.i));
  }

  function parseLatexSequence(p, stopToken, depth = 0) {
    if (depth >= MAX_LATEX_DEPTH) {
      return consumeLatexPlainUntilStop(p, stopToken);
    }

    const frag = document.createDocumentFragment();
    while (p.i < p.s.length) {
      skipWs(p);
      if (p.i >= p.s.length) break;
      if (stopToken) {
        if (stopToken.length === 1 && p.s[p.i] === stopToken) break;
        if (stopToken.length > 1 && p.s.startsWith(stopToken, p.i)) break;
      }

      const beforeIdx = p.i;
      const atom = parseSingleAtom(p, depth);
      frag.appendChild(atom);

      // Attach trailing subscript/superscript (_ and ^)
      let subFrag = null;
      let supFrag = null;
      while (p.i < p.s.length) {
        skipWs(p);
        if (p.s[p.i] === "_" && !subFrag) {
          p.i++;
          subFrag = readBracedOrAtom(p, depth + 1);
        } else if (p.s[p.i] === "^" && !supFrag) {
          p.i++;
          supFrag = readBracedOrAtom(p, depth + 1);
        } else {
          break;
        }
      }

      if (subFrag && supFrag) {
        const stack = document.createElement("span");
        stack.className = "m-subsup";
        const supEl = document.createElement("span");
        supEl.appendChild(supFrag);
        const subEl = document.createElement("span");
        subEl.appendChild(subFrag);
        stack.appendChild(supEl);
        stack.appendChild(subEl);
        frag.appendChild(stack);
      } else if (subFrag) {
        const sub = document.createElement("sub");
        sub.appendChild(subFrag);
        frag.appendChild(sub);
      } else if (supFrag) {
        const sup = document.createElement("sup");
        sup.appendChild(supFrag);
        frag.appendChild(sup);
      }

      if (p.i === beforeIdx) {
        p.i++;
      }
    }
    return frag;
  }

  function appendRun(parent, run, searchTerm, pageCtx = null) {
    if (run.image && run.image.base64Data) {
      appendImageElement(parent, run.image);
    }

    if (run.mathLatex) {
      parent.appendChild(renderMathFormulaElement(run, false, null));
      return null;
    }

    let text = run.text || "";
    if (!text && run.fieldCode) {
      text = resolveFieldText(run.fieldCode, pageCtx);
    }
    if (!text) return null;

    const span = document.createElement("span");
    appendHighlightedText(span, text, searchTerm);
    applyRunStyleToSpan(span, run);
    parent.appendChild(span);
    return span;
  }

  function appendHighlightedText(parent, text, term) {
    if (!text) return;
    if (!term) {
      parent.appendChild(document.createTextNode(text));
      return;
    }

    const lowerText = text.toLowerCase();
    const lowerTerm = term.toLowerCase();
    let cursor = 0;
    let idx = lowerText.indexOf(lowerTerm, cursor);

    if (idx < 0) {
      parent.appendChild(document.createTextNode(text));
      return;
    }

    while (idx >= 0) {
      if (idx > cursor) {
        parent.appendChild(document.createTextNode(text.slice(cursor, idx)));
      }
      const mark = document.createElement("mark");
      mark.className = "search-hl";
      mark.textContent = text.slice(idx, idx + term.length);
      parent.appendChild(mark);
      cursor = idx + term.length;
      idx = lowerText.indexOf(lowerTerm, cursor);
    }

    if (cursor < text.length) {
      parent.appendChild(document.createTextNode(text.slice(cursor)));
    }
  }

  function renderTable(tableDto, pageCtx = null) {
    const wrap = document.createElement("div");
    wrap.className = "doc-table-wrap";

    const table = document.createElement("table");
    table.className = "doc-table";

    const allNoneBorders = tableDto.borders &&
      ["top", "bottom", "left", "right", "insideH", "insideV"].every(
        k => !tableDto.borders[k] || tableDto.borders[k].style === "none"
      );
    if (allNoneBorders) table.classList.add("borderless");

    const tbody = document.createElement("tbody");
    const term = state.search.trim();

    if (Array.isArray(tableDto.structuredRows) && tableDto.structuredRows.length > 0) {
      tableDto.structuredRows.forEach((row, rIdx) => {
        const tr = document.createElement("tr");
        for (const cell of row.cells || []) {
          const td = document.createElement(row.isHeader ? "th" : "td");
          if (cell.colSpan && cell.colSpan > 1) td.colSpan = cell.colSpan;
          if (cell.rowSpan && cell.rowSpan > 1) td.rowSpan = cell.rowSpan;
          if (cell.verticalAlignment) {
            const vMap = { Top: "top", Center: "middle", Bottom: "bottom" };
            if (vMap[cell.verticalAlignment]) td.style.verticalAlign = vMap[cell.verticalAlignment];
          }
          if (cell.shadingHex && /^[0-9a-fA-F]{6}$/.test(cell.shadingHex)) {
            td.style.backgroundColor = `#${cell.shadingHex}`;
          }
          applyCellBorders(td, cell.borders);

          const cellContainer = cell.contentControl ? createContentControlWrapper(cell.contentControl) : td;
          if (cell.contentControl) {
            cellContainer.style.display = "block";
            td.appendChild(cellContainer);
          }

          const cellCcKey = cell.contentControl ? (cell.contentControl.alias || cell.contentControl.tag || "") : "";
          for (const p of cell.paragraphs || []) {
            const pCcKey = p.contentControl ? (p.contentControl.alias || p.contentControl.tag || "") : "";
            const inheritedCc = (!p.contentControl || (cellCcKey && pCcKey === cellCcKey)) ? cell.contentControl : null;
            if (state.isEditing) {
              const savedCc = p.contentControl;
              if (cellCcKey && pCcKey === cellCcKey) p.contentControl = null;
              cellContainer.appendChild(renderParagraph(p, pageCtx, { allowEdit: true, inheritedCc }));
              if (cellCcKey && pCcKey === cellCcKey) p.contentControl = savedCc;
            } else {
              const paraToRender = (cellCcKey && pCcKey === cellCcKey)
                ? Object.assign({}, p, { contentControl: null })
                : p;
              cellContainer.appendChild(renderParagraph(paraToRender, pageCtx, { inheritedCc }));
            }
          }
          tr.appendChild(td);
        }

        if (state.isEditing && tableDto.structuredRows.length > 1) {
          tr.appendChild(createTableDeleteRowCell(() => {
            tableDto.structuredRows.splice(rIdx, 1);
            markDirty();
            renderSelectedItem();
          }));
        }

        tbody.appendChild(tr);
      });
    } else if (Array.isArray(tableDto.rows)) {
      tableDto.rows.forEach((row, rIdx) => {
        const tr = document.createElement("tr");
        const isHeader = rIdx === 0 && tableDto.hasHeaderRow !== false;
        row.forEach((cellText, cIdx) => {
          const cell = document.createElement(isHeader ? "th" : "td");
          if (state.isEditing) {
            cell.textContent = cellText;
            attachInlineTextEditor(cell, cellText, (val) => {
              tableDto.rows[rIdx][cIdx] = val;
            });
          } else {
            appendHighlightedText(cell, cellText, term);
          }
          tr.appendChild(cell);
        });

        if (state.isEditing && tableDto.rows.length > 1) {
          tr.appendChild(createTableDeleteRowCell(() => {
            tableDto.rows.splice(rIdx, 1);
            markDirty();
            renderSelectedItem();
          }));
        }

        tbody.appendChild(tr);
      });
    }

    table.appendChild(tbody);
    wrap.appendChild(table);

    if (state.isEditing) {
      const editBar = document.createElement("div");
      editBar.className = "tbl-edit-bar";
      const addRowBtn = document.createElement("button");
      addRowBtn.type = "button";
      addRowBtn.className = "tool-btn";
      addRowBtn.textContent = "+ Добавить строку";
      addRowBtn.addEventListener("click", () => addRowToTable(tableDto));
      editBar.appendChild(addRowBtn);
      wrap.appendChild(editBar);
    }

    return wrap;
  }

  function createTableDeleteRowCell(onDelete) {
    const td = document.createElement("td");
    td.className = "tbl-row-ctrl-cell";
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "tbl-row-del-btn";
    btn.title = "Удалить строку таблицы";
    btn.textContent = "×";
    btn.addEventListener("click", onDelete);
    td.appendChild(btn);
    return td;
  }

  function addRowToTable(tableDto) {
    if (Array.isArray(tableDto.structuredRows) && tableDto.structuredRows.length > 0) {
      const templateRow = tableDto.structuredRows[tableDto.structuredRows.length - 1];
      const newCells = (templateRow.cells || []).map(c => ({
        colSpan: c.colSpan || 1,
        rowSpan: 1,
        widthPt: c.widthPt || null,
        verticalAlignment: c.verticalAlignment || null,
        borders: c.borders ? deepClone(c.borders) : null,
        paragraphs: [{ style: "Normal", text: "" }]
      }));
      tableDto.structuredRows.push({ cells: newCells });
    } else {
      tableDto.rows = tableDto.rows || [];
      const colCount = tableDto.rows.length > 0 ? Math.max(1, tableDto.rows[0].length) : 2;
      tableDto.rows.push(new Array(colCount).fill(""));
    }
    markDirty();
    renderSelectedItem();
  }

  function applyCellBorders(td, borders) {
    if (!borders) return;
    const sides = [
      ["top", "borderTop"],
      ["bottom", "borderBottom"],
      ["left", "borderLeft"],
      ["right", "borderRight"]
    ];
    for (const [key, cssProp] of sides) {
      const b = borders[key];
      if (!b) continue;
      if (b.style === "none") {
        td.style[cssProp] = "none";
      } else {
        const width = Math.max(1, Math.round(b.sizePt || 1));
        const color = b.colorHex && /^[0-9a-fA-F]{6}$/.test(b.colorHex) ? `#${b.colorHex}` : "#1e293b";
        td.style[cssProp] = `${width}px solid ${color}`;
      }
    }
  }

  function renderToc(toc) {
    const box = document.createElement("div");
    box.className = "doc-toc";
    const title = document.createElement("div");
    title.className = "doc-toc-title";
    title.textContent = `Оглавление (уровни ${toc.upperHeadingLevel || 1}–${toc.lowerHeadingLevel || 3})`;
    box.appendChild(title);

    if (Array.isArray(toc.sampleEntries) && toc.sampleEntries.length > 0) {
      const ul = document.createElement("ul");
      const term = state.search.trim();
      for (const entry of toc.sampleEntries) {
        const li = document.createElement("li");
        appendHighlightedText(li, entry, term);
        ul.appendChild(li);
      }
      box.appendChild(ul);
    }
    return box;
  }

  // Right Inspector Panel
  function renderInspector(item, outline, stats) {
    const isTemplate = state.mode === "templates";
    const meta = item.metadata || {};
    const settings = item.settings || {};

    const titleVal = item.name || item.title || item.id;
    const descVal = item.description || meta.description || "";
    inspTitle.textContent = titleVal;
    inspDesc.textContent = descVal;

    if (state.isEditing) {
      editTitleInput.value = titleVal;
      editDescInput.value = descVal;
    }

    // Template-only actions & category selector
    inspCategoryRow.classList.toggle("hidden", !isTemplate);
    createDocFromTplBtn.classList.toggle("hidden", !isTemplate);
    batchGenerateBtn.classList.toggle("hidden", !isTemplate);
    deleteItemBtn.textContent = isTemplate ? "Удалить шаблон" : "Удалить документ";
    if (isTemplate) {
      inspCategorySelect.value = item.categoryId ? String(item.categoryId) : "";
    }

    const rows = [
      ["Таблица БД", isTemplate ? "Templates" : "Documents"],
      ["Код (ID)", item.id],
      ["Версия", `v${meta.version || 1}`],
      ["Автор", meta.author || "—"],
      ["Создан", formatDate(item.createdAt || meta.createdAt) || "—"]
    ];
    if (item.updatedAt) rows.push(["Обновлён", formatDate(item.updatedAt)]);
    if (meta.templateSource) rows.push(["Источник", `${meta.templateSource} (в БД только JSON)`]);
    rows.push(["Шрифт", `${settings.font || "Times New Roman"}, ${settings.fontSize || 12} pt`]);
    if (settings.pageSetup) {
      const orient = settings.pageSetup.orientation === "Landscape" ? "Альбомная" : "Книжная";
      rows.push(["Страница", `${orient}, поля ${formatMargins(settings.pageSetup)}`]);
    }
    renderKvList(inspMetaList, rows);

    // Content Controls live form
    renderContentControlsForm(item);

    // Outline
    if (outline.length > 0) {
      inspOutlineList.innerHTML = "";
      for (const h of outline) {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = `outline-link lvl-${h.level}`;
        btn.textContent = h.text;
        btn.addEventListener("click", () => {
          state.viewMode = "visual";
          applyViewMode();
          const target = document.getElementById(h.id);
          if (target) target.scrollIntoView({ behavior: "smooth", block: "center" });
        });
        inspOutlineList.appendChild(btn);
      }
      inspOutlineSection.classList.remove("hidden");
    } else {
      inspOutlineSection.classList.add("hidden");
    }

    // GOST Partitions
    const partitions = settings.structureConfig?.partitions;
    if (Array.isArray(partitions) && partitions.length > 0) {
      inspPartitionsList.innerHTML = "";
      for (const p of partitions) {
        const li = document.createElement("li");
        li.className = "partition-item";
        const name = document.createElement("span");
        name.textContent = p.name;
        li.appendChild(name);
        if (p.isRequired) {
          const req = document.createElement("span");
          req.className = "partition-req";
          req.textContent = "обяз.";
          li.appendChild(req);
        }
        inspPartitionsList.appendChild(li);
      }
      inspPartitionsSection.classList.remove("hidden");
    } else {
      inspPartitionsSection.classList.add("hidden");
    }

    // Headers & Footers summary
    const hf = settings.headersFooters;
    const hfEntries = hf ? [
      ["Верхний (1-я стр.)", hf.firstPageHeader],
      ["Верхний колонтитул", hf.header],
      ["Нижний (1-я стр.)", hf.firstPageFooter],
      ["Нижний колонтитул", hf.footer]
    ].filter(([, v]) => Boolean(v)) : [];

    if (hfEntries.length > 0) {
      inspHfList.innerHTML = "";
      for (const [label, part] of hfEntries) {
        const card = document.createElement("div");
        card.className = "hf-entry";
        const t = document.createElement("div");
        t.className = "hf-entry-title";
        t.textContent = label + (part.showPageNumber ? " · нумерация" : "");
        const txt = document.createElement("div");
        txt.className = "hf-entry-text";
        txt.textContent = extractPlainTextFromBlocks(part.blocks) || (part.showPageNumber ? "[Номер страницы]" : "—");
        card.appendChild(t);
        card.appendChild(txt);
        inspHfList.appendChild(card);
      }
      inspHfSection.classList.remove("hidden");
    } else {
      inspHfSection.classList.add("hidden");
    }

    // Stats
    const prettySizeKb = (new Blob([JSON.stringify(item, null, 2)]).size / 1024).toFixed(1);
    const statRows = [
      ["Страниц", String(stats.pages)],
      ["Абзацев", String(stats.paragraphs)],
      ["Таблиц", String(stats.tables)],
      ["Изображений", String(stats.images || 0)]
    ];
    if (stats.blocks > 0) statRows.push(["Блоков JSON", String(stats.blocks)]);
    if (stats.contentControls > 0) statRows.push(["Полей шаблона", String(stats.contentControls)]);
    statRows.push(["Размер JSON", `${prettySizeKb} КБ`]);
    renderKvList(inspStatsList, statRows);
  }

  // Versions & Comments tab
  async function loadHistoryAndComments(id, signal = null) {
    state.versions = [];
    state.comments = [];

    const fetchOpts = signal ? { signal } : {};
    try {
      const promises = [apiFetch(`/api/management/comments/${encodeURIComponent(id)}`, fetchOpts)];
      if (state.mode === "documents") {
        promises.push(apiFetch(`/api/management/versions/${encodeURIComponent(id)}`, fetchOpts));
      }

      const responses = await Promise.all(promises);
      if (signal?.aborted || state.selectedId !== id) return;

      if (responses[0]?.ok) {
        const c = await responses[0].json();
        if (signal?.aborted || state.selectedId !== id) return;
        state.comments = Array.isArray(c) ? c : [];
      }
      if (responses[1]?.ok) {
        const v = await responses[1].json();
        if (signal?.aborted || state.selectedId !== id) return;
        state.versions = Array.isArray(v) ? v : [];
      }
    } catch (err) {
      if (err?.name === "AbortError" || signal?.aborted) return;
      // ignore fetch errors
    }

    if (signal?.aborted || state.selectedId !== id) return;
    inspCommentsCount.textContent = String(state.comments.length);
    renderVersionsList();
    renderCommentsList();
  }

  function renderVersionsList() {
    versionsList.innerHTML = "";
    if (state.mode !== "documents") {
      const note = document.createElement("div");
      note.className = "insp-hint";
      note.textContent = "История версий ведётся для документов. Нажмите «Создать документ» на вкладке «Паспорт», чтобы работать с версиями.";
      versionsList.appendChild(note);
      return;
    }

    if (!state.versions.length) {
      const empty = document.createElement("div");
      empty.className = "insp-hint";
      empty.textContent = "Версий пока нет.";
      versionsList.appendChild(empty);
      return;
    }

    const currentVer = state.selectedItem?.metadata?.version || state.versions[0]?.versionNumber;
    const sortedAsc = [...state.versions]
      .map(x => x.versionNumber)
      .sort((a, b) => a - b);

    if (sortedAsc.length >= 2) {
      const compareBar = document.createElement("div");
      compareBar.className = "version-compare-bar";

      const barTitle = document.createElement("div");
      barTitle.className = "version-compare-title";
      barTitle.textContent = "Сравнение версий (Diff)";
      compareBar.appendChild(barTitle);

      const controls = document.createElement("div");
      controls.className = "version-compare-controls";

      const fromSel = document.createElement("select");
      fromSel.className = "select-control";
      fromSel.setAttribute("aria-label", "Базовая версия");

      const toSel = document.createElement("select");
      toSel.className = "select-control";
      toSel.setAttribute("aria-label", "Целевая версия");

      for (const verNum of sortedAsc) {
        const opt1 = document.createElement("option");
        opt1.value = String(verNum);
        opt1.textContent = `v${verNum}`;
        fromSel.appendChild(opt1);

        const opt2 = document.createElement("option");
        opt2.value = String(verNum);
        opt2.textContent = `v${verNum}`;
        toSel.appendChild(opt2);
      }

      fromSel.value = String(sortedAsc[sortedAsc.length - 2]);
      toSel.value = String(sortedAsc[sortedAsc.length - 1]);

      const arrow = document.createElement("span");
      arrow.className = "diff-arrow";
      arrow.textContent = "→";

      const cmpBtn = document.createElement("button");
      cmpBtn.type = "button";
      cmpBtn.className = "btn btn-secondary btn-sm";
      cmpBtn.textContent = "Сравнить";
      cmpBtn.addEventListener("click", () => {
        openDiffModal(Number(fromSel.value), Number(toSel.value));
      });

      controls.appendChild(fromSel);
      controls.appendChild(arrow);
      controls.appendChild(toSel);
      controls.appendChild(cmpBtn);
      compareBar.appendChild(controls);
      versionsList.appendChild(compareBar);
    }

    for (const v of state.versions) {
      const card = document.createElement("div");
      card.className = "version-card";

      const top = document.createElement("div");
      top.className = "vc-top";
      const badge = document.createElement("span");
      badge.className = "vc-badge";
      badge.textContent = `v${v.versionNumber}` + (v.versionNumber === currentVer ? " · текущая" : "");
      const dt = document.createElement("span");
      dt.className = "vc-date";
      dt.textContent = formatDate(v.createdAt);
      top.appendChild(badge);
      top.appendChild(dt);

      const author = document.createElement("div");
      author.className = "vc-author";
      author.textContent = `${v.title || "Без названия"} · ${v.author || "—"}`;

      const notes = document.createElement("div");
      notes.className = "vc-text";
      notes.textContent = v.changeNotes || "Сохранение версии";

      card.appendChild(top);
      card.appendChild(author);
      card.appendChild(notes);

      const prevVer = sortedAsc.filter(num => num < v.versionNumber).pop();
      const hasActions = prevVer !== undefined || v.versionNumber !== currentVer;
      if (hasActions) {
        const actionsRow = document.createElement("div");
        actionsRow.className = "vc-actions";

        if (prevVer !== undefined) {
          const diffBtn = document.createElement("button");
          diffBtn.type = "button";
          diffBtn.className = "tool-btn";
          diffBtn.textContent = `Сравнить с v${prevVer}`;
          diffBtn.addEventListener("click", () => openDiffModal(prevVer, v.versionNumber));
          actionsRow.appendChild(diffBtn);
        }

        if (v.versionNumber !== currentVer) {
          const restoreBtn = document.createElement("button");
          restoreBtn.type = "button";
          restoreBtn.className = "tool-btn";
          restoreBtn.textContent = `Восстановить v${v.versionNumber}`;
          restoreBtn.addEventListener("click", () => restoreDocumentVersion(v.versionNumber));
          actionsRow.appendChild(restoreBtn);
        }

        card.appendChild(actionsRow);
      }

      versionsList.appendChild(card);
    }
  }

  async function restoreDocumentVersion(versionNumber) {
    if (!state.selectedItem || state.mode !== "documents") return;
    if (!window.confirm(`Восстановить содержимое документа из версии v${versionNumber}? Текущая версия останется в истории.`)) {
      return;
    }

    try {
      const resp = await apiFetch(
        `/api/documents/${encodeURIComponent(state.selectedItem.id)}/versions/${versionNumber}/restore`,
        { method: "POST" }
      );
      const text = await resp.text();
      let payload = null;
      try { payload = text ? JSON.parse(text) : null; } catch { /* non-json */ }

      if (!resp.ok) {
        throw new Error(payload?.error || `HTTP ${resp.status}`);
      }

      state.selectedItem = payload;
      exitEditModeState();

      const idx = state.items.findIndex(x => x.id === state.selectedItem.id);
      if (idx >= 0) {
        state.items[idx] = Object.assign({}, state.items[idx], {
          title: state.selectedItem.title,
          version: state.selectedItem.metadata?.version || state.items[idx].version,
          updatedAt: new Date().toISOString()
        });
      }

      renderList();
      renderSelectedItem();
      await loadHistoryAndComments(state.selectedItem.id);
      showToast(`Документ восстановлен из v${versionNumber} (теперь v${state.selectedItem.metadata?.version}).`);
    } catch (err) {
      if (err.message !== "Unauthorized") {
        showToast(`Не удалось восстановить версию: ${err.message}`, true);
      }
    }
  }

  function renderCommentsList() {
    commentsList.innerHTML = "";
    if (!state.comments.length) {
      const empty = document.createElement("div");
      empty.className = "insp-hint";
      empty.textContent = "Комментариев и замечаний пока нет.";
      commentsList.appendChild(empty);
      return;
    }

    for (const c of state.comments) {
      const card = document.createElement("div");
      card.className = "comment-card" + (c.resolved ? " resolved" : "");

      const top = document.createElement("div");
      top.className = "vc-top";
      const author = document.createElement("span");
      author.className = "vc-author";
      author.textContent = c.author || "Пользователь";
      const dt = document.createElement("span");
      dt.className = "vc-date";
      dt.textContent = formatDate(c.createdAt);
      top.appendChild(author);
      top.appendChild(dt);

      const txt = document.createElement("div");
      txt.className = "vc-text";
      txt.textContent = c.comment;

      const actions = document.createElement("div");
      actions.className = "vc-actions";
      const tag = document.createElement("span");
      tag.className = "status-tag " + (c.resolved ? "done" : "open");
      tag.textContent = c.resolved ? "Решено" : "Открыто";

      const toggleBtn = document.createElement("button");
      toggleBtn.type = "button";
      toggleBtn.className = "tool-btn";
      toggleBtn.textContent = c.resolved ? "Открыть снова" : "Отметить решённым";
      toggleBtn.addEventListener("click", () => toggleCommentResolved(c.id, !c.resolved));

      actions.appendChild(tag);
      actions.appendChild(toggleBtn);

      card.appendChild(top);
      card.appendChild(txt);
      card.appendChild(actions);
      commentsList.appendChild(card);
    }
  }

  async function toggleCommentResolved(commentId, resolved) {
    try {
      const resp = await apiFetch(`/api/management/comments/${commentId}/resolve`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ resolved })
      });
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      await loadHistoryAndComments(state.selectedItem.id);
      showToast(resolved ? "Замечание отмечено как решённое." : "Замечание открыто повторно.");
    } catch (err) {
      if (err.message !== "Unauthorized") {
        showToast(`Ошибка обновления комментария: ${err.message}`, true);
      }
    }
  }

  function isNonTextOnlyParagraph(p) {
    if (!p) return false;
    if ((p.text || "").trim().length > 0 || p.contentControl) return false;
    const runs = Array.isArray(p.runs) ? p.runs : [];
    const hasSpecial = runs.some(r => (r.image && r.image.base64Data) || r.mathLatex || r.fieldCode);
    const hasText = runs.some(r => (r.text || "").trim().length > 0);
    return hasSpecial && !hasText;
  }

  function getRenderedPageCount(item) {
    const rendered = pagesHost.querySelectorAll(".a4-sheet, .a4-page").length;
    if (rendered > 0) return rendered;
    const split = splitIntoPages(item);
    return Math.max(1, split.pages.length);
  }

  function buildDocumentDtoForCheck(item) {
    const synced = syncDraftBeforeSave(deepClone(item));
    return {
      id: synced.id || "",
      title: synced.title || synced.name || synced.id || "",
      metadata: synced.metadata || {},
      content: synced.content || {},
      settings: synced.settings || {}
    };
  }

  // Document quality & GOST check via POST /api/documents/check
  async function runQualityCheck() {
    const item = getActiveItem();
    if (!item) return;

    const paragraphs = [];
    let tableCount = 0;
    const content = item.content || {};

    if (Array.isArray(content.blocks) && content.blocks.length > 0) {
      for (const blk of content.blocks) {
        if (blk?.type === "paragraph" && blk.paragraph) {
          if (!isNonTextOnlyParagraph(blk.paragraph)) {
            paragraphs.push(blk.paragraph.text || "");
          }
        } else if (blk?.type === "table") {
          tableCount++;
        }
      }
    } else {
      for (const p of content.paragraphs || []) {
        if (!isNonTextOnlyParagraph(p)) {
          paragraphs.push(p.text || "");
        }
      }
      tableCount = Array.isArray(content.tables) ? content.tables.length : 0;
    }

    const pageCount = getRenderedPageCount(item);
    const docDto = buildDocumentDtoForCheck(item);

    runCheckBtn.disabled = true;
    runCheckBtn.textContent = "Проверка...";

    try {
      const resp = await apiFetch("/api/documents/check", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          documentId: item.id,
          text: paragraphs.join("\n"),
          paragraphs,
          tableCount,
          pageCount,
          document: docDto
        })
      });
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      const res = await resp.json();
      renderCheckResults(res);
    } catch (err) {
      if (err.message !== "Unauthorized") {
        showToast(`Ошибка проверки: ${err.message}`, true);
      }
    } finally {
      runCheckBtn.disabled = false;
      runCheckBtn.textContent = "Проверить качество";
    }
  }

  const CHECK_CATEGORY_META = {
    PageLimit: { label: "Объём", cls: "cat-pagelimit" },
    Structure: { label: "ГОСТ-структура", cls: "cat-structure" },
    Introduction: { label: "Введение", cls: "cat-intro" },
    Quality: { label: "Качество", cls: "cat-quality" },
    Pii: { label: "ПДн", cls: "cat-pii" }
  };

  function renderCheckResults(res) {
    if (!res) return;
    checkResultsBox.innerHTML = "";
    checkResultsBox.classList.remove("hidden");

    const issues = Array.isArray(res.issues) ? res.issues : [];
    const detailed = Array.isArray(res.detailedIssues) ? res.detailedIssues : [];
    const missingSections = Array.isArray(res.missingRequiredSections) ? res.missingRequiredSections : [];
    const pageCount = res.pageCount ?? 1;
    const pageExceeded = Boolean(res.pageCountExceeded || pageCount > 30);

    const summary = document.createElement("div");
    summary.className = "check-summary " + (issues.length === 0 ? "ok" : "warn");
    summary.textContent = issues.length === 0
      ? "Замечаний не найдено. Документ соответствует проверкам."
      : `Обнаружено замечаний: ${issues.length}`;
    checkResultsBox.appendChild(summary);

    const metrics = document.createElement("div");
    metrics.className = "check-metrics";
    const metricItems = [
      { val: res.wordCount ?? 0, lbl: "Слова", cls: "" },
      { val: res.paragraphCount ?? 0, lbl: "Абзацы", cls: "" },
      { val: pageExceeded ? `${pageCount} (>30)` : String(pageCount), lbl: "Страницы", cls: pageExceeded ? "check-metric-danger" : "" },
      { val: issues.length, lbl: "Замечания", cls: issues.length > 0 ? "check-metric-warn" : "" },
      { val: res.emptyParagraphCount ?? 0, lbl: "Пустых абз.", cls: "" },
      { val: res.tableCount ?? 0, lbl: "Таблиц", cls: "" }
    ];
    for (const item of metricItems) {
      const m = document.createElement("div");
      m.className = "check-metric" + (item.cls ? ` ${item.cls}` : "");
      const v = document.createElement("div");
      v.className = "check-metric-val";
      v.textContent = String(item.val);
      const l = document.createElement("div");
      l.className = "check-metric-lbl";
      l.textContent = item.lbl;
      m.appendChild(v);
      m.appendChild(l);
      metrics.appendChild(m);
    }
    checkResultsBox.appendChild(metrics);

    if (missingSections.length > 0) {
      const gostBox = document.createElement("div");
      gostBox.className = "check-gost-missing";
      const title = document.createElement("div");
      title.className = "check-gost-missing-title";
      title.textContent = "Структура ГОСТ — отсутствуют обязательные разделы:";
      gostBox.appendChild(title);

      const ul = document.createElement("ul");
      for (const sec of missingSections) {
        const li = document.createElement("li");
        li.textContent = sec;
        ul.appendChild(li);
      }
      gostBox.appendChild(ul);
      checkResultsBox.appendChild(gostBox);
    }

    if (detailed.length > 0) {
      const ul = document.createElement("ul");
      ul.className = "check-issues-detailed";
      for (const item of detailed) {
        const li = document.createElement("li");
        li.className = "check-issue-item";

        const badgesRow = document.createElement("div");
        badgesRow.className = "check-issue-badges";

        const meta = CHECK_CATEGORY_META[item.category] || CHECK_CATEGORY_META.Quality;
        const catBadge = document.createElement("span");
        catBadge.className = `issue-cat-badge ${meta.cls}`;
        catBadge.textContent = meta.label;
        badgesRow.appendChild(catBadge);

        if (item.canAutoFix) {
          const afTag = document.createElement("span");
          afTag.className = "issue-autofix-tag";
          afTag.textContent = "автоисправление";
          badgesRow.appendChild(afTag);
        }

        const msgDiv = document.createElement("div");
        msgDiv.textContent = item.message || "";

        li.appendChild(badgesRow);
        li.appendChild(msgDiv);
        ul.appendChild(li);
      }
      checkResultsBox.appendChild(ul);
    } else if (issues.length > 0) {
      const ul = document.createElement("ul");
      ul.className = "check-issues";
      for (const issue of issues) {
        const li = document.createElement("li");
        li.textContent = issue;
        ul.appendChild(li);
      }
      checkResultsBox.appendChild(ul);
    }
  }

  function readAutoFixOptions(item) {
    return {
      fixWhitespaceAndEmptyParagraphs: Boolean(afFixWhitespaceInput?.checked),
      fixIntroductionFormatting: Boolean(afFixIntroInput?.checked),
      addMissingRequiredSections: Boolean(afAddSectionsInput?.checked),
      anonymizePii: Boolean(afAnonymizePiiInput?.checked),
      pageCount: getRenderedPageCount(item)
    };
  }

  async function runAutoFixPreview() {
    const item = getActiveItem();
    if (!item) return;

    const options = readAutoFixOptions(item);
    const isTemplate = state.mode === "templates";
    const usePreviewEndpoint = isTemplate || (state.isEditing && state.isDirty) || state.ccDirty;

    runAutoFixPreviewBtn.disabled = true;
    runAutoFixPreviewBtn.textContent = "Анализ и исправление...";

    try {
      const url = usePreviewEndpoint
        ? "/api/documents/auto-fix-preview"
        : `/api/documents/${encodeURIComponent(item.id)}/auto-fix`;

      const body = Object.assign({ apply: false }, options);
      if (usePreviewEndpoint) {
        body.document = buildDocumentDtoForCheck(item);
      }

      const resp = await apiFetch(url, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(body)
      });

      const text = await resp.text();
      let payload = null;
      try { payload = text ? JSON.parse(text) : null; } catch { /* non-json */ }

      if (!resp.ok) {
        throw new Error(payload?.error || `HTTP ${resp.status}`);
      }

      if (payload?.beforeCheck) {
        renderCheckResults(payload.beforeCheck);
      }

      const appliedFixes = Array.isArray(payload?.appliedFixes) ? payload.appliedFixes : [];
      if (appliedFixes.length === 0) {
        showToast("Автоисправляемых проблем не найдено.");
        return;
      }

      openAutoFixDiffModal(payload, options, usePreviewEndpoint);
    } catch (err) {
      if (err.message !== "Unauthorized") {
        showToast(`Ошибка автоисправления: ${err.message}`, true);
      }
    } finally {
      runAutoFixPreviewBtn.disabled = false;
      runAutoFixPreviewBtn.textContent = "Исправить и сравнить (До / После)";
    }
  }

  function openAutoFixDiffModal(result, options, isDraftOrTemplate) {
    const item = getActiveItem();
    if (!item) return;

    state.diffMode = "beforeAfter";
    state.autoFixPreview = { result, options, isDraftOrTemplate };
    state.diffData = result.diff || null;

    diffSelectors.classList.add("hidden");
    diffOnlyChangesInput.checked = false;
    diffModalTitle.textContent = "Автоисправление: сравнение До и После";
    diffModalSubtitle.textContent = `${item.title || item.name || item.id} (${item.id})`;

    const beforeIssues = Array.isArray(result.beforeCheck?.issues) ? result.beforeCheck.issues.length : 0;
    const afterIssues = Array.isArray(result.afterCheck?.issues) ? result.afterCheck.issues.length : 0;
    const fixes = Array.isArray(result.appliedFixes) ? result.appliedFixes : [];

    autoFixDiffBanner.innerHTML = "";
    const topRow = document.createElement("div");
    topRow.className = "autofix-diff-top";

    const pill = document.createElement("span");
    pill.className = "autofix-delta-pill" + (afterIssues >= beforeIssues ? " neutral" : "");
    pill.textContent = `Замечаний: было ${beforeIssues} → стало ${afterIssues}`;
    topRow.appendChild(pill);
    autoFixDiffBanner.appendChild(topRow);

    if (fixes.length > 0) {
      const ul = document.createElement("ul");
      ul.className = "autofix-fixes-list";
      for (const f of fixes) {
        const li = document.createElement("li");
        li.textContent = f;
        ul.appendChild(li);
      }
      autoFixDiffBanner.appendChild(ul);
    }
    autoFixDiffBanner.classList.remove("hidden");

    applyAutoFixBtn.classList.remove("hidden");
    applyAutoFixBtn.disabled = false;
    applyAutoFixBtn.textContent = isDraftOrTemplate
      ? "Применить исправления в черновик"
      : "Применить исправления (сохранить новую версию)";

    diffModal.classList.remove("hidden");
    renderDiffContent();
  }

  async function applyAutoFixFromModal() {
    const preview = state.autoFixPreview;
    if (!preview || !state.selectedItem) return;

    if (preview.isDraftOrTemplate) {
      const fixedDoc = preview.result?.fixedDocument;
      if (!fixedDoc) return;

      if (!state.isEditing) {
        state.draft = deepClone(getActiveItem());
        state.ccDraft = null;
        state.isEditing = true;
        state.viewMode = "visual";
      }

      state.draft.content = deepClone(fixedDoc.content || {});
      if (fixedDoc.settings) {
        state.draft.settings = deepClone(fixedDoc.settings);
      }
      state.isDirty = true;
      state.ccDirty = false;
      state.jsonDirty = true;

      const afterCheck = preview.result?.afterCheck;
      closeDiffModal();
      renderSelectedItem();
      if (afterCheck) renderCheckResults(afterCheck);
      showToast("Исправления применены к черновику. Нажмите «Сохранить», чтобы записать в БД.");
      return;
    }

    const docId = state.selectedItem.id;
    applyAutoFixBtn.disabled = true;
    applyAutoFixBtn.textContent = "Сохранение новой версии...";

    try {
      const body = Object.assign({ apply: true }, preview.options);
      const resp = await apiFetch(`/api/documents/${encodeURIComponent(docId)}/auto-fix`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(body)
      });

      const text = await resp.text();
      let payload = null;
      try { payload = text ? JSON.parse(text) : null; } catch { /* non-json */ }

      if (!resp.ok) {
        throw new Error(payload?.error || `HTTP ${resp.status}`);
      }

      if (payload?.fixedDocument) {
        state.selectedItem = payload.fixedDocument;
      }
      exitEditModeState();

      const idx = state.items.findIndex(x => x.id === state.selectedItem.id);
      if (idx >= 0) {
        state.items[idx] = Object.assign({}, state.items[idx], {
          title: state.selectedItem.title,
          version: payload?.newVersion || state.selectedItem.metadata?.version || state.items[idx].version,
          updatedAt: new Date().toISOString()
        });
      }

      const afterCheck = payload?.afterCheck;
      const newVer = payload?.newVersion || state.selectedItem.metadata?.version;
      closeDiffModal();
      renderList();
      renderSelectedItem();
      if (afterCheck) renderCheckResults(afterCheck);
      await loadHistoryAndComments(state.selectedItem.id);

      showToast(
        payload?.applied
          ? `Автоисправления сохранены в БД (новая версия v${newVer}).`
          : "Изменений для сохранения не обнаружено."
      );
    } catch (err) {
      if (err.message !== "Unauthorized") {
        showToast(`Не удалось применить автоисправления: ${err.message}`, true);
      }
    } finally {
      applyAutoFixBtn.disabled = false;
      applyAutoFixBtn.textContent = "Применить исправления (сохранить новую версию)";
    }
  }

  // Export .docx from server via OpenXML (no MS Word required)
  async function exportCurrentToDocx() {
    const item = state.selectedItem;
    if (!item) return;

    if ((state.isEditing && state.isDirty) || state.ccDirty) {
      showToast("Есть несохранённые правки — сохраните их, чтобы они попали в .docx.", true);
      return;
    }

    const url = state.mode === "templates"
      ? `/api/templates/${encodeURIComponent(item.id)}/export-docx`
      : `/api/documents/${encodeURIComponent(item.id)}/export-docx`;

    exportDocxBtn.disabled = true;
    try {
      const resp = await apiFetch(url, { headers: { "Accept": "application/vnd.openxmlformats-officedocument.wordprocessingml.document" } });
      if (!resp.ok) {
        const errText = await resp.text();
        throw new Error(errText || `HTTP ${resp.status}`);
      }
      const blob = await resp.blob();
      const dlUrl = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = dlUrl;
      a.download = `${item.id}.docx`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(dlUrl);
      showToast(`Файл ${item.id}.docx сформирован из JSON на сервере (OpenXML).`);
    } catch (err) {
      if (err.message !== "Unauthorized") {
        showToast(`Ошибка экспорта .docx: ${err.message}`, true);
      }
    } finally {
      exportDocxBtn.disabled = false;
    }
  }

  // Create Document from Template modal
  function openCreateDocModal() {
    const active = getActiveItem();
    if (!active || state.mode !== "templates") return;

    const ccFields = collectContentControls(active);
    const titleCc = ccFields.find(f =>
      f.key.includes("заголовок нд") && f.value && !f.value.startsWith("[")
    );
    const suggestedTitle = titleCc ? titleCc.value : (active.name || "Новый документ");

    createDocTitleInput.value = suggestedTitle;
    createDocIdInput.value = "";
    createDocDescInput.value = `Создан из шаблона ${active.id}`;
    createDocError.textContent = "";
    createDocError.classList.add("hidden");
    createDocModal.classList.remove("hidden");
  }

  function closeCreateDocModal() {
    createDocModal.classList.add("hidden");
  }

  // =========================================================================
  // [P2.1] Visual Version Diff Modal
  // =========================================================================
  function openDiffModal(fromVersion, toVersion) {
    if (!state.selectedItem || state.mode !== "documents") return;

    state.diffMode = "versions";
    state.autoFixPreview = null;
    diffSelectors.classList.remove("hidden");
    autoFixDiffBanner.classList.add("hidden");
    autoFixDiffBanner.innerHTML = "";
    applyAutoFixBtn.classList.add("hidden");

    const sortedAsc = [...state.versions]
      .map(v => v.versionNumber)
      .sort((a, b) => a - b);

    diffFromSelect.innerHTML = "";
    diffToSelect.innerHTML = "";
    for (const num of sortedAsc) {
      const o1 = document.createElement("option");
      o1.value = String(num);
      o1.textContent = `v${num}`;
      diffFromSelect.appendChild(o1);

      const o2 = document.createElement("option");
      o2.value = String(num);
      o2.textContent = `v${num}`;
      diffToSelect.appendChild(o2);
    }

    diffFromSelect.value = String(fromVersion);
    diffToSelect.value = String(toVersion);
    diffOnlyChangesInput.checked = false;
    diffModalTitle.textContent = `Сравнение версий: v${fromVersion} → v${toVersion}`;
    diffModalSubtitle.textContent = `${state.selectedItem.title || state.selectedItem.id} (${state.selectedItem.id})`;
    diffModal.classList.remove("hidden");

    loadAndRenderDiff(fromVersion, toVersion);
  }

  function closeDiffModal() {
    diffModal.classList.add("hidden");
    state.diffData = null;
    state.autoFixPreview = null;
  }

  async function loadAndRenderDiff(fromVersion, toVersion) {
    if (!state.selectedItem) return;
    const docId = state.selectedItem.id;

    diffModalTitle.textContent = `Сравнение версий: v${fromVersion} → v${toVersion}`;
    diffSummaryBar.classList.add("hidden");
    diffModalBody.innerHTML = "";
    const loading = document.createElement("div");
    loading.className = "empty-note";
    loading.textContent = "Вычисление различий на сервере...";
    diffModalBody.appendChild(loading);

    try {
      const resp = await apiFetch(
        `/api/documents/${encodeURIComponent(docId)}/versions/${encodeURIComponent(fromVersion)}/diff/${encodeURIComponent(toVersion)}`
      );
      const text = await resp.text();
      let payload = null;
      try { payload = text ? JSON.parse(text) : null; } catch { /* non-json */ }

      if (!resp.ok) {
        throw new Error(payload?.error || `HTTP ${resp.status}`);
      }

      state.diffData = payload;
      renderDiffContent();
    } catch (err) {
      if (err.message === "Unauthorized") return;
      diffModalBody.innerHTML = "";
      const errBox = document.createElement("div");
      errBox.className = "inline-error";
      errBox.textContent = `Не удалось загрузить сравнение: ${err.message}`;
      diffModalBody.appendChild(errBox);
    }
  }

  function buildWordDiffFragment(oldText, newText) {
    const frag = document.createDocumentFragment();
    const a = String(oldText || "").split(/(\s+)/).filter(Boolean);
    const b = String(newText || "").split(/(\s+)/).filter(Boolean);

    if (a.length * b.length > 90000) {
      if (oldText) {
        const del = document.createElement("del");
        del.className = "diff-del";
        del.textContent = oldText;
        frag.appendChild(del);
      }
      if (oldText && newText) {
        frag.appendChild(document.createTextNode(" "));
      }
      if (newText) {
        const ins = document.createElement("ins");
        ins.className = "diff-ins";
        ins.textContent = newText;
        frag.appendChild(ins);
      }
      return frag;
    }

    const n = a.length;
    const m = b.length;
    const dp = Array.from({ length: n + 1 }, () => new Int32Array(m + 1));
    for (let i = n - 1; i >= 0; i--) {
      for (let j = m - 1; j >= 0; j--) {
        dp[i][j] = a[i] === b[j]
          ? dp[i + 1][j + 1] + 1
          : Math.max(dp[i + 1][j], dp[i][j + 1]);
      }
    }

    let i = 0;
    let j = 0;
    while (i < n && j < m) {
      if (a[i] === b[j]) {
        frag.appendChild(document.createTextNode(a[i]));
        i++;
        j++;
      } else if (dp[i + 1][j] >= dp[i][j + 1]) {
        const del = document.createElement("del");
        del.className = "diff-del";
        del.textContent = a[i++];
        frag.appendChild(del);
      } else {
        const ins = document.createElement("ins");
        ins.className = "diff-ins";
        ins.textContent = b[j++];
        frag.appendChild(ins);
      }
    }
    while (i < n) {
      const del = document.createElement("del");
      del.className = "diff-del";
      del.textContent = a[i++];
      frag.appendChild(del);
    }
    while (j < m) {
      const ins = document.createElement("ins");
      ins.className = "diff-ins";
      ins.textContent = b[j++];
      frag.appendChild(ins);
    }
    return frag;
  }

  function renderDiffContent() {
    const diff = state.diffData;
    if (!diff) return;

    const onlyChanges = diffOnlyChangesInput.checked;

    diffSummaryBar.innerHTML = "";
    const badges = [
      ["diff-badge-added", `+${diff.addedCount ?? 0} добавлено`],
      ["diff-badge-removed", `−${diff.removedCount ?? 0} удалено`],
      ["diff-badge-modified", `~${diff.modifiedCount ?? 0} изменено`],
      ["diff-badge-unchanged", `=${diff.unchangedCount ?? 0} без изменений`]
    ];
    for (const [cls, text] of badges) {
      const span = document.createElement("span");
      span.className = `diff-badge ${cls}`;
      span.textContent = text;
      diffSummaryBar.appendChild(span);
    }
    diffSummaryBar.classList.remove("hidden");

    diffModalBody.innerHTML = "";

    if (diff.titleChanged) {
      const titleBox = document.createElement("div");
      titleBox.className = "diff-title-change";
      const lbl = document.createElement("strong");
      lbl.textContent = "Название документа изменено: ";
      titleBox.appendChild(lbl);
      const del = document.createElement("del");
      del.className = "diff-del";
      del.textContent = diff.fromTitle || "(пусто)";
      titleBox.appendChild(del);
      const arrow = document.createElement("span");
      arrow.className = "diff-cell-arrow";
      arrow.textContent = "→";
      titleBox.appendChild(arrow);
      const ins = document.createElement("ins");
      ins.className = "diff-ins";
      ins.textContent = diff.toTitle || "(пусто)";
      titleBox.appendChild(ins);
      diffModalBody.appendChild(titleBox);
    }

    const blocks = Array.isArray(diff.blocks) ? diff.blocks : [];
    const visibleBlocks = onlyChanges ? blocks.filter(b => b.status !== "unchanged") : blocks;

    if (visibleBlocks.length === 0 && !diff.titleChanged) {
      const empty = document.createElement("div");
      empty.className = "empty-note";
      empty.textContent = blocks.length === 0
        ? "Документ не содержит текстовых блоков или таблиц."
        : "Изменений между выбранными версиями не обнаружено.";
      diffModalBody.appendChild(empty);
      return;
    }

    const statusLabels = {
      added: "+ Добавлено",
      removed: "− Удалено",
      modified: "~ Изменено",
      unchanged: "Без изменений"
    };

    for (const blk of visibleBlocks) {
      const status = blk.status || "unchanged";
      const card = document.createElement("div");
      card.className = `diff-block diff-${status}`;

      const head = document.createElement("div");
      head.className = "diff-block-head";
      const meta = document.createElement("span");
      if (blk.blockType === "table") {
        meta.textContent = `Таблица: ${blk.tableName || "Таблица"}`;
      } else {
        const idxInfo = blk.newIndex != null ? `#${blk.newIndex + 1}` : (blk.oldIndex != null ? `#${blk.oldIndex + 1}` : "");
        meta.textContent = `Абзац ${idxInfo}${blk.style ? ` · ${blk.style}` : ""}`.trim();
      }
      const statusSpan = document.createElement("span");
      statusSpan.className = "diff-block-status";
      statusSpan.textContent = statusLabels[status] || status;
      head.appendChild(meta);
      head.appendChild(statusSpan);
      card.appendChild(head);

      if (blk.blockType === "table") {
        const wrap = document.createElement("div");
        wrap.className = "diff-table-wrap";
        const tbl = document.createElement("table");
        tbl.className = "diff-table";
        const tbody = document.createElement("tbody");

        const rows = Array.isArray(blk.tableRows) ? blk.tableRows : [];
        for (const r of rows) {
          const tr = document.createElement("tr");
          for (const c of (r.cells || [])) {
            const td = document.createElement("td");
            const cStatus = c.status || r.status || status;
            if (cStatus !== "unchanged") {
              td.className = `diff-cell-${cStatus}`;
            }

            if (cStatus === "removed") {
              const del = document.createElement("del");
              del.className = "diff-del";
              del.textContent = c.oldText || "";
              td.appendChild(del);
            } else if (cStatus === "added") {
              const ins = document.createElement("ins");
              ins.className = "diff-ins";
              ins.textContent = c.newText || "";
              td.appendChild(ins);
            } else if (cStatus === "modified") {
              const del = document.createElement("del");
              del.className = "diff-del";
              del.textContent = c.oldText || "";
              td.appendChild(del);
              const arrow = document.createElement("span");
              arrow.className = "diff-cell-arrow";
              arrow.textContent = "→";
              td.appendChild(arrow);
              const ins = document.createElement("ins");
              ins.className = "diff-ins";
              ins.textContent = c.newText || "";
              td.appendChild(ins);
            } else {
              td.textContent = c.newText ?? c.oldText ?? "";
            }
            tr.appendChild(td);
          }
          tbody.appendChild(tr);
        }

        tbl.appendChild(tbody);
        wrap.appendChild(tbl);
        card.appendChild(wrap);
      } else {
        const body = document.createElement("div");
        body.className = "diff-para-text";

        if (status === "removed") {
          const del = document.createElement("del");
          del.className = "diff-del";
          del.textContent = blk.oldText || "";
          body.appendChild(del);
        } else if (status === "added") {
          const ins = document.createElement("ins");
          ins.className = "diff-ins";
          ins.textContent = blk.newText || "";
          body.appendChild(ins);
        } else if (status === "modified") {
          body.appendChild(buildWordDiffFragment(blk.oldText || "", blk.newText || ""));
        } else {
          body.textContent = blk.newText ?? blk.oldText ?? "";
        }

        card.appendChild(body);
      }

      diffModalBody.appendChild(card);
    }
  }

  // =========================================================================
  // [P2.2] Batch Generate .docx (Mail Merge -> ZIP) Modal
  // =========================================================================
  function getTemplateFieldNames(item) {
    const ccFields = collectContentControls(item);
    return ccFields.map(f => f.label);
  }

  function buildSampleBatchRows(item) {
    const fields = getTemplateFieldNames(item);
    if (fields.length === 0) {
      return [
        { id: "doc-01", title: "Документ 1" },
        { id: "doc-02", title: "Документ 2" }
      ];
    }

    const row1 = {};
    const row2 = {};
    for (const f of fields) {
      row1[f] = `${f} — вариант 1`;
      row2[f] = `${f} — вариант 2`;
    }
    return [row1, row2];
  }

  function openBatchModal() {
    const item = state.selectedItem;
    if (!item || state.mode !== "templates") return;

    batchModalSubtitle.textContent = `${item.name || item.id} (${item.id})`;
    batchFileNameInput.value = "{index}_{id}.docx";
    batchRegisterDocsInput.checked = false;
    batchCsvFileInput.value = "";
    batchCsvFileInfo.textContent = "Файл не выбран";
    batchCsvFileInfo.classList.add("muted-file");

    const fields = getTemplateFieldNames(item);
    batchFieldsChips.innerHTML = "";
    if (fields.length > 0) {
      for (const name of fields) {
        const chip = document.createElement("span");
        chip.className = "batch-chip";
        chip.textContent = name;
        batchFieldsChips.appendChild(chip);
      }
      batchFieldsBox.classList.remove("hidden");
    } else {
      batchFieldsBox.classList.add("hidden");
    }

    const sampleRows = buildSampleBatchRows(item);
    batchJsonInput.value = JSON.stringify(sampleRows, null, 2);

    setBatchInputMode("json");
    parseBatchJsonAndPreview();
    batchModal.classList.remove("hidden");
  }

  function closeBatchModal() {
    batchModal.classList.add("hidden");
  }

  function setBatchInputMode(mode) {
    state.batchMode = mode;
    batchTabJsonBtn.classList.toggle("active", mode === "json");
    batchTabCsvBtn.classList.toggle("active", mode === "csv");
    batchPaneJson.classList.toggle("hidden", mode !== "json");
    batchPaneCsv.classList.toggle("hidden", mode !== "csv");
    if (mode === "json") {
      parseBatchJsonAndPreview();
    } else if (state.batchRows.length > 0) {
      renderBatchPreview(state.batchRows, null);
    } else {
      renderBatchPreview([], null);
    }
  }

  function parseBatchJsonAndPreview() {
    const raw = batchJsonInput.value.trim();
    if (!raw) {
      renderBatchPreview([], "Введите JSON-массив объектов со строками данных.");
      return;
    }

    try {
      const parsed = JSON.parse(raw);
      if (!Array.isArray(parsed)) {
        renderBatchPreview([], "Ожидается JSON-массив объектов, например: [{\"заголовок НД\": \"...\"}].");
        return;
      }

      const rows = [];
      for (let i = 0; i < parsed.length; i++) {
        const entry = parsed[i];
        if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
          renderBatchPreview([], `Элемент #${i + 1} должен быть JSON-объектом (ключ → значение).`);
          return;
        }
        const dict = {};
        for (const [k, v] of Object.entries(entry)) {
          const key = String(k).trim();
          if (!key) continue;
          dict[key] = v == null ? "" : String(v);
        }
        rows.push(dict);
      }

      if (rows.length === 0) {
        renderBatchPreview([], "Массив строк пуст — добавьте хотя бы одну строку.");
        return;
      }
      if (rows.length > 100) {
        renderBatchPreview(rows, `Превышен лимит: ${rows.length} строк (максимум 100 строк за один пакет).`);
        return;
      }

      renderBatchPreview(rows, null);
    } catch (err) {
      renderBatchPreview([], `Ошибка синтаксиса JSON: ${err.message}`);
    }
  }

  function parseCsvTextToRows(rawText) {
    const text = String(rawText || "").replace(/^\uFEFF/, "");
    const firstLineEnd = text.search(/\r?\n/);
    const headerSample = firstLineEnd >= 0 ? text.slice(0, firstLineEnd) : text;

    let commaCount = 0;
    let semiCount = 0;
    let inQ = false;
    for (let i = 0; i < headerSample.length; i++) {
      const ch = headerSample[i];
      if (ch === "\"") inQ = !inQ;
      else if (!inQ && ch === ",") commaCount++;
      else if (!inQ && ch === ";") semiCount++;
    }
    const delimiter = semiCount > commaCount ? ";" : ",";

    const matrix = [];
    let row = [];
    let cell = "";
    let inQuotes = false;

    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQuotes) {
        if (ch === "\"") {
          if (text[i + 1] === "\"") {
            cell += "\"";
            i++;
          } else {
            inQuotes = false;
          }
        } else {
          cell += ch;
        }
      } else if (ch === "\"") {
        inQuotes = true;
      } else if (ch === delimiter) {
        row.push(cell);
        cell = "";
      } else if (ch === "\r" || ch === "\n") {
        if (ch === "\r" && text[i + 1] === "\n") i++;
        row.push(cell);
        if (row.some(c => c.trim().length > 0)) {
          matrix.push(row);
        }
        row = [];
        cell = "";
      } else {
        cell += ch;
      }
    }
    if (cell.length > 0 || row.length > 0) {
      row.push(cell);
      if (row.some(c => c.trim().length > 0)) {
        matrix.push(row);
      }
    }

    if (matrix.length < 2) {
      throw new Error("CSV должен содержать строку заголовков и минимум одну строку данных.");
    }

    const headers = matrix[0].map(h => h.trim());
    if (!headers.some(Boolean)) {
      throw new Error("Не удалось распознать заголовки колонок в первой строке CSV.");
    }

    const result = [];
    for (let r = 1; r < matrix.length; r++) {
      const dict = {};
      for (let c = 0; c < headers.length; c++) {
        const key = headers[c];
        if (!key) continue;
        dict[key] = (matrix[r][c] ?? "").trim();
      }
      result.push(dict);
    }

    return result;
  }

  async function handleBatchCsvFile(file) {
    if (!file) {
      batchCsvFileInfo.textContent = "Файл не выбран";
      batchCsvFileInfo.classList.add("muted-file");
      renderBatchPreview([], null);
      return;
    }

    batchCsvFileInfo.textContent = `${file.name} (${(file.size / 1024).toFixed(1)} КБ)`;
    batchCsvFileInfo.classList.remove("muted-file");

    try {
      const content = await file.text();
      const rows = parseCsvTextToRows(content);
      if (rows.length > 100) {
        renderBatchPreview(rows, `Превышен лимит: ${rows.length} строк в CSV (максимум 100 строк за один пакет).`);
        return;
      }
      // Keep JSON textarea in sync too so user can inspect/edit if switching tabs
      batchJsonInput.value = JSON.stringify(rows, null, 2);
      renderBatchPreview(rows, null);
    } catch (err) {
      renderBatchPreview([], `Ошибка разбора CSV: ${err.message}`);
    }
  }

  function renderBatchPreview(rows, errorMsg) {
    state.batchRows = Array.isArray(rows) ? rows : [];

    if (errorMsg) {
      batchError.textContent = errorMsg;
      batchError.classList.remove("hidden");
    } else {
      batchError.textContent = "";
      batchError.classList.add("hidden");
    }

    const isValid = !errorMsg && state.batchRows.length > 0 && state.batchRows.length <= 100;
    submitBatchBtn.disabled = !isValid;

    if (state.batchRows.length === 0) {
      batchPreviewWrap.classList.add("hidden");
      batchPreviewTable.innerHTML = "";
      return;
    }

    const colSet = new Set();
    for (const row of state.batchRows) {
      for (const k of Object.keys(row)) colSet.add(k);
    }
    const cols = Array.from(colSet);

    batchPreviewCount.textContent = `Строк к генерации: ${state.batchRows.length} / 100`;
    batchPreviewCols.textContent = `Колонок: ${cols.length}`;

    batchPreviewTable.innerHTML = "";
    const thead = document.createElement("thead");
    const headTr = document.createElement("tr");
    const idxTh = document.createElement("th");
    idxTh.textContent = "#";
    headTr.appendChild(idxTh);
    for (const col of cols) {
      const th = document.createElement("th");
      th.textContent = col;
      headTr.appendChild(th);
    }
    thead.appendChild(headTr);
    batchPreviewTable.appendChild(thead);

    const tbody = document.createElement("tbody");
    const maxPreview = Math.min(state.batchRows.length, 20);
    for (let i = 0; i < maxPreview; i++) {
      const tr = document.createElement("tr");
      const numTd = document.createElement("td");
      numTd.textContent = String(i + 1);
      tr.appendChild(numTd);
      for (const col of cols) {
        const td = document.createElement("td");
        td.textContent = state.batchRows[i][col] ?? "";
        td.title = state.batchRows[i][col] ?? "";
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    if (state.batchRows.length > maxPreview) {
      const moreTr = document.createElement("tr");
      const moreTd = document.createElement("td");
      moreTd.colSpan = cols.length + 1;
      moreTd.textContent = `… и ещё ${state.batchRows.length - maxPreview} строк(и)`;
      moreTr.appendChild(moreTd);
      tbody.appendChild(moreTr);
    }
    batchPreviewTable.appendChild(tbody);
    batchPreviewWrap.classList.remove("hidden");
  }

  function downloadSampleCsv() {
    const item = state.selectedItem;
    if (!item) return;

    const sampleRows = buildSampleBatchRows(item);
    const cols = Object.keys(sampleRows[0] || {});
    const escapeCsv = (val) => {
      const s = String(val ?? "");
      return /[;"\r\n,]/.test(s) ? `"${s.replace(/"/g, "\"\"")}"` : s;
    };

    const lines = [
      cols.map(escapeCsv).join(";"),
      ...sampleRows.map(r => cols.map(c => escapeCsv(r[c])).join(";"))
    ];
    const bom = "\uFEFF";
    const blob = new Blob([bom + lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${item.id}-sample.csv`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  // Delete Template or Document
  async function deleteCurrentItem() {
    const item = state.selectedItem;
    if (!item) return;

    const isTemplate = state.mode === "templates";
    const label = item.name || item.title || item.id;
    if (!window.confirm(`Удалить ${isTemplate ? "шаблон" : "документ"} «${label}» (${item.id}) из базы данных?`)) {
      return;
    }

    const url = isTemplate
      ? `/api/templates/${encodeURIComponent(item.id)}`
      : `/api/documents/${encodeURIComponent(item.id)}`;

    try {
      const resp = await apiFetch(url, { method: "DELETE" });
      if (!resp.ok) {
        const txt = await resp.text();
        throw new Error(txt || `HTTP ${resp.status}`);
      }
      exitEditModeState();
      state.selectedId = null;
      await Promise.all([
        loadCategoriesAndCounts({ skipActiveList: true }),
        loadList()
      ]);
      showToast(`${isTemplate ? "Шаблон" : "Документ"} «${label}» удалён из БД.`);
    } catch (err) {
      if (err.message !== "Unauthorized") {
        showToast(`Ошибка удаления: ${err.message}`, true);
      }
    }
  }

  function extractPlainTextFromBlocks(blocks) {
    if (!Array.isArray(blocks)) return "";
    const parts = [];
    for (const b of blocks) {
      if (b.paragraph?.text) parts.push(b.paragraph.text.trim());
      if (b.table?.rows) {
        for (const r of b.table.rows) {
          const line = r.filter(Boolean).join(" | ").trim();
          if (line) parts.push(line);
        }
      }
    }
    return parts.filter(Boolean).join("\n");
  }

  function renderKvList(dl, rows) {
    dl.innerHTML = "";
    for (const [k, v] of rows) {
      const row = document.createElement("div");
      row.className = "kv-row";
      const dt = document.createElement("dt");
      dt.textContent = k;
      const dd = document.createElement("dd");
      dd.textContent = v;
      row.appendChild(dt);
      row.appendChild(dd);
      dl.appendChild(row);
    }
  }

  function jsonDisplayReplacer(key, value) {
    if (key === "base64Data" && typeof value === "string" && value.length > BASE64_DISPLAY_LIMIT) {
      const approxKb = Math.max(1, Math.round((value.length * 3) / 4 / 1024));
      return `<base64: ~${approxKb} КБ>`;
    }
    return value;
  }

  function renderJsonViews(item) {
    const fullText = JSON.stringify(item, null, 2);
    const sizeKb = (new Blob([fullText]).size / 1024).toFixed(1);
    jsonSizeInfo.textContent = `${sizeKb} КБ`;

    const displayFullText = JSON.stringify(item, jsonDisplayReplacer, 2);
    renderSyntaxJson(jsonPre, displayFullText);

    const isTemplate = state.mode === "templates";
    const tableName = isTemplate ? "Templates" : "Documents";
    const columns = [
      {
        col: isTemplate ? "DocumentStructureJson" : "ContentJson",
        value: item.content || {}
      },
      {
        col: "SettingsJson",
        value: item.settings || {}
      },
      {
        col: "MetadataJson",
        value: item.metadata || {}
      }
    ];

    jsonColumnsContainer.innerHTML = "";
    for (const entry of columns) {
      const colJson = JSON.stringify(entry.value, null, 2);
      const colDisplayJson = JSON.stringify(entry.value, jsonDisplayReplacer, 2);
      const colKb = (new Blob([colJson]).size / 1024).toFixed(1);

      const card = document.createElement("section");
      card.className = "db-col-card";

      const head = document.createElement("div");
      head.className = "db-col-header";

      const left = document.createElement("div");
      const nameSpan = document.createElement("span");
      nameSpan.className = "db-col-name";
      nameSpan.textContent = entry.col;
      const tblSpan = document.createElement("span");
      tblSpan.className = "db-col-table";
      tblSpan.textContent = `таблица ${tableName} · ${colKb} КБ`;
      left.appendChild(nameSpan);
      left.appendChild(tblSpan);

      const copyBtn = document.createElement("button");
      copyBtn.type = "button";
      copyBtn.className = "tool-btn";
      copyBtn.textContent = "Копировать колонку";
      copyBtn.addEventListener("click", async () => {
        try {
          await navigator.clipboard.writeText(colJson);
          copyBtn.textContent = "Скопировано";
          setTimeout(() => { copyBtn.textContent = "Копировать колонку"; }, 1300);
        } catch {
          copyBtn.textContent = "Ошибка";
        }
      });

      head.appendChild(left);
      head.appendChild(copyBtn);

      const body = document.createElement("div");
      body.className = "db-col-body";
      const pre = document.createElement("pre");
      pre.className = "json-code";
      renderSyntaxJson(pre, colDisplayJson);
      body.appendChild(pre);

      card.appendChild(head);
      card.appendChild(body);
      jsonColumnsContainer.appendChild(card);
    }

    applyJsonSubMode();
  }

  function renderSyntaxJson(preEl, jsonText) {
    preEl.innerHTML = "";
    const frag = document.createDocumentFragment();
    const tokenRegex = /("(\\u[a-zA-Z0-9]{4}|\\[^u]|[^\\"])*"(\s*:)?|\b(true|false|null)\b|-?\d+(?:\.\d*)?(?:[eE][+\-]?\d+)?)/g;

    let lastIdx = 0;
    let match;
    while ((match = tokenRegex.exec(jsonText)) !== null) {
      if (match.index > lastIdx) {
        frag.appendChild(document.createTextNode(jsonText.slice(lastIdx, match.index)));
      }
      const tok = match[0];
      const span = document.createElement("span");
      if (tok.startsWith("\"")) {
        span.className = tok.endsWith(":") ? "tok-key" : "tok-str";
      } else if (tok === "true" || tok === "false") {
        span.className = "tok-bool";
      } else if (tok === "null") {
        span.className = "tok-null";
      } else {
        span.className = "tok-num";
      }
      span.textContent = tok;
      frag.appendChild(span);
      lastIdx = tokenRegex.lastIndex;
    }

    if (lastIdx < jsonText.length) {
      frag.appendChild(document.createTextNode(jsonText.slice(lastIdx)));
    }
    preEl.appendChild(frag);
  }

  function applyViewMode() {
    const isVisual = state.viewMode === "visual";
    viewVisualBtn.classList.toggle("active", isVisual);
    viewJsonBtn.classList.toggle("active", !isVisual);
    visualTools.classList.toggle("hidden", !isVisual);
    jsonTools.classList.toggle("hidden", isVisual);
    formatBar.classList.toggle("hidden", !state.isEditing || !isVisual);
    visualView.classList.toggle("hidden", !isVisual);
    jsonView.classList.toggle("hidden", isVisual);

    if (!isVisual) {
      ensureJsonRendered();
    }
  }

  function applyJsonSubMode() {
    const isFull = state.jsonSubMode === "full";
    jsonFullBtn.classList.toggle("active", isFull);
    jsonDbColsBtn.classList.toggle("active", !isFull);
    jsonFullContainer.classList.toggle("hidden", !isFull);
    jsonColumnsContainer.classList.toggle("hidden", isFull);
  }

  function applyZoom() {
    const pct = ZOOM_LEVELS[state.zoomIdx];
    zoomLabel.textContent = `${pct}%`;
    pagesHost.style.transform = pct === 100 ? "none" : `scale(${pct / 100})`;
  }

  function applyFieldsVisibility() {
    pagesHost.classList.toggle("show-fields", state.showFields);
  }

  function applyHfVisibility() {
    pagesHost.classList.toggle("hide-hf", !state.showHeadersFooters);
  }

  function ptToMm(pt) {
    return typeof pt === "number" ? Math.round((pt * 25.4) / 72) : "—";
  }

  function formatMargins(ps) {
    return `${ptToMm(ps.marginTopPt)}/${ptToMm(ps.marginRightPt)}/${ptToMm(ps.marginBottomPt)}/${ptToMm(ps.marginLeftPt)} мм`;
  }

  function formatDate(value) {
    if (!value) return "";
    const d = new Date(value);
    if (Number.isNaN(d.getTime())) return String(value);
    return d.toLocaleString("ru-RU", {
      year: "numeric",
      month: "2-digit",
      day: "2-digit",
      hour: "2-digit",
      minute: "2-digit"
    });
  }

  function formatShortDate(value) {
    if (!value) return "";
    const d = new Date(value);
    if (Number.isNaN(d.getTime())) return "";
    return d.toLocaleDateString("ru-RU", { year: "numeric", month: "2-digit", day: "2-digit" });
  }

  // Import .dotx / .docx modal logic
  function openImportModal() {
    importForm.reset();
    importFileInfo.textContent = "Файл не выбран";
    importFileInfo.classList.add("muted-file");
    importError.textContent = "";
    importError.classList.add("hidden");
    importModal.classList.remove("hidden");
  }

  function closeImportModal() {
    importModal.classList.add("hidden");
  }

  function updateSelectedImportFile(file) {
    if (!file) {
      importFileInfo.textContent = "Файл не выбран";
      importFileInfo.classList.add("muted-file");
      return;
    }
    const sizeKb = (file.size / 1024).toFixed(1);
    importFileInfo.textContent = `${file.name} (${sizeKb} КБ)`;
    importFileInfo.classList.remove("muted-file");
  }

  // Event listeners
  tabLoginPass.addEventListener("click", () => {
    tabLoginPass.classList.add("active");
    tabApiKey.classList.remove("active");
    loginForm.classList.remove("hidden");
    apiKeyForm.classList.add("hidden");
    clearAuthError();
  });

  tabApiKey.addEventListener("click", () => {
    tabApiKey.classList.add("active");
    tabLoginPass.classList.remove("active");
    apiKeyForm.classList.remove("hidden");
    loginForm.classList.add("hidden");
    clearAuthError();
  });

  loginForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    clearAuthError();
    try {
      const resp = await fetch("/api/auth/login", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          username: usernameInput.value.trim(),
          password: passwordInput.value
        })
      });
      const data = await resp.json();
      if (!resp.ok || !data.valid || !data.apiKey) {
        showAuthError(data.message || "Не удалось выполнить вход.");
        return;
      }
      state.apiKey = data.apiKey;
      state.user = data;
      saveSession();
      renderAuthState();
      await Promise.all([
        loadCategoriesAndCounts({ skipActiveList: true }),
        loadList()
      ]);
    } catch (err) {
      showAuthError(`Ошибка соединения с сервером: ${err.message}`);
    }
  });

  apiKeyForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    clearAuthError();
    const key = apiKeyInput.value.trim();
    try {
      const resp = await fetch("/api/auth/validate", {
        method: "POST",
        headers: { "Content-Type": "application/json", "X-API-Key": key },
        body: JSON.stringify({ apiKey: key })
      });
      const data = await resp.json();
      if (!resp.ok || !data.valid) {
        showAuthError(data.message || "Неверный или неактивный API-ключ.");
        return;
      }
      state.apiKey = key;
      state.user = data;
      saveSession();
      renderAuthState();
      await Promise.all([
        loadCategoriesAndCounts({ skipActiveList: true }),
        loadList()
      ]);
    } catch (err) {
      showAuthError(`Ошибка соединения с сервером: ${err.message}`);
    }
  });

  logoutBtn.addEventListener("click", () => {
    if (!confirmDiscardIfDirty()) return;
    clearSession();
    renderAuthState();
  });

  modeTemplatesBtn.addEventListener("click", () => {
    if (state.mode === "templates" || !confirmDiscardIfDirty()) return;
    abortPendingRequests();
    exitEditModeState();
    state.mode = "templates";
    state.selectedId = null;
    modeTemplatesBtn.classList.add("active");
    modeDocumentsBtn.classList.remove("active");
    loadList();
  });

  modeDocumentsBtn.addEventListener("click", () => {
    if (state.mode === "documents" || !confirmDiscardIfDirty()) return;
    abortPendingRequests();
    exitEditModeState();
    state.mode = "documents";
    state.selectedId = null;
    modeDocumentsBtn.classList.add("active");
    modeTemplatesBtn.classList.remove("active");
    loadList();
  });

  searchForm.addEventListener("submit", (e) => {
    e.preventDefault();
    clearTimeout(searchTimer);
    if (!confirmDiscardIfDirty()) return;
    state.search = searchInput.value;
    loadList();
  });

  searchInput.addEventListener("input", () => {
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {
      if ((state.isEditing && state.isDirty) || state.ccDirty) return;
      state.search = searchInput.value;
      loadList();
    }, 250);
  });

  clearSearchBtn.addEventListener("click", () => {
    clearTimeout(searchTimer);
    if (!confirmDiscardIfDirty()) return;
    searchInput.value = "";
    state.search = "";
    loadList();
  });

  categorySelect.addEventListener("change", () => {
    if (!confirmDiscardIfDirty()) {
      categorySelect.value = state.categoryId;
      return;
    }
    state.categoryId = categorySelect.value;
    loadList();
  });

  inspCategorySelect.addEventListener("change", async () => {
    if (!state.selectedItem || state.mode !== "templates") return;
    const newCatId = inspCategorySelect.value ? Number(inspCategorySelect.value) : null;
    try {
      const resp = await apiFetch(`/api/templates/${encodeURIComponent(state.selectedItem.id)}/category`, {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ categoryId: newCatId })
      });
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      const updated = await resp.json();
      state.selectedItem.categoryId = updated.categoryId;
      if (state.draft) state.draft.categoryId = updated.categoryId;
      if (state.ccDraft) state.ccDraft.categoryId = updated.categoryId;
      const idx = state.items.findIndex(x => x.id === updated.id);
      if (idx >= 0) state.items[idx].categoryId = updated.categoryId;
      state.jsonDirty = true;
      if (state.viewMode === "json") ensureJsonRendered();
      showToast("Категория шаблона обновлена.");
    } catch (err) {
      if (err.message !== "Unauthorized") {
        inspCategorySelect.value = state.selectedItem.categoryId ? String(state.selectedItem.categoryId) : "";
        showToast(`Ошибка смены категории: ${err.message}`, true);
      }
    }
  });

  // Inspector tabs
  inspTabPassportBtn.addEventListener("click", () => { state.inspTab = "passport"; applyInspectorTab(); });
  inspTabCheckBtn.addEventListener("click", () => { state.inspTab = "check"; applyInspectorTab(); });
  inspTabHistoryBtn.addEventListener("click", () => { state.inspTab = "history"; applyInspectorTab(); });

  createDocFromTplBtn.addEventListener("click", openCreateDocModal);
  batchGenerateBtn.addEventListener("click", openBatchModal);
  ccCreateDocBtn.addEventListener("click", openCreateDocModal);
  deleteItemBtn.addEventListener("click", deleteCurrentItem);

  ccSaveBtn.addEventListener("click", async () => {
    if (state.isEditing && state.draft) {
      await saveEdits();
    } else if (state.ccDraft) {
      await savePayloadToServer(state.ccDraft);
    } else {
      showToast("Поля не изменялись.");
    }
  });

  runCheckBtn.addEventListener("click", runQualityCheck);
  runAutoFixPreviewBtn.addEventListener("click", runAutoFixPreview);

  commentForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    if (!state.selectedItem) return;
    const text = commentInput.value.trim();
    if (!text) return;

    addCommentBtn.disabled = true;
    try {
      const resp = await apiFetch("/api/management/comments", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          documentId: state.selectedItem.id,
          comment: text
        })
      });
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      commentInput.value = "";
      await loadHistoryAndComments(state.selectedItem.id);
      showToast("Комментарий добавлен.");
    } catch (err) {
      if (err.message !== "Unauthorized") {
        showToast(`Ошибка добавления комментария: ${err.message}`, true);
      }
    } finally {
      addCommentBtn.disabled = false;
    }
  });

  // Create Document modal listeners
  closeCreateDocModalBtn.addEventListener("click", closeCreateDocModal);
  cancelCreateDocBtn.addEventListener("click", closeCreateDocModal);
  createDocModal.querySelector(".modal-backdrop").addEventListener("click", closeCreateDocModal);

  createDocForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    createDocError.textContent = "";
    createDocError.classList.add("hidden");

    const source = getActiveItem();
    if (!source) return;

    const title = createDocTitleInput.value.trim();
    if (!title) {
      createDocError.textContent = "Укажите название документа.";
      createDocError.classList.remove("hidden");
      return;
    }

    const now = new Date();
    const pad = (n) => String(n).padStart(2, "0");
    const autoId = `doc-${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}-${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
    const docId = createDocIdInput.value.trim() || autoId;

    const cloned = syncDraftBeforeSave(deepClone(source));
    const newDoc = {
      id: docId,
      title,
      metadata: {
        author: state.user?.fullName || state.user?.user || "Пользователь",
        createdAt: now.toISOString(),
        description: createDocDescInput.value.trim() || `Создан из шаблона ${source.id}`,
        version: 1,
        templateSource: source.metadata?.templateSource || source.id
      },
      content: cloned.content || {},
      settings: cloned.settings || {}
    };

    submitCreateDocBtn.disabled = true;
    submitCreateDocBtn.textContent = "Создание...";

    try {
      const resp = await apiFetch("/api/documents", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(newDoc)
      });
      const txt = await resp.text();
      let payload = null;
      try { payload = txt ? JSON.parse(txt) : null; } catch { /* non-json */ }

      if (!resp.ok) {
        throw new Error(payload?.error || `HTTP ${resp.status}`);
      }

      closeCreateDocModal();
      exitEditModeState();

      // Switch to Documents tab and open the new document immediately
      state.mode = "documents";
      state.search = "";
      searchInput.value = "";
      modeDocumentsBtn.classList.add("active");
      modeTemplatesBtn.classList.remove("active");

      await Promise.all([
        loadCategoriesAndCounts({ skipActiveList: true }),
        loadList(payload?.id || docId)
      ]);
      showToast(`Документ «${title}» создан в БД (v1).`);
    } catch (err) {
      if (err.message !== "Unauthorized") {
        createDocError.textContent = `Ошибка создания документа: ${err.message}`;
        createDocError.classList.remove("hidden");
      }
    } finally {
      submitCreateDocBtn.disabled = false;
      submitCreateDocBtn.textContent = "Создать документ";
    }
  });

  // Toolbar view/zoom/edit/export listeners
  viewVisualBtn.addEventListener("click", () => { state.viewMode = "visual"; applyViewMode(); });
  viewJsonBtn.addEventListener("click", () => { state.viewMode = "json"; applyViewMode(); });
  jsonFullBtn.addEventListener("click", () => { state.jsonSubMode = "full"; applyJsonSubMode(); });
  jsonDbColsBtn.addEventListener("click", () => { state.jsonSubMode = "columns"; applyJsonSubMode(); });

  zoomOutBtn.addEventListener("click", () => {
    if (state.zoomIdx > 0) { state.zoomIdx--; applyZoom(); }
  });
  zoomInBtn.addEventListener("click", () => {
    if (state.zoomIdx < ZOOM_LEVELS.length - 1) { state.zoomIdx++; applyZoom(); }
  });

  toggleFieldsInput.addEventListener("change", () => {
    state.showFields = toggleFieldsInput.checked;
    applyFieldsVisibility();
  });
  toggleHfInput.addEventListener("change", () => {
    state.showHeadersFooters = toggleHfInput.checked;
    applyHfVisibility();
  });

  editToggleBtn.addEventListener("click", enterEditMode);
  saveEditBtn.addEventListener("click", saveEdits);
  cancelEditBtn.addEventListener("click", cancelEditMode);
  exportDocxBtn.addEventListener("click", exportCurrentToDocx);

  // Formatting toolbar listeners (preventDefault on mousedown keeps focus inside active paragraph)
  fmtStyleSelect.addEventListener("change", () => applyParagraphStyleFromToolbar(fmtStyleSelect.value));
  fmtBoldBtn.addEventListener("mousedown", (e) => { e.preventDefault(); toggleParagraphRunPropFromToolbar("bold"); });
  fmtItalicBtn.addEventListener("mousedown", (e) => { e.preventDefault(); toggleParagraphRunPropFromToolbar("italic"); });
  fmtAlignBtns.forEach(btn => {
    btn.addEventListener("mousedown", (e) => {
      e.preventDefault();
      applyParagraphAlignmentFromToolbar(btn.dataset.align);
    });
  });
  fmtInsertFormulaBtn.addEventListener("click", insertFormulaIntoDraft);

  document.addEventListener("selectionchange", () => {
    if (!state.isEditing || !state.activePara?.editSpan) return;
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    const range = sel.getRangeAt(0);
    if (state.activePara.editSpan.contains(range.startContainer) && state.activePara.editSpan.contains(range.endContainer)) {
      syncFormatBarWithActiveParagraph();
    }
  });

  editTitleInput.addEventListener("input", () => {
    if (!state.isEditing || !state.draft) return;
    topbarDocTitle.textContent = editTitleInput.value || state.draft.id;
    markDirty();
  });
  editDescInput.addEventListener("input", () => {
    if (!state.isEditing || !state.draft) return;
    markDirty();
  });

  printBtn.addEventListener("click", () => {
    state.viewMode = "visual";
    applyViewMode();
    window.print();
  });

  copyJsonBtn.addEventListener("click", async () => {
    const item = getJsonSnapshotItem();
    if (!item) return;
    try {
      await navigator.clipboard.writeText(JSON.stringify(item, null, 2));
      const orig = copyJsonBtn.textContent;
      copyJsonBtn.textContent = "Скопировано";
      setTimeout(() => { copyJsonBtn.textContent = orig; }, 1300);
    } catch {
      copyJsonBtn.textContent = "Ошибка";
    }
  });

  downloadJsonBtn.addEventListener("click", () => {
    const item = getJsonSnapshotItem();
    if (!item) return;
    const json = JSON.stringify(item, null, 2);
    const blob = new Blob([json], { type: "application/json;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${item.id || "document"}.json`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  });

  // Import modal listeners
  openImportBtn.addEventListener("click", () => {
    if (!confirmDiscardIfDirty()) return;
    openImportModal();
  });
  closeImportModalBtn.addEventListener("click", closeImportModal);
  cancelImportBtn.addEventListener("click", closeImportModal);
  importModal.querySelector(".modal-backdrop").addEventListener("click", closeImportModal);

  importFileInput.addEventListener("change", () => {
    updateSelectedImportFile(importFileInput.files?.[0] || null);
  });

  dropZone.addEventListener("dragover", (e) => { e.preventDefault(); dropZone.classList.add("dragover"); });
  dropZone.addEventListener("dragleave", () => { dropZone.classList.remove("dragover"); });
  dropZone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropZone.classList.remove("dragover");
    const dropped = e.dataTransfer?.files?.[0];
    if (dropped) {
      const dt = new DataTransfer();
      dt.items.add(dropped);
      importFileInput.files = dt.files;
      updateSelectedImportFile(dropped);
    }
  });

  importForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    importError.textContent = "";
    importError.classList.add("hidden");

    const file = importFileInput.files?.[0];
    if (!file) {
      importError.textContent = "Выберите файл .dotx или .docx.";
      importError.classList.remove("hidden");
      return;
    }

    const lowerName = file.name.toLowerCase();
    if (!lowerName.endsWith(".dotx") && !lowerName.endsWith(".docx")) {
      importError.textContent = "Поддерживаются только файлы с расширением .dotx и .docx.";
      importError.classList.remove("hidden");
      return;
    }

    if (file.size > MAX_IMPORT_BYTES) {
      importError.textContent = "Размер файла превышает допустимый лимит 100 МБ.";
      importError.classList.remove("hidden");
      return;
    }

    const formData = new FormData();
    formData.append("file", file);
    if (importNameInput.value.trim()) formData.append("name", importNameInput.value.trim());
    if (importDescInput.value.trim()) formData.append("description", importDescInput.value.trim());
    if (importCategorySelect.value) formData.append("categoryId", importCategorySelect.value);

    submitImportBtn.disabled = true;
    submitImportBtn.textContent = "Импорт в JSON...";

    try {
      const resp = await apiFetch("/api/templates/import", {
        method: "POST",
        body: formData
      });
      const text = await resp.text();
      let payload = null;
      try { payload = text ? JSON.parse(text) : null; } catch { /* non-json */ }

      if (!resp.ok) {
        throw new Error(payload?.error || `HTTP ${resp.status}`);
      }

      closeImportModal();
      state.mode = "templates";
      state.search = "";
      state.categoryId = "";
      searchInput.value = "";
      categorySelect.value = "";
      modeTemplatesBtn.classList.add("active");
      modeDocumentsBtn.classList.remove("active");

      await Promise.all([
        loadCategoriesAndCounts({ skipActiveList: true }),
        loadList(payload?.id || null)
      ]);
      showToast(`Шаблон «${payload?.name || file.name}» импортирован в БД (только JSON).`);
    } catch (err) {
      if (err.message !== "Unauthorized") {
        importError.textContent = `Ошибка импорта: ${err.message}`;
        importError.classList.remove("hidden");
      }
    } finally {
      submitImportBtn.disabled = false;
      submitImportBtn.textContent = "Импортировать в JSON";
    }
  });

  // Diff modal listeners
  closeDiffModalBtn.addEventListener("click", closeDiffModal);
  closeDiffFooterBtn.addEventListener("click", closeDiffModal);
  applyAutoFixBtn.addEventListener("click", applyAutoFixFromModal);
  diffModal.querySelector(".modal-backdrop").addEventListener("click", closeDiffModal);
  diffReloadBtn.addEventListener("click", () => {
    const v1 = Number(diffFromSelect.value);
    const v2 = Number(diffToSelect.value);
    if (v1 > 0 && v2 > 0) loadAndRenderDiff(v1, v2);
  });
  diffOnlyChangesInput.addEventListener("change", renderDiffContent);

  // Batch Generate modal listeners
  closeBatchModalBtn.addEventListener("click", closeBatchModal);
  cancelBatchBtn.addEventListener("click", closeBatchModal);
  batchModal.querySelector(".modal-backdrop").addEventListener("click", closeBatchModal);
  batchTabJsonBtn.addEventListener("click", () => setBatchInputMode("json"));
  batchTabCsvBtn.addEventListener("click", () => setBatchInputMode("csv"));
  batchJsonInput.addEventListener("input", parseBatchJsonAndPreview);
  batchDownloadSampleCsvBtn.addEventListener("click", downloadSampleCsv);

  batchCsvFileInput.addEventListener("change", () => {
    handleBatchCsvFile(batchCsvFileInput.files?.[0] || null);
  });
  batchCsvDropZone.addEventListener("dragover", (e) => { e.preventDefault(); batchCsvDropZone.classList.add("dragover"); });
  batchCsvDropZone.addEventListener("dragleave", () => { batchCsvDropZone.classList.remove("dragover"); });
  batchCsvDropZone.addEventListener("drop", (e) => {
    e.preventDefault();
    batchCsvDropZone.classList.remove("dragover");
    const dropped = e.dataTransfer?.files?.[0];
    if (dropped) {
      const dt = new DataTransfer();
      dt.items.add(dropped);
      batchCsvFileInput.files = dt.files;
      handleBatchCsvFile(dropped);
    }
  });

  batchForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    const item = state.selectedItem;
    if (!item || state.mode !== "templates") return;

    if (state.batchMode === "json") {
      parseBatchJsonAndPreview();
    }

    if (!state.batchRows.length || state.batchRows.length > 100) {
      return;
    }

    batchError.textContent = "";
    batchError.classList.add("hidden");
    submitBatchBtn.disabled = true;
    submitBatchBtn.textContent = "Генерация ZIP...";

    try {
      const payload = {
        rows: state.batchRows,
        fileNameTemplate: batchFileNameInput.value.trim() || "{index}_{id}.docx",
        registerDocuments: batchRegisterDocsInput.checked
      };

      const resp = await apiFetch(`/api/templates/${encodeURIComponent(item.id)}/batch-generate`, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Accept": "application/zip"
        },
        body: JSON.stringify(payload)
      });

      if (!resp.ok) {
        const errText = await resp.text();
        let errPayload = null;
        try { errPayload = errText ? JSON.parse(errText) : null; } catch { /* non-json */ }
        throw new Error(errPayload?.error || errText || `HTTP ${resp.status}`);
      }

      const blob = await resp.blob();
      const dlUrl = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = dlUrl;
      a.download = `${item.id}-batch.zip`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(dlUrl);

      const count = state.batchRows.length;
      const registered = batchRegisterDocsInput.checked;
      closeBatchModal();

      if (registered) {
        await loadCategoriesAndCounts({ skipActiveList: true });
      }
      showToast(
        registered
          ? `Сформирован архив ${item.id}-batch.zip (${count} .docx) и зарегистрированы документы в БД.`
          : `Сформирован архив ${item.id}-batch.zip (${count} .docx).`
      );
    } catch (err) {
      if (err.message !== "Unauthorized") {
        batchError.textContent = `Ошибка пакетной генерации: ${err.message}`;
        batchError.classList.remove("hidden");
      }
    } finally {
      submitBatchBtn.disabled = false;
      submitBatchBtn.textContent = "Сформировать и скачать ZIP";
    }
  });

  // Lightbox & keyboard shortcuts
  lightboxCloseBtn.addEventListener("click", closeImageLightbox);
  imgLightbox.querySelector(".lightbox-backdrop").addEventListener("click", closeImageLightbox);

  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") {
      if (!imgLightbox.classList.contains("hidden")) closeImageLightbox();
      else if (!diffModal.classList.contains("hidden")) closeDiffModal();
      else if (!batchModal.classList.contains("hidden")) closeBatchModal();
      else if (!importModal.classList.contains("hidden")) closeImportModal();
      else if (!createDocModal.classList.contains("hidden")) closeCreateDocModal();
    }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s") {
      if (state.isEditing) {
        e.preventDefault();
        saveEdits();
      } else if (state.ccDirty && state.ccDraft) {
        e.preventDefault();
        savePayloadToServer(state.ccDraft);
      }
    }
  });

  async function init() {
    try {
      const saved = JSON.parse(sessionStorage.getItem(STORAGE_KEY) || "null");
      if (saved && saved.apiKey) {
        state.apiKey = saved.apiKey;
        state.user = saved.user || null;
        renderAuthState();
        await Promise.all([
          loadCategoriesAndCounts({ skipActiveList: true }),
          loadList()
        ]);
        return;
      }
    } catch {
      clearSession();
    }
    renderAuthState();
  }

  init();
})();

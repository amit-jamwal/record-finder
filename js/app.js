(function createApp(global, document) {
  "use strict";

  const state = {
    sheetCount: 0,
    currentPage: 1,
    imported: false,
    objectUrl: null,
    searchTimer: 0,
    deferredPwaPrompt: null,
    pwaModalShown: false
  };

  const els = {
    fileInput: document.getElementById("fileInput"),
    dropZone: document.getElementById("dropZone"),
    clearButton: document.getElementById("clearButton"),
    closeButton: document.getElementById("closeButton"),
    searchInput: document.getElementById("searchInput"),
    progressWrap: document.getElementById("progressWrap"),
    progressLabel: document.getElementById("progressLabel"),
    progressValue: document.getElementById("progressValue"),
    progressBar: document.getElementById("progressBar"),
    totalRows: document.getElementById("totalRows"),
    filteredRows: document.getElementById("filteredRows"),
    sheetCount: document.getElementById("sheetCount"),
    prevPage: document.getElementById("prevPage"),
    nextPage: document.getElementById("nextPage"),
    pageStatus: document.getElementById("pageStatus"),
    emptyState: document.getElementById("emptyState"),
    tableWrap: document.getElementById("tableWrap"),
    resultsHeader: document.getElementById("resultsHeader"),
    resultsBody: document.getElementById("resultsBody"),
    pwaModal: document.getElementById("pwaModal"),
    installPwaButton: document.getElementById("installPwaButton"),
    dismissPwaButton: document.getElementById("dismissPwaButton"),
    exitPwaButton: document.getElementById("exitPwaButton")
  };

  /**
   * Formats integers for compact UI statistics.
   * @param {number} value
   * @returns {string}
   */
  function formatNumber(value) {
    return new Intl.NumberFormat().format(value);
  }

  /**
   * Updates the import progress UI with a phase label and percentage.
   * @param {{phase: string, percent: number}} progress
   */
  function setProgress(progress) {
    const percent = Math.min(Math.max(progress.percent || 0, 0), 100);
    els.progressWrap.hidden = false;
    els.progressLabel.textContent = progress.phase || "Working";
    els.progressValue.textContent = `${percent}%`;
    els.progressBar.value = percent;
  }

  /**
   * Enables or disables controls based on whether a workbook is loaded.
   */
  function updateControlState() {
    els.clearButton.disabled = !state.imported;
    els.closeButton.disabled = !state.imported;
    els.searchInput.disabled = !state.imported;
  }

  /**
   * Renders only the active page of results using a document fragment.
   */
  function renderResults() {
    const page = global.SearchIndex.getPage(state.currentPage);
    state.currentPage = page.page || 1;

    els.resultsBody.replaceChildren();
    els.resultsHeader.replaceChildren();

    if (page.rows.length === 0) {
      els.tableWrap.hidden = true;
      els.emptyState.hidden = false;
      els.emptyState.textContent = state.imported ? "No rows match the current search." : "Import a workbook to search matching rows locally.";
    } else {
      const fragment = document.createDocumentFragment();
      const columns = global.SearchIndex.getColumns(page.rows);

      for (const column of columns) {
        const th = document.createElement("th");
        th.scope = "col";
        th.textContent = column;
        els.resultsHeader.append(th);
      }

      for (const row of page.rows) {
        const tr = document.createElement("tr");
        const valuesByHeader = new Map(row.cells.map((cell) => [cell.header, cell.value]));

        for (const column of columns) {
          const td = document.createElement("td");
          td.textContent = valuesByHeader.get(column) ?? "";
          tr.append(td);
        }

        fragment.append(tr);
      }

      els.resultsBody.append(fragment);
      els.tableWrap.hidden = false;
      els.emptyState.hidden = true;
    }

    const totalPages = global.SearchIndex.filteredRows === 0 ? 0 : page.totalPages;
    els.pageStatus.textContent = `Page ${global.SearchIndex.filteredRows === 0 ? 0 : page.page} of ${totalPages}`;
    els.prevPage.disabled = !state.imported || page.page <= 1 || global.SearchIndex.filteredRows === 0;
    els.nextPage.disabled = !state.imported || page.page >= page.totalPages || global.SearchIndex.filteredRows === 0;
  }

  /**
   * Refreshes all counters and visible result rows.
   */
  function refreshView() {
    els.totalRows.textContent = formatNumber(global.SearchIndex.totalRows);
    els.filteredRows.textContent = formatNumber(global.SearchIndex.filteredRows);
    els.sheetCount.textContent = formatNumber(state.sheetCount);
    updateControlState();
    renderResults();
  }

  /**
   * Clears every in-memory workbook, search, file, and export reference.
   */
  function clearAll() {
    clearTimeout(state.searchTimer);
    global.ExcelImporter.clearWorkbook();
    global.SearchIndex.clearIndex();

    if (state.objectUrl) {
      URL.revokeObjectURL(state.objectUrl);
    }

    state.sheetCount = 0;
    state.currentPage = 1;
    state.imported = false;
    state.objectUrl = null;
    state.searchTimer = 0;

    els.fileInput.value = "";
    els.searchInput.value = "";
    els.progressWrap.hidden = true;
    refreshView();
  }

  /**
   * Validates and imports an Excel file into the in-memory search index.
   * @param {File} file
   */
  async function importFile(file) {
    if (!file) {
      return;
    }

    if (!/\.(xlsx|xls)$/i.test(file.name)) {
      els.emptyState.textContent = "Select a .xlsx or .xls workbook.";
      return;
    }

    clearAll();
    els.fileInput.disabled = true;
    els.dropZone.setAttribute("aria-busy", "true");

    try {
      const result = await global.ExcelImporter.importWorkbook(file, setProgress);
      await global.SearchIndex.buildIndex(result.rows, result.headers, setProgress);
      setProgress({ phase: "Import complete", percent: 100 });
      state.sheetCount = result.sheetCount;
      state.currentPage = 1;
      state.imported = true;
      els.searchInput.focus();
      refreshView();
    } catch (error) {
      clearAll();
      els.emptyState.textContent = error.message || "Unable to import this workbook.";
    } finally {
      els.fileInput.disabled = false;
      els.dropZone.removeAttribute("aria-busy");
      setTimeout(() => {
        if (state.imported) {
          els.progressWrap.hidden = true;
        }
      }, 600);
    }
  }

  /**
   * Debounces search input and filters the existing in-memory index.
   */
  function handleSearchInput() {
    clearTimeout(state.searchTimer);
    state.searchTimer = setTimeout(() => {
      global.SearchIndex.search(els.searchInput.value);
      state.currentPage = 1;
      refreshView();
    }, 180);
  }

  function shouldShowPwaPrompt() {
    const alreadyInstalled = window.matchMedia("(display-mode: standalone)").matches || window.navigator.standalone;
    return !alreadyInstalled && !sessionStorage.getItem("pwa-prompt-dismissed");
  }

  function showPwaPrompt() {
    if (!shouldShowPwaPrompt() || state.pwaModalShown) {
      return;
    }

    state.pwaModalShown = true;
    els.pwaModal.hidden = false;
    document.body.classList.add("modal-open");
  }

  function hidePwaPrompt() {
    state.pwaModalShown = false;
    els.pwaModal.hidden = true;
    document.body.classList.remove("modal-open");
  }

  async function installPwa() {
    if (!state.deferredPwaPrompt) {
      hidePwaPrompt();
      return;
    }

    try {
      state.deferredPwaPrompt.prompt();
      await state.deferredPwaPrompt.userChoice;
    } catch (error) {
      // Ignore prompt failures and keep the modal dismissible.
    } finally {
      state.deferredPwaPrompt = null;
      hidePwaPrompt();
    }
  }

  function exitPwa() {
    sessionStorage.setItem("pwa-prompt-dismissed", "true");
    hidePwaPrompt();

    if (typeof navigator.app?.exitApp === "function") {
      navigator.app.exitApp();
    } else if (typeof window.close === "function") {
      window.close();
    }
  }

  /**
   * Registers the service worker without calling fetch from application code.
   */
  function registerServiceWorker() {
    if ("serviceWorker" in navigator) {
      navigator.serviceWorker.register("service-worker.js").catch(() => {
        // Offline support is progressive; the app still works as a static local page.
      });
    }
  }

  els.fileInput.addEventListener("change", () => importFile(els.fileInput.files[0]));
  els.clearButton.addEventListener("click", clearAll);
  els.closeButton.addEventListener("click", () => {
    clearAll();
    if (typeof window.close === "function") {
      window.close();
    }
  });
  els.searchInput.addEventListener("input", handleSearchInput);
  els.installPwaButton.addEventListener("click", installPwa);
  els.dismissPwaButton.addEventListener("click", () => {
    sessionStorage.setItem("pwa-prompt-dismissed", "true");
    hidePwaPrompt();
  });
  els.exitPwaButton.addEventListener("click", exitPwa);
  els.pwaModal.addEventListener("click", (event) => {
    if (event.target.dataset.close === "true") {
      sessionStorage.setItem("pwa-prompt-dismissed", "true");
      hidePwaPrompt();
    }
  });
  els.prevPage.addEventListener("click", () => {
    state.currentPage -= 1;
    renderResults();
  });
  els.nextPage.addEventListener("click", () => {
    state.currentPage += 1;
    renderResults();
  });

  els.dropZone.addEventListener("dragover", (event) => {
    event.preventDefault();
    els.dropZone.classList.add("is-dragging");
  });

  els.dropZone.addEventListener("dragleave", () => {
    els.dropZone.classList.remove("is-dragging");
  });

  els.dropZone.addEventListener("drop", (event) => {
    event.preventDefault();
    els.dropZone.classList.remove("is-dragging");
    importFile(event.dataTransfer.files[0]);
  });

  window.addEventListener("beforeunload", clearAll);
  window.addEventListener("pagehide", clearAll);
  window.addEventListener("beforeinstallprompt", (event) => {
    event.preventDefault();
    state.deferredPwaPrompt = event;
    window.setTimeout(showPwaPrompt, 1200);
  });
  window.addEventListener("appinstalled", () => {
    state.deferredPwaPrompt = null;
    sessionStorage.setItem("pwa-prompt-dismissed", "true");
    hidePwaPrompt();
  });

  global.SecurityGuards?.onCleanup(clearAll);
  refreshView();
  registerServiceWorker();
})(window, document);

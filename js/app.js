(function createApp(global, document) {
  "use strict";

  const state = {
    sheetCount: 0,
    currentPage: 1,
    imported: false,
    objectUrl: null,
    searchTimer: 0
  };

  const els = {
    fileInput: document.getElementById("fileInput"),
    dropZone: document.getElementById("dropZone"),
    clearButton: document.getElementById("clearButton"),
    exportButton: document.getElementById("exportButton"),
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
    resultsBody: document.getElementById("resultsBody")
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
    els.exportButton.disabled = !state.imported || global.SearchIndex.filteredRows === 0;
    els.searchInput.disabled = !state.imported;
  }

  /**
   * Renders only the active page of results using a document fragment.
   */
  function renderResults() {
    const page = global.SearchIndex.getPage(state.currentPage);
    state.currentPage = page.page || 1;

    els.resultsBody.replaceChildren();

    if (page.rows.length === 0) {
      els.tableWrap.hidden = true;
      els.emptyState.hidden = false;
      els.emptyState.textContent = state.imported ? "No rows match the current search." : "Import a workbook to search matching rows locally.";
    } else {
      const fragment = document.createDocumentFragment();

      for (const row of page.rows) {
        const tr = document.createElement("tr");
        const sheetCell = document.createElement("td");
        const rowCell = document.createElement("td");
        const dataCell = document.createElement("td");
        const cellList = document.createElement("div");

        sheetCell.className = "sheet-cell";
        rowCell.className = "row-cell";
        cellList.className = "cell-list";

        sheetCell.textContent = row.sheet;
        rowCell.textContent = row.rowNumber;

        for (const cell of row.cells) {
          if (cell.value === "") {
            continue;
          }

          const item = document.createElement("span");
          item.textContent = `${cell.header}: ${cell.value}`;
          cellList.append(item);
        }

        dataCell.append(cellList);
        tr.append(sheetCell, rowCell, dataCell);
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
      await global.SearchIndex.buildIndex(result.rows, setProgress);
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

  /**
   * Downloads the current filtered result set as a temporary CSV Blob.
   */
  function exportCsv() {
    if (!state.imported || global.SearchIndex.filteredRows === 0) {
      return;
    }

    if (state.objectUrl) {
      URL.revokeObjectURL(state.objectUrl);
    }

    const blob = global.SearchIndex.exportFilteredCsv();
    state.objectUrl = URL.createObjectURL(blob);

    const link = document.createElement("a");
    link.href = state.objectUrl;
    link.download = "filtered-results.csv";
    link.rel = "noopener";
    document.body.append(link);
    link.click();
    link.remove();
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
  els.searchInput.addEventListener("input", handleSearchInput);
  els.exportButton.addEventListener("click", exportCsv);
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

  global.SecurityGuards?.onCleanup(clearAll);
  refreshView();
  registerServiceWorker();
})(window, document);

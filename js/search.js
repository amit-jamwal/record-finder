(function createSearchModule(global) {
  "use strict";

  const PAGE_SIZE = 50;
  const MIN_GRAM_LENGTH = 3;
  const BUILD_CHUNK_SIZE = 2_500;

  let indexedRows = [];
  let filteredRows = [];
  let indexedColumns = [];
  let trigramIndex = new Map();

  /**
   * Yields to the browser so large index builds do not freeze the UI completely.
   * @returns {Promise<void>}
   */
  function yieldToBrowser() {
    return new Promise((resolve) => setTimeout(resolve, 0));
  }

  /**
   * Returns unique overlapping trigrams for a normalized search string.
   * @param {string} text
   * @returns {string[]}
   */
  function getTrigrams(text) {
    if (text.length < MIN_GRAM_LENGTH) {
      return [];
    }

    const grams = new Set();
    for (let index = 0; index <= text.length - MIN_GRAM_LENGTH; index += 1) {
      grams.add(text.slice(index, index + MIN_GRAM_LENGTH));
    }

    return [...grams];
  }

  /**
   * Adds one row to the trigram inverted index.
   * @param {{id: number, haystack: string}} row
   */
  function indexRow(row) {
    for (const gram of getTrigrams(row.haystack)) {
      let posting = trigramIndex.get(gram);
      if (!posting) {
        posting = [];
        trigramIndex.set(gram, posting);
      }

      posting.push(row.id);
    }
  }

  /**
   * Intersects sorted posting lists, starting with the smallest list.
   * @param {number[][]} postingLists
   * @returns {number[]}
   */
  function intersectPostingLists(postingLists) {
    if (postingLists.length === 0) {
      return [];
    }

    const lists = postingLists.slice().sort((a, b) => a.length - b.length);
    let candidates = lists[0];

    for (let listIndex = 1; listIndex < lists.length && candidates.length > 0; listIndex += 1) {
      const next = lists[listIndex];
      const merged = [];
      let left = 0;
      let right = 0;

      while (left < candidates.length && right < next.length) {
        const leftValue = candidates[left];
        const rightValue = next[right];

        if (leftValue === rightValue) {
          merged.push(leftValue);
          left += 1;
          right += 1;
        } else if (leftValue < rightValue) {
          left += 1;
        } else {
          right += 1;
        }
      }

      candidates = merged;
    }

    return candidates;
  }

  /**
   * Stores imported rows in memory and builds a trigram inverted index in chunks.
   * @param {Array} rows
   * @param {string[]} columns
   * @param {(progress: {phase: string, percent: number}) => void} onProgress
   * @returns {Promise<void>}
   */
  async function buildIndex(rows, columns = [], onProgress = () => {}) {
    if (typeof columns === "function") {
      onProgress = columns;
      columns = [];
    }

    indexedRows = Array.isArray(rows) ? rows : [];
    filteredRows = indexedRows;
    indexedColumns = Array.isArray(columns) ? columns : [];
    trigramIndex = new Map();

    for (let index = 0; index < indexedRows.length; index += 1) {
      indexRow(indexedRows[index]);

      if (index > 0 && index % BUILD_CHUNK_SIZE === 0) {
        const percent = 95 + Math.round((index / Math.max(indexedRows.length, 1)) * 4);
        onProgress({ phase: "Building search index", percent });
        await yieldToBrowser();
      }
    }

    onProgress({ phase: "Search index ready", percent: 99 });
  }

  /**
   * Performs a case-insensitive substring search using trigram candidates.
   * @param {string} query
   * @returns {Array}
   */
  function search(query) {
    const needle = query.trim().toLowerCase();

    if (!needle) {
      filteredRows = indexedRows;
      return filteredRows;
    }

    if (needle.length >= MIN_GRAM_LENGTH) {
      const postingLists = getTrigrams(needle).map((gram) => trigramIndex.get(gram) || []);
      if (postingLists.some((posting) => posting.length === 0)) {
        filteredRows = [];
        return filteredRows;
      }

      filteredRows = intersectPostingLists(postingLists)
        .map((rowId) => indexedRows[rowId])
        .filter((row) => row?.haystack.includes(needle));
      return filteredRows;
    }

    const matches = [];
    for (let index = 0; index < indexedRows.length; index += 1) {
      const row = indexedRows[index];
      if (row.haystack.includes(needle)) {
        matches.push(row);
      }
    }

    filteredRows = matches;
    return filteredRows;
  }

  /**
   * Returns one 100-row page from the current filtered result set.
   * @param {number} page
   * @returns {{rows: Array, totalPages: number, page: number}}
   */
  function getPage(page) {
    const totalPages = Math.max(1, Math.ceil(filteredRows.length / PAGE_SIZE));
    const safePage = Math.min(Math.max(page, 1), totalPages);
    const start = (safePage - 1) * PAGE_SIZE;

    return {
      rows: filteredRows.slice(start, start + PAGE_SIZE),
      totalPages,
      page: filteredRows.length === 0 ? 0 : safePage
    };
  }

  /**
   * Returns the union of column headers from the provided rows.
   * @param {Array} rows
   * @returns {string[]}
   */
  function getColumns(rows = indexedRows) {
    const columns = indexedColumns.length > 0 ? indexedColumns.slice() : [];
    const seen = new Set(columns);

    for (const row of rows) {
      for (const cell of row?.cells || []) {
        if (cell?.header && !seen.has(cell.header)) {
          columns.push(cell.header);
          seen.add(cell.header);
        }
      }
    }

    return columns;
  }

  /**
   * Escapes a value for RFC 4180-compatible CSV output.
   * @param {string} value
   * @returns {string}
   */
  function csvEscape(value) {
    const text = String(value ?? "");
    return /[",\r\n]/.test(text) ? `"${text.replaceAll("\"", "\"\"")}"` : text;
  }

  /**
   * Creates a CSV Blob from the current filtered result set.
   * @returns {Blob}
   */
  function exportFilteredCsv() {
    const lines = ["Sheet,Row,Column,Value"];

    for (const row of filteredRows) {
      for (const cell of row.cells) {
        lines.push([
          csvEscape(row.sheet),
          csvEscape(row.rowNumber),
          csvEscape(cell.header),
          csvEscape(cell.value)
        ].join(","));
      }
    }

    return new Blob([lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
  }

  /**
   * Clears indexed and filtered row references.
   */
  function clearIndex() {
    indexedRows = [];
    filteredRows = [];
    indexedColumns = [];
    trigramIndex = new Map();
  }

  global.SearchIndex = Object.freeze({
    PAGE_SIZE,
    buildIndex,
    search,
    getPage,
    getColumns,
    exportFilteredCsv,
    clearIndex,
    get totalRows() {
      return indexedRows.length;
    },
    get filteredRows() {
      return filteredRows.length;
    },
    get columns() {
      return indexedColumns.slice();
    }
  });

  global.SecurityGuards?.onCleanup(clearIndex);
})(window);

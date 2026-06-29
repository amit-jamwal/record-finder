(function enforcePrivacyGuards() {
  "use strict";

  const blocked = (name) => () => {
    throw new Error(`${name} is disabled: this app is local-only and offline-only.`);
  };

  /**
   * Replaces a browser API with a throwing stub when the property is configurable.
   * @param {object} target
   * @param {string} name
   */
  function blockApi(target, name) {
    try {
      Object.defineProperty(target, name, { configurable: false, writable: false, value: blocked(name) });
    } catch {
      try {
        target[name] = blocked(name);
      } catch {
        // Some host APIs are non-configurable; CSP remains the hard network boundary.
      }
    }
  }

  /**
   * Disables optional library helpers that can create or write workbook data.
   * The app only needs read/parse/search behavior.
   */
  function blockWorkbookEditingApis() {
    if (!window.XLSX) {
      return;
    }

    for (const name of ["write", "writeFile", "writeFileSync", "writeFileAsync", "writeXLSX", "writeFileXLSX"]) {
      if (name in window.XLSX) {
        blockApi(window.XLSX, name);
      }
    }

    if (!window.XLSX.utils) {
      return;
    }

    for (const name of [
      "aoa_to_sheet",
      "json_to_sheet",
      "table_to_sheet",
      "table_to_book",
      "book_new",
      "book_append_sheet",
      "book_set_sheet_visibility",
      "sheet_add_aoa",
      "sheet_add_json",
      "sheet_add_dom",
      "sheet_get_cell",
      "cell_set_number_format",
      "cell_set_hyperlink",
      "cell_set_internal_link",
      "cell_add_comment",
      "sheet_set_array_formula"
    ]) {
      if (name in window.XLSX.utils) {
        blockApi(window.XLSX.utils, name);
      }
    }
  }

  // Block application-level network APIs even if future code accidentally calls them.
  blockApi(window, "fetch");
  blockApi(window, "XMLHttpRequest");
  blockApi(window, "WebSocket");
  blockApi(navigator, "sendBeacon");
  blockApi(document, "execCommand");
  blockWorkbookEditingApis();

  // Disable common persistence APIs from application code.
  for (const storageName of ["localStorage", "sessionStorage"]) {
    try {
      const storage = window[storageName];
      for (const method of ["getItem", "setItem", "removeItem", "clear", "key"]) {
        storage[method] = blocked(`${storageName}.${method}`);
      }
    } catch {
      // Some browsers already deny storage access under strict privacy settings.
    }
  }

  // Expose a small lifecycle registry so modules can release in-memory references.
  const cleanupCallbacks = new Set();

  window.SecurityGuards = Object.freeze({
    /**
     * Registers a cleanup callback that runs before page unload or explicit clear.
     * @param {Function} callback
     */
    onCleanup(callback) {
      if (typeof callback === "function") {
        cleanupCallbacks.add(callback);
      }
    },

    /**
     * Runs all registered cleanup callbacks and keeps failures isolated.
     */
    cleanup() {
      for (const callback of cleanupCallbacks) {
        try {
          callback();
        } catch {
          // Cleanup should continue even if one module has already released state.
        }
      }
    }
  });

  window.addEventListener("pagehide", () => window.SecurityGuards.cleanup());
  window.addEventListener("beforeunload", () => window.SecurityGuards.cleanup());
})();

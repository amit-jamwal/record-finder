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

  // Block application-level network APIs even if future code accidentally calls them.
  blockApi(window, "fetch");
  blockApi(window, "XMLHttpRequest");
  blockApi(window, "WebSocket");
  blockApi(navigator, "sendBeacon");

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

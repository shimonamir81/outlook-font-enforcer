/* global Office, localStorage */
(function () {
  "use strict";

  const VERSION = "1.1.0";
  const STORAGE_KEY = "sfe.targetFont";
  const LAST_RUN_KEY = "sfe.lastRun";
  const DEFAULT_FONT = "Calibri";

  Office.onReady(function (info) {
    if (info.host !== Office.HostType.Outlook) return;

    const input = document.getElementById("fontInput");
    const saveButton = document.getElementById("saveButton");
    const status = document.getElementById("status");
    const preview = document.getElementById("preview");
    const diagnostic = document.getElementById("diagnostic");
    const version = document.getElementById("version");

    if (version) version.textContent = "v" + VERSION;

    const initial = getSavedFont();
    input.value = initial;
    updatePreview(initial);
    updateDiagnostic();

    input.addEventListener("input", function () {
      updatePreview(sanitizeFontName(input.value) || DEFAULT_FONT);
      status.textContent = "";
    });

    saveButton.addEventListener("click", function () {
      const font = sanitizeFontName(input.value) || DEFAULT_FONT;
      input.value = font;
      updatePreview(font);

      try {
        localStorage.setItem(STORAGE_KEY, font);
      } catch (e) {
        // Roaming settings below remain the durable fallback.
      }

      Office.context.roamingSettings.set("targetFont", font);
      Office.context.roamingSettings.saveAsync(function (result) {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          status.textContent = "Saved. Outgoing target font: " + font;
          status.className = "status success";
        } else {
          status.textContent = "Could not save the setting. Please try again.";
          status.className = "status error";
        }
      });
    });

    function updatePreview(font) {
      preview.style.fontFamily = '"' + font.replace(/"/g, "") + '", "Segoe UI", Arial, sans-serif';
    }

    function updateDiagnostic() {
      if (!diagnostic) return;
      let last = null;
      try {
        last = JSON.parse(localStorage.getItem(LAST_RUN_KEY) || "null");
      } catch (e) {
        last = null;
      }

      if (!last) {
        diagnostic.textContent = "No automatic send run recorded yet.";
        return;
      }

      const parts = [];
      parts.push("Status: " + (last.status || "unknown"));
      if (last.composeType) parts.push("Mode: " + last.composeType);
      if (last.font) parts.push("Font: " + last.font);
      if (last.method) parts.push("Method: " + last.method);
      if (last.time) parts.push("Time: " + last.time);
      if (last.error) parts.push("Error: " + last.error);
      diagnostic.textContent = parts.join(" | ");
    }
  });

  function getSavedFont() {
    let value = "";
    try {
      value = localStorage.getItem(STORAGE_KEY) || "";
    } catch (e) {
      // Ignore and use roaming settings.
    }

    if (!value && Office.context.roamingSettings) {
      value = Office.context.roamingSettings.get("targetFont") || "";
    }

    return sanitizeFontName(value) || DEFAULT_FONT;
  }

  function sanitizeFontName(value) {
    return String(value || "")
      .replace(/[<>;{}\\\r\n]/g, "")
      .replace(/["']/g, "")
      .trim()
      .slice(0, 80);
  }
})();

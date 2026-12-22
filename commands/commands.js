/* global Office, DOMParser, localStorage */
(function () {
  "use strict";

  const VERSION = "1.1.0";
  const STORAGE_KEY = "sfe.targetFont";
  const LAST_RUN_KEY = "sfe.lastRun";
  const DEFAULT_FONT = "Calibri";
  const NOTIFICATION_KEY = "SFE_SendBlocked";
  const STYLE_MARKER = "sfe-font-style-v2";
  const WRAPPER_CLASS = "sfe-authored-content-v2";

  class SafeBlockError extends Error {
    constructor(message) {
      super(message);
      this.name = "SafeBlockError";
    }
  }

  // ItemSend handlers must exist in the global namespace when Office initializes.
  window.enforceFontOnSend = function enforceFontOnSend(event) {
    let completed = false;

    function finish(allowEvent) {
      if (completed) return;
      completed = true;
      event.completed({ allowEvent: allowEvent });
    }

    recordRun({
      version: VERSION,
      status: "started",
      time: new Date().toISOString()
    });

    runEnforcement()
      .then(function (details) {
        recordRun(Object.assign({
          version: VERSION,
          status: "success",
          time: new Date().toISOString()
        }, details || {}));
        finish(true);
      })
      .catch(function (error) {
        const message = error instanceof SafeBlockError
          ? error.message
          : "Font Enforcer could not safely apply the selected target font. The message was not sent.";

        recordRun({
          version: VERSION,
          status: "blocked",
          time: new Date().toISOString(),
          error: message
        });

        showError(message)
          .catch(function () { /* Notification is best effort. */ })
          .finally(function () {
            finish(false);
          });
      });
  };

  // Keep Office initialization explicit for the ItemSend function-file runtime.
  Office.initialize = function () {};

  async function runEnforcement() {
    const item = Office.context.mailbox.item;
    if (!item || !item.body) {
      throw new SafeBlockError("Font Enforcer could not access this message body, so the message was not sent.");
    }

    await clearErrorNotification();

    const composeInfo = await getComposeType(item);
    if (String(composeInfo.coercionType || "").toLowerCase() !== "html") {
      throw new SafeBlockError("Font Enforcer requires an HTML message. Switch the message format to HTML, then send again.");
    }

    const targetFont = getTargetFont();
    const composeType = String(composeInfo.composeType || "");

    if (composeType === "newMail") {
      return enforceNewMail(item, targetFont);
    }

    if (composeType === "reply") {
      return enforceReply(item, targetFont);
    }

    if (composeType === "forward") {
      return enforceForward(item, targetFont);
    }

    throw new SafeBlockError("Font Enforcer could not identify this compose mode, so the message was not sent.");
  }

  async function enforceNewMail(item, targetFont) {
    const fullHtml = await getBodyHtml(item);
    const transformed = transformAuthoredHtml(fullHtml, targetFont);

    // A new message has no quoted history. setAsync is therefore the strongest way to
    // enforce the target font instead of relying on a body-level stylesheet surviving send.
    await setBodyHtml(item, transformed);

    return {
      composeType: "newMail",
      font: targetFont,
      method: "setAsync-full-new-message",
      hadImages: containsImageLikeContent(fullHtml)
    };
  }

  async function enforceReply(item, targetFont) {
    requireHostConfig();

    const currentReply = await getBodyHtml(item, Office.MailboxEnums.BodyMode.HostConfig);

    if (containsHistoryMarker(currentReply)) {
      throw new SafeBlockError(
        "Outlook returned conversation history together with your reply. Keep Outlook in conversation mode, reopen the draft, and send again."
      );
    }

    const transformed = transformAuthoredHtml(currentReply, targetFont);
    await setReplyHtml(item, transformed);

    return {
      composeType: "reply",
      font: targetFont,
      method: "setAsync-HostConfig-current-reply",
      hadImages: containsImageLikeContent(currentReply)
    };
  }

  async function enforceForward(item, targetFont) {
    // Microsoft documents BodyMode.HostConfig for replies, not forwards. Rewriting a
    // forward's full body is not acceptable because quoted inline images can be damaged.
    // Keep the forward path non-destructive: target only Outlook's authored-content markers.
    const fullHtml = await getBodyHtml(item);
    const historyIndex = findHistoryBoundary(fullHtml);
    const currentHtml = historyIndex >= 0 ? fullHtml.slice(0, historyIndex) : fullHtml;
    const historyHtml = historyIndex >= 0 ? fullHtml.slice(historyIndex) : "";

    ensureSelectiveCssIsSafe(currentHtml, historyHtml);
    await injectStyleOnce(item, fullHtml, buildSelectiveStyle(targetFont), targetFont);

    return {
      composeType: "forward",
      font: targetFont,
      method: "prependAsync-selective-css-no-history-rewrite",
      hadImages: containsImageLikeContent(historyHtml)
    };
  }

  function requireHostConfig() {
    if (!Office.MailboxEnums || !Office.MailboxEnums.BodyMode || Office.MailboxEnums.BodyMode.HostConfig === undefined) {
      throw new SafeBlockError("This Outlook build does not expose safe current-reply isolation. Update new Outlook and try again.");
    }
  }

  function transformAuthoredHtml(html, targetFont) {
    const doc = parseHtml(html);
    const family = cssFontFamily(targetFont);
    const fontName = cssString(targetFont);

    // Add a stylesheet with !important as the primary supported formatting mechanism.
    const style = doc.createElement("style");
    style.id = STYLE_MARKER;
    style.setAttribute("data-sfe-font", targetFont);
    style.textContent = [
      "." + WRAPPER_CLASS + ", ." + WRAPPER_CLASS + " * {",
      "font-family:" + family + " !important;",
      "mso-ascii-font-family:\"" + fontName + "\" !important;",
      "mso-hansi-font-family:\"" + fontName + "\" !important;",
      "mso-bidi-font-family:\"" + fontName + "\" !important;",
      "}"
    ].join("");

    const wrapper = doc.createElement("div");
    wrapper.className = WRAPPER_CLASS;
    wrapper.setAttribute("data-sfe-version", VERSION);
    wrapper.setAttribute("data-sfe-font", targetFont);

    // Move the fragment nodes into one scoped wrapper without touching image src values.
    while (doc.body.firstChild) {
      wrapper.appendChild(doc.body.firstChild);
    }
    doc.body.appendChild(style);
    doc.body.appendChild(wrapper);

    // New Outlook itself commonly emits inline font-family declarations. The Office.js
    // docs recommend internal CSS, but normalizing existing font-family declarations too
    // makes the result more resilient across receiving clients that discard <style> blocks.
    const all = wrapper.querySelectorAll("*");
    all.forEach(function (el) {
      const tag = String(el.tagName || "").toLowerCase();
      if (tag === "style" || tag === "script" || tag === "meta" || tag === "link") return;

      if (el.hasAttribute("style")) {
        try {
          el.style.setProperty("font-family", targetFont + ", Segoe UI, Arial, sans-serif", "important");
        } catch (e) { /* Leave malformed style attributes unchanged. */ }
      }

      if (tag === "font") {
        el.setAttribute("face", targetFont);
      }
    });

    return doc.body.innerHTML;
  }

  function ensureSelectiveCssIsSafe(currentHtml, historyHtml) {
    const currentDoc = parseHtml(currentHtml);
    const historyDoc = parseHtml(historyHtml);

    if (historyDoc.querySelector(".elementToProof, #Signature")) {
      throw new SafeBlockError(
        "Font Enforcer found ambiguous Outlook formatting markers inside the forwarded history. It did not modify the message, to protect the historical content and images."
      );
    }

    const visibleNodes = getVisibleTextNodes(currentDoc.body);
    const uncovered = visibleNodes.some(function (node) {
      const parent = node.parentElement;
      return parent && !parent.closest(".elementToProof, #Signature");
    });

    if (uncovered) {
      throw new SafeBlockError(
        "Font Enforcer could not safely isolate all newly-authored text from the forwarded history. It did not modify the message."
      );
    }
  }

  function buildSelectiveStyle(targetFont) {
    const family = cssFontFamily(targetFont);
    const f = cssString(targetFont);
    return [
      '<style id="' + STYLE_MARKER + '" data-sfe-font="' + escapeHtmlAttribute(targetFont) + '">',
      '.elementToProof, .elementToProof *, #Signature, #Signature * {',
      'font-family:' + family + ' !important;',
      'mso-ascii-font-family:"' + f + '" !important;',
      'mso-hansi-font-family:"' + f + '" !important;',
      'mso-bidi-font-family:"' + f + '" !important;',
      '}',
      '</style>'
    ].join("");
  }

  async function injectStyleOnce(item, fullHtml, styleHtml, targetFont) {
    const existing = findExistingStyleFont(fullHtml);
    if (existing !== null) {
      if (existing === targetFont) return;
      throw new SafeBlockError(
        "This draft already contains a Font Enforcer rule for '" + existing + "'. Close and reopen the draft, then send again to apply '" + targetFont + "'."
      );
    }

    await prependHtml(item, styleHtml);
  }

  function findExistingStyleFont(html) {
    const doc = parseHtml(html);
    const style = doc.getElementById(STYLE_MARKER);
    return style ? (style.getAttribute("data-sfe-font") || "") : null;
  }

  function containsImageLikeContent(html) {
    return /<img\b|<v:imagedata\b|\bsrc\s*=\s*["']cid:|\bbackground\s*=\s*["']cid:/i.test(html || "");
  }

  function containsHistoryMarker(html) {
    return /\bid\s*=\s*["'](?:x_)?(?:divRplyFwdMsg|appendonsend|OLK_SRC_BODY_SECTION)["']/i.test(html || "") ||
      /\bname\s*=\s*["']_MailOriginal["']/i.test(html || "");
  }

  function findHistoryBoundary(html) {
    const patterns = [
      /\bid\s*=\s*["'](?:x_)?appendonsend["']/ig,
      /\bid\s*=\s*["'](?:x_)?divRplyFwdMsg["']/ig,
      /\bid\s*=\s*["'](?:x_)?OLK_SRC_BODY_SECTION["']/ig,
      /\bname\s*=\s*["']_MailOriginal["']/ig
    ];

    let earliest = -1;
    patterns.forEach(function (pattern) {
      pattern.lastIndex = 0;
      const match = pattern.exec(html || "");
      if (match) {
        const tagStart = html.lastIndexOf("<", match.index);
        const boundary = tagStart >= 0 ? tagStart : match.index;
        if (earliest < 0 || boundary < earliest) earliest = boundary;
      }
    });

    return earliest;
  }

  function getVisibleTextNodes(root) {
    if (!root) return [];
    const nodes = [];
    const owner = root.ownerDocument || document;
    const walker = owner.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
      acceptNode: function (node) {
        const text = (node.nodeValue || "").replace(/\u00a0/g, " ").trim();
        if (!text) return NodeFilter.FILTER_REJECT;
        const parent = node.parentElement;
        if (!parent) return NodeFilter.FILTER_REJECT;
        if (parent.closest("style, script, head, title, meta, link")) return NodeFilter.FILTER_REJECT;
        return NodeFilter.FILTER_ACCEPT;
      }
    });

    let current;
    while ((current = walker.nextNode())) nodes.push(current);
    return nodes;
  }

  function parseHtml(html) {
    return new DOMParser().parseFromString(html || "", "text/html");
  }

  function getTargetFont() {
    let value = "";
    try {
      value = localStorage.getItem(STORAGE_KEY) || "";
    } catch (e) {
      // Ignore storage access errors and fall back to roaming settings.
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

  function cssString(value) {
    return String(value || "").replace(/\\/g, "\\\\").replace(/"/g, '\\"');
  }

  function cssFontFamily(targetFont) {
    return '"' + cssString(targetFont) + '", "Segoe UI", Arial, sans-serif';
  }

  function escapeHtmlAttribute(value) {
    return String(value || "")
      .replace(/&/g, "&amp;")
      .replace(/"/g, "&quot;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");
  }

  function getComposeType(item) {
    return new Promise(function (resolve, reject) {
      if (typeof item.getComposeTypeAsync !== "function") {
        reject(new SafeBlockError("This Outlook build does not support compose-type detection required by Font Enforcer."));
        return;
      }

      item.getComposeTypeAsync(function (result) {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          resolve(result.value);
        } else {
          reject(new SafeBlockError("Font Enforcer could not determine whether this is a new message, reply, or forward."));
        }
      });
    });
  }

  function getBodyHtml(item, bodyMode) {
    return new Promise(function (resolve, reject) {
      const options = {};
      if (bodyMode !== undefined) options.bodyMode = bodyMode;

      item.body.getAsync(Office.CoercionType.Html, options, function (result) {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          resolve(result.value || "");
        } else {
          reject(new SafeBlockError("Font Enforcer could not read the message body safely."));
        }
      });
    });
  }

  function setBodyHtml(item, html) {
    return new Promise(function (resolve, reject) {
      item.body.setAsync(
        html,
        { coercionType: Office.CoercionType.Html },
        function (result) {
          if (result.status === Office.AsyncResultStatus.Succeeded) {
            resolve();
          } else {
            reject(new SafeBlockError("Font Enforcer could not update the new message body, so the message was not sent."));
          }
        }
      );
    });
  }

  function setReplyHtml(item, html) {
    return new Promise(function (resolve, reject) {
      item.body.setAsync(
        html,
        {
          coercionType: Office.CoercionType.Html,
          bodyMode: Office.MailboxEnums.BodyMode.HostConfig
        },
        function (result) {
          if (result.status === Office.AsyncResultStatus.Succeeded) {
            resolve();
          } else {
            reject(new SafeBlockError("Font Enforcer could not update only the current reply, so the message was not sent."));
          }
        }
      );
    });
  }

  function prependHtml(item, html) {
    return new Promise(function (resolve, reject) {
      item.body.prependAsync(
        html,
        { coercionType: Office.CoercionType.Html },
        function (result) {
          if (result.status === Office.AsyncResultStatus.Succeeded) {
            resolve();
          } else {
            reject(new SafeBlockError("Font Enforcer could not add the outgoing font rule safely."));
          }
        }
      );
    });
  }

  function recordRun(details) {
    try {
      localStorage.setItem(LAST_RUN_KEY, JSON.stringify(details || {}));
    } catch (e) {
      // Diagnostics are best effort only.
    }
  }

  function clearErrorNotification() {
    return new Promise(function (resolve) {
      const item = Office.context.mailbox.item;
      if (!item || !item.notificationMessages) {
        resolve();
        return;
      }
      item.notificationMessages.removeAsync(NOTIFICATION_KEY, function () { resolve(); });
    });
  }

  function showError(message) {
    return new Promise(function (resolve) {
      const item = Office.context.mailbox.item;
      if (!item || !item.notificationMessages) {
        resolve();
        return;
      }

      item.notificationMessages.addAsync(
        NOTIFICATION_KEY,
        { type: "errorMessage", message: String(message).slice(0, 150) },
        function () { resolve(); }
      );
    });
  }
})();

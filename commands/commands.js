/* global Office, DOMParser, localStorage */
(function () {
  "use strict";

  const STORAGE_KEY = "sfe.targetFont";
  const DEFAULT_FONT = "Calibri";
  const NOTIFICATION_KEY = "SFE_SendBlocked";
  const STYLE_MARKER = "sfe-font-style-v1";
  const REPLY_WRAPPER = "sfe-current-reply-v1";

  class SafeBlockError extends Error {
    constructor(message) {
      super(message);
      this.name = "SafeBlockError";
    }
  }

  Office.initialize = function () {
    // Required by the ItemSend function-file runtime.
  };

  window.enforceFontOnSend = function enforceFontOnSend(event) {
    let completed = false;

    function finish(allowEvent) {
      if (completed) return;
      completed = true;
      event.completed({ allowEvent: allowEvent });
    }

    runEnforcement()
      .then(function () {
        finish(true);
      })
      .catch(function (error) {
        const message = error instanceof SafeBlockError
          ? error.message
          : "Font Enforcer could not safely apply the selected target font. The message was not sent.";

        showError(message)
          .catch(function () { /* Notification is best effort. */ })
          .finally(function () {
            finish(false);
          });
      });
  };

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
      await enforceNewMail(item, targetFont);
      return;
    }

    if (composeType === "reply") {
      await enforceReply(item, targetFont);
      return;
    }

    if (composeType === "forward") {
      await enforceForward(item, targetFont);
      return;
    }

    throw new SafeBlockError("Font Enforcer could not identify this compose mode, so the message was not sent.");
  }

  async function enforceNewMail(item, targetFont) {
    const fullHtml = await getBodyHtml(item);
    await injectStyleOnce(item, fullHtml, buildWholeMessageStyle(targetFont), targetFont);
  }

  async function enforceReply(item, targetFont) {
    if (!Office.MailboxEnums || !Office.MailboxEnums.BodyMode || !Office.MailboxEnums.BodyMode.HostConfig) {
      throw new SafeBlockError("This Outlook build does not expose safe current-reply isolation. Update new Outlook and try again.");
    }

    const currentReply = await getBodyHtml(item, Office.MailboxEnums.BodyMode.HostConfig);

    if (containsHistoryMarker(currentReply)) {
      throw new SafeBlockError(
        "Outlook returned conversation history together with your reply. Keep Outlook in conversation mode, reopen the draft, and send again."
      );
    }

    // If the current reply contains no images, it is safe to replace only that isolated
    // reply fragment. This is the strongest way to override arbitrary pasted font markup.
    if (!containsImageLikeContent(currentReply)) {
      if (currentReply.indexOf('data-sfe-wrapper="' + REPLY_WRAPPER + '"') !== -1) {
        return;
      }

      const wrappedReply = buildReplyFragment(currentReply, targetFont);
      await setReplyHtml(item, wrappedReply);
      return;
    }

    // A signature logo or pasted image can be part of the current reply. Avoid even an
    // isolated setAsync in that case and use CSS-only targeting instead.
    const fullHtml = await getBodyHtml(item);
    const historyIndex = findHistoryBoundary(fullHtml);
    const historyHtml = historyIndex >= 0 ? fullHtml.slice(historyIndex) : "";

    ensureSelectiveCssIsSafe(currentReply, historyHtml);
    await injectStyleOnce(item, fullHtml, buildSelectiveStyle(targetFont), targetFont);
  }

  async function enforceForward(item, targetFont) {
    const fullHtml = await getBodyHtml(item);
    const historyIndex = findHistoryBoundary(fullHtml);

    // BodyMode.HostConfig is not documented as a forward-isolation API. For forwards we
    // therefore never replace or globally restyle the body. If Outlook exposes no known
    // history boundary, selective targeting must still cover every visible text node;
    // otherwise the send is blocked rather than risking forwarded content.
    const currentHtml = historyIndex >= 0 ? fullHtml.slice(0, historyIndex) : fullHtml;
    const historyHtml = historyIndex >= 0 ? fullHtml.slice(historyIndex) : "";

    ensureSelectiveCssIsSafe(currentHtml, historyHtml);
    await injectStyleOnce(item, fullHtml, buildSelectiveStyle(targetFont), targetFont);
  }

  function ensureSelectiveCssIsSafe(currentHtml, historyHtml) {
    const currentDoc = parseHtml(currentHtml);
    const historyDoc = parseHtml(historyHtml);

    // Outlook currently marks newly-authored content with elementToProof and uses Signature
    // for its signature block. Historical Outlook markup normally gets x_ prefixes. We only
    // use these exact selectors when they are absent from the historical section.
    if (historyDoc.querySelector(".elementToProof, #Signature")) {
      throw new SafeBlockError(
        "Font Enforcer found ambiguous Outlook formatting markers inside the quoted/forwarded history. It did not modify the message, to protect the historical content and images."
      );
    }

    const visibleNodes = getVisibleTextNodes(currentDoc.body);
    const uncovered = visibleNodes.some(function (node) {
      const parent = node.parentElement;
      return parent && !parent.closest(".elementToProof, #Signature");
    });

    if (uncovered) {
      throw new SafeBlockError(
        "Font Enforcer could not safely isolate all newly-authored text from the historical content. It did not modify the message."
      );
    }
  }

  function buildReplyFragment(currentReply, targetFont) {
    const family = cssFontFamily(targetFont);
    const escapedAttribute = escapeHtmlAttribute(targetFont);
    return [
      '<style id="' + STYLE_MARKER + '" data-sfe-font="' + escapedAttribute + '">',
      '.sfe-current-reply, .sfe-current-reply * {',
      'font-family:' + family + ' !important;',
      'mso-ascii-font-family:"' + cssString(targetFont) + '" !important;',
      'mso-hansi-font-family:"' + cssString(targetFont) + '" !important;',
      'mso-bidi-font-family:"' + cssString(targetFont) + '" !important;',
      '}',
      '</style>',
      '<div class="sfe-current-reply" data-sfe-wrapper="' + REPLY_WRAPPER + '">',
      currentReply,
      '</div>'
    ].join("");
  }

  function buildWholeMessageStyle(targetFont) {
    const family = cssFontFamily(targetFont);
    const f = cssString(targetFont);
    return [
      '<style id="' + STYLE_MARKER + '" data-sfe-font="' + escapeHtmlAttribute(targetFont) + '">',
      'body, body * {',
      'font-family:' + family + ' !important;',
      'mso-ascii-font-family:"' + f + '" !important;',
      'mso-hansi-font-family:"' + f + '" !important;',
      'mso-bidi-font-family:"' + f + '" !important;',
      '}',
      '</style>'
    ].join("");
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
    return /\bid\s*=\s*["'](?:x_)?(?:divRplyFwdMsg|appendonsend|OLK_SRC_BODY_SECTION)["']/i.test(html) ||
      /\bname\s*=\s*["']_MailOriginal["']/i.test(html);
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
      const match = pattern.exec(html);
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
      if (bodyMode) options.bodyMode = bodyMode;

      item.body.getAsync(Office.CoercionType.Html, options, function (result) {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          resolve(result.value || "");
        } else {
          reject(new SafeBlockError("Font Enforcer could not read the message body safely."));
        }
      });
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

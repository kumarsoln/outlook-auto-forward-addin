/* global Office */

const STORAGE_KEY = "autoForwardRules";

Office.onReady(() => {
  if (Office.actions && typeof Office.actions.associate === "function") {
    Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
    Office.actions.associate("onMessageAttachmentsChangedHandler", onMessageAttachmentsChangedHandler);
  }
});

function isMobileOutlook() {
  try {
    if (typeof Office !== "undefined" && Office.context) {
      if (
        Office.PlatformType &&
        (Office.context.platform === Office.PlatformType.iOS ||
          Office.context.platform === Office.PlatformType.Android)
      ) {
        return true;
      }
      const diag = Office.context.diagnostics;
      if (diag && /iOS|Android/i.test(String(diag.platform || ""))) {
        return true;
      }
    }
  } catch (e) {}
  try {
    if (typeof navigator !== "undefined" && /iPhone|iPad|iPod|Android/i.test(navigator.userAgent || "")) {
      return true;
    }
  } catch (e) {}
  return false;
}

function getRules() {
  try {
    if (Office.context && Office.context.roamingSettings) {
      const raw = Office.context.roamingSettings.get(STORAGE_KEY);
      if (Array.isArray(raw) && raw.length > 0) return raw;
      if (typeof raw === "string" && raw.trim()) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed) && parsed.length > 0) return parsed;
      }
    }
  } catch (e) {
    // fallback to localStorage
  }

  try {
    const localRaw = localStorage.getItem(STORAGE_KEY);
    if (localRaw) {
      const parsed = JSON.parse(localRaw);
      if (Array.isArray(parsed)) return parsed;
    }
  } catch (e) {
    // ignore
  }
  return [];
}

function stripPrefixes(subject) {
  return (subject || "").replace(/^(fwd|fw|re)\s*:\s*/gi, "").trim();
}

function findMatchingRule(subject, rules) {
  const cleanSubj = stripPrefixes(subject).toLowerCase();
  const fullSubj = (subject || "").toLowerCase();

  return rules.find((rule) => {
    if (!rule || rule.enabled === false) return false;
    const keyword = (rule.matchSubject || "").trim().toLowerCase();
    if (!keyword) return false;

    if (rule.matchType === "exact") {
      return cleanSubj === keyword;
    }
    return fullSubj.includes(keyword) || cleanSubj.includes(keyword);
  });
}

function escapeHtml(text) {
  return (text || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function parseRecipients(recipientsStr) {
  return (recipientsStr || "")
    .split(/[,;]+/)
    .map((s) => s.trim())
    .filter((s) => s.includes("@"))
    .map((email) => ({ emailAddress: email }));
}

function checkIsForward(item, subject) {
  return new Promise((resolve) => {
    if (typeof item.getComposeTypeAsync === "function") {
      item.getComposeTypeAsync((res) => {
        if (res.status === Office.AsyncResultStatus.Succeeded && res.value) {
          const composeType = String(res.value.composeType || "").toLowerCase();
          resolve(composeType === "forward");
        } else {
          resolve(/^(fwd|fw)\s*:/i.test((subject || "").trim()));
        }
      });
    } else {
      resolve(/^(fwd|fw)\s*:/i.test((subject || "").trim()));
    }
  });
}

function isViacomForwardRule(rule) {
  if (!rule || !rule.emailText) return false;
  return /following\s+shots\s+uploaded\s+for\s+review\s*:/i.test(rule.emailText);
}

function isCo3DynamicTemplateRule(rule) {
  if (!rule) return false;
  const matchSubj = (rule.matchSubject || "").toLowerCase();
  const hasCo3Subject = matchSubj.includes("submitting package to co3 tor | mechanical s4");
  const hasPlaceholders = /\{\{(PACKAGE_NAME|SHOT_COUNT|SHOT_LIST)\}\}/i.test(rule.emailText || "");
  return hasCo3Subject || hasPlaceholders;
}

function extractPackageNameFromSubject(subject) {
  const str = (subject || "").trim();
  const lastColon = str.lastIndexOf(":");
  if (lastColon === -1) return "";
  return str.slice(lastColon + 1).trim();
}

function decodeBase64Utf8(base64Str) {
  const binary = atob((base64Str || "").replace(/\s+/g, ""));
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  if (typeof TextDecoder !== "undefined") {
    return new TextDecoder("utf-8").decode(bytes);
  }
  let out = "";
  for (let i = 0; i < bytes.length; i++) {
    out += String.fromCharCode(bytes[i]);
  }
  return out;
}

function parseCsvRows(csvText) {
  const text = (csvText || "").replace(/^\uFEFF/, "");
  const rows = [];
  let row = [];
  let field = "";
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === ",") {
        row.push(field);
        field = "";
      } else if (ch === "\r") {
        if (text[i + 1] === "\n") i++;
        row.push(field);
        if (row.some((c) => c.trim() !== "")) rows.push(row);
        row = [];
        field = "";
      } else if (ch === "\n") {
        row.push(field);
        if (row.some((c) => c.trim() !== "")) rows.push(row);
        row = [];
        field = "";
      } else {
        field += ch;
      }
    }
  }
  row.push(field);
  if (row.some((c) => c.trim() !== "")) rows.push(row);
  return rows;
}

function findShotColumnIndex(headerRow) {
  if (!Array.isArray(headerRow)) return -1;
  const normalized = headerRow.map((cell) =>
    (cell || "")
      .replace(/\uFEFF/g, "")
      .trim()
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, " ")
      .trim()
  );

  // Prefer full versioned columns first (e.g. Version Name, File Name, Delivery Name)
  const fullVersionTargets = new Set([
    "version name",
    "versionname",
    "file name",
    "filename",
    "delivery name",
    "deliveryname"
  ]);
  for (let i = 0; i < normalized.length; i++) {
    if (fullVersionTargets.has(normalized[i])) return i;
  }

  const exactTargets = new Set([
    "shot",
    "shot no",
    "shot num",
    "shot number",
    "shot name",
    "shot id",
    "shot code",
    "shotno",
    "shotnumber",
    "shotname",
    "shotid",
    "shotcode"
  ]);

  for (let i = 0; i < normalized.length; i++) {
    if (exactTargets.has(normalized[i])) return i;
  }

  for (let i = 0; i < headerRow.length; i++) {
    const raw = (headerRow[i] || "").trim().toLowerCase();
    const norm = normalized[i];
    if (!norm) continue;
    if (/(count|status|note|notes|comment|desc|description|type|date|frame|length|duration)\b/.test(norm)) {
      continue;
    }
    if (/shot\s*#/.test(raw) || /\bshot\b/.test(norm)) {
      return i;
    }
  }
  return -1;
}

function findVersionAndTaskColumns(headerRow, shotColIdx) {
  const normalized = (headerRow || []).map((cell) =>
    (cell || "")
      .replace(/\uFEFF/g, "")
      .trim()
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, " ")
      .trim()
  );
  let verColIdx = -1;
  const verTargets = ["version name", "versionname", "version", "ver", "file name", "filename", "delivery name"];
  for (const t of verTargets) {
    const idx = normalized.findIndex((n, i) => i !== shotColIdx && n === t);
    if (idx !== -1) {
      verColIdx = idx;
      break;
    }
  }
  let taskColIdx = -1;
  const taskTargets = ["task", "pipeline step", "step", "dept", "department"];
  for (const t of taskTargets) {
    const idx = normalized.findIndex((n, i) => i !== shotColIdx && i !== verColIdx && n === t);
    if (idx !== -1) {
      taskColIdx = idx;
      break;
    }
  }
  return { verColIdx, taskColIdx };
}

function extractShotsFromCsvText(csvText) {
  const rows = parseCsvRows(csvText);
  if (rows.length === 0) {
    return { error: "The attached CSV file is empty." };
  }

  let headerRowIdx = -1;
  let shotColIdx = -1;
  const maxHeaderScan = Math.min(rows.length, 5);
  for (let r = 0; r < maxHeaderScan; r++) {
    const idx = findShotColumnIndex(rows[r]);
    if (idx !== -1) {
      headerRowIdx = r;
      shotColIdx = idx;
      break;
    }
  }

  if (shotColIdx === -1) {
    return { error: "No shot-number column found in the attached CSV file." };
  }

  const { verColIdx, taskColIdx } = findVersionAndTaskColumns(rows[headerRowIdx], shotColIdx);

  const shots = [];
  const seen = new Set();
  for (let r = headerRowIdx + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    let val = (row[shotColIdx] || "").trim();
    if (!val) continue;

    if (!/[_.-]v\d+/i.test(val)) {
      if (verColIdx !== -1) {
        let ver = (row[verColIdx] || "").trim();
        if (ver) {
          if (/^\d+$/.test(ver)) ver = "v" + ver.padStart(3, "0");
          if (ver.toLowerCase().indexOf(val.toLowerCase()) === 0) {
            val = ver;
          } else if (val.toLowerCase().indexOf(ver.toLowerCase()) === -1) {
            if (/^v\d+$/i.test(ver) && taskColIdx !== -1) {
              const taskVal = (row[taskColIdx] || "").trim().toLowerCase().replace(/\s+/g, "");
              if (taskVal && /^[a-z0-9]+$/.test(taskVal) && val.toLowerCase().indexOf("_" + taskVal) === -1) {
                val = val + "_" + taskVal;
              }
            }
            val = val + "_" + ver;
          }
        }
      }
      if (!/[_.-]v\d+/i.test(val)) {
        const escaped = val.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        const fullMatchRe = new RegExp("(" + escaped + "[A-Za-z0-9_.-]*?[_.-]v\\d+)", "i");
        for (let c = 0; c < row.length; c++) {
          if (c === shotColIdx) continue;
          const cellVal = (row[c] || "").trim();
          if (!cellVal) continue;
          const fm = fullMatchRe.exec(cellVal);
          if (fm) {
            val = fm[1];
            break;
          }
        }
      }
    }

    val = val.replace(/\.(mov|exr)$/i, "");

    if (!seen.has(val)) {
      seen.add(val);
      shots.push(val);
    }
  }

  if (shots.length === 0) {
    return { error: "No shot numbers found in the attached CSV file." };
  }

  return { shots };
}

function getItemAttachmentsAsync(item) {
  return new Promise((resolve) => {
    if (item && typeof item.getAttachmentsAsync === "function") {
      item.getAttachmentsAsync((res) => {
        if (res.status === Office.AsyncResultStatus.Succeeded) {
          resolve({ attachments: Array.isArray(res.value) ? res.value : [] });
        } else {
          resolve({ error: "Could not inspect attachments on this email." });
        }
      });
    } else if (item && Array.isArray(item.attachments)) {
      resolve({ attachments: item.attachments });
    } else {
      resolve({ error: "Attachment API is unavailable in this Outlook view." });
    }
  });
}

function getAttachmentContentTextAsync(item, attachment) {
  return new Promise((resolve) => {
    if (!item || typeof item.getAttachmentContentAsync !== "function") {
      resolve({ error: `Cannot read attached CSV file (${attachment.name || "CSV"}).` });
      return;
    }
    item.getAttachmentContentAsync(attachment.id, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded || !res.value) {
        resolve({ error: `Could not read attached CSV file (${attachment.name || "CSV"}).` });
        return;
      }
      try {
        const fmt = String(res.value.format || "").toLowerCase();
        const content = res.value.content;
        if (fmt === "base64") {
          resolve({ text: decodeBase64Utf8(content) });
        } else if (typeof content === "string") {
          resolve({ text: content });
        } else {
          resolve({ error: `Unsupported format for attached CSV file (${attachment.name || "CSV"}).` });
        }
      } catch (e) {
        resolve({ error: `Failed to decode attached CSV file (${attachment.name || "CSV"}).` });
      }
    });
  });
}

async function readCsvShotsFromItem(item) {
  const attRes = await getItemAttachmentsAsync(item);
  if (attRes.error) return { error: attRes.error };

  const fileAttachments = attRes.attachments.filter((att) => {
    if (!att || att.isInline) return false;
    const type = String(att.attachmentType || "file").toLowerCase();
    return type === "file";
  });

  const csvAtt = fileAttachments.find((att) => {
    const name = (att.name || "").trim();
    const contentType = att.contentType || "";
    return /\.csv$/i.test(name) || /csv/i.test(contentType);
  });

  if (!csvAtt) {
    return { error: "No CSV file is attached to this forwarded email." };
  }

  const contentRes = await getAttachmentContentTextAsync(item, csvAtt);
  if (contentRes.error) return { error: contentRes.error };

  return extractShotsFromCsvText(contentRes.text);
}

function buildCo3HtmlBody(templateText, packageName, shots) {
  const escapedTemplate = escapeHtml((templateText || "").replace(/\r\n/g, "\n"));
  const pkgHtml = `<strong>${escapeHtml(packageName || "")}</strong>`;
  const countHtml = escapeHtml(String(shots.length));
  const listHtml = shots.map((s) => escapeHtml(s)).join("\n");

  const rendered = escapedTemplate
    .replace(/\{\{PACKAGE_NAME\}\}/gi, () => pkgHtml)
    .replace(/\{\{SHOT_COUNT\}\}/gi, () => countHtml)
    .replace(/\{\{SHOT_LIST\}\}/gi, () => listHtml)
    .replace(/\r?\n/g, "<br>");

  return (
    `<div style="font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Arial, sans-serif; font-size: 14px; line-height: 1.5;">` +
    rendered +
    `</div><br>`
  );
}

function showComposeNotification(item, message, isError) {
  return new Promise((resolve) => {
    if (!item || !item.notificationMessages || typeof item.notificationMessages.replaceAsync !== "function") {
      resolve();
      return;
    }
    const msgType = isError
      ? Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage
      : Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage;
    try {
      const payload = {
        type: msgType,
        message: String(message || "").slice(0, 150)
      };
      if (!isError) {
        payload.icon = "Icon.16x16";
        payload.persistent = false;
      }
      item.notificationMessages.replaceAsync("co3DynamicTemplateStatus", payload, () => resolve());
    } catch (e) {
      resolve();
    }
  });
}

function clearComposeNotification(item) {
  return new Promise((resolve) => {
    if (!item || !item.notificationMessages || typeof item.notificationMessages.removeAsync !== "function") {
      resolve();
      return;
    }
    item.notificationMessages.removeAsync("co3DynamicTemplateStatus", () => resolve());
  });
}

function decodeHtmlEntities(str) {
  if (!str) return "";
  const named = {
    "&amp;": "&",
    "&lt;": "<",
    "&gt;": ">",
    "&quot;": '"',
    "&#39;": "'",
    "&apos;": "'",
    "&nbsp;": " "
  };
  return str
    .replace(/&(amp|lt|gt|quot|apos|nbsp|#39);/gi, (m) => named[m.toLowerCase()] || m)
    .replace(/&#(\d+);/g, (_, dec) => String.fromCharCode(parseInt(dec, 10)))
    .replace(/&#x([0-9a-f]+);/gi, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
}

function htmlToSearchableText(html) {
  if (!html) return "";
  let cleaned = html
    .replace(/<!--[\s\S]*?-->/g, " ")
    .replace(/<head[\s\S]*?<\/head>/gi, " ")
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<script[\s\S]*?<\/script>/gi, " ");

  cleaned = cleaned.replace(/<(br|\/p|\/div|\/tr|\/td|\/th|\/li|\/h[1-6]|\/section|\/article|hr)\b[^>]*>/gi, "\n");
  cleaned = cleaned.replace(/<[^>]+>/g, " ");
  return decodeHtmlEntities(cleaned);
}

function extractMovFromText(rawText) {
  if (!rawText) return [];
  // Remove URLs so download links are never extracted
  const noUrls = rawText.replace(/(?:https?|ftp|mailto):\/\/[^\s<>"']+|www\.[^\s<>"']+/gi, " ");
  const lines = noUrls.split(/\r?\n/);

  const shots = [];
  const seen = new Set();
  const movRegex = /(?:^|[\s"'<>(\[/\\])([A-Za-z0-9][A-Za-z0-9._-]*\.mov)(?=$|[\s"'<>)\],;:])/gi;

  for (const line of lines) {
    let match;
    movRegex.lastIndex = 0;
    while ((match = movRegex.exec(line)) !== null) {
      const filename = match[1];
      if (!filename || filename.includes("=") || filename.includes("?")) continue;
      const key = filename.toLowerCase();
      if (!seen.has(key)) {
        seen.add(key);
        shots.push(filename);
      }
    }
  }
  return shots;
}

function extractViacomMovShots(htmlContent, textContent) {
  const fromHtml = extractMovFromText(htmlToSearchableText(htmlContent));
  if (fromHtml.length > 0) return fromHtml;
  return extractMovFromText(textContent || "");
}

function buildViacomEmailText(templateText, movShots) {
  const baseText = (templateText || "").replace(/\r\n/g, "\n");
  if (!movShots || movShots.length === 0) return baseText;

  const markerRegex = /^(.*following\s+shots\s+uploaded\s+for\s+review\s*:)[ \t]*$/im;
  const match = markerRegex.exec(baseText);
  if (!match) return baseText;

  const markerEnd = match.index + match[0].length;
  const before = baseText.slice(0, markerEnd).replace(/[ \t]+$/, "");
  const after = baseText.slice(markerEnd).trim();

  const shotList = movShots.join("\n");
  return after ? `${before}\n\n${shotList}\n\n${after}` : `${before}\n\n${shotList}`;
}

function getItemBodyHtml(item) {
  return new Promise((resolve) => {
    if (!item || !item.body || typeof item.body.getAsync !== "function") {
      resolve({ html: "", text: "" });
      return;
    }
    item.body.getAsync(Office.CoercionType.Html, (htmlRes) => {
      const html = htmlRes.status === Office.AsyncResultStatus.Succeeded ? htmlRes.value || "" : "";
      if (html) {
        resolve({ html, text: "" });
        return;
      }
      item.body.getAsync(Office.CoercionType.Text, (textRes) => {
        const text = textRes.status === Office.AsyncResultStatus.Succeeded ? textRes.value || "" : "";
        resolve({ html: "", text });
      });
    });
  });
}

async function applyRuleToItem(item, rule, currentSubject) {
  const tasks = [];

  const recipients = parseRecipients(rule.recipients);
  if (recipients.length > 0 && item.to && typeof item.to.setAsync === "function") {
    tasks.push(
      new Promise((resolve) => {
        item.to.setAsync(recipients, () => resolve());
      })
    );
  }

  if (rule.emailText && rule.emailText.trim() && item.body && typeof item.body.prependAsync === "function") {
    if (isCo3DynamicTemplateRule(rule)) {
      const packageName = extractPackageNameFromSubject(currentSubject);
      if (!packageName) {
        await Promise.all(tasks);
        await showComposeNotification(item, "Could not extract package name from subject (missing ':' suffix).", true);
        return;
      }
      const csvRes = await readCsvShotsFromItem(item);
      if (csvRes.error) {
        await Promise.all(tasks);
        await showComposeNotification(item, csvRes.error, true);
        return;
      }
      await clearComposeNotification(item);
      const htmlBody = buildCo3HtmlBody(rule.emailText, packageName, csvRes.shots);
      tasks.push(
        new Promise((resolve) => {
          item.body.prependAsync(htmlBody, { coercionType: Office.CoercionType.Html }, () => resolve());
        })
      );
    } else {
      let finalEmailText = rule.emailText;
      if (isViacomForwardRule(rule)) {
        const bodyData = await getItemBodyHtml(item);
        const movShots = extractViacomMovShots(bodyData.html, bodyData.text);
        finalEmailText = buildViacomEmailText(rule.emailText, movShots);
      }

      const htmlBody =
        `<div style="font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Arial, sans-serif; font-size: 14px; line-height: 1.5;">` +
        escapeHtml(finalEmailText).replace(/\r?\n/g, "<br>") +
        `</div><br>`;
      tasks.push(
        new Promise((resolve) => {
          item.body.prependAsync(htmlBody, { coercionType: Office.CoercionType.Html }, () => resolve());
        })
      );
    }
  }

  return Promise.all(tasks);
}

function onNewMessageComposeHandler(event) {
  let done = false;
  const safeComplete = () => {
    if (done) return;
    done = true;
    try {
      event.completed();
    } catch (e) {
      // ignore
    }
  };

  const mobile = isMobileOutlook();
  const timeoutId = setTimeout(safeComplete, mobile ? 4500 : 12000);

  try {
    const item = Office.context && Office.context.mailbox && Office.context.mailbox.item;
    if (!item || !item.subject || typeof item.subject.getAsync !== "function") {
      clearTimeout(timeoutId);
      safeComplete();
      return;
    }

    item.subject.getAsync(async (subjectResult) => {
      try {
        if (subjectResult.status !== Office.AsyncResultStatus.Succeeded) {
          clearTimeout(timeoutId);
          safeComplete();
          return;
        }

        const currentSubject = subjectResult.value || "";
        const isForward = await checkIsForward(item, currentSubject);
        if (!isForward) {
          clearTimeout(timeoutId);
          safeComplete();
          return;
        }

        const rules = getRules();
        const matchedRule = findMatchingRule(currentSubject, rules);
        if (!matchedRule) {
          clearTimeout(timeoutId);
          safeComplete();
          return;
        }

        if (mobile) {
          // Outlook Mobile (iOS/Android) does not support body.prependAsync or attachment reads
          // in LaunchEvent; safely fill only the To recipients.
          const recipients = parseRecipients(matchedRule.recipients);
          if (recipients.length > 0 && item.to && typeof item.to.setAsync === "function") {
            await new Promise((resolve) => {
              try {
                item.to.setAsync(recipients, () => resolve());
              } catch (e) {
                resolve();
              }
            });
          }
          return;
        }

        await applyRuleToItem(item, matchedRule, currentSubject);
      } catch (err) {
        // ignore and complete
      } finally {
        clearTimeout(timeoutId);
        safeComplete();
      }
    });
  } catch (e) {
    clearTimeout(timeoutId);
    safeComplete();
  }
}

function hasCo3TemplateAlreadyApplied(bodyData, packageName) {
  if (!packageName) return false;
  const text = (bodyData && (bodyData.text || htmlToSearchableText(bodyData.html))) || "";
  const topPortion = text.split(/\bFrom:/i)[0] || "";
  return topPortion.includes(packageName);
}


function loadLocalSubmissionAutoDraft() {
  const g = typeof globalThis !== "undefined"
    ? globalThis
    : (typeof self !== "undefined" ? self : (typeof window !== "undefined" ? window : {}));

  if (typeof g.abvProcessAttachmentAutoDraft === "function") {
    return Promise.resolve(g.abvProcessAttachmentAutoDraft);
  }

  const url = "https://localhost:8445/src/js/abv-auto-draft.js?t=" + Date.now();

  // DOM / WebView runtime (macOS Outlook)
  if (typeof document !== "undefined") {
    return new Promise((resolve) => {
      let settled = false;
      const done = (fn) => {
        if (settled) return;
        settled = true;
        resolve(fn || null);
      };
      const timer = setTimeout(() => done(null), 2500);
      try {
        const existing = document.getElementById("abv-local-auto-draft-script");
        if (existing) existing.remove();
        const s = document.createElement("script");
        s.id = "abv-local-auto-draft-script";
        s.type = "text/javascript";
        s.async = true;
        s.src = url;
        s.onload = () => {
          clearTimeout(timer);
          done(typeof g.abvProcessAttachmentAutoDraft === "function" ? g.abvProcessAttachmentAutoDraft : null);
        };
        s.onerror = () => {
          clearTimeout(timer);
          done(null);
        };
        (document.head || document.documentElement).appendChild(s);
      } catch (e) {
        clearTimeout(timer);
        done(null);
      }
    });
  }

  // JS-only Web Worker runtime (Outlook on the Web / New Outlook)
  if (typeof importScripts === "function") {
    try {
      importScripts(url);
      if (typeof g.abvProcessAttachmentAutoDraft === "function") {
        return Promise.resolve(g.abvProcessAttachmentAutoDraft);
      }
    } catch (e) {
      // fall through to fetch
    }
  }

  if (typeof fetch === "function") {
    return fetch(url, { mode: "cors", cache: "no-store" })
      .then((res) => (res && res.ok ? res.text() : ""))
      .then((code) => {
        if (code) {
          (new Function(code))();
        }
        return typeof g.abvProcessAttachmentAutoDraft === "function" ? g.abvProcessAttachmentAutoDraft : null;
      })
      .catch(() => null);
  }

  return Promise.resolve(null);
}

async function tryLocalSubmissionAutoDraft(item, event, currentSubject) {
  try {
    if (/^(fw|fwd|re)\s*:/i.test(String(currentSubject || "").trim())) {
      return;
    }
    const handler = await loadLocalSubmissionAutoDraft();
    if (typeof handler === "function") {
      await handler(item, event);
    }
  } catch (e) {
    // Ignore when local helper is unavailable
  }
}

function onMessageAttachmentsChangedHandler(event) {
  let done = false;
  const safeComplete = () => {
    if (done) return;
    done = true;
    try {
      event.completed();
    } catch (e) {
      // ignore
    }
  };

  if (isMobileOutlook()) {
    safeComplete();
    return;
  }

  const timeoutId = setTimeout(safeComplete, 12000);

  try {
    const status = String((event && event.attachmentStatus) || "").toLowerCase();
    if (status && status !== "added") {
      clearTimeout(timeoutId);
      safeComplete();
      return;
    }

    const details = event && event.attachmentDetails;
    if (details) {
      const name = String(details.name || "").trim();
      const contentType = String(details.contentType || "");
      if (name && !/\.(csv|xlsx|xls)$/i.test(name) && !/(csv|excel|spreadsheet)/i.test(contentType)) {
        clearTimeout(timeoutId);
        safeComplete();
        return;
      }
    }

    const item = Office.context && Office.context.mailbox && Office.context.mailbox.item;
    if (!item || !item.subject || typeof item.subject.getAsync !== "function") {
      clearTimeout(timeoutId);
      safeComplete();
      return;
    }

    item.subject.getAsync(async (subjectResult) => {
      try {
        if (subjectResult.status !== Office.AsyncResultStatus.Succeeded) {
          clearTimeout(timeoutId);
          safeComplete();
          return;
        }

        const currentSubject = subjectResult.value || "";
        const isForward = await checkIsForward(item, currentSubject);
        if (!isForward) {
          await tryLocalSubmissionAutoDraft(item, event, currentSubject);
          clearTimeout(timeoutId);
          safeComplete();
          return;
        }

        const rules = getRules();
        const matchedRule = findMatchingRule(currentSubject, rules);
        if (!matchedRule || !isCo3DynamicTemplateRule(matchedRule)) {
          await tryLocalSubmissionAutoDraft(item, event, currentSubject);
          clearTimeout(timeoutId);
          safeComplete();
          return;
        }

        const packageName = extractPackageNameFromSubject(currentSubject);
        const bodyData = await getItemBodyHtml(item);
        if (hasCo3TemplateAlreadyApplied(bodyData, packageName)) {
          clearTimeout(timeoutId);
          safeComplete();
          return;
        }

        await applyRuleToItem(item, matchedRule, currentSubject);
      } catch (err) {
        // ignore and complete
      } finally {
        clearTimeout(timeoutId);
        safeComplete();
      }
    });
  } catch (e) {
    clearTimeout(timeoutId);
    safeComplete();
  }
}

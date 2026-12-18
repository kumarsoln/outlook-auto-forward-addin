/* global Office */

const STORAGE_KEY = "autoForwardRules";
let rules = [];
let isComposeMode = false;
let currentItemSubject = "";

Office.onReady(() => {
  initApp();
});

document.addEventListener("DOMContentLoaded", () => {
  if (typeof Office === "undefined") {
    initApp();
  }
});

let initialized = false;
function initApp() {
  if (initialized) return;
  initialized = true;

  loadRules();
  bindEvents();
  renderRules();
  detectOutlookContext();
}

function bindEvents() {
  document.getElementById("ruleForm").addEventListener("submit", onSaveRule);
  document.getElementById("cancelEditBtn").addEventListener("click", resetForm);
  document.getElementById("searchRules").addEventListener("input", renderRules);
  document.getElementById("exportBtn").addEventListener("click", exportRules);
  document.getElementById("importFile").addEventListener("change", importRules);
}

function loadRules() {
  let loaded = [];
  try {
    if (typeof Office !== "undefined" && Office.context && Office.context.roamingSettings) {
      const raw = Office.context.roamingSettings.get(STORAGE_KEY);
      if (Array.isArray(raw)) {
        loaded = raw;
      } else if (typeof raw === "string" && raw.trim()) {
        loaded = JSON.parse(raw);
      }
    }
  } catch (e) {
    // fallback
  }

  if (!Array.isArray(loaded) || loaded.length === 0) {
    try {
      const localRaw = localStorage.getItem(STORAGE_KEY);
      if (localRaw) {
        const parsed = JSON.parse(localRaw);
        if (Array.isArray(parsed)) loaded = parsed;
      }
    } catch (e) {
      // ignore
    }
  }

  rules = Array.isArray(loaded) ? loaded : [];
}

function persistRules(callback) {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(rules));
  } catch (e) {
    // ignore
  }

  if (typeof Office !== "undefined" && Office.context && Office.context.roamingSettings) {
    try {
      Office.context.roamingSettings.set(STORAGE_KEY, rules);
      Office.context.roamingSettings.saveAsync((res) => {
        if (callback) callback(res.status === Office.AsyncResultStatus.Succeeded);
      });
      return;
    } catch (e) {
      // ignore
    }
  }
  if (callback) callback(true);
}

function stripPrefixes(subject) {
  return (subject || "").replace(/^(fwd|fw|re)\s*:\s*/gi, "").trim();
}

function findMatchingRule(subject) {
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

function detectOutlookContext() {
  if (typeof Office === "undefined" || !Office.context || !Office.context.mailbox || !Office.context.mailbox.item) {
    return;
  }

  const item = Office.context.mailbox.item;
  isComposeMode = Boolean(item.subject && typeof item.subject.getAsync === "function");

  if (isComposeMode) {
    item.subject.getAsync((res) => {
      if (res.status === Office.AsyncResultStatus.Succeeded) {
        currentItemSubject = res.value || "";
        renderContextBanner();
        renderRules();
      }
    });
  } else {
    currentItemSubject = typeof item.subject === "string" ? item.subject : "";
    renderContextBanner();
    renderRules();
  }
}

function renderContextBanner() {
  const banner = document.getElementById("contextBanner");
  const badge = document.getElementById("contextModeBadge");
  const subjEl = document.getElementById("contextSubject");
  const actionsEl = document.getElementById("contextActions");

  if (!currentItemSubject && !isComposeMode) {
    banner.classList.add("hidden");
    return;
  }

  banner.classList.remove("hidden");
  badge.textContent = isComposeMode ? "Compose / Forward" : "Reading Email";
  subjEl.textContent = currentItemSubject || "(No Subject)";
  actionsEl.innerHTML = "";

  if (isComposeMode) {
    const matched = findMatchingRule(currentItemSubject);
    if (matched) {
      const applyBtn = document.createElement("button");
      applyBtn.type = "button";
      applyBtn.className = "btn btn-primary btn-sm";
      applyBtn.textContent = `Apply Matched Rule: "${matched.matchSubject}"`;
      applyBtn.onclick = () => applyRuleInCompose(matched);
      actionsEl.appendChild(applyBtn);
    }
  } else if (currentItemSubject) {
    const useBtn = document.createElement("button");
    useBtn.type = "button";
    useBtn.className = "btn btn-secondary btn-sm";
    useBtn.textContent = "+ Use This Subject for New Rule";
    useBtn.onclick = () => {
      resetForm();
      document.getElementById("matchSubject").value = stripPrefixes(currentItemSubject);
      document.getElementById("matchSubject").focus();
    };
    actionsEl.appendChild(useBtn);
  }
}

function onSaveRule(e) {
  e.preventDefault();

  const editingId = document.getElementById("editingRuleId").value;
  const matchSubject = document.getElementById("matchSubject").value.trim();
  const matchType = document.getElementById("matchType").value;
  const recipients = document.getElementById("recipients").value.trim();
  const emailText = document.getElementById("emailText").value;

  if (!matchSubject || !recipients) {
    showToast("कृपया Subject Name और Recipient भरें।", true);
    return;
  }

  if (editingId) {
    const idx = rules.findIndex((r) => r.id === editingId);
    if (idx !== -1) {
      rules[idx] = {
        ...rules[idx],
        matchSubject,
        matchType,
        recipients,
        emailText,
        updatedAt: Date.now()
      };
    }
  } else {
    rules.unshift({
      id: "rule_" + Date.now() + "_" + Math.random().toString(36).slice(2, 7),
      matchSubject,
      matchType,
      recipients,
      emailText,
      enabled: true,
      createdAt: Date.now()
    });
  }

  persistRules(() => {
    showToast(editingId ? "Rule updated!" : "New rule saved!");
    resetForm();
    renderRules();
    renderContextBanner();
  });
}

function resetForm() {
  document.getElementById("ruleForm").reset();
  document.getElementById("editingRuleId").value = "";
  document.getElementById("formTitle").textContent = "Add New Rule";
  document.getElementById("saveBtn").textContent = "Save Rule";
  document.getElementById("cancelEditBtn").classList.add("hidden");
}

function editRule(id) {
  const rule = rules.find((r) => r.id === id);
  if (!rule) return;

  document.getElementById("editingRuleId").value = rule.id;
  document.getElementById("matchSubject").value = rule.matchSubject || "";
  document.getElementById("matchType").value = rule.matchType || "contains";
  document.getElementById("recipients").value = rule.recipients || "";
  document.getElementById("emailText").value = rule.emailText || "";

  document.getElementById("formTitle").textContent = "Edit Rule";
  document.getElementById("saveBtn").textContent = "Update Rule";
  document.getElementById("cancelEditBtn").classList.remove("hidden");
  window.scrollTo({ top: 0, behavior: "smooth" });
}

function toggleRule(id) {
  const rule = rules.find((r) => r.id === id);
  if (!rule) return;
  rule.enabled = rule.enabled === false;
  persistRules(() => {
    renderRules();
    renderContextBanner();
  });
}

function deleteRule(id) {
  rules = rules.filter((r) => r.id !== id);
  persistRules(() => {
    showToast("Rule deleted.");
    renderRules();
    renderContextBanner();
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

function getItemSubjectAsync(item) {
  return new Promise((resolve) => {
    if (item && item.subject && typeof item.subject.getAsync === "function") {
      item.subject.getAsync((res) => {
        resolve(res.status === Office.AsyncResultStatus.Succeeded ? res.value || "" : currentItemSubject || "");
      });
    } else {
      resolve(currentItemSubject || "");
    }
  });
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
    item.notificationMessages.replaceAsync(
      "co3DynamicTemplateStatus",
      {
        type: msgType,
        message: String(message || "").slice(0, 150),
        persistent: true
      },
      () => resolve()
    );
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

async function applyRuleInCompose(rule) {
  if (typeof Office === "undefined" || !Office.context || !Office.context.mailbox || !Office.context.mailbox.item) {
    showToast("Outlook Compose mode में ही apply हो सकता है।", true);
    return;
  }

  const item = Office.context.mailbox.item;
  const tasks = [];

  const recipientList = (rule.recipients || "")
    .split(/[,;]+/)
    .map((s) => s.trim())
    .filter((s) => s.includes("@"))
    .map((email) => ({ emailAddress: email }));

  if (recipientList.length > 0 && item.to && typeof item.to.setAsync === "function") {
    tasks.push(
      new Promise((resolve) => {
        item.to.setAsync(recipientList, () => resolve());
      })
    );
  }

  if (rule.emailText && rule.emailText.trim() && item.body && typeof item.body.prependAsync === "function") {
    if (isCo3DynamicTemplateRule(rule)) {
      const subject = await getItemSubjectAsync(item);
      const packageName = extractPackageNameFromSubject(subject);
      if (!packageName) {
        await Promise.all(tasks);
        const errMsg = "Could not extract package name from subject (missing ':' suffix).";
        await showComposeNotification(item, errMsg, true);
        showToast(errMsg, true);
        return;
      }
      const csvRes = await readCsvShotsFromItem(item);
      if (csvRes.error) {
        await Promise.all(tasks);
        await showComposeNotification(item, csvRes.error, true);
        showToast(csvRes.error, true);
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

  Promise.all(tasks).then(() => {
    showToast(`Applied rule "${rule.matchSubject}"!`);
  });
}

function renderRules() {
  const listEl = document.getElementById("rulesList");
  const countEl = document.getElementById("ruleCount");
  const query = (document.getElementById("searchRules").value || "").trim().toLowerCase();

  const filtered = rules.filter((r) => {
    if (!query) return true;
    return (
      (r.matchSubject || "").toLowerCase().includes(query) ||
      (r.recipients || "").toLowerCase().includes(query) ||
      (r.emailText || "").toLowerCase().includes(query)
    );
  });

  countEl.textContent = rules.length;

  if (filtered.length === 0) {
    listEl.innerHTML = `<div class="empty-state">${
      rules.length === 0
        ? "अभी कोई rule नहीं है। ऊपर फॉर्म भरकर पहला rule जोड़ें!"
        : "Search से कोई rule match नहीं हुआ।"
    }</div>`;
    return;
  }

  listEl.innerHTML = "";
  filtered.forEach((rule) => {
    const card = document.createElement("div");
    card.className = "rule-item" + (rule.enabled === false ? " disabled" : "");

    const top = document.createElement("div");
    top.className = "rule-top";
    top.innerHTML = `
      <div class="rule-keyword">
        ${escapeHtml(rule.matchSubject)}
        <span class="rule-tag">${rule.matchType === "exact" ? "Exact" : "Contains"}</span>
        ${rule.enabled === false ? '<span class="rule-tag">Paused</span>' : ""}
      </div>
    `;

    const meta = document.createElement("div");
    meta.innerHTML = `
      <div class="rule-meta"><strong>To:</strong> ${escapeHtml(rule.recipients)}</div>
      ${rule.emailText ? `<div class="rule-preview">${escapeHtml(rule.emailText)}</div>` : ""}
    `;

    const actions = document.createElement("div");
    actions.className = "rule-actions";

    if (isComposeMode) {
      const applyBtn = document.createElement("button");
      applyBtn.type = "button";
      applyBtn.className = "btn btn-primary btn-sm";
      applyBtn.textContent = "Apply Now";
      applyBtn.onclick = () => applyRuleInCompose(rule);
      actions.appendChild(applyBtn);
    }

    const editBtn = document.createElement("button");
    editBtn.type = "button";
    editBtn.className = "btn btn-secondary btn-sm";
    editBtn.textContent = "Edit";
    editBtn.onclick = () => editRule(rule.id);

    const toggleBtn = document.createElement("button");
    toggleBtn.type = "button";
    toggleBtn.className = "btn btn-secondary btn-sm";
    toggleBtn.textContent = rule.enabled === false ? "Enable" : "Pause";
    toggleBtn.onclick = () => toggleRule(rule.id);

    const delBtn = document.createElement("button");
    delBtn.type = "button";
    delBtn.className = "btn btn-danger btn-sm";
    delBtn.textContent = "Delete";
    delBtn.onclick = () => deleteRule(rule.id);

    actions.appendChild(editBtn);
    actions.appendChild(toggleBtn);
    actions.appendChild(delBtn);

    card.appendChild(top);
    card.appendChild(meta);
    card.appendChild(actions);
    listEl.appendChild(card);
  });
}

function exportRules() {
  const blob = new Blob([JSON.stringify(rules, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "outlook-auto-forward-rules.json";
  a.click();
  URL.revokeObjectURL(url);
}

function importRules(e) {
  const file = e.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = (ev) => {
    try {
      const parsed = JSON.parse(ev.target.result);
      if (Array.isArray(parsed)) {
        rules = parsed;
        persistRules(() => {
          renderRules();
          renderContextBanner();
          showToast(`Imported ${rules.length} rules!`);
        });
      } else {
        showToast("Invalid backup file.", true);
      }
    } catch (err) {
      showToast("Failed to read JSON file.", true);
    }
  };
  reader.readAsText(file);
  e.target.value = "";
}

function showToast(msg, isError = false) {
  const toast = document.getElementById("toast");
  toast.textContent = msg;
  toast.className = "toast" + (isError ? " error" : "");
  setTimeout(() => {
    toast.classList.add("hidden");
  }, isError ? 6000 : 3000);
}

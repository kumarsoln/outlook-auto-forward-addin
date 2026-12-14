/* global Office */

const STORAGE_KEY = "autoForwardRules";

Office.onReady(() => {
  if (Office.actions && typeof Office.actions.associate === "function") {
    Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
  }
});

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

async function applyRuleToItem(item, rule) {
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

  return Promise.all(tasks);
}

function onNewMessageComposeHandler(event) {
  const safeComplete = () => {
    try {
      event.completed();
    } catch (e) {
      // ignore
    }
  };

  const timeoutId = setTimeout(safeComplete, 4500);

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

        await applyRuleToItem(item, matchedRule);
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

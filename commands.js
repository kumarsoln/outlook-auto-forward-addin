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

function applyRuleToItem(item, rule) {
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
    const htmlBody =
      `<div style="font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Arial, sans-serif; font-size: 14px; line-height: 1.5;">` +
      escapeHtml(rule.emailText).replace(/\r?\n/g, "<br>") +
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

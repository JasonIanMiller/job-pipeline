/* Background event page.
 * Command 1: "Capture Job Posting"   -> native messaging host -> tracker.
 * Command 2: "Save as Markdown Note" -> Readability + Turndown -> downloads.
 */

const api = typeof browser !== "undefined" ? browser : chrome;

const NATIVE_HOST = "job_pipeline_capture";
const MENU_CAPTURE = "capture-job-posting";
const MENU_MARKDOWN = "save-markdown-note";
const NOTES_SUBFOLDER = "Notes"; // relative to the browser's Downloads folder

api.runtime.onInstalled.addListener(async () => {
  await api.contextMenus.removeAll();
  api.contextMenus.create({
    id: MENU_CAPTURE,
    title: "Capture Job Posting",
    contexts: ["page", "selection"],
  });
  api.contextMenus.create({
    id: MENU_MARKDOWN,
    title: "Save as Markdown Note",
    contexts: ["page", "selection"],
  });
});

api.contextMenus.onClicked.addListener((info, tab) => {
  if (!tab || tab.id === undefined) return;
  // Firefox MV3 does not reliably grant activeTab for scripting on context-
  // menu clicks, and host permissions are opt-in — request them here. This
  // MUST be the first call in the handler (Firefox only allows
  // permissions.request inside a user-input handler, before any await).
  // Silent no-op once granted.
  const access = ensureHostAccess();
  if (info.menuItemId === MENU_CAPTURE) {
    access.then(() => captureJobPosting(tab)).catch((err) =>
      notify("Capture failed", String(err?.message || err)));
  } else if (info.menuItemId === MENU_MARKDOWN) {
    access.then(() => saveMarkdownNote(tab)).catch((err) =>
      notify("Markdown save failed", String(err?.message || err)));
  }
});

function ensureHostAccess() {
  return api.permissions
    .request({ origins: ["<all_urls>"] })
    .catch(() => false); // declined/unavailable — proceed and let executeScript report
}

const HOST_ACCESS_HINT =
  'If this is a normal website, grant "Access your data for all websites": '
  + "about:addons → Job Posting Capture → Permissions.";

/* Firefox forbids script injection into about:* pages entirely — including
 * Reader View (about:reader). Explain that case instead of the generic hint;
 * exiting Reader View loses nothing, since the extension runs the same
 * Readability cleanup itself. */
function injectFailureMessage(tab, err) {
  if (((tab && tab.url) || "").startsWith("about:reader")) {
    return "Firefox Reader View is browser-restricted. Exit Reader View and "
      + "retry — the extension applies the same Readability cleanup itself.";
  }
  return "Cannot read this page. " + HOST_ACCESS_HINT
    + " (" + String(err?.message || err) + ")";
}

async function captureJobPosting(tab) {
  let extraction;
  try {
    // activeTab (granted by the menu click) + scripting: inject Readability,
    // then the shared extraction core; the core's IIFE value is the injection
    // result.
    const results = await api.scripting.executeScript({
      target: { tabId: tab.id },
      files: ["vendor/Readability.js", "content/extract.js"],
    });
    extraction = results && results[0] && results[0].result;
  } catch (err) {
    notify("Capture failed", injectFailureMessage(tab, err));
    return;
  }
  if (!extraction || !(extraction.readability_text || extraction.schema_org_json)) {
    notify("Capture failed", "Nothing readable found on this page.");
    return;
  }

  const message = {
    url: tab.url || extraction.url || "",
    captured_timestamp: new Date().toISOString(),
    schema_org_json: extraction.schema_org_json,
    readability_text: extraction.readability_text,
  };

  let response;
  try {
    response = await api.runtime.sendNativeMessage(NATIVE_HOST, message);
  } catch (err) {
    notify("Capture failed",
      "Could not reach the capture host — is it installed (install_host.ps1)? "
      + String(err?.message || err));
    return;
  }
  notifyForResponse(response);
}

async function saveMarkdownNote(tab) {
  let converted;
  try {
    // Same shared extraction core as command 1, with Turndown chained after
    // it (extract.js stashes its result; content/markdown.js converts).
    const results = await api.scripting.executeScript({
      target: { tabId: tab.id },
      files: [
        "vendor/Readability.js",
        "vendor/turndown.js",
        "content/extract.js",
        "content/markdown.js",
      ],
    });
    converted = results && results[0] && results[0].result;
  } catch (err) {
    notify("Markdown save failed", injectFailureMessage(tab, err));
    return;
  }
  if (!converted || converted.error || !(converted.markdown || "").trim()) {
    notify("Markdown save failed",
      (converted && converted.error) || "Nothing readable found on this page.");
    return;
  }

  const note = buildMarkdownNote({
    url: tab.url || converted.url || "",
    capturedISO: new Date().toISOString(),
    title: converted.page_title || tab.title || "",
    markdown: converted.markdown,
    subfolder: NOTES_SUBFOLDER,
  });

  try {
    await api.downloads.download({
      url: makeTextFileUrl(note.content),
      filename: note.filename,
      conflictAction: "uniquify",
      saveAs: false,
    });
  } catch (err) {
    notify("Markdown save failed", String(err?.message || err));
    return;
  }
  notify("Markdown note saved", `Downloads/${note.filename}`);
}

function makeTextFileUrl(text) {
  const blobUrl = URL.createObjectURL(
    new Blob([text], { type: "text/markdown;charset=utf-8" }));
  // Keep the blob alive long enough for the download to start.
  setTimeout(() => URL.revokeObjectURL(blobUrl), 60000);
  return blobUrl;
}

function notifyForResponse(response) {
  const status = response && response.status;
  const detail = (response && response.detail) || "";
  switch (status) {
    case "success":
      // detail from the host includes the screening result.
      notify("Job captured", detail || "Logged to the tracker.");
      break;
    case "already_logged":
      notify("Already in tracker", "This posting was logged previously — nothing written.");
      break;
    case "needs_review":
      notify("Capture needs review",
        detail || "Saved to the tracker's Needs Review tab for manual handling.");
      break;
    default:
      notify("Capture failed", detail || "Unknown response from the capture host.");
  }
}

function notify(title, message) {
  api.notifications.create({
    type: "basic",
    iconUrl: api.runtime.getURL("icons/icon.svg"),
    title,
    message: String(message).slice(0, 500),
  });
}

/* Pure formatting helpers for "Save as Markdown Note".
 *
 * Kept free of extension APIs, so they are testable in a plain page.
 */

function slugifyTitle(title) {
  const slug = String(title || "")
    .toLowerCase()
    .normalize("NFKD")                    // é -> e + combining accent
    .replace(/[\u0300-\u036f]/g, "")      // strip the combining accents
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 80)
    .replace(/-+$/g, "");
  return slug || "untitled";
}

function localDateStamp(date) {
  // toISOString() is UTC and can be yesterday/tomorrow locally; build the
  // stamp from local time so notes sort by the day you actually saved them.
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, "0");
  const d = String(date.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

/* Returns {filename, content} for a markdown note. `subfolder` is relative
 * to the browser's Downloads directory. */
function buildMarkdownNote({ url, capturedISO, title, markdown, subfolder }) {
  // JSON string escaping is valid YAML double-quoted style — keeps URLs and
  // titles with colons/quotes from breaking the frontmatter.
  const frontmatter = [
    "---",
    `url: ${JSON.stringify(String(url || ""))}`,
    `captured: ${JSON.stringify(String(capturedISO || ""))}`,
    "---",
  ].join("\n");
  const heading = title ? `\n\n# ${title}` : "";
  const content = `${frontmatter}${heading}\n\n${(markdown || "").trim()}\n`;
  const filename =
    `${subfolder ? subfolder.replace(/\/+$/, "") + "/" : ""}` +
    `${localDateStamp(new Date(capturedISO))}_${slugifyTitle(title)}.md`;
  return { filename, content };
}

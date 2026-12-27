/* Command 2 ("Save as Markdown Note") conversion step.
 *
 * Injected after vendor/Readability.js, vendor/turndown.js and
 * content/extract.js in one executeScript call; reads the extraction the
 * shared core stashed and converts its clean article HTML to Markdown.
 */
(() => {
  const extraction = globalThis.__jobPipelineExtraction;
  if (!extraction) {
    return { error: "extraction core did not run" };
  }
  let markdown = "";
  if (extraction.content_html) {
    try {
      markdown = new TurndownService({
        headingStyle: "atx",
        codeBlockStyle: "fenced",
        hr: "---",
      }).turndown(extraction.content_html);
    } catch {
      /* fall through to the plain-text fallback */
    }
  }
  if (!markdown.trim()) {
    markdown = extraction.readability_text || "";
  }
  return {
    url: extraction.url,
    page_title: extraction.page_title,
    markdown,
  };
})();

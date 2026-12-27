/* Shared extraction core for both context-menu commands.
 *
 * Injected on demand (after vendor/Readability.js) via scripting.executeScript;
 * the IIFE's value at the end of this file is what executeScript returns to
 * the background script. Runs in an isolated world; safe to inject repeatedly.
 *
 * Returns:
 *   {
 *     url, page_title,
 *     schema_org_json,     // trimmed schema.org JobPosting node, or null
 *     readability_text,    // clean article text (command 1: capture)
 *     content_html         // clean article HTML (command 2: markdown, via Turndown)
 *   }
 */
(() => {
  const MAX_TEXT_CHARS = 500000;

  // --- schema.org JobPosting ---------------------------------------------
  function typeMatches(node) {
    const t = node && node["@type"];
    return t === "JobPosting" || (Array.isArray(t) && t.includes("JobPosting"));
  }

  function findJobPosting(node, depth) {
    if (!node || depth > 4) return null;
    if (Array.isArray(node)) {
      for (const item of node) {
        const found = findJobPosting(item, depth + 1);
        if (found) return found;
      }
      return null;
    }
    if (typeof node !== "object") return null;
    if (typeMatches(node)) return node;
    return findJobPosting(node["@graph"], depth + 1);
  }

  // Keep only the fields the host consumes — postings embed huge description
  // HTML and org logos in their JSON-LD, none of which we want on the wire.
  function trimJobPosting(job) {
    const org = job.hiringOrganization;
    const trimmed = {
      "@type": "JobPosting",
      title: typeof job.title === "string" ? job.title : String(job.title ?? ""),
      hiringOrganization:
        org && typeof org === "object" ? { name: org.name ?? "" } : org ?? null,
      jobLocation: job.jobLocation ?? null,
      jobLocationType: job.jobLocationType ?? null,
      baseSalary: job.baseSalary ?? null,
      estimatedSalary: job.estimatedSalary ?? null,
    };
    // A JobPosting node that identifies neither company nor title is noise —
    // let the host's LLM extraction handle the page instead.
    const orgName =
      trimmed.hiringOrganization && typeof trimmed.hiringOrganization === "object"
        ? trimmed.hiringOrganization.name
        : trimmed.hiringOrganization;
    if (!orgName && !trimmed.title) return null;
    return JSON.parse(JSON.stringify(trimmed)); // plain-clone for structured clone
  }

  function extractSchema() {
    for (const script of document.querySelectorAll('script[type="application/ld+json"]')) {
      let parsed;
      try {
        parsed = JSON.parse(script.textContent);
      } catch {
        continue; // malformed JSON-LD blocks are common; skip quietly
      }
      const job = findJobPosting(parsed, 0);
      if (job) {
        try {
          const trimmed = trimJobPosting(job);
          if (trimmed) return trimmed;
        } catch {
          /* fall through to next block */
        }
      }
    }
    return null;
  }

  // --- Readability ---------------------------------------------------------
  function extractArticle() {
    try {
      const article = new Readability(document.cloneNode(true)).parse();
      if (article && (article.textContent || "").trim()) {
        return {
          title: article.title || document.title || "",
          text: article.textContent,
          html: article.content || "",
        };
      }
    } catch {
      /* Readability throws on some exotic documents; fall back below */
    }
    return {
      title: document.title || "",
      text: (document.body && document.body.innerText) || "",
      html: "",
    };
  }

  const schema = extractSchema();
  const article = extractArticle();
  const result = {
    url: location.href,
    page_title: article.title,
    schema_org_json: schema,
    readability_text: article.text.trim().slice(0, MAX_TEXT_CHARS),
    content_html: article.html,
  };
  // Stash for follow-on scripts in the same injection (command 2 chains
  // content/markdown.js after this file) — and return for executeScript.
  globalThis.__jobPipelineExtraction = result;
  return result;
})();

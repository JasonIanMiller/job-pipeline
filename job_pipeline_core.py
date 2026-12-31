"""Tracker and screening logic for the job-posting capture tool.

Used by the native messaging host (job_pipeline_host.py). It owns all the
deterministic work: the tracker's columns, duplicate detection, the company
check, and writing rows to job_pipeline_tracker.xlsx.

Screening follows your rules file (screening_rules.toml, in the same folder as
the tracker). load_rules() reads it at each call; nothing from it is cached or
copied into code. A missing, unparseable or incomplete rules file never raises:
the result says so, and the host marks the job "Check".

The other check (general reputation) is NOT implemented here. It needs
open-ended judgment and is supplied by the headless Claude Code call in the
host.

Requires: openpyxl, and Python 3.11+ (tomllib reads the rules file).
"""

from __future__ import annotations

import dataclasses
import datetime as _dt
import difflib
import hashlib
import html
import io
import re
import zipfile
from xml.etree import ElementTree as _ET

import openpyxl
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

PIPELINE_SHEET = "Pipeline"
NEEDS_REVIEW_SHEET = "Needs Review"

# Columns the capture tool needs on the Pipeline sheet. Added in this order if
# missing; existing columns (e.g. "Source") are never duplicated or moved.
REQUIRED_COLUMNS = [
    "Posting URL",
    "Resume File",
    "Cover Letter File",
    "Screening Result",
    "Screening Reason",
    "Location",
    "Source",
]

NEEDS_REVIEW_COLUMNS = ["url", "date", "reason", "raw_text"]

# Excel hard limit is 32,767 characters per cell; leave headroom.
_MAX_CELL_CHARS = 32_000

# --- Screening rules ----------------------------------------------------------

RULES_NAME = "screening_rules.toml"

# Written into the reason line whenever the rules file could not be trusted.
FALLBACK_NOTE = "screening rules missing or unreadable"
NO_NAMES_NOTE = "company list unavailable"

# Used when the rules file sets no reputation_criteria of its own.
DEFAULT_REPUTATION_CRITERIA = (
    "Flag the company ONLY if it is widely and specifically documented for "
    "serious misconduct. Do NOT flag for vague dislike, isolated news items, "
    "or generic corporate criticism. If unsure, do not flag."
)


@dataclasses.dataclass(frozen=True)
class Rules:
    """What the rules file said at one capture. `fallback` means the
    file could not be trusted, in whole or in part; `problems` says why (for
    the log). `companies` maps an entry's name to {"names", "fuzzy"}
    lists of lowercase variants - empty when the table could not be read, in
    which case no company can match."""
    companies: dict = dataclasses.field(default_factory=dict)
    reputation_criteria: str = DEFAULT_REPUTATION_CRITERIA
    version: str = "?"
    digest: str = ""
    fallback: bool = True
    problems: tuple = ()

    @property
    def tag(self) -> str:
        """Which rules produced the label: version and first 8 hex of the
        file's SHA-256 (nothing was read -> says so)."""
        if not self.digest:
            return "rules not read"
        return f"rules v{self.version} {self.digest}"


def _fallback_rules(problem: str, version: str = "?", digest: str = "") -> Rules:
    return Rules(version=version, digest=digest, fallback=True, problems=(problem,))


def _parse_companies(raw: object) -> tuple[dict, str]:
    """Validate the [companies] table -> (companies, problem). An empty table
    is fine: you have no list. A missing one, or any malformation, rejects the
    whole table: a half-read name list would look like a working check and
    silently miss the rest."""
    if not isinstance(raw, dict):
        return {}, "no [companies] table"
    companies: dict = {}
    for name, body in raw.items():
        if not isinstance(body, dict):
            return {}, f"[companies.{name!r}] is not a table"
        unknown = sorted(set(body) - {"names", "fuzzy"})
        if unknown:
            return {}, f"[companies.{name!r}] has an unknown setting: {unknown[0]}"
        parsed: dict[str, list[str]] = {}
        for key in ("names", "fuzzy"):
            values = body.get(key, [])
            if not isinstance(values, list) or not all(isinstance(v, str) for v in values):
                return {}, f"[companies.{name!r}].{key} is not a list of strings"
            parsed[key] = [v.strip().lower() for v in values if v.strip()]
        if not (parsed["names"] or parsed["fuzzy"]):
            return {}, f"[companies.{name!r}] lists no names"
        companies[str(name)] = parsed
    return companies, ""


def load_rules(rules_path: object) -> Rules:
    """Read the rules file now (no cache) and return the rules in force. Never
    raises: anything wrong sets `fallback`, with the reason in `problems`."""
    try:
        with open(rules_path, "rb") as fh:  # type: ignore[arg-type]
            raw = fh.read()
    except (OSError, TypeError, ValueError) as exc:
        return _fallback_rules(f"cannot read the rules file: {type(exc).__name__}: {exc}")
    digest = hashlib.sha256(raw).hexdigest()[:8]
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError as exc:
        return _fallback_rules(f"the rules file is not UTF-8 text: {exc}", digest=digest)
    try:
        import tomllib  # Python 3.11+
    except ImportError:
        return _fallback_rules("tomllib is unavailable (Python 3.11+ needed)", digest=digest)
    try:
        data = tomllib.loads(text)
    except Exception as exc:  # TOMLDecodeError, RecursionError, ...
        return _fallback_rules(f"the rules file is not valid TOML: {exc}", digest=digest)

    version = str(data.get("version", "?")).strip() or "?"
    problems: list[str] = []
    unknown = sorted(set(data) - {"version", "reputation_criteria", "companies"})
    if unknown:
        problems.append(f"unknown setting: {unknown[0]}")
    criteria = data.get("reputation_criteria", DEFAULT_REPUTATION_CRITERIA)
    if not isinstance(criteria, str) or not criteria.strip():
        problems.append("reputation_criteria is not text")
        criteria = DEFAULT_REPUTATION_CRITERIA
    companies, company_problem = _parse_companies(data.get("companies"))
    if company_problem:
        problems.append(company_problem)
    return Rules(companies=companies, reputation_criteria=criteria.strip(),
                 version=version, digest=digest,
                 fallback=bool(problems), problems=tuple(problems))


# Fuzzy acceptance: overall ratio >= 0.90 AND same first character AND (for
# multi-word names) first tokens >= 0.80 similar. A one-letter slip in a longer
# name matches; a different name that shares most of its letters does not.
_FUZZY_THRESHOLD = 0.90
_FUZZY_FIRST_TOKEN_THRESHOLD = 0.80

# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _load_workbook(tracker_path: str) -> Workbook:
    return openpyxl.load_workbook(tracker_path)


# Formatting on part of a cell (rich text): openpyxl drops it on load, and its
# rich_text=True mode writes a file Excel refuses to open (3.1.5, checked in
# Excel). So the workbook is saved as usual, then the original runs are put
# back, as raw XML, into every cell whose text did not change.

_SI_RE = re.compile(r"<si\b[^>]*?(?:/>|>(.*?)</si>)", re.DOTALL)
_IS_RE = re.compile(r"<is\b[^>]*?(?:/>|>(.*?)</is>)", re.DOTALL)
_CELL_RE = re.compile(r"<c\b([^>]*?)(?:/>|>(.*?)</c>)", re.DOTALL)
_TEXT_RE = re.compile(r"<t\b[^>]*?(?:/>|>(.*?)</t>)", re.DOTALL)
_PHONETIC_RE = re.compile(r"<rPh\b.*?</rPh>", re.DOTALL)
_CELL_REF_RE = re.compile(r'(?<!\S)r="([A-Z]+[0-9]+)"')
_CELL_TYPE_RE = re.compile(r'(?<!\S)t="([^"]*)"')


def _sheet_parts(zf: zipfile.ZipFile) -> dict[str, str]:
    """Sheet title -> name of its XML part inside the workbook package."""
    rels = {r.get("Id"): r.get("Target", "")
            for r in _ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))}
    parts: dict[str, str] = {}
    for node in _ET.fromstring(zf.read("xl/workbook.xml")).iter():
        if node.tag.rsplit("}", 1)[-1] != "sheet":
            continue
        rel_id = next((v for k, v in node.attrib.items() if k.endswith("}id")), None)
        target = rels.get(rel_id, "")
        parts[node.get("name", "")] = (
            target.lstrip("/") if target.startswith("/") else "xl/" + target)
    return parts


def _shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    return _SI_RE.findall(zf.read("xl/sharedStrings.xml").decode("utf-8"))


def _string_xml(attrs: str, body: str, shared: list[str]) -> str:
    """The inner XML of a cell's string ('' for any other kind of cell)."""
    kind = _CELL_TYPE_RE.search(attrs)
    if kind and kind.group(1) == "s":
        index = re.search(r"<v>([0-9]+)</v>", body)
        return shared[int(index.group(1))] if index else ""
    if kind and kind.group(1) == "inlineStr":
        inline = _IS_RE.search(body)
        return (inline.group(1) or "") if inline else ""
    return ""


def _plain_text(string_xml: str) -> str:
    found = _TEXT_RE.findall(_PHONETIC_RE.sub("", string_xml))
    return html.unescape("".join(found)).replace("\r\n", "\n")


def _rich_cells(tracker_path: str) -> dict[str, dict[str, str]]:
    """Sheet title -> {cell reference: raw XML of its formatting runs}."""
    rich: dict[str, dict[str, str]] = {}
    with zipfile.ZipFile(tracker_path) as zf:
        shared = _shared_strings(zf)
        for title, part in _sheet_parts(zf).items():
            for attrs, body in _CELL_RE.findall(zf.read(part).decode("utf-8")):
                xml = _string_xml(attrs, body, shared)
                ref = _CELL_REF_RE.search(attrs)
                if ref and "<r>" in xml:
                    rich.setdefault(title, {})[ref.group(1)] = xml
    return rich


def _keep_rich_text(saved: bytes, tracker_path: str) -> bytes:
    """`saved` is the workbook as openpyxl wrote it; return it with the rich
    text of the file still on disk put back."""
    rich = _rich_cells(tracker_path)
    if not rich:
        return saved
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(saved)) as new, zipfile.ZipFile(out, "w") as zf:
        shared = _shared_strings(new)
        cells_by_part = {part: rich[title]
                         for title, part in _sheet_parts(new).items() if title in rich}
        for info in new.infolist():
            data = new.read(info.filename)
            cells = cells_by_part.get(info.filename)
            if cells:
                def restore(match: re.Match[str]) -> str:
                    attrs, body = match.group(1), match.group(2) or ""
                    ref = _CELL_REF_RE.search(attrs)
                    runs = cells.get(ref.group(1)) if ref else None
                    if runs is None or _plain_text(runs) != _plain_text(
                            _string_xml(attrs, body, shared)):
                        return match.group(0)
                    attrs = _CELL_TYPE_RE.sub('t="inlineStr"', attrs)
                    return f"<c{attrs}><is>{runs}</is></c>"

                data = _CELL_RE.sub(restore, data.decode("utf-8")).encode("utf-8")
                _ET.fromstring(data)  # malformed -> raises, caller keeps `saved`
            zf.writestr(info, data, compress_type=info.compress_type)
    return out.getvalue()


def _save_workbook(wb: Workbook, tracker_path: str) -> None:
    buffer = io.BytesIO()
    wb.save(buffer)
    data = buffer.getvalue()
    try:
        data = _keep_rich_text(data, tracker_path)
    except Exception:
        pass  # only formatting is at stake; never lose a capture over it
    try:
        with open(tracker_path, "wb") as fh:
            fh.write(data)
    except PermissionError as exc:
        raise RuntimeError(
            f"Cannot save tracker at {tracker_path!r} — the file is locked, "
            "most likely open in Excel. Close it and retry."
        ) from exc


def _pipeline_sheet(wb: Workbook) -> Worksheet:
    """Return the main tracker sheet, strictly BY NAME ('Pipeline', tolerating
    case/whitespace differences) — never by position and never the active tab,
    so neither Excel's remembered active sheet nor tab reordering can redirect
    writes. A missing/renamed Pipeline sheet fails loudly instead of silently
    writing into whatever tab happens to be first."""
    for ws in wb.worksheets:
        if str(ws.title).strip().lower() == PIPELINE_SHEET.lower():
            return ws
    raise ValueError(
        f"Tracker has no sheet named {PIPELINE_SHEET!r} "
        f"(found: {wb.sheetnames}). Rename the tracker tab back to "
        f"{PIPELINE_SHEET!r} — refusing to guess which tab to write to."
    )


def _header_map(ws: Worksheet) -> dict[str, int]:
    """Map normalized header name -> 1-based column index from row 1."""
    headers: dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(row=1, column=col).value
        if value is not None and str(value).strip():
            headers[_norm_header(str(value))] = col
    return headers


def _norm_header(name: str) -> str:
    return re.sub(r"\s+", " ", name).strip().lower()


def _norm_text(value: object) -> str:
    """Lowercase and collapse all whitespace to single spaces."""
    return re.sub(r"\s+", " ", str(value or "")).strip().lower()


def _norm_company(name: str) -> str:
    """Normalize a company name for comparison: lowercase, strip punctuation
    and common corporate suffixes."""
    text = _norm_text(name)
    text = re.sub(r"[^\w\s.&-]", " ", text)
    text = re.sub(
        r"\b(inc|incorporated|llc|ltd|limited|corp|corporation|co|company|plc|gmbh)\.?$",
        "", text,
    ).strip()
    return re.sub(r"\s+", " ", text)


def _without_endings(name: str) -> str:
    """_norm_company drops one ending; "Acme Co., Inc." has two."""
    while (shorter := _norm_company(name)) != name:
        name = shorter
    return name


def _norm_url(url: object) -> str:
    return str(url or "").strip()


def _last_data_row(ws: Worksheet) -> int:
    """Last row containing any value (0 if the sheet is empty). max_row alone
    overcounts when formatting extends past the data."""
    for row in range(ws.max_row, 0, -1):
        if any(cell.value is not None and str(cell.value).strip() != ""
               for cell in ws[row]):
            return row
    return 0


def _clean_cell(value: str) -> str:
    """Make an arbitrary captured string safe for an Excel cell: strip control
    characters openpyxl rejects (browser text can carry \\x0b etc. — an
    unhandled IllegalCharacterError would lose the capture) and truncate under
    the 32,767-char cell limit."""
    value = ILLEGAL_CHARACTERS_RE.sub("", value)
    if len(value) > _MAX_CELL_CHARS:
        return value[:_MAX_CELL_CHARS] + " …[truncated]"
    return value


def _set_cell(ws: Worksheet, row: int, column: int, value: str) -> None:
    """Write a captured string as an inert cell. Values are page/LLM-derived,
    so a leading '=' must never become a live formula in the tracker
    (openpyxl infers data_type 'f' from it — classic spreadsheet injection)."""
    cell = ws.cell(row=row, column=column, value=_clean_cell(value))
    if cell.data_type == "f":
        cell.data_type = "s"


def _word_pattern(variant: str) -> re.Pattern[str]:
    """Whole-word, case-insensitive pattern for a name (handles multi-word
    names and ones with punctuation, such as 'example.com')."""
    return re.compile(r"(?<!\w)" + re.escape(variant) + r"(?!\w)", re.IGNORECASE)


def _fuzzy_match(variant: str, candidate: str) -> bool:
    if variant[0] != candidate[0]:
        return False
    if difflib.SequenceMatcher(None, variant, candidate).ratio() < _FUZZY_THRESHOLD:
        return False
    # Multi-word names: the overall ratio can be carried by a shared second
    # word ('Nora Technologies' vs 'nova technologies'), so the first tokens
    # must also be close.
    if " " in variant and " " in candidate:
        first_v, first_c = variant.split()[0], candidate.split()[0]
        if difflib.SequenceMatcher(None, first_v, first_c).ratio() \
                < _FUZZY_FIRST_TOKEN_THRESHOLD:
            return False
    return True


def _company_matches_variant(company_norm: str, variant: str,
                             allow_fuzzy: bool) -> bool:
    """_name_matches, for the company name as it is and without a leading number
    code. Some pages put one before the name ("020 Summit, Inc."). Two or more
    digits and a space are dropped if a letter is left after them. The name as
    given still counts, so "84 Lanterns, Inc." matches "84 Lanterns"."""
    uncoded = re.sub(r"^\d{2,}\s+(?=.*[^\W\d_])", "", company_norm)
    return any(_name_matches(name, variant, allow_fuzzy)
               for name in dict.fromkeys((company_norm, uncoded)))


def _name_matches(company_norm: str, variant: str, allow_fuzzy: bool) -> bool:
    """Whole-word (and optionally fuzzy) match of a name against a normalized
    company name — never raw substring."""
    if not company_norm:
        return False
    # The same name, whatever its case, punctuation, or ending.
    if _norm_company(variant) == company_norm:
        return True
    # A single-letter name must be a whole word by itself, so it never matches
    # part of a longer or hyphenated word.
    if len(variant) == 1:
        return variant in company_norm.split()
    # A name listed with an ending ("Summit, Inc.") matches that whole name only,
    # with any ending or none, so it never catches a longer name ("Summit
    # Dental"). Only the added "inc" is dropped here, so the listed name keeps
    # its own ending.
    full, bare = _norm_company(f"{variant} inc"), _without_endings(variant)
    if bare and bare != full:
        company = _without_endings(company_norm)
        return company == bare or bool(
            allow_fuzzy and company and _fuzzy_match(bare, company))
    if _word_pattern(variant).search(company_norm):
        return True
    if not allow_fuzzy:
        return False
    # Fuzzy: compare the name against the whole company name, each token, and
    # each adjacent-token bigram.
    tokens = company_norm.split()
    candidates = [company_norm] + tokens
    candidates += [" ".join(pair) for pair in zip(tokens, tokens[1:])]
    return any(_fuzzy_match(variant, cand) for cand in candidates if cand)


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def ensure_tracker_columns(tracker_path: str) -> None:
    """Idempotently ensure the Pipeline sheet has every column the capture
    tool writes. Missing columns are appended after the existing ones;
    existing rows, columns, and their order are untouched."""
    wb = _load_workbook(tracker_path)
    ws = _pipeline_sheet(wb)
    headers = _header_map(ws)

    next_col = (max(headers.values()) + 1) if headers else 1
    added = False
    for column in REQUIRED_COLUMNS:
        if _norm_header(column) not in headers:
            ws.cell(row=1, column=next_col, value=column)
            headers[_norm_header(column)] = next_col
            next_col += 1
            added = True

    if added:
        _save_workbook(wb, tracker_path)


def check_duplicate(company: str, role: str, url: str | None,
                    tracker_path: str) -> bool:
    """True if an existing Pipeline row matches Company+Role (case-insensitive,
    whitespace-normalized), OR matches Posting URL exactly. The URL check runs
    only when `url` is provided, and skips rows with no URL recorded."""
    target_company = _norm_text(company)
    target_role = _norm_text(role)
    target_url = _norm_url(url)

    wb = openpyxl.load_workbook(tracker_path, read_only=True)
    try:
        ws = _pipeline_sheet(wb)
        rows = ws.iter_rows(values_only=True)
        header_row = next(rows, None)
        if header_row is None:
            return False
        headers = {
            _norm_header(str(v)): i
            for i, v in enumerate(header_row)
            if v is not None and str(v).strip()
        }
        company_idx = headers.get("company")
        role_idx = headers.get("role")
        url_idx = headers.get("posting url")

        def _cell(row: tuple, idx: int | None) -> object:
            return row[idx] if idx is not None and idx < len(row) else None

        for row in rows:
            row_company = _norm_text(_cell(row, company_idx))
            row_role = _norm_text(_cell(row, role_idx))
            if (target_company and target_role
                    and row_company == target_company
                    and row_role == target_role):
                return True
            if target_url:
                row_url = _norm_url(_cell(row, url_idx))
                if row_url and row_url == target_url:
                    return True
        return False
    finally:
        wb.close()


def check_company(company: str, rules: Rules | None = None) -> dict:
    """The deterministic check, under `rules` (from load_rules; None means "no
    rules file": no names to match).

    It matches the COMPANY NAME only, against the names in the rules file. A
    name anywhere in the posting text never counts.

    Returns {"listed_company_flag", "reasons", "rules": {"tag", "fallback",
    "names_available"}}. The reputation check is deliberately out of scope —
    the host supplies it via a headless Claude Code call.
    """
    if rules is None:
        rules = _fallback_rules("no rules were passed to check_company")
    reasons: list[str] = []
    company_norm = _norm_company(company)

    # Whole-word / fuzzy, never raw substring.
    for entry, variants in rules.companies.items():
        names = list(dict.fromkeys(variants["names"] + variants["fuzzy"]))
        for variant in names:
            if _company_matches_variant(
                    company_norm, variant,
                    allow_fuzzy=variant in variants["fuzzy"]):
                reasons.append(
                    f"Listed company {entry}: company name matches '{variant}'")
                break
    return {
        "listed_company_flag": bool(reasons),
        "reasons": reasons,
        "rules": {"tag": rules.tag, "fallback": rules.fallback,
                  "names_available": bool(rules.companies)},
    }


def write_tracker_row(fields: dict, tracker_path: str) -> None:
    """Append a browser-captured posting to the Pipeline sheet.

    Expected keys in `fields`: company, role, compensation, location,
    posting_url, screening_result, screening_reason. Resume File and Cover
    Letter File are left blank for the user; Source is always 'Browser
    Capture'. Date Applied is also left blank, to fill in on applying."""
    ensure_tracker_columns(tracker_path)

    wb = _load_workbook(tracker_path)
    ws = _pipeline_sheet(wb)
    headers = _header_map(ws)

    values = {
        "company": fields.get("company", ""),
        "role": fields.get("role", ""),
        "comp range": fields.get("compensation", ""),
        "location": fields.get("location", ""),
        "posting url": fields.get("posting_url", ""),
        "screening result": fields.get("screening_result", ""),
        "screening reason": fields.get("screening_reason", ""),
        "source": "Browser Capture",
    }

    row = _last_data_row(ws) + 1
    if row == 1:  # completely empty sheet — leave room for the header
        row = 2
    for header, value in values.items():
        col = headers.get(header)
        if col is not None and value is not None and str(value) != "":
            _set_cell(ws, row, col, str(value))

    _save_workbook(wb, tracker_path)


def log_needs_review(raw_text: str, url: str, reason: str,
                     tracker_path: str) -> None:
    """Append a capture that couldn't be processed to the 'Needs Review' tab
    (created on first use) with columns: url, date, reason, raw_text."""
    wb = _load_workbook(tracker_path)
    # By-name lookup, tolerant of case/whitespace (same policy as
    # _pipeline_sheet) so a cosmetic rename doesn't spawn a duplicate tab.
    ws = next((s for s in wb.worksheets
               if str(s.title).strip().lower() == NEEDS_REVIEW_SHEET.lower()),
              None)
    if ws is None:
        ws = wb.create_sheet(NEEDS_REVIEW_SHEET)
        for col, name in enumerate(NEEDS_REVIEW_COLUMNS, start=1):
            ws.cell(row=1, column=col, value=name)

    row = max(_last_data_row(ws) + 1, 2)
    _set_cell(ws, row, 1, str(url or ""))
    ws.cell(row=row, column=2, value=_dt.date.today().isoformat())
    _set_cell(ws, row, 3, str(reason or ""))
    _set_cell(ws, row, 4, str(raw_text or ""))

    _save_workbook(wb, tracker_path)

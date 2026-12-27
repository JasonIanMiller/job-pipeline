"""Writing to the tracker: the right sheet, by name, without losing formatting.

    python tests\\test_tracker.py
"""
import re
import zipfile

import helpers as t
from helpers import check

import openpyxl
import job_pipeline_core as core

ROW = {"company": "Tab Test Co", "role": "Shift Planner", "compensation": "=1+1",
       "location": "", "posting_url": "https://tab.example/1",
       "screening_result": "Proceed", "screening_reason": ""}


def companies(path, sheet="Pipeline"):
    wb = openpyxl.load_workbook(path)
    try:
        return [r[0] for r in wb[sheet].iter_rows(min_row=2, values_only=True)]
    finally:
        wb.close()


def edit(path, change):
    wb = openpyxl.load_workbook(path)
    change(wb)
    wb.save(path)
    wb.close()


# --- columns, and the duplicate check --------------------------------------------
path = t.new_tracker("columns.xlsx")
core.write_tracker_row(ROW, path)
row = t.rows(path)[-1]
check("missing columns are added", all(c in row for c in core.REQUIRED_COLUMNS), list(row))
check("your own columns and rows stay", t.rows(path)[0]["Notes"] == "Test row")
check("Date Applied is left for you", row["Date Applied"] is None)
for want, args in [
    (True, ("tab test co", " SHIFT planner ", None)),
    (True, ("", "", "https://tab.example/1")),
    (False, ("Tab Test Co", "Night Planner", "https://tab.example/2")),
]:
    check(f"duplicate check {args}", core.check_duplicate(*args, path) == want)

# --- sheets are found by name, never by position or by which one is open -------------
path = t.new_tracker("other_active.xlsx")
core.log_needs_review("text", "https://seed.example", "a reason", path)
edit(path, lambda wb: setattr(wb, "active", wb.sheetnames.index("Needs Review")))
core.write_tracker_row(ROW, path)
check("another sheet is open: the row still goes to Pipeline", "Tab Test Co" in companies(path))
check("...and not to the open one", "Tab Test Co" not in companies(path, "Needs Review"))

path = t.new_tracker("moved.xlsx")
core.log_needs_review("text", "https://seed.example", "a reason", path)
edit(path, lambda wb: wb.move_sheet("Needs Review", offset=-1))
core.write_tracker_row(ROW, path)
check("Pipeline is the second sheet: still found", "Tab Test Co" in companies(path))

path = t.new_tracker("renamed.xlsx")
edit(path, lambda wb: setattr(wb["Pipeline"], "title", "pipeline "))
core.write_tracker_row(ROW, path)
check("case and spaces don't matter", "Tab Test Co" in companies(path, "pipeline "))

path = t.new_tracker("gone.xlsx")
edit(path, lambda wb: setattr(wb["Pipeline"], "title", "Applications"))
try:
    core.write_tracker_row(ROW, path)
    check("no Pipeline sheet: an error, not a guess", False, "no error")
except ValueError as exc:
    check("no Pipeline sheet: an error, not a guess", "Pipeline" in str(exc), exc)
check("...and nothing is written", "Tab Test Co" not in companies(path, "Applications"))

# --- formatting on part of a cell survives a capture -------------------------------------
RUNS = ('<r><t xml:space="preserve">See </t></r><r><rPr><b/><u/><sz val="11"/></rPr>'
        '<t>a &amp; b.md</t></r><r><t xml:space="preserve"> &lt;now&gt;\nline 2</t></r>')
PLAIN = "See a & b.md <now>\nline 2"


def mixed_format_tracker(name, shared):
    """A tracker whose Posts!A2 has bold on part of its text, stored either the
    way Excel does (shared strings) or the way this tool does (inline)."""
    path = t.new_tracker(name)
    edit(path, lambda wb: (wb.create_sheet("Posts").append(["Notes", "Other"]),
                           wb["Posts"].append([PLAIN, "plain"])))
    with zipfile.ZipFile(path) as zf:
        parts = {i.filename: zf.read(i.filename) for i in zf.infolist()}
    strings = parts.get("xl/sharedStrings.xml", b"").decode("utf-8")
    if not strings:   # some openpyxl versions store every string inline
        strings = ('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"></sst>')
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
            b"</Types>", b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/'
            b'vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
    index = len(re.findall(r"<si\b", strings))
    cell = (f'<c r="A2" t="s"><v>{index}</v></c>' if shared
            else f'<c r="A2" t="inlineStr"><is>{RUNS}</is></c>')
    sheet = "xl/worksheets/sheet2.xml"
    text, changed = re.subn(r'<c r="A2".*?</c>', lambda _: cell,
                            parts[sheet].decode("utf-8"), flags=re.DOTALL)
    assert changed == 1
    parts[sheet] = text.encode("utf-8")
    parts["xl/sharedStrings.xml"] = strings.replace(
        "</sst>", f"<si>{RUNS}</si></sst>").encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for filename, data in parts.items():
            zf.writestr(filename, data)
    return path


for shared in (True, False):
    kind = "shared" if shared else "inline"
    path = mixed_format_tracker(kind + ".xlsx", shared)
    want = {"Posts": {"A2": RUNS}}
    check(f"{kind}: the test file has mixed formatting", core._rich_cells(path) == want)
    core.write_tracker_row(ROW, path)
    core.log_needs_review("text", "https://rich.example/2", "a reason", path)
    core.write_tracker_row(dict(ROW, company="Second Co"), path)
    check(f"{kind}: three writes later it's unchanged", core._rich_cells(path) == want)
    check(f"{kind}: the text is unchanged", companies(path, "Posts") == [PLAIN])
    check(f"{kind}: both rows are there", companies(path)[-2:] == ["Tab Test Co", "Second Co"])

path = mixed_format_tracker("changed.xlsx", True)
wb = core._load_workbook(path)
wb["Posts"]["A2"].value = "new text"
core._save_workbook(wb, path)
check("a changed cell keeps its new text", companies(path, "Posts") == ["new text"])

path = mixed_format_tracker("broken.xlsx", True)
original, core._rich_cells = core._rich_cells, lambda _path: 1 / 0
try:
    core.write_tracker_row(ROW, path)
finally:
    core._rich_cells = original
check("if keeping the formatting fails, the row is still saved", "Tab Test Co" in companies(path))

t.finish()

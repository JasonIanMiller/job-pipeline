"""The capture steps, with a stand-in for Claude. Nothing is started or sent.

    python tests\\test_host.py
"""
import io
import json
import os
import unittest.mock as mock

import helpers as t
from helpers import check

import openpyxl
import job_pipeline_host as host

SCHEMA = {
    "@type": "JobPosting",
    "title": "Director, Warehouse Planning",
    "hiringOrganization": {"@type": "Organization", "name": "Acme Corp"},
    "baseSalary": {"currency": "USD",
                   "value": {"minValue": 100000, "maxValue": 120000, "unitText": "YEAR"}},
    "jobLocation": {"address": {"addressLocality": "Denver", "addressRegion": "CO"}},
}
MESSAGE = {"url": "https://jobs.acme.example/1", "captured_timestamp": "2026-01-05T10:00:00Z",
           "schema_org_json": SCHEMA, "readability_text": "Acme Corp is hiring in Denver."}
NO_SCHEMA = {"url": "https://boards.example/2", "schema_org_json": None,
             "readability_text": "Widget Works seeks a Planner. Remote."}
FINE = {"reputational_flag": False, "reputational_reason": ""}
EXTRACTED = dict(FINE, company="Widget Works", role="Planner", comp_range="Not listed",
                 location="Remote")

# --- messages ---------------------------------------------------------------------
buf = io.BytesIO()
host.send_message(buf, {"detail": "héllo ünïcode"})
buf.seek(0)
check("a message survives the round trip", host.read_message(buf) == {"detail": "héllo ünïcode"})
check("no input: nothing to read", host.read_message(io.BytesIO()) is None)
check("a cut-off message: nothing to read",
      host.read_message(io.BytesIO(b"\x10\x00\x00\x00{}")) is None)

# --- Claude's answer -----------------------------------------------------------------
for text in ('{"a": 1}', '```json\n{"a": 1}\n```', 'Sure! {"a": 1} hope that helps'):
    check(f"reads {text!r}", host._extract_json_object(text) == {"a": 1})
for text in ("no json here", "{broken", '["array"]'):
    try:
        host._extract_json_object(text)
        check(f"refuses {text!r}", False)
    except host.HostLLMError:
        check(f"refuses {text!r}", True)

# --- the call itself, with a stand-in for the program ------------------------------------
def answer_with(stdout, code=0):
    done = host.subprocess.CompletedProcess([], code, stdout=stdout, stderr="")
    with mock.patch.object(host, "_find_claude", return_value="claude.exe"), \
            mock.patch.object(host.subprocess, "run", return_value=done) as run:
        try:
            return host.call_claude("the prompt", "the posting"), run
        except host.HostLLMError as exc:
            return str(exc), run


ENVELOPE = {"type": "result", "subtype": "success", "is_error": False, "result": '{"a": 1}'}
got, run = answer_with(json.dumps(ENVELOPE))
check("reads Claude Code's reply", got == {"a": 1}, got)
check("the posting goes in as input, not in the command",
      run.call_args.kwargs["input"] == "the posting" and "the posting" not in run.call_args.args[0])
check("the call has a time limit", run.call_args.kwargs["timeout"] == host.CLAUDE_TIMEOUT_S)
for name, args in [("an error reply", (json.dumps(dict(ENVELOPE, is_error=True)),)),
                   ("an unreadable reply", ("oops",)), ("a failed run", ("", 1))]:
    got, _ = answer_with(*args)
    check(f"{name} is refused", isinstance(got, str), got)

# Only claude.exe: a .cmd file would let text from a web page run commands.
bin_dir = os.path.join(t.TMP, "bin")
os.makedirs(bin_dir)
open(os.path.join(bin_dir, "claude.cmd"), "w").close()
with mock.patch.dict(os.environ, PATH=bin_dir), \
        mock.patch.object(os.path, "expanduser", return_value=t.TMP):
    try:
        check("claude.cmd is refused", False, host._find_claude())
    except host.HostLLMError as exc:
        check("claude.cmd is refused", "not as claude.exe" in str(exc), exc)
    open(os.path.join(bin_dir, "claude.exe"), "w").close()
    check("claude.exe is used", host._find_claude().lower().endswith("claude.exe"))

# --- the job details many sites put in the page -------------------------------------------
job = host._schema_jobposting({"@graph": [{"@type": "WebSite"}, SCHEMA]})
check("company", host._schema_company(job) == "Acme Corp")
check("role", host._schema_role(job) == "Director, Warehouse Planning")
check("pay", host._schema_comp(job) == "USD 100000-120000 per year", host._schema_comp(job))
check("location", host._schema_location(job) == "Denver, CO")
check("remote", host._schema_location({"jobLocationType": "TELECOMMUTE"}) == "Remote")
check("not a job", host._schema_jobposting({"@type": "Recipe"}) is None)


# --- one capture, start to finish --------------------------------------------------------
def capture(message, tracker, answer=FINE, error=None):
    host.TRACKER_PATH = tracker
    prompts = []

    def fake_claude(prompt, _text):
        prompts.append(prompt)
        if error:
            raise host.HostLLMError(error)
        return answer
    with mock.patch.object(host, "call_claude", side_effect=fake_claude):
        return host.handle_capture(message), prompts


t.write_rules()
tracker = t.new_tracker("capture.xlsx")
reply, prompts = capture(MESSAGE, tracker)
row = t.rows(tracker)[-1]
check("saved", reply["status"] == "success" and "Proceed" in reply["detail"], reply)
check("Claude is asked once", len(prompts) == 1)
check("...only about reputation, in your words",
      "Extract" not in prompts[0] and host.core.DEFAULT_REPUTATION_CRITERIA in prompts[0])
check("the row is right", (row["Company"], row["Comp Range"], row["Location"], row["Source"],
                           row["Date Applied"], row["Screening Result"])
      == ("Acme Corp", "USD 100000-120000 per year", "Denver, CO", "Browser Capture",
          None, "Proceed"), row)
reply, prompts = capture(MESSAGE, tracker)
check("again: already logged, and Claude isn't asked",
      reply["status"] == "already_logged" and not prompts, reply)


def posting(number, company, text):
    return {"url": f"https://jobs.example/{number}", "readability_text": text,
            "schema_org_json": {"@type": "JobPosting", "title": f"Planner {number}",
                                "hiringOrganization": {"name": company}}}


for number, company, text, answer, want in [
    (10, "Example Widgets, Inc.", "Plain role.", FINE, "Flagged"),
    (11, "Quiet Co", "Plain role.", dict(FINE, reputational_flag=True,
                                         reputational_reason="made up"), "Flagged"),
    (12, "Quiet Co", "Plain role.", FINE, "Proceed"),
]:
    reply, prompts = capture(posting(number, company, text), tracker, answer)
    got = t.rows(tracker)[-1]
    check(f"posting {number} is {want}, and is saved whatever its label",
          got["Posting URL"].endswith(str(number)) and got["Screening Result"] == want
          and len(prompts) == 1, got)
t.write_rules(companies='[companies]\n[companies."Quiet"]\nnames = ["quiet co"]')
capture(posting(15, "Quiet Co Ltd", "Plain role."), tracker)
check("an edit to the rules counts at the next capture",
      t.rows(tracker)[-1]["Screening Result"] == "Flagged", t.rows(tracker)[-1])
os.remove(t.RULES_FILE)
reply, _ = capture(posting(16, "Quiet Co", "Plain role."), tracker)
check("no rules file: saved as Check, and both the row and the message say so",
      t.rows(tracker)[-1]["Screening Result"] == "Check" and host.core.FALLBACK_NOTE in t.rows(tracker)[-1]["Screening Reason"]
      and host.core.FALLBACK_NOTE in reply["detail"], reply)
t.write_rules()

# --- no job details in the page: Claude reads the text -------------------------------------
tracker = t.new_tracker("extract.xlsx")
reply, prompts = capture(NO_SCHEMA, tracker, EXTRACTED)
row = t.rows(tracker)[-1]
check("Claude's reading is saved", reply["status"] == "success" and "Extract" in prompts[0]
      and (row["Company"], row["Role"]) == ("Widget Works", "Planner"), row)
reply, _ = capture(dict(NO_SCHEMA, url="https://elsewhere.example/2"), tracker, EXTRACTED)
check("the same job on another site: already logged", reply["status"] == "already_logged", reply)
reply, prompts = capture(dict(NO_SCHEMA, url="https://boards.example/3",
                              schema_org_json={"@type": "JobPosting", "title": "Planner"}),
                         t.new_tracker("partial.xlsx"), EXTRACTED)
check("no company in the page's details: Claude reads the text",
      reply["status"] == "success" and "Extract" in prompts[0], reply)

# --- anything that can't be finished goes to Needs Review --------------------------------------
for name, message, kw in [
    ("Claude fails", MESSAGE, dict(error="claude call timed out after 60s")),
    ("no company or role found", NO_SCHEMA, dict(answer=dict(EXTRACTED, company="", role=""))),
    ("an address and nothing else", {"url": "https://x.example/e", "readability_text": "  "}, {}),
]:
    tracker = t.new_tracker(name + ".xlsx")
    reply, _ = capture(message, tracker, **kw)
    saved = t.rows(tracker, "Needs Review")
    check(f"{name}: Needs Review", reply["status"] == "needs_review"
          and saved[0]["url"] == message["url"] and saved[0]["reason"], reply)
for name, message in [("an empty message", {}), ("not a message", "text")]:
    reply, prompts = capture(message, t.new_tracker("empty.xlsx"))
    check(f"{name}: an error, and Claude isn't asked",
          reply["status"] == "error" and not prompts, reply)
reply, prompts = capture(MESSAGE, os.path.join(t.TMP, "missing.xlsx"))
check("no tracker: the message says to make one, and Claude isn't asked",
      reply["status"] == "error" and "No tracker" in reply["detail"] and not prompts, reply)

# --- a phrase in place of a name is a missing name ------------------------------------------------
def capture_names(number, company, role, schema=None):
    path = t.new_tracker(f"names{number}.xlsx")
    message = dict(NO_SCHEMA, url=f"https://boards.example/n{number}", schema_org_json=schema)
    got, asked = capture(message, path, dict(EXTRACTED, company=company, role=role))
    return got["status"], [(r["Company"], r["Role"]) for r in t.rows(path)[1:]], asked


number = 0
for company in ["Not stated in posting", "Not specified", "Unknown", "N/A", "n/a.", "None", "null",
                "not explicitly stated in the job posting", "Undisclosed", "Unnamed client",
                "Company name not provided", "Company: not stated", "[Not listed]",
                "Not stated (agency posting)", "Confidential", "Confidential employer", "-", "  "]:
    number += 1
    got = capture_names(number, company, "Planner")
    check(f"company {company!r}: Needs Review, and no row", got[:2] == ("needs_review", []), got[:2])
for role in ["Not stated in posting", "Unknown", "N/A", "Job title not stated", ""]:
    number += 1
    got = capture_names(number, "Widget Works", role)
    check(f"role {role!r}: Needs Review, and no row", got[:2] == ("needs_review", []), got[:2])
for company in ["Unknown Lantern Bakery", "Not Your Average Lantern", "Confidential Shredding Widgets",
                "None Such Widgets", "Anonymous Lantern LLC", "NA Widget Works", "N/A Widgets",
                "The Client Company", "Widget Works (not stated)", "84 Lanterns", "\u82b1\u706f"]:
    number += 1
    got = capture_names(number, company, "Planner")
    check(f"company {ascii(company)} is a name, and is saved as given",
          got[:2] == ("success", [(company, "Planner")]), ascii(got[:2]))
for role in ["Confidential Assistant", "Title Clerk"]:
    number += 1
    got = capture_names(number, "Widget Works", role)
    check(f"role {role!r} is a role, and is saved as given",
          got[:2] == ("success", [("Widget Works", role)]), got[:2])
got = capture_names("a", "Not stated", "Clerk", {"@type": "JobPosting", "title": "Planner"})
check("role from the page, but no company: Needs Review", got[:2] == ("needs_review", []), got[:2])
got = capture_names("b", "Not stated", "Planner",
                    {"@type": "JobPosting", "hiringOrganization": {"name": "Widget Works"}})
check("the page's company wins over a phrase",
      got[:2] == ("success", [("Widget Works", "Planner")]), got[:2])
check("Claude is told to leave a missing company or role blank",
      'company: the hiring company\'s name; use ""' in got[2][0]
      and 'role: the job title; use ""' in got[2][0], got[2][0])

# --- a number code before the company: compared without it, saved with it --------------------------
t.write_rules(companies='[companies]\n[companies."Summit"]\nnames = ["Summit, Inc."]')
tracker = t.new_tracker("code.xlsx")
for number, company, want in [(20, "020 Summit, Inc.", "Flagged"),
                              (21, "020 Summit Dental, Inc.", "Proceed")]:
    capture(posting(number, company, "Plain role."), tracker)
    got = t.rows(tracker)[-1]
    check(f"{company!r} is {want}, and its name is saved as given",
          (got["Company"], got["Screening Result"]) == (company, want), got)
t.write_rules()

# --- text from a web page must never become a formula --------------------------------------------
tracker = t.new_tracker("formula.xlsx")
capture(NO_SCHEMA, tracker, dict(EXTRACTED, company='=HYPERLINK("http://evil.example","Acme")',
                                 role="=1+2", comp_range="=CMD|' /C calc'!A0", location="@SUM(1)"))
wb = openpyxl.load_workbook(tracker)
cells = [c for c in wb["Pipeline"][3] if c.value is not None]
check("formulas in a posting stay plain text", len(cells) >= 6
      and all(c.data_type == "s" for c in cells), [(c.value, c.data_type) for c in cells])
wb.close()

t.finish()

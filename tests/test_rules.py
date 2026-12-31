"""The rules file, the company check, and the label with its reason.

    python tests\test_rules.py
"""
import hashlib
import os

import helpers as t
from helpers import check

import job_pipeline_core as core
import job_pipeline_host as host


def load(**kw):
    return core.load_rules(t.write_rules(**kw))


def label(company="Acme Corp", rules=None, reputation=(False, "")):
    return host.choose_label(core.check_company(company, rules), *reputation)


def listed(name, key="names"):
    return load(companies=f'[companies]\n[companies."Entry"]\n{key} = ["{name}"]')


# --- the file -----------------------------------------------------------------
r = load()
check("it loads", not r.fallback, r.problems)
with open(t.RULES_FILE, "rb") as fh:
    raw = fh.read()
check("the tag has the version and the file's hash",
      r.tag == f"rules v7 {hashlib.sha256(raw).hexdigest()[:8]}", r.tag)
check("both companies are read", set(r.companies) == {"Example Widgets", "Sample Bakery"})
check("built-in reputation wording by default",
      r.reputation_criteria == core.DEFAULT_REPUTATION_CRITERIA)
r = load(extra='reputation_criteria = "Flag only made-up companies."')
check("your own reputation wording is used",
      r.reputation_criteria == "Flag only made-up companies.")
r = load(companies="[companies]")
check("an empty company list is fine", not r.fallback and r.companies == {}, r.problems)
for name, data in [("Windows line endings", raw.replace(b"\n", b"\r\n")),
                   ("a byte order mark", b"\xef\xbb\xbf" + raw)]:
    with open(t.RULES_FILE, "wb") as fh:
        fh.write(data)
    r = core.load_rules(t.RULES_FILE)
    check(f"{name} is fine", len(r.companies) == 2 and not r.fallback, r.problems)

example = core.load_rules(os.path.join(t.PROJECT_DIR, "screening_rules.example.toml"))
check("the example file loads", not example.fallback and len(example.companies) == 2,
      example.problems)
check("the example's reputation wording is the built-in wording",
      " ".join(example.reputation_criteria.split()) == core.DEFAULT_REPUTATION_CRITERIA,
      example.reputation_criteria)

# --- anything wrong with the file: Check instead of Proceed, and the row says so -------------
for name, kw in [
    ("no company table", dict(companies="")),
    ("names that aren't text", dict(companies='[companies."Entry"]\nnames = [1]')),
    ("an entry with no names", dict(companies='[companies."Entry"]\nnames = []')),
    ("not a rules file", dict(text="just some words")),
    ("an empty file", dict(text="")),
    ("reputation wording that isn't text", dict(extra="reputation_criteria = 5")),
]:
    r = load(**kw)
    lab, reason = label(rules=r)
    check(f"{name}: Check", r.fallback and lab == "Check", lab)
    check(f"{name}: the reason says so", core.FALLBACK_NOTE in reason, reason)
for name, kw in [
    ("name instead of names", dict(companies='[companies."Entry"]\nname = ["a"]\nfuzzy = ["b"]')),
    ("[company] beside [companies]", dict(companies='[companies]\n[company."Entry"]\nnames = ["a"]')),
    ("a misspelled reputation setting", dict(extra='reputation_criterea = "Flag nothing."')),
]:
    lab, reason = label(rules=load(**kw))
    check(f"{name}: Check, and the reason says so",
          lab == "Check" and core.FALLBACK_NOTE in reason, reason)
lab, reason = label("Example Widgets", load(extra="reputation_criteria = 5"))
check("only the reputation wording is wrong: your list still counts",
      lab == "Flagged" and core.FALLBACK_NOTE in reason, reason)
with open(t.RULES_FILE, "wb") as fh:
    fh.write(b"\xff\xfe\x00bad")
check("not text: Check", label(rules=core.load_rules(t.RULES_FILE))[0] == "Check")
os.remove(t.RULES_FILE)
for name, path in [("missing file", t.RULES_FILE), ("a folder", t.TMP), ("no path", None)]:
    r = core.load_rules(path)
    lab, reason = label(rules=r)
    check(f"{name}: Check, and the reason says the list wasn't available",
          lab == "Check" and r.tag == "rules not read" and core.NO_NAMES_NOTE in reason, reason)
check("no rules passed: Check", label(rules=None)[0] == "Check")

# --- the company check ------------------------------------------------------------
RULES = load()
for company in ("Example Widgets", "EXAMPLE WIDGETS, INC.", "Example Widgets Canada",
                "Exampel Widgets", "EW Holdings LLC", "Sample Bakery"):
    lab, reason = label(company, RULES)
    check(f"{company} is flagged", lab == "Flagged" and "Listed company" in reason, reason)
for company in ("Example Foods", "Widgets Example", "Samples Baked Right", "Acme Corp", ""):
    lab, reason = label(company, RULES)
    check(f"{company!r} is not flagged", lab == "Proceed", reason)
check("a short, common name matches longer ones, as the README says",
      label("Summit Dental", listed("summit"))[0] == "Flagged")
for name in ("Summit, Inc.", "Summit Inc", "SUMMIT COMPANY", "Summit LLC", "Summit Co., Inc."):
    for key in ("names", "fuzzy"):
        rules = listed(name, key)
        for company in ("Summit", "Summit, Inc.", "summit llc", "Summit Co., Inc."):
            check(f"listed as {name!r} ({key}): {company} is flagged",
                  label(company, rules)[0] == "Flagged")
        for company in ("Summit Dental", "Summit Dental, Inc.", "North Summit LLC"):
            check(f"listed as {name!r} ({key}): {company} is not",
                  label(company, rules)[0] == "Proceed")
        check(f"listed as {name!r} ({key}): only fuzzy flags a misspelling",
              label("Summits Inc.", rules)[0] == ("Flagged" if key == "fuzzy" else "Proceed"))
rules = listed("Example Widgets Co", "fuzzy")
check("a misspelling of a longer name listed with its ending is flagged",
      label("Exampel Widgets LLC", rules)[0] == "Flagged")
check("but a longer name isn't",
      label("Example Widgets Dental", rules)[0] == "Proceed")
check("punctuation in a listed name doesn't matter",
      label("Birch Oak and Pine LLC", listed("Birch, Oak and Pine"))[0] == "Flagged")


# --- a number code before the company name --------------------------------------------------
def flags(name, company, key="names"):
    return label(company, listed(name, key))[0] == "Flagged"


for name in ("Summit, Inc.", "Summit LLC", "Summit Co., Ltd."):
    for key in ("names", "fuzzy"):
        for company in ("020 Summit, Inc.", "3500 Summit", "20 SUMMIT CORP.", "020  Summit Co., Inc."):
            check(f"listed as {name!r} ({key}): {company!r} is flagged", flags(name, company, key))
        for company in ("020 Summit Dental, Inc.", "020 Blue Summit LLC", "020 Acme Corp", "020 Inc.",
                        "020", "7 Summit, Inc.", "A20 Summit, Inc.", "Summit 020 Dental"):
            check(f"listed as {name!r} ({key}): {company!r} is not", not flags(name, company, key))
check("a code and a misspelling: only fuzzy flags it",
      flags("Summit, Inc.", "020 Sumit, Inc.", "fuzzy") and not flags("Summit, Inc.", "020 Sumit, Inc."))
check("a code before a name listed without an ending",
      flags("summit", "020 Summit Dental") and not flags("summit", "020 Summitry"))
check("a code before a listed name with punctuation",
      flags("Birch, Oak and Pine", "020 Birch Oak and Pine LLC"))
for key in ("names", "fuzzy"):
    check(f"a name that starts with a number matches itself, with or without a code ({key})",
          flags("84 Lanterns, Inc.", "84 Lanterns", key) and flags("84 Lanterns, Inc.", "020 84 Lanterns LLC", key))
    check(f"a number that is part of a listed name still counts ({key})",
          not flags("84 Lanterns, Inc.", "Lanterns, Inc.", key))
check("known limit: a number that belongs to the company's name is read as a code",
      flags("Lanterns, Inc.", "84 Lanterns"))
check("a one-letter name after a code",
      flags("q", "020 Q, Inc.") and not flags("q", "020 Q-energy"))

# --- the label and its reason --------------------------------------------------------
lab, reason = label(rules=RULES, reputation=(True, "a made-up reason"))
check("a reputation flag is Flagged", lab == "Flagged" and "a made-up reason" in reason, reason)
lab, reason = label("Example Widgets", RULES, (True, "a made-up reason"))
check("both reasons are kept", "Example Widgets" in reason and "a made-up reason" in reason, reason)
lab, reason = label(rules=RULES)
check("the tag ends the reason", reason == f"No screening rule matched [{RULES.tag}]", reason)
lab, reason = label("Example Widgets", RULES, (True, "word " * 400))
check("a long reason is cut, but not its tag",
      len(reason) <= host._REASON_MAX and reason.endswith(f"[{RULES.tag}]"), len(reason))

t.finish()

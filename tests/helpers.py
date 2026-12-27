"""Shared by the tests. All data is made up, and everything happens in a temp
folder: no real tracker, no network, no registry, and no real Claude call.

Import this before job_pipeline_host: it points the host at the temp folder.
"""
import json
import os
import shutil
import struct
import subprocess
import sys
import tempfile

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PROJECT_DIR)
HOST_PY = os.path.join(PROJECT_DIR, "job_pipeline_host.py")

try:
    import openpyxl
except ImportError:
    sys.exit("The tests need openpyxl. Run: python -m pip install openpyxl")

TMP = tempfile.mkdtemp(prefix="job_pipeline_test_")
os.environ["JOB_PIPELINE_TRACKER"] = os.path.join(TMP, "default.xlsx")
os.environ["JOB_PIPELINE_LOG"] = os.path.join(TMP, "host.log")
os.environ["JOB_PIPELINE_VENDOR_ROOT"] = os.path.join(TMP, "packages")
os.environ["JOB_PIPELINE_FALLBACK_CANDIDATES"] = ""   # no other Pythons

RULES_FILE = os.path.join(TMP, "screening_rules.toml")   # beside every test tracker
RULES_VERSION = "7"
COMPANIES = '''
[companies]

[companies."Example Widgets"]
names = ["example widgets", "ew holdings"]
fuzzy = ["example widgets"]

[companies."Sample Bakery"]
names = ["sample bakery"]
fuzzy = []
'''

failures = []
count = 0


def check(name, ok, detail=""):
    global count
    count += 1
    if not ok:
        failures.append(name)
        print(f"[FAIL] {name}  -- {detail}")


def finish():
    """Report, clean up, and exit: 0 if every check passed."""
    name = os.path.basename(sys.argv[0])
    if failures:
        print(f"{name}: {len(failures)} of {count} checks FAILED. Temp files kept in {TMP}")
        sys.exit(1)
    shutil.rmtree(TMP, ignore_errors=True)
    print(f"{name}: all {count} checks passed")
    sys.exit(0)


def write_rules(version=RULES_VERSION, companies=COMPANIES, extra="", text=None):
    if text is None:
        text = f'version = "{version}"\n{extra}\n{companies}'
    with open(RULES_FILE, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)
    return RULES_FILE


def new_tracker(name):
    """A tracker as the README says to make it, with one row in it."""
    path = os.path.join(TMP, name)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Pipeline"
    ws.append(["Company", "Role", "Date Applied", "Comp Range", "Notes"])
    ws.append(["Placeholder Foods", "Shift Planner", None, "Not listed", "Test row"])
    wb.save(path)
    wb.close()
    return path


def rows(path, sheet="Pipeline"):
    """The sheet's rows below the header, as dictionaries."""
    wb = openpyxl.load_workbook(path)
    try:
        values = [list(r) for r in wb[sheet].iter_rows(values_only=True)]
    finally:
        wb.close()
    return [dict(zip(values[0], r)) for r in values[1:]]


def frame(obj):
    data = json.dumps(obj).encode("utf-8")
    return struct.pack("<I", len(data)) + data


def replies(blob):
    """Every reply in the host's output; fails on any stray byte."""
    out = []
    while blob:
        (size,) = struct.unpack("<I", blob[:4])
        out.append(json.loads(blob[4:4 + size].decode("utf-8")))
        blob = blob[4 + size:]
    return out


def run_host(stdin, env=None, exe=None, timeout=120):
    return subprocess.run([exe or sys.executable, "-u", HOST_PY], input=stdin,
                          capture_output=True, env=dict(os.environ, **(env or {})),
                          timeout=timeout)

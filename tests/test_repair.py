"""After a Python upgrade, openpyxl is gone. The host installs its own copy, checks it,
and falls back to another Python if it has to. Here pip is a stand-in, and the
"upgraded" Python is a real one with no packages (a virtual environment).

    python tests\\test_repair.py
"""
import json
import os
import subprocess
import sys

import helpers as t
from helpers import check

import et_xmlfile
import openpyxl
import job_pipeline_host as host

BARE = os.path.join(t.TMP, "bare python")
subprocess.run([sys.executable, "-m", "venv", "--without-pip", BARE], check=True,
               capture_output=True, timeout=120)
BARE_EXE = os.path.join(BARE, "Scripts", "python.exe")
p = subprocess.run([BARE_EXE, "-c", "import openpyxl"], capture_output=True, timeout=60)
check("the bare Python has no openpyxl", p.returncode != 0)

# Answered without Claude: an address and nothing else goes to Needs Review.
MESSAGE = t.frame({"url": "https://repair.example/1", "readability_text": ""})


class Setup:
    def __init__(self, name, mode, **env):
        self.root = os.path.join(t.TMP, name)
        self.packages = os.path.join(self.root, "packages")
        self.lib = os.path.join(self.packages, "lib-" + host._py_tag())
        self.log = os.path.join(self.root, "pip.log")
        os.makedirs(self.root)
        self.env = dict(
            JOB_PIPELINE_TRACKER=t.new_tracker(name + ".xlsx"),
            JOB_PIPELINE_VENDOR_ROOT=self.packages,
            JOB_PIPELINE_PIP_CMD=json.dumps(
                [sys.executable, os.path.join(t.PROJECT_DIR, "tests", "fake_pip.py")]),
            FAKEPIP_MODE=mode, FAKEPIP_LOG=self.log, FAKEPIP_SAFE_ROOT=self.root,
            FAKEPIP_SOURCES=json.dumps([os.path.dirname(openpyxl.__file__),
                                        os.path.dirname(et_xmlfile.__file__)]), **env)

    def run(self, **env):
        p = t.run_host(MESSAGE, dict(self.env, **env), exe=BARE_EXE)
        got = t.replies(p.stdout)
        return (got[0] if len(got) == 1 else {"status": got}), p

    def pip_calls(self):
        if not os.path.exists(self.log):
            return []
        with open(self.log, encoding="utf-8") as fh:
            return [json.loads(line) for line in fh]


# --- it repairs itself, once, in its own folder ----------------------------------------
s = Setup("missing", "copy")
got, p = s.run()
calls = s.pip_calls()
check("openpyxl is missing: the capture is still answered",
      got["status"] == "needs_review" and p.returncode == 0, f"{got} {p.stderr[-400:]}")
check("one install, of the known-good versions", len(calls) == 1
      and any(a.startswith("openpyxl>=3.1") for a in calls[0]["args"]), calls)
check("into the host's own folder", os.path.isfile(os.path.join(s.lib, "openpyxl", "__init__.py")))
check("pip can't read the messages from Firefox", calls and calls[0]["stdin"] == 0, calls)
got, _ = s.run()
check("next time there's nothing to install",
      got["status"] == "needs_review" and len(s.pip_calls()) == 1, got)

# --- an install is checked before it's used ------------------------------------------------
s = Setup("known_good_broken", "known-good-broken")
got, _ = s.run()
check("the first versions don't work: the newest are tried",
      got["status"] == "needs_review" and len(s.pip_calls()) == 2, got)
s = Setup("all_broken", "all-broken")
got, p = s.run()
check("nothing works: the capture gets the reason", got["status"] == "error"
      and "tracker check" in got["detail"], got)
check("...with an exit code of its own", p.returncode == host.EXIT_DEGRADED, p.returncode)
check("...and the broken packages are not kept", not os.path.isdir(s.lib))

# --- it can't be installed ----------------------------------------------------------------
s = Setup("no_network", "no-network")
got, _ = s.run()
check("no network: the message says so", got["status"] == "error"
      and "no internet connection" in got["detail"], got)
s = Setup("denied", "denied")
got, p = s.run(JOB_PIPELINE_FALLBACK_CANDIDATES=sys.executable)
check("another Python that works takes over", got["status"] == "needs_review"
      and p.returncode == 0 and b"FALLBACK:" in p.stderr, f"{got} {p.stderr[-400:]}")
got, p = s.run()
check("with no other Python, the message has a fix to run", got["status"] == "error"
      and "Manual fix" in got["detail"], got)

# --- what a failed pip run means --------------------------------------------------------------
LOG = os.path.join(t.TMP, "pip.log")
NONE = ("ERROR: Could not find a version that satisfies the requirement openpyxl<3.2,>=3.1 "
        "(from versions: none)\nERROR: No matching distribution found for openpyxl<3.2,>=3.1")
for want, text in [
    ("nopip", "python.exe: No module named pip"),
    ("disk", "ERROR: Could not install packages due to an OSError: [Errno 28] No space left on device"),
    ("network", "WARNING: Retrying (Retry(total=0)) after connection broken by "
                "'NewConnectionError: getaddrinfo failed': /simple/openpyxl/\n" + NONE),
    ("ssl", "WARNING: Retrying (Retry(total=0)) after connection broken by 'SSLError("
            "[SSL: CERTIFICATE_VERIFY_FAILED] certificate verify failed)': /simple/openpyxl/\n" + NONE),
    ("hash", "ERROR: THESE PACKAGES DO NOT MATCH THE HASHES FROM THE REQUIREMENTS FILE."),
    ("pin", NONE.replace("none", "4.0.0, 4.0.1")),
    ("other", "ERROR: something nobody has seen before"),
]:
    with open(LOG, "w", encoding="utf-8") as fh:
        fh.write(text)
    kind, why = host._explain_pip_failure(1, LOG)
    check(f"pip failure: {want}", kind == want, f"got {kind}: {why}")

t.finish()

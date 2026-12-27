"""Stands in for "python -m pip install --target FOLDER ..." in the tests. It copies
packages already on this computer, uses no network, and refuses to write outside
the test's temp folder. Every call is logged.
"""
import json
import os
import shutil
import sys

args = sys.argv[1:]
mode = os.environ["FAKEPIP_MODE"]
known_good = any("<" in a for a in args)   # the first set names a version range
with open(os.environ["FAKEPIP_LOG"], "a", encoding="utf-8") as log:
    log.write(json.dumps({"args": args, "stdin": len(sys.stdin.buffer.read())}) + "\n")

if mode == "no-network":
    print("WARNING: Retrying (Retry(total=0)) after connection broken by "
          "'NewConnectionError: getaddrinfo failed': /simple/openpyxl/\n"
          "ERROR: Could not find a version that satisfies the requirement "
          "openpyxl<3.2,>=3.1 (from versions: none)\n"
          "ERROR: No matching distribution found for openpyxl<3.2,>=3.1")
    sys.exit(1)
if mode == "denied":
    print("ERROR: Could not install packages due to an OSError: [WinError 5] Access is denied")
    sys.exit(1)

target = os.path.normcase(os.path.abspath(args[args.index("--target") + 1]))
if not target.startswith(os.path.normcase(os.environ["FAKEPIP_SAFE_ROOT"]) + os.sep):
    sys.exit(f"fake pip refuses to write outside the test folder: {target}")
for source in json.loads(os.environ["FAKEPIP_SOURCES"]):
    shutil.copytree(source, os.path.join(target, os.path.basename(source)),
                    ignore=shutil.ignore_patterns("__pycache__"))
if mode == "all-broken" or (mode == "known-good-broken" and known_good):
    # a release that installs and imports, but no longer works the same way
    with open(os.path.join(target, "openpyxl", "__init__.py"), "a", encoding="utf-8") as fh:
        fh.write("\ndef load_workbook(*a, **k):\n    raise RuntimeError('changed')\n")
print("Successfully installed et_xmlfile openpyxl")

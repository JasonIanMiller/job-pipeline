"""Runs every test file, at the same time. Exit code 0 if everything passed.

    python tests\\run_tests.py
"""
import glob
import os
import subprocess
import sys

here = os.path.dirname(os.path.abspath(__file__))
running = [subprocess.Popen([sys.executable, "-B", path], stdout=subprocess.PIPE,
                            stderr=subprocess.STDOUT)
           for path in sorted(glob.glob(os.path.join(glob.escape(here), "test_*.py")))]
failed = 0
for p in running:
    output, _ = p.communicate()
    print(output.decode("utf-8", "replace").strip())
    failed += p.returncode != 0
print("ALL TESTS PASSED" if not failed else f"{failed} TEST FILE(S) FAILED")
sys.exit(1 if failed else 0)

"""The host as Firefox runs it: a separate program that gets messages as bytes. The
Claude call is replaced; everything else is real.

    python tests\\test_pipes.py
"""
import json
import os
import struct
import subprocess
import sys
import threading

import helpers as t
from helpers import check

t.write_rules()
DRIVER = os.path.join(t.TMP, "driver.py")
with open(DRIVER, "w", encoding="utf-8") as fh:
    fh.write("""import json, os, sys, time
sys.path.insert(0, sys.argv[1])
import job_pipeline_host as host
def fake_claude(prompt, text):
    time.sleep(float(os.environ["FAKE_DELAY"]))
    return json.loads(os.environ["FAKE_ANSWER"])
host.call_claude = fake_claude
host._run_and_exit()
""")


def run(stdin, tracker, company="Pipe Test Co", delay=0):
    answer = {"company": company, "role": "Planner", "comp_range": "Not listed",
              "location": "", "reputational_flag": False, "reputational_reason": ""}
    env = dict(os.environ, JOB_PIPELINE_TRACKER=tracker, FAKE_DELAY=str(delay),
               FAKE_ANSWER=json.dumps(answer))
    p = subprocess.run([sys.executable, "-u", DRIVER, t.PROJECT_DIR], input=stdin,
                       capture_output=True, env=env, timeout=120)
    return t.replies(p.stdout), p


def message(number):
    return t.frame({"url": f"https://pipe.example/{number}", "schema_org_json": None,
                    "readability_text": "Pipe Test Co seeks a Planner."})


tracker = t.new_tracker("pipes.xlsx")
got, p = run(message(1) + message(1), tracker)
check("two messages, two replies", [r["status"] for r in got] == ["success", "already_logged"],
      f"{got} {p.stderr[-300:]}")
check("a clean exit when Firefox closes the connection", p.returncode == 0, p.returncode)
check("the row is in the tracker", t.rows(tracker)[-1]["Company"] == "Pipe Test Co")

# --- broken input gets an answer, not a crash -----------------------------------------
deep = (b'{"url": "https://deep.example/1", "schema_org_json": '
        + b"[" * 200_000 + b"]" * 200_000 + b"}")
for name, data in [("not JSON", struct.pack("<I", 5) + b"nope!"),
                   ("a length far too large", struct.pack("<I", 200_000_000) + b"tiny"),
                   ("nested too deeply", struct.pack("<I", len(deep)) + deep)]:
    got, p = run(data, tracker)
    check(f"{name}: an error reply and a clean exit",
          [r["status"] for r in got] == ["error"] and p.returncode == 0,
          f"{str(got)[:200]} {p.returncode}")


# --- two Firefox windows at once -----------------------------------------------------------
def both(tracker, jobs):
    got = []
    threads = [threading.Thread(target=lambda n=number, c=company: got.extend(
        run(message(n), tracker, c, delay=1.0)[0])) for number, company in jobs]
    for th in threads:
        th.start()
    for th in threads:
        th.join()
    return sorted(r["status"] for r in got)


tracker = t.new_tracker("two.xlsx")
got = both(tracker, [(10, "First Co"), (11, "Second Co")])
check("two postings at once: both are saved", got == ["success", "success"]
      and {"First Co", "Second Co"} <= {r["Company"] for r in t.rows(tracker)}, got)
tracker = t.new_tracker("same.xlsx")
got = both(tracker, [(12, "Same Co"), (12, "Same Co")])
check("the same posting twice at once: one row", got == ["already_logged", "success"]
      and [r["Company"] for r in t.rows(tracker)].count("Same Co") == 1, got)

t.finish()

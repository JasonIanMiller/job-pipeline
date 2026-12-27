"""The launcher install_host.ps1 writes, run the way Firefox runs it, and the health
check. The installer itself is never run, so nothing is registered.

    python tests\\test_launcher.py
"""
import json
import os
import re
import shutil
import subprocess
import sys

import helpers as t
from helpers import check

import et_xmlfile
import openpyxl


def read(name):
    with open(os.path.join(t.PROJECT_DIR, name), encoding="utf-8-sig") as fh:
        return fh.read()


# --- the names that must agree -----------------------------------------------------------
install, uninstall, health = (read(f) for f in
                              ("install_host.ps1", "uninstall_host.ps1", "check_host.ps1"))
background = read(os.path.join("extension", "background.js"))
manifest = json.loads(read(os.path.join("extension", "manifest.json")))
addon_id = manifest["browser_specific_settings"]["gecko"]["id"]
names = {re.search(r'\$hostName = "([^"]+)"', install).group(1),
         re.search(r'\$hostName = "([^"]+)"', uninstall).group(1),
         re.search(r'NATIVE_HOST = "([^"]+)"', background).group(1)}
check("installer, uninstaller, and add-on use one host name", len(names) == 1, names)
check("the add-on ID is set in one place", not any(addon_id in s for s in (install, health)))
for path in [*manifest["background"]["scripts"], *manifest["icons"].values()]:
    check(f"{path} exists", os.path.isfile(os.path.join(t.PROJECT_DIR, "extension", path)))

# --- a copy of the project, in a folder with a space and an "&" ---------------------------
PROJECT = os.path.join(t.TMP, "jobs & more")
os.makedirs(os.path.join(PROJECT, "extension"))
for name in ("job_pipeline_host.py", "job_pipeline_core.py", "check_host.ps1",
             os.path.join("extension", "manifest.json")):
    shutil.copyfile(os.path.join(t.PROJECT_DIR, name), os.path.join(PROJECT, name))
template = re.search(r"\$launcherTemplate = @'\r?\n(.*?)\r?\n'@", install, re.DOTALL).group(1)
launcher = os.path.join(PROJECT, "job_pipeline_host.bat")
with open(launcher, "w", encoding="ascii", newline="") as fh:   # as the installer does
    fh.write(re.sub(r"\r?\n", "\r\n", template) + "\r\n")
check("no Python path is built in", not re.search(r"Python3\d\d", re.sub(
    r"(?m)^rem .*$", "", template)))

SYSTEM32 = os.path.join(os.environ["SystemRoot"], "System32")
COMSPEC = os.path.join(SYSTEM32, "cmd.exe")
POWERSHELL = os.path.join(SYSTEM32, "WindowsPowerShell", "v1.0", "powershell.exe")
ENV = dict(os.environ, JOB_PIPELINE_TRACKER=t.new_tracker("launcher.xlsx"),
           # whichever Python the launcher finds may lack openpyxl
           JOB_PIPELINE_PIP_CMD=json.dumps(
               [sys.executable, os.path.join(t.PROJECT_DIR, "tests", "fake_pip.py")]),
           FAKEPIP_MODE="copy", FAKEPIP_LOG=os.path.join(t.TMP, "pip.log"),
           FAKEPIP_SAFE_ROOT=t.TMP,
           FAKEPIP_SOURCES=json.dumps([os.path.dirname(openpyxl.__file__),
                                       os.path.dirname(et_xmlfile.__file__)]))
MESSAGE = t.frame({"url": "https://launcher.example/1", "readability_text": ""})


def firefox(env, bat=launcher):
    """Start the launcher with the exact command line Firefox uses."""
    p = subprocess.run(f'"{COMSPEC}" /s /c ""{bat}" "{PROJECT}\\job_pipeline_host.json" '
                       f'{addon_id}"', input=MESSAGE, capture_output=True, env=env, timeout=300)
    return [r["status"] for r in t.replies(p.stdout)], p


def health_check(env, bat=launcher):
    p = subprocess.run([POWERSHELL, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        os.path.join(PROJECT, "check_host.ps1"), "-Launcher", bat],
                       capture_output=True, env=env, timeout=300)
    return p.returncode, (p.stdout + p.stderr).decode("utf-8", "replace")


got, p = firefox(ENV)
check("Firefox's command line works, and a capture is answered",
      got == ["needs_review"] and p.returncode == 0, f"{got} {p.returncode} {p.stderr[-300:]}")
code, text = health_check(ENV)
check("the health check says OK", code == 0 and "OK - " in text, text)
with open(os.path.join(PROJECT, "job_pipeline_core.py"), "a", encoding="utf-8") as fh:
    fh.write("\nthis is not python\n")
code, text = health_check(ENV)
check("a damaged file: the health check says which kind of problem",
      code == 1 and "cannot load its own code" in text, text)
shutil.copyfile(os.path.join(t.PROJECT_DIR, "job_pipeline_core.py"),
                os.path.join(PROJECT, "job_pipeline_core.py"))

# --- finding Python with nothing on PATH -------------------------------------------------------
# This copy looks for C:\Qython3 folders, so a real C:\Python3 folder can't get in the way.
alone = os.path.join(PROJECT, "alone.bat")
with open(launcher, "rb") as src, open(alone, "wb") as dst:
    dst.write(src.read().replace(b"C:\\Python3", b"C:\\Qython3"))
empty = os.path.join(t.TMP, "empty")
os.makedirs(empty)
hidden = dict(ENV, PATH=SYSTEM32, LOCALAPPDATA=empty, ProgramFiles=empty)
got, p = firefox(hidden, alone)
check("no Python: exit code 9009", got == [] and p.returncode == 9009, f"{got} {p.returncode}")
code, text = health_check(hidden, alone)
check("no Python: the health check says so", code == 1 and "no usable Python" in text, text)
for folder in (os.path.join("Programs", "Python", "Python399"),
               os.path.join("Python", "pythoncore-3.99-64")):
    local = os.path.join(t.TMP, "local " + os.path.basename(folder))
    home = os.path.join(local, folder)
    subprocess.run([sys.executable, "-m", "venv", "--without-pip", home], check=True,
                   capture_output=True, timeout=120)
    shutil.copyfile(os.path.join(home, "Scripts", "python.exe"), os.path.join(home, "python.exe"))
    got, p = firefox(dict(hidden, LOCALAPPDATA=local), alone)
    check(f"Python in {folder} is found", got == ["needs_review"] and p.returncode == 0,
          f"{got} {p.returncode} {p.stderr[-300:]}")

t.finish()

# job-pipeline

Saves the job posting you're looking at to a spreadsheet on your computer, from Firefox's
right-click menu.

Right-click a job posting and choose **Capture Job Posting**. A new row appears in your
Excel tracker with the company, role, pay, location, and link, plus a screening result based
on rules you write.

**Credit.** Designed and directed by Jason Miller. Built with Claude Code.

## What it does

| Command | Result |
|---|---|
| **Capture Job Posting** | Adds one row to your tracker, and tells you if you already saved that job |
| **Save as Markdown Note** | Saves any page's main text as a Markdown file in `Downloads\Notes` |

Each captured job gets one of three results. They're advice: the job is saved either way.

| Result | Meaning |
|---|---|
| **Proceed** | Nothing matched your rules |
| **Flagged** | It matched a company on your list, or Claude flagged its reputation |
| **Check** | Your rules file couldn't be read in full, so look at the job yourself |

If the tool can't tell the company or the role, or the Claude call fails, the posting's text
goes to a **Needs Review** sheet (the first 32,000 characters). That includes a posting that
calls its employer confidential. If the add-on can't read the page at all, Firefox shows a
message and nothing is saved.

## What you need

- Windows 11 and Firefox 142 or later.
- Python 3.11 or later. The tool installs the one package it needs, openpyxl, in its own
  folder.
- [Claude Code](https://claude.com/claude-code), signed in, as the **native Windows version**
  (`claude.exe`). An npm install won't work: Windows would let text from a web page run
  commands through it, so the tool refuses it.
- Excel, or another program that opens `.xlsx` files.

Each capture makes one Claude call, with the Haiku model, and counts toward your plan's
usage.

## Set up

**1. Put this folder where it will stay.** Firefox will point to it. If you move it later,
do step 5 again.

**2. Make your tracker.** In this folder, make a workbook named `job_pipeline_tracker.xlsx`.
Name its sheet `Pipeline`, and put these headings in row 1:

| Company | Role | Date Applied | Comp Range | Notes |
|---|---|---|---|---|

The tool adds the other columns it needs. You can add your own columns, too. To keep the
tracker somewhere else, set the environment variable `JOB_PIPELINE_TRACKER` to its full
path, and keep your rules file beside it.

**3. Make your rules.** Open PowerShell in this folder and run the lines below. They would
replace rules you already have, so run them only the first time.

```powershell
copy screening_rules.example.toml screening_rules.toml
notepad screening_rules.toml
```

**4. Get the two libraries the add-on uses.** This downloads fixed versions from the npm
registry and checks them before copying anything.

```powershell
powershell -ExecutionPolicy Bypass -File get_vendor_files.ps1
```

**5. Connect Firefox to the tool.** This adds one registry entry for your Windows account,
then checks that everything starts.

```powershell
powershell -ExecutionPolicy Bypass -File install_host.ps1
```

**6. Load the add-on.** In Firefox, go to `about:debugging#/runtime/this-firefox`, choose
**Load Temporary Add-on**, and pick `extension\manifest.json`. Firefox removes it when it
closes. To keep it, see the next section.

The first time you use a command, Firefox asks for access to websites. The add-on reads a
page only when you choose one of its commands.

## Keep the add-on after a restart

Firefox keeps only add-ons that Mozilla has signed. You can sign your own copy for free, and
it won't be listed publicly. You need [Node.js](https://nodejs.org) and a Mozilla account.

1. In `extension\manifest.json`, change the `id` to one of your own, such as
   `job-capture@yourname.example`. Then do step 5 above again.
2. Get your keys from
   [Mozilla's developer page](https://addons.mozilla.org/developers/addon/api/key/). Save
   them in this folder in a file named `.env.local`, and never share that file:

   ```
   AMO_JWT_ISSUER=your issuer
   AMO_JWT_SECRET=your secret
   ```

3. Run these lines:

   ```powershell
   npm install
   powershell -ExecutionPolicy Bypass -File sign_extension.ps1
   ```

4. In Firefox, open **Add-ons and themes**, choose the gear, then **Install Add-on From
   File**, and pick the `.xpi` file in `web-ext-artifacts`.

## Your rules

| Rule | What it does |
|---|---|
| **Companies** | Flags companies you list. Only the posting's company name is compared, and close misspellings can count |
| **Reputation** | Tells Claude what to flag about a company, in your words |

A name without an ending such as "Inc." also matches longer names: "summit" matches "Summit
Dental". To match one company only, include the ending: "Summit, Inc." matches "Summit" and
"Summit LLC", but not "Summit Dental".

Some sites put a number code before the name, as in "020 Summit, Inc." The comparison ignores
a code of two or more digits, and your tracker keeps the name as the site gave it. So a
number that belongs to the name can be ignored too: "Lanterns, Inc." on your list also flags
"84 Lanterns".

An edit counts at the next capture. If the file is missing, can't be read, or has a setting the
tool doesn't know, captures still work, and each job is marked **Check** instead of
**Proceed**, with a note in the row. If your company list is what can't be read, no company is
flagged from it.

## If something goes wrong

```powershell
powershell -ExecutionPolicy Bypass -File check_host.ps1
```

This starts the tool the way Firefox does and says what's wrong in plain words. Details are
in `job_pipeline_host.log`. If the tracker is open in Excel, close it and capture again.

After a Python upgrade, the tool reinstalls openpyxl by itself, tests it on a scratch
workbook, and uses another Python on your computer if the new one doesn't work.

## Privacy and safety

- **What leaves your computer:** the posting's text, its address, the company and role, and
  your reputation wording go to Claude through Claude Code. The add-on sends nothing anywhere
  else. The setup steps and the openpyxl repair download from the npm and Python package
  sites.
- **Your tracker, company list, and log** stay on your computer. The log lists each job you
  capture. The `.gitignore` file keeps all three, and your keys, out of a public copy.
- **Text from web pages** is treated as untrusted. It's never saved as a spreadsheet formula,
  and Claude is told to ignore instructions in it.
- **Formatting in your tracker**, such as one bold word in a cell, is kept.

## Limits

- The reputation check is Claude's opinion from what it already knows. It isn't a search, and
  it can be wrong or out of date.
- Some sites load a posting in a way the add-on can't read, or show several at once. Check
  the row.
- It can't read Firefox's Reader View, PDFs, or Mozilla's add-on site. For Reader View, go
  back to the normal page first.
- It works in Firefox on Windows only.

## What was tested

Everything here was tested on Windows 11 with Python 3.15.3 and openpyxl 3.1.5. The checks last
ran on December 31, 2026, and the rest on December 23:

- **This folder's 359 checks**, on made-up data. They cover the rules, the tracker,
  two captures at once, broken input, package repair, and the launcher, run with Firefox's
  exact command line.
- **One real Claude call**, on a made-up posting. The row was right.
- **The library download**, run for real.
- **The add-on's code**, on a made-up page outside Firefox. Mozilla's checker found no errors,
  and two warnings in Mozilla's own Readability library.

**Not tested with this public copy:** the add-on inside Firefox, real job sites, the
installer and uninstaller, signing, other versions of Python, and a real Claude call since
December 31, when the request for a missing company or role changed.

Run the checks with:

```powershell
python -m pip install openpyxl
python tests\run_tests.py
```

They take under a minute, use a temporary folder, and make no Claude calls.

## Remove it

```powershell
powershell -ExecutionPolicy Bypass -File uninstall_host.ps1
```

Then remove the add-on in Firefox, and delete this folder and
`%LOCALAPPDATA%\job-pipeline-capture`. Your tracker is in this folder unless you moved it, so
save it first.

## Other people's work

This project doesn't include these. The setup steps download them, with their licenses:

- [Readability](https://github.com/mozilla/readability) by Mozilla and Arc90, Apache License
  2.0. Finds a page's main text.
- [Turndown](https://github.com/mixmark-io/turndown) by Dom Christie, MIT License. Turns a page
  into Markdown.
- [openpyxl](https://openpyxl.readthedocs.io), MIT License. Reads and writes the tracker.
- [web-ext](https://github.com/mozilla/web-ext) by Mozilla, Mozilla Public License 2.0. Signs
  the add-on.

## License

MIT. See [LICENSE](LICENSE).

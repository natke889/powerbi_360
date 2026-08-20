# powerbi_360

Automates selecting a serial number in the "Serial Number" slicer of a Power BI
report and scrapes fields (Part Number, Status, warranty/support dates, etc.)
from the resulting table, saving the results to CSV/text files. Each row also
gets an `Alert` column: `Y` if any of the support/warranty/service dates falls
within the next 12 months, otherwise `N`. Use `--alert MONTHS` to change that
window.

## Prerequisites

This is a Python script — Python 3.9+ must be installed first.

- **Windows**: download the installer from [python.org/downloads](https://www.python.org/downloads/)
  (check "Add python.exe to PATH" during install).
- **macOS**: `brew install python3`, or download from [python.org/downloads](https://www.python.org/downloads/).
- **Linux**: usually preinstalled; otherwise use your package manager, e.g.
  `sudo apt install python3 python3-venv` (Debian/Ubuntu).

Verify it's installed and on PATH:

```bash
python --version    # or python3 --version
```

## Download

Download the project as a zip file and extract it:

[https://github.com/natke889/powerbi_360/archive/refs/tags/v1.zip](https://github.com/natke889/powerbi_360/archive/refs/tags/v1.zip)

Then open a terminal in the extracted `powerbi_360-1` folder for the steps below.

## Setup

Create a virtual environment and install dependencies, then have Playwright
download Microsoft Edge (used to drive the browser).

### Windows

PowerShell / cmd:

```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

git-bash:

```bash
python -m venv .venv
source .venv/Scripts/activate
pip install -r requirements.txt
```

### macOS

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

### Linux

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
playwright install msedge
playwright install-deps  # installs OS packages Playwright's browsers need
```

All commands below (`python powerbi_360.py ...`) are the same on every OS once
the virtual environment is activated — just use `python3` instead of `python`
on macOS/Linux if `python` isn't mapped to Python 3.

### Activating the venv in new terminal sessions

Activation only lasts for the current terminal session — every time you open
a **new** terminal (or close and reopen it), you need to re-activate the venv
before running the script again:

```powershell
# Windows PowerShell / cmd
.venv\Scripts\activate
```

```bash
# Windows git-bash
source .venv/Scripts/activate
```

```bash
# macOS / Linux
source .venv/bin/activate
```

You'll know it's active when the prompt is prefixed with `(.venv)`. Run this
from the project's root folder (where `.venv` was created).

## Configuration

The Power BI report URL lives in `config.ini`:

```ini
[powerbi]
url = https://app.powerbi.com/...
browser = msedge
```

Edit `url` to point at a different report. Pass `--url` to override it for a
single run without touching the file. If `config.ini` is missing, a built-in
default URL is used.

`browser` sets the browser Playwright drives (`msedge`, `chrome`, or
`chromium`). Pass `--browser` to override it for a single run. See
[Browser selection](#browser-selection) below if `msedge`/`chrome` fail to
install without admin/root rights.

## First-time login

```bash
python powerbi_360.py --login
```

A visible browser window opens — complete the login, then press Enter in the
terminal. The session is saved to `~/.config/powerbi-profile` and reused by
later runs. Re-run this whenever the saved session expires.

## Single serial

```bash
python powerbi_360.py --serials 792349000111
```

Runs headless by default (no visible window). Add `--no-headless` to watch it
run in a visible browser window.

## Bulk mode

Process multiple serials in one browser session, writing one row per serial:

```bash
# comma-separated list
python powerbi_360.py --serials 792349000111,951946000252

# or from a file (one serial per line; blank lines / lines starting with '#' ignored)
python powerbi_360.py --serials-file serials.txt

# or by scanning a directory of raw text/log files (e.g. saved `sysconfig -a`
# output) for lines like "System Serial Number: 951946000252 (prlpr01)" —
# searches recursively for .txt and .log files
python powerbi_360.py --raw-dir raw
```

`--serials-file` overrides `--serials` if both are given; `--raw-dir` overrides
`--serials` too but `--serials-file` wins if both are given.

`--out`/`--out-text` are rewritten after every serial (not just at the end),
so if a run gets interrupted partway through, the results already pulled are
still on disk.

By default, serials already present in `--out` are skipped and new results are
appended to it instead of overwriting — so if a run gets interrupted (or you
just want to add more serials later), just re-run and it picks up where it
left off:

```bash
python powerbi_360.py --raw-dir raw
```

Pass `--force-update` to re-scrape the given serial(s) even if already present
in `--out`, replacing their existing row (other serials' rows are kept).

## Options

| Option | Description |
|---|---|
| `--login` | Force an interactive login (use when the saved session has expired) |
| `--headless` | Run without a visible browser window (default) |
| `--no-headless` | Run with a visible browser window |
| `--serials NUMBER` | Serial number(s) to select, comma-separated for bulk mode (default: `792349000111`) |
| `--serials-file FILE` | Text file with one serial per line to process in bulk (overrides `--serials`) |
| `--raw-dir DIR` | Directory to recursively scan for `.txt`/`.log` files containing lines like `System Serial Number: 951946000252 (host)`; every serial found is processed in bulk (overrides `--serials`; `--serials-file` takes precedence if both are given) |
| `--append` | Skip serials already present in `--out` and append new results to it instead of overwriting (default) |
| `--force-update` | Re-scrape serials even if already present in `--out`, replacing their existing row (other serials already in `--out` are kept) |
| `--alert MONTHS` | Number of months ahead to flag the `Alert` column as `Y` (default: `12`) |
| `--field NAME` | Column/field name(s) to scrape, space-separated for multiple (default: Part Number, Status, Owner Customer Name, Hw End Of Support Date, Hw Or Sw Service Or Warranty End Date, Hardware Service End Date, Software Service End Date) |
| `--verbose` | Show detailed step-by-step progress logs (default: minimal, one line per serial with success/failure) |
| `--url URL` | Power BI report URL (default: read from `config.ini`'s `[powerbi] url`, falling back to the built-in 360 report) |
| `--browser NAME` | Browser to drive: `msedge`, `chrome`, or `chromium` (default: read from `config.ini`'s `[powerbi] browser`, falling back to `msedge`) |
| `--timeout MS` | Navigation/wait timeout in milliseconds (default: `60000`) |
| `--out FILE` | CSV file to write results to (default: `data/results.csv`; new serials are appended unless `--force-update` is passed, use `''` to disable) |
| `--out-text FILE` | Text file to write results to (default: `data/results.txt`; new serials are appended unless `--force-update` is passed, use `''` to disable) |

## Browser selection

By default the script drives Microsoft Edge (`--browser msedge`). `chrome` is
also supported.

## Output

Each run backs up the existing `data/` folder to `backup/data_<timestamp>/`
before processing any serials. `data/results.csv` and `data/results.txt` are
then (re)written after every serial finishes — not just once at the end —
so an interrupted run still leaves the completed rows on disk. By default,
serials already in the output files are skipped and new results are appended
to them; pass `--force-update` to re-scrape and refresh specific serials
instead (other serials already in the file are left untouched).

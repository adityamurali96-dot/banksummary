# Bank Summary

Turn a tabula-sorted bank statement (with `Deposits` and `Withdrawals`
sheets) into a counterparty-clustered, print-ready summary workbook.

The tool runs as a local web app: download the repository, double-click
the launcher for your OS, and a browser tab opens where you can upload
a `.xls` or `.xlsx` file and download the generated summary. Nothing
leaves your machine.

## Requirements

- **Python 3.9 or newer** must be installed and on your PATH.
  - Windows: install from <https://www.python.org/downloads/> and tick
    "Add python.exe to PATH" during install.
  - macOS: install from python.org or run `brew install python`.

The launcher creates an isolated virtual environment in `.venv/` and
installs the few Python dependencies on first run. No global installs
or admin rights are needed.

## Download

Either:

- Download the repository as a ZIP from GitHub and extract it, or
- `git clone` the repository.

## Run it

### Windows
Double-click **`run.bat`**.

### macOS
Double-click **`run.command`**.
On first launch macOS Gatekeeper may block the file; right-click it and
choose **Open**, then **Open** again in the warning dialog. After that
double-click works normally.

### Linux
Run `./run.sh` from a terminal.

A browser tab opens at `http://127.0.0.1:8765`. Drag your statement
workbook onto the page (or click to browse), press **Generate summary**,
and the result downloads as `<your-file>_summary.xlsx`.

To stop the server, close the terminal/Command-Prompt window or press
`Ctrl+C` in it.

## Input format

The input workbook must contain two sheets named `Deposits` and
`Withdrawals`, each laid out as:

```
<Title row>
<blank>
Date | Counterparty | Remarks | Amount | Balance
<COUNTERPARTY HEADER>
<txn rows starting with a year>
Subtotal
<blank>
<next COUNTERPARTY HEADER>
...
GRAND TOTAL
```

Per-row amount rule: `amount = Balance` if present, else `Amount`.

## Output

A workbook with three sheets:

- **Summary** — one row per counterparty, Deposits and Withdrawals columns.
- **Deposits** — clustered, multi-column print layout with per-block subtotals.
- **Withdrawals** — same layout.

## Command-line use

The underlying script still works on its own:

```
python bank_summary.py <statement.xlsx> [output.xlsx]
```

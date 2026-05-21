#!/usr/bin/env python3
"""Local Flask wrapper around bank_summary.main.

Runs on http://127.0.0.1:<port> (default 8765). Accepts an .xls or .xlsx
upload, runs the existing summary pipeline, and streams the generated
.xlsx back to the browser as a download.
"""

import os
import sys
import socket
import tempfile
import threading
import webbrowser
from datetime import datetime
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file

import bank_summary

DEFAULT_PORT = int(os.environ.get("BANKSUMMARY_PORT", "8765"))
ALLOWED_EXT = {".xls", ".xlsx"}
MAX_BYTES = 50 * 1024 * 1024

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_BYTES


def _convert_xls_to_xlsx(src_path: str) -> str:
    """Read a legacy .xls with xlrd and rewrite as .xlsx for openpyxl."""
    try:
        import xlrd
    except ImportError as e:
        raise RuntimeError(
            "Reading .xls files requires xlrd. Install with: pip install 'xlrd==1.2.0'"
        ) from e
    from openpyxl import Workbook

    book = xlrd.open_workbook(src_path)
    wb = Workbook()
    wb.remove(wb.active)
    for name in book.sheet_names():
        sh = book.sheet_by_name(name)
        ws = wb.create_sheet(name)
        for r in range(sh.nrows):
            row = []
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                if cell.ctype == xlrd.XL_CELL_DATE:
                    dt = xlrd.xldate_as_tuple(cell.value, book.datemode)
                    row.append(datetime(*dt))
                elif cell.value == "":
                    row.append(None)
                else:
                    row.append(cell.value)
            ws.append(row)
    dst_path = src_path + ".xlsx"
    wb.save(dst_path)
    return dst_path


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/process", methods=["POST"])
def process():
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify(error="No file uploaded"), 400

    ext = Path(f.filename).suffix.lower()
    if ext not in ALLOWED_EXT:
        return jsonify(error="Please upload an .xls or .xlsx file"), 400

    tmpdir = tempfile.mkdtemp(prefix="banksummary_")
    saved = os.path.join(tmpdir, f.filename)
    f.save(saved)

    try:
        workbook_path = _convert_xls_to_xlsx(saved) if ext == ".xls" else saved
        out_path = bank_summary.main(workbook_path)
    except SystemExit as e:
        return jsonify(error=str(e) or "Input did not match the expected layout."), 400
    except Exception as e:
        return jsonify(error=f"Processing failed: {e}"), 500

    download_name = Path(f.filename).stem + "_summary.xlsx"
    return send_file(
        out_path,
        as_attachment=True,
        download_name=download_name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def _find_open_port(start: int) -> int:
    for p in range(start, start + 20):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(("127.0.0.1", p)) != 0:
                return p
    return start


def _open_browser(url: str) -> None:
    import time
    time.sleep(1.0)
    try:
        webbrowser.open_new(url)
    except Exception:
        pass


if __name__ == "__main__":
    port = _find_open_port(DEFAULT_PORT)
    url = f"http://127.0.0.1:{port}"
    print(f"\nBank Summary is running at {url}")
    print("Press Ctrl+C to stop.\n", flush=True)
    threading.Thread(target=_open_browser, args=(url,), daemon=True).start()
    app.run(host="127.0.0.1", port=port, debug=False)

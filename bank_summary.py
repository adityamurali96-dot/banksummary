#!/usr/bin/env python3
"""
bank_summary.py

Input : a "tabula sorted" bank-statement workbook with two sheets, `Deposits`
        and `Withdrawals`. Each sheet is one vertical table laid out as:

            <Title row>                                            (row 0)
            <blank>                                                (row 1)
            Date | Counterparty (raw) | Remarks | Amount | Balance (row 2)
            <COUNTERPARTY HEADER>          (col0 set, col1/col3 blank)
            <txn> <txn> ...                (col0 starts with a year)
            Subtotal
            <blank>
            <COUNTERPARTY HEADER>
            ...
            GRAND TOTAL

        The input is assumed human-reviewed and clean.

Output: a workbook with
          - Summary       one row per counterparty, Deposits & Withdrawals
                          columns, ICICI-style layout. Identity (Name/Bank/
                          A/c No.) and Opening/Closing Balance are left blank
                          for manual fill.
          - Deposits      cleaned, counterparty-clustered, print-friendly,
                          per-block subtotal, page break per block.
          - Withdrawals   same.

Per-row amount rule: amount = Amount(col3). The Balance(col4) column is ignored.
"""

import sys, re
import datetime as _dt
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

FONT = "Arial"
YEAR_RE = re.compile(r"^(19|20)\d{2}")
DATE_RE = re.compile(
    r"^(?:"
    r"(?:19|20)\d{2}[-/]\d{1,2}[-/]\d{1,2}"
    r"|\d{1,2}[-/]\d{1,2}[-/](?:\d{2}|\d{4})"
    r")"
)


def is_txn_date(c0, s0):
    if isinstance(c0, (_dt.datetime, _dt.date)):
        return True
    return bool(DATE_RE.match(s0))

THIN = Side(style="thin", color="000000")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '#,##0.00;(#,##0.00);"-"'


def _num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    if not s or s.lower() == "nan":
        return None
    try:
        return float(s)
    except ValueError:
        return None


def row_amount(c3, c4):
    return _num(c3)


def parse_sheet(ws):
    rows = list(ws.iter_rows(values_only=True))
    blocks, cur = [], None

    def close():
        nonlocal cur
        if cur is not None and cur["txns"]:
            blocks.append(cur)
        cur = None

    for i, r in enumerate(rows):
        r = list(r) + [None] * (5 - len(r)) if len(r) < 5 else list(r)
        c0, c1, c2, c3, c4 = r[:5]
        s0 = "" if c0 is None else str(c0).strip()
        s2 = "" if c2 is None else str(c2).strip()

        if i < 3:
            continue
        if s2 == "GRAND TOTAL":
            close(); break
        if s2 == "Subtotal":
            close(); continue
        if not s0 and c1 is None and c2 is None and c3 is None and c4 is None:
            continue
        if is_txn_date(c0, s0):
            if cur is None:
                cur = {"name": str(c1).strip() if c1 else "UNLABELLED", "txns": []}
            cur["txns"].append((c0, c1, c2, row_amount(c3, c4)))
            continue
        if c0 is not None and c1 is None and c3 is None and c4 is None:
            close()
            cur = {"name": s0, "txns": []}
            continue

    close()
    for b in blocks:
        b["total"] = sum(a for *_, a in b["txns"] if a is not None)
    return blocks


def write_detail(wb, title, blocks, sheet_name, n_lanes=4, start_row=5):
    """Tile counterparty blocks across `n_lanes` vertical lanes (shortest-fit
    packing), matching the ICICI clustered print layout. Each lane is
    Date | Amount, with a 1-col gutter between lanes. Identity block top-left."""
    ws = wb.create_sheet(sheet_name)
    ws.sheet_view.showGridLines = False

    # lane geometry: each lane = 2 data cols (Date, Amount) + 1 gutter col
    # lane k (0-based) -> date col, amount col
    def lane_cols(k):
        base = 1 + k * 3            # cols 1,2 | gutter 3 | 4,5 | gutter 6 ...
        return base, base + 1
    last_data_col = lane_cols(n_lanes - 1)[1]

    # column widths
    for k in range(n_lanes):
        dcol, acol = lane_cols(k)
        ws.column_dimensions[get_column_letter(dcol)].width = 11
        ws.column_dimensions[get_column_letter(acol)].width = 14
        if k < n_lanes - 1:
            ws.column_dimensions[get_column_letter(acol + 1)].width = 2  # gutter

    # title + identity block (values blank for manual fill)
    ws.cell(1, 1, title).font = Font(name=FONT, bold=True, size=13, color="000000")
    for i, lbl in enumerate(["Name", "Bank", "A/c No."], start=2):
        ws.cell(i, 1, lbl).font = Font(name=FONT, bold=True)
        ws.cell(i, 2, "-").font = Font(name=FONT)

    def block_height(b):
        # name + header + rows + total
        return 1 + 1 + len(b["txns"]) + 1

    # shortest-fit packing
    lane_next = [start_row] * n_lanes
    # place tallest blocks first for a tighter pack
    order = sorted(range(len(blocks)), key=lambda i: -len(blocks[i]["txns"]))

    for idx in order:
        b = blocks[idx]
        k = min(range(n_lanes), key=lambda j: lane_next[j])
        dcol, acol = lane_cols(k)
        r = lane_next[k]

        # counterparty name (across the 2 lane cols)
        ws.merge_cells(start_row=r, start_column=dcol, end_row=r, end_column=acol)
        nc = ws.cell(r, dcol, b["name"])
        nc.font = Font(name=FONT, bold=True, size=10)
        nc.alignment = Alignment(horizontal="left")
        r += 1

        # column header
        hd = ws.cell(r, dcol, "Date"); hd.font = Font(name=FONT, bold=True, size=9)
        hd.alignment = Alignment(horizontal="center"); hd.border = BORDER
        ha = ws.cell(r, acol, "Amount"); ha.font = Font(name=FONT, bold=True, size=9)
        ha.alignment = Alignment(horizontal="center"); ha.border = BORDER
        r += 1

        first = r
        for d, cp, rem, amt in b["txns"]:
            dd = d.date().isoformat() if hasattr(d, "date") else str(d)[:10]
            dcell = ws.cell(r, dcol, dd); dcell.font = Font(name=FONT, size=9); dcell.border = BORDER
            acell = ws.cell(r, acol, amt); acell.font = Font(name=FONT, size=9)
            acell.number_format = MONEY; acell.border = BORDER
            r += 1
        last = r - 1

        tl = ws.cell(r, dcol, "Total"); tl.font = Font(name=FONT, bold=True, size=9)
        tv = ws.cell(r, acol, f"=SUM({get_column_letter(acol)}{first}:{get_column_letter(acol)}{last})"
                     if last >= first else 0)
        tv.font = Font(name=FONT, bold=True, size=9); tv.number_format = MONEY
        for c in (dcol, acol):
            ws.cell(r, c).border = BORDER
        r += 1

        lane_next[k] = r + 1        # one blank spacer before next block in lane

    # print setup: landscape, fit all columns to one page wide
    ws.print_options.horizontalCentered = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_area = f"A1:{get_column_letter(last_data_col)}{max(lane_next)}"
    return ws


def write_summary(wb, dep_blocks, wdr_blocks):
    ws = wb.create_sheet("Summary", 0)
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDEFGH", [10, 3, 26, 8, 42, 16, 16, 4]):
        ws.column_dimensions[col].width = w

    bold = Font(name=FONT, bold=True)
    reg = Font(name=FONT)

    for i, lbl in enumerate(["Name", "Bank", "A/c No."], start=1):
        ws.cell(i, 1, lbl).font = bold
        ws.cell(i, 2, "-").font = reg

    ws.cell(5, 5, "Bank Summary for the AY ________").font = Font(name=FONT, bold=True, size=12)

    hr = 6
    for c, h in zip(range(5, 9), ["Sl No.", "Particulars", "Deposits", "Withdrawals"]):
        cell = ws.cell(hr, c, h)
        cell.font = Font(name=FONT, bold=True)
        cell.alignment = Alignment(horizontal="center")
        cell.border = BORDER

    r = hr + 1
    sl = 1

    ws.cell(r, 5, sl); ws.cell(r, 6, "Opening Balance").font = reg
    ws.cell(r, 7).number_format = MONEY
    for c in range(5, 9): ws.cell(r, c).border = BORDER
    r += 1; sl += 1

    dep_first = r
    for b in dep_blocks:
        ws.cell(r, 5, sl)
        ws.cell(r, 6, b["name"]).font = reg
        dc = ws.cell(r, 7, round(b["total"], 2)); dc.number_format = MONEY
        for c in range(5, 9): ws.cell(r, c).border = BORDER
        r += 1; sl += 1

    for b in wdr_blocks:
        ws.cell(r, 5, sl)
        ws.cell(r, 6, b["name"]).font = reg
        wc = ws.cell(r, 8, round(b["total"], 2)); wc.number_format = MONEY
        for c in range(5, 9): ws.cell(r, c).border = BORDER
        r += 1; sl += 1

    ws.cell(r, 5, sl); ws.cell(r, 6, "Closing Balance").font = reg
    ws.cell(r, 8).number_format = MONEY
    for c in range(5, 9): ws.cell(r, c).border = BORDER
    r += 1

    ws.cell(r, 6, "Total").font = bold
    t1 = ws.cell(r, 7, f"=SUM(G{dep_first}:G{r-1})"); t1.font = bold; t1.number_format = MONEY
    t2 = ws.cell(r, 8, f"=SUM(H{dep_first}:H{r-1})"); t2.font = bold; t2.number_format = MONEY
    for c in range(5, 9):
        ws.cell(r, c).border = BORDER
    return ws


def main(inp, outp=None):
    wb_in = openpyxl.load_workbook(inp, data_only=True)
    names = {n.lower(): n for n in wb_in.sheetnames}
    if "deposits" not in names or "withdrawals" not in names:
        raise SystemExit("Input must have 'Deposits' and 'Withdrawals' sheets.")
    dep = parse_sheet(wb_in[names["deposits"]])
    wdr = parse_sheet(wb_in[names["withdrawals"]])

    if not dep and not wdr:
        raise SystemExit(
            "No transactions were detected. Check that column A contains dates "
            "(YYYY-MM-DD, DD/MM/YY, or DD/MM/YYYY) and that the header row is row 3."
        )

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_summary(wb, dep, wdr)
    write_detail(wb, "Deposits — grouped by counterparty", dep, "Deposits")
    write_detail(wb, "Withdrawals — grouped by counterparty", wdr, "Withdrawals")

    if outp is None:
        p = Path(inp)
        outp = str(p.with_name(p.stem + "_summary.xlsx"))
    wb.save(outp)
    print(f"Wrote {outp}")
    print(f"Deposits: {len(dep)} counterparties | Withdrawals: {len(wdr)} counterparties")
    return outp


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python bank_summary.py <tabula_statement.xlsx> [output.xlsx]")
        sys.exit(1)
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)

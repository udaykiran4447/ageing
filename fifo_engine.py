"""
fifo_engine.py
Core FIFO ageing engine for Debtors / Creditors ledgers.

Design
------
Every party has a chronological stream of events:
    - one Opening Balance event (optional)
    - many Transaction events (Sale/Purchase/Receipt/Payment/Credit Note/
      Debit Note/Journal etc.)

Each event is reduced to a single signed amount:
    signed_amt = Debit Amount - Credit Amount   (Dr positive, Cr negative)

FIFO netting: we walk events for a party in date order and keep a queue of
open "lots" (date + remaining amount + originating voucher info). A new
event first eats into the OLDEST lot(s) of opposite sign (that's the FIFO
knock-off), and whatever remains after that becomes a new lot dated on the
event's own date. This works identically for a debtor ledger, a creditor
ledger, or a party that flips between the two - which is why one engine
can be used for both Debtors and Creditors.

Whatever lots remain open as on the ageing date give:
    - Closing balance  = sum of remaining lot amounts
    - Ageing buckets    = remaining lots bucketed by (as_on_date - lot_date)
    - Last txn date     = latest event date processed for that party
"""

from __future__ import annotations
import io
from collections import deque
from datetime import datetime, date
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ---------------------------------------------------------------------------
# Column name constants (also used as the template's header row)
# ---------------------------------------------------------------------------
OPEN_SHEET = "Opening Balance"
TXN_SHEET = "Transactions"
INSTR_SHEET = "Instructions"

OPEN_COLS = ["Party Name", "Opening Balance", "Dr / Cr", "Opening Date"]
TXN_COLS = ["Date", "Party Name", "Voucher Type", "Voucher No.",
            "Debit Amount", "Credit Amount"]

VOUCHER_TYPES = ["Sales", "Purchase", "Receipt", "Payment", "Credit Note",
                  "Debit Note", "Journal", "Contra", "Opening Balance", "Other"]

DEFAULT_BUCKET_EDGES = [30, 60, 90, 180]
DEFAULT_BUCKET_LABELS = ["0-30 Days", "31-60 Days", "61-90 Days",
                          "91-180 Days", "Above 180 Days"]

# ---------------------------------------------------------------------------
# Styling constants - kept consistent with the rest of the compliance suite
# ---------------------------------------------------------------------------
HEADER_FILL = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
HEADER_FONT = Font(name="Arial", size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Arial", size=14, bold=True, color="1F3864")
SUBTITLE_FONT = Font(name="Arial", size=10, italic=True, color="595959")
NORMAL_FONT = Font(name="Arial", size=10)
BOLD_FONT = Font(name="Arial", size=10, bold=True)
INPUT_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
TOTAL_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
ACCT_FMT = '#,##0.00;(#,##0.00);"-"'
DATE_FMT = "dd-mmm-yyyy"


def _style_header_row(ws, row, ncols, start_col=1):
    for c in range(start_col, start_col + ncols):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def _autofit(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


# ---------------------------------------------------------------------------
# Template generation
# ---------------------------------------------------------------------------
def generate_template() -> bytes:
    wb = Workbook()

    # ---- Instructions sheet -------------------------------------------------
    ws = wb.active
    ws.title = INSTR_SHEET
    ws["A1"] = "Debtors / Creditors FIFO Ageing - Input Template"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells("A1:F1")

    lines = [
        "",
        "How to use this workbook:",
        "1. Fill the 'Opening Balance' sheet - one row per party, as on your opening date.",
        "2. Fill the 'Transactions' sheet - one row per voucher (Sale, Purchase, Receipt, Payment, Credit Note, Debit Note, Journal etc.)",
        "3. Do not change any column headers or sheet names.",
        "4. Amounts should be positive numbers only - use the Debit / Credit columns to indicate direction, not negative values.",
        "5. Dates must be valid Excel dates (use the date picker or dd-mm-yyyy format).",
        "6. Upload this file back into the Streamlit app along with the 'Ageing As On' date.",
        "",
        "Sign convention (matches normal ledger behaviour):",
        "   Debtors  -> Sales / Debit Note   = Debit   |  Receipt / Credit Note = Credit",
        "   Creditors -> Purchase / Credit Note = Credit  |  Payment / Debit Note = Debit",
        "",
        "Cells shaded yellow on the data sheets are the ones you should fill in.",
        "An example row is provided on each sheet - delete or overwrite it before adding your own data.",
    ]
    for i, line in enumerate(lines, start=2):
        cell = ws.cell(row=i, column=1, value=line)
        cell.font = SUBTITLE_FONT if line.startswith(("1.", "2.", "3.", "4.", "5.", "6.")) is False else NORMAL_FONT
    _autofit(ws, [110])

    # ---- Opening Balance sheet ----------------------------------------------
    ws2 = wb.create_sheet(OPEN_SHEET)
    for j, h in enumerate(OPEN_COLS, start=1):
        ws2.cell(row=1, column=j, value=h)
    _style_header_row(ws2, 1, len(OPEN_COLS))
    ws2.freeze_panes = "A2"

    example_open = ["ABC Enterprises", 125000, "Dr", datetime(2025, 4, 1)]
    for j, v in enumerate(example_open, start=1):
        c = ws2.cell(row=2, column=j, value=v)
        c.fill = INPUT_FILL
        c.font = NORMAL_FONT
        c.border = BORDER
        if j == 2:
            c.number_format = ACCT_FMT
        if j == 4:
            c.number_format = DATE_FMT

    dv = DataValidation(type="list", formula1='"Dr,Cr"', allow_blank=True)
    ws2.add_data_validation(dv)
    dv.add(f"C2:C10000")

    _autofit(ws2, [30, 18, 10, 16])

    # ---- Transactions sheet --------------------------------------------------
    ws3 = wb.create_sheet(TXN_SHEET)
    for j, h in enumerate(TXN_COLS, start=1):
        ws3.cell(row=1, column=j, value=h)
    _style_header_row(ws3, 1, len(TXN_COLS))
    ws3.freeze_panes = "A2"

    example_txn = [datetime(2025, 6, 15), "ABC Enterprises", "Sales", "INV-101", 45000, 0]
    for j, v in enumerate(example_txn, start=1):
        c = ws3.cell(row=2, column=j, value=v)
        c.fill = INPUT_FILL
        c.font = NORMAL_FONT
        c.border = BORDER
        if j == 1:
            c.number_format = DATE_FMT
        if j in (5, 6):
            c.number_format = ACCT_FMT

    dv2 = DataValidation(type="list", formula1=f'"{",".join(VOUCHER_TYPES)}"', allow_blank=True)
    ws3.add_data_validation(dv2)
    dv2.add("C2:C200000")

    _autofit(ws3, [14, 30, 16, 16, 16, 16])

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


# ---------------------------------------------------------------------------
# Reading & cleaning uploaded data
# ---------------------------------------------------------------------------
def read_input_workbook(file_bytes: bytes):
    """Returns (opening_df, txn_df, errors: list[str])"""
    errors = []
    bio = io.BytesIO(file_bytes)
    try:
        xls = pd.ExcelFile(bio)
    except Exception as e:
        return None, None, [f"Could not open the uploaded file: {e}"]

    if OPEN_SHEET not in xls.sheet_names:
        errors.append(f"Sheet '{OPEN_SHEET}' not found in the uploaded file.")
    if TXN_SHEET not in xls.sheet_names:
        errors.append(f"Sheet '{TXN_SHEET}' not found in the uploaded file.")
    if errors:
        return None, None, errors

    open_df = pd.read_excel(xls, sheet_name=OPEN_SHEET, dtype=object)
    txn_df = pd.read_excel(xls, sheet_name=TXN_SHEET, dtype=object)

    open_df = open_df.dropna(how="all")
    txn_df = txn_df.dropna(how="all")

    missing_open = [c for c in OPEN_COLS if c not in open_df.columns]
    missing_txn = [c for c in TXN_COLS if c not in txn_df.columns]
    if missing_open:
        errors.append(f"'{OPEN_SHEET}' sheet is missing column(s): {', '.join(missing_open)}")
    if missing_txn:
        errors.append(f"'{TXN_SHEET}' sheet is missing column(s): {', '.join(missing_txn)}")

    return open_df, txn_df, errors


def _to_date(v):
    if pd.isna(v):
        return None
    if isinstance(v, (datetime, date)):
        return pd.Timestamp(v).normalize()
    try:
        return pd.to_datetime(v, dayfirst=True, errors="coerce")
    except Exception:
        return None


def _to_num(v):
    if pd.isna(v) or v == "":
        return 0.0
    try:
        return float(v)
    except Exception:
        return None


# ---------------------------------------------------------------------------
# Core FIFO netting
# ---------------------------------------------------------------------------
def run_fifo_ageing(open_df: pd.DataFrame, txn_df: pd.DataFrame, as_on_date,
                     bucket_edges=None, bucket_labels=None):
    """
    Returns: summary_df, details_df, row_errors (list[str])
    """
    bucket_edges = bucket_edges or DEFAULT_BUCKET_EDGES
    bucket_labels = bucket_labels or DEFAULT_BUCKET_LABELS
    as_on_ts = pd.Timestamp(as_on_date).normalize()

    row_errors = []
    events = []  # each: dict(party, date, seq, signed_amt, vtype, vno)

    # ---- Opening balance rows ----
    for idx, r in open_df.iterrows():
        party = str(r.get("Party Name", "")).strip()
        if not party or party.lower() == "nan":
            continue
        amt = _to_num(r.get("Opening Balance"))
        if amt is None:
            row_errors.append(f"[Opening Balance] Row {idx+2}: invalid amount for '{party}' - skipped.")
            continue
        if amt == 0:
            # Zero opening balance - nothing to carry forward, no date needed.
            # The party will still be aged normally from its transactions, if any.
            continue
        drcr = str(r.get("Dr / Cr", "Dr")).strip().lower()
        odate = _to_date(r.get("Opening Date"))
        if odate is None or pd.isna(odate):
            row_errors.append(f"[Opening Balance] Row {idx+2}: invalid/missing Opening Date for '{party}' - skipped.")
            continue
        signed = amt if drcr.startswith("d") else -amt
        events.append(dict(party=party, date=odate, seq=0, signed_amt=signed,
                            vtype="Opening Balance", vno=""))

    # ---- Transaction rows ----
    for idx, r in txn_df.iterrows():
        party = str(r.get("Party Name", "")).strip()
        if not party or party.lower() == "nan":
            continue
        tdate = _to_date(r.get("Date"))
        if tdate is None or pd.isna(tdate):
            row_errors.append(f"[Transactions] Row {idx+2}: invalid/missing Date for '{party}' - skipped.")
            continue
        dr = _to_num(r.get("Debit Amount"))
        cr = _to_num(r.get("Credit Amount"))
        if dr is None or cr is None:
            row_errors.append(f"[Transactions] Row {idx+2}: invalid amount for '{party}' - skipped.")
            continue
        signed = dr - cr
        vtype = str(r.get("Voucher Type", "")).strip() or "Other"
        vno = str(r.get("Voucher No.", "")).strip()
        if vno.lower() == "nan":
            vno = ""
        events.append(dict(party=party, date=tdate, seq=1, signed_amt=signed,
                            vtype=vtype, vno=vno))

    if not events:
        return (pd.DataFrame(), pd.DataFrame(), row_errors +
                ["No usable rows found - check that Party Name, Date and amount columns are filled in."])

    ev_df = pd.DataFrame(events)
    ev_df = ev_df[ev_df["date"] <= as_on_ts].copy()
    if ev_df.empty:
        return (pd.DataFrame(), pd.DataFrame(), row_errors +
                [f"No transactions fall on or before {as_on_ts.date()}."])

    ev_df.sort_values(by=["party", "date", "seq"], inplace=True, kind="stable")

    summary_rows = []
    detail_rows = []

    EPS = 0.01  # treat balances under 1 paisa as "nil" (rounding tolerance)

    # Group using itertuples (much faster than iterrows for large volumes)
    for party, grp in ev_df.groupby("party", sort=True):
        queue = deque()  # each item: [date, amt, vtype, vno] (list, mutated in place)
        last_reset_date = None     # the settle-up date reported to the user
        last_reset_exact = True    # True = balance hit exact nil; False = swung past zero in one entry
        reset_count = 0
        is_first_event = True
        last_activity_date = grp["date"].max()   # most recent voucher, regardless of settlement

        for ev in grp.itertuples(index=False):
            net = ev.signed_amt
            had_open_items_before = bool(queue)

            if net != 0:
                while net != 0 and queue and (queue[0][1] > 0) != (net > 0):
                    oldest = queue[0]
                    if abs(net) >= abs(oldest[1]):
                        net += oldest[1]
                        queue.popleft()
                    else:
                        oldest[1] += net
                        net = 0

            # A genuine "settle-up" is a point where something WAS open beforehand
            # and this transaction cleared all of it - either landing on exact nil
            # (classic settle-up) or swinging straight through zero to the
            # opposite side in one large entry (e.g. one invoice big enough to
            # fully clear a Cr balance and tip the party into Dr). We report the
            # MOST RECENT such point on or before the ageing date - i.e. the date
            # the currently outstanding balance last started fresh from a clean
            # slate.
            if had_open_items_before and not queue:
                reset_count += 1
                last_reset_date = ev.date
                last_reset_exact = (abs(net) <= EPS)
            elif is_first_event:
                # Nothing existed before the very first event - this is the
                # natural starting point, used as the fallback "outstanding
                # since inception" date if no genuine settle-up ever occurs.
                reset_count += 1
                last_reset_date = ev.date
                last_reset_exact = True

            if net != 0:
                queue.append([ev.date, net, ev.vtype, ev.vno])

            is_first_event = False

        closing_balance = sum(lot[1] for lot in queue)
        bucket_totals = {lbl: 0.0 for lbl in bucket_labels}

        for lot in queue:
            lot_date, amt, vtype, vno = lot
            age_days = (as_on_ts - lot_date).days
            age_days = max(age_days, 0)
            bucket = _get_bucket(age_days, bucket_edges, bucket_labels)
            bucket_totals[bucket] += amt
            detail_rows.append({
                "Party Name": party,
                "Lot Date": lot_date.date(),
                "Voucher Type": vtype,
                "Voucher No.": vno,
                "Open Amount": round(amt, 2),
                "Age (Days)": age_days,
                "Ageing Bucket": bucket,
            })

        balance_type = "Debtor (Dr)" if closing_balance > 0.005 else (
            "Creditor (Cr)" if closing_balance < -0.005 else "Nil")

        # "Last Date of Transaction" (FIFO settle-up date):
        # the most recent date on which every item open BEFORE that transaction
        # was fully knocked off - either because the balance hit exact nil, or
        # because a single large entry swung the balance straight through zero
        # to the opposite side (Cr -> Dr or Dr -> Cr) in one shot. Everything
        # currently open is dated from that point forward.
        # reset_count == 1 means the only "reset" is the trivial first-ever
        # transaction (i.e. the account has never actually squared off since) -
        # in that case we report it as continuously outstanding since inception.
        last_settle_date = last_reset_date.date()
        if reset_count <= 1:
            settle_note = "Never fully settled - outstanding since first transaction"
        elif last_reset_exact:
            settle_note = "Fully settled (nil balance) as on this date"
        else:
            settle_note = "Balance swung to the opposite side (Cr\u2194Dr) on this date"

        row = {
            "Party Name": party,
            "Closing Balance": round(closing_balance, 2),
            "Balance Type": balance_type,
            "Last Date of Transaction (FIFO Settle-up)": last_settle_date,
            "Settle-up Status": settle_note,
            "Last Activity Date": last_activity_date.date(),
        }
        for lbl in bucket_labels:
            row[lbl] = round(bucket_totals[lbl], 2)
        summary_rows.append(row)

    summary_df = pd.DataFrame(summary_rows)
    details_df = pd.DataFrame(detail_rows)

    if not summary_df.empty:
        summary_df.sort_values(by="Party Name", inplace=True)
        summary_df.reset_index(drop=True, inplace=True)
    if not details_df.empty:
        details_df.sort_values(by=["Party Name", "Lot Date"], inplace=True)
        details_df.reset_index(drop=True, inplace=True)

    return summary_df, details_df, row_errors


def _get_bucket(age_days, edges, labels):
    for edge, lbl in zip(edges, labels[:-1]):
        if age_days <= edge:
            return lbl
    return labels[-1]


# ---------------------------------------------------------------------------
# Output workbook
# ---------------------------------------------------------------------------
def build_output_workbook(summary_df: pd.DataFrame, details_df: pd.DataFrame,
                           row_errors: list, as_on_date, bucket_labels=None) -> bytes:
    bucket_labels = bucket_labels or DEFAULT_BUCKET_LABELS
    wb = Workbook()

    # ---- Summary sheet ----
    ws = wb.active
    ws.title = "Ageing Summary"
    ws["A1"] = "Debtors / Creditors FIFO Ageing Summary"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = f"As on: {pd.Timestamp(as_on_date).strftime('%d-%b-%Y')}"
    ws["A2"].font = SUBTITLE_FONT

    header_row = 4
    cols = ["Party Name", "Closing Balance", "Balance Type",
            "Last Date of Transaction (FIFO Settle-up)", "Settle-up Status",
            "Last Activity Date"] + bucket_labels
    for j, h in enumerate(cols, start=1):
        ws.cell(row=header_row, column=j, value=h)
    _style_header_row(ws, header_row, len(cols))
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1).coordinate

    bucket_start_col = 7  # after Party Name, Closing Balance, Balance Type,
                           # Last Date of Transaction, Settle-up Status, Last Activity Date

    n = len(summary_df)
    first_data_row = header_row + 1
    for i, (_, r) in enumerate(summary_df.iterrows()):
        row = first_data_row + i
        ws.cell(row=row, column=1, value=r["Party Name"]).font = NORMAL_FONT
        c = ws.cell(row=row, column=2, value=r["Closing Balance"])
        c.number_format = ACCT_FMT
        c.font = NORMAL_FONT
        ws.cell(row=row, column=3, value=r["Balance Type"]).font = NORMAL_FONT
        dcell = ws.cell(row=row, column=4, value=r["Last Date of Transaction (FIFO Settle-up)"])
        dcell.number_format = DATE_FMT
        dcell.font = NORMAL_FONT
        ws.cell(row=row, column=5, value=r["Settle-up Status"]).font = NORMAL_FONT
        dcell2 = ws.cell(row=row, column=6, value=r["Last Activity Date"])
        dcell2.number_format = DATE_FMT
        dcell2.font = NORMAL_FONT
        for k, lbl in enumerate(bucket_labels):
            c = ws.cell(row=row, column=bucket_start_col + k, value=r[lbl])
            c.number_format = ACCT_FMT
            c.font = NORMAL_FONT
        for col in range(1, len(cols) + 1):
            ws.cell(row=row, column=col).border = BORDER

    # Grand total row - uses SUM formulas, not hardcoded totals
    if n > 0:
        total_row = first_data_row + n
        last_data_row = total_row - 1
        ws.cell(row=total_row, column=1, value="Grand Total").font = BOLD_FONT
        for col in (2,) + tuple(range(bucket_start_col, bucket_start_col + len(bucket_labels))):
            col_letter = get_column_letter(col)
            c = ws.cell(row=total_row, column=col,
                        value=f"=SUM({col_letter}{first_data_row}:{col_letter}{last_data_row})")
            c.number_format = ACCT_FMT
            c.font = BOLD_FONT
            c.fill = TOTAL_FILL
        for col in range(1, len(cols) + 1):
            cell = ws.cell(row=total_row, column=col)
            cell.border = BORDER
            if cell.fill.start_color.rgb in (None, "00000000"):
                cell.fill = TOTAL_FILL
        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(len(cols))}{last_data_row}"

    _autofit(ws, [28, 16, 14, 24, 34, 16] + [14] * len(bucket_labels))

    # ---- Ageing Details sheet (drill-down of every open lot) ----
    ws2 = wb.create_sheet("Ageing Details")
    det_cols = ["Party Name", "Lot Date", "Voucher Type", "Voucher No.",
                "Open Amount", "Age (Days)", "Ageing Bucket"]
    for j, h in enumerate(det_cols, start=1):
        ws2.cell(row=1, column=j, value=h)
    _style_header_row(ws2, 1, len(det_cols))
    ws2.freeze_panes = "A2"

    for i, (_, r) in enumerate(details_df.iterrows()):
        row = i + 2
        ws2.cell(row=row, column=1, value=r["Party Name"]).font = NORMAL_FONT
        dcell = ws2.cell(row=row, column=2, value=r["Lot Date"])
        dcell.number_format = DATE_FMT
        dcell.font = NORMAL_FONT
        ws2.cell(row=row, column=3, value=r["Voucher Type"]).font = NORMAL_FONT
        ws2.cell(row=row, column=4, value=r["Voucher No."]).font = NORMAL_FONT
        c = ws2.cell(row=row, column=5, value=r["Open Amount"])
        c.number_format = ACCT_FMT
        c.font = NORMAL_FONT
        ws2.cell(row=row, column=6, value=r["Age (Days)"]).font = NORMAL_FONT
        ws2.cell(row=row, column=7, value=r["Ageing Bucket"]).font = NORMAL_FONT
        for col in range(1, len(det_cols) + 1):
            ws2.cell(row=row, column=col).border = BORDER

    if len(details_df) > 0:
        ws2.auto_filter.ref = f"A1:{get_column_letter(len(det_cols))}{len(details_df)+1}"
    _autofit(ws2, [28, 14, 16, 16, 16, 12, 16])

    # ---- Errors / skipped rows sheet (only if any) ----
    if row_errors:
        ws3 = wb.create_sheet("Skipped Rows - Check")
        ws3.cell(row=1, column=1, value="Row").font = HEADER_FONT
        ws3.cell(row=1, column=2, value="Issue").font = HEADER_FONT
        _style_header_row(ws3, 1, 2)
        for i, msg in enumerate(row_errors, start=2):
            ws3.cell(row=i, column=1, value=i - 1).font = NORMAL_FONT
            ws3.cell(row=i, column=2, value=msg).font = NORMAL_FONT
        _autofit(ws3, [8, 100])

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()

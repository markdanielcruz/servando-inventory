"""
Servando Main Warehouse Inventory
Streamlit app, with Google Sheets as the database (tabs v2_ITEMS and v2_LOG).

Notes for whoever edits this file next:
  - The sheet is read with get_all_values(). Never use gspread's record reader:
    it crashes when a header cell is blank or repeated.
  - Numbers are read UNFORMATTED, so a cell that displays 12,500 is read as 12500.
  - Editing a transaction saves the new rows first, then deletes only the old rows
    of that same reference. The log is never cleared to make an edit.
  - New v2_LOG columns must be added at the END, never in the middle.
"""
import hmac
import html
import re
import threading
import time
import uuid
from datetime import datetime, timedelta, timezone
from io import BytesIO

import gspread
import openpyxl
import pandas as pd
import requests
import streamlit as st
from google.oauth2.service_account import Credentials
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break

st.set_page_config(page_title="Servando Warehouse Inventory", page_icon="🏪",
                   layout="wide", initial_sidebar_state="expanded")

# ── Look: white background, dark text, green accents ─────────────────────────
st.markdown("""
<style>
:root { color-scheme: light; }
.stApp, [data-testid="stHeader"] { background: #FFFFFF; }
.stApp, .stApp p, .stApp li, .stApp label, .stApp h1, .stApp h2, .stApp h3,
[data-testid="stMetricValue"], [data-testid="stMetricLabel"],
[data-testid="stCaptionContainer"] { color: #1F2A24; }
[data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p { color: #4A5A50 !important; opacity: 1; }
[data-testid="stAlertContainer"] { background: #FFF8E1; border: 1px solid #EBD9A0; }
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentError"]) { background: #FDECEC; border-color: #F0BABA; }
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentSuccess"]) { background: #E6F4EA; border-color: #B5D9C0; }
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentInfo"]) { background: #EEF4F8; border-color: #C6D8E4; }
.stApp [data-testid="stDateInput"] [data-baseweb="input"] *, [data-testid="stNumberInputContainer"] button,
.stApp [data-baseweb="select"] > div > div { background-color: #FFFFFF !important; color: #1F2A24 !important; }
[data-testid="stSidebar"] { background: #F1F6F2; border-right: 1px solid #D5E3D9; }
.stApp input, .stApp textarea, .stApp [data-baseweb="select"] > div,
.stApp [data-baseweb="input"], .stApp [data-baseweb="base-input"] {
    background-color: #FFFFFF !important; color: #1F2A24 !important; }
.stApp input::placeholder { color: #6B7A71 !important; opacity: 1; }
.stButton button, .stDownloadButton button {
    background: #FFFFFF; color: #1F2A24; border: 1px solid #A9C4B2; border-radius: 8px; }
.stButton button:hover, .stDownloadButton button:hover { border-color: #2F7D4F; color: #2F7D4F; }
.stButton button[kind="primary"], .stDownloadButton button[kind="primary"] {
    background: #2F7D4F; border-color: #2F7D4F; }
.stButton button[kind="primary"] p, .stDownloadButton button[kind="primary"] p { color: #FFFFFF; }
.stButton button[kind="primary"]:hover { background: #276A43; }
.brand { text-align: center; padding: 4px 0 14px; border-bottom: 1px solid #D5E3D9; margin-bottom: 10px; }
.brand b { display: block; font-family: Georgia, serif; font-size: 1.6rem; letter-spacing: 2px; color: #2F7D4F; }
.brand span { font-size: 0.8rem; color: #4A5A50; }
.row { background: #F8FBF9; border: 1px solid #DCE8E0; border-radius: 8px;
       padding: 9px 14px; margin-bottom: 6px; color: #1F2A24; }
.info { background: #EAF4ED; border: 1px solid #C5DECD; border-radius: 8px;
        padding: 10px 14px; margin: 4px 0 10px; color: #1F2A24; }
.right { text-align: right; }
.muted { color: #55655B; font-size: 0.88rem; }
</style>
""", unsafe_allow_html=True)

# ── Constants ────────────────────────────────────────────────────────────────
SPREADSHEET_ID = "1pYqecDqe_qUwkexRiG5mmOaYV58_1uoRCx_Yy4CepNQ"
SCOPES = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
ITEMS_SHEET, LOG_SHEET = "v2_ITEMS", "v2_LOG"
ITEMS_HEADERS = ["ITEM", "UNIT COST", "UNIT OF MEASURE", "BEGINNING_STOCKS", "ACTIVE"]
LOG_HEADERS = ["TIMESTAMP", "DATE", "MONTH", "ITEM", "STAFF", "TXN_TYPE", "REF_NUMBER",
               "ADD_IN", "OVER", "RESTO", "KITCHEN_BANQUET", "CAFE", "BAR", "OTHERS",
               "SPOILAGE", "NOTES", "KITCHEN_ALACARTE", "DAMAGED_OUT"]
SHEET_HEADERS = {ITEMS_SHEET: ITEMS_HEADERS, LOG_SHEET: LOG_HEADERS}

DEPT_COL = {"Resto": "RESTO", "Café": "CAFE", "Bar": "BAR",
            "Kitchen Ala Carte": "KITCHEN_ALACARTE", "Kitchen Banquet": "KITCHEN_BANQUET"}
DEPT_ABBR = {"Resto": "RES", "Café": "CAF", "Bar": "BAR",
             "Kitchen Ala Carte": "KAC", "Kitchen Banquet": "KBQ"}
OTHERS = "Others (Specify)"
DEPT_OPTIONS = list(DEPT_COL) + [OTHERS]
DEPT_NOTE = "Department: "          # how a typed-in department is kept in NOTES

IN_COLS = ["ADD_IN", "OVER"]
DEPT_COLS = ["RESTO", "KITCHEN_BANQUET", "KITCHEN_ALACARTE", "CAFE", "BAR", "OTHERS"]
OUT_COLS = DEPT_COLS + ["SPOILAGE", "DAMAGED_OUT"]
QTY_COLS = IN_COLS + OUT_COLS
QTY_LABEL = {"ADD_IN": "Incoming", "OVER": "Over", "RESTO": "Resto", "KITCHEN_BANQUET": "Kitchen Banquet",
             "KITCHEN_ALACARTE": "Kitchen Ala Carte", "CAFE": "Café", "BAR": "Bar", "OTHERS": "Others",
             "SPOILAGE": "Spoilage", "DAMAGED_OUT": "Damaged"}
ADJ_COL = {"Over (Add +)": "OVER", "Spoilage (Remove −)": "SPOILAGE", "Damaged (Remove −)": "DAMAGED_OUT"}
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
state = st.session_state

# ── Small helpers ────────────────────────────────────────────────────────────
def now_ph():
    """Philippine time. The server itself runs on UTC, 8 hours behind."""
    return datetime.now(timezone(timedelta(hours=8)))

def parse_num(val):
    """Number from a cell, or None if it is blank or not a number. Accepts 12,500 and ₱1,200."""
    if isinstance(val, bool) or val is None:
        return None
    if isinstance(val, (int, float)):
        return None if pd.isna(val) else float(val)
    text = re.sub(r"[,\s₱]", "", str(val))
    try:
        out = float(text)
    except ValueError:
        return None
    return out if out == out and abs(out) != float("inf") else None

def num(val):
    return parse_num(val) or 0.0

def fmt_qty(v):
    """Quantity exactly as entered: 2.5 stays 2.5, 12500 becomes 12,500."""
    text = f"{v:,.4f}".rstrip("0").rstrip(".")
    return "0" if text in ("-0", "") else text

def peso(v):
    return f"₱{v:,.2f}"

def unit_peso(v):
    return f"₱{v:,.3f}"

def money(v):
    """Round to centavos, with half a centavo always going up."""
    return round(v + 1e-7, 2)

def esc(v):
    return html.escape(str(v))

def new_id():
    return uuid.uuid4().hex[:10]

def show_row(text):
    st.markdown(f'<div class="row">{text}</div>', unsafe_allow_html=True)

def show_info(text, right=False):
    st.markdown(f'<div class="info{" right" if right else ""}">{text}</div>', unsafe_allow_html=True)

def flash(msg):
    """Message that survives the page refresh after saving."""
    state["_flash"] = msg

def page_title(title, sub):
    st.title(title)
    st.caption(sub)
    if state.get("_flash"):
        st.success(state.pop("_flash"))

# ── Google Sheets ────────────────────────────────────────────────────────────
class SheetError(Exception):
    """A problem to show to staff in plain words."""

@st.cache_resource(ttl=3600, show_spinner="Connecting to Google Sheets…")
def get_spreadsheet():
    info = {k: v for k, v in dict(st.secrets["gcp_service_account"]).items() if k != "SETUP_PASSWORD"}
    client = gspread.authorize(Credentials.from_service_account_info(info, scopes=SCOPES))
    client.set_timeout(40)
    return client.open_by_key(SPREADSHEET_ID)

@st.cache_resource(ttl=3600, show_spinner=False)
def get_ws(name):
    ss = get_spreadsheet()
    headers = SHEET_HEADERS[name]
    try:
        return ss.worksheet(name)
    except gspread.WorksheetNotFound:
        ws = ss.add_worksheet(title=name, rows=2000, cols=len(headers) + 2)
        ws.update([headers], "A1")
        return ws

@st.cache_resource
def shared():
    """One lock so two people can't save at the same moment, plus the last good copy of each tab."""
    return {"lock": threading.RLock(), "last": {}}

def google_call(fn, writing=False, waits=(3, 8, 20, 35)):
    """
    Run a Google request and wait politely if Google says "too many requests" (429).
    A write that fails for any other reason is NOT repeated here, because it may have
    gone through. Pressing the button again is safe: see save_transaction().
    """
    for wait in list(waits) + [None]:
        try:
            return fn()
        except gspread.exceptions.APIError as e:
            code = getattr(e, "code", None) or getattr(getattr(e, "response", None), "status_code", None)
            can_retry = code == 429 or (not writing and code in (500, 502, 503, 504))
            if wait is None or not can_retry:
                if code == 429:
                    raise SheetError("Google Sheets is busy. Please wait one minute, then try again.") from e
                if code in (401, 403, 404):
                    raise SheetError(f"The app cannot open the Google Sheet (error {code}). Please tell Dong.") from e
                raise SheetError(f"Google Sheets had a problem (error {code}).") from e
        except (requests.exceptions.RequestException, OSError) as e:
            if wait is None or writing:
                raise SheetError("The connection to Google Sheets was cut.") from e
        time.sleep(wait)

def read_values(name):
    values = get_ws(name).get_all_values(value_render_option="UNFORMATTED_VALUE",
                                         date_time_render_option="FORMATTED_STRING")
    if not values or not any(str(c).strip() for r in values for c in r):
        get_ws(name).update([SHEET_HEADERS[name]], "A1")
        return [list(SHEET_HEADERS[name])]
    return values

def check_header(name, header_row):
    """Rows are written by position, so the column order must match."""
    want = SHEET_HEADERS[name]
    got = [str(c).strip().upper() for c in header_row[:len(want)]]
    if got != want:
        got += [""] * (len(want) - len(got))
        i = next(i for i, (a, b) in enumerate(zip(got, want)) if a != b)
        raise SheetError(f"Row 1 of the {name} tab was changed. Cell {get_column_letter(i + 1)}1 should say "
                         f'"{want[i]}" but says "{got[i] or "(blank)"}". Fix it in Google Sheets, then press Refresh Data.')

def frame(name, values):
    headers = SHEET_HEADERS[name]
    check_header(name, values[0])
    n, rows = len(headers), []
    for r in values[1:]:
        r = (list(r) + [""] * n)[:n]
        if [str(c).strip().upper() for c in r] == headers:
            continue                                   # header pasted into the data
        rows.append(r)
    return pd.DataFrame(rows, columns=headers, dtype=object)

@st.cache_data(ttl=60, show_spinner="Loading data…")
def load_sheet(name):
    """Returns (values, is_live). If Google can't be reached, the last good copy is used so nobody loses work."""
    last = shared()["last"]
    try:
        values = google_call(lambda: read_values(name), waits=(2, 5) if name in last else (3, 8, 20, 35))
    except SheetError:
        if name in last:
            return last[name], False
        raise
    last[name] = values
    return values, True

def load_items():
    values, live = load_sheet(ITEMS_SHEET)
    df = frame(ITEMS_SHEET, values)
    df["ITEM"] = df["ITEM"].map(lambda v: str(v).strip())
    df = df[df["ITEM"] != ""].reset_index(drop=True)
    df["UNIT OF MEASURE"] = df["UNIT OF MEASURE"].map(lambda v: str(v).strip())
    df["ACTIVE"] = df["ACTIVE"].map(lambda v: str(v).strip().upper())
    df["BAD_NUMBER"] = [any(str(v).strip() and parse_num(v) is None for v in pair)
                        for pair in zip(df["UNIT COST"], df["BEGINNING_STOCKS"])]
    df["HAS_BEGIN"] = df["BEGINNING_STOCKS"].map(lambda v: parse_num(v) is not None).astype(bool)
    for c in ("UNIT COST", "BEGINNING_STOCKS"):
        df[c] = df[c].map(num).astype(float)
    return df, live

def load_log():
    values, live = load_sheet(LOG_SHEET)
    df = frame(LOG_SHEET, values)
    for c in LOG_HEADERS:
        df[c] = df[c].map(num).astype(float) if c in QTY_COLS else df[c].map(lambda v: str(v).strip())
    df = df[(df["ITEM"] != "") | (df["REF_NUMBER"] != "")]
    # If an edit was cut off after saving the new rows but before removing the old ones, the same
    # reference has two timestamps. Count only the newest version, so stock is never doubled.
    stamped = df[(df["REF_NUMBER"] != "") & (df["TIMESTAMP"] != "")]
    newest = stamped["REF_NUMBER"].map(stamped.groupby("REF_NUMBER")["TIMESTAMP"].max().to_dict())
    old = stamped.index[stamped["TIMESTAMP"] != newest]
    leftovers = sorted(set(df.loc[old, "REF_NUMBER"]))
    df = df.drop(index=old).reset_index(drop=True)
    df.attrs["leftovers"] = leftovers
    return df, live

def refresh_data():
    load_sheet.clear()

def make_ts(avoid=()):
    t = now_ph()
    while t.strftime("%Y-%m-%d %H:%M:%S") in avoid:
        t += timedelta(seconds=1)
    return t.strftime("%Y-%m-%d %H:%M:%S")

def make_row(ts, date_str, month, item, staff, txn, ref, col, qty, notes=""):
    row = {h: 0 for h in LOG_HEADERS}
    row.update(TIMESTAMP=ts, DATE=date_str, MONTH=month, ITEM=item, STAFF=staff,
               TXN_TYPE=txn, REF_NUMBER=ref, NOTES=notes)
    row[col] = float(qty)
    return [row[h] for h in LOG_HEADERS]

def delete_ref_rows(ref, keep_ts=None):
    """Delete only the rows of one reference (except rows stamped keep_ts), in a single request."""
    ws = get_ws(LOG_SHEET)
    values = google_call(lambda: read_values(LOG_SHEET))
    check_header(LOG_SHEET, values[0])
    i_ref, i_ts = LOG_HEADERS.index("REF_NUMBER"), LOG_HEADERS.index("TIMESTAMP")
    rows = [i for i, r in enumerate(values) if i > 0 and len(r) > i_ref
            and str(r[i_ref]).strip() == ref and str(r[i_ts]).strip() != keep_ts]
    if not rows:
        return
    # Add as many blank rows at the bottom as are deleted, so the tab never runs out of rows.
    reqs = [{"appendDimension": {"sheetId": ws.id, "dimension": "ROWS", "length": len(rows)}}]
    for i in reversed(rows):
        reqs.append({"deleteDimension": {"range": {"sheetId": ws.id, "dimension": "ROWS",
                                                   "startIndex": i, "endIndex": i + 1}}})
    google_call(lambda: get_spreadsheet().batch_update({"requests": reqs}), writing=True)

def save_transaction(ref, rows, replacing):
    """
    Save the rows of one transaction. When replacing, new rows go in FIRST and the old
    rows are removed after, so an interruption can never lose the transaction.
    """
    with shared()["lock"]:
        try:
            if rows:
                ws = get_ws(LOG_SHEET)
                google_call(lambda: ws.append_rows(rows, value_input_option="RAW"), writing=True)
            if replacing:
                delete_ref_rows(ref, keep_ts=rows[0][0] if rows else None)
        finally:
            refresh_data()

def submit_new(kind, ref, build_rows):
    """
    Save a new transaction. The reference is remembered until saving succeeds, so pressing
    Submit again after an error replaces the first try instead of creating a duplicate.
    """
    pending = state.get(f"{kind}_pending")
    ref = pending["ref"] if pending else ref
    ts = make_ts(pending["ts"] if pending else ())
    state[f"{kind}_pending"] = {"ref": ref, "ts": (pending["ts"] if pending else []) + [ts]}
    try:
        with st.spinner("Saving… please don't close this page."):
            save_transaction(ref, build_rows(ts, ref), replacing=bool(pending))
    except SheetError as e:
        st.error(f"Not confirmed as saved. {e} Your list is still here. Pressing Submit again will not create a duplicate.")
        return None
    del state[f"{kind}_pending"]
    return ref

def clear_tab(name):
    ws = get_ws(name)
    google_call(lambda: ws.update([SHEET_HEADERS[name]], "A1"), writing=True)
    google_call(lambda: ws.batch_clear([f"A2:{get_column_letter(ws.col_count)}"]), writing=True)
    refresh_data()

# ── Stock ────────────────────────────────────────────────────────────────────
def net_by_item(log_df):
    if log_df.empty:
        return {}
    net = log_df[IN_COLS].sum(axis=1) - log_df[OUT_COLS].sum(axis=1)
    return net.groupby(log_df["ITEM"]).sum().to_dict()

def stock_by_item(items_df, log_df, skip_ref=None):
    net = net_by_item(log_df[log_df["REF_NUMBER"] != skip_ref] if skip_ref else log_df)
    return {i: b + net.get(i, 0.0) for i, b in zip(items_df["ITEM"], items_df["BEGINNING_STOCKS"])}

def stock_warnings(lines, stock, has_begin):
    """Warn only. Never blocks a PO."""
    need = {}
    for it in lines:
        need[it["item"]] = need.get(it["item"], 0.0) + num(it["qty"])
    short = [f"**{i}**: releasing {fmt_qty(q)}, only {fmt_qty(stock.get(i, 0))} in stock"
             for i, q in need.items() if has_begin.get(i) and q > stock.get(i, 0) + 1e-9]
    none_yet = [i for i in need if not has_begin.get(i)]
    if short:
        st.warning("More than the available stock. You can still save.\n\n" + "\n".join(f"- {s}" for s in short))
    if none_yet:
        st.caption("No beginning stock yet: " + ", ".join(none_yet))

# ── Entry table (POs and deliveries) ─────────────────────────────────────────
def blank_table(n=10):
    return pd.DataFrame({"Item": pd.Series([None] * n, dtype=object),
                         "Quantity": pd.Series([None] * n, dtype=float)})

def reset_table(name):
    state[f"{name}_base"], state[f"{name}_ver"] = blank_table(), state.get(f"{name}_ver", 0) + 1
    state.pop(f"{name}_last", None)

def entry_table(name, options):
    """
    Item + Quantity table. What is passed into it never changes while someone is typing,
    because changing it makes the table reload and drop the latest entry.
    """
    if f"{name}_ver" not in state:
        reset_table(name)
    if f"{name}_opts" not in state:
        state[f"{name}_opts"] = options
    key = f"{name}_editor_{state[f'{name}_ver']}"
    if key not in state and f"{name}_last" in state:      # came back from another page
        state[f"{name}_base"] = state[f"{name}_last"]
    edited = st.data_editor(
        state[f"{name}_base"], key=key, num_rows="dynamic", hide_index=True, width="stretch", height=422, placeholder="",
        column_config={
            "Item": st.column_config.SelectboxColumn("Item (unit)", options=state[f"{name}_opts"], width="large"),
            "Quantity": st.column_config.NumberColumn("Quantity", min_value=0.0, step=0.001, width="small"),
        })
    state[f"{name}_last"] = edited.reset_index(drop=True)
    if state[f"{name}_opts"] != options:                  # item list changed in the sheet
        state[f"{name}_opts"], state[f"{name}_base"] = options, state[f"{name}_last"]
        state[f"{name}_ver"] += 1
        st.rerun()
    return edited

def read_table(edited, by_label):
    """Returns (lines, problems). Half-filled rows are reported, never skipped silently."""
    lines, problems = [], []
    for n, (label, qty) in enumerate(zip(edited["Item"], edited["Quantity"]), 1):
        has_item = isinstance(label, str) and bool(label)
        has_qty = pd.notna(qty) and float(qty) > 0
        if has_item and has_qty and label in by_label:
            lines.append({"id": new_id(), "item": by_label[label], "qty": float(qty), "notes": ""})
        elif has_item and has_qty:
            problems.append(f"Row {n}: **{label}** is no longer in the item list")
        elif has_item:
            problems.append(f"Row {n}: **{label}** has no quantity")
        elif has_qty:
            problems.append(f"Row {n}: quantity {fmt_qty(float(qty))} has no item")
    return lines, problems

def entry_section(name, button, options, by_label):
    """Table plus its button. Complete tables go to the review list."""
    st.caption("Pick an item and type the quantity. Use the last row to add more items.")
    edited = entry_table(name, options)
    if st.button(button, type="primary", width="stretch"):
        lines, problems = read_table(edited, by_label)
        if problems:
            st.error("Nothing was added yet. Please complete or delete these rows:\n\n"
                     + "\n".join(f"- {p}" for p in problems))
        elif not lines:
            st.warning("The table is empty. Fill in at least one item and quantity.")
        else:
            state[f"{name}_cart"] = state.get(f"{name}_cart", []) + lines
            reset_table(name)
            st.rerun()

def review_list(name, cost, unit):
    """Review list with costs. Each line has its own ID, so removing one never touches the others."""
    total = 0.0
    for n, it in enumerate(state[f"{name}_cart"], 1):
        c, amount = cost.get(it["item"], 0.0), money(it["qty"] * cost.get(it["item"], 0.0))
        total += amount
        left, right = st.columns([9, 1.3])
        with left:
            show_row(f'{n}. <b>{esc(it["item"])}</b> &nbsp;·&nbsp; {fmt_qty(it["qty"])} {esc(unit.get(it["item"], ""))}'
                     f' × {unit_peso(c)} &nbsp;=&nbsp; <b>{peso(amount)}</b>')
        if right.button("Remove", key=f'{name}_rm_{it["id"]}', width="stretch"):
            state[f"{name}_cart"] = [x for x in state[f"{name}_cart"] if x["id"] != it["id"]]
            st.rerun()
    names = [x["item"] for x in state[f"{name}_cart"]]
    twice = sorted({i for i in names if names.count(i) > 1})
    if twice:
        st.warning("Listed more than once: " + ", ".join(twice) + ". Remove one if this is a mistake.")
    show_info(f"Total: <b>{peso(total)}</b>", right=True)

# ── Printable PO / delivery slip ─────────────────────────────────────────────
PAGE_ROWS, LAST_PAGE_ROWS = 36, 32       # item rows that fit on an A4 page (last page also has total + signatures)

def build_slip(doc_type, ref, date_str, staff, label3, val3, lines):
    """lines: list of (item, unit, qty, unit cost). Prints every item, over as many pages as needed."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = doc_type
    f = lambda **k: Font(name="Arial", **k)
    center, right = Alignment(horizontal="center", vertical="center"), Alignment(horizontal="right", vertical="center")
    left = Alignment(vertical="center", shrink_to_fit=True)
    line = Side(style="thin", color="C9D6CD")
    for col, w in zip("ABCDEF", (5, 36, 9, 11, 12.5, 15)):
        ws.column_dimensions[col].width = w
    for r, h in zip(range(1, 8), (24, 14, 8, 15, 17, 8, 18)):
        ws.row_dimensions[r].height = h

    ws["A1"], ws["A1"].font, ws["A1"].alignment = doc_type, f(bold=True, size=14), Alignment(vertical="center")
    ws["A2"], ws["A2"].font = f"Reference: {ref}", f(size=9, color="666666")
    ws.merge_cells("D1:F1"); ws.merge_cells("D2:F2")
    ws["D1"], ws["D1"].font, ws["D1"].alignment = "SERVANDO", Font(name="Georgia", bold=True, size=18, color="2F7D4F"), right
    ws["D2"], ws["D2"].font, ws["D2"].alignment = "RESTAURANT, CAFE & BAR", Font(name="Georgia", bold=True, size=7, color="2F7D4F"), right
    ws.merge_cells("C4:D4"); ws.merge_cells("C5:D5"); ws.merge_cells("E4:F4"); ws.merge_cells("E5:F5")
    for cell, text in (("B4", "Prepared By" if doc_type == "PURCHASE ORDER" else "Received By"), ("C4", "Date"), ("E4", label3)):
        ws[cell], ws[cell].font = text, f(size=9, color="666666")
    for cell, text in (("B5", staff), ("C5", date_str), ("E5", val3)):
        ws[cell], ws[cell].font, ws[cell].alignment = text, f(bold=True, size=11), left

    for ci, h in enumerate(("#", "Item", "Unit", "Qty", "Unit Cost", "Amount"), 1):
        c = ws.cell(7, ci, h)
        c.font, c.fill = f(bold=True, size=10, color="FFFFFF"), PatternFill("solid", fgColor="2F7D4F")
        c.alignment = left if ci == 2 else center if ci in (1, 3) else right

    total = 0.0
    for i, (item, unit, qty, cost) in enumerate(lines):
        r, amount = 8 + i, money(qty * cost)
        total += amount
        ws.row_dimensions[r].height = 16
        qfmt = "#,##0" if float(qty).is_integer() else "#,##0.0###"
        for ci, (v, al, nf) in enumerate(((i + 1, center, None), (item, left, None), (unit, center, None),
                                          (qty, right, qfmt), (cost, right, "₱#,##0.000"), (amount, right, "₱#,##0.00")), 1):
            c = ws.cell(r, ci, v)
            c.font, c.alignment, c.border = f(size=10), al, Border(bottom=line)
            if nf: c.number_format = nf

    # Page breaks: the last page always keeps some items together with the total and signatures.
    done, left_over = 0, len(lines)
    while left_over > LAST_PAGE_ROWS:
        take = min(PAGE_ROWS, left_over - 5)
        done, left_over = done + take, left_over - take
        ws.row_breaks.append(Break(id=7 + done))

    tr = 8 + len(lines) + 1
    ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=5)
    ws.cell(tr, 1, f"TOTAL ({len(lines)} items)"); ws.cell(tr, 6, round(total, 2)).number_format = "₱#,##0.00"
    for ci in range(1, 7):
        c = ws.cell(tr, ci)
        c.font, c.fill, c.alignment = f(bold=True, size=11), PatternFill("solid", fgColor="E3F0E7"), right
    sr = tr + 3
    signs = ("Prepared By", "Approved By", "Received By") if doc_type == "PURCHASE ORDER" else ("Received By", "Checked By", "Noted By")
    for (c1, c2), blank, text in zip(((1, 2), (3, 4), (5, 6)), (32, 15, 20), signs):
        for r, v in ((sr - 1, "_" * blank), (sr, text)):
            ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
            ws.cell(r, c1, v).font = f(size=9, color="666666")
    ws.row_dimensions[tr + 1].height = ws.row_dimensions[tr + 2].height = 13

    ws.print_area = f"A1:F{sr}"
    ws.print_title_rows = "1:7"
    ws.page_setup.paperSize, ws.page_setup.orientation = ws.PAPERSIZE_A4, "portrait"
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top, ws.page_margins.bottom, ws.page_margins.footer = 0.5, 0.6, 0.3
    ws.print_options.horizontalCentered = True
    ws.oddFooter.left.text, ws.oddFooter.right.text = ref, "Page &P of &N"
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()

# ── Past transactions: view, print, edit, delete ─────────────────────────────
def row_dept(r):
    """(department option, display name, quantity) of a PO row."""
    for name, col in DEPT_COL.items():
        if r[col]:
            return name, name, r[col]
    typed = r["NOTES"][len(DEPT_NOTE):] if r["NOTES"].startswith(DEPT_NOTE) else ""
    return OTHERS, typed or "Others", r["OTHERS"]

def row_adj(r):
    for name, col in ADJ_COL.items():
        if r[col]:
            return name, r[col]
    return "Spoilage (Remove −)", 0.0

def past_section(kind, txn, noun, items_df, log_df, options, by_label, cost, unit):
    st.divider()
    st.subheader(f"Past {noun}s")
    tlog = log_df[log_df["TXN_TYPE"] == txn]
    if tlog.empty:
        st.info(f"No past {noun.lower()}s yet.")
        return
    refs = (tlog.groupby("REF_NUMBER")[["DATE", "TIMESTAMP"]].max()
            .sort_values(["DATE", "TIMESTAMP"], ascending=False).index.tolist())
    if state.get(f"{kind}_past") not in refs:
        state.pop(f"{kind}_past", None)
    ref = st.selectbox("Select a reference number", refs, index=None, placeholder="Select or type to search", key=f"{kind}_past")
    if not ref:
        return
    rows = tlog[tlog["REF_NUMBER"] == ref]
    first = rows.iloc[0]
    lines = []
    for _, r in rows.iterrows():
        it = {"id": new_id(), "item": r["ITEM"], "notes": r["NOTES"], "type": ""}
        if kind == "po":
            it["dept"], it["dept_name"], it["qty"] = row_dept(r)
        elif kind == "adj":
            it["type"], it["qty"] = row_adj(r)
        else:
            it["qty"] = r["ADD_IN"]
        lines.append(it)

    head = f'<b>{esc(ref)}</b> &nbsp;·&nbsp; {esc(first["DATE"])} &nbsp;·&nbsp; {esc(first["STAFF"])} &nbsp;·&nbsp; {len(lines)} item(s)'
    if kind == "po":
        depts = list(dict.fromkeys(x["dept_name"] for x in lines))
        head += f' &nbsp;·&nbsp; {esc(", ".join(depts))}'
    show_info(head)
    if kind == "adj":
        for it in lines:
            show_row(f'<b>{esc(it["item"])}</b> &nbsp;·&nbsp; {fmt_qty(it["qty"])} {esc(unit.get(it["item"], ""))}'
                     f' &nbsp;·&nbsp; {esc(it["type"])} &nbsp;·&nbsp; {esc(it["notes"])}')
    else:
        view = pd.DataFrame([{"Item": x["item"], "Unit": unit.get(x["item"], ""), "Quantity": fmt_qty(x["qty"]),
                              "Unit Cost": unit_peso(cost.get(x["item"], 0.0)),
                              "Amount": peso(money(x["qty"] * cost.get(x["item"], 0.0)))} for x in lines])
        view.index = range(1, len(view) + 1)
        st.table(view)
        total = sum(money(x["qty"] * cost.get(x["item"], 0.0)) for x in lines)
        show_info(f"Total: <b>{peso(total)}</b>", right=True)
        slip = [(x["item"], unit.get(x["item"], ""), x["qty"], cost.get(x["item"], 0.0)) for x in lines]
        if kind == "po":
            data = build_slip("PURCHASE ORDER", ref, first["DATE"], first["STAFF"], "Department", ", ".join(depts), slip)
        else:
            data = build_slip("INCOMING DELIVERY", ref, first["DATE"], first["STAFF"], "Items", str(len(slip)), slip)
        st.download_button("Download printable slip (Excel)", data, f"{ref}.xlsx", XLSX_MIME, width="stretch", type="primary")

    with st.expander(f"Edit or delete this {noun.lower()}"):
        edit_section(kind, txn, noun, ref, rows, first, lines, items_df, log_df, options, by_label)

def qty_input(value, key, label="Quantity"):
    decimals = 2 if value is None or abs(round(value, 2) - value) < 1e-9 else 4
    return st.number_input(label, min_value=0.0, value=value, step=10.0 ** -decimals, format=f"%.{decimals}f",
                           key=key, label_visibility="collapsed", placeholder="Quantity")

def edit_section(kind, txn, noun, ref, rows, first, lines, items_df, log_df, options, by_label):
    # Reload the editor when another reference is picked, or when this one was changed.
    sig = (ref, tuple(rows["TIMESTAMP"]), tuple(rows["ITEM"]))
    ed = state.get(f"{kind}_edit")
    if not ed or (ed["sig"] != sig and not (ed.get("failed") and ed["sig"][0] == ref)):
        ed = state[f"{kind}_edit"] = {"sig": sig, "lines": lines, "ver": new_id()}
    k = f'{kind}_{ed["ver"]}'

    dept, typed = None, ""
    if kind == "po":
        c1, c2 = st.columns(2)
        dept = c1.selectbox("Department (applies to the whole PO)", DEPT_OPTIONS,
                            index=DEPT_OPTIONS.index(lines[0]["dept"]), key=f"{k}_dept")
        if dept == OTHERS:
            was = lines[0]["dept_name"] if lines[0]["dept"] == OTHERS and lines[0]["dept_name"] != "Others" else ""
            typed = c2.text_input("Specify department", value=was, key=f"{k}_dept_other").strip()

    for it in ed["lines"]:
        c = st.columns([4, 2, 2, 3, 1.4] if kind == "adj" else [6, 2, 1.4], vertical_alignment="center")
        c[0].markdown(f'<b>{esc(it["item"])}</b>', unsafe_allow_html=True)
        with c[1]:
            it["new_qty"] = qty_input(float(it["qty"]), f'{k}_qty_{it["id"]}')
        if kind == "adj":
            types = list(ADJ_COL)
            it["new_type"] = c[2].selectbox("Type", types, index=types.index(it["type"]), key=f'{k}_type_{it["id"]}', label_visibility="collapsed")
            it["new_notes"] = c[3].text_input("Reason", value=it["notes"], key=f'{k}_note_{it["id"]}', label_visibility="collapsed", placeholder="Reason")
        if c[-1].button("Remove", key=f'{k}_rm_{it["id"]}', width="stretch"):
            ed["lines"] = [x for x in ed["lines"] if x["id"] != it["id"]]
            st.rerun()

    st.markdown("**Add an item**")
    n_add = ed.setdefault("adds", 0)
    c = st.columns([6, 2, 1.4], vertical_alignment="center")
    label = c[0].selectbox("Item", options, index=None, placeholder="Select an item", key=f"{k}_add_item_{n_add}", label_visibility="collapsed")
    with c[1]:
        add_qty = qty_input(None, f"{k}_add_qty_{n_add}")
    if c[2].button("Add", key=f"{k}_add_btn", width="stretch"):
        if label and add_qty:
            ed["lines"].append({"id": new_id(), "item": by_label[label], "qty": add_qty, "notes": "", "type": list(ADJ_COL)[0]})
            ed["adds"] += 1
            st.rerun()
        st.error("Pick an item and type its quantity first.")

    if kind == "po":
        stock = stock_by_item(items_df, log_df, skip_ref=ref)
        stock_warnings([{"item": x["item"], "qty": x["new_qty"]} for x in ed["lines"]], stock,
                       dict(zip(items_df["ITEM"], items_df["HAS_BEGIN"])))

    if st.button("Save changes", type="primary", key=f"{k}_save", width="stretch"):
        empty = [x["item"] for x in ed["lines"] if not x["new_qty"]]
        if not ed["lines"]:
            st.error("The list is empty. To remove the whole transaction, use Delete below.")
        elif empty:
            st.error("These have no quantity. Type one, or press Remove: " + ", ".join(empty))
        elif dept == OTHERS and not typed:
            st.error("Please specify the department.")
        elif kind == "adj" and any(not x["new_notes"].strip() for x in ed["lines"]):
            st.error("Please give a reason for every item.")
        else:
            ts = make_ts(set(rows["TIMESTAMP"]) | set(ed.get("tried", [])))
            ed.setdefault("tried", []).append(ts)
            out = []
            for x in ed["lines"]:
                notes = "" if x["notes"].startswith(DEPT_NOTE) else x["notes"]
                if kind == "po":
                    col = DEPT_COL.get(dept, "OTHERS")
                    notes = DEPT_NOTE + typed if dept == OTHERS else notes
                elif kind == "adj":
                    col, notes = ADJ_COL[x["new_type"]], x["new_notes"].strip()
                else:
                    col = "ADD_IN"
                out.append(make_row(ts, first["DATE"], first["MONTH"], x["item"], first["STAFF"], txn, ref, col, x["new_qty"], notes))
            try:
                with st.spinner("Saving… please don't close this page."):
                    save_transaction(ref, out, replacing=True)
                state.pop(f"{kind}_edit", None)
                flash(f"{ref} was updated.")
                st.rerun()
            except SheetError as e:
                ed["failed"] = True                     # keep what was typed for the next try
                st.error(f"Not confirmed as saved. {e} Please press Save changes again. Nothing was lost.")

    c1, c2 = st.columns([2, 1], vertical_alignment="bottom")
    word = c1.text_input(f"To delete this whole {noun.lower()}, type DELETE", key=f"{k}_del_word")
    if c2.button("Delete", key=f"{k}_del", width="stretch"):
        if word.strip().upper() != "DELETE":
            st.error("Type DELETE to confirm.")
        else:
            try:
                with st.spinner("Deleting…"):
                    save_transaction(ref, [], replacing=True)
                state.pop(f"{kind}_edit", None)
                flash(f"{ref} was deleted.")
                st.rerun()
            except SheetError as e:
                st.error(f"Not confirmed as deleted. {e}")

# ── Monthly Excel report ─────────────────────────────────────────────────────
REPORT_QTY = [("ADD'L / IN", "ADD_IN"), ("OVER", "OVER"), ("DAMAGED / OUT", "DAMAGED_OUT"), ("CAFÉ", "CAFE"), ("BAR", "BAR"),
              ("KITCHEN ALA CARTE", "KITCHEN_ALACARTE"), ("KITCHEN BANQUET", "KITCHEN_BANQUET"), ("RESTO", "RESTO"),
              ("OTHERS", "OTHERS"), ("SPOILAGE", "SPOILAGE")]
MAIN_COLS = ["ITEM", "BEGINNING STOCKS", "UNIT COST", "UNIT OF MEASURE"] + [h for h, _ in REPORT_QTY] + ["ENDING STOCKS", "TOTAL WORTH OF STOCKS"]
WORTH_COLS = ["WORTH OF BEGINNING", "WORTH OF ADD'L/IN", "WORTH OF OVER", "WORTH OF DAMAGED", "WORTH OF CAFÉ", "WORTH OF BAR",
              "WORTH OF KITCHEN ALA CARTE", "WORTH OF KITCHEN BANQUET", "WORTH OF RESTO", "WORTH OF OTHERS",
              "WORTH OF SPOILAGE", "WORTH OF ENDING"]
WORTH_START = 18

def build_report(items_df, log_df, from_date, to_date, title_label, same_month):
    F = lambda **k: Font(size=12, **k)
    head_font, bold, plain = F(bold=True, color="FFFFFF"), F(bold=True), F()
    green, pale = PatternFill("solid", fgColor="2F7D4F"), PatternFill("solid", fgColor="E3F0E7")
    side = Side(style="thin", color="C9D6CD")
    box = Border(left=side, right=side, top=side, bottom=side)
    mid, right = Alignment(vertical="center"), Alignment(horizontal="right", vertical="center")
    heading = Alignment(horizontal="center", vertical="center", wrap_text=True)
    widths = [32, 13, 11, 14, 11, 10, 12, 10, 10, 16, 16, 11, 10, 12, 14, 17, 3, 14, 13, 12, 13, 12, 12, 18, 18, 13, 13, 14, 14]
    items = list(zip(items_df["ITEM"], items_df["UNIT COST"], items_df["UNIT OF MEASURE"]))

    def put(ws, r, c, v, font=plain, align=right, fmt=None, fill=None):
        cell = ws.cell(r, c, v)
        cell.font, cell.border, cell.alignment = font, box, align
        if fmt: cell.number_format = fmt
        if fill: cell.fill = fill

    def write(ws, title, begin, tlog):
        sums = tlog.groupby("ITEM")[QTY_COLS].sum().to_dict("index") if not tlog.empty else {}
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(MAIN_COLS))
        put(ws, 1, 1, f"{title} — SERVANDO MAIN WAREHOUSE INVENTORY", bold, heading, fill=pale)
        for ci, h in list(enumerate(MAIN_COLS, 1)) + list(enumerate(WORTH_COLS, WORTH_START)):
            put(ws, 2, ci, h, head_font, heading, fill=green)
        ws.row_dimensions[1].height, ws.row_dimensions[2].height = 26, 38
        for r, (name, cost, uom) in enumerate(items, 3):
            s = sums.get(name, {})
            put(ws, r, 1, name, align=mid)
            put(ws, r, 2, round(begin.get(name, 0.0), 4), fmt="#,##0.00##")
            put(ws, r, 3, round(cost, 6), fmt="#,##0.000")
            put(ws, r, 4, uom, align=mid)
            for ci, (_, col) in enumerate(REPORT_QTY, 5):
                put(ws, r, ci, round(s.get(col, 0.0), 4), fmt="#,##0.00##")
            put(ws, r, 15, f"=B{r}+E{r}+F{r}-SUM(G{r}:N{r})", fmt="#,##0.00##")
            put(ws, r, 16, f"=O{r}*C{r}", fmt="#,##0.00")
            for ci, src in enumerate("BEFGHIJKLMNO", WORTH_START):
                put(ws, r, ci, f"={src}{r}*C{r}", fmt="#,##0.00")
        tr = 3 + len(items) + 20
        put(ws, tr, 1, "TOTAL", bold, mid, fill=pale)
        for ci in [16] + list(range(WORTH_START, WORTH_START + len(WORTH_COLS))):
            L = get_column_letter(ci)
            put(ws, tr, ci, f"=SUM({L}3:{L}{tr - 1})", bold, fmt="#,##0.00", fill=pale)
        for ci, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(ci)].width = w
        ws.freeze_panes = "B3"
        return sums

    from_s, to_s = from_date.isoformat(), to_date.isoformat()
    before = net_by_item(log_df[log_df["DATE"] < from_s])
    opening = {i: b + before.get(i, 0.0) for i, b in zip(items_df["ITEM"], items_df["BEGINNING_STOCKS"])}
    in_range = log_df[(log_df["DATE"] >= from_s) & (log_df["DATE"] <= to_s)]
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    running, day = dict(opening), from_date
    while day <= to_date:
        tlog = in_range[in_range["DATE"] == day.isoformat()]
        write(wb.create_sheet(str(day.day) if same_month else day.strftime("%b %d %Y")), day.strftime("%B %d, %Y").upper(), running, tlog)
        for i, v in net_by_item(tlog).items():
            if i in running:
                running[i] += v
        day += timedelta(days=1)
    write(wb.create_sheet("SUMMARY"), f"SUMMARY — {title_label}", opening, in_range)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()

# ── Sidebar ──────────────────────────────────────────────────────────────────
today = now_ph().date()
if state.get("_day") != today:              # page left open past midnight: move the dates to today
    state["_day"] = today
    for key in ("po_date", "delivery_date", "adj_date"):
        state[key] = today

# Streamlit forgets a page's boxes when you open another page. Keep these, so a PO in progress
# can't silently go back to the first department.
for key in ("po_date", "po_staff", "po_dept", "po_dept_other", "delivery_date", "delivery_staff", "adj_date", "adj_staff"):
    if key in state:
        state[key] = state[key]

with st.sidebar:
    st.markdown('<div class="brand"><b>SERVANDO</b><span>Main Warehouse Inventory</span></div>', unsafe_allow_html=True)
    page = st.radio("Menu", ["📊 Dashboard", "📥 Incoming Deliveries", "📋 Purchase Orders", "🔧 Stock Adjustment",
                             "🔍 Item History", "📦 Additional Items", "⬇️ Export to Excel", "⚙️ Setup"])
    st.divider()
    if st.button("Refresh Data", width="stretch"):
        refresh_data()
        st.rerun()
    st.caption(today.strftime("%B %d, %Y"))

# ── Load data ────────────────────────────────────────────────────────────────
try:
    items_df, live1 = load_items()
    log_df, live2 = load_log()
except SheetError as e:
    refresh_data()
    st.error(str(e))
    st.button("Try again")
    st.stop()
except Exception as e:
    get_spreadsheet.clear(); get_ws.clear()
    st.error("The app could not connect to Google Sheets. Please wait a minute and try again. If it keeps happening, send Dong a screenshot of this page.")
    st.caption(f"Details: {type(e).__name__}: {str(e)[:300]}")
    st.button("Try again")
    st.stop()
if not (live1 and live2):
    st.warning("Google Sheets is busy, so the stock shown may be a few minutes old. You can continue encoding.")

active_df = items_df[items_df["ACTIVE"] == "YES"].drop_duplicates("ITEM")
COST = dict(zip(items_df["ITEM"], items_df["UNIT COST"]))
UNIT = dict(zip(items_df["ITEM"], items_df["UNIT OF MEASURE"]))
HAS_BEGIN = dict(zip(items_df["ITEM"], items_df["HAS_BEGIN"]))
BY_LABEL = {f"{i} ({u})" if u else i: i for i, u in zip(active_df["ITEM"], active_df["UNIT OF MEASURE"])}
OPTIONS = list(BY_LABEL)

def need_items():
    if not OPTIONS:
        st.warning("There are no active items yet. Add them in Additional Items or in the v2_ITEMS tab.")
        st.stop()

# ══ DASHBOARD ════════════════════════════════════════════════════════════════
if page == "📊 Dashboard":
    page_title("Dashboard", "Current stock overview")
    need_items()
    stock = stock_by_item(items_df, log_df)
    df = active_df.copy()
    df["STOCK"] = df["ITEM"].map(stock)
    zero = df[df["STOCK"] <= 0]
    c = st.columns(4)
    c[0].metric("Active items", f"{len(df):,}")
    c[1].metric("Total stock worth", peso((df["STOCK"] * df["UNIT COST"]).sum()))
    c[2].metric("Zero or negative stock", f"{len(zero):,}")
    c[3].metric("Items encoded in log", f"{len(log_df):,}")

    checks = []
    dup = sorted(set(items_df["ITEM"][items_df["ITEM"].duplicated()]))
    if dup: checks.append("Listed twice in v2_ITEMS: " + ", ".join(dup))
    bad = items_df["ITEM"][items_df["BAD_NUMBER"]].tolist()
    if bad: checks.append("Cost or beginning stock is not a number: " + ", ".join(bad))
    unknown = sorted(set(log_df["ITEM"]) - set(items_df["ITEM"]))
    if unknown: checks.append("Has transactions but is not in v2_ITEMS: " + ", ".join(unknown))
    if log_df.attrs.get("leftovers"):
        checks.append("An edit was interrupted, or rows were changed by hand. Only the newest version is counted. "
                      "Open it, check it, and press Save changes: " + ", ".join(log_df.attrs["leftovers"]))
    if checks:
        st.warning("Please check the Google Sheet:\n\n" + "\n".join(f"- {x}" for x in checks))

    no_begin = int((~df["HAS_BEGIN"]).sum())
    if no_begin:
        st.info(f"{no_begin:,} active items have no beginning stock yet.")
    if not zero.empty:
        st.subheader("Zero or negative stock")
        st.dataframe(pd.DataFrame({"Item": zero["ITEM"], "Unit": zero["UNIT OF MEASURE"], "Current stock": zero["STOCK"].map(fmt_qty),
                                   "Note": zero["HAS_BEGIN"].map({True: "", False: "No beginning stock yet"})}).sort_values("Item"),
                     width="stretch", hide_index=True)

# ══ DELIVERIES ═══════════════════════════════════════════════════════════════
elif page == "📥 Incoming Deliveries":
    page_title("Incoming Deliveries", "Record stock received from suppliers")
    need_items()
    with st.container(border=True):
        c1, c2 = st.columns(2)
        d = c1.date_input("Delivery date", key="delivery_date")
        staff = c2.text_input("Received by", placeholder="Your name", key="delivery_staff")
    st.subheader("1. Items received")
    entry_section("delivery", "Add to review list", OPTIONS, BY_LABEL)
    if state.get("delivery_cart"):
        st.subheader(f"2. Review ({len(state.delivery_cart)} items)")
        review_list("delivery", COST, UNIT)
        c1, c2 = st.columns([1, 2])
        if c1.button("Clear list", width="stretch"):
            state.delivery_cart = []
            state.pop("delivery_pending", None)
            st.rerun()
        if c2.button("Submit Delivery", type="primary", width="stretch"):
            if not staff.strip():
                st.error("Please type your name in Received by.")
            else:
                lines, now = state.delivery_cart, now_ph()
                ref = submit_new("delivery", f"DEL-{d:%Y%m%d}-{now:%H%M%S}", lambda ts, ref: [
                    make_row(ts, d.isoformat(), f"{d:%b %Y}".upper(), x["item"], staff.strip(), "DELIVERY", ref, "ADD_IN", x["qty"]) for x in lines])
                if ref:
                    state.delivery_cart = []
                    flash(f"Delivery {ref} was saved with {len(lines)} item(s).")
                    st.rerun()
    past_section("delivery", "DELIVERY", "Delivery", items_df, log_df, OPTIONS, BY_LABEL, COST, UNIT)

# ══ PURCHASE ORDERS ══════════════════════════════════════════════════════════
elif page == "📋 Purchase Orders":
    page_title("Purchase Orders", "Release stock to departments")
    need_items()
    with st.container(border=True):
        c1, c2, c3 = st.columns(3)
        d = c1.date_input("Date", key="po_date")
        staff = c2.text_input("Prepared by", placeholder="Your name", key="po_staff")
        dept = c3.selectbox("Department", DEPT_OPTIONS, key="po_dept")
        typed = c3.text_input("Specify department", key="po_dept_other").strip() if dept == OTHERS else ""
    shown = typed or "Others" if dept == OTHERS else dept
    st.subheader("1. Items to release")
    entry_section("po", "Add to review list", OPTIONS, BY_LABEL)
    if state.get("po_cart"):
        st.subheader(f"2. Review ({len(state.po_cart)} items)")
        show_info(f"The whole PO goes to <b>{esc(shown)}</b>. To change this, change the Department above.")
        review_list("po", COST, UNIT)
        pend = state.get("po_pending")
        stock_warnings(state.po_cart, stock_by_item(items_df, log_df, skip_ref=pend["ref"] if pend else None), HAS_BEGIN)
        c1, c2 = st.columns([1, 2])
        if c1.button("Clear list", width="stretch"):
            state.po_cart = []
            state.pop("po_pending", None)
            st.rerun()
        if c2.button("Submit PO", type="primary", width="stretch"):
            if not staff.strip():
                st.error("Please type your name in Prepared by.")
            elif dept == OTHERS and not typed:
                st.error("Please specify the department.")
            else:
                lines, now = state.po_cart, now_ph()
                abbr = DEPT_ABBR.get(dept) or re.sub(r"[^A-Z0-9]", "", typed.upper())[:3] or "OTH"
                col, note = DEPT_COL.get(dept, "OTHERS"), DEPT_NOTE + typed if dept == OTHERS else ""
                ref = submit_new("po", f"PO-{d:%Y%m%d}-{abbr}-{now:%H%M%S}", lambda ts, ref: [
                    make_row(ts, d.isoformat(), f"{d:%b %Y}".upper(), x["item"], staff.strip(), "PO", ref, col, x["qty"], note) for x in lines])
                if ref:
                    state.po_cart = []
                    flash(f"PO {ref} was saved. {len(lines)} item(s) released to {shown}.")
                    st.rerun()
    past_section("po", "PO", "Purchase Order", items_df, log_df, OPTIONS, BY_LABEL, COST, UNIT)

# ══ STOCK ADJUSTMENT ═════════════════════════════════════════════════════════
elif page == "🔧 Stock Adjustment":
    page_title("Stock Adjustment", "Correct stock for overage, spoilage or damage")
    need_items()
    with st.container(border=True):
        c1, c2 = st.columns(2)
        d = c1.date_input("Date", key="adj_date")
        staff = c2.text_input("Adjusted by", placeholder="Your name", key="adj_staff")
    st.subheader("1. Add an adjustment")
    n = state.setdefault("adj_n", 0)
    with st.container(border=True):
        c1, c2, c3 = st.columns([3, 1.6, 1.2])
        label = c1.selectbox("Item (unit)", OPTIONS, index=None, placeholder="Select an item", key=f"adj_item_{n}")
        kind = c2.selectbox("Type", list(ADJ_COL), key="adj_type")
        qty = c3.number_input("Quantity", min_value=0.0, value=None, step=0.001, format="%0.3f", key=f"adj_qty_{n}")
        reason = st.text_input("Reason", placeholder="Example: expired, physical count difference", key=f"adj_reason_{n}")
        if st.button("Add to review list", type="primary", width="stretch"):
            if not label or not qty or not reason.strip():
                st.error("Please fill in the item, quantity and reason.")
            else:
                state["adj_cart"] = state.get("adj_cart", []) + [{"id": new_id(), "item": BY_LABEL[label], "type": kind, "qty": qty, "notes": reason.strip()}]
                state["adj_n"] += 1
                st.rerun()
    if state.get("adj_cart"):
        st.subheader(f"2. Review ({len(state.adj_cart)} items)")
        for it in state.adj_cart:
            left, right = st.columns([9, 1.3])
            with left:
                show_row(f'<b>{esc(it["item"])}</b> &nbsp;·&nbsp; {fmt_qty(it["qty"])} {esc(UNIT.get(it["item"], ""))} &nbsp;·&nbsp; {esc(it["type"])} &nbsp;·&nbsp; {esc(it["notes"])}')
            if right.button("Remove", key=f'adj_rm_{it["id"]}', width="stretch"):
                state.adj_cart = [x for x in state.adj_cart if x["id"] != it["id"]]
                st.rerun()
        c1, c2 = st.columns([1, 2])
        if c1.button("Clear list", width="stretch"):
            state.adj_cart = []
            state.pop("adj_pending", None)
            st.rerun()
        if c2.button("Submit Adjustments", type="primary", width="stretch"):
            if not staff.strip():
                st.error("Please type your name in Adjusted by.")
            else:
                lines, now = state.adj_cart, now_ph()
                ref = submit_new("adj", f"ADJ-{d:%Y%m%d}-{now:%H%M%S}", lambda ts, ref: [
                    make_row(ts, d.isoformat(), f"{d:%b %Y}".upper(), x["item"], staff.strip(), "ADJUSTMENT", ref, ADJ_COL[x["type"]], x["qty"], x["notes"]) for x in lines])
                if ref:
                    state.adj_cart = []
                    flash(f"Adjustment {ref} was saved with {len(lines)} item(s).")
                    st.rerun()
    past_section("adj", "ADJUSTMENT", "Adjustment", items_df, log_df, OPTIONS, BY_LABEL, COST, UNIT)

# ══ ITEM HISTORY ═════════════════════════════════════════════════════════════
elif page == "🔍 Item History":
    page_title("Item History", "All transactions of one item, or of one reference number")
    def show_table(df, by_item):
        out = []
        for _, r in df.iterrows():
            moves = ", ".join(f"{QTY_LABEL[c]} {fmt_qty(r[c])}" for c in QTY_COLS if r[c])
            out.append({"Date": r["DATE"], "Type": r["TXN_TYPE"].title() if r["TXN_TYPE"] != "PO" else "PO",
                        ("Reference" if by_item else "Item"): r["REF_NUMBER" if by_item else "ITEM"],
                        "Quantity": moves, "Staff": r["STAFF"], "Notes": r["NOTES"]})
        st.dataframe(pd.DataFrame(out), width="stretch", hide_index=True)

    tab1, tab2 = st.tabs(["By item", "By reference number"])
    with tab1:
        need_items()
        label = st.selectbox("Item", OPTIONS, index=None, placeholder="Select or type to search", key="hist_item")
        if label:
            item = BY_LABEL[label]
            h = log_df[log_df["ITEM"] == item]
            begin = float(items_df.loc[items_df["ITEM"] == item, "BEGINNING_STOCKS"].iloc[0])
            released = h[DEPT_COLS].sum().sum()
            end = begin + h[IN_COLS].sum().sum() - h[OUT_COLS].sum().sum()
            c = st.columns(6)
            for box, (name, v) in zip(c, [("Beginning", begin), ("Incoming", h["ADD_IN"].sum()), ("Released", released),
                                          ("Over", h["OVER"].sum()), ("Spoilage + damaged", h[["SPOILAGE", "DAMAGED_OUT"]].sum().sum()), ("Current stock", end)]):
                box.metric(name, fmt_qty(v))
            if h.empty:
                st.info("No transactions for this item yet.")
            else:
                show_table(h.sort_values(["DATE", "TIMESTAMP"], ascending=False), True)
    with tab2:
        q = st.text_input("Reference number", placeholder="Example: PO-20270105 or DEL-")
        if q.strip():
            found = log_df[log_df["REF_NUMBER"].str.contains(q.strip(), case=False, regex=False)]
            if found.empty:
                st.warning("No records found.")
            for ref in list(dict.fromkeys(found["REF_NUMBER"][::-1]))[:30]:
                st.markdown(f"**{ref}**")
                show_table(found[found["REF_NUMBER"] == ref], False)

# ══ ADDITIONAL ITEMS ═════════════════════════════════════════════════════════
elif page == "📦 Additional Items":
    page_title("Additional Items", "Add or edit items in the list")
    tab1, tab2, tab3 = st.tabs(["Add new item", "Edit or deactivate", "View all"])
    with tab1:
        with st.form("add_item", border=True):
            c1, c2 = st.columns(2)
            name = c1.text_input("Item name").strip()
            uom = c2.text_input("Unit of measure", placeholder="gram, ml, piece, bottle").strip()
            cost_in = c1.number_input("Unit cost (₱)", min_value=0.0, value=None, step=0.0001, format="%.4f")
            begin_in = c2.number_input("Beginning stock (optional)", min_value=0.0, value=None, step=0.01, format="%.2f")
            if st.form_submit_button("Add item", type="primary"):
                if not name or not uom or cost_in is None:
                    st.error("Name, unit and unit cost are required.")
                elif name.lower() in {x.lower() for x in items_df["ITEM"]}:
                    st.error("That item already exists.")
                else:
                    try:
                        google_call(lambda: get_ws(ITEMS_SHEET).append_rows(
                            [[name, cost_in, uom, "" if begin_in is None else begin_in, "YES"]], value_input_option="RAW"), writing=True)
                        refresh_data()
                        flash(f"{name} was added.")
                        st.rerun()
                    except SheetError as e:
                        refresh_data()
                        st.error(f"Not confirmed as saved. {e} Check View all before adding it again.")
    with tab2:
        sel = st.selectbox("Item", items_df["ITEM"].drop_duplicates().tolist(), index=None, placeholder="Select or type to search", key="edit_item")
        if sel:
            r = items_df[items_df["ITEM"] == sel].iloc[0]
            with st.form(f"edit_{sel}", border=True):
                c1, c2 = st.columns(2)
                e_cost = c1.number_input("Unit cost (₱)", min_value=0.0, value=float(r["UNIT COST"]), step=0.0001, format="%.4f")
                e_unit = c2.text_input("Unit of measure", value=r["UNIT OF MEASURE"]).strip()
                e_begin = c1.number_input("Beginning stock", value=float(r["BEGINNING_STOCKS"]) if r["HAS_BEGIN"] else None, step=0.01, format="%.2f")
                e_active = c2.selectbox("Active", ["YES", "NO"], index=0 if r["ACTIVE"] == "YES" else 1)
                if st.form_submit_button("Save changes", type="primary"):
                    try:
                        with shared()["lock"]:
                            values = google_call(lambda: read_values(ITEMS_SHEET))
                            hits = [i for i, x in enumerate(values, 1) if i > 1 and x and str(x[0]).strip() == sel]
                            if not hits:
                                raise SheetError("That item is no longer in the sheet.")
                            google_call(lambda: get_ws(ITEMS_SHEET).update(
                                [[e_cost, e_unit, "" if e_begin is None else e_begin, e_active]], f"B{hits[0]}:E{hits[0]}"), writing=True)
                        refresh_data()
                        flash(f"{sel} was updated.")
                        st.rerun()
                    except SheetError as e:
                        st.error(f"Not confirmed as saved. {e}")
    with tab3:
        everything = st.checkbox("Show inactive items")
        df = items_df if everything else active_df
        st.dataframe(pd.DataFrame({"Item": df["ITEM"], "Unit": df["UNIT OF MEASURE"], "Unit cost": df["UNIT COST"].map(unit_peso),
                                   "Beginning stock": [fmt_qty(b) if h else "" for b, h in zip(df["BEGINNING_STOCKS"], df["HAS_BEGIN"])],
                                   "Active": df["ACTIVE"]}), width="stretch", hide_index=True)
        st.caption(f"{len(df):,} items")

# ══ EXPORT ═══════════════════════════════════════════════════════════════════
elif page == "⬇️ Export to Excel":
    page_title("Export to Excel", "One tab per day, plus a SUMMARY tab")
    need_items()
    c1, c2 = st.columns(2)
    d1 = c1.date_input("From", value=today.replace(day=1), key="exp_from")
    d2 = c2.date_input("To", value=today, key="exp_to")
    if d1 > d2:
        st.error("The From date must be before the To date.")
        st.stop()
    if (d2 - d1).days > 61:
        st.error("Please choose two months or less.")
        st.stop()
    in_range = log_df[(log_df["DATE"] >= d1.isoformat()) & (log_df["DATE"] <= d2.isoformat())]
    show_info(f"<b>{len(in_range):,}</b> item entries from {d1:%b %d, %Y} to {d2:%b %d, %Y}")
    left_out = sorted(set(in_range["ITEM"]) - set(active_df["ITEM"]))
    if left_out:
        st.warning("These have transactions but are inactive or not in the item list, so they are NOT in the report: " + ", ".join(left_out))
    same = (d1.year, d1.month) == (d2.year, d2.month)
    if st.button("Generate Excel file", type="primary", width="stretch"):
        with st.spinner("Preparing the report…"):
            title = f"{d1:%B %Y}".upper() if same else f"{d1:%b %d, %Y} TO {d2:%b %d, %Y}".upper()
            label = f"{d1:%B_%Y}" if same else f"{d1:%b_%Y}_to_{d2:%b_%Y}"
            state["report"] = {"key": (d1, d2), "name": f"{label}_-_Servando_Main_Warehouse.xlsx",
                               "data": build_report(active_df, log_df, d1, d2, title, same), "at": now_ph()}
    rep = state.get("report")
    if rep and rep["key"] == (d1, d2):
        st.success(f'Report is ready. Generated {rep["at"]:%I:%M %p}.')
        st.download_button(f'Download {rep["name"]}', rep["data"], rep["name"], XLSX_MIME, width="stretch")

# ══ SETUP (password) ═════════════════════════════════════════════════════════
elif page == "⚙️ Setup":
    page_title("Setup", "Clear data for a new month")
    password = str(st.secrets.get("SETUP_PASSWORD", "") or st.secrets["gcp_service_account"].get("SETUP_PASSWORD", ""))
    if not password:
        st.info('Setup is locked because no password has been set. In Streamlit, open Settings, then Secrets, and add this as the first line: SETUP_PASSWORD = "your password"')
        st.stop()
    if not state.get("setup_ok"):
        with st.form("setup_login"):
            typed = st.text_input("Setup password", type="password")
            if st.form_submit_button("Open Setup", type="primary"):
                time.sleep(1)                       # slows down guessing
                if hmac.compare_digest(typed.encode(), password.encode()):
                    state["setup_ok"] = True
                    st.rerun()
                st.error("Wrong password.")
        st.stop()
    if st.button("Lock Setup"):
        state["setup_ok"] = False
        st.rerun()
    c = st.columns(3)
    c[0].metric("Items in list", f"{len(items_df):,}")
    c[1].metric("Active items", f"{len(active_df):,}")
    c[2].metric("Item entries in log", f"{len(log_df):,}")
    st.warning("Download the month's report in Export to Excel first. Clearing cannot be undone from this app.")

    def danger(title, text, word, tabs):
        with st.container(border=True):
            st.subheader(title)
            st.write(text)
            typed = st.text_input(f"Type {word} to confirm", key=f"word_{word}")
            if st.button(title, key=f"btn_{word}"):
                if typed.strip().upper() != word:
                    st.error("The confirmation does not match. Nothing was cleared.")
                    return
                try:
                    with st.spinner("Clearing…"), shared()["lock"]:
                        for t in tabs:
                            clear_tab(t)
                    state.pop(f"word_{word}", None)
                    flash(f"{title}: done.")
                    st.rerun()
                except SheetError as e:
                    st.error(f"Not finished. {e}")

    danger("Clear transactions", "For a new month. Removes all deliveries, POs and adjustments. The item list and beginning stocks stay.",
           "CLEAR TRANSACTIONS", [LOG_SHEET])
    danger("Clear item list", "Removes all items, costs and beginning stocks. Transactions stay.", "CLEAR ITEMS", [ITEMS_SHEET])
    danger("Full reset", "Removes everything: items, costs, beginning stocks and transactions.", "FULL RESET", [ITEMS_SHEET, LOG_SHEET])

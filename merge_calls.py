"""Merge Calls: paste the existing pending-call Excel (with its header row), upload the pending-call reports
of several franchises below it, and get ONE list with every Ticket No once.

For each Ticket No the first row is kept (pasted rows first, then the uploaded files); blanks are filled from
the other copies; the remarks of the other copies are added to the kept row as "Later update: ...", so no
remark is lost. Calls that appear only in the uploaded files are added at the end (can be switched off), and a
call that is already closed (green / closure date) in an uploaded file is noted on its row, not added.
Stand-alone add-on: reads only what is pasted / uploaded in its own tab."""
from __future__ import annotations

import csv
import io
import re
from datetime import datetime

import pandas as pd
from openpyxl import Workbook

import service_ops_engine_v3 as E
from pending_consolidation import _write
from pending_followup import TICKET_HEADERS, _ticket
import pending_paste as PP

NOTE = "Later update: "
# pasted header (normalised) -> field name used by pending_paste.read_reports
HEADER_FIELD = {
    "frcode": "FrCode", "franchisecode": "FrCode",
    "franchisename": "Franchise", "frname": "Franchise", "franchise": "Franchise",
    "customername": "Customer", "calltype": "Call Type", "product": "Product",
    "machinestatus": "Machine Status", "daysold": "Days Old", "age": "Days Old",
    "pendingreason": "Pending Reason", "esclationlevel": "Escalation", "escalationlevel": "Escalation",
    "spare": "Part Code", "sparedesc": "Part", "status": "Status", "ase": "ASE",
    "remarks": "Remarks", "remark": "Remarks", "etc": "ETC", "segment": "Segment",
}


# Extra header names the franchise sheets may use for the same thing (their layout can differ from the pasted one;
# the OUTPUT always keeps the pasted layout). Added on top of pending_paste.FIELDS for this tab only.
EXTRA_ALIASES = {
    "Customer": ["customer", "custname", "name"],
    "Days Old": ["dayold", "days", "ageing", "agedays", "pendingdays"],
    "Pending Reason": ["reason", "pendingreasons", "reasonforpending"],
    "Remarks": ["comment", "comments", "franchiseremarks", "remarksbyfranchise", "latestremarks", "update"],
    "Part": ["sparedesc", "sparedescription", "partdescription"],
    "Part Code": ["sparecode", "partno", "spare"],
    "ETC": ["etcdate", "expectedclosuredate"],
}


def read_reports(files) -> tuple:
    """pending_paste.read_reports with the wider header names above, restored afterwards so the other tab
    behaves exactly as before."""
    saved = {k: list(v) for k, v in PP.FIELDS.items()}
    try:
        for field, extra in EXTRA_ALIASES.items():
            PP.FIELDS[field] = PP.FIELDS.get(field, []) + [a for a in extra if a not in PP.FIELDS.get(field, [])]
        return PP.read_reports(files)
    finally:
        PP.FIELDS.clear()
        PP.FIELDS.update(saved)


# ---------------------------------------------------------------- reading the pasted Excel
def parse_pasted(text: str) -> tuple:
    """Pasted Excel cells are tab-separated. Returns (headers, rows) from the row that holds 'Ticket No'."""
    rows = [r for r in csv.reader(io.StringIO(text.strip("\r\n")), delimiter="\t") if any(c.strip() for c in r)]
    for i, r in enumerate(rows[:15]):
        if any(E.norm(c) in TICKET_HEADERS for c in r):
            headers = [c.strip() for c in r]
            while headers and not headers[-1]:                # empty trailing header cells
                headers.pop()
            body = [(r2 + [""] * len(headers))[:len(headers)] for r2 in rows[i + 1:]]
            return headers, body
    raise ValueError("No 'Ticket No' column was found. Copy the table together with its header row.")


# ---------------------------------------------------------------- merging
def _add_remark(base: str, extra: str) -> str:
    """Append a remark to the kept row's remark unless that text is already there."""
    extra = (extra or "").strip()
    if not extra or E.norm(extra) in E.norm(base or ""):
        return base or ""
    return f"{base} | {NOTE}{extra}" if base else f"{NOTE}{extra}"


def merge(headers, pasted_rows, calls: dict, add_new: bool = True) -> dict:
    """pasted_rows: list of cell lists in `headers` order. calls: {ticket: record} from read_reports."""
    norm_heads = [E.norm(h) for h in headers]
    tcol = next(i for i, h in enumerate(norm_heads) if h in TICKET_HEADERS)
    rcol = next((i for i, h in enumerate(norm_heads) if HEADER_FIELD.get(h) == "Remarks"), None)
    field_of = {i: HEADER_FIELD.get(h) for i, h in enumerate(norm_heads)}

    kept, order, removed = {}, [], []
    for row in pasted_rows:                                   # 1) duplicates inside the pasted sheet
        t = _ticket(row[tcol])
        if not t:
            continue
        if t not in kept:
            kept[t] = list(row)
            order.append(t)
            continue
        cur = kept[t]
        remark = row[rcol].strip() if rcol is not None else ""
        removed.append((t, row[next((i for i, f in field_of.items() if f == "Franchise"), 0)], remark, "Pasted sheet"))
        for i, v in enumerate(row):                           # fill blanks from the repeat
            if i != rcol and i != tcol and not str(cur[i]).strip() and str(v).strip():
                cur[i] = v
        if rcol is not None:
            cur[rcol] = _add_remark(cur[rcol], remark)

    updated = closed = added = 0
    for t, rec in calls.items():                              # 2) uploaded franchise reports
        remark = (rec.get("Remarks") or "").strip()
        is_closed = bool(rec.get("green") or rec.get("Closed On"))
        if t in kept:
            cur, before = kept[t], list(kept[t])
            for i, f in field_of.items():                     # fill blanks only, never overwrite
                if f and i != rcol and f != "Remarks" and not str(cur[i]).strip():
                    v = rec.get("Franchise") or rec["file"] if f == "Franchise" else rec.get(f, "")
                    if v:
                        cur[i] = v
            if rcol is not None:
                cur[rcol] = _add_remark(cur[rcol], remark)
                if is_closed:
                    cur[rcol] = _add_remark(cur[rcol], "closed in uploaded report")
            removed.append((t, rec.get("Franchise") or rec["file"], remark, "Uploaded file"))
            updated += cur != before
            closed += is_closed
        elif add_new and not is_closed:
            row = [""] * len(headers)
            for i, f in field_of.items():
                if f == "Franchise":
                    row[i] = rec.get("Franchise") or rec["file"]
                elif f:
                    row[i] = rec.get(f, "")
            row[tcol] = t
            kept[t] = row
            order.append(t)
            added += 1
    return {"headers": headers, "rows": [kept[t] for t in order], "removed": removed,
            "updated": updated, "closed": closed, "added": added, "tcol": tcol}


# ---------------------------------------------------------------- age filter
AGE_CHOICES = ["All calls", "3 days and above", "5 days and above", "7 days and above", "10 days and above",
               "15 days and above", "30 days and above", "Custom..."]


def _days(v):
    """Number of days from a cell like '7', '7.0' or '7 days'; None when there is no number."""
    m = re.search(r"\d+(?:\.\d+)?", str(v or ""))
    return float(m.group()) if m else None


def filter_by_age(headers, rows, min_days: int, keep_unknown: bool = True) -> tuple:
    """Keep rows whose Days Old >= min_days. Returns (rows, number_without_a_days_value)."""
    dcol = next((i for i, h in enumerate(headers) if HEADER_FIELD.get(E.norm(h)) == "Days Old"), None)
    if dcol is None or min_days <= 0:
        return rows, 0
    out, unknown = [], 0
    for r in rows:
        d = _days(r[dcol])
        if d is None:
            unknown += 1
            if keep_unknown:
                out.append(r)
        elif d >= min_days:
            out.append(r)
    return out, unknown


# ---------------------------------------------------------------- output
def to_tsv(headers, rows, header: bool = True) -> str:
    clean = lambda v: str(v).replace("\t", " ").replace("\r", " ").replace("\n", " ")
    lines = (["\t".join(headers)] if header else []) + ["\t".join(clean(v) for v in r) for r in rows]
    return "\n".join(lines)


def to_excel(headers, rows, removed) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Unique Tickets"
    _write(ws, headers, rows, [max(10, min(40, len(h) + 8)) for h in headers])
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"
    for c in range(1, len(headers) + 1):                      # ticket numbers stay text
        if E.norm(headers[c - 1]) in TICKET_HEADERS:
            for r in range(2, ws.max_row + 1):
                ws.cell(r, c).number_format = "@"
    ws2 = wb.create_sheet("Removed Duplicates")
    _write(ws2, ["Ticket No", "Franchise Name", "Remark on the removed row", "Found in"],
           [list(x) for x in removed], [14, 30, 70, 16])
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ---------------------------------------------------------------- tab
def render_merge_calls(st) -> None:
    st.markdown("**1. Paste your existing Excel** (select the table with its header row in Excel, copy, paste here)")
    text = st.text_area("Existing Excel", height=220, key="dedupe_text", label_visibility="collapsed",
                        placeholder="Paste here (Ctrl+V). The first row must be the headers, including Ticket No.")
    st.markdown("**2. Upload the pending calls of the franchises** (select all files together, with their remarks)")
    files = st.file_uploader("Franchise pending reports", type=["xlsx", "xlsm", "xls", "csv"],
                             accept_multiple_files=True, key="dedupe_files", label_visibility="collapsed")
    if not text.strip() and not files:
        return
    if not text.strip():
        st.info("Paste the existing Excel above to continue.")
        return
    try:
        headers, rows = parse_pasted(text)
    except Exception as exc:
        st.error(str(exc))
        return
    calls = {}
    if files:
        calls, problems = read_reports([(f.name, f.getvalue()) for f in files])
        for message in problems:
            st.warning(message)
    st.caption("The result always keeps the column layout of the pasted Excel, whatever layout the franchise "
               "files use: their data is matched into your columns by header name.")
    unmatched = [h for h in headers if E.norm(h) not in HEADER_FIELD and E.norm(h) not in TICKET_HEADERS]
    if unmatched and files:
        st.caption("Pasted columns that cannot be filled from the franchise files (kept as pasted): "
                   + ", ".join(unmatched))
    add_new = st.checkbox("Also add calls that are only in the uploaded files", value=True, key="dedupe_add")
    res = merge(headers, rows, calls, add_new)
    n_in, n_out = len([r for r in rows if _ticket(r[res["tcol"]])]), len(res["rows"])
    a, b, c, d = st.columns(4)
    a.metric("Rows pasted", n_in)
    b.metric("Duplicates merged", len(res["removed"]))
    c.metric("Calls added from files", res["added"])
    d.metric("Unique calls now", n_out)
    if res["closed"]:
        st.caption(f"{res['closed']} call(s) are closed in the uploaded reports: noted in their remarks.")
    if not files:
        st.caption("No franchise reports uploaded yet: only duplicates inside the pasted Excel were removed.")
    # ---- age filter (applies to the table, the copy box and the Excel download)
    has_days = any(HEADER_FIELD.get(E.norm(h)) == "Days Old" for h in headers)
    min_days, keep_unknown, out_rows = 0, True, res["rows"]
    if has_days:
        f1, f2 = st.columns([2, 3])
        choice = f1.selectbox("Select calls by age", AGE_CHOICES, key="dedupe_age")
        if choice == "Custom...":
            min_days = int(f1.number_input("Days and above", min_value=1, value=7, step=1, key="dedupe_age_n"))
        elif choice != "All calls":
            min_days = int(choice.split()[0])
        if min_days:
            keep_unknown = f2.checkbox("Keep calls that have no Days Old value", value=True, key="dedupe_age_unk")
            out_rows, unknown = filter_by_age(headers, res["rows"], min_days, keep_unknown)
            st.caption(f"Showing {len(out_rows)} of {n_out} calls that are {min_days} days old or more"
                       + (f" ({unknown} without a Days Old value)." if unknown else "."))
    else:
        st.caption("Age selection is not available: the pasted Excel has no 'Days Old' column.")
    st.dataframe(pd.DataFrame(out_rows, columns=headers), hide_index=True, use_container_width=True)
    if res["removed"]:
        with st.expander(f"Removed duplicate rows ({len(res['removed'])})"):
            st.dataframe(pd.DataFrame(res["removed"], columns=["Ticket No", "Franchise Name",
                                                              "Remark on the removed row", "Found in"]),
                         hide_index=True, use_container_width=True)
    header = st.checkbox("Include the header row", value=True, key="dedupe_header")
    st.markdown("**Copy and paste into Excel** (copy icon at the top right of the box, then paste into cell A1)")
    st.code(to_tsv(headers, out_rows, header), language=None)
    st.download_button("↓  Download Excel", data=to_excel(headers, out_rows, res["removed"]),
                       file_name=f"unique_calls_{datetime.now():%Y-%m-%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="dedupe_download")

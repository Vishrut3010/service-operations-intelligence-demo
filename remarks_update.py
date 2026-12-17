"""Remarks Update: paste the existing pending-call Excel (with its header row), upload the franchises' remark
sheets (their layout may be completely different), pick a day factor (calls older than N days) and get the
pasted sheet back in ITS OWN column layout, ready to copy and paste into Excel.

- Existing remarks are kept; a franchise's new remark is added after them with " | ".
- A last column "Problem Category" says where the call is stuck (spare part, customer, technician ...),
  worked out from the newest remark (else the older remarks, else the Pending Reason column).
- Calls are matched by Ticket No. Calls that exist only in the franchise files are not added.
- A call that is green in a franchise file (ticket or remarks cell, any shade of green) or has a closure
  date there is closed: it is removed from the result altogether.
Stand-alone add-on: reads only what is pasted / uploaded in its own tab."""
from __future__ import annotations

import csv
import html
import io
import re
from datetime import datetime

import pandas as pd

import service_ops_engine_v3 as E
from pending_consolidation import _write
from pending_followup import TICKET_HEADERS, _bounds, _find_header, _ticket
from promise_check import read_reports          # reads franchise sheets whatever their column names / layout

SEP = " | "
BAND_WHITE, BAND_BLUE = "FFFFFF", "DDEBF7"        # alternate row colours (white / light blue)
CATEGORY_HEADER = "Problem Category"
NO_REMARK, NO_CLEAR = "No remark / not updated", "Other / unclear"

REMARK_HEADERS = {"remarks", "remark", "comment", "comments", "franchiseremarks", "remarksbyfranchise",
                  "latestremarks"}
DAYS_HEADERS = {"daysold", "dayold", "age", "days", "ageing", "agedays", "pendingdays"}
REASON_HEADERS = {"pendingreason", "pendingreasons", "reason", "reasonforpending"}

# Checked top to bottom: the first category whose words appear in the remark wins. Editable on screen.
# Whole words / phrases, ignoring capitals.
DEFAULT_CATEGORIES = {
    "Cancellation / closure verification": "cancel, cancelled, canceled, cancellation, cx, mail cancel, cancel mail, "
                                           "soft close, soft closure, soft closed, negative response, nr, closure pending",
    "Spare part pending": "spare, spares, part, parts, indent, po, order placed, ordered, material, in transit, "
                          "dispatched, part pending, spare pending, awaiting part, part not available, "
                          "spare not available, not in stock",
    "Installation site not ready": "civil, electrical, electrician, plumbing, plumber, carpenter, power point, "
                                   "water line, water connection, drainage, site not ready, chimney, drilling, "
                                   "modular, kitchen not ready, wiring, mcb, tiles, wall",
    "Approval / payment / quotation": "approval, approve, quotation, quote, estimate, payment, paid, charges, "
                                      "amount, invoice, foc, authorization, authorisation, pending approval",
    "Customer not available / reschedule": "customer not responding, not responding, not picking, not reachable, "
                                           "no response, switched off, customer busy, busy, reschedule, "
                                           "rescheduled, postponed, next week, out of station, house locked, "
                                           "not at home, not ready, will inform, asked to call later, call later, "
                                           "customer request, customer asked, not available",
    "Technician / visit pending": "technician, tech, ase, engineer, visit, visiting, will visit, assigned, "
                                  "not assigned, allocate, allocation, schedule, scheduled, on field, on the way, "
                                  "reached, attend, attending",
    "Dealer / documents": "dealer, invoice copy, bill copy, serial number, serial no, document, documents, "
                          "warranty card, purchase proof",
    "Technical / repeat / escalation": "repeat, again, not working, same issue, replacement, replace, defect, "
                                       "rework, technical team, escalated, escalation, head office, hq, ho",
}


# ---------------------------------------------------------------- green calls in the franchise files
def _is_green(cell) -> bool:
    """Any shade of green fill (dark, light, theme green), not yellow / blue / grey / white."""
    fill = cell.fill
    if fill is None or fill.fill_type != "solid":
        return False
    c = fill.fgColor
    if c.type == "rgb" and isinstance(c.rgb, str) and len(c.rgb) >= 6:
        try:
            r, g, b = (int(c.rgb[-6:][i:i + 2], 16) for i in (0, 2, 4))
        except ValueError:
            return False
        return g >= 120 and g > r + 25 and g > b + 25
    if c.type == "theme":
        return c.theme == 9                                   # Office "accent 6" green
    if c.type == "indexed":
        return c.indexed in (11, 17)
    return False


def green_tickets(name: str, raw: bytes) -> set:
    """Tickets whose ticket cell or remarks cell is green in an .xlsx/.xlsm franchise file. (.xls and .csv carry
    no colours: there a closed call is recognised only by its closure date.)"""
    if name.lower().rsplit(".", 1)[-1] not in ("xlsx", "xlsm"):
        return set()
    from openpyxl import load_workbook
    found = set()
    wb = load_workbook(io.BytesIO(raw), data_only=True)
    for ws in wb.worksheets:
        header = _find_header(ws)
        if not header:
            continue
        row0, tcol = header
        _, _, end = _bounds(ws, row0, tcol)
        rcol = next((c.column for c in ws[row0] if E.norm(c.value) in REMARK_HEADERS), None)
        for r in range(row0 + 1, end + 1):
            ticket = _ticket(ws.cell(r, tcol).value)
            if ticket and (_is_green(ws.cell(r, tcol)) or (rcol and _is_green(ws.cell(r, rcol)))):
                found.add(ticket)
    return found


def load_franchise_files(files) -> tuple:
    """files = ((name, bytes), ...). Returns ({ticket: record}, [problems]) with the green flag set for every
    green call."""
    calls, problems = read_reports(list(files))
    for name, raw in files:
        try:
            for t in green_tickets(name, raw):
                if t in calls:
                    calls[t]["green"] = True
        except Exception as exc:
            problems.append(f"{name}: colours could not be read ({type(exc).__name__}).")
    return calls, problems


try:                                           # keep the parsed files between clicks (the tab reruns on every click)
    import streamlit as _streamlit
    load_cached = _streamlit.cache_data(show_spinner=False, max_entries=2, ttl=3600)(load_franchise_files)
except Exception:
    load_cached = load_franchise_files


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


def _col(headers, names):
    return next((i for i, h in enumerate(headers) if E.norm(h) in names), None)


# ---------------------------------------------------------------- remarks and categories
def add_remark(existing: str, new: str) -> str:
    """Keep the existing remark and put the new one after '|' (skipped when that text is already there)."""
    existing, new = (existing or "").strip(), (new or "").strip()
    if not new or E.norm(new) in E.norm(existing):
        return existing
    return f"{existing}{SEP}{new}" if existing else new


def _patterns(categories: dict) -> dict:
    out = {}
    for label, text in categories.items():
        words = sorted({w.strip().lower() for w in str(text).split(",") if w.strip()}, key=len, reverse=True)
        if words:
            out[label] = re.compile(r"(?<![a-z0-9])(" + "|".join(re.escape(w) for w in words) + r")(?![a-z0-9])")
    return out


def _match(text: str, pats: dict):
    text = re.sub(r"\s+", " ", str(text or "").lower()).strip()
    if text:
        for label, p in pats.items():
            if p.search(text):
                return label
    return None


def categorize(new_remark: str, old_remark: str, reason: str, pats: dict) -> str:
    """Newest remark first, then the older remarks, then the Pending Reason column."""
    newest = (new_remark or "").strip() or (old_remark or "").split("|")[-1]
    for text in (newest, old_remark, reason):
        hit = _match(text, pats)
        if hit:
            return hit
    return NO_REMARK if not any((x or "").strip() for x in (new_remark, old_remark, reason)) else NO_CLEAR


# ---------------------------------------------------------------- the update
def update(headers, rows, calls: dict, categories: dict) -> dict:
    """rows keep the pasted column layout. calls = {ticket: record} from read_reports (any franchise layout)."""
    tcol = _col(headers, TICKET_HEADERS)
    rcol, dcol, scol = _col(headers, REMARK_HEADERS), _col(headers, DAYS_HEADERS), _col(headers, REASON_HEADERS)
    pats = _patterns(categories)
    out_headers = list(headers)
    added_remarks_col = rcol is None
    if added_remarks_col:                                    # pasted sheet had no remarks column
        out_headers.append("Remarks")
        rcol = len(out_headers) - 1
    ccol = _col(out_headers, {E.norm(CATEGORY_HEADER)})
    if ccol is None:
        out_headers.append(CATEGORY_HEADER)
        ccol = len(out_headers) - 1
    out, removed, touched, matched, pasted = [], [], 0, 0, 0
    for row in rows:
        r = list(row) + [""] * (len(out_headers) - len(row))
        t = _ticket(r[tcol])
        rec = calls.get(t) if t else None
        old = r[rcol] if rcol < len(row) else ""
        new = (rec.get("Remarks") or "").strip() if rec else ""
        pasted += bool(t)
        if rec:
            matched += 1
            if rec.get("green") or rec.get("Closed On"):          # closed in the franchise file: leave it out
                removed.append((t, rec.get("Franchise") or rec.get("file") or ""))
                continue
        merged = add_remark(old, new)
        touched += merged != (old or "").strip()
        r[rcol] = merged
        r[ccol] = categorize(new, old, r[scol] if scol is not None else "", pats)
        out.append(r)
    return {"headers": out_headers, "rows": out, "tcol": tcol, "dcol": dcol, "ccol": ccol, "removed": removed,
            "pasted": pasted, "matched": matched, "updated": touched, "added_remarks_col": added_remarks_col}


# ---------------------------------------------------------------- day factor
def _days(v):
    m = re.search(r"\d+(?:\.\d+)?", str(v or ""))
    return float(m.group()) if m else None


def older_than(rows, dcol, days: int, keep_unknown: bool = True) -> tuple:
    """Keep rows whose Days Old is greater than `days`. Returns (rows, number_without_a_number)."""
    if dcol is None or days <= 0:
        return rows, 0
    keep, unknown = [], 0
    for r in rows:
        d = _days(r[dcol])
        if d is None:
            unknown += 1
            if keep_unknown:
                keep.append(r)
        elif d > days:
            keep.append(r)
    return keep, unknown


# ---------------------------------------------------------------- output
def to_tsv(headers, rows, header: bool = True) -> str:
    clean = lambda v: str(v).replace("\t", " ").replace("\r", " ").replace("\n", " ")
    lines = (["\t".join(headers)] if header else []) + ["\t".join(clean(v) for v in r) for r in rows]
    return "\n".join(lines)


def to_html_table(headers, rows, header: bool = True) -> str:
    """Table with alternate white / light blue rows as inline styles. Selected and copied from the browser it
    pastes into Excel with the colours."""
    cell = "border:1px solid #BFBFBF;padding:3px 6px;font-family:Calibri,Arial,sans-serif;font-size:13px;" \
           "vertical-align:top;text-align:left;"
    clean = lambda v: html.escape(str(v).replace("\r", " ").replace("\n", " "))
    parts = ['<table id="t" style="border-collapse:collapse;">']
    if header:
        parts.append("<tr>" + "".join(
            f'<th style="{cell}background-color:#000000;color:#FFFFFF;font-weight:bold;" bgcolor="#000000">'
            f"{clean(h)}</th>" for h in headers) + "</tr>")
    for i, r in enumerate(rows):
        color = "#" + (BAND_WHITE if i % 2 == 0 else BAND_BLUE)
        parts.append("<tr>" + "".join(
            f'<td style="{cell}background-color:{color};" bgcolor="{color}">{clean(v)}</td>' for v in r) + "</tr>")
    parts.append("</table>")
    return "".join(parts)


def copy_widget(headers, rows, header: bool = True) -> str:
    """Page for st.components.v1.html: the banded table plus a button that copies it as a formatted table."""
    return ('<button id="b" style="padding:6px 14px;font-size:14px;cursor:pointer;margin-bottom:8px;">'
            'Copy table with colours</button> <span id="m" style="font-family:Arial;font-size:13px;"></span>'
            '<div style="max-height:430px;overflow:auto;">' + to_html_table(headers, rows, header) + "</div>"
            '<script>document.getElementById("b").onclick=function(){var t=document.getElementById("t"),'
            'r=document.createRange(),s=window.getSelection(),ok=false;r.selectNode(t);s.removeAllRanges();'
            's.addRange(r);try{ok=document.execCommand("copy");}catch(e){}s.removeAllRanges();'
            'document.getElementById("m").textContent=ok?"Copied. Paste into Excel (Ctrl+V).":'
            '"Copy did not work here: select the table and press Ctrl+C.";};</script>')


def to_excel(headers, rows, tcol) -> bytes:
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Calls"
    _write(ws, headers, rows, [max(10, min(60, len(h) + 8)) for h in headers])
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"
    from openpyxl.styles import PatternFill
    blue = PatternFill("solid", fgColor=BAND_BLUE)
    for r in range(2, ws.max_row + 1):                        # white / light blue rows, tickets stay text
        ws.cell(r, tcol + 1).number_format = "@"
        if r % 2 == 1:                                        # 1st data row white, 2nd blue, ...
            for c in range(1, len(headers) + 1):
                ws.cell(r, c).fill = blue
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ---------------------------------------------------------------- tab
def render_remarks_update(st) -> None:
    st.markdown("**1. Paste your existing Excel** (select the table with its header row in Excel, copy, paste here)")
    text = st.text_area("Existing Excel", height=200, key="rem_text", label_visibility="collapsed",
                        placeholder="Paste here (Ctrl+V). The first row must be the headers, including Ticket No.")
    st.markdown("**2. Upload the franchise remarks** (select all files together; their layout can be different)")
    files = st.file_uploader("Franchise remarks", type=["xlsx", "xlsm", "xls", "csv"], accept_multiple_files=True,
                             key="rem_files", label_visibility="collapsed")
    if not text.strip():
        if files:
            st.info("Paste the existing Excel above to continue.")
        return
    try:
        headers, rows = parse_pasted(text)
    except Exception as exc:
        st.error(str(exc))
        return
    calls = {}
    if files:
        calls, problems = load_cached(tuple((f.name, f.getvalue()) for f in files))
        for message in problems:
            st.warning(message)
    else:
        st.info("No franchise remarks uploaded yet: the sheet is shown with its Problem Category only.")

    with st.expander("How the Problem Category is chosen (change the words if needed)", expanded=False):
        categories = {label: st.text_input(label, words, key=f"rem_cat_{E.norm(label)}")
                      for label, words in DEFAULT_CATEGORIES.items()}
        st.caption("The newest remark is checked first (the franchise's new remark, else the last part after “|”), "
                   "then the older remarks, then the Pending Reason column. The first category in this list whose "
                   "words appear wins.")
    res = update(headers, rows, calls, categories)
    out_headers, out_rows, dcol = res["headers"], res["rows"], res["dcol"]
    n_all = len([r for r in out_rows if _ticket(r[res["tcol"]])])             # calls left after green ones are removed

    # ---- day factor (table, copy box and Excel all follow it)
    shown = out_rows
    if dcol is not None:
        c1, c2 = st.columns([2, 3])
        days = int(c1.number_input("Show calls older than (days)", min_value=0, max_value=365, value=4, step=1,
                                   key="rem_days", help="Greater than: selecting 5 shows calls that are 6 days old and above. "
                                                        "0 shows every call."))
        keep_unknown = c2.checkbox("Keep calls that have no Days Old value", value=True, key="rem_unknown")
        shown, unknown = older_than(out_rows, dcol, days, keep_unknown)
        if days:
            st.caption(f"Showing {len(shown):,} of {n_all:,} calls that are {days + 1} days old and above "
                       f"(more than {days} days)"
                       + (f" ({unknown} without a Days Old value)." if unknown else "."))
    else:
        st.caption("Day selection is not available: the pasted Excel has no 'Days Old' column.")

    a, b, c, d, e = st.columns(5)
    a.metric("Calls in pasted sheet", res["pasted"])
    b.metric("Found in franchise files", res["matched"])
    c.metric("Green (removed)", len(res["removed"]))
    d.metric("Remarks updated", res["updated"])
    e.metric("Calls shown", len(shown))
    if res["removed"]:
        with st.expander(f"Removed because they are green / closed in the franchise files ({len(res['removed'])})"):
            st.dataframe(pd.DataFrame(res["removed"], columns=["Ticket No", "Franchise"]), hide_index=True,
                         use_container_width=True)
    if files and res["matched"] == 0:
        st.warning("None of the pasted Ticket Nos were found in the uploaded files. Check that the files are the "
                   "right ones.")
    if res["added_remarks_col"]:
        st.caption("The pasted Excel had no Remarks column, so a Remarks column was added at the end.")
    st.caption("The result keeps the column layout of the pasted Excel. Existing remarks are kept; new remarks come "
               "after “|”. The last column is the Problem Category. Calls that are green in the franchise files are removed.")

    df = pd.DataFrame(shown, columns=out_headers)
    if not df.empty:
        counts = df[CATEGORY_HEADER].value_counts().rename_axis(CATEGORY_HEADER).reset_index(name="Calls")
        st.dataframe(counts, hide_index=True, use_container_width=True)
        options = sorted(counts[CATEGORY_HEADER], key=str.casefold)
        chosen = st.multiselect("Select problem categories (leave empty for all)", options, key="rem_cats")
        if chosen:
            shown = [r for r in shown if r[res["ccol"]] in chosen]
            df = pd.DataFrame(shown, columns=out_headers)
    if not shown:
        st.info("No calls for this selection.")
        return
    st.dataframe(df, hide_index=True, use_container_width=True)
    header = st.checkbox("Include the header row", value=True, key="rem_header")
    import streamlit.components.v1 as components
    st.markdown("**Copy with colours** (click the button, then paste into cell A1 of Excel: alternate white and "
                "light blue rows)")
    components.html(copy_widget(out_headers, shown, header), height=520, scrolling=False)
    with st.expander("Plain text version (no colours)"):
        st.caption("Copy icon at the top right of the box, then paste into cell A1.")
        st.code(to_tsv(out_headers, shown, header), language=None)
    st.download_button("↓  Download Excel", data=to_excel(out_headers, shown, res["tcol"]),
                       file_name=f"remarks_update_{datetime.now():%Y-%m-%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="rem_download")

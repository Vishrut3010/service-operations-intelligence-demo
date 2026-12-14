"""7+ Days Paste: upload the franchise pending reports and get every call that is N days old or more (default 7)
in one fixed 17-column layout, ready to copy and paste straight into another Excel (tab-separated), or to
download as Excel. Stand-alone add-on: reads only the files uploaded in its own tab."""
from __future__ import annotations

import io
from datetime import datetime

import pandas as pd
from openpyxl import Workbook, load_workbook

import service_ops_engine_v3 as E
from pending_consolidation import GREEN, _text, _write, franchise_from_name
from pending_followup import TICKET_HEADERS, _bounds, _find_header, _ticket

COLUMNS = ["FrCode", "Franchise Name", "Ticket No", "Customer Name", "Call Type", "Product", "Machine Status",
           "DAYS OLD", "Pending Reason", "ESCLATION LEVEL", "Spare", "SpareDesc", "Status", "ASE", "remarks",
           "ETC", "Segment"]
WIDTHS = [10, 30, 14, 26, 12, 9, 14, 9, 24, 14, 18, 22, 12, 28, 30, 10, 10]

# source field -> header names it can appear under (normalised, first match wins)
FIELDS = {
    "FrCode": ["frcode", "franchisecode"],
    "Franchise": ["franchisename", "frname", "franchise"],
    "Customer": ["customername"],
    "Call Type": ["calltype"],
    "Product": ["product"],
    "Machine Status": ["machinestatus"],
    "Days Old": ["daysold", "age"],
    "Pending Reason": ["pendingreason"],
    "Escalation": ["esclationlevel", "escalationlevel"],
    "Remarks": ["remarks", "remark"],
    "Part": ["partname", "part", "column1"],
    "Part Code": ["partcode", "column2"],
    "Indent No": ["indentno", "orderno", "column3"],
    "Indent Date": ["indentdate", "orderdate", "column4"],
    "Status": ["status", "callstatus"],
    "ASE": ["serviceexecutivename", "ase", "technicianname"],
    "ETC": ["etc"],
    "Segment": ["segment"],
    "Closed On": ["dateofclsorue", "dateofclosure", "closuredate"],
}


def _tables(name: str, raw: bytes):
    """Yields (headers {normalised name: column index}, rows) for every sheet that has a Ticket No header.
    Each row is (values list, green flag). .xlsx/.xlsm keep their cell colours; .xls and .csv have no colour
    information here, so a closed call there is recognised only by its closure date."""
    ext = name.lower().rsplit(".", 1)[-1]
    if ext in ("xlsx", "xlsm"):
        wb = load_workbook(io.BytesIO(raw), data_only=True)
        for ws in wb.worksheets:
            header = _find_header(ws)
            if not header:
                continue
            row0, tcol = header
            _, _, end = _bounds(ws, row0, tcol)
            heads = {E.norm(c.value): c.column - 1 for c in ws[row0] if c.value is not None}
            rows = []
            for r in range(row0 + 1, end + 1):
                values = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
                rows.append((values, str(ws.cell(r, tcol).fill.fgColor.rgb).endswith(GREEN)))
            yield heads, rows
        return
    if ext == "csv":
        frames = {}
        for enc in ("utf-8-sig", "utf-16", "cp1252"):
            try:
                frames["csv"] = pd.read_csv(io.BytesIO(raw), header=None, sep=None, engine="python",
                                            dtype=object, encoding=enc)
                break
            except Exception:
                continue
    else:                                           # .xls
        try:
            frames = pd.read_excel(io.BytesIO(raw), sheet_name=None, header=None, dtype=object, engine="calamine")
        except Exception:
            frames = pd.read_excel(io.BytesIO(raw), sheet_name=None, header=None, dtype=object)
    for df in frames.values():
        df = df.astype(object).where(df.notna(), None)
        for i in range(min(len(df), 15)):
            if any(E.norm(v) in TICKET_HEADERS for v in df.iloc[i].tolist()):
                heads = {E.norm(v): c for c, v in enumerate(df.iloc[i].tolist()) if v is not None}
                yield heads, [(df.iloc[r].tolist(), False) for r in range(i + 1, len(df))]
                break


def read_reports(files) -> tuple:
    """files = [(name, bytes)]. Returns ({ticket: record}, [problems]). A ticket that appears on several
    sheets is merged: a field left empty on one sheet is taken from another."""
    calls, problems = {}, []
    for name, raw in files:
        found = 0
        try:
            for heads, rows in _tables(name, raw):
                tcol = next(heads[k] for k in TICKET_HEADERS if k in heads)
                for values, green in rows:
                    ticket = _ticket(values[tcol] if tcol < len(values) else None)
                    if not ticket:
                        continue
                    found += 1
                    rec = calls.setdefault(ticket, {"Ticket No": ticket, "file": franchise_from_name(name), "green": False})
                    rec["green"] |= green
                    for field, keys in FIELDS.items():
                        if rec.get(field):
                            continue
                        for k in keys:
                            if k in heads and heads[k] < len(values):
                                rec[field] = _text(values[heads[k]])
                                break
        except Exception as exc:
            problems.append(f"{name}: could not be read ({type(exc).__name__}).")
            continue
        if not found:
            problems.append(f"{name}: no 'Ticket No' column with calls was found.")
    return calls, problems


def build_rows(calls: dict, min_days: int = 7) -> tuple:
    """Returns (rows in COLUMNS order, number of closed calls left out)."""
    rows, closed = [], 0
    for rec in calls.values():
        age = pd.to_numeric(rec.get("Days Old"), errors="coerce")
        if pd.isna(age) or age < min_days:
            continue
        if rec["green"] or rec.get("Closed On"):          # green or closure date filled: no longer pending
            closed += 1
            continue
        if rec.get("Pending Reason"):
            reason, extra = rec["Pending Reason"], [rec.get("Remarks")]
        else:
            reason, extra = rec.get("Remarks", ""), []
        remarks = " ".join(x for x in extra + [rec.get("Indent No"), rec.get("Indent Date")] if x)
        rows.append([rec.get("FrCode", ""), rec.get("Franchise") or rec["file"], rec["Ticket No"],
                     rec.get("Customer", ""), rec.get("Call Type", ""), rec.get("Product", ""),
                     rec.get("Machine Status", ""), int(age), reason, rec.get("Escalation", ""),
                     rec.get("Part Code", ""), rec.get("Part", ""), rec.get("Status", ""), rec.get("ASE", ""),
                     remarks, rec.get("ETC", ""), rec.get("Segment", "")])
    rows.sort(key=lambda r: (str(r[1]).casefold(), -r[7], r[2]))
    return rows, closed


def to_tsv(rows, header: bool = True) -> str:
    """Tab-separated text: pastes cell-by-cell into Excel."""
    clean = lambda v: str(v).replace("\t", " ").replace("\r", " ").replace("\n", " ")
    lines = (["\t".join(COLUMNS)] if header else []) + ["\t".join(clean(v) for v in r) for r in rows]
    return "\n".join(lines)


def to_excel(rows) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "7+ Days Calls"
    _write(ws, COLUMNS, rows, WIDTHS)
    ws.auto_filter.ref = ws.dimensions
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def render_paste_format(st) -> None:
    files = st.file_uploader("Franchise pending reports (select all together)", type=["xlsx", "xlsm", "xls", "csv"],
                             accept_multiple_files=True, key="paste_files")
    if not files:
        return
    calls, problems = read_reports([(f.name, f.getvalue()) for f in files])
    for message in problems:
        st.warning(message)
    if not calls:
        return
    min_days = int(st.number_input("Show calls this many days old or more", min_value=1, max_value=365, value=7,
                                   step=1, key="paste_min_days"))
    rows, closed = build_rows(calls, min_days)
    if closed:
        st.caption(f"{closed} call(s) left out because they are already closed (green or closure date filled).")
    if not rows:
        st.info(f"No pending calls aged {min_days} days or more were found.")
        return
    options = sorted({r[1] for r in rows}, key=str.casefold)
    chosen = st.multiselect("Select franchises (leave empty for all)", options, key="paste_franchises")
    if chosen:
        rows = [r for r in rows if r[1] in chosen]
    st.caption(f"{len(rows):,} calls aged {min_days}+ days.")
    st.dataframe(pd.DataFrame(rows, columns=COLUMNS), hide_index=True, use_container_width=True)
    header = st.checkbox("Include the header row", value=True, key="paste_header")
    st.markdown("**Copy and paste into Excel** (use the copy icon at the top right of the box, then paste into cell A1)")
    st.code(to_tsv(rows, header), language=None)
    st.download_button("↓  Download Excel", data=to_excel(rows),
                       file_name=f"calls_{min_days}_plus_days_{datetime.now():%Y-%m-%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="paste_download")

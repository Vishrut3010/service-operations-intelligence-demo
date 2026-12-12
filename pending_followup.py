"""Pending Follow-up: upload an old pending-call sheet (with reasons) and get the SAME workbook back with the
calls that are no longer pending filled green. Read-only add-on: the new list is the Pending Calls report
already uploaded at the top of the app."""
from __future__ import annotations

import io
import os
from collections import Counter

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

import service_ops_engine_v3 as E

GREEN = "00B050"
TRACK_SHEET = "Green Track"
TRACK_HEADERS = ["Pending report", "Calls >2 days", "Green (total)", "Still pending", "Newly green", "Back to pending"]
TICKET_HEADERS = {"ticketno", "ticketnumber", "ticket"}
FRANCHISE_HEADERS = {"franchisename", "frname"}   # name columns only, never codes


def _ticket(value) -> str:
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return E.clean_text(value).upper()


def _franchise_map(report) -> dict:
    """{ticket: normalised franchise} for every row of one report."""
    df = report.get("df", pd.DataFrame())
    tcol, fcol = E.get_ticket_col(df), E.find_col(df, ["Franchise Name", "FrName"])
    if not tcol:
        return {}
    names = df[fcol] if fcol else [""] * len(df)
    return {_ticket(t): E.norm(f) for t, f in zip(df[tcol], names) if _ticket(t)}


def franchise_options(base_analysis) -> list:
    """Franchises from every uploaded report, so one with nothing pending now can still be picked."""
    found = {}
    for report in base_analysis["reports"]:
        df = report.get("df", pd.DataFrame())
        col = E.find_col(df, ["Franchise Name", "FrName"])
        for value in (df[col] if col else []):
            name = E.clean_text(value)
            if name and name.lower() not in {"nan", "none"}:
                found.setdefault(E.norm(name), name)
    return sorted(found.values(), key=str.casefold)


def _find_header(ws):
    for row in ws.iter_rows(max_row=min(ws.max_row, 15)):
        for cell in row:
            if E.norm(cell.value) in TICKET_HEADERS:
                return cell.row, cell.column
    return None


def _bounds(ws, header_row, ticket_col):
    """(first column, last column, last row) of the table that holds the Ticket No header."""
    for name in ws.tables:
        table = ws.tables[name]
        start, end = table.ref.split(":")
        first, last = ws[start], ws[end]
        if first.row == header_row and first.column <= ticket_col <= last.column:
            return first.column, last.column, last.row
    cols = [c.column for c in ws[header_row] if E.clean_text(c.value)]
    return min(cols), max(cols), ws.max_row


def _update_track(wb, label: str, total: int, green: int, pending: int, newly: int, back: int) -> list:
    """Adds this run to the 'Green Track' sheet kept inside the workbook (so the history travels with the file
    from one follow-up to the next). Re-uploading with the same pending report replaces that run instead of
    adding a second one. Returns the full history as a list of dicts."""
    ws = wb[TRACK_SHEET] if TRACK_SHEET in wb.sheetnames else wb.create_sheet(TRACK_SHEET)
    rows = [list(r) for r in ws.iter_rows(min_row=2, values_only=True) if r and r[0] not in (None, "")]
    same = [r for r in rows if str(r[0]) == label]
    if same:                                   # same report uploaded again: keep what that run already found
        newly, back = newly + int(same[-1][4] or 0), back + int(same[-1][5] or 0)
    rows = [r for r in rows if str(r[0]) != label]
    rows.append([label, total, green, pending, newly, back])
    ws.delete_rows(1, ws.max_row + 1)
    ws.append(TRACK_HEADERS)
    for r in rows:
        ws.append(r)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="000000")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for letter, width in zip("ABCDEF", (24, 14, 14, 14, 14, 16)):
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = "A2"
    return [dict(zip(TRACK_HEADERS, r)) for r in rows]


def mark_workbook(raw: bytes, filename: str, base_analysis, franchise: str) -> dict:
    reports = base_analysis["reports"]
    current = base_analysis["current_pending_report"]
    now = _franchise_map(current)
    if not now:
        raise ValueError("No ticket numbers were found in the Pending Calls report uploaded at the top.")
    _, _, stats = E.active_pending_data(current, reports)
    cancelled = {_ticket(t) for t in stats.get("cancellation_request_ids", set())}
    soft = {_ticket(t) for t in E.soft_closure_ticket_ids_as_of(reports, pd.Timestamp(current["snapshot_dt"]))}

    keep_vba = filename.lower().endswith(".xlsm")
    wb = load_workbook(io.BytesIO(raw), keep_vba=keep_vba, rich_text=True)
    values = load_workbook(io.BytesIO(raw), data_only=True)      # only to read formula-based cells
    target = E.norm(franchise)
    green, pending, owners, sheets = {}, set(), Counter(), []
    was_green = set()                      # counted calls that were already green in the uploaded sheet
    solid = PatternFill("solid", fgColor=GREEN)

    # Website counts cover >2 days calls only: the "Aged >2 Days" sheet, else rows with Days Old > 2.
    aged_sheets = {n for n in wb.sheetnames if "aged" in n.lower() and "2" in n}
    seen = has_days = False

    for ws in wb.worksheets:
        header = _find_header(values[ws.title])
        if not header:
            continue
        header_row, tcol = header
        vs = values[ws.title]
        first, last, end_row = _bounds(ws, header_row, tcol)
        fcol = next((c.column for c in vs[header_row] if E.norm(c.value) in FRANCHISE_HEADERS), None)
        sheets.append(ws.title)
        acol = next((c.column for c in vs[header_row] if E.norm(c.value) == "daysold"), None)
        has_days = has_days or acol is not None
        for r in range(header_row + 1, end_row + 1):
            ticket = _ticket(vs.cell(r, tcol).value)
            if not ticket or ticket in TICKET_HEADERS:
                continue
            if fcol and E.norm(vs.cell(r, fcol).value) != target:
                continue
            if ticket in now:
                owners[(ticket, now[ticket])] = 1
            reason = ("Cancellation / soft-closure verification" if ticket in cancelled else
                      "Soft-closed" if ticket in soft else
                      "Not in pending report" if ticket not in now else None)
            seen = True
            age = pd.to_numeric(vs.cell(r, acol).value, errors="coerce") if acol else None
            counted = ws.title in aged_sheets if aged_sheets else (acol is None or age > 2)
            cells = [ws.cell(r, c) for c in range(first, last + 1)]
            if counted and str(cells[0].fill.fgColor.rgb).endswith(GREEN):
                was_green.add(ticket)
            if reason:
                if counted:
                    green[ticket] = reason
                for cell in cells:
                    cell.fill = solid
            else:
                if counted:
                    pending.add(ticket)
                # A call that was green earlier but is pending again loses the green.
                for cell in cells:
                    if str(cell.fill.fgColor.rgb).endswith(GREEN):
                        cell.fill = PatternFill()

    if not sheets:
        raise ValueError("No 'Ticket No' column was found in this sheet.")
    if not seen:
        raise ValueError(f"No calls for {franchise} were found in this sheet.")
    newly, back = set(green) - was_green, was_green - set(green)
    label = f"{pd.Timestamp(current['snapshot_dt']):%d %b %Y, %I:%M %p}"
    history = _update_track(wb, label, len(green) + len(pending), len(green), len(pending), len(newly), len(back))
    out = io.BytesIO()
    wb.save(out)
    elsewhere = sum(1 for _, f in owners if f and f != target)
    return {"data": out.getvalue(), "green": green, "history": history, "was_green": len(was_green),
            "newly": len(newly), "back": len(back), "pending": len(pending), "sheets": sheets, "has_days": bool(aged_sheets) or has_days,
            "wrong_franchise": bool(owners) and elsewhere > len(owners) / 2,
            "none_now": target not in set(now.values())}


def render_pending_followup(st, base_analysis) -> None:
    current = base_analysis["current_pending_report"]
    st.caption(f"Comparing with: {current.get('filename', '')} · "
               f"{pd.Timestamp(current['snapshot_dt']):%d %b %Y, %I:%M %p}")
    options = franchise_options(base_analysis)
    if not options:
        st.warning("No franchise names were found in the uploaded reports.")
        return
    franchise = st.selectbox("Select franchise", options, key="followup_franchise")
    old = st.file_uploader("Old pending-call sheet with reasons (.xlsx)", type=["xlsx", "xlsm"],
                           key=f"followup_file_{E.norm(franchise)}")
    if old is None:
        return
    try:
        res = mark_workbook(old.getvalue(), old.name, base_analysis, franchise)
    except Exception as exc:
        st.error(f"Could not mark {old.name}: {exc}")
        return

    if res["wrong_franchise"]:
        st.error(f"Most calls in this sheet belong to another franchise, not {franchise}. "
                 "Check the franchise selection and the file.")
        return
    if res["none_now"]:
        st.warning(f"The new report has no calls at all for {franchise}. It may be the wrong file.")
        if not st.checkbox("The report is correct, continue", key=f"followup_ok_{E.norm(franchise)}"):
            return

    a, b, c, d = st.columns(4)
    a.metric("Calls >2 days in old sheet", len(res["green"]) + res["pending"])
    b.metric("Marked green", len(res["green"]), delta=res["newly"] - res["back"] if res["was_green"] or res["newly"] else None)
    c.metric("Still pending", res["pending"])
    d.metric("Newly green this time", res["newly"])
    if res["back"]:
        st.caption(f"{res['back']} call(s) that were green earlier are pending again and lost their green.")
    hist = pd.DataFrame(res["history"])
    if len(hist) > 1:
        st.markdown("**Green track**")
        st.line_chart(hist.set_index("Pending report")[["Green (total)", "Still pending"]])
    shown = hist.copy()
    change = shown["Green (total)"].astype(float).diff()          # green now minus green at the previous follow-up
    shown.insert(3, "Green change vs previous", [("start" if pd.isna(v) else f"{int(v):+d}") for v in change])
    st.dataframe(shown, hide_index=True, use_container_width=True)
    if len(hist) == 1:
        st.caption("This is the first entry in the track, so every green call counts as newly green. "
                   "From the next follow-up, “Green change vs previous” shows the increase.")
    st.caption("This history is saved inside the downloaded sheet (tab “Green Track”): upload that file next time "
               "and the track continues.")
    if not res["has_days"]:
        st.warning("No 'Aged >2 Days' sheet or 'Days Old' column was found, so all calls are counted.")
    if res["green"]:
        st.dataframe(pd.DataFrame(list(res["green"].items()), columns=["Ticket No", "Why green"]),
                     hide_index=True, use_container_width=True)
    stem, ext = os.path.splitext(old.name)
    mime = ("application/vnd.ms-excel.sheet.macroEnabled.12" if ext.lower() == ".xlsm"
            else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.download_button("↓  Download marked sheet", data=res["data"], file_name=f"{stem}_followup{ext}",
                       mime=mime, key="followup_download")

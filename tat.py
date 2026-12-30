"""TAT (turnaround time): Call Book Date to Soft Closure Date for closed Installation / Service calls,
franchise-wise and executive-wise. Read-only add-on.

Closing time comes from the Soft Closure report (its Call Book Date has no time). The booking time comes from the
Calls Registered, Pending Calls or CSS report; a call with no booking time there is left out (no time is assumed)."""
from __future__ import annotations

import io
from typing import Any, Dict

import pandas as pd

import service_ops_engine_v3 as E
from css_links import KINDS, STILL_OPEN
from service_ops_engine_v3 import _write

STANDARD = {"Installation": 24, "Service": 48}                  # company standard, hours
HOUR_SLOTS = {"Installation": [("Within 12 hours", 12), ("12 to 24 hours", 24), ("More than 24 hours", None)],
              "Service": [("Within 24 hours", 24), ("24 to 48 hours", 48), ("More than 48 hours", None)]}
DETAIL = ["Ticket No", "Customer Name", "Call Type", "Franchise", "Executive", "Technician", "Product", "Model",
          "Booked On", "Booking Time From", "Closed On", "TAT", "Slot",
          "Within Standard"]
WIDTHS = [16, 28, 13, 34, 24, 24, 10, 28, 21, 20, 21, 10, 20, 16]


def booking_times(analysis: Dict[str, Any]) -> Dict[str, tuple]:
    """Ticket -> (booking date and time, report it came from). Calls Registered first, then Pending, then CSS."""
    sources = [(label, r.get("df")) for kind, label in (("calls_registered", "Calls Registered"),
                                                        ("pending_calls", "Pending Calls"))
               for r in analysis.get("reports") or [] if r.get("report_type") == kind]
    sources.append(("CSS report", (analysis.get("csat_report") or {}).get("df")))
    found: Dict[str, tuple] = {}
    for label, df in sources:
        if df is None or df.empty:
            continue
        tk, cb = E.get_ticket_col(df), E.find_col(df, ["Call Book Date"])
        if not tk or not cb:
            continue
        when = E._valid_datetime_series(df[cb])
        timed = when.notna() & (when != when.dt.normalize())        # a date without a time does not help
        for ticket, value in zip(df.loc[timed, tk].map(E.clean_text), when[timed]):
            found.setdefault(ticket, (value, label))
    return found


def tat_calls(analysis: Dict[str, Any]) -> Dict[str, Any]:
    out: Dict[str, Any] = {"frame": None, "message": ""}
    done, _ = E._bot_soft_closure_rows(analysis, all_days=True)
    if done is None or done.empty:
        out["message"] = "Upload a Soft Closure report at the top: it gives the booking and closing time."
        return out
    col = lambda names: E.find_col(done, names)
    sc, cb = col(["Soft Closure Date", "Soft Closed Date", "SoftClosureDate"]), col(["Call Book Date"])
    tk, ct, fr = E.get_ticket_col(done), col(["Call Type", "CallType"]), col(E.FRANCHISE_ALIASES)
    missing = [n for n, c in (("Call Book Date", cb), ("Soft Closure Date", sc), ("Ticket No", tk),
                              ("Call Type", ct), ("Franchise Name", fr)) if c is None]
    if missing:
        out["message"] = "The Soft Closure report has no " + ", ".join(missing) + " column, so TAT cannot be worked out."
        return out
    kinds = {E.norm(k): v for k, v in KINDS.items()}
    keep = done[ct].map(lambda v: E.norm(v) in kinds)
    st_col = col(["Status", "Call Status"])
    if st_col:
        keep &= ~done[st_col].map(lambda v: any(m in E.norm(v) for m in STILL_OPEN))
    keep &= ~E.excluded_executive_mask(done)
    done = done.loc[keep]
    booked, closed = E._valid_datetime_series(done[cb]), E._valid_datetime_series(done[sc])
    known = booking_times(analysis)
    tickets = done[tk].map(E.clean_text)
    source = pd.Series([known[t][1] if t in known else "" for t in tickets], index=done.index)
    booked = pd.to_datetime(pd.Series([known[t][0] if t in known else pd.NaT for t in tickets], index=done.index))
    tat = (closed - booked).dt.total_seconds() / 3600
    no_time = closed[(source == "") & closed.notna()]               # left out: no booking time in any report
    ok = tat.notna() & (tat >= 0)                                   # closed before booked = wrong entry
    skipped = int(((source != "") & ~ok).sum())
    done, booked, closed, tat, source = done.loc[ok], booked.loc[ok], closed.loc[ok], tat.loc[ok], source.loc[ok]
    if done.empty:
        out["message"] = "No booking time found for the closed calls. Upload the Calls Registered report too."
        return out

    def pick(names):
        c = E.find_col(done, names)
        return done[c].map(E.clean_text).to_numpy() if c else [""] * len(done)

    frame = pd.DataFrame({
        "Ticket No": done[tk].map(E.clean_text).to_numpy(), "Customer Name": pick(["Customer Name"]),
        "Call Type": done[ct].map(lambda v: kinds[E.norm(v)]).to_numpy(),
        "Franchise": done[fr].map(lambda v: E.clean_text(v) or "Unspecified").to_numpy(),
        "Technician": pick(["Technician Name"]), "Product": pick(["Product"]), "Model": pick(["Model"]),
        "Booked On": booked.to_numpy(), "Booking Time From": source.to_numpy(), "Closed On": closed.to_numpy(), "TAT": tat.astype(float).round(1).to_numpy(),
    })
    from css_feedback import executives
    frame["Executive"] = executives(analysis, pick(E.EXEC_ALIASES), frame["Franchise"])

    def slot(kind, value):
        return next(n for n, top in HOUR_SLOTS[kind] if top is None or value <= top)

    raw = tat.to_numpy()
    frame["Slot"] = [slot(k, v) for k, v in zip(frame["Call Type"], raw)]
    frame["Within Standard"] = ["Yes" if v <= STANDARD[k] else "No" for k, v in zip(frame["Call Type"], raw)]
    out.update(frame=frame, skipped=skipped, no_time=no_time, latest=closed.max().normalize(),
               today=pd.Timestamp(analysis.get("analysis_date") or closed.max()).normalize())
    return out


def tat_table(frame: pd.DataFrame, kind: str, by: str) -> pd.DataFrame:
    """One row per franchise / executive for one call type, plus a Total row."""
    part = frame[frame["Call Type"] == kind]
    slots = [n for n, _ in HOUR_SLOTS[kind]]
    avg = "Average TAT (hours)"

    def row(name, g):
        r: Dict[str, Any] = {by: name, "Closed calls": len(g)}
        r.update({s: int((g["Slot"] == s).sum()) for s in slots})
        r["% within standard"] = round(100 * (g["Within Standard"] == "Yes").mean(), 1)
        r[avg] = round(float(g["TAT"].mean()), 1)
        r["Standard"] = "🔴 Above" if g["TAT"].mean() > STANDARD[kind] else "✅ Within"
        return r

    if part.empty:
        return pd.DataFrame()
    out = pd.DataFrame([row(n, g) for n, g in part.groupby(by)])
    out = out.sort_values(avg, ascending=False, kind="stable").reset_index(drop=True)
    out.loc[len(out)] = row("Total", part)
    return out


def _shown(frame: pd.DataFrame) -> pd.DataFrame:
    s = frame.sort_values(["Call Type", "Franchise", "TAT"], ascending=[True, True, False]).copy()
    for c in ("Booked On", "Closed On"):
        s[c] = pd.to_datetime(s[c]).dt.strftime("%d.%m.%Y %I:%M %p")
    return s[DETAIL].rename(columns={"TAT": "TAT (hours)"})


def to_excel(frame: pd.DataFrame) -> bytes:
    """Averages (franchise-wise and executive-wise) plus every call in `frame`."""
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill
    wb = Workbook()
    wb.remove(wb.active)
    for kind in KINDS.values():
        for by in ("Franchise", "Executive"):
            table = tat_table(frame, kind, by)
            if table.empty:
                continue
            table["Standard"] = table["Standard"].str.split(" ").str[-1]
            ws = wb.create_sheet(f"{kind} - {by}")
            _write(ws, list(table.columns), table.values.tolist(), [34] + [20] * (len(table.columns) - 1), True)
            for r, state in enumerate(table["Standard"], start=2):
                if state == "Above":
                    ws.cell(r, len(table.columns)).fill = PatternFill("solid", fgColor="F4B6B6")
    shown = _shown(frame)
    ws = wb.create_sheet("Calls")
    _write(ws, list(shown.columns), shown.values.tolist(), WIDTHS)
    ws.auto_filter.ref = ws.dimensions
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def render_tat(st, base_analysis) -> None:
    res = tat_calls(base_analysis)
    if res["frame"] is None:
        st.info(res["message"])
        return
    from css_feedback import clicked
    frame, today, latest = res["frame"], res["today"], res["latest"]
    day = frame["Closed On"].dt.normalize()
    month = frame[(day >= latest.replace(day=1)) & (day <= latest)]
    todays, last = frame[day == today], frame[day == latest]
    lost = res["no_time"].dt.normalize()
    left_out = int(((lost >= latest.replace(day=1)) & (lost <= latest)).sum())
    text = (f"Month to date: {len(month):,} closed calls have a booking time; {left_out:,} without one are left out. "
            "Upload Calls Registered too for the most complete booking times.")
    (st.warning if left_out > len(month) * 0.05 else st.caption)(text)
    if res["skipped"]:
        st.caption(f"{res['skipped']} call(s) closed before their booking time are left out.")

    def averages(label, part):
        cols = st.columns(len(KINDS))
        for c, kind in zip(cols, KINDS.values()):
            g = part[part["Call Type"] == kind]
            c.metric(f"{label} · {kind} avg TAT", f"{g['TAT'].mean():.1f} hours" if len(g) else "No calls",
                     help=f"{len(g)} closed calls. Company standard: {STANDARD[kind]} hours.")

    if todays.empty:
        st.info(f"No calls closed today ({today:%d %b %Y}) in this report. Latest date: {latest:%d %b %Y}.")
    else:
        averages(f"Today {today:%d %b}", todays)
    if todays.empty or latest != today:
        averages(f"Latest date {latest:%d %b}", last)
    picked, label = (todays, today) if not todays.empty else (last, latest)
    st.download_button(f"↓  Download closed calls of {label:%d %b %Y} with TAT (Excel)", data=to_excel(picked),
                       file_name=f"tat_closed_calls_{label:%Y-%m-%d}.xlsx", key="tat_day_download",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    kind = st.radio("Call type", list(KINDS.values()), horizontal=True, key="tat_kind")   # Installation first
    period = st.radio("Period", ["Month to date", f"{label:%d %b %Y}"], horizontal=True, key="tat_period")
    whole = period == "Month to date"
    data = month if whole else picked

    def show(rows, key):
        """Franchise table for `rows`; a clicked number lists its calls."""
        table = tat_table(rows, kind, "Franchise")
        if table.empty:
            st.info(f"No closed {kind.lower()} calls in this period.")
            return
        st.caption("Click any number to see the calls behind it.")
        cell = clicked(st, table, f"{key}_{kind}_{whole}", "Franchise")
        if cell and cell[0] < len(table):
            row, column = cell
            part = rows[rows["Call Type"] == kind]
            if row != len(table) - 1:
                part = part[part["Franchise"] == table.iloc[row]["Franchise"]]
            if column in [n for n, _ in HOUR_SLOTS[kind]]:
                part = part[part["Slot"] == column]
            st.markdown(f"**{table.iloc[row]['Franchise']} · {column} ({len(part)})**")
            st.dataframe(_shown(part), hide_index=True, use_container_width=True)

    franchise_tab, executive_tab = st.tabs(["Franchise-wise", "Executive-wise"])
    with franchise_tab:
        show(data, "tat_table")
    with executive_tab:                                             # one executive's own franchises only
        name = st.selectbox("Select executive", sorted(frame["Executive"].unique(), key=str.casefold), key="tat_exec")
        show(data[data["Executive"] == name], f"tat_exec_{name}")
    st.download_button("↓  Download month-to-date TAT (Excel)", data=to_excel(month),
                       file_name=f"tat_month_{latest:%Y-%m}.xlsx", key="tat_month_download",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

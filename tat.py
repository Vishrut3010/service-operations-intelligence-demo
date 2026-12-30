"""TAT (turnaround time): Call Book Date to Soft Closure Date for closed Installation / Service calls,
franchise-wise and executive-wise. Uses the Soft Closure report uploaded at the top. Read-only add-on."""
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
DAY_SLOTS = [("Same day", 0), ("Next day", 1), ("Later", None)]   # when the report has dates without time
DETAIL = ["Ticket No", "Customer Name", "Call Type", "Franchise", "Executive", "Technician", "Product", "Model",
          "Booked On", "Closed On", "TAT", "Slot", "Within Standard"]
WIDTHS = [16, 28, 13, 34, 24, 24, 10, 28, 21, 21, 10, 20, 16]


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
    has_time = lambda s: bool(((s.dt.hour + s.dt.minute) > 0).any())
    hours = has_time(booked) and has_time(closed)
    if hours:
        tat = (closed - booked).dt.total_seconds() / 3600
    else:
        tat = (closed.dt.normalize() - booked.dt.normalize()).dt.days
    ok = tat.notna() & (tat >= 0)                                   # closed before booked = wrong entry
    skipped = int((~ok).sum())
    done, booked, closed, tat = done.loc[ok], booked.loc[ok], closed.loc[ok], tat.loc[ok]
    if done.empty:
        out["message"] = "No closed Installation or Service calls with readable booking and closing dates."
        return out

    def pick(names):
        c = E.find_col(done, names)
        return done[c].map(E.clean_text).to_numpy() if c else [""] * len(done)

    frame = pd.DataFrame({
        "Ticket No": done[tk].map(E.clean_text).to_numpy(), "Customer Name": pick(["Customer Name"]),
        "Call Type": done[ct].map(lambda v: kinds[E.norm(v)]).to_numpy(),
        "Franchise": done[fr].map(lambda v: E.clean_text(v) or "Unspecified").to_numpy(),
        "Technician": pick(["Technician Name"]), "Product": pick(["Product"]), "Model": pick(["Model"]),
        "Booked On": booked.to_numpy(), "Closed On": closed.to_numpy(), "TAT": tat.astype(float).round(1).to_numpy(),
    })
    from css_feedback import executives
    frame["Executive"] = executives(analysis, pick(E.EXEC_ALIASES), frame["Franchise"])

    def slot(kind, value):
        return next(n for n, top in (HOUR_SLOTS[kind] if hours else DAY_SLOTS) if top is None or value <= top)

    raw = tat.to_numpy()
    frame["Slot"] = [slot(k, v) for k, v in zip(frame["Call Type"], raw)]
    frame["Within Standard"] = ["Yes" if v <= STANDARD[k] else "No" for k, v in zip(frame["Call Type"], raw)] if hours else ""
    out.update(frame=frame, hours=hours, skipped=skipped, latest=closed.max().normalize(),
               today=pd.Timestamp(analysis.get("analysis_date") or closed.max()).normalize())
    return out


def tat_table(frame: pd.DataFrame, kind: str, by: str, hours: bool) -> pd.DataFrame:
    """One row per franchise / executive for one call type, plus a Total row."""
    part = frame[frame["Call Type"] == kind]
    slots = [n for n, _ in (HOUR_SLOTS[kind] if hours else DAY_SLOTS)]
    avg = "Average TAT (hours)" if hours else "Average TAT (days)"

    def row(name, g):
        r: Dict[str, Any] = {by: name, "Closed calls": len(g)}
        r.update({s: int((g["Slot"] == s).sum()) for s in slots})
        if hours:
            r["% within standard"] = round(100 * (g["Within Standard"] == "Yes").mean(), 1)
        r[avg] = round(float(g["TAT"].mean()), 1)
        if hours:
            r["Standard"] = "🔴 Above" if g["TAT"].mean() > STANDARD[kind] else "✅ Within"
        return r

    if part.empty:
        return pd.DataFrame()
    out = pd.DataFrame([row(n, g) for n, g in part.groupby(by)])
    out = out.sort_values(avg, ascending=False, kind="stable").reset_index(drop=True)
    out.loc[len(out)] = row("Total", part)
    return out


def _shown(frame: pd.DataFrame, hours: bool) -> pd.DataFrame:
    s = frame.sort_values(["Call Type", "Franchise", "TAT"], ascending=[True, True, False]).copy()
    for c in ("Booked On", "Closed On"):
        s[c] = pd.to_datetime(s[c]).dt.strftime("%d.%m.%Y %I:%M %p" if hours else "%d.%m.%Y")
    return s[DETAIL].rename(columns={"TAT": "TAT (hours)" if hours else "TAT (days)"})


def to_excel(frame: pd.DataFrame, hours: bool) -> bytes:
    """Averages (franchise-wise and executive-wise) plus every call in `frame`."""
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill
    wb = Workbook()
    wb.remove(wb.active)
    for kind in KINDS.values():
        for by in ("Franchise", "Executive"):
            table = tat_table(frame, kind, by, hours)
            if table.empty:
                continue
            if hours:
                table["Standard"] = table["Standard"].str.split(" ").str[-1]
            ws = wb.create_sheet(f"{kind} - {by}")
            _write(ws, list(table.columns), table.values.tolist(), [34] + [20] * (len(table.columns) - 1), True)
            if hours:
                for r, state in enumerate(table["Standard"], start=2):
                    if state == "Above":
                        ws.cell(r, len(table.columns)).fill = PatternFill("solid", fgColor="F4B6B6")
    shown = _shown(frame, hours)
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
    frame, hours, today, latest = res["frame"], res["hours"], res["today"], res["latest"]
    unit = "hours" if hours else "days"
    if not hours:
        st.warning("The booking or closing column has only dates (no time), so hours cannot be calculated. "
                   "Showing Same day / Next day / Later.")
    if res["skipped"]:
        st.caption(f"{res['skipped']} call(s) with a missing date or closed before booking are left out.")
    day = frame["Closed On"].dt.normalize()
    month = frame[(day >= latest.replace(day=1)) & (day <= latest)]
    todays, last = frame[day == today], frame[day == latest]

    def averages(label, part):
        cols = st.columns(len(KINDS))
        for c, kind in zip(cols, KINDS.values()):
            g = part[part["Call Type"] == kind]
            c.metric(f"{label} · {kind} avg TAT", f"{g['TAT'].mean():.1f} {unit}" if len(g) else "No calls",
                     help=f"{len(g)} closed calls. Company standard: {STANDARD[kind]} hours.")

    if todays.empty:
        st.info(f"No calls closed today ({today:%d %b %Y}) in this report. Latest date: {latest:%d %b %Y}.")
    else:
        averages(f"Today {today:%d %b}", todays)
    if todays.empty or latest != today:
        averages(f"Latest date {latest:%d %b}", last)
    picked, label = (todays, today) if not todays.empty else (last, latest)
    st.download_button(f"↓  Download closed calls of {label:%d %b %Y} with TAT (Excel)", data=to_excel(picked, hours),
                       file_name=f"tat_closed_calls_{label:%Y-%m-%d}.xlsx", key="tat_day_download",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    kind = st.radio("Call type", list(KINDS.values()), horizontal=True, key="tat_kind")   # Installation first
    by = st.radio("View by", ["Franchise", "Executive"], horizontal=True, key="tat_by")
    period = st.radio("Period", ["Month to date", f"{label:%d %b %Y}"], horizontal=True, key="tat_period")
    data = month if period == "Month to date" else picked
    table = tat_table(data, kind, by, hours)
    if table.empty:
        st.info(f"No closed {kind.lower()} calls in this period.")
    else:
        st.caption("Click any number to see the calls behind it.")
        cell = clicked(st, table, f"tat_table_{kind}_{by}_{period == 'Month to date'}", by)
        if cell and cell[0] < len(table):
            row, column = cell
            part = data[data["Call Type"] == kind]
            if row != len(table) - 1:
                part = part[part[by] == table.iloc[row][by]]
            if column in set(part["Slot"]) or column in [n for n, _ in HOUR_SLOTS[kind] + DAY_SLOTS]:
                part = part[part["Slot"] == column]
            st.markdown(f"**{table.iloc[row][by]} · {column} ({len(part)})**")
            st.dataframe(_shown(part, hours), hide_index=True, use_container_width=True)
    st.download_button("↓  Download month-to-date TAT (Excel)", data=to_excel(month, hours),
                       file_name=f"tat_month_{latest:%Y-%m}.xlsx", key="tat_month_download",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

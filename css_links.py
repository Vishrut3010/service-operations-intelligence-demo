"""CSS Feedback Links: customers whose call was closed 0, 1 or 2 days ago (the feedback link is still live),
franchise-wise, split into Installation and Service calls. Uses the Soft Closure report already uploaded at the
top of the app; when a Customer Satisfaction (CSS) report is uploaded too, customers who already gave feedback
are marked so the franchise can chase only the rest. Read-only add-on."""
from __future__ import annotations

import io
from datetime import datetime
from typing import Any, Dict

import pandas as pd

import service_ops_engine_v3 as E
from service_ops_engine_v3 import _write

AGES = {0: "Today", 1: "1 day", 2: "2 days"}
KINDS = {"INSTALLATION CALL": "Installation", "SERVICE CALL": "Service"}
STILL_OPEN = ("negativeresponse", "cancel", "assigned", "reallocation")     # soft-closure rows that are not real closures
COLUMNS = ["Franchise", "Customer Name", "Ticket No", "Call Type", "Product", "Model", "Closed On", "Days Since Closure",
           "Technician", "Dealer", "Feedback"]
WIDTHS = [36, 28, 14, 14, 9, 28, 21, 10, 24, 30, 12]


def css_calls(analysis: Dict[str, Any], month: bool = False) -> Dict[str, Any]:
    """Closed Installation / Service calls aged 0-2 days at the analysis date, one row per ticket.
    month=True: every closure from the 1st of the month up to the last closure in the Soft Closure report."""
    out: Dict[str, Any] = {"frame": None, "today": None, "last_closure": None, "has_feedback": False, "message": ""}
    done, last_day = E._bot_soft_closure_rows(analysis, all_days=True)
    if done is None or done.empty:
        out["message"] = "Upload a Soft Closure report at the top: it tells which calls were closed and when."
        return out
    today = pd.Timestamp(analysis.get("analysis_date") or last_day).normalize()
    out.update(today=today.date(), last_closure=last_day)
    col = lambda names: E.find_col(done, names)
    sc, tk, ct = col(["Soft Closure Date", "Soft Closed Date", "SoftClosureDate"]), E.get_ticket_col(done), col(["Call Type", "CallType"])
    st_col, fr = col(["Status", "Call Status"]), col(E.FRANCHISE_ALIASES)
    if None in (sc, tk, ct, fr):
        out["message"] = "The Soft Closure report is missing Ticket No, Call Type, Franchise Name or Soft Closure Date."
        return out
    closed_at = E._valid_datetime_series(done[sc])
    age = (today - closed_at.dt.normalize()).dt.days
    if month:
        end = closed_at.max().normalize()
        start = end.replace(day=1)
        out.update(month_start=start.date(), month_end=end.date())
        in_window = (closed_at.dt.normalize() >= start) & (closed_at.dt.normalize() <= end)
    else:
        in_window = age.isin(list(AGES))
    keep = in_window & done[ct].map(lambda v: E.norm(v) in {E.norm(k) for k in KINDS})
    if st_col:
        keep &= ~done[st_col].map(lambda v: any(m in E.norm(v) for m in STILL_OPEN))
    keep &= ~E.excluded_executive_mask(done)
    done, closed_at, age = done.loc[keep], closed_at.loc[keep], age.loc[keep]

    def pick(names, default=""):
        c = E.find_col(done, names)
        return done[c].map(E.clean_text).to_numpy() if c else default

    frame = pd.DataFrame({
        "Franchise": done[fr].map(lambda v: E.clean_text(v) or "Unspecified").to_numpy(),
        "Customer Name": pick(["Customer Name"]), "Ticket No": done[tk].map(E.clean_text).to_numpy(),
        "Call Type": done[ct].map(lambda v: KINDS[next(k for k in KINDS if E.norm(k) == E.norm(v))]).to_numpy(),
        "Product": pick(["Product"]), "Model": pick(["Model"]),
        "Closed On": closed_at.to_numpy(), "Days Since Closure": age.astype(int).to_numpy(),
        "Technician": pick(["Technician Name"]), "Dealer": pick(["Dealer Name"]),
    })
    from css_feedback import executives
    frame["Executive"] = executives(analysis, pick(E.EXEC_ALIASES, [""] * len(frame)), frame["Franchise"])
    csat = analysis.get("csat_report")
    csat_df = csat.get("df") if csat else None
    if csat_df is not None and not csat_df.empty:
        fb, ctk = E.find_col(csat_df, ["FeedBack", "Feedback", "Feedback Score"]), E.get_ticket_col(csat_df)
        if fb and ctk:
            given = {E.clean_text(t) for t, f in zip(csat_df[ctk], csat_df[fb]) if E.clean_text(f)}
            frame["Feedback"] = frame["Ticket No"].map(lambda t: "Received" if t in given else "Pending")
            fdc = E.find_col(csat_df, ["FeedBack Date", "Feedback Date"])
            if fdc:                                  # feedback that came in on the analysis date
                fday = E._valid_datetime_series(csat_df[fdc]).dt.normalize()
                tdy = {E.clean_text(t) for t, f, d in zip(csat_df[ctk], csat_df[fb], fday)
                       if E.clean_text(f) and d == today}
                frame["_today"] = frame["Ticket No"].isin(tdy)
            out["has_feedback"] = True
    if not out["has_feedback"]:
        frame["Feedback"] = ""
    out["frame"] = frame.sort_values(["Franchise", "Call Type", "Days Since Closure", "Customer Name"],
                                     key=lambda s: s.str.casefold() if s.dtype == object else s).reset_index(drop=True)
    return out


def summary_table(frame: pd.DataFrame, by: str = "Franchise") -> pd.DataFrame:
    """Franchise x (Installation / Service) x (Today, 1 day, 2 days, Total)."""
    rows = []
    for name, g in frame.groupby(by):
        row: Dict[str, Any] = {by: name}
        for kind in KINDS.values():
            k = g[g["Call Type"] == kind]
            for d, label in AGES.items():
                row[f"{kind} · {label}"] = int((k["Days Since Closure"] == d).sum())
            row[f"{kind} · Total"] = len(k)
        row["Grand Total"] = len(g)
        rows.append(row)
    out = pd.DataFrame(rows).sort_values(by, key=lambda s: s.str.casefold()).reset_index(drop=True)
    if not out.empty:
        out.loc[len(out)] = ["Total"] + [int(out[c].sum()) for c in out.columns[1:]]
    return out


def coverage_table(frame: pd.DataFrame, by: str = "Franchise") -> pd.DataFrame:
    """Feedback coverage per franchise: closed customers, feedback received / pending and Coverage %
    (received / closed). Needs the CSS report, so `frame` must be the full (unfiltered) list."""
    rows = []
    for name, g in frame.groupby(by):
        got = int((g["Feedback"] == "Received").sum())
        rows.append({by: name,
                     "Installation closed": int((g["Call Type"] == "Installation").sum()),
                     "Service closed": int((g["Call Type"] == "Service").sum()),
                     "Total closed": len(g), "Feedback received": got,
                     "Feedback today": int(g["_today"].sum()) if "_today" in g else 0, "Feedback pending": len(g) - got,
                     "Coverage %": round(100 * got / len(g), 1)})
    out = pd.DataFrame(rows).sort_values(["Coverage %", by], key=lambda s: s.str.casefold()
                                         if s.dtype == object else s).reset_index(drop=True)
    if not out.empty:
        tot, got = int(out["Total closed"].sum()), int(out["Feedback received"].sum())
        out.loc[len(out)] = ["Total", int(out["Installation closed"].sum()), int(out["Service closed"].sum()),
                             tot, got, int(out["Feedback today"].sum()), tot - got, round(100 * got / tot, 1) if tot else 0.0]
    return out


def coverage_pick(frame: pd.DataFrame, table: pd.DataFrame, row: int, column: str,
                  by: str = "Franchise") -> pd.DataFrame:
    """Customers behind one clicked number of the coverage table."""
    if row != len(table) - 1:                                       # last row is the Total
        frame = frame[frame[by] == table.iloc[row][by]]
    if column == "Installation closed":
        return frame[frame["Call Type"] == "Installation"]
    if column == "Service closed":
        return frame[frame["Call Type"] == "Service"]
    if column == "Feedback received":
        return frame[frame["Feedback"] == "Received"]
    if column == "Feedback pending":
        return frame[frame["Feedback"] == "Pending"]
    if column == "Feedback today":
        return frame[frame["_today"]] if "_today" in frame else frame.iloc[0:0]
    return frame


def _shown(frame: pd.DataFrame, by: str = "Franchise") -> pd.DataFrame:
    s = frame.copy()
    s["Closed On"] = pd.to_datetime(s["Closed On"]).dt.strftime("%d.%m.%Y %I:%M %p").str.replace(r"^(\S+ )0", r"\1", regex=True)   # 17.12.2026 10:30 AM
    s["Days Since Closure"] = s["Days Since Closure"].map(lambda d: AGES.get(d, f"{d} days"))
    return s[COLUMNS if by == "Franchise" else ["Executive"] + COLUMNS]


def to_excel(frame: pd.DataFrame, coverage: pd.DataFrame = None, by: str = "Franchise") -> bytes:
    from openpyxl import Workbook
    wb = Workbook()
    summary = summary_table(frame, by)
    ws = wb.active
    ws.title = "Summary"
    _write(ws, list(summary.columns), summary.values.tolist(), [36] + [14] * (len(summary.columns) - 1), True)
    if coverage is not None and not coverage.empty:
        ws = wb.create_sheet("Coverage")
        _write(ws, list(coverage.columns), coverage.values.tolist(), [36] + [16] * (len(coverage.columns) - 1), True)
        for r in range(2, ws.max_row + 1):
            ws.cell(r, len(coverage.columns)).number_format = '0.0"%"'
    for kind in KINDS.values():
        ws = wb.create_sheet(kind)
        part = frame[frame["Call Type"] == kind]
        if by != "Franchise":
            part = part.sort_values(by, kind="stable")
        shown = _shown(part, by)
        _write(ws, list(shown.columns), shown.values.tolist(), WIDTHS if by == "Franchise" else [28] + WIDTHS)
        ws.auto_filter.ref = ws.dimensions
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def render_css_links(st, base_analysis) -> None:
    res = css_calls(base_analysis)
    if res["frame"] is None:
        st.info(res["message"])
        return
    frame, today = res["frame"], pd.Timestamp(res["today"])
    st.caption(f"Calls closed on or after {(today - pd.Timedelta(days=2)):%d %b} up to {today:%d %b %Y} · "
               f"latest closure in the Soft Closure report: {pd.Timestamp(res['last_closure']):%d %b %Y}.")
    if pd.Timestamp(res["last_closure"]) < today - pd.Timedelta(days=2):
        st.warning("The Soft Closure report ends before the last 3 days, so it may be an old file.")
    full_month = css_calls(base_analysis, month=True) if res["has_feedback"] else None
    if res["has_feedback"]:
        show = st.radio("Show", ["Customers who have not given feedback yet", "All closed customers"],
                        horizontal=True, key="css_show")
        if show.startswith("Customers"):
            frame = frame[frame["Feedback"] == "Pending"]
        received = int((res["frame"]["Feedback"] == "Received").sum())
        st.caption(f"{received:,} of {len(res['frame']):,} closed customers (last 3 days) have already given feedback (CSS report).")
    else:
        st.caption("Upload a Customer Satisfaction (CSS) report at the top to leave out customers who already gave feedback.")
    if frame.empty:
        st.info("No closed Installation or Service calls to show.")
        return
    view_by = st.radio("View by", ["Franchise", "Executive"], horizontal=True, key="css_by")
    full = full_month["frame"] if res["has_feedback"] else None   # ALL closures from the 1st of the month
    executive = ""
    if view_by == "Executive":                       # keep only the chosen executive's franchises
        names = set(frame["Executive"]) | (set(full["Executive"]) if full is not None else set())
        executive = st.selectbox("Select executive", sorted(names, key=str.casefold), key="css_executive")
        frame = frame[frame["Executive"] == executive]
        full = full[full["Executive"] == executive] if full is not None else None
    options = sorted(frame["Franchise"].unique(), key=str.casefold)
    chosen = st.multiselect("Select franchises (leave empty for all)", options, key=f"css_franchises{executive}")
    view = frame[frame["Franchise"].isin(chosen)] if chosen else frame
    coverage = None
    if res["has_feedback"]:
        coverage = coverage_table(full[full["Franchise"].isin(chosen)] if chosen else full)
        st.markdown(f"**Feedback coverage by franchise · {full_month['month_start']:%d %b} to {full_month['month_end']:%d %b %Y}** "
                    "(customers who gave feedback ÷ customers closed in the month)")
        from css_feedback import clicked
        st.caption("Click any number to see the customers behind it.")
        cell = clicked(st, coverage, f"css_cov_table{executive}", "Franchise",
                       column_config={"Coverage %": st.column_config.ProgressColumn(
                           "Coverage %", min_value=0, max_value=100, format="%.1f%%")})
        if cell and cell[0] < len(coverage):
            part = coverage_pick(full, coverage, cell[0], cell[1])
            st.markdown(f"**{coverage.iloc[cell[0]]['Franchise']} · {cell[1]} ({len(part)})**")
            st.dataframe(_shown(part.assign(**{"Days Since Closure": part["Days Since Closure"]})).assign(
                **{"Days Since Closure": part["Days Since Closure"].map(lambda d: AGES.get(d, f"{d} days"))}),
                hide_index=True, use_container_width=True, height=min(40 + 35 * len(part), 600))
        st.markdown("**Closed customers by age**")
    st.dataframe(summary_table(view), hide_index=True, use_container_width=True)
    if chosen or executive:
        tabs = st.tabs([f"Installation ({int((view['Call Type'] == 'Installation').sum())})",
                        f"Service ({int((view['Call Type'] == 'Service').sum())})"])
        for tab, kind in zip(tabs, KINDS.values()):
            with tab:
                part = view[view["Call Type"] == kind]
                if part.empty:
                    st.info(f"No {kind.lower()} calls closed in the last 3 days.")
                else:
                    st.dataframe(_shown(part), hide_index=True, use_container_width=True,
                                 height=min(40 + 35 * len(part), 600))
    else:
        st.caption("Select one or more franchises to see their customers.")
    st.download_button("↓  Download CSS feedback list (Excel)", data=to_excel(view, coverage),
                       file_name=f"css_feedback_links_{datetime.now():%Y-%m-%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="css_download")

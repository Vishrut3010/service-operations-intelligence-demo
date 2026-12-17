"""Escalations: pending calls that carry an escalation level, shown franchise-wise and executive-wise and split
into Installation and Service calls (same layout as the NR tab). Uses only the Pending Calls report already
uploaded at the top of the app. Read-only add-on. Customer Code and Franchise Code are deliberately left out."""
from __future__ import annotations

import io
from datetime import datetime
from typing import Any, Dict

import pandas as pd

import service_ops_engine_v3 as E
from pending_consolidation import _write

KINDS = ["Installation", "Service"]
COLUMNS = ["Franchise", "Executive", "Ticket No", "Customer Name", "Call Type", "Product", "Model",
           "Call Booked On", "Days Old", "Escalation Level", "Status", "Pending Reason", "Technician",
           "Scheduled Date"]
WIDTHS = [34, 26, 14, 28, 14, 10, 26, 14, 9, 16, 18, 28, 24, 14]
AGE_FILTERS = {                                    # Days Old of the call
    "All ages": lambda d: d >= 0,
    "1 day old": lambda d: d == 1,
    "Today / 1 day": lambda d: d <= 1,
    "2 days": lambda d: d == 2,
    "3 days and above": lambda d: d >= 3,
    "7 days and above": lambda d: d >= 7,
}


def _kind(value) -> str:
    n = E.norm(value)
    return "Installation" if "install" in n else "Service" if "service" in n else "Other"


def _date(series: pd.Series) -> pd.Series:
    d = E._to_dt(series)
    d = d.where(d.dt.year > 1900)
    return d.dt.strftime("%d.%m.%Y").fillna("")


def escalation_calls(analysis: Dict[str, Any]) -> Dict[str, Any]:
    """One row per escalated ticket in the active pending queue."""
    out: Dict[str, Any] = {"frame": None, "message": "", "pending": 0}
    pri = analysis.get("priorities")
    if pri is None or pri.empty:
        out["message"] = "Upload a Pending Calls report at the top first."
        return out
    out["pending"] = len(pri)
    lvl_col = E.find_col(pri, ["Escalation Level", "ESCLATION LEVEL", "Escalation"])
    if lvl_col is None:
        out["message"] = "The Pending Calls report has no Escalation Level column."
        return out
    if "Has Escalation" in pri.columns:
        mask = pri["Has Escalation"].astype(bool)
    else:
        mask = pri[lvl_col].map(lambda v: bool(E.clean_text(v)) and E.norm(v) not in {"na", "none", "nan", "0"})
    esc = pri.loc[mask].copy()
    tk = E.get_ticket_col(esc) if not esc.empty else None
    if tk:
        esc = esc.drop_duplicates(subset=tk, keep="first")

    def pick(names, blank=""):
        c = E.find_col(esc, names)
        return esc[c].map(E.clean_text).to_numpy() if c else [blank] * len(esc)

    frame = pd.DataFrame({
        "Franchise": [v or "Unspecified" for v in pick(E.FRANCHISE_ALIASES)],
        "Executive": [v or "Not assigned" for v in pick(E.EXEC_ALIASES)],
        "Ticket No": esc[tk].map(E.clean_text).to_numpy() if tk else [""] * len(esc),
        "Customer Name": pick(["Customer Name"]),
        "Call Type": [_kind(v) for v in pick(["Call Type", "CallType"])],
        "Product": pick(["Product"]), "Model": pick(["Model"]),
        "Call Booked On": _date(pd.Series(pick(["Call Book Date"]), dtype=object)).to_numpy(),
        "Days Old": pd.to_numeric(pd.Series(pick(["Days Old"])), errors="coerce").fillna(0).astype(int).to_numpy(),
        "Escalation Level": [E.clean_text(v) for v in esc[lvl_col]],
        "Status": pick(["Status", "Call Status"]),
        "Pending Reason": pick(["Pending Reason", "Pendency Reason"]),
        "Technician": pick(["Technician Name"]),
        "Scheduled Date": _date(pd.Series(pick(["Scheduled date", "Schedule Date", "Scheduled Date"]), dtype=object)).to_numpy(),
    })
    out["frame"] = frame.sort_values(["Franchise", "Call Type", "Days Old"], ascending=[True, True, False],
                                     key=lambda s: s.str.casefold() if s.dtype == object else s
                                     ).reset_index(drop=True)
    return out


def summary_table(frame: pd.DataFrame, by: str) -> pd.DataFrame:
    """Franchise / Executive x Installation, Service (and Other when present), Total, 1 day, 7+ days, Oldest."""
    kinds = KINDS + (["Other"] if (frame["Call Type"] == "Other").any() else [])
    rows = []
    for name, g in frame.groupby(by):
        rows.append({by: name, **{k: int((g["Call Type"] == k).sum()) for k in kinds}, "Total Escalated": len(g),
                     "1 day": int((g["Days Old"] == 1).sum()), "7+ days": int((g["Days Old"] >= 7).sum()),
                     "Oldest (days)": int(g["Days Old"].max())})
    out = pd.DataFrame(rows).sort_values(["Total Escalated", by], ascending=[False, True],
                                         key=lambda s: s.str.casefold() if s.dtype == object else s
                                         ).reset_index(drop=True)
    if not out.empty:
        total = [int(out[c].sum()) for c in out.columns[1:-1]] + [int(out["Oldest (days)"].max())]
        out.loc[len(out)] = ["Total"] + total
    return out


def level_table(frame: pd.DataFrame, by: str) -> pd.DataFrame:
    """Franchise / Executive x each escalation level found in the data (e.g. L1, L2, L3), plus Total."""
    levels = sorted(frame["Escalation Level"].unique(), key=str.casefold)
    rows = [{by: name, **{lv: int((g["Escalation Level"] == lv).sum()) for lv in levels}, "Total": len(g)}
            for name, g in frame.groupby(by)]
    out = pd.DataFrame(rows).sort_values(["Total", by], ascending=[False, True],
                                         key=lambda s: s.str.casefold() if s.dtype == object else s
                                         ).reset_index(drop=True)
    if not out.empty:
        out.loc[len(out)] = ["Total"] + [int(out[c].sum()) for c in out.columns[1:]]
    return out


def breakdown(frame: pd.DataFrame, by: str, other: str) -> pd.DataFrame:
    rows = []
    for (a, b), g in frame.groupby([by, other]):
        rows.append({by: a, other: b, "Installation": int((g["Call Type"] == "Installation").sum()),
                     "Service": int((g["Call Type"] == "Service").sum()), "Total Escalated": len(g)})
    return pd.DataFrame(rows).sort_values([by, other], key=lambda s: s.str.casefold()).reset_index(drop=True)


def to_excel(frame: pd.DataFrame) -> bytes:
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Franchise Summary"
    s = summary_table(frame, "Franchise")
    _write(ws, list(s.columns), s.values.tolist(), [36] + [14] * (len(s.columns) - 1), True)
    ws = wb.create_sheet("Executive Summary")
    s = summary_table(frame, "Executive")
    _write(ws, list(s.columns), s.values.tolist(), [30] + [14] * (len(s.columns) - 1), True)
    ws = wb.create_sheet("Franchise by Level")
    s = level_table(frame, "Franchise")
    _write(ws, list(s.columns), s.values.tolist(), [36] + [12] * (len(s.columns) - 1), True)
    ws = wb.create_sheet("Executive by Level")
    s = level_table(frame, "Executive")
    _write(ws, list(s.columns), s.values.tolist(), [30] + [12] * (len(s.columns) - 1), True)
    ws = wb.create_sheet("Franchise x Executive")
    b = breakdown(frame, "Franchise", "Executive")
    _write(ws, list(b.columns), b.values.tolist(), [36, 28, 14, 12, 16])
    parts = [(k, frame[frame["Call Type"] == k]) for k in KINDS + ["Other"]]
    for title, part in [("All Escalated Calls", frame)] + parts:
        if title == "Other" and part.empty:
            continue
        ws = wb.create_sheet(title)
        _write(ws, COLUMNS, part.values.tolist(), WIDTHS)
        ws.auto_filter.ref = ws.dimensions
        ws.freeze_panes = "A2"
        for r in range(2, ws.max_row + 1):                       # ticket numbers stay text
            ws.cell(r, 3).number_format = "@"
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def render_escalation_calls(st, base_analysis) -> None:
    res = escalation_calls(base_analysis)
    if res["frame"] is None:
        st.info(res["message"])
        return
    frame = res["frame"]
    if frame.empty:
        st.info(f"No escalated calls among the {res['pending']:,} active pending calls.")
        return
    a, b, c, d = st.columns(4)
    a.metric("Escalated calls", len(frame))
    b.metric("Installation", int((frame["Call Type"] == "Installation").sum()))
    c.metric("Service", int((frame["Call Type"] == "Service").sum()))
    d.metric("7+ days old", int((frame["Days Old"] >= 7).sum()))
    st.caption(f"{len(frame):,} of {res['pending']:,} active pending calls carry an escalation level. "
               "Customer Code and Franchise Code are not shown.")
    f1, f2 = st.columns(2)
    age = f1.selectbox("Age of call", list(AGE_FILTERS), key="esc_age")
    levels = sorted(frame["Escalation Level"].unique(), key=str.casefold)
    level = f2.selectbox("Escalation level", ["All levels"] + levels, key="esc_level")
    frame = frame[AGE_FILTERS[age](frame["Days Old"])]
    if level != "All levels":
        frame = frame[frame["Escalation Level"] == level]
    if frame.empty:
        st.info("No escalated calls for this selection.")
        return
    by = st.radio("Group by", ["Franchise", "Executive"], horizontal=True, key="esc_group")
    other = "Executive" if by == "Franchise" else "Franchise"
    options = sorted(frame[by].unique(), key=str.casefold)
    chosen = st.multiselect(f"Select {by.lower()}s (leave empty for all)", options, key=f"esc_pick_{by}")
    view = frame[frame[by].isin(chosen)] if chosen else frame
    st.markdown(f"**{by}-wise escalated calls**")
    st.dataframe(summary_table(view, by), hide_index=True, use_container_width=True)
    with st.expander(f"{by} by escalation level"):
        st.dataframe(level_table(view, by), hide_index=True, use_container_width=True)
    with st.expander(f"{by} → {other.lower()} breakdown"):
        st.dataframe(breakdown(view, by, other), hide_index=True, use_container_width=True)
    kinds = KINDS + (["Other"] if (view["Call Type"] == "Other").any() else [])
    tabs = st.tabs([f"All ({len(view)})"] + [f"{k} ({int((view['Call Type'] == k).sum())})" for k in kinds])
    for tab, kind in zip(tabs, [None] + kinds):
        with tab:
            part = view if kind is None else view[view["Call Type"] == kind]
            if part.empty:
                st.info(f"No {kind.lower()} escalated calls.")
            else:
                st.dataframe(part[COLUMNS], hide_index=True, use_container_width=True,
                             height=min(40 + 35 * len(part), 600))
    st.download_button("↓  Download escalated calls (Excel)", data=to_excel(view),
                       file_name=f"escalated_calls_{datetime.now():%Y-%m-%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="esc_download")

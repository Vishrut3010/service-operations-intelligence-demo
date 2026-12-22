"""NR (Negative Response) calls: pending calls whose status is Negative Response (the customer rejected the
closure, so the call stays open), shown franchise-wise and executive-wise and split into Installation and
Service calls. Uses only the Pending Calls report already uploaded at the top of the app. Read-only add-on.
Customer Code and Franchise Code are deliberately left out."""
from __future__ import annotations

import io
from datetime import datetime
from typing import Any, Dict

import pandas as pd

import service_ops_engine_v3 as E
from pending_consolidation import _write

KINDS = ["Installation", "Service"]
DOP_ALIASES = ["DOP", "D.O.P", "Date of Purchase", "Purchase Date", "DOP Date", "Invoice Date"]


def _cols(frame):
    """DOP is shown only when the Pending Calls report actually carries it."""
    return [c for c in COLUMNS if c != "DOP" or (frame["DOP"] != "").any()]
NR_MARKERS = ("negativeresponse",)                 # same wording the engine uses for this status
COLUMNS = ["Franchise", "Executive", "Ticket No", "Customer Name", "Call Type", "Product", "Model",
           "Call Booked On", "Days Old", "Technician", "DOP", "Escalation"]
WIDTHS = [34, 26, 14, 28, 14, 10, 26, 14, 9, 24, 14, 14]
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


def nr_calls(analysis: Dict[str, Any]) -> Dict[str, Any]:
    """One row per Negative Response ticket in the active pending queue."""
    out: Dict[str, Any] = {"frame": None, "message": "", "pending": 0}
    pri = analysis.get("priorities")
    if pri is None or pri.empty:
        out["message"] = "Upload a Pending Calls report at the top first."
        return out
    out["pending"] = len(pri)
    st_col = E.find_col(pri, ["Status", "Call Status"])
    if st_col is None:
        out["message"] = "The Pending Calls report has no Status column, so Negative Response calls cannot be found."
        return out
    nr = pri.loc[pri[st_col].map(lambda v: any(m in E.norm(v) for m in NR_MARKERS))].copy()
    tk = E.get_ticket_col(nr) if not nr.empty else None
    if tk:
        nr = nr.drop_duplicates(subset=tk, keep="first")

    def pick(names, blank=""):
        c = E.find_col(nr, names)
        return nr[c].map(E.clean_text).to_numpy() if c else [blank] * len(nr)

    frame = pd.DataFrame({
        "Franchise": [v or "Unspecified" for v in pick(E.FRANCHISE_ALIASES)],
        "Executive": [v or "Not assigned" for v in pick(E.EXEC_ALIASES)],
        "Ticket No": nr[tk].map(E.clean_text).to_numpy() if tk else [""] * len(nr),
        "Customer Name": pick(["Customer Name"]),
        "Call Type": [_kind(v) for v in pick(["Call Type", "CallType"])],
        "Product": pick(["Product"]), "Model": pick(["Model"]),
        "Call Booked On": _date(pd.Series(pick(["Call Book Date"]), dtype=object)).to_numpy(),
        "Days Old": pd.to_numeric(pd.Series(pick(["Days Old"])), errors="coerce").fillna(0).astype(int).to_numpy(),
        "Technician": pick(["Technician Name"]),
        "DOP": _date(pd.Series(pick(DOP_ALIASES), dtype=object)).to_numpy(),            # date of purchase
        "Escalation": pick(["Escalation Level", "ESCLATION LEVEL"]),
    })
    out["frame"] = frame.sort_values(["Franchise", "Call Type", "Days Old"], ascending=[True, True, False],
                                     key=lambda s: s.str.casefold() if s.dtype == object else s
                                     ).reset_index(drop=True)
    return out


def summary_table(frame: pd.DataFrame, by: str) -> pd.DataFrame:
    """Franchise / Executive x Installation, Service (and Other when present), Total, Oldest, 7+ days."""
    kinds = KINDS + (["Other"] if (frame["Call Type"] == "Other").any() else [])
    rows = []
    for name, g in frame.groupby(by):
        rows.append({by: name, **{k: int((g["Call Type"] == k).sum()) for k in kinds}, "Total NR": len(g),
                     "1 day": int((g["Days Old"] == 1).sum()), "7+ days": int((g["Days Old"] >= 7).sum()), "Oldest (days)": int(g["Days Old"].max())})
    out = pd.DataFrame(rows).sort_values(["Total NR", by], ascending=[False, True],
                                         key=lambda s: s.str.casefold() if s.dtype == object else s
                                         ).reset_index(drop=True)
    if not out.empty:
        total = [int(out[c].sum()) for c in out.columns[1:-1]] + [int(out["Oldest (days)"].max())]
        out.loc[len(out)] = ["Total"] + total
    return out


def breakdown(frame: pd.DataFrame, by: str, other: str) -> pd.DataFrame:
    """Franchise-wise or executive-wise rows, then Installation / Service counts of the other dimension."""
    rows = []
    for (a, b), g in frame.groupby([by, other]):
        rows.append({by: a, other: b, "Installation": int((g["Call Type"] == "Installation").sum()),
                     "Service": int((g["Call Type"] == "Service").sum()), "Total NR": len(g)})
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
    ws = wb.create_sheet("Franchise x Executive")
    b = breakdown(frame, "Franchise", "Executive")
    _write(ws, list(b.columns), b.values.tolist(), [36, 28, 14, 12, 12])
    parts = [(k, frame[frame["Call Type"] == k]) for k in KINDS + ["Other"]]
    for title, part in [("All NR Calls", frame)] + parts:
        if title == "Other" and part.empty:
            continue
        ws = wb.create_sheet(title)
        cols = _cols(frame)
        _write(ws, cols, part[cols].values.tolist(), [WIDTHS[COLUMNS.index(c)] for c in cols])
        ws.auto_filter.ref = ws.dimensions
        ws.freeze_panes = "A2"
        for r in range(2, ws.max_row + 1):                       # ticket numbers stay text
            ws.cell(r, 3).number_format = "@"
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def render_nr_calls(st, base_analysis) -> None:
    res = nr_calls(base_analysis)
    if res["frame"] is None:
        st.info(res["message"])
        return
    frame = res["frame"]
    if frame.empty:
        st.info(f"No Negative Response (NR) calls among the {res['pending']:,} active pending calls.")
        return
    a, b, c, d = st.columns(4)
    a.metric("NR calls", len(frame))
    b.metric("Installation", int((frame["Call Type"] == "Installation").sum()))
    c.metric("Service", int((frame["Call Type"] == "Service").sum()))
    d.metric("1 day old", int((frame["Days Old"] == 1).sum()))
    st.caption(f"{len(frame):,} of {res['pending']:,} active pending calls are in Negative Response status "
               "(customer rejected the closure, call stays open). Customer Code and Franchise Code are not shown.")
    age = st.selectbox("Age of call", list(AGE_FILTERS), key="nr_age")
    frame = frame[AGE_FILTERS[age](frame["Days Old"])]
    if frame.empty:
        st.info(f"No NR calls for: {age}.")
        return
    by = st.radio("Group by", ["Franchise", "Executive"], horizontal=True, key="nr_group")
    other = "Executive" if by == "Franchise" else "Franchise"
    options = sorted(frame[by].unique(), key=str.casefold)
    chosen = st.multiselect(f"Select {by.lower()}s (leave empty for all)", options, key=f"nr_pick_{by}")
    view = frame[frame[by].isin(chosen)] if chosen else frame
    st.markdown(f"**{by}-wise NR calls**")
    st.dataframe(summary_table(view, by), hide_index=True, use_container_width=True)
    with st.expander(f"{by} → {other.lower()} breakdown"):
        st.dataframe(breakdown(view, by, other), hide_index=True, use_container_width=True)
    kinds = KINDS + (["Other"] if (view["Call Type"] == "Other").any() else [])
    tabs = st.tabs([f"All ({len(view)})"] + [f"{k} ({int((view['Call Type'] == k).sum())})" for k in kinds])
    for tab, kind in zip(tabs, [None] + kinds):
        with tab:
            part = view if kind is None else view[view["Call Type"] == kind]
            if part.empty:
                st.info(f"No {kind.lower()} NR calls.")
            else:
                st.dataframe(part[_cols(frame)], hide_index=True, use_container_width=True,
                             height=min(40 + 35 * len(part), 600))
    st.download_button("↓  Download NR calls (Excel)", data=to_excel(view),
                       file_name=f"nr_calls_{datetime.now():%Y-%m-%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="nr_download")

"""Closures by Time: pick one or more franchises and see how many calls each closed in the
9 AM-1 PM, 1 PM-4 PM and 4 PM-8 PM windows, as a heatmap table with a Total in the last column.
Downloadable as Excel (heatmap colours + the list of closed calls) and as a PNG.

Add-on, like pending_followup.py: it only READS what the engine already produced (base_analysis) and uses
the SAME closure source and exclusions as the "Closures" column of the heatmaps, so the totals match:
  - calls whose Soft Closure Date is TODAY (the day of the Pending Calls report), from the Soft Closure report,
    else from Calls Registered,
  - Courtesy Visit / Mandatory Calls left out, excluded executives left out, one row per ticket.
"""
from __future__ import annotations

import io
from datetime import datetime
from typing import Any, Dict, List, Optional

import pandas as pd

import service_ops_engine_v3 as E
from service_ops_engine_v3 import clean_text

# (label, start hour, end hour): a call closed at 1:00 PM sharp falls in 1-4, at 12:59 PM in 9-1.
SLOTS = [("9 AM – 1 PM", 9, 13), ("1 PM – 4 PM", 13, 16), ("4 PM – 8 PM", 16, 20)]
SLOT_NAMES = [s[0] for s in SLOTS]
OUTSIDE = "Before 9 AM / after 8 PM"
CANCELLED = "Cancelled"          # own column: cancelled calls are not closures and are kept out of the time windows and the Total
CANCEL_DATE_ALIASES = ["CANCELLED ON", "Cancelled On", "Cancelled Date", "CancelledOn"]
TOTAL = "Total"
SOFT_DATE_ALIASES = ["Soft Closure Date", "Soft Closed Date", "SoftClosureDate"]
TECH_ALIASES = ["Technician Name", "Service Ambassador", "Service Ambassador Name", "Technician"]


# ---------------------------------------------------------------- closure events
# Extra call details carried with every closed / cancelled call, for the click-to-see-details view.
DETAIL_FIELDS = [("Customer Name", ["Customer Name"]), ("Call Type", ["Call Type", "CallType"]),
                 ("Product", ["Product"]), ("Model", ["Model"]), ("Serial Number", ["Serial Number"]),
                 ("Machine Status", ["Machine Status"]), ("Service Type", ["Service Type"]),
                 ("Call Book Date", ["Call Book Date"]), ("Days Old", ["Days Old", "DAYS OLD"]),
                 ("Reason", ["Reason", "Pending Reason"]),
                 ("Service Executive", ["Service Executive Name", "Branch Exe Name", "Executive Name"]),
                 ("Dealer", ["Dealer Name"])]


def _extras(done: pd.DataFrame) -> Dict[str, Any]:
    out: Dict[str, Any] = {}
    for label, aliases in DETAIL_FIELDS:
        col = E.find_col(done, aliases)
        if col is None:
            continue
        if label.endswith("Date"):
            dt = E._valid_datetime_series(done[col])
            out[label] = dt.dt.strftime("%d.%m.%Y").fillna("").to_numpy()
        else:
            out[label] = done[col].map(clean_text).to_numpy()
    return out


def _slot_of(ts: pd.Timestamp) -> str:
    hour = ts.hour + ts.minute / 60.0
    for name, start, end in SLOTS:
        if start <= hour < end:
            return name
    return OUTSIDE


def _soft_closed_today(df: pd.DataFrame, day):
    """Calls Registered fallback: calls whose SOFT CLOSURE DATE is today. A call soft-closed on an earlier day
    and hard-closed (CLOSED TIME) today is NOT a closure of today, so CLOSED TIME is not used."""
    soft_col, tk = E.find_col(df, SOFT_DATE_ALIASES), E.get_ticket_col(df)
    if soft_col is None or tk is None:
        return None, None
    ts = E._valid_datetime_series(df[soft_col])
    keep = ts.dt.normalize().eq(pd.Timestamp(day))
    status_col = E.find_col(df, ["Status", "Call Status"])
    if status_col:                                            # resolved / closed only (not cancelled, open ...)
        keep &= df[status_col].map(E.norm).map(lambda v: "resolved" in v or "closed" in v or "softclosure" in v)
    call_type = E.find_col(df, ["Call Type", "CallType"])
    if call_type:                                             # Courtesy Visit / Mandatory Calls left out
        keep &= ~df[call_type].map(lambda v: E.norm(v) in E.SOFT_EXCLUDE_MARKERS)
    done, ts = df.loc[keep].copy(), ts.loc[keep]
    order = ts.sort_values(kind="stable").index
    done, ts = done.loc[order], ts.loc[order]
    first = ~done[tk].map(clean_text).duplicated(keep="last").to_numpy()
    return done.loc[first], ts.loc[first]


def _cancelled_from_registered(analysis: Dict[str, Any], day) -> Optional[pd.DataFrame]:
    """Cancelled calls of the day from the Calls Registered report (Status = Cancelled, CANCELLED ON = today).
    None when no Calls Registered report is uploaded or it has no cancellation date column."""
    orders = analysis.get("selected_report_orders", {}) or {}
    rep = E._latest_by_type(analysis.get("reports", []), "calls_registered", day, orders)
    if rep is None or rep.get("df") is None or rep["df"].empty:
        return None
    df = rep["df"]
    cdate, status, tk = E.find_col(df, CANCEL_DATE_ALIASES), E.find_col(df, ["Status", "Call Status"]), E.get_ticket_col(df)
    fr = E.find_col(df, E.FRANCHISE_ALIASES)
    if cdate is None or status is None or tk is None or fr is None:
        return None
    ts = E._valid_datetime_series(df[cdate])
    keep = ts.dt.normalize().eq(pd.Timestamp(day)) & df[status].map(lambda v: "cancelled" == E.norm(v))
    call_type = E.find_col(df, ["Call Type", "CallType"])
    if call_type:                                             # Courtesy Visit / Mandatory Calls left out, as for closures
        keep &= ~df[call_type].map(lambda v: E.norm(v) in E.SOFT_EXCLUDE_MARKERS)
    done, ts = df.loc[keep].copy(), ts.loc[keep]
    ok = ~E.excluded_executive_mask(done).to_numpy()          # same exclusions as the closures
    done, ts = done.loc[ok], ts[ok]
    first = ~done[tk].map(clean_text).duplicated(keep="last").to_numpy()
    done, ts = done.loc[first], ts[first]
    tech = E.find_col(done, TECH_ALIASES)
    out = pd.DataFrame({
        "Franchise": done[fr].map(lambda v: clean_text(v) or "Unspecified").to_numpy(),
        "Ticket No": done[tk].map(clean_text).to_numpy(),
        "Technician": done[tech].map(clean_text).to_numpy() if tech else "",
        "Closed At": pd.to_datetime(ts.to_numpy()),
        "Status": "Cancelled",
        **_extras(done),
    })
    out["Slot"] = CANCELLED
    out["__key"] = out["Franchise"].map(E.norm)
    return out


def closure_events(analysis: Dict[str, Any]) -> Dict[str, Any]:
    """One row per closed ticket of the closure day: Franchise, Ticket No, Technician, Closed At, Slot."""
    out: Dict[str, Any] = {"frame": None, "day": None, "source": "", "no_time": False, "message": "",
                           "cancel_from_registered": False}
    ts = None
    day = analysis.get("analysis_date")                       # "today" = the day of the Pending Calls report
    done, latest = E._bot_soft_closure_rows(analysis, all_days=True)
    if done is not None:
        source = "Soft Closure report"
        col = E.find_col(done, SOFT_DATE_ALIASES)
        ts = E._valid_datetime_series(done[col]) if (col and not done.empty) else None
        if ts is not None:
            today = ts.dt.normalize().eq(pd.Timestamp(day))      # today's closures only
            if not today.any():
                last = ts.max()
                out["message"] = (f"No calls were closed on {pd.Timestamp(day):%d %b %Y} in the Soft Closure report"
                                  + (f" (its latest closure is {last:%d %b %Y})." if pd.notna(last) else "."))
                return out
            done, ts = done.loc[today], ts.loc[today]
    else:
        orders = analysis.get("selected_report_orders", {}) or {}
        src, _ = E._productivity_source_for_date(analysis.get("reports", []), day,
                                                 orders.get("soft_closure"), orders.get("calls_registered"))
        if src is not None:
            done, ts = _soft_closed_today(src["df"], day)
        source = "Calls Registered report"
    if done is None or ts is None or done.empty:
        out["message"] = ("No closures with a closing time were found. Upload the Soft Closure report "
                          "together with the Pending Calls report.")
        return out

    keep = ~E.excluded_executive_mask(done).to_numpy()          # same exclusions as the Closures column
    done, ts = done.loc[keep], ts[keep]
    fr_col, tk_col = E.find_col(done, E.FRANCHISE_ALIASES), E.get_ticket_col(done)
    if done.empty or fr_col is None:
        out["message"] = ("The closure report has no franchise column, or no closures are left after the "
                          "usual exclusions." if fr_col is None else "No closures are left after the usual exclusions.")
        return out
    tech_col = E.find_col(done, TECH_ALIASES)
    status_col = E.find_col(done, ["Status", "Call Status"])
    frame = pd.DataFrame({
        "Franchise": done[fr_col].map(lambda v: clean_text(v) or "Unspecified").to_numpy(),
        "Ticket No": done[tk_col].map(clean_text).to_numpy() if tk_col else "",
        "Technician": done[tech_col].map(clean_text).to_numpy() if tech_col else "",
        "Closed At": pd.to_datetime(ts.to_numpy()),
        "Status": done[status_col].map(clean_text).to_numpy() if status_col else "",
        **_extras(done),
    })
    frame = frame[frame["Closed At"].notna()].reset_index(drop=True)
    frame["Slot"] = frame["Closed At"].map(_slot_of)
    frame.loc[frame["Status"].map(lambda v: "cancel" in E.norm(v)), "Slot"] = CANCELLED
    frame["__key"] = frame["Franchise"].map(E.norm)
    registered_cancelled = _cancelled_from_registered(analysis, day)
    if registered_cancelled is not None:                      # complete cancellation list: replaces the few in Soft Closure
        frame = pd.concat([frame[frame["Slot"] != CANCELLED], registered_cancelled], ignore_index=True)
        out["cancel_from_registered"] = True
    out.update(frame=frame, day=day, source=source)
    # A date-only column (all 00:00) cannot be split into time windows.
    real = frame[frame["Slot"] != CANCELLED]
    out["no_time"] = bool(len(real)) and not ((real["Closed At"].dt.hour + real["Closed At"].dt.minute) > 0).any()
    return out


# ---------------------------------------------------------------- click-to-see-details
DETAIL_ORDER = ["Ticket No", "Franchise", "Customer Name", "Call Type", "Product", "Model", "Serial Number",
                "Machine Status", "Service Type", "Call Book Date", "Days Old", "Technician", "Service Executive",
                "Closed At", "Slot", "Status", "Reason", "Dealer"]


def drill_down(frame: pd.DataFrame, labels: Dict[str, str], table: pd.DataFrame, row: int, column: str):
    """(title, calls) behind one cell of the table. The Total row means every selected franchise; the Franchise
    and Total columns mean every closed call (cancelled calls only through the Cancelled column)."""
    if not (0 <= row < len(table)) or column not in table.columns:
        return None
    is_total_row = row == len(table) - 1
    franchise = None if is_total_row else table.iloc[row, 0]
    sel = frame[frame["__key"].isin(labels)]
    if franchise is not None:
        sel = sel[sel["__key"].map(labels) == franchise]
    if column in (table.columns[0], TOTAL):
        sel, what = sel[sel["Slot"] != CANCELLED], "all closed calls"
    else:
        sel, what = sel[sel["Slot"] == column], ("cancelled calls" if column == CANCELLED else f"calls closed {column}")
    title = f"{franchise or 'All selected franchises'} · {what} · {len(sel):,}"
    sel = sel.sort_values(["Franchise", "Closed At"], key=lambda c: c.str.casefold() if c.dtype == object else c)
    sel = sel.assign(**{"Closed At": sel["Closed At"].dt.strftime("%d.%m.%Y %I:%M %p")})
    cols = [c for c in DETAIL_ORDER if c in sel.columns]
    return title, sel[cols].reset_index(drop=True)


def _picked_cell(event, table: pd.DataFrame):
    """(row, column name) from a dataframe cell-selection event, or None."""
    try:
        cells = event.selection.cells
    except Exception:
        return None
    if not cells:
        return None
    row, col = cells[0]
    if isinstance(col, int):
        col = table.columns[col] if 0 <= col < len(table.columns) else None
    return (int(row), col) if col is not None else None


# ---------------------------------------------------------------- table + heatmap
def build_table(frame: pd.DataFrame, labels: Dict[str, str], show_cancelled: bool = True) -> pd.DataFrame:
    """Rows = the chosen franchises (labels = {normalised key: display name}); every chosen franchise is
    listed, with zeros when it closed nothing. Last row is the grand total."""
    sel = frame[frame["__key"].isin(labels)]
    counts = sel.groupby(["__key", "Slot"]).size().unstack(fill_value=0)
    cols = SLOT_NAMES + ([OUTSIDE] if (sel["Slot"] == OUTSIDE).any() else [])
    rows = []
    for key, label in labels.items():
        get = lambda c: int(counts.at[key, c]) if (key in counts.index and c in counts.columns) else 0
        n = [get(c) for c in cols]
        rows.append([label] + n + ([get(CANCELLED)] if show_cancelled else []) + [sum(n)])   # Total = closed calls only
    rows.sort(key=lambda r: (-r[-1], r[0].casefold()))
    table = pd.DataFrame(rows, columns=["Franchise"] + cols + ([CANCELLED] if show_cancelled else []) + [TOTAL])
    if not table.empty:
        table.loc[len(table)] = ["Total"] + [int(table[c].sum()) for c in table.columns[1:]]
    return table


def _mix(t: float) -> str:
    """White -> green."""
    t = max(0.0, min(1.0, t))
    lo, hi = (255, 255, 255), (99, 190, 123)
    return "#%02X%02X%02X" % tuple(round(lo[i] + (hi[i] - lo[i]) * t) for i in range(3))


def _mix_red(t: float) -> str:
    """White -> soft red, for the Cancelled column."""
    t = max(0.0, min(1.0, t))
    lo, hi = (255, 255, 255), (244, 143, 130)
    return "#%02X%02X%02X" % tuple(round(lo[i] + (hi[i] - lo[i]) * t) for i in range(3))


def heat_fills(table: pd.DataFrame) -> List[List[Optional[str]]]:
    """Fill colour for every body cell (not the Total row). The three time windows share one scale, so
    they can be compared with each other; the Total column has its own scale. Darker green = more closures."""
    body = table.iloc[:-1] if len(table) else table
    slot_max = max([int(body[c].max()) for c in SLOT_NAMES if c in body.columns] + [0])
    total_max = int(body[TOTAL].max()) if len(body) else 0
    cancel_max = int(body[CANCELLED].max()) if (len(body) and CANCELLED in body.columns) else 0
    fills: List[List[Optional[str]]] = []
    for _, r in body.iterrows():
        row: List[Optional[str]] = [None]
        for c in table.columns[1:]:
            v, top = int(r[c]), (total_max if c == TOTAL else cancel_max if c == CANCELLED
                                 else slot_max if c in SLOT_NAMES else 0)
            mix = _mix_red if c == CANCELLED else _mix
            row.append(mix(0.15 + 0.85 * v / top) if (v > 0 and top > 0) else None)
        fills.append(row)
    return fills


# ---------------------------------------------------------------- downloads
def to_excel(table: pd.DataFrame, frame: pd.DataFrame, labels: Dict[str, str], day, source: str) -> bytes:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, PatternFill
    from pending_consolidation import _write          # same look as the other workbooks

    wb = Workbook()
    ws = wb.active
    ws.title = "Closures by time"
    _write(ws, list(table.columns), table.values.tolist(), [40] + [16] * (len(table.columns) - 1), True)
    fills = heat_fills(table)
    for r, row in enumerate(fills, start=2):
        for c, colour in enumerate(row, start=1):
            if colour:
                ws.cell(r, c).fill = PatternFill("solid", fgColor=colour.lstrip("#"))
    for r in range(2, ws.max_row + 1):
        for c in range(2, ws.max_column + 1):
            ws.cell(r, c).alignment = Alignment(horizontal="center", vertical="top")
    note_row = ws.max_row + 2
    ws.cell(note_row, 1, f"Calls closed on {pd.Timestamp(day):%d %b %Y} · source: {source}. "
                         "Windows: 9 AM–1 PM, 1 PM–4 PM, 4 PM–8 PM (start included, end excluded)."
                         + (" Cancelled calls (source: Calls Registered report) are in their own column and are not part of the Total."
                            if CANCELLED in table.columns else ""))

    if CANCELLED not in table.columns:
        frame = frame[frame["Slot"] != CANCELLED]
    sel = frame[frame["__key"].isin(labels)].sort_values(["Franchise", "Closed At"], key=lambda s: s.str.casefold()
                                                         if s.dtype == object else s)
    detail = wb.create_sheet("Closed and cancelled calls")
    rows = [[r[0], r[1], r[2], r[3].to_pydatetime(), r[4], r[5]]
            for r in sel[["Franchise", "Ticket No", "Technician", "Closed At", "Slot", "Status"]].itertuples(index=False)]
    _write(detail, ["Franchise", "Ticket No", "Technician", "Closed At", "Slot", "Status"], rows, [40, 16, 26, 20, 24, 24])
    detail.auto_filter.ref = detail.dimensions
    for r in range(2, detail.max_row + 1):
        detail.cell(r, 4).number_format = "dd.mm.yyyy hh:mm"
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def to_png(table: pd.DataFrame, day, source: str, n_franchises: int) -> bytes:
    cols = list(table.columns)
    body = [[str(r[0])] + [f"{int(v):,}" for v in r[1:]] for r in table.iloc[:-1].itertuples(index=False)]
    fills = heat_fills(table)
    tot = table.iloc[-1]
    total = [str(tot.iloc[0])] + [f"{int(v):,}" for v in tot.iloc[1:]]
    footer = ("Calls closed per time window on the closure day (start of window included, end excluded). "
              "Darker green = more closures; the three windows share one colour scale. "
              + ("Cancelled calls (red) are shown apart and are not in the Total. " if CANCELLED in cols else "") +
              ""
              f"Source: {source}.")
    return E._draw_table("Closures by time", f"{n_franchises} franchise(s)  |  Closure day: {pd.Timestamp(day):%d %b %Y}",
                         cols, [3.6] + [1.7] * (len(cols) - 1), ["left"] + ["center"] * (len(cols) - 1),
                         body, fills, total, [E.HEADER_FILL] * len(cols), footer)


# ---------------------------------------------------------------- Streamlit tab
def _franchise_labels(frame: pd.DataFrame, base_analysis: Dict[str, Any]) -> Dict[str, str]:
    """{normalised key: name} for every franchise known from the reports, plus any in the closure file,
    so a franchise with no closures can still be picked (it shows zeros)."""
    labels: Dict[str, str] = {}
    try:
        from pending_followup import franchise_options
        for name in franchise_options(base_analysis):
            labels.setdefault(E.norm(name), name)
    except Exception:
        pass
    for name in frame["Franchise"].unique():
        labels.setdefault(E.norm(name), name)
    return dict(sorted(labels.items(), key=lambda kv: kv[1].casefold()))


def render_closure_slots(st, base_analysis: Dict[str, Any]) -> None:
    cache = st.session_state.setdefault("_closure_slots_cache", {})
    ckey = (st.session_state.get("_upload_fingerprint", "no_upload"), id(base_analysis))
    if ckey not in cache:
        cache.clear()
        cache[ckey] = closure_events(base_analysis)
    events = cache[ckey]
    if events["frame"] is None:
        st.info(events["message"])
        return
    frame, day, source = events["frame"], events["day"], events["source"]
    if events["no_time"]:
        st.warning("The closure date in this report has no time of day (every value is 00:00), so calls "
                   "cannot be split into time windows. Upload the Soft Closure report that carries the closing time.")
        return

    show_cancelled = bool(events.get("cancel_from_registered"))
    n_closed = int((frame["Slot"] != CANCELLED).sum())
    st.caption(f"Calls closed on {pd.Timestamp(day):%d %b %Y} · source: {source} · {n_closed:,} closures in the "
               "branch (calls whose soft-closure date is that day)."
               + (f" Cancelled calls: Calls Registered report ({int((frame['Slot'] == CANCELLED).sum()):,} on that day)."
                  if show_cancelled else ""))
    if not show_cancelled:
        st.caption("Upload the Calls Registered report as well to see the Cancelled column.")
    options = _franchise_labels(frame, base_analysis)
    every = st.checkbox("Select all franchises", key="cs_all")
    if every:
        chosen = list(options)
    else:
        picked = st.multiselect("Select franchises (one or more)", list(options.values()), key="cs_franchises")
        by_name = {v: k for k, v in options.items()}
        chosen = [by_name[p] for p in picked]
    if not chosen:
        st.info(f"{len(options)} franchises available. Select above to see their closures by time.")
        return
    labels = {k: options[k] for k in chosen}

    table = build_table(frame, labels, show_cancelled)
    fills = heat_fills(table)
    styles = []
    for i in range(len(table)):
        is_total = i == len(table) - 1
        row = ["background-color:#000000;color:#FFFFFF;font-weight:700;text-align:left" if is_total
               else "background-color:#FFFFFF;color:#1F2328;text-align:left"]
        for j in range(1, len(table.columns)):
            colour = "#000000" if is_total else (fills[i][j] or "#FFFFFF")
            row.append(f"background-color:{colour};color:{'#FFFFFF' if is_total else '#1F2328'};"
                       f"text-align:center;font-weight:{700 if is_total or j == len(table.columns) - 1 else 400}")
        styles.append(row)
    styler = table.style.apply(lambda _d: pd.DataFrame(styles, index=table.index, columns=table.columns), axis=None)
    picked = None
    try:
        event = st.dataframe(styler, hide_index=True, use_container_width=True, height=min(40 + 35 * len(table), 700),
                             on_select="rerun", selection_mode="single-cell", key="cs_table")
        picked = _picked_cell(event, table)
        st.caption("Click any number in the table to see the calls behind it.")
    except TypeError:                                         # older Streamlit without cell selection
        st.dataframe(styler, hide_index=True, use_container_width=True, height=min(40 + 35 * len(table), 700))
        a, b = st.columns(2)
        row_label = a.selectbox("Show calls for", list(table.iloc[:, 0]), key="cs_pick_row")
        col_label = b.selectbox("Column", list(table.columns), index=len(table.columns) - 1, key="cs_pick_col")
        picked = (int(table.index[table.iloc[:, 0] == row_label][0]), col_label)
    if picked:
        found = drill_down(frame, labels, table, *picked)
        if found:
            title, calls = found
            st.markdown(f"**{title}**")
            st.dataframe(calls, hide_index=True, use_container_width=True, height=min(40 + 35 * max(len(calls), 1), 600))
            if len(calls):
                buf = io.BytesIO()
                calls.to_excel(buf, index=False, sheet_name="Calls")
                st.download_button("↓  Download these calls (Excel)", data=buf.getvalue(),
                                   file_name=f"closure_calls_{pd.Timestamp(day):%Y-%m-%d}.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   key="cs_download_calls")
    st.caption("Windows: 9 AM–1 PM, 1 PM–4 PM, 4 PM–8 PM (start included, end excluded). Darker green = more closures; "
               "the three windows share one colour scale."
               + (" Cancelled calls are in their own column (red) and are not counted in the Total." if show_cancelled else ""))
    if OUTSIDE in table.columns:
        st.caption("Some calls were closed before 9 AM or after 8 PM: they are shown in their own column and "
                   "included in the Total.")

    stamp = f"{pd.Timestamp(day):%Y-%m-%d}"
    st.download_button("↓  Download closures by time (Excel)", data=to_excel(table, frame, labels, day, source),
                       file_name=f"closures_by_time_{stamp}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       use_container_width=True, key="cs_download")
    sig = (ckey, tuple(sorted(labels)))
    if st.button("↓  Create PNG to download", key="cs_mkpng"):
        with st.spinner("Drawing image…"):
            st.session_state["_closure_slots_png"] = (sig, to_png(table, day, source, len(labels)))
    held = st.session_state.get("_closure_slots_png")
    if held and held[0] == sig:
        st.download_button("↓  Download closures by time (PNG)", data=held[1], file_name=f"closures_by_time_{stamp}.png",
                           mime="image/png", use_container_width=True, type="primary", key="cs_download_png")

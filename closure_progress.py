"""Closure Progress: the first Pending Calls report becomes the reference (baseline); every later report
is compared against it to show how many of those calls have since been cleared.

This is an add-on, like problem_finder.py. It only READS what the engine already produced
(base_analysis), never changes an existing table, image or number, and app.py wraps it in a
try/except so a failure here can never break the views above it.

The baseline is also kept in a small JSON file (closure_baseline/ahmedabad_baseline.json) so it survives
a page refresh: upload report 1 today, report 2 later, and report 2 is compared with report 1.
"""
from __future__ import annotations

import io
import json
import os
from datetime import datetime
from zoneinfo import ZoneInfo
from typing import Any, Dict, List, Optional

import pandas as pd

import service_ops_engine_v3 as E
from service_ops_engine_v3 import clean_text

PENDING_MIN_AGE = 2     # the app's "pending" = calls older than 2 days
AGED = 4                # "aged" = older than 4 days (same as Problem Finder)
STORE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "closure_baseline")
STORE_FILE = os.path.join(STORE_DIR, "ahmedabad_baseline.json")


# --------------------------------------------------------------------------- baseline storage
# One reference per report day: {"2026-12-03": {...}, "2026-12-02": {...}}. Old days are trimmed.
KEEP_DAYS = 31


def _read_store() -> Dict[str, Any]:
    try:
        with open(STORE_FILE, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        return data.get("days", {}) if isinstance(data, dict) else {}
    except Exception:
        return {}


def _write_store(days: Dict[str, Any]) -> bool:
    try:
        os.makedirs(STORE_DIR, exist_ok=True)
        for old in sorted(days)[:-KEEP_DAYS]:
            days.pop(old, None)
        tmp = STORE_FILE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump({"days": days}, fh)
        os.replace(tmp, STORE_FILE)
        return True
    except Exception:
        return False


def load_saved_baseline(day: str) -> Optional[Dict[str, Any]]:
    data = _read_store().get(day)
    try:
        if data and isinstance(data.get("tickets"), dict):
            data["snapshot_ts"] = pd.Timestamp(data["snapshot_dt"])
            return data
    except Exception:
        pass
    return None


def save_baseline(day: str, filename: str, snapshot_dt: pd.Timestamp, source: str, tickets: Dict[str, Dict[str, Any]]) -> bool:
    days = _read_store()
    days[day] = {"filename": filename, "snapshot_dt": pd.Timestamp(snapshot_dt).isoformat(),
                 "timestamp_basis": source, "saved_at": datetime.now(ZoneInfo("Asia/Kolkata")).isoformat(timespec="seconds"),
                 "tickets": tickets}
    return _write_store(days)


def clear_saved_baseline(day: str) -> None:
    days = _read_store()
    if days.pop(day, None) is not None:
        _write_store(days)


# --------------------------------------------------------------------------- helpers
def _state_map(report: Dict[str, Any], reports: List[Dict[str, Any]]):
    """{ticket: {status, age, executive, franchise}} for the ACTIVE queue of one pending report,
    plus that report's exclusion stats. Uses the engine's own function, so it matches every other view."""
    grouped, _rows, stats = E.active_pending_data(report, reports)
    tcol = E.get_ticket_col(grouped)
    if not tcol or grouped.empty:
        return {}, stats
    return E._ticket_state_map(grouped, tcol), stats


def _is_aged(age: Any, over: int) -> bool:
    try:
        return float(age) > over
    except (TypeError, ValueError):
        return False


def _group_table(base_map: Dict[str, Dict[str, Any]], cur_map: Dict[str, Dict[str, Any]], cleared: set,
                 still: set, new: set, field: str, label: str) -> pd.DataFrame:
    rows: Dict[str, Dict[str, int]] = {}

    def slot(name: str) -> Dict[str, int]:
        return rows.setdefault(name or "Unspecified", {"base": 0, "cleared": 0, "still": 0, "new": 0, "now": 0,
                                                       "aged_base": 0, "aged_cleared": 0})
    for t, info in base_map.items():
        s = slot(info.get(field, ""))
        s["base"] += 1
        aged = _is_aged(info.get("age"), AGED)
        s["aged_base"] += int(aged)
        if t in cleared:
            s["cleared"] += 1
            s["aged_cleared"] += int(aged)
        elif t in still:
            s["still"] += 1
    for t, info in cur_map.items():
        s = slot(info.get(field, ""))
        s["now"] += 1
        if t in new:
            s["new"] += 1
    out = pd.DataFrame([
        {label: k, "Baseline": v["base"], "Cleared": v["cleared"],
         "Closure %": round(100.0 * v["cleared"] / v["base"], 1) if v["base"] else None,
         "Still pending": v["still"], "New since baseline": v["new"], "Now": v["now"],
         "Net change": v["now"] - v["base"],
         f"Aged >{AGED}d at baseline": v["aged_base"], f"Aged >{AGED}d cleared": v["aged_cleared"]}
        for k, v in rows.items()
    ])
    if out.empty:
        return out
    return out.sort_values(["Cleared", "Baseline", label], ascending=[False, False, True], kind="stable").reset_index(drop=True)


# --------------------------------------------------------------------------- core calculation
def _report_day(report: Dict[str, Any]) -> str:
    return E._report_period_end_date(report).isoformat()


def resolve_baseline(base_analysis: Dict[str, Any], allow_save: bool = True) -> Dict[str, Any]:
    """The reference is the FIRST Pending Calls report of the report's day. It is saved when that first report
    is uploaded; every later report of the same day is compared with it, and the next day starts afresh.

    status: 'ready' (comparison possible), 'saved_first' (this report just became today's reference),
            'same' (this report IS today's reference), 'older' (timed before the locked reference).
    """
    reports = base_analysis["reports"]
    current = base_analysis["current_pending_report"]
    cur_ts = pd.Timestamp(current["snapshot_dt"])
    day = _report_day(current)
    saved = load_saved_baseline(day)

    # Earlier reports of the same day uploaded together with this one.
    same_day_earlier = [r for r in base_analysis.get("pending_reports", [])
                        if _report_day(r) == day and E._is_before_report(r, current)]
    first_of_day = min(same_day_earlier, key=E._report_sort_key) if same_day_earlier else None

    if saved is not None and saved["snapshot_ts"] < cur_ts:
        return {"status": "ready", "day": day, "baseline": {
            "filename": saved.get("filename", ""), "snapshot_ts": saved["snapshot_ts"], "map": saved["tickets"],
            "origin": "saved", "basis": saved.get("timestamp_basis", ""), "report": None}}
    if saved is not None and saved["snapshot_ts"] == cur_ts:
        return {"status": "same", "day": day, "baseline": None,
                "message": "This is today's reference report (the first of the day), so there is nothing to compare yet. "
                           "Upload the next Pending Calls report of the day to see the improvement."}

    if saved is not None:
        # The day's reference is locked once saved: a report timed earlier than it is not compared and never replaces it.
        return {"status": "older", "day": day, "baseline": None,
                "message": f"This report ({cur_ts:%H:%M}) is timed earlier than today's saved reference "
                           f"({saved['snapshot_ts']:%H:%M}), so no comparison is shown. The reference stays fixed for the "
                           "whole day; use “Reset today's reference” below only if you want to start again."}

    # Nothing saved for this day yet: the first report becomes the reference.
    first = first_of_day or current
    fmap, _ = _state_map(first, reports)
    ok = save_baseline(day, first.get("filename", ""), first["snapshot_dt"], str(first.get("snapshot_source", "")), fmap) \
        if allow_save else False
    if first_of_day is not None:
        return {"status": "ready", "day": day, "baseline": {
            "filename": first.get("filename", ""), "snapshot_ts": pd.Timestamp(first["snapshot_dt"]), "map": fmap,
            "origin": "uploaded and saved" if ok else "uploaded", "basis": str(first.get("snapshot_source", "")),
            "report": first}}
    return {"status": "saved_first", "day": day, "baseline": None,
            "message": ("This is the first report of the day, so it is now today's reference"
                        + ("" if ok else " (for this session only; it could not be saved to disk)")
                        + ". Upload the next Pending Calls report today and the improvement on closures will appear here.")}


def compute_closure_progress(base_analysis: Dict[str, Any], baseline: Dict[str, Any],
                             scope_mode: str = "branch", selection: str = "") -> Dict[str, Any]:
    reports = base_analysis["reports"]
    current = base_analysis["current_pending_report"]
    cur_ts = pd.Timestamp(current["snapshot_dt"])
    base_all: Dict[str, Dict[str, Any]] = baseline["map"]
    cur_all, cur_stats = _state_map(current, reports)

    # Scope (branch / one franchise / one executive), matched the same way the app's own tabs match names.
    # Reference calls are scoped by the franchise/executive they had AT THE REFERENCE, latest calls by the
    # one they have NOW. A reference call counts as cleared only if it is gone from the whole branch queue.
    field = {"franchise": "franchise", "executive": "executive"}.get(scope_mode)
    target = E.norm(selection)
    if field:
        base_map = {t: i for t, i in base_all.items() if E.norm(i.get(field, "")) == target}
        cur_map = {t: i for t, i in cur_all.items() if E.norm(i.get(field, "")) == target}
    else:
        base_map, cur_map = base_all, cur_all

    base_ids, cur_ids = set(base_map), set(cur_map)
    cleared = base_ids - set(cur_all)
    still = base_ids & set(cur_all)
    new = cur_ids - set(base_all)

    # Why did a baseline call leave the queue? Only what the reports can actually show.
    soft_ids = set(cur_stats.get("soft_closed_ids", set())) | E.soft_closure_ticket_ids_as_of(reports, cur_ts)
    excluded_ids = set(cur_stats.get("excluded_ticket_ids", set()))
    cleared_soft = cleared & soft_ids
    cleared_excluded = (cleared & excluded_ids) - cleared_soft
    cleared_absent = cleared - cleared_soft - cleared_excluded

    def count_over(m: Dict[str, Dict[str, Any]], ids: set, over: int) -> int:
        return sum(1 for t in ids if _is_aged(m[t].get("age"), over))

    base_gt2 = count_over(base_map, base_ids, PENDING_MIN_AGE)
    cur_gt2 = count_over(cur_map, cur_ids, PENDING_MIN_AGE)
    aged_base = count_over(base_map, base_ids, AGED)
    aged_cleared = count_over(base_map, cleared, AGED)
    aged_still = count_over(cur_all, still, AGED)          # how old they are NOW

    base_total = len(base_ids)
    oldest_rows = []
    for t in sorted(still, key=lambda k: -float(cur_all[k].get("age") or 0))[:15]:
        c, b = cur_all[t], base_map[t]
        oldest_rows.append({"Ticket No": t, "Days Old at baseline": b.get("age"), "Days Old now": c.get("age"),
                            "Franchise": c.get("franchise"), "Executive": c.get("executive"), "Status": c.get("status")})

    cleared_rows = []
    for t in sorted(cleared, key=lambda k: -float(base_map[k].get("age") or 0)):
        b = base_map[t]
        how = ("Soft-closed (confirmed in closure report)" if t in cleared_soft else
               "Excluded from queue (call type / cancellation)" if t in cleared_excluded else
               "No longer in pending report")
        cleared_rows.append({"Ticket No": t, "Days Old at baseline": b.get("age"), "How it left the queue": how,
                             "Franchise": b.get("franchise"), "Executive": b.get("executive"), "Status at baseline": b.get("status")})

    return {
        "baseline_name": baseline.get("filename", ""), "baseline_ts": pd.Timestamp(baseline["snapshot_ts"]),
        "baseline_origin": baseline.get("origin", ""), "baseline_basis": baseline.get("basis", ""),
        "current_name": current.get("filename", ""), "current_ts": cur_ts,
        "hours_between": (cur_ts - pd.Timestamp(baseline["snapshot_ts"])).total_seconds() / 3600.0,
        "scope_mode": scope_mode, "scope_selection": selection,
        "base_total": base_total, "cur_total": len(cur_ids), "net_change": len(cur_ids) - base_total,
        "cleared": len(cleared), "closure_pct": (100.0 * len(cleared) / base_total) if base_total else None,
        "cleared_soft": len(cleared_soft), "cleared_excluded": len(cleared_excluded), "cleared_absent": len(cleared_absent),
        "still": len(still), "new": len(new),
        "base_gt2": base_gt2, "cur_gt2": cur_gt2,
        "aged_base": aged_base, "aged_cleared": aged_cleared, "aged_still_now": aged_still,
        "aged_clear_pct": (100.0 * aged_cleared / aged_base) if aged_base else None,
        "by_franchise": _group_table(base_map, cur_map, cleared, still, new, "franchise", "Franchise"),
        "by_executive": _group_table(base_map, cur_map, cleared, still, new, "executive", "Executive"),
        "oldest_still": pd.DataFrame(oldest_rows),
        "cleared_list": pd.DataFrame(cleared_rows),
    }


def to_excel(res: Dict[str, Any]) -> bytes:
    buf = io.BytesIO()
    summary = pd.DataFrame([
        ("Reference report", res["baseline_name"]), ("Reference snapshot", f"{res['baseline_ts']:%d %b %Y %H:%M}"),
        ("Latest report", res["current_name"]), ("Latest snapshot", f"{res['current_ts']:%d %b %Y %H:%M}"),
        ("Active calls at reference", res["base_total"]), ("Active calls now", res["cur_total"]),
        ("Net change", res["net_change"]), ("Reference calls cleared", res["cleared"]),
        ("Closure % of reference calls", None if res["closure_pct"] is None else round(res["closure_pct"], 1)),
        ("  of which soft-closed (confirmed)", res["cleared_soft"]),
        ("  of which excluded from queue", res["cleared_excluded"]),
        ("  of which no longer in pending report", res["cleared_absent"]),
        ("Reference calls still pending", res["still"]), ("New calls since reference", res["new"]),
        (f"Aged >{AGED}d at reference", res["aged_base"]), (f"Aged >{AGED}d cleared", res["aged_cleared"]),
    ], columns=["Measure", "Value"])
    with pd.ExcelWriter(buf, engine="xlsxwriter") as xw:
        summary.to_excel(xw, sheet_name="Summary", index=False)
        res["by_franchise"].to_excel(xw, sheet_name="By franchise", index=False)
        res["by_executive"].to_excel(xw, sheet_name="By executive", index=False)
        res["oldest_still"].to_excel(xw, sheet_name="Oldest still pending", index=False)
        res["cleared_list"].to_excel(xw, sheet_name="Cleared calls", index=False)
        for ws in xw.sheets.values():
            ws.set_column(0, 0, 34)
            ws.set_column(1, 12, 20)
    return buf.getvalue()


# --------------------------------------------------------------------------- report image (for the report picker)
def _fmt_signed(n: int) -> str:
    return "0" if int(n) == 0 else f"{int(n):+,}"


def _fmt_pct(v: Optional[float]) -> str:
    return "–" if v is None or pd.isna(v) else f"{v:.0f}%"


def _message_png(title: str, subtitle: str, message: str) -> bytes:
    return E._draw_table(title, subtitle, ["Closure progress"], [9.0], ["left"], [[message]], [[None]],
                         None, None, "", row_h=0.5, font=11)


def make_closure_progress_png(analysis: Dict[str, Any]) -> bytes:
    """Closure-progress report image, same table style as the other reports. `analysis` is the (scoped) view
    analysis the app already passes to every report builder."""
    mode = analysis.get("scope_mode", "branch")
    selection = analysis.get("scope_selection", "")
    scope = analysis.get("scope_label", "Ahmedabad Branch")
    cur = analysis["current_pending_report"]
    title = "Closure progress vs reference report"

    info = resolve_baseline(analysis)
    if info["status"] != "ready":
        saved = load_saved_baseline(info["day"])
        ref = (f"Reference: {saved.get('filename', '')} · {pd.Timestamp(saved['snapshot_dt']):%d %b %Y, %I:%M %p}"
               if saved else "")
        return _message_png(title, f"{scope}  |  {ref}" if ref else scope, info["message"])

    res = compute_closure_progress(analysis, info["baseline"], mode, selection)
    # Rows: the level below the current view (branch -> franchises, franchise -> executives, executive -> franchises).
    if mode == "franchise":
        table, name = res["by_executive"], "Executive"
    else:
        table, name = res["by_franchise"], "Franchise"
    aged_b, aged_c = f"Aged >{AGED}d at reference", f"Aged >{AGED}d cleared"
    headers = [name, "At reference", "Cleared", "Closure %", "Still pending", "New", "Now", "Net change", aged_b, aged_c]
    widths = [2.7, 1.2, 1.1, 1.1, 1.3, 0.9, 0.9, 1.2, 1.7, 1.6]
    aligns = ["center"] * len(headers)
    body, fills = [], []
    cp_vals = [None if pd.isna(v) else float(v) for v in table["Closure %"]] if not table.empty else []
    cp_fill = E._colour_column(cp_vals, True) if cp_vals else []
    for i, r in enumerate(table.itertuples(index=False)):
        d = dict(zip(table.columns, r))
        body.append([str(d[name]), f"{int(d['Baseline']):,}", f"{int(d['Cleared']):,}", _fmt_pct(d["Closure %"]),
                     f"{int(d['Still pending']):,}", f"{int(d['New since baseline']):,}", f"{int(d['Now']):,}",
                     _fmt_signed(d['Net change']), f"{int(d[aged_b.replace('at reference', 'at baseline')]):,}",
                     f"{int(d[aged_c]):,}"])
        row_fill: List[Optional[str]] = [None] * len(headers)
        row_fill[3] = cp_fill[i] if i < len(cp_fill) else None
        fills.append(row_fill)
    if not body:
        body, fills = [["No calls at the reference for this selection"] + [""] * (len(headers) - 1)], [[None] * len(headers)]
    total = [("Total" if mode != "branch" else "Branch total"), f"{res['base_total']:,}", f"{res['cleared']:,}",
             _fmt_pct(res["closure_pct"]), f"{res['still']:,}", f"{res['new']:,}", f"{res['cur_total']:,}",
             _fmt_signed(res['net_change']), f"{res['aged_base']:,}", f"{res['aged_cleared']:,}"]
    ref_ts, cur_ts = res["baseline_ts"], res["current_ts"]
    subtitle = (f"{scope}  |  Reference: {res['baseline_name'] or 'saved report'} · {ref_ts:%d %b %Y, %I:%M %p}"
                f"  |  Latest: {res['current_name']} · {cur_ts:%d %b %Y, %I:%M %p}")
    footer = (f"Reference = first Pending Calls report of the day. Cleared = reference calls no longer in the active queue "
              f"({res['cleared_soft']:,} confirmed soft-closed, {res['cleared_excluded']:,} excluded from queue, "
              f"{res['cleared_absent']:,} no longer in the pending report). Closure % = Cleared ÷ At reference. "
              f"New = calls not in the reference. Aged = older than {AGED} days at the reference. "
              "A call missing from a later report is not proof of closure.")
    return E._draw_table(title, subtitle, headers, widths, aligns, body, fills, total,
                         [E.HEADER_FILL] * len(headers), footer)


# --------------------------------------------------------------------------- Streamlit section
def _rerun(st) -> None:
    (getattr(st, "rerun", None) or getattr(st, "experimental_rerun"))()


def _show_reference(st, day: str, current: Optional[Dict[str, Any]] = None) -> None:
    """Always say which report and time is the day's reference (and which report it is compared with)."""
    saved = load_saved_baseline(day)
    if saved is None:
        return
    ts = pd.Timestamp(saved["snapshot_dt"])
    basis_ok = "filename" in str(saved.get("timestamp_basis", "")).lower()
    line = (f"**Reference for {pd.Timestamp(day):%d %b %Y}:** {saved.get('filename') or 'saved report'}  \n"
            f"**Reference time:** {ts:%d %b %Y, %I:%M %p}" + ("" if basis_ok else " (report date; export time not in file name)"))
    if current is not None:
        cts = pd.Timestamp(current["snapshot_dt"])
        line += (f"  \n**Compared with (latest):** {current.get('filename', '')}  \n"
                 f"**Latest time:** {cts:%d %b %Y, %I:%M %p}")
    st.info(line)


def render_closure_progress(st, base_analysis: Dict[str, Any], scope_mode: str = "branch", selection: str = "") -> None:
    st.markdown("---")
    st.subheader("Closure progress vs reference report")
    st.caption("The first Pending Calls report of each day is saved as that day's reference. Each later report "
               "of the day is compared with it to show how many of those calls have been cleared. "
               "Existing views above are not affected.")

    info = resolve_baseline(base_analysis)
    if info["status"] != "ready":
        _show_reference(st, info["day"], base_analysis["current_pending_report"])
        st.info(info["message"])
        _reset_controls(st, base_analysis, info["day"], key="cp_a")
        return

    res = compute_closure_progress(base_analysis, info["baseline"], scope_mode, selection)
    _show_reference(st, info["day"], base_analysis["current_pending_report"])
    scope_txt = ("the whole branch" if scope_mode == "branch" else
                 f"franchise {selection}" if scope_mode == "franchise" else f"executive {selection}")
    st.caption(f"Showing {scope_txt} · {res['hours_between']:.1f} hours between the reference and the latest report.")

    c1, c2, c3 = st.columns(3)
    c1.metric("Calls at reference", f"{res['base_total']:,}")
    c2.metric("Calls now", f"{res['cur_total']:,}", delta=f"{res['net_change']:+,}", delta_color="inverse")
    pct = "–" if res["closure_pct"] is None else f"{res['closure_pct']:.1f}%"
    c3.metric("Reference calls cleared", f"{res['cleared']:,}", delta=pct)

    d1, d2, d3 = st.columns(3)
    d1.metric("Still pending", f"{res['still']:,}")
    d2.metric("New since reference", f"{res['new']:,}")
    d3.metric(f"Aged >{AGED} days cleared", f"{res['aged_cleared']:,} of {res['aged_base']:,}",
              delta=None if res["aged_clear_pct"] is None else f"{res['aged_clear_pct']:.0f}%")

    st.caption(
        f"Of the {res['cleared']:,} cleared: {res['cleared_soft']:,} soft-closed (confirmed in the closure report), "
        f"{res['cleared_excluded']:,} moved out of the active queue (excluded call type / cancellation), "
        f"{res['cleared_absent']:,} simply no longer in the pending report. "
        f"Calls older than {PENDING_MIN_AGE} days: {res['base_gt2']:,} → {res['cur_gt2']:,}.")

    tab_f, tab_e, tab_o, tab_c = st.tabs(["By franchise", "By executive", "Oldest still pending", "Cleared calls"])
    with tab_f:
        st.dataframe(res["by_franchise"], hide_index=True, use_container_width=True)
    with tab_e:
        st.dataframe(res["by_executive"], hide_index=True, use_container_width=True)
    with tab_o:
        if res["oldest_still"].empty:
            st.success("None of the reference calls are still pending.")
        else:
            st.dataframe(res["oldest_still"], hide_index=True, use_container_width=True)
    with tab_c:
        st.dataframe(res["cleared_list"], hide_index=True, use_container_width=True, height=360)

    try:
        st.download_button("↓  Download closure progress (Excel)", data=to_excel(res),
                           file_name=f"ahmedabad_branch_closure_progress{'_' + E.norm(selection) if selection else ''}_{res['current_ts']:%Y-%m-%d_%H%M}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           key="cp_download")
    except Exception as exc:
        st.caption(f"Excel download unavailable ({type(exc).__name__}).")
    _reset_controls(st, base_analysis, info["day"], key="cp_b")


def parse_reference_file(name: str, raw: bytes, reports: List[Dict[str, Any]]) -> Dict[str, Any]:
    """Read an uploaded Excel/CSV and return it as a Pending Calls report dict (same shape the app uses)."""
    if name.lower().endswith(".csv"):
        df = pd.read_csv(io.BytesIO(raw), dtype=object)
        kind = E._classify(df)
        ts = E._filename_timestamp(name)
        rep = {"filename": name, "bytes": len(raw), "report_type": kind, "df": df, "header_row_excel": 1,
               "metadata": "CSV report (date range not embedded)", "period_start": None, "period_end": None,
               "snapshot_dt": ts if ts is not None else pd.Timestamp.now().floor("min"),
               "snapshot_source": "timestamp in filename" if ts is not None else "upload time fallback",
               "upload_order": 0, "rows": len(df)}
    else:
        rep = E.parse_report(name, raw, 0)
    if rep["report_type"] != "pending_calls":
        raise ValueError(f"this looks like a {str(rep['report_type']).replace('_', ' ')} report; "
                         "the reference must be a Pending Calls report")
    return rep


def _reset_controls(st, base_analysis: Dict[str, Any], day: str, key: str) -> None:
    with st.expander("Reference settings"):
        saved = load_saved_baseline(day)
        if saved:
            st.write(f"Reference for {pd.Timestamp(day):%d %b %Y}: **{saved.get('filename', '')}** · "
                     f"{pd.Timestamp(saved['snapshot_dt']):%H:%M} · {len(saved['tickets']):,} calls")
        else:
            st.write(f"No reference saved for {pd.Timestamp(day):%d %b %Y} yet.")
        st.markdown("**Choose a different reference report**")
        up = st.file_uploader("Pending Calls report (Excel or CSV) to use as the reference",
                              type=["xlsx", "xls", "csv"], key=f"{key}_ref_upload")
        if up is not None:
            try:
                ref_rep = parse_reference_file(up.name, up.getvalue(), base_analysis["reports"])
            except Exception as exc:
                st.error(f"Could not use {up.name}: {exc}")
            else:
                ts = pd.Timestamp(ref_rep["snapshot_dt"])
                st.caption(f"Read {ref_rep['rows']:,} rows from {up.name}. Check the date and time below; "
                           "they decide which later reports it can be compared with.")
                tag = f"{key}_{up.name}_{up.size}"
                d_in = st.date_input("Reference date", value=ts.date(), key=f"{tag}_d")
                t_in = st.time_input("Reference time", value=ts.time().replace(second=0, microsecond=0), key=f"{tag}_t")
                new_ts = pd.Timestamp.combine(d_in, t_in)
                latest_ts = pd.Timestamp(base_analysis["current_pending_report"]["snapshot_dt"])
                if new_ts >= latest_ts:
                    st.warning(f"This reference ({new_ts:%d %b %Y %H:%M}) is not earlier than the latest report "
                               f"({latest_ts:%d %b %Y %H:%M}), so no comparison can be shown with it.")
                if st.button(f"Set as reference for {pd.Timestamp(day):%d %b %Y}", key=f"{tag}_set", type="primary"):
                    ref_rep["snapshot_dt"] = new_ts
                    fmap, _ = _state_map(ref_rep, base_analysis["reports"])
                    basis = ref_rep.get("snapshot_source", "") if new_ts == ts else "set by user"
                    if save_baseline(day, up.name, new_ts, str(basis), fmap):
                        _rerun(st)
                    else:
                        st.error("Could not save the reference to disk.")
        a, b = st.columns(2)
        if a.button("Reset today's reference", key=f"{key}_reset",
                    help="Forget this day's reference. The first uploaded report of the day becomes the new one."):
            clear_saved_baseline(day)
            _rerun(st)
        if b.button("Use current report as today's reference", key=f"{key}_use_current"):
            cur = base_analysis["current_pending_report"]
            m, _ = _state_map(cur, base_analysis["reports"])
            save_baseline(day, cur.get("filename", ""), cur["snapshot_dt"], str(cur.get("snapshot_source", "")), m)
            _rerun(st)

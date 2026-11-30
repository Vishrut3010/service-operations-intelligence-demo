"""Heatmap-style report images (red / yellow / green scale) for the Service Operations app.

Three report images share one look (light-blue header, Excel-style 3-colour scale):
  * make_group_heatmap_png(analysis, "executive")  - executive-wise pendency, closures, CSS, coverage, AMC
  * make_group_heatmap_png(analysis, "franchise")  - same columns, franchise-wise
  * make_top_pending_heatmap_png(analysis)         - oldest pending calls, Days Old shaded

All numbers come from the same analysis dict the existing report images use.
"""
from __future__ import annotations

import io
import textwrap
from typing import Any, Dict, List, Optional, Sequence

import pandas as pd

from service_ops_engine_v3 import (
    SOFT_EXCLUDE_MARKERS,
    _daily_completed_rows,
    _valid_datetime_series,
    get_ticket_col,
    _filter_to_scope,
    _productivity_source_for_date,
    clean_text,
    excluded_executive_mask,
    find_col,
    norm,
)

# Excel's default 3-colour scale.
RED, YELLOW, GREEN = (248, 105, 107), (255, 235, 132), (99, 190, 123)
HEADER_FILL = "#DCE6F1"
GRID = "#C4C9D0"
TEXT = "#1F2328"

# ">3 Days" / ">4 Days" columns = MORE THAN 3 / 4 days (strictly greater), as in the IFB Pending Call Bot.
AGED_A, AGED_B = 3, 4

EXEC_ALIASES = ["Service Executive Name", "Branch Exe Name", "Branch Executive Name", "Executive Name"]
FRANCHISE_ALIASES = ["Franchise Name", "FrName", "Franchise"]


# --------------------------------------------------------------------------- data
def _aliases(group: str) -> Sequence[str]:
    return EXEC_ALIASES if group == "executive" else FRANCHISE_ALIASES


def _keys(df: pd.DataFrame, group: str, blank: str) -> Optional[pd.DataFrame]:
    """Return df with __key / __label columns, or None if the grouping column is missing."""
    col = find_col(df, _aliases(group)) if df is not None and not df.empty else None
    if col is None:
        return None
    out = df.copy()
    labels = out[col].map(clean_text)
    out["__label"] = labels.where(labels.ne(""), blank)
    out["__key"] = out["__label"].map(norm)
    return out



def _bot_soft_closure_rows(analysis: Dict[str, Any]):
    """Closures exactly as the IFB bot counts them (insights.py, _soft_scope).

    Uses the Soft Closure report only: tickets de-duplicated (first row kept), rows whose
    Call Book Date / Soft Closure Date cannot be read dropped, the closure day is the LATEST
    Soft Closure Date in the file, and Courtesy Visit / Mandatory Calls are left out.
    Returns (frame, closure_day) or (None, None) when no Soft Closure report is available.
    """
    orders = analysis.get("selected_report_orders", {}) or {}
    wanted = orders.get("soft_closure")
    cands = [r for r in analysis.get("reports", []) if r.get("report_type") == "soft_closure"
             and r.get("df") is not None and not r["df"].empty]
    if not cands:
        return None, None
    rep = next((r for r in cands if wanted is not None and int(r.get("upload_order", -1)) == int(wanted)), None)
    rep = rep or max(cands, key=lambda r: int(r.get("upload_order", 0)))
    df = rep["df"].copy()
    sc_col = find_col(df, ["Soft Closure Date", "Soft Closed Date", "SoftClosureDate"])
    if sc_col is None:
        return None, None
    tk = get_ticket_col(df)
    if tk:
        df = df.drop_duplicates(subset=tk, keep="first")          # bot: drop_duplicates("Ticket No", keep="first")
    sc = _valid_datetime_series(df[sc_col])
    ok = sc.notna()
    cb_col = find_col(df, ["Call Book Date"])
    if cb_col:
        ok &= _valid_datetime_series(df[cb_col]).notna()           # bot drops rows with unreadable book date too
    df, sc = df.loc[ok].copy(), sc.loc[ok]
    if df.empty:
        return None, None
    day_ts = sc.dt.normalize().max()                               # bot: latest closure date in the file
    df = df.loc[sc.dt.normalize().eq(day_ts)].copy()
    ct = find_col(df, ["Call Type", "CallType"])
    if ct:
        df = df.loc[~df[ct].map(lambda v: norm(v) in SOFT_EXCLUDE_MARKERS)].copy()
    return df, day_ts.date()


def _closure_note(t: Dict[str, Any]) -> str:
    src, d = t.get("closure_source"), t.get("closure_day")
    if src == "Soft Closure report":
        return f"Closures = Soft Closure report, latest date in file ({d:%d %b %Y})."
    if src:
        return f"Closures = {src} for {d:%d %b %Y} (no Soft Closure report uploaded)."
    return ""


def build_group_table(analysis: Dict[str, Any], group: str = "executive") -> Dict[str, Any]:
    """Compute one row per executive/franchise plus a Grand Total row."""
    blank = "Not assigned" if group == "executive" else "Unspecified"
    mode = analysis.get("scope_mode", "branch")
    selection = analysis.get("scope_selection", "")
    day = analysis["analysis_date"]
    rows: Dict[str, Dict[str, Any]] = {}

    def row(key: str, label: str) -> Dict[str, Any]:
        if key not in rows:
            rows[key] = {"label": label, "d0": 0, "d1": 0, "a": 0, "b": 0, "pending": 0,
                         "closures": None, "css_n": None, "happy": 0, "nothappy": 0, "amc": None}
        return rows[key]

    # --- pending (already scoped by scope_analysis)
    pend = _keys(analysis["priorities"], group, blank)
    if pend is not None:
        days = pd.to_numeric(pend["Days Old"], errors="coerce").fillna(0).astype(int)
        for key, label, d in zip(pend["__key"], pend["__label"], days):
            r = row(key, label)
            r["pending"] += 1
            r["d0"] += int(d == 0)
            r["d1"] += int(d == 1)
            r["a"] += int(d > AGED_A)
            r["b"] += int(d > AGED_B)

    # --- closures: bot method (Soft Closure report, latest day in file); else Calls Registered fallback
    has_closures = False
    closure_day, closure_source = day, None
    done, cday = _bot_soft_closure_rows(analysis)
    if done is not None:
        closure_day, closure_source = cday, "Soft Closure report"
        done, _ = _filter_to_scope(done, mode, selection)
        done = _keys(done.loc[~excluded_executive_mask(done)], group, blank)
        if done is not None:
            has_closures = True
            for key, label, n in done.groupby(["__key", "__label"], sort=False).size().reset_index().itertuples(index=False):
                r = row(key, label)
                r["closures"] = (r["closures"] or 0) + int(n)
    else:
        orders = analysis.get("selected_report_orders", {}) or {}
        src, _ = _productivity_source_for_date(
            analysis.get("reports", []), day, orders.get("soft_closure"), orders.get("calls_registered"))
        if src is not None:
            closure_source = "Calls Registered report"
            done = _daily_completed_rows(src["df"], day)
            if not done.empty:
                done = done.sort_values("__completion_timestamp", kind="stable").drop_duplicates("__ticket_key", keep="last")
                done, _ = _filter_to_scope(done, mode, selection)
                done = _keys(done.loc[~excluded_executive_mask(done)], group, blank)
                if done is not None:
                    has_closures = True
                    for key, label, n in done.groupby(["__key", "__label"], sort=False).size().reset_index().itertuples(index=False):
                        r = row(key, label)
                        r["closures"] = (r["closures"] or 0) + int(n)

    # --- CSAT feedback
    has_csat = False
    csat = analysis.get("csat")
    if csat is not None and not csat.empty:
        fb_col = find_col(csat, ["FeedBack", "Feedback", "Feedback Score"])
        if fb_col:
            c, _ = _filter_to_scope(csat, mode, selection)
            c = _keys(c.loc[~excluded_executive_mask(c)], group, blank)
            if c is not None:
                has_csat = True
                fb = c[fb_col].map(lambda v: clean_text(v).upper()).replace({"NOTHAPPY": "NOT HAPPY", "NOT_HAPPY": "NOT HAPPY"})
                keep = fb.isin(["HAPPY", "OK", "NOT HAPPY"])        # bot: Total = HAPPY + OK + NOT HAPPY
                c = c.loc[keep].assign(__fb=fb[keep])
                for (key, label), part in c.groupby(["__key", "__label"], sort=False):
                    r = row(key, label)
                    r["css_n"] = (r["css_n"] or 0) + len(part)
                    r["happy"] += int((part["__fb"] == "HAPPY").sum())
                    r["nothappy"] += int((part["__fb"] == "NOT HAPPY").sum())

    # --- AMC calls booked on the analysis date (Calls Registered)
    has_amc = False
    reg = analysis.get("registered_for_day")
    if reg is not None and not reg.empty:
        ct = find_col(reg, ["Call Type", "CallType"])
        tk = find_col(reg, ["TicketNo", "Ticket No", "Ticket Number"])
        if ct and tk:
            amc = reg.loc[reg[ct].map(lambda v: "amc" in norm(v))]
            amc, _ = _filter_to_scope(amc, mode, selection)
            amc = _keys(amc.loc[~excluded_executive_mask(amc)], group, blank)
            has_amc = amc is not None
            if amc is not None:
                for (key, label), part in amc.groupby(["__key", "__label"], sort=False):
                    r = row(key, label)
                    r["amc"] = int(part[tk].map(clean_text).nunique())

    # --- fill gaps so every row has numbers when the source exists
    for r in rows.values():
        if has_closures and r["closures"] is None:
            r["closures"] = 0
        if has_csat and r["css_n"] is None:
            r["css_n"] = 0
        if has_amc and r["amc"] is None:
            r["amc"] = 0

    def derive(r: Dict[str, Any]) -> None:
        n = r["css_n"]
        r["css_pct"] = (100.0 * (r["happy"] - r["nothappy"]) / n) if n else (0.0 if n == 0 else None)
        cl = r["closures"]
        r["coverage"] = (100.0 * n / cl) if (cl and n is not None) else (0.0 if cl == 0 and n is not None else None)

    data = sorted(rows.values(), key=lambda r: (-(r["closures"] or 0), -r["pending"], r["label"].lower()))
    for r in data:
        derive(r)

    total = {"label": "Grand Total", "d0": 0, "d1": 0, "a": 0, "b": 0, "pending": 0,
             "closures": 0 if has_closures else None, "css_n": 0 if has_csat else None,
             "happy": 0, "nothappy": 0, "amc": 0 if has_amc else None}
    for r in data:
        for k in ("d0", "d1", "a", "b", "pending", "happy", "nothappy"):
            total[k] += r[k]
        for k in ("closures", "css_n", "amc"):
            if total[k] is not None:
                total[k] += r[k] or 0
    derive(total)
    return {"rows": data, "total": total, "day": day, "group": group,
            "closure_day": closure_day, "closure_source": closure_source}


# --------------------------------------------------------------------------- drawing
def _lerp(c1, c2, t):
    return tuple(int(round(a + (b - a) * t)) for a, b in zip(c1, c2))


def _scale_color(value: Optional[float], lo: float, mid: float, hi: float, high_is_good: bool) -> Optional[str]:
    if value is None or hi == lo:
        return None
    lo_c, hi_c = (RED, GREEN) if high_is_good else (GREEN, RED)
    if value <= mid:
        t = 0.0 if mid == lo else (value - lo) / (mid - lo)
        rgb = _lerp(lo_c, YELLOW, max(0.0, min(1.0, t)))
    else:
        t = 0.0 if hi == mid else (value - mid) / (hi - mid)
        rgb = _lerp(YELLOW, hi_c, max(0.0, min(1.0, t)))
    return "#%02X%02X%02X" % rgb


def _fit(ax, renderer, text: str, max_px: float, **kw) -> str:
    """Trim text with an ellipsis until it fits max_px wide."""
    probe = ax.text(0, 0, text, **kw)
    s = text
    while s and probe.get_window_extent(renderer).width > max_px:
        s = s[:-2]
        probe.set_text(s.rstrip() + "…")
    out = probe.get_text()
    probe.remove()
    return out


def _draw_table(title: str, subtitle: str, headers: List[str], widths: List[float], aligns: List[str],
                body: List[List[str]], fills: List[List[Optional[str]]], total_row: Optional[List[str]],
                total_fills: Optional[List[Optional[str]]], footer: str, row_h: float = 0.40,
                font: float = 10.5, fixed_width: Optional[float] = None, title_size: float = 15) -> bytes:
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch, Rectangle

    scale = 100.0  # drawing units per inch
    if fixed_width:
        k = fixed_width / sum(widths)
        widths = [w * k for w in widths]
    W = sum(widths)
    n_rows = len(body) + 1 + (1 if total_row else 0)
    foot_lines = textwrap.wrap(footer, max(40, int(W * 12.5))) if footer else []
    head_h, pad = row_h * 1.15, 0.18
    title_h = 0.78 if subtitle else 0.50
    foot_h = (0.22 + 0.19 * len(foot_lines)) if foot_lines else 0.02
    H = title_h + head_h + row_h * (n_rows - 1) + foot_h + pad
    fig = plt.figure(figsize=(W + 2 * pad, H + pad), dpi=160, facecolor="white")
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, (W + 2 * pad) * scale)
    ax.set_ylim((H + pad) * scale, 0)
    ax.axis("off")
    renderer = fig.canvas.get_renderer()
    px_per_unit = fig.dpi / scale

    ax.text(pad * scale, (pad + 0.30) * scale, title, fontsize=title_size, fontweight="bold", color=TEXT, va="center")
    if subtitle:
        ax.text(pad * scale, (pad + 0.60) * scale, subtitle, fontsize=9, color="#5B6570", va="center")

    x0, y0 = pad * scale, (pad + title_h) * scale
    xs = [x0]
    for w in widths:
        xs.append(xs[-1] + w * scale)

    def cell(r_top, h, c, text, fill, bold=False):
        ax.add_patch(Rectangle((xs[c], r_top), xs[c + 1] - xs[c], h, facecolor=fill or "white",
                               edgecolor=GRID, linewidth=0.8))
        align = aligns[c]
        kw = dict(fontsize=font, fontweight="bold" if bold else "normal", color=TEXT, va="center")
        max_px = (xs[c + 1] - xs[c] - 0.16 * scale) * px_per_unit
        text = _fit(ax, renderer, text, max_px, **kw)
        cy = r_top + h / 2
        if align == "left":
            ax.text(xs[c] + 0.08 * scale, cy, text, ha="left", **kw)
        else:
            ax.text((xs[c] + xs[c + 1]) / 2, cy, text, ha="center", **kw)

    y = y0
    for c, h in enumerate(headers):
        cell(y, head_h * scale, c, h, HEADER_FILL, bold=True)
        # headers are always centred
    y += head_h * scale
    for r, vals in enumerate(body):
        for c, v in enumerate(vals):
            cell(y, row_h * scale, c, v, fills[r][c], bold=(c == 0 and aligns[0] == "center" and False))
        y += row_h * scale
    if total_row:
        for c, v in enumerate(total_row):
            cell(y, row_h * scale, c, v, total_fills[c] if total_fills else HEADER_FILL, bold=True)
        y += row_h * scale

    ax.add_patch(FancyBboxPatch((xs[0], y0), xs[-1] - xs[0], y - y0, boxstyle="round,pad=0,rounding_size=14",
                                facecolor="none", edgecolor="#AEB5BF", linewidth=1.2, mutation_aspect=1))
    for i, line in enumerate(foot_lines):
        ax.text(pad * scale, y + (0.22 + 0.19 * i) * scale, line, fontsize=8, color="#5B6570", va="center")

    buf = io.BytesIO()
    fig.savefig(buf, format="png", facecolor="white")
    plt.close(fig)
    return buf.getvalue()


def _pct(v: Optional[float]) -> str:
    return "—" if v is None else f"{int(round(v))}%"


def _num(v: Optional[int]) -> str:
    return "—" if v is None else f"{int(v):,}"


def make_group_heatmap_png(analysis: Dict[str, Any], group: str = "executive") -> bytes:
    """Executive-wise (or franchise-wise) heatmap table in the shared report format."""
    t = build_group_table(analysis, group)
    rows, total, day = t["rows"], t["total"], t["closure_day"]
    name = "Executive" if group == "executive" else "Franchise"
    headers = [name, "0 Days", "1 Day", f">{AGED_A} Days", f">{AGED_B} Days", "Total Pending",
               f"Closures {day:%d/%m}", "CSS", "CSS %", "Coverage", "AMC"]
    widths = [2.7, 1.0, 1.0, 1.05, 1.05, 1.35, 1.5, 0.9, 1.05, 1.2, 0.9]
    aligns = ["center"] + ["center"] * 10
    # (key, high_is_good or None for uncoloured, formatter)
    spec = [("d0", None, _num), ("d1", None, _num), ("a", False, _num), ("b", False, _num),
            ("pending", False, _num), ("closures", True, _num), ("css_n", True, _num),
            ("css_pct", True, _pct), ("coverage", True, _pct), ("amc", True, _num)]

    scale_pts = {}
    for key, good, _ in spec:
        if good is None:
            continue
        vals = sorted(r[key] for r in rows if r.get(key) is not None)
        if vals:
            mid = vals[len(vals) // 2] if len(vals) % 2 else (vals[len(vals) // 2 - 1] + vals[len(vals) // 2]) / 2
            scale_pts[key] = (vals[0], mid, vals[-1])

    body, fills = [], []
    for r in rows:
        body.append([r["label"]] + [fmt(r.get(key)) for key, _, fmt in spec])
        fr: List[Optional[str]] = [None]
        for key, good, _ in spec:
            if good is None or key not in scale_pts:
                fr.append(None)
            else:
                lo, mid, hi = scale_pts[key]
                fr.append(_scale_color(r.get(key), lo, mid, hi, good))
        fills.append(fr)
    total_row = [total["label"]] + [fmt(total.get(key)) for key, _, fmt in spec]
    missing = []
    if total["closures"] is None:
        missing.append("closures (no Soft Closure / Calls Registered rows for this date)")
    if total["css_n"] is None:
        missing.append("CSS (no Customer Satisfaction report)")
    if total["amc"] is None:
        missing.append("AMC (no Calls Registered report)")
    snap = analysis["current_pending_report"]["snapshot_dt"]
    scope = analysis.get("scope_label", "Hyderabad Branch")
    subtitle = f"{scope}  |  Pending as of {snap:%d %b %Y, %I:%M %p}  |  Closures & feedback for {day:%d %b %Y}"
    footer = ("Colour scale per column: green = better, red = worse. "
              f">{AGED_A} / >{AGED_B} Days = more than {AGED_A} / {AGED_B} days old. "
              "CSS = (Happy − Not Happy) ÷ feedback received. Coverage = feedback received ÷ closures. "
              + _closure_note(t)
              + (("  Not available: " + "; ".join(missing) + ".") if missing else ""))
    return _draw_table(f"{name}-wise pendency & performance", subtitle, headers, widths, aligns,
                       body, fills, total_row, [HEADER_FILL] * len(total_row), footer)


def make_top_pending_heatmap_png(analysis: Dict[str, Any], n: int = 20) -> bytes:
    """Oldest pending calls table with the Days Old column shaded green -> red."""
    top = analysis["priorities"].head(n).copy()
    cols = [("Order", "No.", 0.6, "center"), ("Ticket No", "Ticket No.", 1.5, "center"),
            ("Days Old", "Days Old", 1.0, "center"), ("Customer Name", "Customer", 2.4, "left"),
            ("Franchise Name", "Franchise", 2.5, "left"), ("Service Executive Name", "Service Executive", 2.1, "left"),
            ("Technician Name", "Technician", 2.0, "left"), ("Call Type", "Call Type", 1.7, "left"),
            ("Status", "Status", 1.9, "left"), ("Pending Reason", "Pending Reason", 2.4, "left")]
    cols = [c for c in cols if c[0] in top.columns]
    if "Pending Reason" in [c[0] for c in cols] and top["Pending Reason"].map(clean_text).eq("").all():
        cols = [c for c in cols if c[0] != "Pending Reason"]
    days = pd.to_numeric(top["Days Old"], errors="coerce").fillna(0)
    # Fixed age scale so shading means the same thing on every day: 0 = green, 3 = yellow, 7+ = red.
    lo, mid, hi = 0.0, 3.0, 7.0
    body, fills = [], []
    for i, (_, r) in enumerate(top.iterrows()):
        body.append([clean_text(r.get(k)) for k, *_ in cols])
        fills.append([_scale_color(float(days.iloc[i]), lo, mid, hi, False) if k == "Days Old" else None
                      for k, *_ in cols])
    snap = analysis["current_pending_report"]["snapshot_dt"]
    scope = analysis.get("scope_label", "Hyderabad Branch")
    subtitle = (f"{scope}  |  As of {snap:%d %b %Y, %I:%M %p}  |  "
                f"{analysis['current_unique_tickets']:,} active pending tickets  |  Oldest first")
    return _draw_table(f"Top {len(top)} pending calls", subtitle, [c[1] for c in cols], [c[2] for c in cols],
                       [c[3] for c in cols], body, fills, None, None,
                       "Sorted only by Days Old, highest to lowest. Shading: red = oldest, green = newest in this list.",
                       row_h=0.36, font=9.5)


# --------------------------------------------------------------------------- branch summary
def _section(title, headers, widths, rows, fills, fixed_width, font=9.8, subtitle="", total=None):
    """One compact table section; shows a 'No data' row when empty."""
    if not rows:
        rows = [["No data available"] + [""] * (len(headers) - 1)]
        fills = [[None] * len(headers)]
    aligns = ["left"] + ["center"] * (len(headers) - 1)
    return _draw_table(title, subtitle, headers, widths, aligns, rows, fills, total,
                       [HEADER_FILL] * len(headers) if total else None, "", row_h=0.37, font=font,
                       fixed_width=fixed_width, title_size=12)


def _colour_column(values: List[Optional[float]], high_is_good: bool) -> List[Optional[str]]:
    vals = sorted(v for v in values if v is not None)
    if not vals:
        return [None] * len(values)
    n = len(vals)
    mid = vals[n // 2] if n % 2 else (vals[n // 2 - 1] + vals[n // 2]) / 2
    return [_scale_color(v, vals[0], mid, vals[-1], high_is_good) for v in values]


def _text_png(lines: List[str], width_in: float, size: float = 8.2) -> bytes:
    import matplotlib.pyplot as plt
    h = 0.12 + 0.21 * len(lines)
    fig = plt.figure(figsize=(width_in, h), dpi=160, facecolor="white")
    for i, line in enumerate(lines):
        fig.text(0.18 / width_in, 1 - (0.14 + 0.21 * i) / h, line, fontsize=size, color="#5B6570", va="center")
    buf = io.BytesIO()
    fig.savefig(buf, format="png", facecolor="white")
    plt.close(fig)
    return buf.getvalue()


def make_branch_summary_png(analysis: Dict[str, Any]) -> bytes:
    """Clean one-page branch summary built from stacked heatmap-style tables."""
    from PIL import Image

    FULL, HALF = 16.8, 8.22
    snap = analysis["current_pending_report"]["snapshot_dt"]
    scope = analysis.get("scope_label", "Hyderabad Branch")
    tbl = build_group_table(analysis, "executive")
    day = tbl["closure_day"]
    tot = tbl["total"]
    pri = analysis["priorities"]
    days = pd.to_numeric(pri["Days Old"], errors="coerce").fillna(0).astype(int) if len(pri) else pd.Series([], dtype=int)

    # 1) headline strip
    ages = {r["Age Bucket"]: int(r["Unique Tickets"]) for _, r in analysis["age_summary"].iterrows()}
    head_h = ["Active Pending", "0 Days", "1 Day", "2 Days", "3 Days", "4–6 Days", "7+ Days", ">2 Days",
              f"Closures {day:%d/%m}", "CSS %", "Coverage", "AMC"]
    head_v = [_num(len(pri)), _num(ages.get("0 days", 0)), _num(ages.get("1 day", 0)), _num(ages.get("2 days", 0)),
              _num(ages.get("3 days", 0)), _num(ages.get("4–6 days", 0)), _num(ages.get("7+ days", 0)),
              _num(int((days > 2).sum())), _num(tot["closures"]), _pct(tot["css_pct"]), _pct(tot["coverage"]), _num(tot["amc"])]
    red_soft, amber_soft = "#F8B4B5", "#FFE699"
    head_f: List[Optional[str]] = [None] * len(head_v)
    head_f[6] = red_soft if ages.get("7+ days", 0) else None
    head_f[7] = amber_soft if int((days > 2).sum()) else None
    subtitle = f"{scope}  |  Pending as of {snap:%d %b %Y, %I:%M %p}  |  Closures & feedback for {day:%d %b %Y}"
    parts = [_draw_table("Service Operations — Branch Summary", subtitle, head_h,
                         [1.3] + [0.9] * 7 + [1.2, 0.9, 1.0, 0.8], ["center"] * 12, [head_v], [head_f],
                         None, None, "", row_h=0.46, font=11, fixed_width=FULL, title_size=15)]

    # 2) executive-wise table (same as the executive heatmap)
    ex_rows = tbl["rows"]
    keys = [("d0", None, _num), ("d1", None, _num), ("a", False, _num), ("b", False, _num), ("pending", False, _num),
            ("closures", True, _num), ("css_n", True, _num), ("css_pct", True, _pct), ("coverage", True, _pct),
            ("amc", True, _num)]
    cols_fill = {k: _colour_column([r.get(k) for r in ex_rows], good) for k, good, _ in keys if good is not None}
    body = [[r["label"]] + [fmt(r.get(k)) for k, _, fmt in keys] for r in ex_rows]
    fills = [[None] + [cols_fill[k][i] if k in cols_fill else None for k, _, _ in keys] for i in range(len(ex_rows))]
    total_row = [tot["label"]] + [fmt(tot.get(k)) for k, _, fmt in keys]
    parts.append(_section("Executive-wise", ["Executive", "0 Days", "1 Day", f">{AGED_A} Days", f">{AGED_B} Days",
                                             "Total Pending", f"Closures {day:%d/%m}", "CSS", "CSS %", "Coverage", "AMC"],
                          [2.7, 1.0, 1.0, 1.05, 1.05, 1.35, 1.5, 0.9, 1.05, 1.2, 0.9], body, fills, FULL,
                          font=10.2, total=total_row))

    # 3) reasons | franchises with aged calls
    reasons = analysis["pendency_reason_summary"].head(6)
    r_share = [float(v) for v in reasons.get("Share of Recorded Reasons (%)", [])]
    reason_sec = _section("Reason for pendency",
                          ["Reason", "Tickets", "Share"], [3.6, 1.1, 1.1],
                          [[clean_text(r["Reason"]), _num(r["Tickets"]), f"{v:.0f}%"] for (_, r), v in zip(reasons.iterrows(), r_share)],
                          [[None, None, None] for _ in r_share], HALF)
    fr = analysis["franchise_summary"].head(6)
    fr_a = [float(v) for v in fr.get("Aged >2 Days", [])]
    fr_b = [float(v) for v in fr.get("Aged 7+ Days", [])]
    fr_sec = _section("Franchises with the most aged calls",
                      ["Franchise", "Pending", ">2 Days", "7+ Days"], [3.0, 1.0, 1.0, 1.0],
                      [[clean_text(r["Franchise"]), _num(r["Pending Tickets"]), _num(r["Aged >2 Days"]), _num(r["Aged 7+ Days"])]
                       for _, r in fr.iterrows()],
                      [[None, None, a, b] for a, b in zip(_colour_column(fr_a, False), _colour_column(fr_b, False))], HALF)
    parts.append(("row", [reason_sec, fr_sec]))

    # 4) SA productivity | customer feedback
    sa = analysis.get("sa_productivity_hierarchy", pd.DataFrame())
    sa_rows, sa_fills = [], []
    if sa is not None and not sa.empty:
        sa6 = sa.sort_values("Calls Done", ascending=False, kind="stable").head(6)
        pct = [float(v) for v in pd.to_numeric(sa6["Target Achievement (%)"], errors="coerce").fillna(0)]
        sa_rows = [[clean_text(r["Service Ambassador"]), clean_text(r["Franchise"]), f"{int(r['Calls Done'])}/{int(r['Daily Target'])}",
                    f"{p:.0f}%"] for (_, r), p in zip(sa6.iterrows(), pct)]
        sa_fills = [[None, None, None, _scale_color(p_, 0.0, 75.0, 100.0, True)] for p_ in pct]
    sa_sec = _section("Service ambassador closures vs daily target (top 6)",
                      ["Service Ambassador", "Franchise", "Done / Target", "Achieved"], [2.2, 2.6, 1.3, 1.1],
                      sa_rows, sa_fills, HALF)
    fm = analysis.get("csat_metrics", {})
    fb_rows = []
    if fm.get("total"):
        t_ = fm["total"]
        for lab, n in (("HAPPY", fm["happy"]), ("OK", fm["ok"]), ("NOT HAPPY", fm["not_happy"])):
            fb_rows.append([lab, _num(n), f"{100.0 * n / t_:.0f}%"])
        fb_rows.append(["CSS", _num(t_), _pct(fm.get("css_pct"))])
    fb_fill = [[None, None, None]] * len(fb_rows)
    fb_sec = _section("Customer feedback", ["Feedback", "Count", "Share"], [3.0, 1.2, 1.2], fb_rows, fb_fill, HALF)
    parts.append(("row", [sa_sec, fb_sec]))

    # 5) footer notes
    dq = analysis.get("data_quality_metrics", {})
    notes = [
        f"Pending leaves out Courtesy Visit / Dealer Defective calls ({int(dq.get('excluded_call_type_tickets', 0)):,}), "
        f"soft-closure / cancellation-request verification ({int(dq.get('cancellation_request_tickets_excluded', 0)):,}) and soft-closed tickets ({int(dq.get('soft_closed_tickets_excluded', 0)):,}). "
        "Closures leave out Courtesy Visit and Mandatory Calls; " + _closure_note(tbl).lower() + " "
        "Calls with no executive and excluded executives are left out.",
        f"Colour scale per column: green = better, red = worse. >{AGED_A} / >{AGED_B} Days = more than {AGED_A} / {AGED_B} days old. "
        "CSS = (Happy − Not Happy) ÷ feedback received. Coverage = feedback received ÷ closures.",
        _snapshot_note(analysis),
    ]
    mc = analysis.get("movement_counts", {})
    if analysis.get("previous_pending_report"):
        notes.insert(2, f"Since previous snapshot — new: {int(mc.get('new', 0)):,}; continuing: {int(mc.get('continuing', 0)):,}; "
                        f"no longer listed: {int(mc.get('missing', 0)):,} (absence does not prove closure).")

    # ---- compose
    def img(b):
        return Image.open(io.BytesIO(b)).convert("RGB")

    rows_img = []
    for p_ in parts:
        if isinstance(p_, tuple):
            ims = [img(b) for b in p_[1]]
            h = max(i.height for i in ims)
            canvas = Image.new("RGB", (sum(i.width for i in ims), h), "white")
            x = 0
            for i in ims:
                canvas.paste(i, (x, 0))
                x += i.width
            rows_img.append(canvas)
        else:
            rows_img.append(img(p_))
    rows_img.append(img(_text_png(notes, FULL + 0.36)))
    width = max(i.width for i in rows_img)
    out = Image.new("RGB", (width, sum(i.height for i in rows_img)), "white")
    y = 0
    for i in rows_img:
        out.paste(i, (0, y))
        y += i.height
    buf = io.BytesIO()
    out.save(buf, format="PNG")
    return buf.getvalue()


def excluded_label() -> str:
    from service_ops_engine_v3 import excluded_call_type_label
    return excluded_call_type_label()


def _snapshot_note(analysis: Dict[str, Any]) -> str:
    from service_ops_engine_v3 import _snapshot_status
    return _snapshot_status(analysis).capitalize() + "  ·  Internal working report; validate source coverage."

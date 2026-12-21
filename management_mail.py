"""Management Summary mail draft: turns the numbers of the selected view into a ready-to-copy status mail
(status, company standard, how far behind). Read-only add-on: it only reads the analysis already built."""
from __future__ import annotations

from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

import service_ops_engine_v3 as E

# Company standards (editable on screen). Pending targets are "calls allowed"; CSS is a minimum %.
DEFAULT_STANDARDS = {"pending_2": 0, "pending_7": 0, "css": 95}


def _num(v) -> str:
    try:
        return f"{int(v):,}"
    except Exception:
        return "-"


def _gap_high(actual: int, limit: int, what: str) -> str:
    """For 'lower is better' measures (pending calls)."""
    if actual <= limit:
        return f"{what}: {actual:,} against a limit of {limit:,}. Within standard."
    return f"{what}: {actual:,} against a limit of {limit:,}. Lagging by {actual - limit:,} call{'' if actual - limit == 1 else 's'}."


def collect(analysis: Dict[str, Any]) -> Dict[str, Any]:
    """Pull every figure the mail needs; each block is optional so a missing report never breaks the draft."""
    mode = analysis.get("scope_mode", "branch")
    name = E.clean_text(analysis.get("scope_selection", "")) if mode != "branch" else ""
    d: Dict[str, Any] = {"scope": name or analysis.get("scope_label", "Branch"), "mode": mode,
                         "snap": analysis["current_pending_report"]["snapshot_dt"]}
    pri = analysis.get("priorities")
    days = (pd.to_numeric(pri["Days Old"], errors="coerce").fillna(0).astype(int)
            if pri is not None and len(pri) else pd.Series([], dtype=int))
    d["pending"] = int(len(days))
    d["over2"], d["over4"], d["over7"] = int((days > 2).sum()), int((days > 4).sum()), int((days > 6).sum())
    d["oldest"] = int(days.max()) if len(days) else 0
    try:                                           # the five oldest calls, for the franchise to act on
        tk, cu = E.get_ticket_col(pri), E.find_col(pri, ["Customer Name"])
        top = pri.assign(_d=days.to_numpy()).sort_values("_d", ascending=False, kind="stable").head(5)
        d["oldest_calls"] = [(E.clean_text(r[tk]), E.clean_text(r[cu]) if cu else "", int(r["_d"]))
                             for _, r in top.iterrows()]
    except Exception:
        d["oldest_calls"] = []
    try:
        ages = {r["Age Bucket"]: int(r["Unique Tickets"]) for _, r in analysis["age_summary"].iterrows()}
        d["over7"] = int(ages.get("7+ days", d["over7"]))
    except Exception:
        pass
    try:
        t = E.build_group_table(analysis, "executive")
        d["closure_day"], d["closures"], d["css_pct"] = t["closure_day"], t["total"].get("closures"), t["total"].get("css_pct")
        rows = [r for r in t["rows"] if r.get("pending")]
        d["executives"] = sorted(rows, key=lambda r: -(r.get("pending") or 0))[:5]
    except Exception:
        d["executives"] = []
    try:
        fm = analysis.get("csat_metrics", {}) or {}
        if fm.get("total"):
            d["css_pct"] = fm.get("css_pct", d.get("css_pct"))
            d["feedback"] = (int(fm["total"]), int(fm["happy"]), int(fm["ok"]), int(fm["not_happy"]))
            d["not_happy_ids"] = [E.clean_text(x) for x in (fm.get("not_happy_tickets") or [])]
    except Exception:
        pass
    try:
        fr = analysis["franchise_summary"].head(5)
        d["franchises"] = [(E.clean_text(r["Franchise"]), int(r["Pending Tickets"]), int(r["Aged >2 Days"]),
                            int(r["Aged 7+ Days"])) for _, r in fr.iterrows()]
    except Exception:
        d["franchises"] = []
    try:
        rs = analysis["pendency_reason_summary"].head(3)
        d["reasons"] = [(E.clean_text(r["Reason"]), int(r["Tickets"])) for _, r in rs.iterrows()]
    except Exception:
        d["reasons"] = []
    try:                                           # ticket IDs of NR and escalated calls
        from nr_calls import nr_calls
        from escalation_calls import escalation_calls
        for key, fn in (("nr_ids", nr_calls), ("esc_ids", escalation_calls)):
            f = fn(analysis).get("frame")
            d[key] = [str(x) for x in f["Ticket No"] if str(x)] if f is not None else []
    except Exception as exc:
        d["ids_error"] = f"{type(exc).__name__}: {exc}"
    return d


def build_mail(analysis: Dict[str, Any], std: Optional[Dict[str, float]] = None,
               add_pending: bool = False, add_blockers: bool = False) -> Tuple[str, str]:
    """A directive mail about CSS. Pending calls and blockers go in only when asked for, and each area
    appears only if it is behind the standard."""
    s = {**DEFAULT_STANDARDS, **(std or {})}
    d = collect(analysis)
    snap = pd.Timestamp(d["snap"])
    one = d["mode"] != "branch"                       # a mail to one franchise / executive
    who = d["scope"] if one else "the branch"
    subject = f"Action required - {'CSS - ' if not (add_pending or add_blockers) else ''}{d['scope']} - {snap:%d %b %Y}"
    L: List[str] = [f"Dear {d['scope']} Team," if one else "Dear Team,", ""]

    gaps: List[str] = []
    lag2, lag7 = d["over2"] > int(s["pending_2"]), d["over7"] > int(s["pending_7"])
    pending_gap = add_pending and (lag2 or lag7)   # left out unless asked for and behind standard
    for label, actual, limit in (("Pending more than 2 days", d["over2"], int(s["pending_2"])),
                                 ("Pending 7+ days", d["over7"], int(s["pending_7"]))):
        if add_pending and actual > limit:
            gaps.append(f"{label}\n   Standard: {limit:,}   |   Now: {actual:,}   |   Gap: {actual - limit:,}\n"
                        f"   Bring this down to {limit:,}. Every one of these calls must be closed or escalated.")
    css = d.get("css_pct")
    if css is not None and css < s["css"]:
        txt = (f"CSS\n   Standard: {s['css']:.0f}% and above   |   Now: {css:.0f}%   |   Gap: {s['css'] - css:.0f} points\n"
               "   CSS must reach the standard. Call back every Not Happy customer, fix the cause and close the loop.")
        if d.get("not_happy_ids"):
            ids = d["not_happy_ids"]
            txt += "\n   Not Happy tickets: " + ", ".join(ids[:15]) + (f" and {len(ids) - 15} more" if len(ids) > 15 else "")
        gaps.append(txt)

    if add_blockers:
        if d.get("ids_error"):
            L += ["[Could not list NR and escalation ticket IDs - " + d["ids_error"] + "]", ""]
        extra = [(label, d.get(key)) for label, key in (("NR (Negative Response) tickets", "nr_ids"),
                                                       ("Escalation tickets", "esc_ids"))]
    else:
        extra = []

    if gaps:
        L.append(f"As of {snap:%d %b %Y, %I:%M %p}, {who} is below the company standard in the following areas. "
                 "This needs to be corrected immediately.")
        L.append("")
        for i, g in enumerate(gaps, 1):
            L += [f"{i}. {g}", ""]
    else:
        checked = " and ".join((["CSS"] if css is not None else []) + (["pending calls"] if add_pending else []))
        L += [f"As of {snap:%d %b %Y, %I:%M %p}, {who} is within the company standard on {checked}. Maintain it."
              if checked else f"As of {snap:%d %b %Y, %I:%M %p}, no CSS feedback is available for {who}.", ""]

    if one and d.get("oldest_calls") and pending_gap:
        L.append("These must be closed first (oldest calls):")
        L += [f"- {t}" + (f" ({c})" if c else "") + f": {n} days old" for t, c, n in d["oldest_calls"]]
        L.append("")
    if not one and d.get("franchises") and pending_gap:
        lines = []
        for n, p, a, o in d["franchises"]:
            parts = ([f"{a:,} over 2 days"] if a > int(s["pending_2"]) else []) + \
                    ([f"{o:,} at 7+ days"] if o > int(s["pending_7"]) else [])
            if parts:
                lines.append(f"- {n}: " + ", ".join(parts))
        if lines:
            L += ["Franchises that must drive their aged calls down:"] + lines + [""]
    if add_blockers and d.get("reasons"):
        L.append("Clear these blockers without delay:")
        L += [f"- {n}: {t:,} calls" for n, t in d["reasons"]]
        L.append("")

    for label, ids in extra:                       # every ID, so none is missed
        if ids:
            L += [f"{label} ({len(ids)}): " + ", ".join(ids), ""]

    if pending_gap:
        L += ["Send your closure plan for these calls by end of day and update remarks on every pending call. "
              "Progress will be reviewed tomorrow and I expect these numbers to come down.", ""]
    elif gaps:
        L += ["Send your CSS improvement plan by end of day. "
              "Progress will be reviewed tomorrow and I expect the CSS to improve.", ""]
    L.append("Regards,")
    return subject, "\n".join(L)


def render_mail_draft(st, analysis: Dict[str, Any], key: str) -> None:
    """Button under the Management Summary: opens the draft with a copy icon on the subject and the body."""
    flag = f"mail_open_{key}"
    if st.button("✉  Draft mail", key=f"mail_btn_{key}", use_container_width=True):
        st.session_state[flag] = not st.session_state.get(flag, False)
    if not st.session_state.get(flag):
        return
    with st.expander("Company standards used in this mail (change if needed)", expanded=False):
        a, b, c = st.columns(3)
        std = {"pending_2": a.number_input("Pending >2 days (max)", 0, 10000, DEFAULT_STANDARDS["pending_2"], key=f"std2_{key}"),
               "pending_7": b.number_input("Pending 7+ days (max)", 0, 10000, DEFAULT_STANDARDS["pending_7"], key=f"std7_{key}"),
               "css": c.number_input("CSS % (95 and above)", 0, 100, DEFAULT_STANDARDS["css"], key=f"stdc_{key}")}
    x, y = st.columns(2)
    add_pending = x.checkbox("Add pending calls", key=f"mail_pending_{key}")
    add_blockers = y.checkbox("Add other points (blockers)", key=f"mail_blockers_{key}")
    target = analysis
    if analysis.get("scope_mode", "branch") == "branch":
        pri = analysis.get("priorities")
        col = E.find_col(pri, ["Franchise Name"]) if pri is not None and len(pri) else None
        names = sorted({E.clean_text(v) for v in pri[col]} - {""}, key=str.casefold) if col else []
        if names:
            pick = st.selectbox("Mail for", ["Whole branch"] + names, index=1, key=f"mail_fr_{key}")
            if pick != "Whole branch":
                try:
                    target = E.scope_analysis(analysis, "franchise", pick)
                except Exception as exc:
                    st.error(f"Could not prepare {pick} - {type(exc).__name__}: {exc}")
                    return
    try:
        subject, body = build_mail(target, std, add_pending, add_blockers)
    except Exception as exc:
        st.error(f"Could not draft the mail - {type(exc).__name__}: {exc}")
        return
    st.caption("Use the copy icon at the top right of each box, then paste into your mail.")
    st.markdown("**Subject**")
    st.code(subject, language=None)
    st.markdown("**Mail**")
    st.code(body, language=None)

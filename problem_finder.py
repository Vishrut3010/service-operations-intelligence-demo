"""Problem Finder: reads the numbers the app has already calculated and points at who and where the
backlog is concentrated. It is an add-on: it never changes the existing tables, images or logic, and it
only reports what the data shows (no guesses about causes)."""
from __future__ import annotations

from typing import Any, Dict, List, Optional

import pandas as pd

from service_ops_engine_v3 import build_group_table, clean_text, norm

AGED = 4            # "aged" = older than this many days (the app's >4 band and above)
VERY_AGED = 7       # "very aged" = older than this many days
NO_TECH_AGE = 2     # unassigned calls older than this are flagged
TARGET = 6          # SA daily target
TOP_N = 5
MIN_FEEDBACK = 5    # a franchise needs at least this many feedback rows to be ranked on CSS


def _text(df: pd.DataFrame, col: str, blank: str = "") -> pd.Series:
    if col not in df.columns:
        return pd.Series(blank, index=df.index)
    s = df[col].map(clean_text)
    return s.where(s.ne(""), blank)


def _pct(n: float, d: float) -> float:
    return 100.0 * n / d if d else 0.0


PENDING_MIN_AGE = 2   # the app's "pending" excludes calls aged 0-2 days (heatmap Total Pending = older than 2 days)


def _aged_closures(va: Dict[str, Any]):
    """Closures on the latest day counted like-for-like with pending: only calls that were OLDER than
    PENDING_MIN_AGE days (book date to closure date) when they were closed. Returns (DataFrame with
    __fr / __tech / __age, note). DataFrame is None when it cannot be worked out (no closure report or
    no readable Call Book Date)."""
    try:
        import service_ops_engine_v3 as E
        mode = va.get("scope_mode", "branch")
        sel = va.get("scope_selection", "")
        done, cday = E._bot_soft_closure_rows(va)
        closed_at = None
        if done is not None:
            sc_col = E.find_col(done, ["Soft Closure Date", "Soft Closed Date", "SoftClosureDate"])
            closed_at = E._valid_datetime_series(done[sc_col]) if sc_col else None
        else:
            orders = va.get("selected_report_orders", {}) or {}
            src, _ = E._productivity_source_for_date(va.get("reports", []), va["analysis_date"],
                                                     orders.get("soft_closure"), orders.get("calls_registered"))
            if src is None:
                return None, "No closure report was available, so closures could not be matched by call age."
            done = E._daily_completed_rows(src["df"], va["analysis_date"])
            if done.empty:
                return done, ""
            done = done.sort_values("__completion_timestamp", kind="stable").drop_duplicates("__ticket_key", keep="last")
            closed_at = done["__completion_timestamp"]
        done, _ = E._filter_to_scope(done, mode, sel)
        keep = ~E.excluded_executive_mask(done)
        done = done.loc[keep].copy()
        closed_at = closed_at.loc[done.index]
        cb_col = E.find_col(done, ["Call Book Date"])
        if cb_col is None:
            return None, "Closures could not be matched by call age because the closure report has no Call Book Date."
        booked = E._valid_datetime_series(done[cb_col])
        age = (pd.to_datetime(closed_at).dt.normalize() - pd.to_datetime(booked).dt.normalize()).dt.days
        fr_col = E.find_col(done, E.FRANCHISE_ALIASES)
        tech_col = E.find_col(done, ["Technician Name", "Service Ambassador", "Service Ambassador Name", "Technician"])
        out = pd.DataFrame({
            "__fr": done[fr_col].map(clean_text) if fr_col else "",
            "__tech": done[tech_col].map(clean_text) if tech_col else "",
            "__age": age})
        out["__all"] = True
        unknown = int(out["__age"].isna().sum())
        note = (f"{unknown} closed call(s) had no readable book date and are left out of the like-for-like closure counts."
                if unknown else "")
        return out, note
    except Exception:
        return None, "Closures could not be matched by call age for this data."


def _names(items: List[str]) -> str:
    return ", ".join(items[:-1]) + " and " + items[-1] if len(items) > 1 else (items[0] if items else "")


def _rank_in_branch(branch_va: Optional[Dict[str, Any]], col: str, name: str):
    """(rank, of, aged_calls, share%) of one franchise/executive among the whole branch by calls older than AGED."""
    try:
        bp = branch_va["priorities"]
        days = pd.to_numeric(bp["Days Old"], errors="coerce").fillna(0)
        names = _text(bp, col, "Unspecified")
        aged = names[days > AGED].value_counts()
        full = pd.Series({n: int(aged.get(n, 0)) for n in names.unique()}).sort_values(ascending=False, kind="stable")
        order = [norm(x) for x in full.index]
        if norm(name) not in order:
            return None
        tot = int(full.sum())
        mine = int(full.iloc[order.index(norm(name))])
        return order.index(norm(name)) + 1, len(full), mine, _pct(mine, tot)
    except Exception:
        return None


def find_problems(va: Dict[str, Any], branch_va: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """va = analysis for the open tab (branch, one franchise or one executive). branch_va = the whole-branch
    analysis, used only to say how this franchise/executive ranks against the others.
    Returns {'headlines': [...], tables..., 'notes': [...]}."""
    out: Dict[str, Any] = {"headlines": [], "notes": [], "franchises": pd.DataFrame(),
                           "technicians": pd.DataFrame(), "executives": pd.DataFrame(),
                           "feedback": pd.DataFrame()}
    detail: List[str] = []                      # long-form lines (kept for reference, not shown)
    stuck_n = idle_n = unassigned_n = 0
    rk = None
    mode = va.get("scope_mode", "branch")
    scope_name = clean_text(va.get("scope_selection", ""))
    whose = {"branch": "the branch's", "franchise": "this franchise's", "executive": "this executive's"}.get(mode, "the branch's")
    pr = va.get("priorities")
    if pr is None or pr.empty:
        out["headlines"].append("There are no active pending calls in the uploaded data, so there is nothing to flag.")
        return out

    d = pr.copy()
    d["days"] = pd.to_numeric(d.get("Days Old"), errors="coerce").fillna(0)
    d["fr"] = _text(d, "Franchise Name", "Unspecified franchise")
    d["ex"] = _text(d, "Service Executive Name", "Not assigned")
    d["tech"] = _text(d, "Technician Name", "")
    d["a4"] = d["days"] > AGED
    d["a7"] = d["days"] > VERY_AGED

    total, n4, n7 = len(d), int(d["a4"].sum()), int(d["a7"].sum())
    where = {"branch": "", "franchise": f" for **{scope_name}**", "executive": f" for **{scope_name}**"}.get(mode, "")
    detail.append(
        f"**{total:,}** active pending calls{where}: **{n4:,}** older than {AGED} days ({_pct(n4, total):.0f}%) and "
        f"**{n7:,}** older than {VERY_AGED} days ({_pct(n7, total):.0f}%).")
    if mode in {"franchise", "executive"} and branch_va is not None:
        rk = _rank_in_branch(branch_va, "Franchise Name" if mode == "franchise" else "Service Executive Name", scope_name)
        if rk:
            detail.append(
                f"Across the branch it ranks **#{rk[0]} of {rk[1]}** for calls older than {AGED} days, holding "
                f"{rk[2]} of them ({rk[3]:.0f}% of the branch's aged calls).")

    # ------------------------------------------------------------------ franchises
    try:
        gt = build_group_table(va, "franchise")
        gt_rows = {norm(r["label"]): r for r in gt["rows"]}
    except Exception:
        gt_rows = {}
    d["p2"] = d["days"] > PENDING_MIN_AGE          # pending as the app counts it: older than 2 days
    aged_cl, cl_note = _aged_closures(va)
    cl_by_fr: Dict[str, int] = {}
    cl_known = aged_cl is not None
    if cl_known and not aged_cl.empty:
        ag = aged_cl[aged_cl["__age"] > PENDING_MIN_AGE]
        for k, v in ag.groupby(ag["__fr"].map(norm)).size().items():
            cl_by_fr[k] = int(v)
    if cl_note:
        out["notes"].append(cl_note)
    f = d.groupby("fr").agg(pending=("p2", "sum"), a4=("a4", "sum"), a7=("a7", "sum")).reset_index()
    one_franchise = (mode == "franchise")
    f["share4"] = f["a4"].map(lambda v: _pct(v, n4))
    rows = []
    for _, r in f.iterrows():
        closures = cl_by_fr.get(norm(r["fr"]), 0) if cl_known else None
        rows.append({
            "Franchise": r["fr"], "Pending": int(r["pending"]), f">{AGED} days": int(r["a4"]),
            f">{VERY_AGED} days": int(r["a7"]), f"Share of all >{AGED} days (%)": round(r["share4"], 1),
            "Closures (latest day)": closures,
            "Pending ÷ a day's closures": (round(r["pending"] / closures, 1) if closures else None),
        })
    fr_df = pd.DataFrame(rows).sort_values([f">{AGED} days", f">{VERY_AGED} days", "Pending"],
                                           ascending=False, kind="stable").reset_index(drop=True)
    if not one_franchise:
        out["franchises"] = fr_df.rename(columns={
            "Pending": f"Pending (>{PENDING_MIN_AGE} days)",
            "Closures (latest day)": f"Closures of >{PENDING_MIN_AGE}-day calls (latest day)",
            "Pending ÷ a day's closures": "Days to clear backlog"})

    if one_franchise:
        r0 = fr_df.iloc[0]
        cl = r0["Closures (latest day)"]
        if cl is not None and not pd.isna(cl):
            detail.append(
                f"Latest-day closures of calls older than {PENDING_MIN_AGE} days: **{int(cl)}** against **{int(r0['Pending'])}** pending calls older than {PENDING_MIN_AGE} days"
                + (f" (pending is {int(r0['Pending']) / cl:.1f}× a day's closures)." if cl else " (no such closures recorded)."))
    elif n4:
        top3 = fr_df.head(3)
        top3 = top3[top3[f">{AGED} days"] > 0]
        held = int(top3[f">{AGED} days"].sum())
        detail.append(
            f"**{len(top3)} franchise(s) hold {_pct(held, n4):.0f}% of {whose} calls older than {AGED} days:** "
            + _names([f"{r['Franchise']} ({int(r[f'>{AGED} days'])})" for _, r in top3.iterrows()]) + ".")
        worst = fr_df.iloc[0]
        line = (f"Worst franchise by aged calls: **{worst['Franchise']}** with {int(worst[f'>{AGED} days'])} calls older than "
                f"{AGED} days ({int(worst[f'>{VERY_AGED} days'])} older than {VERY_AGED}) out of {int(worst['Pending'])} pending (older than {PENDING_MIN_AGE} days).")
        ratio = worst["Pending ÷ a day's closures"]
        if ratio is not None and not pd.isna(ratio):
            line += f" Its pending calls equal {ratio:.1f}× its closures of calls older than {PENDING_MIN_AGE} days on the latest day."
        elif worst["Closures (latest day)"] == 0:
            line += f" It closed no calls older than {PENDING_MIN_AGE} days on the latest day."
        detail.append(line)

    stuck = fr_df[(fr_df["Pending"] > 0) & (fr_df["Closures (latest day)"] == 0)]
    stuck_n = 0 if one_franchise else len(stuck)
    if len(stuck) and not one_franchise:
        detail.append(
            f"{len(stuck)} franchise(s) have pending calls but closed **no calls older than {PENDING_MIN_AGE} days** on the latest day: "
            + _names(stuck["Franchise"].head(5).tolist()) + ("…" if len(stuck) > 5 else "") + ".")

    # ------------------------------------------------------------------ technicians / SAs
    sa = va.get("sa_productivity_hierarchy")
    done_lookup: Optional[Dict[Any, int]] = None
    done_by_name: Dict[str, int] = {}
    if sa is not None and not sa.empty and {"Service Ambassador", "Franchise", "Calls Done"}.issubset(sa.columns):
        done_lookup = {}
        for _, r in sa.iterrows():
            key = (norm(r["Service Ambassador"]), norm(r["Franchise"]))
            done_lookup[key] = done_lookup.get(key, 0) + int(r["Calls Done"])
            done_by_name[norm(r["Service Ambassador"])] = done_by_name.get(norm(r["Service Ambassador"]), 0) + int(r["Calls Done"])

    td = d[d["tech"].ne("")]
    if not td.empty:
        t = td.groupby("tech").agg(pending=("p2", "sum"), a4=("a4", "sum"), a7=("a7", "sum"),
                                   franchise=("fr", lambda s: s.mode().iat[0] if not s.mode().empty else "")).reset_index()
        t["share4"] = t["a4"].map(lambda v: _pct(v, n4))
        aged_done: Dict[Any, int] = {}
        aged_done_name: Dict[str, int] = {}
        if cl_known and not aged_cl.empty:
            ag = aged_cl[aged_cl["__age"] > PENDING_MIN_AGE]
            for (tn, fn), v in ag.groupby([ag["__tech"].map(norm), ag["__fr"].map(norm)]).size().items():
                aged_done[(tn, fn)] = int(v)
                aged_done_name[tn] = aged_done_name.get(tn, 0) + int(v)
        trows = []
        for _, r in t.iterrows():
            aged_cl_today = None
            if cl_known:
                aged_cl_today = aged_done.get((norm(r["tech"]), norm(r["franchise"])), aged_done_name.get(norm(r["tech"]), 0))
            done = None
            if done_lookup is not None:
                done = done_lookup.get((norm(r["tech"]), norm(r["franchise"])), done_by_name.get(norm(r["tech"]), 0))
            trows.append({"Technician": r["tech"], "Franchise": r["franchise"], "Pending": int(r["pending"]),
                          f">{AGED} days": int(r["a4"]), f">{VERY_AGED} days": int(r["a7"]),
                          f"Share of all >{AGED} days (%)": round(r["share4"], 1),
                          "Aged calls closed today": aged_cl_today,
                          "Calls done today": done})
        t_df = pd.DataFrame(trows).sort_values([f">{AGED} days", f">{VERY_AGED} days", "Pending"],
                                               ascending=False, kind="stable").reset_index(drop=True)
        out["technicians"] = t_df.rename(columns={
            "Pending": f"Pending (>{PENDING_MIN_AGE} days)",
            "Aged calls closed today": f"Closed today (>{PENDING_MIN_AGE}-day calls)",
            "Calls done today": "Calls done today (all ages)"})
        if n4 and t_df[f">{AGED} days"].iloc[0] > 0:
            top = t_df.head(TOP_N)
            top = top[top[f">{AGED} days"] > 0]
            first = t_df.iloc[0]
            detail.append(
                f"Technician holding the most aged calls: **{first['Technician']}** ({first['Franchise']}) with "
                f"{int(first[f'>{AGED} days'])} calls older than {AGED} days, {first[f'Share of all >{AGED} days (%)']:.0f}% of {whose} aged calls. "
                f"The top {len(top)} technicians together hold {_pct(int(top[f'>{AGED} days'].sum()), n4):.0f}%.")
        if done_lookup is not None:
            idle = t_df[(t_df[f">{AGED} days"] >= 3) & (t_df["Calls done today"].fillna(0) < TARGET)].head(TOP_N)
            idle_n = len(idle)
            if len(idle):
                detail.append(
                    f"Technicians with 3+ aged calls who completed fewer than {TARGET} calls (all ages, the daily target) today: "
                    + _names([f"{r['Technician']} ({int(r[f'>{AGED} days'])} aged, {int(r['Calls done today'] or 0)} done)"
                              for _, r in idle.iterrows()]) + ".")
    else:
        out["notes"].append("No technician names were found on the pending calls, so technician ranking was skipped.")
    if done_lookup is None:
        out["notes"].append("No completed-call data for today was available, so 'Calls done today' is blank. "
                            "Upload a Calls Registered or Soft Closure report that includes today to see it.")
    else:
        out["notes"].append("'Calls done today (all ages)' counts every completion, including calls aged 0-2 days, and is the figure "
                            "the 6-call daily target applies to; 0 means none was recorded.")
    out["notes"].append("Days to clear backlog = pending calls older than 2 days ÷ calls older than 2 days closed on the latest day. "
                        "It is how long the backlog would take to clear at that one day's pace; blank when none were closed.")
    out["notes"].append(f"Pending counts only calls older than {PENDING_MIN_AGE} days (as in the heatmap), so closures are counted "
                        f"the same way: only calls that were older than {PENDING_MIN_AGE} days when closed.")

    unassigned = d[d["tech"].eq("") & (d["days"] > NO_TECH_AGE)]
    unassigned_n = len(unassigned)
    if len(unassigned):
        by_fr = unassigned.groupby("fr").size().sort_values(ascending=False)
        detail.append(
            f"**{len(unassigned):,}** calls older than {NO_TECH_AGE} days have **no technician assigned**, mostly in "
            + _names([f"{k} ({v})" for k, v in by_fr.head(3).items()]) + ".")

    # ------------------------------------------------------------------ executives
    e = d.groupby("ex").agg(pending=("days", "size"), a4=("a4", "sum"), a7=("a7", "sum"),
                            franchises=("fr", "nunique")).reset_index()
    e["share4"] = e["a4"].map(lambda v: round(_pct(v, n4), 1))
    e_df = e.rename(columns={"ex": "Executive", "pending": "Pending", "a4": f">{AGED} days", "a7": f">{VERY_AGED} days",
                             "franchises": "Franchises", "share4": f"Share of all >{AGED} days (%)"})
    e_df = e_df.sort_values([f">{AGED} days", f">{VERY_AGED} days", "Pending"], ascending=False, kind="stable").reset_index(drop=True)
    if mode == "branch":
        out["executives"] = e_df
    if mode == "branch" and n4 and len(e_df) > 1 and e_df[f">{AGED} days"].iloc[0] > 0:
        r = e_df.iloc[0]
        detail.append(
            f"Executive with the largest aged backlog: **{r['Executive']}**, {int(r[f'>{AGED} days'])} calls older than {AGED} days "
            f"({r[f'Share of all >{AGED} days (%)']:.0f}% of the branch) across {int(r['Franchises'])} franchise(s).")

    # ------------------------------------------------------------------ customer feedback
    fb_rows = []
    for r in (gt_rows.values() if gt_rows else []):
        n = r.get("css_n")
        if n:
            fb_rows.append({"Franchise": r["label"], "Feedback received": int(n), "Happy": int(r.get("happy", 0)),
                            "Not Happy": int(r.get("nothappy", 0)), "CSS %": round(r.get("css_pct") or 0.0, 1)})
    if fb_rows:
        fb_df = pd.DataFrame(fb_rows).sort_values(["CSS %", "Not Happy"], ascending=[True, False], kind="stable").reset_index(drop=True)
        out["feedback"] = fb_df
        ranked = fb_df[fb_df["Feedback received"] >= MIN_FEEDBACK]
        if not ranked.empty:
            low = ranked.iloc[0]
            detail.append(
                f"Lowest customer satisfaction: **{low['Franchise']}** with CSS {low['CSS %']:.0f}% from {int(low['Feedback received'])} feedback "
                f"({int(low['Not Happy'])} Not Happy).")
        most_nh = fb_df.sort_values("Not Happy", ascending=False, kind="stable").iloc[0]
        if most_nh["Not Happy"] > 0:
            detail.append(f"Most Not Happy feedback: **{most_nh['Franchise']}** ({int(most_nh['Not Happy'])}).")
        out["notes"].append(f"CSS ranking only includes franchises with at least {MIN_FEEDBACK} feedback entries.")

    # ------------------------------------------------------------------ short summary (what the user sees)
    short: List[str] = []
    short.append(f"**{total:,}** pending{where} · **{n4:,}** older than {AGED} days ({_pct(n4, total):.0f}%) · "
                 f"**{n7:,}** older than {VERY_AGED} ({_pct(n7, total):.0f}%)")
    if rk:
        short.append(f"Ranks **#{rk[0]} of {rk[1]}** for aged calls ({rk[3]:.0f}% of the branch's)")
    frs = out["franchises"]
    if isinstance(frs, pd.DataFrame) and not frs.empty and n4 and frs[f">{AGED} days"].iloc[0] > 0:
        top3 = frs.head(3)
        line = (f"Worst franchise: **{frs['Franchise'].iloc[0]}** ({int(frs[f'>{AGED} days'].iloc[0])} aged); "
                f"top 3 hold {_pct(int(top3[f'>{AGED} days'].sum()), n4):.0f}%")
        if stuck_n:
            line += f" · {stuck_n} with no closures on the latest day"
        short.append(line)
    if mode == "franchise" and not fr_df.empty:
        cl = fr_df.iloc[0]["Closures (latest day)"]
        if cl is not None and not pd.isna(cl):
            short.append(f"Latest-day closures: **{int(cl)}** vs **{int(fr_df.iloc[0]['Pending'])}** pending")
    tdf = out["technicians"]
    if isinstance(tdf, pd.DataFrame) and not tdf.empty and n4 and tdf[f">{AGED} days"].iloc[0] > 0:
        t0 = tdf.iloc[0]
        line = f"Top technician: **{t0['Technician']}** ({int(t0[f'>{AGED} days'])} aged, {t0[f'Share of all >{AGED} days (%)']:.0f}%)"
        if idle_n:
            line += f" · {idle_n} technician(s) with 3+ aged calls under the {TARGET}-call target"
        short.append(line)
    if unassigned_n:
        short.append(f"**{unassigned_n:,}** calls older than {NO_TECH_AGE} days have no technician")
    exs = out["executives"]
    if isinstance(exs, pd.DataFrame) and len(exs) > 1 and n4 and exs[f">{AGED} days"].iloc[0] > 0:
        e0 = exs.iloc[0]
        short.append(f"Top executive: **{e0['Executive']}** ({int(e0[f'>{AGED} days'])} aged, {e0[f'Share of all >{AGED} days (%)']:.0f}%)")
    fbk = out["feedback"]
    if isinstance(fbk, pd.DataFrame) and not fbk.empty:
        ranked = fbk[fbk["Feedback received"] >= MIN_FEEDBACK]
        parts = []
        if not ranked.empty:
            parts.append(f"Lowest CSS: **{ranked.iloc[0]['Franchise']}** {ranked.iloc[0]['CSS %']:.0f}%")
        nh = fbk.sort_values("Not Happy", ascending=False, kind="stable").iloc[0]
        if nh["Not Happy"] > 0:
            parts.append(f"most Not Happy: **{nh['Franchise']}** ({int(nh['Not Happy'])})")
        if parts:
            short.append(" · ".join(parts))
    out["headlines"] = short
    out["detail"] = detail

    out["notes"].append("This shows where the numbers are concentrated, not why. Pending Reason is mostly unmarked, "
                        "so no cause is inferred.")
    return out


def render_problem_finder(st, va: Dict[str, Any], branch_va: Optional[Dict[str, Any]] = None) -> None:
    """Button-triggered section for app.py. Analyses whatever scope va holds (branch / franchise / executive)."""
    mode = va.get("scope_mode", "branch")
    scope_txt = {"branch": "the whole branch", "franchise": f"franchise {clean_text(va.get('scope_selection', ''))}",
                 "executive": f"executive {clean_text(va.get('scope_selection', ''))}"}.get(mode, "the whole branch")
    st.markdown("---")
    show = st.session_state.get("_pf_show", False)
    c1, c2 = st.columns([1, 4])
    if not show:
        if c1.button("🔎 Find problems", key="pf_open", use_container_width=True):
            st.session_state["_pf_show"] = True
            st.rerun()
        c2.caption(f"Reads the uploaded data for {scope_txt} and ranks who is holding the most aged calls. "
                   "It follows the tab and selection above.")
        return
    if c1.button("Hide", key="pf_close", use_container_width=True):
        st.session_state["_pf_show"] = False
        st.rerun()
    c2.caption(f"Showing {scope_txt}.")

    res = find_problems(va, branch_va)
    st.subheader("Problem Finder")
    for line in res["headlines"]:
        st.markdown(f"- {line}")

    sections = [("Franchises (most aged calls first)", "franchises"), ("Technicians / SAs (most aged calls first)", "technicians"),
                ("Executives (most aged calls first)", "executives"), ("Customer feedback by franchise (lowest CSS first)", "feedback")]
    for title, key in sections:
        df = res[key]
        if isinstance(df, pd.DataFrame) and not df.empty:
            with st.expander(title):
                st.dataframe(df, hide_index=True, use_container_width=True, height=min(40 + 35 * len(df), 420))
    for note in res["notes"]:
        st.caption(note)

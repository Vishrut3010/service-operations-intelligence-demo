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


def _names(items: List[str]) -> str:
    return ", ".join(items[:-1]) + " and " + items[-1] if len(items) > 1 else (items[0] if items else "")


def find_problems(va: Dict[str, Any]) -> Dict[str, Any]:
    """va = the branch-scope analysis. Returns {'headlines': [...], 'franchises': df, 'technicians': df,
    'executives': df, 'feedback': df, 'notes': [...]}."""
    out: Dict[str, Any] = {"headlines": [], "notes": [], "franchises": pd.DataFrame(),
                           "technicians": pd.DataFrame(), "executives": pd.DataFrame(),
                           "feedback": pd.DataFrame()}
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
    out["headlines"].append(
        f"**{total:,}** active pending calls: **{n4:,}** older than {AGED} days ({_pct(n4, total):.0f}%) and "
        f"**{n7:,}** older than {VERY_AGED} days ({_pct(n7, total):.0f}%).")

    # ------------------------------------------------------------------ franchises
    try:
        gt = build_group_table(va, "franchise")
        gt_rows = {norm(r["label"]): r for r in gt["rows"]}
    except Exception:
        gt_rows = {}
    f = d.groupby("fr").agg(pending=("days", "size"), a4=("a4", "sum"), a7=("a7", "sum")).reset_index()
    f["share4"] = f["a4"].map(lambda v: _pct(v, n4))
    rows = []
    for _, r in f.iterrows():
        g = gt_rows.get(norm(r["fr"]), {})
        closures = g.get("closures")
        rows.append({
            "Franchise": r["fr"], "Pending": int(r["pending"]), f">{AGED} days": int(r["a4"]),
            f">{VERY_AGED} days": int(r["a7"]), f"Share of all >{AGED} days (%)": round(r["share4"], 1),
            "Closures (latest day)": closures if closures is not None else None,
            "Pending ÷ a day's closures": (round(r["pending"] / closures, 1) if closures else None),
        })
    fr_df = pd.DataFrame(rows).sort_values([f">{AGED} days", f">{VERY_AGED} days", "Pending"],
                                           ascending=False, kind="stable").reset_index(drop=True)
    out["franchises"] = fr_df

    if n4:
        top3 = fr_df.head(3)
        top3 = top3[top3[f">{AGED} days"] > 0]
        held = int(top3[f">{AGED} days"].sum())
        out["headlines"].append(
            f"**{len(top3)} franchise(s) hold {_pct(held, n4):.0f}% of all calls older than {AGED} days:** "
            + _names([f"{r['Franchise']} ({int(r[f'>{AGED} days'])})" for _, r in top3.iterrows()]) + ".")
        worst = fr_df.iloc[0]
        line = (f"Worst franchise by aged calls: **{worst['Franchise']}** with {int(worst[f'>{AGED} days'])} calls older than "
                f"{AGED} days ({int(worst[f'>{VERY_AGED} days'])} older than {VERY_AGED}) out of {int(worst['Pending'])} pending.")
        ratio = worst["Pending ÷ a day's closures"]
        if ratio is not None and not pd.isna(ratio):
            line += f" Its pending calls equal {ratio:.1f}× its closures on the latest day."
        elif worst["Closures (latest day)"] == 0:
            line += " It recorded no closures on the latest day."
        out["headlines"].append(line)

    stuck = fr_df[(fr_df["Pending"] > 0) & (fr_df["Closures (latest day)"] == 0)]
    if len(stuck):
        out["headlines"].append(
            f"{len(stuck)} franchise(s) have pending calls but recorded **no closures** on the latest day: "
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
        t = td.groupby("tech").agg(pending=("days", "size"), a4=("a4", "sum"), a7=("a7", "sum"),
                                   franchise=("fr", lambda s: s.mode().iat[0] if not s.mode().empty else "")).reset_index()
        t["share4"] = t["a4"].map(lambda v: _pct(v, n4))
        trows = []
        for _, r in t.iterrows():
            done = None
            if done_lookup is not None:
                done = done_lookup.get((norm(r["tech"]), norm(r["franchise"])), done_by_name.get(norm(r["tech"]), 0))
            trows.append({"Technician": r["tech"], "Franchise": r["franchise"], "Pending": int(r["pending"]),
                          f">{AGED} days": int(r["a4"]), f">{VERY_AGED} days": int(r["a7"]),
                          f"Share of all >{AGED} days (%)": round(r["share4"], 1),
                          "Calls done today": done})
        t_df = pd.DataFrame(trows).sort_values([f">{AGED} days", f">{VERY_AGED} days", "Pending"],
                                               ascending=False, kind="stable").reset_index(drop=True)
        out["technicians"] = t_df
        if n4 and t_df[f">{AGED} days"].iloc[0] > 0:
            top = t_df.head(TOP_N)
            top = top[top[f">{AGED} days"] > 0]
            first = t_df.iloc[0]
            out["headlines"].append(
                f"Technician holding the most aged calls: **{first['Technician']}** ({first['Franchise']}) with "
                f"{int(first[f'>{AGED} days'])} calls older than {AGED} days, {first[f'Share of all >{AGED} days (%)']:.0f}% of the branch total. "
                f"The top {len(top)} technicians together hold {_pct(int(top[f'>{AGED} days'].sum()), n4):.0f}%.")
        if done_lookup is not None:
            idle = t_df[(t_df[f">{AGED} days"] >= 3) & (t_df["Calls done today"].fillna(0) < TARGET)].head(TOP_N)
            if len(idle):
                out["headlines"].append(
                    f"Technicians with 3+ aged calls who completed fewer than {TARGET} calls today: "
                    + _names([f"{r['Technician']} ({int(r[f'>{AGED} days'])} aged, {int(r['Calls done today'] or 0)} done)"
                              for _, r in idle.iterrows()]) + ".")
    else:
        out["notes"].append("No technician names were found on the pending calls, so technician ranking was skipped.")
    if done_lookup is None:
        out["notes"].append("No completed-call data for today was available, so 'Calls done today' is blank. "
                            "Upload a Calls Registered or Soft Closure report that includes today to see it.")
    else:
        out["notes"].append("'Calls done today' counts only technicians with a recorded completion; 0 means none was recorded.")

    unassigned = d[d["tech"].eq("") & (d["days"] > NO_TECH_AGE)]
    if len(unassigned):
        by_fr = unassigned.groupby("fr").size().sort_values(ascending=False)
        out["headlines"].append(
            f"**{len(unassigned):,}** calls older than {NO_TECH_AGE} days have **no technician assigned**, mostly in "
            + _names([f"{k} ({v})" for k, v in by_fr.head(3).items()]) + ".")

    # ------------------------------------------------------------------ executives
    e = d.groupby("ex").agg(pending=("days", "size"), a4=("a4", "sum"), a7=("a7", "sum"),
                            franchises=("fr", "nunique")).reset_index()
    e["share4"] = e["a4"].map(lambda v: round(_pct(v, n4), 1))
    e_df = e.rename(columns={"ex": "Executive", "pending": "Pending", "a4": f">{AGED} days", "a7": f">{VERY_AGED} days",
                             "franchises": "Franchises", "share4": f"Share of all >{AGED} days (%)"})
    e_df = e_df.sort_values([f">{AGED} days", f">{VERY_AGED} days", "Pending"], ascending=False, kind="stable").reset_index(drop=True)
    out["executives"] = e_df
    if n4 and len(e_df) > 1 and e_df[f">{AGED} days"].iloc[0] > 0:
        r = e_df.iloc[0]
        out["headlines"].append(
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
            out["headlines"].append(
                f"Lowest customer satisfaction: **{low['Franchise']}** with CSS {low['CSS %']:.0f}% from {int(low['Feedback received'])} feedback "
                f"({int(low['Not Happy'])} Not Happy).")
        most_nh = fb_df.sort_values("Not Happy", ascending=False, kind="stable").iloc[0]
        if most_nh["Not Happy"] > 0:
            out["headlines"].append(f"Most Not Happy feedback: **{most_nh['Franchise']}** ({int(most_nh['Not Happy'])}).")
        out["notes"].append(f"CSS ranking only includes franchises with at least {MIN_FEEDBACK} feedback entries.")

    out["notes"].append("This shows where the numbers are concentrated, not why. Pending Reason is mostly unmarked, "
                        "so no cause is inferred.")
    return out


def render_problem_finder(st, va: Dict[str, Any]) -> None:
    """Button-triggered section for app.py. Always analyses the whole branch."""
    st.markdown("---")
    show = st.session_state.get("_pf_show", False)
    c1, c2 = st.columns([1, 4])
    if not show:
        if c1.button("🔎 Find problems", key="pf_open", use_container_width=True):
            st.session_state["_pf_show"] = True
            st.rerun()
        c2.caption("Reads the uploaded data for the whole branch and ranks the franchises, technicians and executives "
                   "holding the most aged calls.")
        return
    if c1.button("Hide", key="pf_close", use_container_width=True):
        st.session_state["_pf_show"] = False
        st.rerun()
    c2.caption("Whole-branch view, based on the uploaded data.")

    res = find_problems(va)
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

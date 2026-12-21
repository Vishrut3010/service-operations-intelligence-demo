"""Feedback counts from the CSS report: franchise-wise and executive-wise Happy / OK / Not Happy.
Click any number to see the tickets behind it. Read-only add-on."""
from __future__ import annotations

import pandas as pd

import service_ops_engine_v3 as E

KINDS = ["Happy", "OK", "Not Happy"]
GROUPS = {"Franchise": ["FrName", "Franchise Name"], "Executive": ["Branch Exe Name", "Service Executive Name"]}
DETAIL = {"Ticket No": [], "Customer Name": ["Customer Name"], "Franchise": GROUPS["Franchise"],
          "Executive": GROUPS["Executive"], "Technician": ["Technician Name"], "Call Type": ["Call Type"],
          "Feedback": [], "Feedback Date": ["FeedBack Date", "Feedback Date"]}


def feedback_rows(analysis) -> pd.DataFrame:
    """One row per feedback given (blank feedback is left out, as in the CSS figure)."""
    report = analysis.get("csat_report") or {}
    df = report.get("df")
    col = E.find_col(df, ["FeedBack", "Feedback", "Feedback Score"]) if df is not None and not df.empty else None
    if not col:
        return pd.DataFrame(columns=list(DETAIL))
    fb = df[col].map(lambda v: E.clean_text(v).upper()).replace({"NOTHAPPY": "NOT HAPPY", "NOT_HAPPY": "NOT HAPPY"})
    df, fb = df[fb != ""], fb[fb != ""]
    out = pd.DataFrame(index=df.index)
    for label, aliases in DETAIL.items():
        c = E.get_ticket_col(df) if label == "Ticket No" else (E.find_col(df, aliases) if aliases else None)
        out[label] = df[c].map(E.clean_text) if c else ""
    out["Feedback"] = fb.map({"HAPPY": "Happy", "OK": "OK", "NOT HAPPY": "Not Happy"}).fillna("Other")
    for g in GROUPS:
        out[g] = out[g].replace("", "Unspecified")
    return out.reset_index(drop=True)


def count_table(rows: pd.DataFrame, by: str) -> pd.DataFrame:
    kinds = KINDS + (["Other"] if (rows["Feedback"] == "Other").any() else [])
    out = []
    for name, g in [*rows.groupby(by), ("Total", rows)]:
        r = {by: name, "Total Feedback": len(g), **{k: int((g["Feedback"] == k).sum()) for k in kinds}}
        r["CSS %"] = round(100 * (r["Happy"] - r["Not Happy"]) / len(g), 1) if len(g) else None
        out.append(r)
    return pd.DataFrame(out)


def pick(rows: pd.DataFrame, table: pd.DataFrame, by: str, row: int, column: str) -> pd.DataFrame:
    """Tickets behind one clicked cell."""
    name = table.iloc[row][by]
    if row != len(table) - 1:
        rows = rows[rows[by] == name]
    return rows[rows["Feedback"] == column] if column in KINDS + ["Other"] else rows


def render_css_feedback(st, base_analysis) -> None:
    rows = feedback_rows(base_analysis)
    if rows.empty:
        st.info("Upload a Customer Satisfaction (CSS) report at the top to see feedback counts.")
        return
    st.markdown("**Feedback received** · click any number to see its tickets")
    for tab, by in zip(st.tabs(["Franchise-wise", "Executive-wise"]), GROUPS):
        with tab:
            table = count_table(rows, by)
            event = st.dataframe(table, hide_index=True, use_container_width=True, on_select="rerun",
                                 selection_mode="single-cell", key=f"fb_table_{by}")
            cells = event.selection.cells
            if cells and cells[0][0] < len(table):
                row, column = cells[0]
                part = pick(rows, table, by, row, column)
                st.markdown(f"**{table.iloc[row][by]} · {column if column in KINDS else 'All feedback'} "
                            f"({len(part)})**")
                st.dataframe(part, hide_index=True, use_container_width=True)

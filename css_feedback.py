"""Feedback counts from the CSS report: franchise-wise and executive-wise Happy / OK / Not Happy.
Click any number to see the tickets behind it. Read-only add-on."""
from __future__ import annotations

import pandas as pd

import service_ops_engine_v3 as E

KINDS = ["Happy", "OK", "Not Happy"]
GROUPS = {"Franchise": ["FrName", "Franchise Name"], "Executive": ["Branch Exe Name", "Service Executive Name", "Branch Executive Name", "Executive Name"]}
DETAIL = {"Ticket No": [], "Customer Name": ["Customer Name"], "Franchise": GROUPS["Franchise"],
          "Executive": GROUPS["Executive"], "Technician": ["Technician Name"], "Call Type": ["Call Type"],
          "Feedback": [], "Feedback Date": ["FeedBack Date", "Feedback Date"]}


def executives(analysis, own, franchise) -> list:
    """Executive per row: the report's own name, else the franchise's executive from the uploaded reports."""
    from bulk_filter import executive_map
    mapping, _ = executive_map(analysis.get("reports"))
    blank = {"", "unassigned", "noexecutive", "na", "nan", "none", "unspecified"}
    return [e if E.norm(e) not in blank else mapping.get(E.norm(f), "Not assigned") for e, f in zip(own, franchise)]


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
    out["Executive"] = executives(analysis, out["Executive"], out["Franchise"])
    for g in GROUPS:
        out[g] = out[g].replace("", "Unspecified")
    day = pd.Timestamp(analysis.get("analysis_date") or pd.Timestamp.today()).normalize()
    given = E._valid_datetime_series(out["Feedback Date"]).dt.normalize()
    out["Today"] = given.eq(day).to_numpy()                 # feedback that came in on the analysis date
    return out.reset_index(drop=True)


def count_table(rows: pd.DataFrame, by: str) -> pd.DataFrame:
    kinds = KINDS + (["Other"] if (rows["Feedback"] == "Other").any() else [])
    out = []
    for name, g in [*rows.groupby(by), ("Total", rows)]:
        r = {by: name, "Total Feedback": len(g), **{k: int((g["Feedback"] == k).sum()) for k in kinds}}
        r["Today"] = int(g["Today"].sum())
        r["CSS %"] = round(100 * (r["Happy"] - r["Not Happy"]) / len(g), 1) if len(g) else None
        out.append(r)
    return pd.DataFrame(out)


def pick(rows: pd.DataFrame, table: pd.DataFrame, by: str, row: int, column: str) -> pd.DataFrame:
    """Tickets behind one clicked cell."""
    name = table.iloc[row][by]
    if row != len(table) - 1:
        rows = rows[rows[by] == name]
    if column == "Today":
        return rows[rows["Today"]]
    return rows[rows["Feedback"] == column] if column in KINDS + ["Other"] else rows


def clicked(st, table: pd.DataFrame, key: str, first: str, **config):
    """Show a table whose numbers can be clicked. Returns (row, column) of the clicked cell, or None.
    Older Streamlit versions cannot select a single cell: then a row is clicked and the number is chosen below."""
    try:
        event = st.dataframe(table, hide_index=True, use_container_width=True, on_select="rerun",
                             selection_mode="single-cell", key=key, **config)
        cells = event.selection.cells
        return (cells[0][0], cells[0][1]) if cells else None
    except Exception:
        event = st.dataframe(table, hide_index=True, use_container_width=True, on_select="rerun",
                             selection_mode="single-row", key=key + "_row", **config)
        if not event.selection.rows:
            return None
        column = st.radio("Show tickets for", [c for c in table.columns if c != first and c != "CSS %"],
                          horizontal=True, key=key + "_col")
        return event.selection.rows[0], column


def render_css_feedback(st, base_analysis) -> None:
    rows = feedback_rows(base_analysis)
    if rows.empty:
        st.info("Upload a Customer Satisfaction (CSS) report at the top to see feedback counts.")
        return
    day = pd.Timestamp(base_analysis.get("analysis_date") or pd.Timestamp.today())
    a, b = st.columns(2)
    a.metric(f"Feedback received today ({day:%d %b})", int(rows["Today"].sum()))
    b.metric("Feedback received (all in report)", len(rows))
    st.markdown("**Feedback received** · click any number to see its tickets")
    for tab, view_by in zip(st.tabs(["Franchise-wise", "Executive-wise"]), GROUPS):
        with tab:
            data, key = rows, "fb_table_Franchise"
            if view_by == "Executive":                  # one executive's own franchises only
                name = st.selectbox("Select executive", sorted(rows["Executive"].unique(), key=str.casefold), key="fb_exec")
                data, key = rows[rows["Executive"] == name], f"fb_table_exec_{name}"
            table = count_table(data, "Franchise")
            cell = clicked(st, table, key, "Franchise")
            if cell and cell[0] < len(table):
                row, column = cell
                part = pick(data, table, "Franchise", row, column)
                st.markdown(f"**{table.iloc[row]['Franchise']} · {column if column in KINDS + ['Today'] else 'All feedback'} "
                            f"({len(part)})**")
                st.dataframe(part.drop(columns="Today"), hide_index=True, use_container_width=True)

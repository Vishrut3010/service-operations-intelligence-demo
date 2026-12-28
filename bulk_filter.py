"""Bulk Filter: upload any bulk Excel/CSV data and see only the rows of chosen franchises or executives.
The rows come from the files uploaded in its own tab. The franchise -> executive mapping comes from the
Pending Calls, Soft Closure and CSS reports uploaded at the top of the app."""
from __future__ import annotations

import io
import re
from datetime import datetime

import pandas as pd

from amc_details import sheet_name
from pending_consolidation import _write
from service_ops_engine_v3 import EXECUTIVE_COLUMN_ALIASES, FRANCHISE_ALIASES, clean_text, find_col, norm

FILE_COL = "Source file"
EXEC_COL = "Mapped Executive"
# Order matters: a franchise takes its executive from the first of these reports that names one.
MAP_SOURCES = [("pending_calls", "Pending Calls"), ("soft_closure", "Soft Closure"),
               ("customer_satisfaction", "CSS")]


def _franchise_header(values) -> int | None:
    wanted = [norm(a) for a in FRANCHISE_ALIASES]
    keys = [norm(v) for v in values]
    for alias in wanted:
        if alias in keys:
            return keys.index(alias)
    return None


def _table(sheet: pd.DataFrame) -> pd.DataFrame | None:
    """Find the header row (first 20 rows) holding a franchise column; None if the sheet has none."""
    for i in range(min(20, len(sheet))):
        col = _franchise_header(sheet.iloc[i].tolist())
        if col is None:
            continue
        names, seen = [], {}
        for n, value in enumerate(sheet.iloc[i].tolist()):
            name = "Franchise Name" if n == col else clean_text(value) or f"Column {n + 1}"
            if n != col and name in ("Franchise Name", FILE_COL):
                name += " (original)"
            seen[name] = seen.get(name, 0) + 1
            names.append(name if seen[name] == 1 else f"{name} ({seen[name]})")
        df = sheet.iloc[i + 1:].copy()
        df.columns = names
        df = df.dropna(how="all")
        df["Franchise Name"] = df["Franchise Name"].map(clean_text)
        return df
    return None


def _sheets(name: str, raw: bytes):
    """Every sheet of a workbook, or the single table of a CSV, without a header applied."""
    if not name.lower().endswith(".csv"):
        yield from pd.read_excel(io.BytesIO(raw), sheet_name=None, header=None, dtype=object).values()
        return
    encodings = ("utf-16",) if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else ("utf-8-sig", "cp1252")
    for enc in encodings:
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError("Unknown text encoding.")
    import csv
    head = text[:5000]
    sep = max(",\t;|", key=head.count)
    rows = list(csv.reader(io.StringIO(text), delimiter=sep))
    yield pd.DataFrame(rows, dtype=object).replace("", None)


def read_bulk(files) -> tuple[pd.DataFrame, list[str]]:
    """Combine (name, bytes) pairs into one table. Returns the table and a list of problems."""
    parts, problems = [], []
    for name, raw in files:
        try:
            found = [t for t in (_table(s) for s in _sheets(name, raw)) if t is not None]
        except Exception as exc:
            problems.append(f"{name}: could not be read ({type(exc).__name__}: {exc})")
            continue
        if not found:
            problems.append(f"{name}: no 'Franchise Name' column was found.")
        for t in found:
            t.insert(0, FILE_COL, name)
            parts.append(t)
    if not parts:
        return pd.DataFrame(), problems
    return pd.concat(parts, ignore_index=True), problems


def match_names(typed: str, available: list[str]) -> tuple[list[str], list[str]]:
    """One name per line. An exact name wins; otherwise any franchise containing the text matches."""
    keys = {a: norm(a) for a in available}
    hit, miss = set(), []
    for line in re.split(r"[\n;]+", typed or ""):
        line = line.strip()
        if not line:
            continue
        k = norm(line)
        found = [a for a, ak in keys.items() if k and ak == k]
        if not found and len(k) >= 3:
            found = [a for a, ak in keys.items() if k in ak]
        hit.update(found)
        if not found:
            miss.append(line)
    return sorted(hit, key=str.casefold), miss


def executive_map(reports) -> tuple[dict[str, str], list[str]]:
    """{franchise key: executive} and the names of the reports used.
    Priority is Pending Calls, then Soft Closure, then CSS; newest file first within a type.
    If one report shows several executives for a franchise, the most frequent one wins."""
    mapping, labels, used = {}, {}, []
    for report_type, title in MAP_SOURCES:
        same = sorted((r for r in reports or [] if r.get("report_type") == report_type),
                      key=lambda r: pd.Timestamp(r.get("snapshot_dt")), reverse=True)
        for report in same:
            df = report.get("df")
            if df is None or df.empty:
                continue
            fr = find_col(df, FRANCHISE_ALIASES)
            ex = find_col(df, EXECUTIVE_COLUMN_ALIASES)
            if not fr or not ex:
                continue
            pairs = pd.DataFrame({"f": df[fr].map(norm), "e": df[ex].map(clean_text)})
            pairs["k"] = pairs["e"].map(norm)
            pairs = pairs[(pairs["f"] != "") & ~pairs["k"].isin(["", "unassigned", "noexecutive", "na", "nan", "none"])]
            for franchise, g in pairs.groupby("f", sort=False):
                if franchise in mapping:
                    continue
                key = g["k"].value_counts().index[0]
                mapping[franchise] = labels.setdefault(key, g.loc[g["k"] == key, "e"].iloc[0])
                if title not in used:
                    used.append(title)
    return mapping, used


def _cell(value):
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    if isinstance(value, str):
        return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", value)
    return value


def to_excel(df: pd.DataFrame, by: str = "Franchise Name") -> bytes:
    """Summary sheet, then one sheet per franchise (or per executive when by=EXEC_COL)."""
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    groups = sorted(df.groupby(by, sort=False), key=lambda g: g[0].casefold())
    if by == EXEC_COL:
        rows = [[e, f, len(part)] for e, g in groups
                for f, part in sorted(g.groupby("Franchise Name"), key=lambda p: p[0].casefold())]
        _write(ws, ["Executive", "Franchise", "Rows"], rows + [["Total", "", len(df)]], [32, 50, 12], True)
    else:
        _write(ws, ["Franchise", "Rows"], [[n, len(g)] for n, g in groups] + [["Total", len(df)]], [50, 12], True)
    used = {"summary"}
    for name, g in groups:
        rows = [[_cell(v) for v in r] for r in g.values.tolist()]
        ws = wb.create_sheet(sheet_name(name, used))
        _write(ws, list(g.columns), rows, [22] * len(g.columns))
        ws.auto_filter.ref = ws.dimensions
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _pick_executives(st, df, options, reports):
    """Executive-wise selection. Returns (rows, summary, chosen executives), or None if nothing to show."""
    mapping, used = executive_map(reports)
    if not mapping:
        st.info("To filter by executive, upload a Pending Calls, Soft Closure or CSS report at the top "
                "and press Load reports.")
        return None
    owner = {name: mapping[norm(name)] for name in options if norm(name) in mapping}
    st.caption(f"Executive mapping taken from: {', '.join(used)}")
    unmapped = [n for n in options if n not in owner]
    if unmapped:
        with st.expander(f"{len(unmapped):,} franchise(s) in this data have no executive in the reports"):
            st.write("\n".join(f"- {n}" for n in unmapped))
    if not owner:
        st.warning("None of the franchises in this data were found in the reports.")
        return None
    chosen = st.multiselect("Pick executives", sorted(set(owner.values()), key=str.casefold), key="bulk_exec_pick")
    if not chosen:
        st.info("Pick at least one executive to see their franchises' rows.")
        return None
    executive = df["Franchise Name"].map(owner)
    mine = df[executive.isin(chosen)].dropna(axis=1, how="all").copy()
    mine.insert(0, EXEC_COL, executive[mine.index])
    summary = (mine.groupby([EXEC_COL, "Franchise Name"]).size().reset_index(name="Rows")
               .rename(columns={EXEC_COL: "Executive", "Franchise Name": "Franchise"}))
    return mine, summary, chosen


def render_bulk_filter(st, reports=None) -> None:
    files = st.file_uploader("Bulk data (Excel or CSV, one or more files)", type=["xlsx", "xls", "csv"],
                             accept_multiple_files=True, key="bulk_files")
    if not files:
        return
    ids = tuple((f.name, f.size, getattr(f, "file_id", "")) for f in files)
    if st.session_state.get("_bulk_ids") != ids:       # read once, not on every click
        with st.spinner("Reading files…"):
            st.session_state["_bulk_data"] = read_bulk([(f.name, f.getvalue()) for f in files])
        st.session_state["_bulk_ids"] = ids
        st.session_state.pop("bulk_pick", None)
        st.session_state.pop("bulk_exec_pick", None)
    df, problems = st.session_state["_bulk_data"]
    for problem in problems:
        st.warning(problem)
    if df.empty:
        return
    options = sorted({n for n in df["Franchise Name"] if n}, key=str.casefold)
    st.caption(f"{len(df):,} rows · {len(options):,} franchises")

    mode = st.radio("Filter by", ["Franchise", "Executive"], horizontal=True, key="bulk_mode")
    if mode == "Executive":
        picked = _pick_executives(st, df, options, reports)
        if picked is None:
            return
        mine, summary, chosen = picked
        group_by = EXEC_COL
    else:
        typed = st.text_area("Type or paste franchise names, one per line", key="bulk_typed",
                             help="Part of a name is enough. Capitals, spaces and punctuation are ignored.")
        picked = st.multiselect("Or pick from the list", options, key="bulk_pick")
        matched, missing = match_names(typed, options)
        if missing:
            st.warning("No match for: " + "; ".join(missing))
        chosen = sorted(set(matched) | set(picked), key=str.casefold)
        if not chosen:
            st.info("Add at least one franchise name to see its rows.")
            return
        mine = df[df["Franchise Name"].isin(chosen)].dropna(axis=1, how="all")
        counts = mine["Franchise Name"].value_counts()
        summary = pd.DataFrame({"Franchise": chosen, "Rows": [int(counts.get(n, 0)) for n in chosen]})
        group_by = "Franchise Name"
    st.dataframe(summary, hide_index=True, use_container_width=True)
    st.markdown(f"**{len(mine):,} matching rows**")
    limit = 5000
    shown = mine.head(limit).apply(lambda s: s.map(clean_text))
    st.dataframe(shown, hide_index=True, use_container_width=True)
    if len(mine) > limit:
        st.caption(f"Showing the first {limit:,} rows. The Excel download has all of them.")

    # Building a large Excel is slow, so it is made only when asked for.
    wanted = (ids, mode, tuple(chosen), tuple(summary.itertuples(index=False, name=None)))
    if st.button("Prepare Excel", key="bulk_prepare"):
        with st.spinner("Building Excel…"):
            st.session_state["_bulk_excel"] = (wanted, to_excel(mine, group_by))
    ready = st.session_state.get("_bulk_excel")
    if ready and ready[0] == wanted:
        st.download_button("↓  Download filtered Excel", data=ready[1],
                           file_name=f"{mode.lower()}_data_{datetime.now():%Y-%m-%d}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           key="bulk_download")

"""Bulk Filter: upload any bulk Excel/CSV data, type or pick franchise names and see only their rows.
Stand-alone add-on: reads only the files uploaded in its own tab."""
from __future__ import annotations

import io
import re
from datetime import datetime

import pandas as pd

from amc_details import sheet_name
from pending_consolidation import _write
from service_ops_engine_v3 import FRANCHISE_ALIASES, clean_text, norm

FILE_COL = "Source file"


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


def _cell(value):
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    if isinstance(value, str):
        return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", value)
    return value


def to_excel(df: pd.DataFrame) -> bytes:
    """Summary sheet, then one sheet per franchise."""
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    groups = sorted(df.groupby("Franchise Name", sort=False), key=lambda g: g[0].casefold())
    _write(ws, ["Franchise", "Rows"], [[n, len(g)] for n, g in groups] + [["Total", len(df)]], [50, 12], True)
    used = {"summary"}
    for franchise, g in groups:
        rows = [[_cell(v) for v in r] for r in g.values.tolist()]
        ws = wb.create_sheet(sheet_name(franchise, used))
        _write(ws, list(g.columns), rows, [22] * len(g.columns))
        ws.auto_filter.ref = ws.dimensions
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def render_bulk_filter(st) -> None:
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
    df, problems = st.session_state["_bulk_data"]
    for problem in problems:
        st.warning(problem)
    if df.empty:
        return
    options = sorted({n for n in df["Franchise Name"] if n}, key=str.casefold)
    st.caption(f"{len(df):,} rows · {len(options):,} franchises")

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
    st.dataframe(summary, hide_index=True, use_container_width=True)
    st.markdown(f"**{len(mine):,} matching rows**")
    limit = 5000
    shown = mine.head(limit).apply(lambda s: s.map(clean_text))
    st.dataframe(shown, hide_index=True, use_container_width=True)
    if len(mine) > limit:
        st.caption(f"Showing the first {limit:,} rows. The Excel download has all of them.")

    # Building a large Excel is slow, so it is made only when asked for.
    wanted = (ids, tuple(chosen))
    if st.button("Prepare Excel", key="bulk_prepare"):
        with st.spinner("Building Excel…"):
            st.session_state["_bulk_excel"] = (wanted, to_excel(mine))
    ready = st.session_state.get("_bulk_excel")
    if ready and ready[0] == wanted:
        st.download_button("↓  Download filtered Excel", data=ready[1],
                           file_name=f"franchise_data_{datetime.now():%Y-%m-%d}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           key="bulk_download")

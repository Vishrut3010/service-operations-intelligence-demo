"""1:1: upload a file in this tab, filter by franchise or executive and see a heat map of
1 hr calling and same day closure. Stand-alone add-on: reads only the file uploaded here."""
from __future__ import annotations

import io
from datetime import datetime

import pandas as pd

from service_ops_engine_v3 import EXEC_ALIASES, FRANCHISE_ALIASES, clean_text, norm

CALLING, CLOSURE = "1 hr calling", "Same day closure"
METRICS = [CALLING, CLOSURE]
EXEC_NAMES = EXEC_ALIASES + ["Executive", "Exe Name", "Exec Name", "Service Executive", "Branch Executive"]
FRANCHISE_NAMES = FRANCHISE_ALIASES + ["Fr Name", "Franchisee", "Franchisee Name"]
YES = {"yes", "y", "done", "true", "met", "achieved"}
NO = {"no", "n", "notdone", "false", "notmet", "notachieved"}


def _find(headers, aliases):
    keys = [norm(h) for h in headers]
    return next((headers[keys.index(norm(a))] for a in aliases if norm(a) in keys), None)


def guess_metric(headers, metric):
    for h in headers:
        k = norm(h)
        if metric == CALLING and any(x in k for x in ("1hr", "1hour", "onehour", "60min")):
            return h
        if metric == CLOSURE and ("sameday" in k or ("sdc" == k[:3])):
            return h
    return None


def read_tables(name: str, raw: bytes) -> dict:
    """{sheet name: table}, for every sheet that has a franchise or executive header in its first 20 rows."""
    if name.lower().endswith(".csv"):
        sheets = {"CSV": pd.read_csv(io.BytesIO(raw), header=None, dtype=object, sep=None, engine="python",
                                     encoding="utf-16" if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else "utf-8-sig")}
    else:
        sheets = pd.read_excel(io.BytesIO(raw), sheet_name=None, header=None, dtype=object)
    out = {}
    for title, sheet in sheets.items():
        for i in range(min(20, len(sheet))):
            headers = [clean_text(v) or f"Column {n + 1}" for n, v in enumerate(sheet.iloc[i])]
            if _find(headers, FRANCHISE_NAMES) or _find(headers, EXEC_NAMES):
                df = sheet.iloc[i + 1:].copy()
                df.columns = [h if h not in headers[:n] else f"{h} ({n + 1})" for n, h in enumerate(headers)]
                out[title] = df.dropna(how="all").reset_index(drop=True)
                break
    return out


def to_percent(values: pd.Series) -> pd.Series:
    """Each cell as 0-100 (blank = ignored). Accepts Yes/No, 1/0, 0.85, 85 or '85%'."""
    text = values.map(clean_text)
    words = text.map(norm)
    out = pd.to_numeric(text.str.replace("%", "", regex=False).str.replace(",", "", regex=False), errors="coerce")
    # Plain fractions (Excel stores 85% as 0.85) and 1/0 flags are scaled up; '1%' typed as text is not.
    if out.notna().any() and out.max() <= 1 and not text.str.contains("%", regex=False).any():
        out = out * 100
    out[words.isin(YES)] = 100.0
    out[words.isin(NO)] = 0.0
    out[(out < 0) | (out > 100)] = float("nan")
    return out.astype(float)


def heat_table(data: pd.DataFrame, group: str) -> pd.DataFrame:
    """data: columns group + METRICS (0-100). Average per name, then the average of all rows."""
    out = data.groupby(group, as_index=False)[METRICS].mean()
    out = out.sort_values(group, key=lambda s: s.str.casefold()).reset_index(drop=True)
    out.loc[len(out)] = ["Overall"] + [data[m].mean() for m in METRICS]
    out[METRICS] = out[METRICS].astype(float).round(1)
    return out


def colour(value) -> str:
    """Red at 0%, amber at 50%, green at 100%; grey when blank."""
    if pd.isna(value):
        return "D9D9D9"
    stops = [(248, 105, 107), (255, 217, 102), (99, 190, 123)]
    x = float(value) / 50
    i = min(int(x), 1)
    return "".join(f"{round(p + (q - p) * (x - i)):02X}" for p, q in zip(stops[i], stops[i + 1]))


def to_excel(df: pd.DataFrame) -> bytes:
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill
    from pending_consolidation import _write
    wb = Workbook()
    ws = wb.active
    ws.title = "1-1 heat map"
    _write(ws, list(df.columns), [[None if pd.isna(v) else v for v in r] for r in df.values.tolist()],
           [50, 18, 20], True)
    for r, row in enumerate(df[METRICS].values.tolist(), start=2):
        for c, value in enumerate(row, start=2):
            cell = ws.cell(r, c)
            cell.fill = PatternFill("solid", fgColor=colour(value))
            cell.font = cell.font.copy(color="000000")
            cell.number_format = '0.0"%"'
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def render_one_to_one(st) -> None:
    file = st.file_uploader("1:1 file (Excel or CSV)", type=["xlsx", "xls", "csv"], key="oto_file")
    if file is None:
        return
    try:
        tables = read_tables(file.name, file.getvalue())
    except Exception as exc:
        st.error(f"Could not read {file.name}: {exc}")
        return
    if not tables:
        st.warning("No franchise name or executive name column was found in this file.")
        return
    sheet = st.selectbox("Sheet", list(tables), key="oto_sheet") if len(tables) > 1 else next(iter(tables))
    df = tables[sheet]
    headers = list(df.columns)

    # The two columns are detected from their headings; they can be changed if a heading is worded differently.
    picked = {}
    for metric, box in zip(METRICS, st.columns(2)):
        guess = guess_metric(headers, metric)
        picked[metric] = box.selectbox(f"{metric} column", headers,
                                       index=headers.index(guess) if guess else None,
                                       placeholder="Choose the column", key=f"oto_{norm(metric)}")
    if not all(picked.values()):
        st.info("Choose both columns to see the heat map.")
        return

    groups = {label: col for label, col in (("Franchise", _find(headers, FRANCHISE_NAMES)),
                                            ("Executive", _find(headers, EXEC_NAMES))) if col}
    group = st.radio("Filter by", list(groups), horizontal=True, key="oto_group")
    data = pd.DataFrame({group: df[groups[group]].map(clean_text)})
    for metric in METRICS:
        data[metric] = to_percent(df[picked[metric]])
        unread = int((df[picked[metric]].map(clean_text).ne("") & data[metric].isna()).sum())
        if unread:
            st.warning(f"{metric}: {unread:,} value(s) were not a Yes/No or a percentage and were left out.")
    data = data[~data[group].map(norm).isin({"", "total", "grandtotal", "overall"})]
    chosen = st.multiselect(f"{group} names (leave empty for all)",
                            sorted(set(data[group]), key=str.casefold), key=f"oto_names_{group}")
    if chosen:
        data = data[data[group].isin(chosen)]
    if data.empty:
        st.warning("There are no rows to show.")
        return

    table = heat_table(data, group)
    styled = (table.style.apply(lambda s: [f"background-color: #{colour(v)}; color: #000000" for v in s],
                                subset=METRICS)
              .format({m: (lambda v: "–" if pd.isna(v) else f"{v:.1f}%") for m in METRICS}, na_rep="–"))
    st.dataframe(styled, hide_index=True, use_container_width=True, height=36 * (len(table) + 1) + 3)
    st.download_button("↓  Download heat map Excel", data=to_excel(table),
                       file_name=f"one_to_one_{datetime.now():%Y-%m-%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="oto_download")

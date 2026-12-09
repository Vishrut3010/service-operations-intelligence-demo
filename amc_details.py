"""AMC Details: upload the service-contract export (CSV), pick one or more franchises and get their AMC /
Extended Warranty contracts as a table and a downloadable Excel. Stand-alone add-on: reads only the file
uploaded in its own tab."""
from __future__ import annotations

import io
import re
from datetime import datetime

import pandas as pd

from pending_consolidation import _write

DETAIL_COLUMNS = ["Franchise Name", "Service Contract ID", "Contract Type", "AMC ID", "Customer", "Product",
                  "Serial Number", "Start Date", "End Date", "Net Value", "Technician Name", "ICR No.",
                  "Posting Date"]
DATES = ["Start Date", "End Date", "Posting Date"]


def read_export(raw: bytes) -> pd.DataFrame:
    """The export is usually UTF-16 tab-separated; fall back to UTF-8 / cp1252 and sniff the separator."""
    last = None
    for enc in ("utf-16", "utf-8-sig", "cp1252"):
        try:
            df = pd.read_csv(io.BytesIO(raw), encoding=enc, sep=None, engine="python", dtype=str)
        except Exception as exc:
            last = exc
            continue
        df.columns = [str(c).strip() for c in df.columns]
        if "Franchise Name" in df.columns:
            break
    else:
        raise ValueError(f"No 'Franchise Name' column was found ({type(last).__name__ if last else 'wrong file'}).")
    df = df.fillna("").apply(lambda s: s.str.strip())
    df = df[df["Franchise Name"] != ""].copy()
    df["Net Value"] = pd.to_numeric(df.get("Net Value", "").astype(str).str.replace(",", ""), errors="coerce")
    for col in DATES:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], format="%d.%m.%Y", errors="coerce")
    if "Technician ID" in df.columns:
        df["Technician ID"] = df["Technician ID"].str.replace(r"\.0$", "", regex=True)
    for col in DETAIL_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    return df


def summary_frame(df: pd.DataFrame) -> pd.DataFrame:
    types = sorted(df["Contract Type"].unique(), key=str.casefold)
    rows = []
    for name, g in df.groupby("Franchise Name"):
        rows.append({"Franchise": name, "Total contracts": len(g),
                     **{t: int((g["Contract Type"] == t).sum()) for t in types},
                     "Net Value": float(g["Net Value"].sum())})
    out = pd.DataFrame(rows).sort_values("Franchise", key=lambda s: s.str.casefold()).reset_index(drop=True)
    if not out.empty:
        out.loc[len(out)] = ["Total"] + [out[c].sum() for c in out.columns[1:]]
    return out


def detail_frame(df: pd.DataFrame) -> pd.DataFrame:
    return df.sort_values(["Franchise Name", "Start Date"], key=lambda s: s.str.casefold()
                          if s.dtype == object else s)[DETAIL_COLUMNS].reset_index(drop=True)


def sheet_name(franchise: str, used: set) -> str:
    """Excel sheet name: franchise name without pincode/place, no illegal characters, max 31, unique."""
    short = re.split(r"\s\d{6}\b", franchise)[0].strip() or franchise
    short = re.sub(r"[\[\]:*?/\\]", " ", short).strip()[:31] or "Franchise"
    name, n = short, 2
    while name.casefold() in used:
        suffix = f" {n}"
        name, n = short[:31 - len(suffix)] + suffix, n + 1
    used.add(name.casefold())
    return name


def to_excel(df: pd.DataFrame) -> bytes:
    """Summary sheet, then one sheet per franchise named after it."""
    from openpyxl import Workbook
    wb = Workbook()
    summary = summary_frame(df)
    ws = wb.active
    ws.title = "Summary"
    used = {"summary"}
    _write(ws, list(summary.columns), summary.values.tolist(), [40] + [18] * (len(summary.columns) - 1), True)
    for c in range(2, len(summary.columns) + 1):
        for r in range(2, ws.max_row + 1):
            ws.cell(r, c).number_format = "#,##0.00" if summary.columns[c - 1] == "Net Value" else "0"
    detail = detail_frame(df)
    for franchise, g in detail.groupby("Franchise Name", sort=False):
        rows = [[v.date() if isinstance(v, pd.Timestamp) else ("" if pd.isna(v) else v) for v in r]
                for r in g.values.tolist()]
        ws = wb.create_sheet(sheet_name(franchise, used))
        _write(ws, DETAIL_COLUMNS, rows, [40, 18, 18, 10, 36, 18, 20, 13, 13, 13, 22, 16, 13])
        ws.auto_filter.ref = ws.dimensions
        for c, name in enumerate(DETAIL_COLUMNS, start=1):
            fmt = "dd.mm.yyyy" if name in DATES else "#,##0.00" if name == "Net Value" else None
            if fmt:
                for r in range(2, ws.max_row + 1):
                    ws.cell(r, c).number_format = fmt
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ---------------------------------------------------------------- executive -> franchises
def _key(name) -> str:
    return re.sub(r"[^a-z0-9]", "", str(name).lower())


def executive_franchises(base_analysis) -> dict:
    """{executive: [franchise names]} from the Pending Calls report uploaded at the top of the app."""
    q = (base_analysis or {}).get("priorities")
    if q is None or "Service Executive Name" not in q.columns or "Franchise Name" not in q.columns:
        return {}
    out = {}
    for e, f in zip(q["Service Executive Name"], q["Franchise Name"]):
        e, f = str(e).strip(), str(f).strip()
        if e and f and e.lower() not in {"nan", "none"} and f.lower() not in {"nan", "none"}:
            out.setdefault(e, set()).add(f)
    return {e: sorted(v, key=str.casefold) for e, v in sorted(out.items(), key=lambda x: x[0].casefold())}


def match_franchises(wanted, available) -> tuple:
    """Match franchise names from the pending report to the export (which can cut long names short)."""
    keys = {a: _key(a) for a in available}
    hit, miss = set(), []
    for w in wanted:
        k = _key(w)
        found = [a for a, ak in keys.items()
                 if ak == k or (min(len(ak), len(k)) >= 20 and (ak.startswith(k) or k.startswith(ak)))]
        hit.update(found)
        if not found:
            miss.append(w)
    return sorted(hit, key=str.casefold), miss


def render_amc_details(st, base_analysis=None) -> None:
    file = st.file_uploader("Service contract export (.csv)", type=["csv"], key="amc_file")
    if file is None:
        return
    try:
        df = read_export(file.getvalue())
    except Exception as exc:
        st.error(f"Could not read {file.name}: {exc}")
        return
    if df.empty:
        st.warning("The file has no contracts.")
        return
    options = sorted(df["Franchise Name"].unique(), key=str.casefold)
    by = st.radio("Select by", ["Franchise", "Service executive"], horizontal=True, key="amc_mode")
    if by == "Franchise":
        chosen = st.multiselect("Select franchises (one or more)", options, key="amc_franchises")
    else:
        mapping = executive_franchises(base_analysis)
        if not mapping:
            st.info("Upload a Pending Calls report at the top first: it tells which franchises each executive handles.")
            return
        execs = st.multiselect("Select service executives (one or more)", list(mapping), key="amc_execs")
        wanted = sorted({f for e in execs for f in mapping[e]}, key=str.casefold)
        chosen, missing = match_franchises(wanted, options)
        if execs:
            st.caption(f"{len(wanted)} franchises handled by the selected executive(s) · "
                       f"{len(chosen)} found in this export.")
            if missing:
                st.caption("Not in this export: " + "; ".join(missing))
    if not chosen:
        st.info(f"{len(options)} franchises in this file. Select above to see their contracts.")
        return
    mine = df[df["Franchise Name"].isin(chosen)]
    summary = summary_frame(mine)
    st.dataframe(summary, hide_index=True, use_container_width=True)
    detail = detail_frame(mine)
    shown = detail.copy()
    for col in DATES:
        shown[col] = shown[col].dt.strftime("%d.%m.%Y")
    st.dataframe(shown, hide_index=True, use_container_width=True)
    if mine["Serial Number"].str.contains(r"^\d\.\d+E\+\d+$", regex=True).any():
        st.caption("Serial numbers in this export are already in scientific notation (e.g. 2.19852E+16), "
                   "so their last digits are lost in the source file.")
    st.download_button("↓  Download AMC details Excel", data=to_excel(mine),
                       file_name=f"amc_details_{datetime.now():%Y-%m-%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="amc_download")

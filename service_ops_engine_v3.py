"""Analytics engine for the Service Operations Intelligence demonstration.
No network calls are made by this module. Workbooks are processed in memory within the app session.
"""
from __future__ import annotations

from functools import lru_cache

import io
import os
import re
import textwrap
from collections import Counter
from datetime import date, datetime, time, timedelta
from typing import Any, Dict, List, Optional, Sequence, Tuple

import pandas as pd

DATE_FMT = "%Y-%m-%d"
PART_COLUMNS = {
    "spare", "sparedesc", "additive", "additivedesc", "accessories", "accessoriesdesc"
}


@lru_cache(maxsize=262144)
def _clean_str(value: str) -> str:
    s = value.strip()
    if s.lower() in {"nan", "nat", "none", "null"}:
        return ""
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    return s


def clean_text(value: Any) -> str:
    if type(value) is str:                      # fast, cached path: most cells are plain strings
        return _clean_str(value)
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass
    if isinstance(value, (int,)):
        return str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return _clean_str(str(value))


@lru_cache(maxsize=262144)
def _norm_str(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", _clean_str(value).lower())


def norm(value: Any) -> str:
    if type(value) is str:
        return _norm_str(value)
    return re.sub(r"[^a-z0-9]+", "", clean_text(value).lower())


def parse_dt(value: Any) -> Optional[pd.Timestamp]:
    if value is None or clean_text(value) == "":
        return None
    try:
        dt = pd.to_datetime(value, errors="coerce")
        if pd.isna(dt):
            return None
        dt = pd.Timestamp(dt)
        if dt.year <= 1900:
            return None
        return dt
    except Exception:
        return None


def _parse_report_range(text: str) -> Tuple[Optional[pd.Timestamp], Optional[pd.Timestamp]]:
    # Examples: "Date Range :10/1/2026 12:00:00 AM - 10/22/2026 12:00:00 AM"
    match = re.search(r"date\s*range\s*:\s*(.+?)\s+-\s+(.+)$", text, flags=re.I)
    if not match:
        return None, None
    start = parse_dt(match.group(1).strip())
    end = parse_dt(match.group(2).strip())
    return start, end


def _filename_timestamp(name: str) -> Optional[pd.Timestamp]:
    match = re.search(r"(20\d{2}-\d{2}-\d{2})T(\d{6})(?:\.(\d+))?", name)
    if not match:
        return None
    date_part, time_part, fractional = match.groups()
    fmt = "%Y-%m-%dT%H%M%S"
    stamp = f"{date_part}T{time_part}"
    try:
        dt = datetime.strptime(stamp, fmt)
        if fractional:
            micro = (fractional + "000000")[:6]
            dt = dt.replace(microsecond=int(micro))
        return pd.Timestamp(dt)
    except ValueError:
        return None


def _detect_header(preview: pd.DataFrame) -> Optional[int]:
    for idx in range(min(len(preview), 20)):
        vals = {norm(v) for v in preview.iloc[idx].tolist() if clean_text(v)}
        has_ticket = bool(vals & {"ticketno", "ticketnumber", "ticket"})
        has_context = bool(vals & {"calltype", "status", "feedback", "daysold", "repeatcallflag"})
        if has_ticket and has_context:
            return idx
    return None


def _classify(df: pd.DataFrame) -> str:
    columns = {norm(c) for c in df.columns}
    if "ticketno" not in columns and "ticketnumber" not in columns:
        return "unknown"
    if "feedback" in columns and "feedbackdate" in columns:
        return "customer_satisfaction"
    # Calls Registered exports can contain Soft Closure Date and Status too;
    # identify them before Soft Closure reports to avoid misclassifying the whole report.
    if "callbookdate" in columns and ("assignon" in columns or "closedtime" in columns):
        return "calls_registered"
    # Soft Closure (All Status) exports support closure reconciliation and productivity.
    if "softclosuredate" in columns and "status" in columns:
        return "soft_closure"
    if "daysold" in columns and "repeatcallflag" in columns:
        return "pending_calls"
    return "unknown"


def _dedupe_excel_headers(raw_headers: Sequence[Any]) -> List[str]:
    """Match pandas' usual duplicate-header naming while reading the workbook once."""
    names: List[str] = []
    used: set[str] = set()
    next_suffix: Dict[str, int] = {}
    for idx, value in enumerate(raw_headers):
        base = clean_text(value) or f"Unnamed: {idx}"
        name = base
        suffix = next_suffix.get(base, 0)
        if name in used:
            suffix = max(suffix, 1)
            name = f"{base}.{suffix}"
            while name in used:
                suffix += 1
                name = f"{base}.{suffix}"
        used.add(name)
        next_suffix[base] = suffix + 1
        names.append(name)
    return names



_BUILTIN_DATE_FMT_IDS = set(range(14, 23)) | {27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58}


def _is_date_format(code: str) -> bool:
    code = re.sub(r'"[^"]*"|\\.|\[[^\]]*\]|_.|\*.', "", code or "")
    return bool(re.search(r"[dmyhs]", code, flags=re.I))


def _col_index(ref: str) -> int:
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + (ord(ch.upper()) - 64)
        else:
            break
    return n - 1


def _read_xlsx_direct(file_bytes: bytes) -> pd.DataFrame:
    """Parse the first worksheet straight from the XLSX XML (no per-cell objects)."""
    import zipfile
    from lxml import etree
    zf = zipfile.ZipFile(io.BytesIO(file_bytes))
    names = set(zf.namelist())
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

    # locate first sheet
    sheet_path = None
    try:
        wbx = etree.fromstring(zf.read("xl/workbook.xml"))
        first = wbx.find(f"{ns}sheets")[0]
        rid = first.get(f"{rns}id")
        rels = etree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        for rel in rels:
            if rel.get("Id") == rid:
                tgt = rel.get("Target")
                sheet_path = tgt.lstrip("/") if tgt.startswith("/") else "xl/" + tgt
                break
    except Exception:
        sheet_path = None
    if not sheet_path or sheet_path not in names:
        sheet_path = "xl/worksheets/sheet1.xml"
    if sheet_path not in names:
        raise ValueError("worksheet not found")

    shared: List[str] = []
    if "xl/sharedStrings.xml" in names:
        for _, si in etree.iterparse(io.BytesIO(zf.read("xl/sharedStrings.xml")), tag=f"{ns}si"):
            t = si.find(f"{ns}t")
            if t is not None and len(si) == 1:
                shared.append(t.text or "")
            else:
                shared.append("".join(x.text or "" for x in si.iter(f"{ns}t")))
            si.clear()

    date_styles: set = set()
    if "xl/styles.xml" in names:
        st_root = etree.fromstring(zf.read("xl/styles.xml"))
        custom = {}
        nf = st_root.find(f"{ns}numFmts")
        if nf is not None:
            for f in nf:
                custom[int(f.get("numFmtId"))] = f.get("formatCode", "")
        xfs = st_root.find(f"{ns}cellXfs")
        if xfs is not None:
            for i, xf in enumerate(xfs):
                fid = int(xf.get("numFmtId", 0))
                if fid in custom:
                    if _is_date_format(custom[fid]):
                        date_styles.add(str(i))
                elif fid in _BUILTIN_DATE_FMT_IDS:
                    date_styles.add(str(i))

    from xml.sax.saxutils import unescape as _unesc
    epoch = datetime(1899, 12, 30)
    xml = zf.read(sheet_path).decode("utf-8")
    cell_re = re.compile(r"<c\b([^>]*?)(?:/>|>(.*?)</c>)", re.S)
    attr_re = re.compile(r'(\w+)="([^"]*)"')
    v_re = re.compile(r"<v>(.*?)</v>", re.S)
    t_re = re.compile(r"<t[^>]*>(.*?)</t>", re.S)
    ref_re = re.compile(r"([A-Za-z]+)(\d+)")
    col_cache: Dict[str, int] = {}
    cells: Dict[Tuple[int, int], Any] = {}
    max_r = max_c = -1
    seq_r, seq_c = 0, -1
    for m in cell_re.finditer(xml):
        attrs = dict(attr_re.findall(m.group(1)))
        body = m.group(2)
        ref = attrs.get("r")
        if ref:
            rm = ref_re.match(ref)
            letters = rm.group(1)
            ci = col_cache.get(letters)
            if ci is None:
                ci = col_cache[letters] = _col_index(letters)
            ri = int(rm.group(2)) - 1
        else:
            ri, ci = seq_r, seq_c + 1
        seq_r, seq_c = ri, ci
        if not body:
            continue
        t = attrs.get("t")
        val: Any = None
        if t == "inlineStr":
            val = _unesc("".join(t_re.findall(body)))
        else:
            vm = v_re.search(body)
            if vm is None:
                continue
            txt = vm.group(1)
            if t == "s":
                val = shared[int(txt)]
            elif t in ("str", "e"):
                val = _unesc(txt)
            elif t == "b":
                val = txt == "1"
            elif t == "d":
                val = pd.Timestamp(txt).to_pydatetime()
            else:
                num = float(txt)
                if attrs.get("s") in date_styles:
                    try:
                        val = epoch + timedelta(seconds=round(num * 86400.0, 3))
                    except OverflowError:
                        val = num
                elif "." not in txt and "E" not in txt and "e" not in txt:
                    val = int(txt)
                elif num.is_integer():
                    val = int(num)
                else:
                    val = num
        cells[(ri, ci)] = val
        if ri > max_r:
            max_r = ri
        if ci > max_c:
            max_c = ci
    if max_r < 0:
        return pd.DataFrame(dtype=object)
    grid = [[None] * (max_c + 1) for _ in range(max_r + 1)]
    for (ri, ci), val in cells.items():
        grid[ri][ci] = val
    return pd.DataFrame(grid, dtype=object)


def _read_first_sheet_fast(file_bytes: bytes) -> pd.DataFrame:
    """Read the first worksheet as an object DataFrame (header=None) as fast as possible.

    Order: python-calamine (Rust) -> direct XLSX XML reader -> openpyxl read-only -> pandas default
    (the last also handles legacy .xls).
    """
    is_xlsx = file_bytes[:2] == b"PK"
    try:
        import python_calamine  # noqa: F401
        return pd.read_excel(io.BytesIO(file_bytes), sheet_name=0, header=None, dtype=object, engine="calamine")
    except ImportError:
        pass
    except Exception:
        pass
    if is_xlsx:
        try:
            return _read_xlsx_direct(file_bytes)
        except Exception:
            pass
        try:
            import openpyxl
            wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
            try:
                rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
            finally:
                wb.close()
            if rows:
                width = max(len(r) for r in rows)
                for r in rows:
                    r.extend([None] * (width - len(r)))
                return pd.DataFrame(rows, dtype=object)
        except Exception:
            pass
    return pd.read_excel(io.BytesIO(file_bytes), sheet_name=0, header=None, dtype=object)


def parse_report(filename: str, file_bytes: bytes, upload_order: int = 0) -> Dict[str, Any]:
    """Read one Excel workbook once, detect its header and classify the report.

    Previous versions opened every workbook twice (once for the 15-row preview and
    once for the actual data). Reading the first sheet once reduces upload latency,
    especially for the 6k-row CSAT exports, without changing the parsed cell values.
    """
    sheet = _read_first_sheet_fast(file_bytes)
    preview = sheet.iloc[:15].copy()
    header_idx = _detect_header(preview)
    if header_idx is None:
        raise ValueError("Could not locate a report header row containing Ticket No and report fields.")

    metadata = ""
    for row in preview.itertuples(index=False, name=None):
        for cell in row:
            val = clean_text(cell)
            if val and "date range" in val.lower():
                metadata = val
                break
        if metadata:
            break
    period_start, period_end = _parse_report_range(metadata)

    columns = _dedupe_excel_headers(sheet.iloc[header_idx].tolist())
    df = sheet.iloc[header_idx + 1:].copy()
    df.columns = columns
    # Remove only fully empty / unnamed filler columns. Keep all meaningful source columns.
    drop_cols = [c for c in df.columns
                 if clean_text(c).lower().startswith("unnamed") and df[c].isna().all()]
    if drop_cols:
        df = df.drop(columns=drop_cols)
    df = df.dropna(how="all").reset_index(drop=True)
    # Prefer the actual report title printed inside the workbook, then the filename,
    # then headers. Portal downloads are often given generic filenames such as
    # report(3).xlsx. Soft Closure reports can share Call Book Date / Closed Time
    # columns with Calls Registered, so ignoring the workbook title hides SA activity.
    pre_header_text = " ".join(
        clean_text(cell)
        for row in preview.iloc[:header_idx].itertuples(index=False, name=None)
        for cell in row if clean_text(cell)
    )
    title_hint_text = " ".join([pre_header_text, metadata, filename])
    title_hint = norm(title_hint_text)
    if "softclosure" in title_hint or ("soft" in title_hint and "closure" in title_hint):
        report_type = "soft_closure"
    elif "customersatisfaction" in title_hint:
        report_type = "customer_satisfaction"
    elif "callsregistered" in title_hint:
        report_type = "calls_registered"
    elif "pendingcall" in title_hint:
        report_type = "pending_calls"
    else:
        # If a generic-named export has no readable title, use a content-level
        # closure signature before the more generic Calls Registered signature.
        status_col_hint = find_col(df, ["Status", "Call Status"])
        status_values_hint = (df[status_col_hint].map(norm) if status_col_hint else pd.Series(dtype=str))
        has_soft_closure_rows = bool(status_values_hint.map(lambda v: "softclosure" in v or "resolvedsoftclosure" in v).any())
        columns_hint = {norm(c) for c in df.columns}
        if has_soft_closure_rows and ("softclosuredate" in columns_hint or "status" in columns_hint):
            report_type = "soft_closure"
        else:
            report_type = _classify(df)
    if report_type == "unknown":
        raise ValueError("The file was read, but its report type could not be identified. Expected Pending Calls, Calls Registered, Soft Closure, or Customer Satisfaction.")

    filename_dt = _filename_timestamp(filename)
    if filename_dt is not None:
        snapshot_dt = filename_dt
        snapshot_source = "timestamp in filename"
    elif period_end is not None:
        snapshot_dt = pd.Timestamp(period_end.date()) + pd.Timedelta(hours=23, minutes=59)
        snapshot_source = "date range (export time unknown)"
    else:
        snapshot_dt = pd.Timestamp.now().floor("min")
        snapshot_source = "upload time fallback (export time unknown)"

    return {
        "filename": filename,
        "bytes": len(file_bytes),
        "report_type": report_type,
        "df": df,
        "header_row_excel": header_idx + 1,
        "metadata": metadata,
        "report_title": pre_header_text,
        "period_start": period_start,
        "period_end": period_end,
        "snapshot_dt": snapshot_dt,
        "snapshot_source": snapshot_source,
        "upload_order": upload_order,
        "rows": len(df),
    }


def find_col(df: pd.DataFrame, aliases: Sequence[str]) -> Optional[str]:
    mapping = {norm(c): c for c in df.columns}
    for alias in aliases:
        key = norm(alias)
        if key in mapping:
            return mapping[key]
    return None


def choose_value(series: pd.Series) -> Any:
    values = [clean_text(v) for v in series.tolist()]
    values = [v for v in values if v]
    if not values:
        return ""
    counts = Counter(values)
    # Counter preserves first-seen order for ties.
    return counts.most_common(1)[0][0]


def join_values(series: pd.Series, max_len: int = 300) -> str:
    vals = []
    seen = set()
    for value in series.tolist():
        value = clean_text(value)
        if value and value not in seen:
            vals.append(value)
            seen.add(value)
    out = " | ".join(vals)
    if len(out) > max_len:
        return out[: max_len - 3] + "..."
    return out


def get_ticket_col(df: pd.DataFrame) -> Optional[str]:
    return find_col(df, ["Ticket No", "TicketNo", "Ticket Number", "Ticket"])


# Call types excluded from the active-pending population in every view.
# Markers are matched after normalization so spacing, punctuation and capitalization
# differences in CRM exports do not change the exclusion.
# Rework Order is NOT excluded by default. Reconciliation against the approved branch
# PivotTable showed that its 0/1/2-day ticket counts only reproduce when Rework Order
# tickets stay in the active queue (7 tickets in the 3 Nov 2026 export). Set this flag
# to True to restore the earlier exclusion; every view and export follows it.
EXCLUDE_REWORK_ORDER = False
# Exact (normalised) call-type names, same as the IFB Pending Call Bot's STD_EXCLUDE_TYPES:
# COURTESY VISIT and DEALER DEFECTIVE REQUEST.
_EXCLUDED_PENDING_CALL_TYPE_MARKERS = (
    ("courtesyvisit", "dealerdefectiverequest", "reworkorder") if EXCLUDE_REWORK_ORDER
    else ("courtesyvisit", "dealerdefectiverequest")
)


def excluded_call_type_label() -> str:
    """Human-readable list of the call types currently excluded from the active queue."""
    return ("Courtesy/Dealer Defective/Rework Order" if EXCLUDE_REWORK_ORDER
            else "Courtesy/Dealer Defective")
# Cancellation requests are recorded in Pending Reason in the standard CRM export,
# not necessarily in Status. Match common wording variants after normalization.
_EXCLUDED_PENDING_REASON_MARKERS = (
    # Exact reasons from the IFB Pending Call Bot's STD_EXCLUDE_REASONS.
    "requestsoftclosureverification",
    "cancellationrequestverification",
)
# Negative Response and Request for Re-Allocation are retained in the active
# pending population to match the approved branch pivot definition. The keys stay
# present for compatibility with summary/export code; empty marker tuples exclude none.
_EXCLUDED_PENDING_STATUS_MARKERS = {
    "negative_response": (),
    "reallocation": (),
}


# Statuses that can appear in a Soft Closure report without the call being closed.
_SOFT_STILL_OPEN_STATUS = ("negativeresponse", "reallocation", "assigned")


def excluded_pending_call_type_mask(df: pd.DataFrame) -> pd.Series:
    """Return True for source rows whose call type is excluded (Courtesy, Dealer Defective; Rework Order only if EXCLUDE_REWORK_ORDER)."""
    call_type_col = find_col(df, ["Call Type", "CallType"])
    if call_type_col is None:
        return pd.Series(False, index=df.index, dtype=bool)
    return df[call_type_col].map(
        lambda value: norm(value) in _EXCLUDED_PENDING_CALL_TYPE_MARKERS
    ).astype(bool)


def excluded_pending_reason_mask(df: pd.DataFrame) -> pd.Series:
    """Return True for pending-reason rows marked as a cancellation request."""
    reason_col = find_col(df, ["Pending Reason", "Pendency Reason", "Reason for Pending"])
    if reason_col is None:
        return pd.Series(False, index=df.index, dtype=bool)
    normalized = df[reason_col].map(norm)
    return normalized.map(lambda value: value in _EXCLUDED_PENDING_REASON_MARKERS).astype(bool)


def excluded_pending_status_masks(df: pd.DataFrame) -> Dict[str, pd.Series]:
    """Return empty exclusion masks; Negative Response and Re-Allocation remain active."""
    status_col = find_col(df, ["Status", "Call Status"])
    if status_col is None:
        empty = pd.Series(False, index=df.index, dtype=bool)
        return {name: empty.copy() for name in _EXCLUDED_PENDING_STATUS_MARKERS}
    normalized = df[status_col].map(norm)
    return {
        name: normalized.map(lambda value, markers=markers: any(m in value for m in markers)).astype(bool)
        for name, markers in _EXCLUDED_PENDING_STATUS_MARKERS.items()
    }


# Executives left out of every executive-wise report (same list as the IFB Pending Call Bot).
# Matching ignores case, spaces and punctuation. Calls with no executive are left out too.
EXCLUDE_EXECUTIVES = (
    "Darma Raju E", "Dharmaraju", "Darmaraju",
    "Dantuluri Jayanth Varma", "Jayanth",
    "Tathastu", "Tathasthu", "Thathastu", "Thathasthu", "Thatastu",
    "Kaveri", "Kavery", "Kaveeri",
    "UNASSIGNED", "(no executive)",
)
EXECUTIVE_COLUMN_ALIASES = ["Service Executive Name", "Branch Exe Name", "Branch Executive Name", "Executive Name"]

# Soft-closure / closure counts leave out these call types (bot's SOFT_EXCLUDE_TYPES), exact names.
SOFT_EXCLUDE_MARKERS = ("courtesyvisit", "mandatorycalls", "mandatorycall")


def is_excluded_executive(name: Any) -> bool:
    """Same matching as the bot: ignore case/spaces/punctuation; entries of 6+ letters also match
    when contained in the executive's name (or the reverse), which catches spelling variants.
    A blank executive counts as UNASSIGNED and is excluded."""
    k = norm(name) or "unassigned"
    for entry in EXCLUDE_EXECUTIVES:
        b = norm(entry)
        if not b:
            continue
        if k == b or (len(b) >= 6 and b in k) or (len(k) >= 6 and k in b):
            return True
    return False


def excluded_executive_mask(df: pd.DataFrame) -> pd.Series:
    """True for rows whose executive is blank or excluded. No executive column -> nothing excluded."""
    col = find_col(df, EXECUTIVE_COLUMN_ALIASES) if df is not None and not df.empty else None
    if col is None:
        return pd.Series(False, index=df.index if df is not None else [], dtype=bool)
    return df[col].map(is_excluded_executive).astype(bool)


def _ticket_ids_for_mask(df: pd.DataFrame, mask: pd.Series) -> set:
    ticket_col = get_ticket_col(df)
    if not ticket_col or df.empty or not bool(mask.any()):
        return set()
    return {clean_text(v) for v in df.loc[mask, ticket_col].tolist() if clean_text(v)}


def filter_pending_call_types(df: pd.DataFrame) -> pd.DataFrame:
    """Remove excluded call-type rows; active_pending_data removes their whole ticket."""
    mask = excluded_pending_call_type_mask(df)
    return df.loc[~mask].copy()


def distinct_ticket_count(df: pd.DataFrame) -> int:
    ticket_col = get_ticket_col(df)
    if not ticket_col:
        return len(df)
    return len({clean_text(v) for v in df[ticket_col].tolist() if clean_text(v)})


def canonical_labels(series: pd.Series, blank: str = "Unspecified") -> pd.Series:
    """Map names to one display label per case/space/punctuation-insensitive key.

    "CHENDRA C", "Chendra C" and " chendra  c " group together. The label shown is the
    most frequent spelling in the data (ties go to the first occurrence), so existing
    displays keep their source wording while grouping no longer splits on case or spacing.
    """
    cleaned = series.map(clean_text)
    keys = cleaned.map(norm)
    frame = pd.DataFrame({"key": keys.to_numpy(), "label": cleaned.to_numpy(), "pos": range(len(cleaned))})
    frame = frame[frame["key"].ne("")]
    if frame.empty:
        return pd.Series([blank] * len(series), index=series.index)
    stats = frame.groupby(["key", "label"], sort=False, as_index=False).agg(n=("pos", "size"), first=("pos", "min"))
    winners = (stats.sort_values(["key", "n", "first"], ascending=[True, False, True], kind="stable")
                    .drop_duplicates("key", keep="first"))
    mapping = dict(zip(winners["key"], winners["label"]))
    return keys.map(lambda k: mapping.get(k, blank) if k else blank)


AGE_PIVOT_COLUMNS = ["2 days", "3 days", "4+ days",
                     "Grand Total", "More than 2 days", "More than 3 days"]


def age_pivot(df: pd.DataFrame, group_aliases: Sequence[str], group_name: str) -> pd.DataFrame:
    """Exact-day age pivot over one row per active ticket, mirroring the branch PivotTable.

    Buckets are exact Days Old values (2, 3, then 4+). "More than 2 days" and
    "More than 3 days" are separate threshold counts, not additional buckets. The unit
    counted is the consolidated active ticket (one row per distinct Ticket No).
    Pass group_aliases=[] for a single branch-level row.
    """
    cols = [group_name] + AGE_PIVOT_COLUMNS
    if df is None or df.empty or "Days Old" not in df.columns:
        return pd.DataFrame(columns=cols)
    work = pd.DataFrame({"Days": pd.to_numeric(df["Days Old"], errors="coerce").fillna(0).astype(int)})
    gcol = find_col(df, list(group_aliases)) if group_aliases else None
    work[group_name] = canonical_labels(df[gcol]).to_numpy() if gcol else "Ahmedabad Branch"
    work["2 days"] = (work["Days"] == 2).astype(int)
    work["3 days"] = (work["Days"] == 3).astype(int)
    work["4+ days"] = (work["Days"] >= 4).astype(int)
    work["Grand Total"] = 1
    work["More than 2 days"] = (work["Days"] > 2).astype(int)
    work["More than 3 days"] = (work["Days"] > 3).astype(int)
    out = work.groupby(group_name, sort=False)[AGE_PIVOT_COLUMNS].sum().reset_index()
    out = out.sort_values(["Grand Total", group_name], ascending=[False, True], kind="stable").reset_index(drop=True)
    if not gcol:
        return out  # branch-level pivot is a single row; no separate Grand Total row needed
    total = {group_name: "Grand Total", **{c: int(out[c].sum()) for c in AGE_PIVOT_COLUMNS}}
    return pd.concat([out, pd.DataFrame([total])], ignore_index=True)


def summarize_pending_rows(df: pd.DataFrame) -> pd.DataFrame:
    """Consolidate component rows to one record per ticket using vectorised grouping.

    Normal columns use the most-frequent nonblank value, ties go to the earliest
    source occurrence. Component columns preserve distinct values in source order;
    Days Old uses the maximum and Call Book Date uses the earliest valid date.
    """
    ticket_col = get_ticket_col(df)
    if not ticket_col or df.empty:
        return pd.DataFrame(columns=list(df.columns))

    working = df.copy()
    working["__ticket_key"] = working[ticket_col].map(clean_text)
    working = working.loc[working["__ticket_key"].ne("")].copy()
    if working.empty:
        return pd.DataFrame(columns=list(df.columns) + ["Source Row Count"])

    keys = working["__ticket_key"]
    key_order = keys.drop_duplicates().tolist()
    group_sizes = keys.value_counts(sort=False)
    # Use the first source row as the base, then replace consolidated columns.
    result = (working.drop_duplicates("__ticket_key", keep="first")
                    .set_index("__ticket_key", drop=True)
                    .reindex(key_order))
    columns = [c for c in working.columns if c != "__ticket_key"]
    part_norms = {norm(c) for c in columns} & PART_COLUMNS
    part_columns = {c for c in columns if norm(c) in part_norms}
    days_col = next((c for c in columns if norm(c) == "daysold"), None)
    book_col = next((c for c in columns if norm(c) == "callbookdate"), None)

    # Consolidate part/additive/accessory descriptions while preserving source order.
    for col in part_columns:
        cleaned = working[col].map(clean_text)
        tmp = pd.DataFrame({"key": keys, "value": cleaned})
        tmp = tmp[tmp["value"].ne("")]
        if tmp.empty:
            result[col] = ""
        else:
            # Series are already in source order; dict insertion order preserves it.
            joined = tmp.groupby("key", sort=False)["value"].agg(
                lambda values: join_values(values, max_len=300)
            )
            result[col] = joined.reindex(key_order).fillna("")

    if days_col:
        numeric_ages = pd.to_numeric(working[days_col], errors="coerce")
        max_ages = numeric_ages.groupby(keys, sort=False).max()
        result[days_col] = max_ages.reindex(key_order)
        result[days_col] = result[days_col].map(lambda value: int(value) if pd.notna(value) else "")

    if book_col:
        # Parse each source row once, not once for every ticket group.
        parsed_dates = _to_dt(working[book_col])
        try:
            parsed_dates = parsed_dates.where(parsed_dates.dt.year > 1900)
        except Exception:
            pass
        earliest = parsed_dates.groupby(keys, sort=False).min().reindex(key_order)
        # Where no valid date exists, preserve the previous mode/first-seen fallback.
        cleaned_book = working[book_col].map(clean_text)
        valid = cleaned_book.ne("")
        if valid.any():
            tmp = pd.DataFrame({"key": keys[valid], "value": cleaned_book[valid], "row": range(int(valid.sum()))})
            mode_book = _first_mode_map(tmp)
        else:
            mode_book = {}
        result[book_col] = [earliest.loc[k] if pd.notna(earliest.loc[k]) else mode_book.get(k, "") for k in key_order]

    # Efficient per-column modes: group value frequencies and stable first occurrence.
    special = part_columns | {c for c in (days_col, book_col) if c}
    for col in columns:
        if col in special or col == ticket_col:
            continue
        cleaned = working[col].map(clean_text)
        nonblank = cleaned.ne("")
        if not nonblank.any():
            result[col] = ""
            continue
        tmp = pd.DataFrame({"key": keys[nonblank].to_numpy(),
                            "value": cleaned[nonblank].to_numpy(),
                            "row": working.index[nonblank].to_numpy()})
        # Each (ticket, value) pair appears once with count and its first row.
        stats = tmp.groupby(["key", "value"], sort=False, as_index=False).agg(
            count=("row", "size"), first=("row", "min")
        )
        winners = (stats.sort_values(["key", "count", "first"],
                                     ascending=[True, False, True], kind="stable")
                        .drop_duplicates("key", keep="first"))
        mode_map = dict(zip(winners["key"], winners["value"]))
        result[col] = [mode_map.get(k, "") for k in key_order]

    result[ticket_col] = key_order
    result["Source Row Count"] = [int(group_sizes.get(k, 0)) for k in key_order]
    result = result.reset_index(drop=True)
    return result[columns + ["Source Row Count"]]


def _first_mode_map(tmp: pd.DataFrame) -> Dict[str, str]:
    """Return most frequent value per key; ties use earliest source row."""
    if tmp.empty:
        return {}
    stats = tmp.groupby(["key", "value"], sort=False, as_index=False).agg(
        count=("row", "size"), first=("row", "min")
    )
    winners = (stats.sort_values(["key", "count", "first"],
                                 ascending=[True, False, True], kind="stable")
                    .drop_duplicates("key", keep="first"))
    return dict(zip(winners["key"], winners["value"]))


def _get_value(row: pd.Series, aliases: Sequence[str]) -> str:
    for alias in aliases:
        col = find_col(pd.DataFrame(columns=row.index), [alias])
        if col is not None:
            return clean_text(row.get(col, ""))
    return ""


def enrich_pending(pending_df: pd.DataFrame, snapshot_dt: pd.Timestamp) -> pd.DataFrame:
    df = pending_df.copy()
    aliases = {
        "Ticket No": ["Ticket No", "TicketNo", "Ticket Number", "Ticket"],
        "Franchise Name": ["Franchise Name", "FrName", "Franchise"],
        "Customer Name": ["Customer Name"],
        "Service Executive Name": ["Service Executive Name", "Branch Exe Name", "Executive Name"],
        "Technician Name": ["Technician Name"],
        "Days Old": ["Days Old"],
        "Escalation Level": ["ESCLATION LEVEL", "Escalation Level", "Escalation"],
        "Scheduled Date": ["Scheduled date", "Schedule Date", "Scheduled Date"],
        "Status": ["Status"],
        "Repeat Call Flag": ["repeatcall flag", "Repeat Call Flag"],
        "Call Type": ["Call Type"],
        "Pending Reason": ["Pending Reason", "PendingReason", "Reason for Pendency", "Pendency Reason"],
        "Product": ["Product"],
        "Model": ["Model"],
        "Customer Code": ["Customer Code"],
        "Call Book Date": ["Call Book Date"],
    }
    for standard, choices in aliases.items():
        col = find_col(df, choices)
        df[standard] = df[col].map(clean_text) if col else ""
    ages = pd.to_numeric(df["Days Old"], errors="coerce")
    call_dates = _to_dt(df["Call Book Date"])
    calc_ages = (snapshot_dt.normalize() - call_dates.dt.normalize()).dt.days
    calc_ages = calc_ages.where(call_dates.dt.year > 1900)
    ages = ages.fillna(calc_ages).fillna(0).clip(lower=0)
    df["Days Old"] = ages.astype(int)
    sched = _to_dt(df["Scheduled Date"])
    sched = sched.where(sched.dt.year > 1900)
    sched_overdue = (sched < snapshot_dt).fillna(False)

    # Keep source escalation/repeat values as descriptive indicators only; they do not affect ordering.
    df["Has Escalation"] = df["Escalation Level"].map(
        lambda v: bool(clean_text(v)) and norm(v) not in {"na", "none", "nan", "0"}
    )
    df["Is Repeat Call"] = df["Repeat Call Flag"].map(
        lambda v: norm(v) in {"x", "yes", "y", "true", "1", "repeat", "repeatcall"}
    )
    df["Missing Executive"] = df["Service Executive Name"].map(lambda v: not bool(clean_text(v)))
    df["Missing Technician"] = df["Technician Name"].map(lambda v: not bool(clean_text(v)))
    df["Snapshot As Of"] = snapshot_dt.strftime("%Y-%m-%d %H:%M")
    df["Scheduled Overdue"] = sched_overdue.astype(bool)
    # ONLY sort key: Days Old descending. Equal-age calls preserve their source order.
    # There is no score, weighting, escalation/repeat/schedule tie-breaker, or colour band.
    df = df.sort_values(by="Days Old", ascending=False, kind="stable", na_position="last").reset_index(drop=True)
    df.insert(0, "Order", range(1, len(df) + 1))
    return df


def _group_ticket_ids(df: pd.DataFrame) -> set:
    col = get_ticket_col(df)
    if not col:
        return set()
    return {clean_text(v) for v in df[col].tolist() if clean_text(v)}


def _pending_status_map(df: pd.DataFrame) -> Dict[str, str]:
    col_ticket = get_ticket_col(df)
    col_status = find_col(df, ["Status"])
    if not col_ticket:
        return {}
    if not col_status:
        return {clean_text(t): "" for t in df[col_ticket] if clean_text(t)}
    out = {}
    for ticket, group in df.groupby(df[col_ticket].map(clean_text), sort=False):
        if ticket:
            out[clean_text(ticket)] = choose_value(group[col_status])
    return out


_DT_FORMATS = ["%m/%d/%Y %I:%M:%S %p", "%m/%d/%Y %H:%M:%S", "%m/%d/%Y %I:%M %p", "%m/%d/%Y %H:%M",
               "%m/%d/%Y", "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d"]


def _fast_datetimes(series: pd.Series) -> pd.Series:
    """Same result as pd.to_datetime(format='mixed') but parses each DISTINCT value once, using a fixed
    month-first format when the whole column follows one (text dates otherwise cost ~35 us per cell)."""
    if pd.api.types.is_datetime64_any_dtype(series):
        return pd.to_datetime(series, errors="coerce")
    uniq = pd.Series(pd.unique(series.dropna()))
    if uniq.empty:
        return pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")
    parsed = None
    if bool(uniq.map(type).eq(str).all()):
        best, best_ok = None, -1
        for fmt in _DT_FORMATS:
            try:
                p = pd.to_datetime(uniq, format=fmt, errors="coerce")
            except Exception:
                continue
            ok = int(p.notna().sum())
            if ok > best_ok:
                best, best_ok = p, ok
            if ok == len(uniq):
                break
        if best is not None and best_ok > 0:
            parsed = best
            missing = parsed.isna()
            if missing.any():                                  # odd leftovers: the original per-value parser
                parsed = parsed.copy()
                parsed[missing] = pd.to_datetime(uniq[missing], errors="coerce", format="mixed")
    if parsed is None:
        parsed = pd.to_datetime(uniq, errors="coerce", format="mixed")
    mapper = pd.Series(parsed.values, index=pd.Index(uniq))
    out = series.map(mapper)
    return pd.to_datetime(out, errors="coerce")


def _to_dt(series: pd.Series) -> pd.Series:
    """Drop-in for pd.to_datetime(series, errors='coerce', format='mixed'), much faster on text dates."""
    try:
        return _fast_datetimes(series)
    except Exception:
        return pd.to_datetime(series, errors="coerce", format="mixed")


def _valid_datetime_series(series: pd.Series) -> pd.Series:
    """Parse mixed Excel timestamps while treating 1900 placeholder dates as missing."""
    try:
        parsed = _fast_datetimes(series)
    except Exception:
        parsed = pd.to_datetime(series, errors="coerce", format="mixed")
    try:
        return parsed.where(parsed.notna() & (parsed.dt.year > 1900))
    except Exception:
        return pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")


def soft_closure_ticket_ids_as_of(reports: List[Dict[str, Any]], snapshot_dt: pd.Timestamp) -> set:
    """Ticket IDs with a soft-closure event at or before the pending snapshot time."""
    closed_ids = set()
    for report in reports:
        if report.get("report_type") == "calls_registered":
            # Calls Registered exports carry Soft Closure Date and Status. A ticket counts as
            # confirmed soft-closed only when the Status says so AND the closure timestamp is a
            # real date (1900 placeholders ignored) at or before the pending snapshot. No
            # period-based fallback is applied, so Negative Response / Re-Allocation tickets
            # that merely carry a stray closure stamp stay in the active queue.
            reg = report.get("df", pd.DataFrame())
            reg_ticket = get_ticket_col(reg)
            reg_soft = find_col(reg, ["Soft Closure Date", "Soft Closed Date", "SoftClosureDate"]) if not reg.empty else None
            reg_status = find_col(reg, ["Status", "Call Status"]) if not reg.empty else None
            if reg_ticket and reg_soft and reg_status:
                stamps = _valid_datetime_series(reg[reg_soft])
                confirmed = reg[reg_status].map(lambda v: "softclosure" in norm(v))
                hit = confirmed & stamps.notna() & (stamps <= pd.Timestamp(snapshot_dt))
                closed_ids.update(clean_text(v) for v in reg.loc[hit, reg_ticket].tolist() if clean_text(v))
            continue
        if report.get("report_type") != "soft_closure":
            continue
        df = report.get("df", pd.DataFrame())
        ticket_col = get_ticket_col(df)
        if not ticket_col or df.empty:
            continue
        soft_col = find_col(df, ["Soft Closure Date", "Soft Closed Date", "SoftClosureDate", "Closure Date"])
        closed_col = find_col(df, ["ClosedDate", "Closed Date", "Closed Time", "Closed Timestamp"])
        status_col = find_col(df, ["Status", "Call Status"])
        if soft_col:
            event_ts = _valid_datetime_series(df[soft_col])
        else:
            event_ts = pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")
        if closed_col:
            event_ts = event_ts.fillna(_valid_datetime_series(df[closed_col]))
        # Vectorised (was a row-by-row iterrows loop that took seconds on 50k+ rows and ran on every rerun).
        tickets = df[ticket_col].map(clean_text)
        keep = tickets != ""
        if status_col:
            keep &= ~df[status_col].map(lambda v: any(m in norm(v) for m in _SOFT_STILL_OPEN_STATUS))
        snap = pd.Timestamp(snapshot_dt)
        has_event = event_ts.reindex(df.index).notna()
        closed_ids.update(tickets[keep & has_event & (event_ts.reindex(df.index) <= snap)].tolist())
        # Conservative fallback only when event timestamps are absent: use report-period timing.
        period_end = report.get("period_end")
        fallback = False
        if period_end is not None:
            if pd.Timestamp(period_end).date() < snap.date():
                fallback = True
            elif (pd.Timestamp(period_end).date() == snap.date()
                  and pd.Timestamp(report.get("snapshot_dt")) <= snap):
                fallback = True
        if fallback:
            closed_ids.update(tickets[keep & ~has_event].tolist())
    return closed_ids


_APD_CACHE: Dict[Any, Any] = {}


def active_pending_data(report: Dict[str, Any], reports: Optional[List[Dict[str, Any]]] = None) -> Tuple[pd.DataFrame, pd.DataFrame, Dict[str, Any]]:
    """Memoised wrapper: the same report is consolidated up to 4x per analysis, so do the work once."""
    key = (id(report), id(report.get("df")), id(reports), len(reports) if reports else 0)
    hit = _APD_CACHE.get(key)
    if hit is None:
        hit = _active_pending_data_impl(report, reports)
        if len(_APD_CACHE) > 4:
            _APD_CACHE.pop(next(iter(_APD_CACHE)))
        _APD_CACHE[key] = (hit, report, reports)      # keep refs so ids stay unique while cached
        hit = _APD_CACHE[key]
    (g, rws, stats), _r, _rs = hit
    return g.copy(), rws.copy(), dict(stats)


def _active_pending_data_impl(report: Dict[str, Any], reports: Optional[List[Dict[str, Any]]] = None) -> Tuple[pd.DataFrame, pd.DataFrame, Dict[str, Any]]:
    """Return one row per active pending ticket plus its source rows and exclusion stats.

    Exclusions: Courtesy and Dealer Defective call types (plus Rework Order only when
    EXCLUDE_REWORK_ORDER is set); cancellation
    requests recorded in Pending Reason; and tickets soft-closed at or before the
    snapshot timestamp. Negative Response and Request for Re-Allocation statuses remain
    in the active pending population. If any component row matches an exclusion, the
    entire ticket is removed from the active queue.
    """
    reports = reports or [report]
    # Cache consolidation/exclusions within one analysis run. Snapshot comparison
    # asks for current and previous active queues again; don't regroup thousands of
    # component rows on each call. The key changes when closure reports change.
    soft_sig = tuple(sorted(
        (str(r.get("filename", "")), str(r.get("snapshot_dt", "")), int(r.get("rows", 0)))
        for r in reports if r.get("report_type") in ("soft_closure", "calls_registered")
    ))
    cache_key = (str(report.get("filename", "")), str(report.get("snapshot_dt", "")), soft_sig)
    cached = report.setdefault("_active_pending_cache", {}).get(cache_key)
    if cached is not None:
        cached_grouped, cached_rows, cached_stats = cached
        return cached_grouped.copy(), cached_rows.copy(), dict(cached_stats)

    source_df = report.get("df", pd.DataFrame())
    ticket_col_source = get_ticket_col(source_df)
    if not ticket_col_source:
        empty_df = source_df.iloc[0:0].copy()
        return pd.DataFrame(columns=list(source_df.columns)), empty_df, {
            "source_distinct_tickets": 0, "active_tickets": 0, "excluded_tickets": 0,
            "soft_closed_tickets": 0, "negative_response_tickets": 0,
            "reallocation_tickets": 0, "excluded_call_type_tickets": 0,
            "cancellation_request_tickets": 0,
            "excluded_ticket_ids": set(), "active_ticket_ids": set(),
            "negative_response_ids": set(), "reallocation_ids": set(), "soft_closed_ids": set(),
            "excluded_call_type_ids": set(), "cancellation_request_ids": set(),
        }

    # A ticket is excluded as a whole if any component row carries an excluded call type
    # or a cancellation-request pending reason.
    raw_ticket_ids = {clean_text(v) for v in source_df[ticket_col_source].tolist() if clean_text(v)}
    call_type_mask = excluded_pending_call_type_mask(source_df)
    excluded_call_type_ids = _ticket_ids_for_mask(source_df, call_type_mask)
    cancellation_reason_mask = excluded_pending_reason_mask(source_df)
    cancellation_request_ids = _ticket_ids_for_mask(source_df, cancellation_reason_mask) - excluded_call_type_ids
    by_type = filter_pending_call_types(source_df)
    grouped = summarize_pending_rows(by_type)
    grouped_ticket_col = get_ticket_col(grouped)
    grouped_ids = {clean_text(v) for v in grouped[grouped_ticket_col].tolist() if clean_text(v)} if grouped_ticket_col else set()
    # Excluded / unassigned executives are dropped at ticket level, like the bot's executive-wise reports.
    excluded_executive_ids: set = set()
    if grouped_ticket_col and not grouped.empty:
        exec_mask = excluded_executive_mask(grouped)
        excluded_executive_ids = {clean_text(v) for v in grouped.loc[exec_mask, grouped_ticket_col].tolist() if clean_text(v)}
    excluded_executive_ids -= (excluded_call_type_ids | cancellation_request_ids)
    candidate_ids = grouped_ids - excluded_call_type_ids - cancellation_request_ids

    # Status values are retained as operational states; they do not remove tickets.
    status_masks = excluded_pending_status_masks(by_type)
    negative_ids = _ticket_ids_for_mask(by_type, status_masks["negative_response"]) & candidate_ids
    reallocation_ids = _ticket_ids_for_mask(by_type, status_masks["reallocation"]) & candidate_ids

    snapshot_dt = pd.Timestamp(report.get("snapshot_dt"))
    soft_closed_ids = soft_closure_ticket_ids_as_of(reports, snapshot_dt)
    soft_matched = candidate_ids & soft_closed_ids

    # Keep exclusion categories mutually exclusive for management reconciliation.
    negative_only = negative_ids - soft_matched
    reallocation_only = reallocation_ids - soft_matched - negative_ids
    # Negative Response and Request for Re-Allocation are retained, so they are never
    # part of the exclusion set (the marker tuples are empty today; this keeps that true
    # even if markers are ever added for reporting).
    excluded_ids = excluded_call_type_ids | cancellation_request_ids | soft_matched | excluded_executive_ids
    active_ids = raw_ticket_ids - excluded_ids

    active_grouped = grouped[grouped[grouped_ticket_col].map(clean_text).isin(active_ids)].copy().reset_index(drop=True) if grouped_ticket_col else grouped.copy()
    source_ticket_ids = by_type[ticket_col_source].map(clean_text)
    active_source_rows = by_type[source_ticket_ids.isin(active_ids)].copy().reset_index(drop=True)

    stats = {
        "source_distinct_tickets": len(raw_ticket_ids),
        "active_tickets": len(active_ids),
        "excluded_tickets": len(raw_ticket_ids - active_ids),
        "soft_closed_tickets": len(soft_matched),
        "negative_response_tickets": len(negative_only),
        "reallocation_tickets": len(reallocation_only),
        "excluded_call_type_tickets": len(excluded_call_type_ids),
        "cancellation_request_tickets": len(cancellation_request_ids),
        "excluded_executive_tickets": len(excluded_executive_ids),
        "excluded_call_type_ids": excluded_call_type_ids,
        "cancellation_request_ids": cancellation_request_ids,
        "reallocation_ids": reallocation_only,
        "excluded_ticket_ids": excluded_ids,
        "active_ticket_ids": active_ids,
        "negative_response_ids": negative_only,
        "soft_closed_ids": soft_matched,
    }
    report.setdefault("_active_pending_cache", {})[cache_key] = (
        active_grouped.copy(), active_source_rows.copy(), dict(stats)
    )
    return active_grouped, active_source_rows, stats


def _ticket_state_map(grouped: pd.DataFrame, ticket_col: str) -> Dict[str, Dict[str, Any]]:
    """{ticket: status/age/executive/franchise} built column-wise (no per-row pandas calls)."""
    n = len(grouped)
    def texts(cands):
        col = find_col(grouped, cands)
        return grouped[col].map(clean_text).tolist() if col else [""] * n
    age_col = find_col(grouped, ["Days Old"])
    ages = pd.to_numeric(grouped[age_col], errors="coerce").fillna(0).tolist() if age_col else [0] * n
    out: Dict[str, Dict[str, Any]] = {}
    for key, status, age, ex, fr in zip(texts([ticket_col]), texts(["Status"]), ages,
                                        texts(["Service Executive Name"]), texts(["Franchise Name", "Franchise"])):
        if key:
            out[key] = {"status": status, "age": age, "executive": ex, "franchise": fr}
    return out


def snapshot_comparison(previous: Optional[Dict[str, Any]], current: Dict[str, Any],
                        reports: Optional[List[Dict[str, Any]]] = None) -> Tuple[pd.DataFrame, Dict[str, int]]:
    """Compare only tickets active at each snapshot, using closure timestamps when available."""
    reports = reports or [current] + ([previous] if previous else [])
    cur_grouped, _, _ = active_pending_data(current, reports)
    cur_ticket = get_ticket_col(cur_grouped)
    if not cur_ticket:
        return pd.DataFrame(), {"new": 0, "continuing": 0, "missing": 0, "status_changed": 0, "age_increased": 0}
    cur_map = _ticket_state_map(cur_grouped, cur_ticket)

    prev_map = {}
    if previous:
        prev_grouped, _, _ = active_pending_data(previous, reports)
        prev_tcol = get_ticket_col(prev_grouped)
        prev_map = _ticket_state_map(prev_grouped, prev_tcol) if prev_tcol else {}

    prev_ids, cur_ids = set(prev_map), set(cur_map)
    records = []
    status_changed = age_increased = 0
    for key in sorted(prev_ids | cur_ids):
        prev_item = prev_map.get(key)
        cur_item = cur_map.get(key)
        if prev_item and cur_item:
            status_diff = bool(prev_item["status"] and cur_item["status"] and norm(prev_item["status"]) != norm(cur_item["status"]))
            age_diff = float(cur_item["age"]) > float(prev_item["age"])
            status_changed += int(status_diff)
            age_increased += int(age_diff)
            if status_diff and age_diff:
                movement = "Present; status changed and age increased"
            elif status_diff:
                movement = "Present; status changed"
            elif age_diff:
                movement = "Present; age increased"
            else:
                movement = "Present in both snapshots"
        elif cur_item:
            movement = "Newly present in latest pending report"
        else:
            movement = "No longer present in latest report (not proof of closure)"
        records.append({
            "Ticket No": key,
            "Movement": movement,
            "Previous Status": prev_item["status"] if prev_item else "",
            "Current Status": cur_item["status"] if cur_item else "",
            "Previous Days Old": prev_item["age"] if prev_item else "",
            "Current Days Old": cur_item["age"] if cur_item else "",
            "Previous Executive": prev_item["executive"] if prev_item else "",
            "Current Executive": cur_item["executive"] if cur_item else "",
            "Previous Franchise": prev_item["franchise"] if prev_item else "",
            "Current Franchise": cur_item["franchise"] if cur_item else "",
        })
    counts = {
        "new": len(cur_ids - prev_ids),
        "continuing": len(cur_ids & prev_ids),
        "missing": len(prev_ids - cur_ids),
        "status_changed": status_changed,
        "age_increased": age_increased,
    }
    return pd.DataFrame(records), counts

def _report_period_end_date(report: Dict[str, Any]) -> date:
    """Return the latest date the report claims to cover, distinct from export time."""
    period_end = report.get("period_end")
    if period_end is not None and not pd.isna(period_end):
        return pd.Timestamp(period_end).date()
    return pd.Timestamp(report.get("snapshot_dt")).date()


def _has_precise_export_time(report: Dict[str, Any]) -> bool:
    """Only a timestamp parsed from the filename is treated as a known export time."""
    return clean_text(report.get("snapshot_source")).lower() == "timestamp in filename"


def _report_sort_key(report: Dict[str, Any]) -> Tuple[Any, ...]:
    """Sort first by report end date, then by a real export timestamp when available."""
    end_day = _report_period_end_date(report)
    if _has_precise_export_time(report):
        time_key = pd.Timestamp(report.get("snapshot_dt"))
    else:
        # This is only an ordering fallback. UI selection warns/asks when this would
        # compete with another candidate on the same report date.
        time_key = pd.Timestamp(datetime.combine(end_day, time.max))
    return (end_day, time_key, int(report.get("upload_order", 0)))


def _is_before_report(candidate: Dict[str, Any], current: Dict[str, Any]) -> bool:
    """Whether a report can safely be treated as an earlier snapshot than current."""
    candidate_day = _report_period_end_date(candidate)
    current_day = _report_period_end_date(current)
    if candidate_day < current_day:
        return True
    if candidate_day > current_day:
        return False
    # Same-day ordering is reliable only when both reports have true export timestamps.
    if _has_precise_export_time(candidate) and _has_precise_export_time(current):
        return pd.Timestamp(candidate.get("snapshot_dt")) < pd.Timestamp(current.get("snapshot_dt"))
    return False


def _latest_by_type(
    reports: List[Dict[str, Any]],
    report_type: str,
    on_or_before: Optional[date] = None,
    selected_report_orders: Optional[Dict[str, int]] = None,
) -> Optional[Dict[str, Any]]:
    items = [r for r in reports if r["report_type"] == report_type]
    if on_or_before:
        eligible = [r for r in items if _report_period_end_date(r) <= on_or_before]
        # If no file ends on/before the selected date, use the latest available file
        # rather than silently pretending that it covers the selected date.
        if eligible:
            items = eligible
    if not items:
        return None
    selected_order = (selected_report_orders or {}).get(report_type)
    if selected_order is not None:
        chosen = [r for r in items if int(r.get("upload_order", -1)) == int(selected_order)]
        if chosen:
            return chosen[0]
    return max(items, key=_report_sort_key)



def _pendency_reason_outputs(pending_df: pd.DataFrame) -> Tuple[pd.DataFrame, Dict[str, Any]]:
    """Summarise recorded pendency reasons from one row per active ticket.

    Shares use only tickets with a recorded reason as denominator. Reason coverage is
    shown separately against all active tickets so sparse data cannot be misrepresented.
    """
    total_tickets = int(len(pending_df)) if pending_df is not None else 0
    reason_col = find_col(
        pending_df if pending_df is not None else pd.DataFrame(),
        ["Pending Reason", "PendingReason", "Reason for Pendency", "Pendency Reason"],
    )
    empty = pd.DataFrame(columns=["Reason", "Tickets", "Share of Recorded Reasons (%)"])
    if pending_df is None or pending_df.empty or not reason_col:
        return empty, {
            "total_tickets": total_tickets, "recorded_reason_tickets": 0,
            "unrecorded_reason_tickets": total_tickets, "coverage_pct": 0.0,
            "reason_col_available": bool(reason_col),
        }
    values = pending_df[reason_col].map(clean_text)
    # Treat common placeholders as not recorded, not as real reasons.
    placeholders = {"", "-", "--", "na", "n/a", "none", "null", "not available", "not specified", "unknown"}
    valid_mask = values.map(lambda value: norm(value) not in {norm(x) for x in placeholders})
    valid = values[valid_mask]
    counts = valid.value_counts()
    recorded = int(valid_mask.sum())
    summary = pd.DataFrame({"Reason": counts.index.astype(str), "Tickets": counts.values.astype(int)})
    if not summary.empty and recorded:
        summary["Share of Recorded Reasons (%)"] = (summary["Tickets"] * 100.0 / recorded).round(1)
        summary = summary.sort_values(["Tickets", "Reason"], ascending=[False, True], kind="stable").reset_index(drop=True)
    else:
        summary = empty.copy()
    return summary, {
        "total_tickets": total_tickets,
        "recorded_reason_tickets": recorded,
        "unrecorded_reason_tickets": max(0, total_tickets - recorded),
        "coverage_pct": round(100.0 * recorded / total_tickets, 1) if total_tickets else 0.0,
        "reason_col_available": True,
    }


def _not_happy_detail(csat: pd.DataFrame) -> pd.DataFrame:
    """One row per distinct ticket whose feedback is NOT HAPPY, in source order."""
    cols = ["Ticket No", "Call Type", "Franchise", "Executive", "Technician", "Closed Date", "Feedback Date"]
    if csat is None or csat.empty:
        return pd.DataFrame(columns=cols)
    fb_col = find_col(csat, ["FeedBack", "Feedback", "Feedback Score"])
    tk_col = get_ticket_col(csat)
    if not fb_col or not tk_col:
        return pd.DataFrame(columns=cols)
    fb = csat[fb_col].map(lambda v: clean_text(v).upper()).replace({"NOTHAPPY": "NOT HAPPY", "NOT_HAPPY": "NOT HAPPY"})
    sub = csat.loc[fb == "NOT HAPPY"].copy()
    sub["__tk"] = sub[tk_col].map(clean_text)
    sub = sub.loc[sub["__tk"] != ""].drop_duplicates("__tk", keep="first")
    out = pd.DataFrame({"Ticket No": sub["__tk"].to_numpy()})
    for label, aliases in (("Call Type", ["Call Type"]), ("Franchise", ["FrName", "Franchise Name"]),
                           ("Executive", ["Branch Exe Name", "Service Executive Name"]),
                           ("Technician", ["Technician Name"]), ("Closed Date", ["Closed Date"]),
                           ("Feedback Date", ["FeedBack Date", "Feedback Date"])):
        c = find_col(sub, aliases)
        out[label] = sub[c].map(clean_text).to_numpy() if c else ""
    return out.reset_index(drop=True)[cols]


def _age_summary_frame(priorities: pd.DataFrame) -> pd.DataFrame:
    """Exact-day bands (0, 1, 2, 3) matching the branch PivotTable, then 4-6 and 7+ days."""
    days = _days_series(priorities) if len(priorities) else pd.Series([], dtype=int)
    banded = pd.cut(days, bins=[-1, 0, 1, 2, 3, 6, float("inf")],
                    labels=["0 days", "1 day", "2 days", "3 days", "4–6 days", "7+ days"])
    return banded.value_counts(sort=False).rename_axis("Age Bucket").reset_index(name="Unique Tickets")


_FRANCHISE_SUMMARY_COLUMNS = ["Franchise", "Pending Tickets", "Aged >2 Days", "Aged >3 Days", "Aged 7+ Days",
                              "Escalated Tickets", "Repeat-call Flags", "Average Age (days)"]
_EXECUTIVE_SUMMARY_COLUMNS = ["Executive", "Pending Tickets", "2 days", "3 days", "4+ days",
                              "Aged >2 Days", "Aged >3 Days", "Aged 7+ Days", "Escalated Tickets",
                              "Repeat-call Flags", "Overdue Scheduled", "Average Age (days)"]


def _days_series(df: pd.DataFrame) -> pd.Series:
    return pd.to_numeric(df["Days Old"], errors="coerce").fillna(0).astype(int)


def _franchise_summary_frame(priorities: pd.DataFrame) -> pd.DataFrame:
    """One row per franchise over distinct active tickets (case/space-insensitive grouping)."""
    col = find_col(priorities, ["Franchise Name"])
    if not col or priorities.empty:
        return pd.DataFrame(columns=_FRANCHISE_SUMMARY_COLUMNS)
    t = priorities.copy()
    t["Franchise"] = canonical_labels(t[col]).to_numpy()
    t["_d"] = _days_series(t)
    out = t.groupby("Franchise", dropna=False).agg(
        **{"Pending Tickets": ("Ticket No", "count"),
           "Aged >2 Days": ("_d", lambda x: int((x > 2).sum())),
           "Aged >3 Days": ("_d", lambda x: int((x > 3).sum())),
           "Aged 7+ Days": ("_d", lambda x: int((x >= 7).sum())),
           "Escalated Tickets": ("Has Escalation", lambda x: int(x.astype(bool).sum())),
           "Repeat-call Flags": ("Is Repeat Call", lambda x: int(x.astype(bool).sum())),
           "Average Age (days)": ("_d", lambda x: round(float(x.mean()), 1))}
    ).reset_index()
    return out.sort_values(["Aged >2 Days", "Pending Tickets"], ascending=False, kind="stable").reset_index(drop=True)[_FRANCHISE_SUMMARY_COLUMNS]


def _executive_summary_frame(priorities: pd.DataFrame) -> pd.DataFrame:
    """One row per executive over distinct active tickets, with exact-day buckets and thresholds."""
    col = find_col(priorities, ["Service Executive Name"])
    if not col or priorities.empty:
        return pd.DataFrame(columns=_EXECUTIVE_SUMMARY_COLUMNS)
    t = priorities.copy()
    t["Executive"] = canonical_labels(t[col]).to_numpy()
    t["_d"] = _days_series(t)
    out = t.groupby("Executive", dropna=False).agg(
        **{"Pending Tickets": ("Ticket No", "count"),
           "2 days": ("_d", lambda x: int((x == 2).sum())),
           "3 days": ("_d", lambda x: int((x == 3).sum())),
           "4+ days": ("_d", lambda x: int((x >= 4).sum())),
           "Aged >2 Days": ("_d", lambda x: int((x > 2).sum())),
           "Aged >3 Days": ("_d", lambda x: int((x > 3).sum())),
           "Aged 7+ Days": ("_d", lambda x: int((x >= 7).sum())),
           "Escalated Tickets": ("Has Escalation", lambda x: int(x.astype(bool).sum())),
           "Repeat-call Flags": ("Is Repeat Call", lambda x: int(x.astype(bool).sum())),
           "Overdue Scheduled": ("Scheduled Overdue", lambda x: int(x.astype(bool).sum())),
           "Average Age (days)": ("_d", lambda x: round(float(x.mean()), 1))}
    ).reset_index()
    return out.sort_values(["Pending Tickets", "Escalated Tickets"], ascending=False, kind="stable").reset_index(drop=True)[_EXECUTIVE_SUMMARY_COLUMNS]


def analyze_reports(
    reports: List[Dict[str, Any]],
    analysis_date: Optional[date] = None,
    selected_report_orders: Optional[Dict[str, int]] = None,
) -> Dict[str, Any]:
    selected_report_orders = selected_report_orders or {}
    pending_reports = sorted(
        [r for r in reports if r["report_type"] == "pending_calls"],
        key=_report_sort_key,
    )
    if not pending_reports:
        raise ValueError("Upload at least one Pending Call report to generate the oldest-first pending-call list.")

    selected_pending_order = selected_report_orders.get("pending_calls")
    selected_pending = next(
        (r for r in pending_reports if selected_pending_order is not None and int(r.get("upload_order", -1)) == int(selected_pending_order)),
        None,
    )
    if analysis_date is None:
        analysis_date = _report_period_end_date(selected_pending or max(pending_reports, key=_report_sort_key))
    eligible_pending = [r for r in pending_reports if _report_period_end_date(r) <= analysis_date]
    if not eligible_pending:
        raise ValueError("No Pending Call snapshot exists on or before the selected analysis date. Choose a later date or upload an earlier report.")
    if selected_pending is not None and _report_period_end_date(selected_pending) <= analysis_date:
        current = selected_pending
    else:
        current = max(eligible_pending, key=_report_sort_key)
    # Do not compare two same-date reports when either lacks an actual export time;
    # their chronological order is unknown. Older dated snapshots remain available.
    prev_candidates = [r for r in pending_reports if _is_before_report(r, current)]
    previous = max(prev_candidates, key=_report_sort_key) if prev_candidates else None

    current_type_rows = filter_pending_call_types(current["df"])
    current_ticket_df, current_eligible_rows, current_exclusion_stats = active_pending_data(current, reports)
    # Keep recorded Pending Reason values for a transparent distribution chart. Blank reasons
    # are tracked separately and never assigned an inferred category.
    priorities = enrich_pending(current_ticket_df, current["snapshot_dt"])
    top20 = priorities.head(20).copy()
    executive_name_col = find_col(top20, ["Service Executive Name"])
    if len(top20):
        if executive_name_col:
            top20_executives = canonical_labels(top20[executive_name_col])
        else:
            top20_executives = pd.Series(["Unspecified"] * len(top20), index=top20.index)
        top20_exec_counts = top20_executives.value_counts()
        top20["Executive % of Top 20"] = top20_executives.map(top20_exec_counts).astype(float) * 100.0 / len(top20)
        top20_executive_summary = pd.DataFrame({"Executive": top20_exec_counts.index, "Top 20 Calls": top20_exec_counts.values})
        top20_executive_summary["Share of Top 20 (%)"] = top20_executive_summary["Top 20 Calls"] * 100.0 / len(top20)
        top20_executive_summary = top20_executive_summary.sort_values(["Top 20 Calls", "Executive"], ascending=[False, True], kind="stable").reset_index(drop=True)
    else:
        top20["Executive % of Top 20"] = pd.Series(dtype=float)
        top20_executive_summary = pd.DataFrame(columns=["Executive", "Top 20 Calls", "Share of Top 20 (%)"])
    comparisons, movement_counts = snapshot_comparison(previous, current, reports)

    csat_report = _latest_by_type(reports, "customer_satisfaction", analysis_date, selected_report_orders)
    reg_report = _latest_by_type(reports, "calls_registered", analysis_date, selected_report_orders)
    csat = csat_report["df"].copy() if csat_report else pd.DataFrame()
    if not csat.empty:
        csat = csat.loc[~excluded_executive_mask(csat)].copy()
    registered = reg_report["df"].copy() if reg_report else pd.DataFrame()

    # If Calls Registered spans multiple days, report only the selected analysis date when booking date exists.
    registered_for_day = registered.copy()
    reg_date_col = find_col(registered_for_day, ["Call Book Date"]) if not registered_for_day.empty else None
    registered_date_coverage = ""
    registered_date_covered = False
    if reg_report is not None:
        meta_start = reg_report["period_start"].date() if reg_report["period_start"] is not None else None
        meta_end = reg_report["period_end"].date() if reg_report["period_end"] is not None else None
        if meta_start and meta_end and meta_start <= analysis_date <= meta_end:
            registered_date_covered = True
    if reg_date_col:
        reg_dates = _to_dt(registered_for_day[reg_date_col])
        valid_dates = reg_dates.dropna()
        if not valid_dates.empty:
            min_date, max_date = valid_dates.min().date(), valid_dates.max().date()
            registered_date_coverage = f"Bookings {min_date:%d %b %Y}–{max_date:%d %b %Y}"
            if not registered_date_covered and not (reg_report and reg_report["period_start"] and reg_report["period_end"]):
                registered_date_covered = min_date <= analysis_date <= max_date
            mask = reg_dates.dt.date == analysis_date
            registered_for_day = registered_for_day.loc[mask.fillna(False)].copy() if registered_date_covered else registered_for_day.iloc[0:0].copy()
    elif not registered_date_covered:
        registered_for_day = registered_for_day.iloc[0:0].copy()

    csat_feedback_col = find_col(csat, ["FeedBack", "Feedback", "Feedback Score"]) if not csat.empty else None
    csat_summary = pd.DataFrame(columns=["Feedback", "Count", "Share %"])
    csat_metrics = {
        "total": 0, "source_rows": 0, "blank": 0,
        "happy": 0, "ok": 0, "not_happy": 0,
        "happy_pct": None, "not_happy_pct": None,
        "css_pct": None, "css_pct_rounded": None,
    }
    if csat_feedback_col:
        feedback = csat[csat_feedback_col].map(lambda v: clean_text(v).upper())
        # CSS denominator is actual nonblank feedback responses, not the number of happy responses.
        # Formula supplied by the user: (HAPPY - NOT HAPPY) / TOTAL FEEDBACK * 100.
        valid_feedback = feedback[feedback != ""]
        counts = valid_feedback.value_counts()
        total = int(len(valid_feedback))
        csat_summary = pd.DataFrame([
            {"Feedback": k, "Count": int(v), "Share %": round(100 * int(v) / total, 2) if total else 0}
            for k, v in counts.items()
        ])
        happy_count = int((valid_feedback == "HAPPY").sum())
        ok_count = int((valid_feedback == "OK").sum())
        not_happy_count = int((valid_feedback == "NOT HAPPY").sum())
        css_pct = (100 * (happy_count - not_happy_count) / total) if total else None
        csat_metrics = {
            "total": total,
            "source_rows": int(len(csat)),
            "blank": int((feedback == "").sum()),
            "happy": happy_count,
            "ok": ok_count,
            "not_happy": not_happy_count,
            "happy_pct": round(100 * happy_count / total, 2) if total else None,
            "not_happy_pct": round(100 * not_happy_count / total, 2) if total else None,
            "css_pct": round(css_pct, 2) if css_pct is not None else None,
            # Management image rounds CSS to the nearest whole percentage point.
            "css_pct_rounded": int(round(css_pct)) if css_pct is not None else None,
        }

    not_happy_detail = _not_happy_detail(csat)
    csat_metrics["not_happy_tickets"] = not_happy_detail["Ticket No"].tolist()

    # Compare the latest Customer Satisfaction snapshot with the previous available snapshot.
    # Shares show feedback mix; CSS itself uses (Happy - Not Happy) / total nonblank feedback × 100.
    csat_items = sorted(
        [r for r in reports if r["report_type"] == "customer_satisfaction"
         and _report_period_end_date(r) <= analysis_date],
        key=_report_sort_key,
    )
    csat_previous_report = None
    if csat_report is not None:
        prior_items = [r for r in csat_items if _is_before_report(r, csat_report)]
        if prior_items:
            csat_previous_report = max(prior_items, key=_report_sort_key)
    csat_comparison = pd.DataFrame(columns=["Feedback", "Previous Count", "Current Count", "Count Change", "Previous Share %", "Current Share %", "Share Change (pp)"])
    csat_movement = {"previous_rows": None, "current_rows": len(csat), "new_tickets": None, "missing_tickets": None, "happy_delta_pp": None, "not_happy_delta_pp": None, "css_delta_pp": None}
    if csat_previous_report is not None:
        prev_df = csat_previous_report["df"].copy()
        prev_fb_col = find_col(prev_df, ["FeedBack", "Feedback", "Feedback Score"])
        current_fb = csat[csat_feedback_col].map(lambda v: clean_text(v).upper()) if csat_feedback_col else pd.Series(dtype=str)
        prev_fb = prev_df[prev_fb_col].map(lambda v: clean_text(v).upper()) if prev_fb_col else pd.Series(dtype=str)
        prev_valid = prev_fb[prev_fb != ""]
        current_valid = current_fb[current_fb != ""]
        prev_total, curr_total = len(prev_valid), len(current_valid)
        prev_counts, curr_counts = prev_valid.value_counts(), current_valid.value_counts()
        feedback_labels = sorted(set(prev_counts.index.tolist()) | set(curr_counts.index.tolist()))
        comp_rows = []
        for label in feedback_labels:
            p_count, c_count = int(prev_counts.get(label, 0)), int(curr_counts.get(label, 0))
            p_share = round(100 * p_count / prev_total, 2) if prev_total else 0.0
            c_share = round(100 * c_count / curr_total, 2) if curr_total else 0.0
            comp_rows.append({"Feedback": label or "Blank", "Previous Count": p_count, "Current Count": c_count,
                              "Count Change": c_count - p_count, "Previous Share %": p_share,
                              "Current Share %": c_share, "Share Change (pp)": round(c_share - p_share, 2)})
        csat_comparison = pd.DataFrame(comp_rows).sort_values("Current Count", ascending=False).reset_index(drop=True) if comp_rows else pd.DataFrame(columns=["Feedback", "Previous Count", "Current Count", "Count Change", "Previous Share %", "Current Share %", "Share Change (pp)"])
        prev_ticket_col, curr_ticket_col = get_ticket_col(prev_df), get_ticket_col(csat)
        prev_ids = {clean_text(v) for v in prev_df[prev_ticket_col].tolist() if clean_text(v)} if prev_ticket_col else set()
        curr_ids = {clean_text(v) for v in csat[curr_ticket_col].tolist() if clean_text(v)} if curr_ticket_col else set()
        prev_happy_share = 100 * (prev_valid == "HAPPY").sum() / prev_total if prev_total else None
        curr_happy_share = 100 * (current_valid == "HAPPY").sum() / curr_total if curr_total else None
        prev_not_happy_share = 100 * (prev_valid == "NOT HAPPY").sum() / prev_total if prev_total else None
        curr_not_happy_share = 100 * (current_valid == "NOT HAPPY").sum() / curr_total if curr_total else None
        prev_css = 100 * (((prev_valid == "HAPPY").sum()) - ((prev_valid == "NOT HAPPY").sum())) / prev_total if prev_total else None
        curr_css = 100 * (((current_valid == "HAPPY").sum()) - ((current_valid == "NOT HAPPY").sum())) / curr_total if curr_total else None
        csat_movement = {
            "previous_rows": prev_total, "current_rows": curr_total,
            "new_tickets": len(curr_ids - prev_ids), "missing_tickets": len(prev_ids - curr_ids),
            "happy_delta_pp": round(round(curr_happy_share, 2) - round(prev_happy_share, 2), 2) if prev_happy_share is not None and curr_happy_share is not None else None,
            "not_happy_delta_pp": round(round(curr_not_happy_share, 2) - round(prev_not_happy_share, 2), 2) if prev_not_happy_share is not None and curr_not_happy_share is not None else None,
            "css_delta_pp": round(curr_css - prev_css, 2) if prev_css is not None and curr_css is not None else None,
        }

    def count_distinct(df: pd.DataFrame) -> int:
        c = get_ticket_col(df)
        return len({clean_text(v) for v in df[c].tolist() if clean_text(v)}) if c else len(df)

    reg_ticket_col = get_ticket_col(registered_for_day) if not registered_for_day.empty else None
    registered_count = count_distinct(registered_for_day) if registered_date_covered else None
    status_col = find_col(priorities, ["Status"])
    status_summary = priorities[status_col].map(lambda v: clean_text(v) or "Unspecified").value_counts().rename_axis("Status").reset_index(name="Unique Tickets") if status_col else pd.DataFrame(columns=["Status", "Unique Tickets"])
    call_type_col = find_col(priorities, ["Call Type"])
    call_type_summary = priorities[call_type_col].map(lambda v: clean_text(v) or "Unspecified").value_counts().rename_axis("Call Type").reset_index(name="Unique Tickets") if call_type_col else pd.DataFrame(columns=["Call Type", "Unique Tickets"])
    pendency_reason_summary, pendency_reason_metrics = _pendency_reason_outputs(priorities)
    franchise_summary = _franchise_summary_frame(priorities)
    executive_summary = _executive_summary_frame(priorities)
    age_summary = _age_summary_frame(priorities)
    escalated = int(priorities["Has Escalation"].astype(bool).sum())
    repeat_calls = int(priorities["Is Repeat Call"].astype(bool).sum())
    overdue_scheduled = int(priorities["Scheduled Overdue"].sum())
    older_7 = int((priorities["Days Old"] >= 7).sum())

    # Use closed timestamps only where the uploaded Calls Registered report actually contains them.
    closed_count = None
    closed_time_col = find_col(registered_for_day, ["CLOSED TIME", "Closed Time"]) if not registered_for_day.empty else None
    if registered_count is not None and closed_time_col:
        closed_ts = _to_dt(registered_for_day[closed_time_col])
        closed_ts = closed_ts.where(closed_ts.dt.year > 1900)
        closed_count = int((closed_ts.dt.date == analysis_date).sum())

    # Data-quality indicators use the final active queue, while ticketless source rows remain flagged.
    missing_exec_count = int(priorities["Missing Executive"].sum()) if "Missing Executive" in priorities else 0
    missing_tech_count = int(priorities["Missing Technician"].sum()) if "Missing Technician" in priorities else 0
    missing_schedule_count = int(priorities["Scheduled Date"].map(lambda v: not bool(clean_text(v))).sum()) if "Scheduled Date" in priorities else len(priorities)
    current_raw_ticket_col = get_ticket_col(current_type_rows)
    missing_ticket_count = int(current_type_rows[current_raw_ticket_col].map(lambda v: not bool(clean_text(v))).sum()) if current_raw_ticket_col else len(current_type_rows)
    source_row_duplicates = max(0, len(current_eligible_rows) - len(priorities))
    current_ticket_col_for_exclusions = get_ticket_col(current["df"])
    current_ticket_keys_for_exclusions = (current["df"][current_ticket_col_for_exclusions].map(clean_text)
                                          if current_ticket_col_for_exclusions else pd.Series("", index=current["df"].index))
    excluded_pending_rows = int((~current_ticket_keys_for_exclusions.isin(current_exclusion_stats["active_ticket_ids"])).sum())
    excluded_pending_tickets = int(current_exclusion_stats["excluded_tickets"])
    data_quality_metrics = {
        "missing_executive": missing_exec_count,
        "missing_technician": missing_tech_count,
        "missing_schedule": missing_schedule_count,
        "missing_ticket_number": missing_ticket_count,
        "rows_beyond_distinct_tickets": source_row_duplicates,
        "soft_closed_tickets_excluded": current_exclusion_stats["soft_closed_tickets"],
        "negative_response_tickets_excluded": current_exclusion_stats["negative_response_tickets"],
        "reallocation_tickets_excluded": current_exclusion_stats["reallocation_tickets"],
        "cancellation_request_tickets_excluded": current_exclusion_stats["cancellation_request_tickets"],
        "excluded_call_type_tickets": current_exclusion_stats["excluded_call_type_tickets"],
        "current_source_distinct_tickets": current_exclusion_stats["source_distinct_tickets"],
    }

    # Data-quality / provenance notes. Eligible counts mean active tickets after queue reconciliation.
    dq_rows = []
    for r in reports:
        if r["report_type"] == "pending_calls":
            source_df = r["df"]
            unique = count_distinct(source_df)
            active_grouped, active_rows, report_exclusions = active_pending_data(r, reports)
            all_ids = _group_ticket_ids(summarize_pending_rows(source_df))
            active_ids = report_exclusions["active_ticket_ids"]
            dq_rows.append({
                "File": r["filename"], "Report Type": r["report_type"], "Source Rows": len(source_df),
                "Distinct Tickets": unique, "Eligible Rows": len(active_rows),
                "Eligible Tickets": len(active_grouped),
                "Excluded Rows": max(0, len(source_df) - len(active_rows)),
                "Excluded Tickets": len(all_ids - active_ids),
                "Rows beyond distinct tickets": max(0, len(active_rows) - len(active_grouped)),
                "Period": r["metadata"], "Snapshot Used For": r["snapshot_dt"].strftime("%Y-%m-%d %H:%M"),
                "Timestamp Basis": r["snapshot_source"],
                "Note": (f"Active queue excludes {report_exclusions['excluded_call_type_tickets']} ticket(s) with {excluded_call_type_label()} call types; "
                         f"{report_exclusions['cancellation_request_tickets']} Cancellation Request verification ticket(s); and "
                         f"{report_exclusions['soft_closed_tickets']} soft-closed ticket(s). "
                         "Negative Response and Request for Re-Allocation statuses are retained."),
            })
        elif r["report_type"] == "soft_closure":
            dq_rows.append({
                "File": r["filename"], "Report Type": r["report_type"], "Source Rows": len(r["df"]),
                "Distinct Tickets": count_distinct(r["df"]), "Eligible Rows": len(r["df"]),
                "Eligible Tickets": count_distinct(r["df"]), "Excluded Rows": 0, "Excluded Tickets": 0,
                "Rows beyond distinct tickets": max(0, len(r["df"]) - count_distinct(r["df"])),
                "Period": r["metadata"], "Snapshot Used For": r["snapshot_dt"].strftime("%Y-%m-%d %H:%M"),
                "Timestamp Basis": r["snapshot_source"], "Note": "Used to remove tickets with soft-closure event timestamps at or before each Pending Call snapshot.",
            })
        else:
            dq_rows.append({
                "File": r["filename"], "Report Type": r["report_type"], "Source Rows": len(r["df"]),
                "Distinct Tickets": count_distinct(r["df"]), "Eligible Rows": len(r["df"]),
                "Eligible Tickets": count_distinct(r["df"]), "Excluded Rows": 0, "Excluded Tickets": 0,
                "Rows beyond distinct tickets": max(0, len(r["df"]) - count_distinct(r["df"])),
                "Period": r["metadata"], "Snapshot Used For": r["snapshot_dt"].strftime("%Y-%m-%d %H:%M"),
                "Timestamp Basis": r["snapshot_source"], "Note": "Source report classified from its column headers.",
            })
    dq_rows += [
        {"File": "Analysis rule", "Report Type": "Age-only ordering", "Source Rows": "", "Distinct Tickets": "", "Eligible Rows": "", "Eligible Tickets": "", "Excluded Rows": "", "Excluded Tickets": "", "Rows beyond distinct tickets": "", "Period": "Days Old descending; oldest first", "Snapshot Used For": "", "Timestamp Basis": "Days Old column; Call Book Date used only if Days Old is blank", "Note": "The only call-ordering key is age. Equal-age tickets retain source order."},
        {"File": "Analysis rule", "Report Type": "Active pending queue", "Source Rows": "", "Distinct Tickets": "", "Eligible Rows": "", "Eligible Tickets": "", "Excluded Rows": "", "Excluded Tickets": "", "Rows beyond distinct tickets": "", "Period": "Active calls only", "Snapshot Used For": "", "Timestamp Basis": "Soft Closure Date / ClosedDate compared with Pending Call snapshot time", "Note": f"Exclude {excluded_call_type_label()} call types; Cancellation Request verification pending reasons; and soft-closed tickets. Retain Negative Response and Request for Re-Allocation statuses. Counting unit: distinct Ticket No."},
        {"File": "Analysis rule", "Report Type": "Snapshot comparison", "Source Rows": "", "Distinct Tickets": "", "Eligible Rows": "", "Eligible Tickets": "", "Excluded Rows": "", "Excluded Tickets": "", "Rows beyond distinct tickets": "", "Period": "New / continuing / no longer present / status changed / age increased", "Snapshot Used For": "", "Timestamp Basis": "Ticket-number matching on the active queue for each snapshot", "Note": "A ticket absent from a later Pending Call export is not automatically labelled closed."},
    ]

    return {
        "analysis_date": analysis_date,
        "selected_report_orders": dict(selected_report_orders),
        "reports": reports,
        "pending_reports": pending_reports,
        "current_pending_report": current,
        "previous_pending_report": previous,
        "current_pending_rows": len(current_eligible_rows),
        "current_unique_tickets": len(priorities),
        "current_source_distinct_tickets": current_exclusion_stats["source_distinct_tickets"],
        "soft_closed_tickets_excluded": current_exclusion_stats["soft_closed_tickets"],
        "negative_response_tickets_excluded": current_exclusion_stats["negative_response_tickets"],
        "reallocation_tickets_excluded": current_exclusion_stats["reallocation_tickets"],
        "cancellation_request_tickets_excluded": current_exclusion_stats["cancellation_request_tickets"],
        "excluded_call_type_tickets": current_exclusion_stats["excluded_call_type_tickets"],
        "prior_unique_tickets": len(active_pending_data(previous, reports)[0]) if previous else None,
        "excluded_pending_rows": excluded_pending_rows,
        "excluded_pending_tickets": excluded_pending_tickets,
        "priorities": priorities,
        "top20": top20,
        "top20_executive_summary": top20_executive_summary,
        "comparison": comparisons,
        "movement_counts": movement_counts,
        "csat_report": csat_report,
        "csat": csat,
        "not_happy_detail": not_happy_detail,
        "csat_summary": csat_summary,
        "csat_metrics": csat_metrics,
        "csat_previous_report": csat_previous_report,
        "csat_comparison": csat_comparison,
        "csat_movement": csat_movement,
        "registered_report": reg_report,
        "registered": registered,
        "registered_for_day": registered_for_day,
        "registered_count": registered_count,
        "registered_date_coverage": registered_date_coverage,
        "closed_count": closed_count,
        "status_summary": status_summary,
        "call_type_summary": call_type_summary,
        "pendency_reason_summary": pendency_reason_summary,
        "pendency_reason_metrics": pendency_reason_metrics,
        "franchise_summary": franchise_summary,
        "executive_summary": executive_summary,
        "age_summary": age_summary,
        "age_pivot_executive": age_pivot(priorities, ["Service Executive Name"], "Executive"),
        "age_pivot_franchise": age_pivot(priorities, ["Franchise Name"], "Franchise"),
        "age_pivot_branch": age_pivot(priorities, [], "Branch"),
        "escalated": escalated,
        "repeat_calls": repeat_calls,
        "overdue_scheduled": overdue_scheduled,
        "older_7": older_7,
        "data_quality_metrics": data_quality_metrics,
        "data_quality": pd.DataFrame(dq_rows),
    }


def _filter_to_scope(df: pd.DataFrame, scope_mode: str, selection: str) -> Tuple[pd.DataFrame, bool]:
    """Filter a source frame to a selected franchise or service executive.

    Returns (filtered_frame, key_supported). If the source does not have the matching
    column, returns an empty frame so branch-wide values are never mislabelled as scoped.
    """
    if scope_mode == "branch":
        # Callers treat source frames as read-only; avoid deep-copying thousands of
        # CSAT rows on every view render. A branch-scoped priorities frame is copied
        # by scope_analysis before it is modified.
        return df, True
    aliases = ( ["Franchise Name", "FrName", "Franchise"] if scope_mode == "franchise"
                else ["Service Executive Name", "Branch Exe Name", "Branch Executive Name", "Executive Name"] )
    col = find_col(df, aliases)
    if col is None:
        return df.iloc[0:0].copy(), False
    target = norm(selection)
    return df.loc[df[col].map(norm) == target].copy(), True


def _feedback_outputs(df: pd.DataFrame) -> Tuple[pd.DataFrame, Dict[str, Any]]:
    feedback_col = find_col(df, ["FeedBack", "Feedback", "Feedback Score"]) if not df.empty else None
    summary = pd.DataFrame(columns=["Feedback", "Count", "Share %"])
    metrics = {"total": 0, "source_rows": len(df), "blank": 0, "happy": 0, "ok": 0,
               "not_happy": 0, "happy_pct": None, "not_happy_pct": None,
               "css_pct": None, "css_pct_rounded": None}
    metrics["not_happy_tickets"] = _not_happy_detail(df)["Ticket No"].tolist()
    if feedback_col is None:
        return summary, metrics
    feedback = df[feedback_col].map(lambda v: clean_text(v).upper())
    valid = feedback[feedback != ""]
    total = len(valid)
    counts = valid.value_counts()
    summary = pd.DataFrame([
        {"Feedback": label, "Count": int(count), "Share %": round(100 * int(count) / total, 2) if total else 0}
        for label, count in counts.items()
    ])
    happy = int((valid == "HAPPY").sum())
    ok = int((valid == "OK").sum())
    not_happy = int((valid == "NOT HAPPY").sum())
    css = 100 * (happy - not_happy) / total if total else None
    metrics = {
        "total": total, "source_rows": len(df), "blank": int((feedback == "").sum()),
        "happy": happy, "ok": ok, "not_happy": not_happy,
        "happy_pct": round(100 * happy / total, 2) if total else None,
        "not_happy_pct": round(100 * not_happy / total, 2) if total else None,
        "css_pct": round(css, 2) if css is not None else None,
        "css_pct_rounded": int(round(css)) if css is not None else None,
        "not_happy_tickets": metrics["not_happy_tickets"],
    }
    return summary, metrics


def _simple_counts(df: pd.DataFrame, source_col_aliases: Sequence[str], output_col: str) -> pd.DataFrame:
    col = find_col(df, source_col_aliases) if not df.empty else None
    if col is None:
        return pd.DataFrame(columns=[output_col, "Unique Tickets"])
    vals = df[col].map(lambda v: clean_text(v) or "Unspecified")
    return vals.value_counts().rename_axis(output_col).reset_index(name="Unique Tickets")


def _is_soft_closure_source(report: Dict[str, Any]) -> bool:
    """Identify a Soft Closure export by report type, embedded title, filename or row signature.

    Some CRM downloads are renamed to generic filenames, and date-range metadata alone
    does not identify the report. This fallback inspects the original workbook title and
    the actual status values so the SA graph can still use the correct source.
    """
    if report.get("report_type") == "soft_closure":
        return True
    hint = norm(" ".join([clean_text(report.get("filename", "")), clean_text(report.get("metadata", "")), clean_text(report.get("report_title", ""))]))
    if "softclosure" in hint or ("soft" in hint and "closure" in hint):
        return True
    df = report.get("df", pd.DataFrame())
    if df is None or df.empty:
        return False
    status_col = find_col(df, ["Status", "Call Status"])
    event_col = find_col(df, ["Soft Closure Date", "Soft Closed Date", "SoftClosureDate", "Closure Date"])
    ticket_col = get_ticket_col(df)
    technician_col = find_col(df, ["Technician Name", "Service Ambassador", "Service Ambassador Name", "Technician"])
    if not (status_col and event_col and ticket_col and technician_col):
        return False
    statuses = df[status_col].map(norm)
    # This specific source status is strong evidence; don't classify a general call
    # register as Soft Closure merely because it includes a Soft Closure Date column.
    return bool(statuses.map(lambda value: "softclosure" in value).any())


def _soft_closure_candidates_for_date(
    reports: List[Dict[str, Any]], analysis_date: date, selected_report_order: Optional[int] = None
) -> List[Dict[str, Any]]:
    """Return closure reports with event evidence for the selected date, even if their
    declared report period is inconsistent with the dated rows. Candidates with actual
    closure events on the date are preferred over metadata-only candidates.
    """
    candidates = []
    for report in reports or []:
        if not _is_soft_closure_source(report):
            continue
        df = report.get("df", pd.DataFrame())
        event_col = find_col(df, ["Soft Closure Date", "Soft Closed Date", "SoftClosureDate", "Closure Date"]) if not df.empty else None
        closed_col = find_col(df, ["ClosedDate", "Closed Date", "Closed Time", "Closed Timestamp"]) if not df.empty else None
        event_ts = (_valid_datetime_series(df[event_col]) if event_col else
                    pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]"))
        if closed_col:
            event_ts = event_ts.fillna(_valid_datetime_series(df[closed_col]))
        status_col = find_col(df, ["Status", "Call Status"]) if not df.empty else None
        if status_col:
            statuses = df[status_col].map(norm)
            is_completed = statuses.map(lambda v: ("resolved" in v) or ("closed" in v) or ("completed" in v))
            event_on_date = bool((is_completed & event_ts.dt.date.eq(analysis_date)).any())
        else:
            event_on_date = False
        start, end = report.get("period_start"), report.get("period_end")
        metadata_covers = bool(start is not None and end is not None and start.date() <= analysis_date <= end.date())
        if event_on_date or metadata_covers:
            candidates.append((report, event_on_date))
    if not candidates:
        return []
    # Prefer candidates with actual closed/completed rows on the selected day. If a
    # specific report order was confirmed, honor it only when it has those date rows
    # or its declared period covers the date.
    if selected_report_order is not None:
        selected = [r for r, has_event in candidates if int(r.get("upload_order", -1)) == int(selected_report_order)]
        if selected:
            selected_has_event = [r for r, has_event in candidates if int(r.get("upload_order", -1)) == int(selected_report_order) and has_event]
            if selected_has_event:
                return selected_has_event
            return selected
    event_candidates = [r for r, has_event in candidates if has_event]
    pool = event_candidates or [r for r, _ in candidates]
    return sorted(pool, key=_report_sort_key)


def _completion_timestamp_series(df: pd.DataFrame) -> Tuple[pd.Series, pd.Series]:
    """Return (completion timestamps, completed-status mask) for supported exports.

    Calls Registered exports contain Technician Name, Status, Soft Closure Date and
    CLOSED TIME. A separate Soft Closure export may contain the same event fields.
    Prefer Soft Closure Date for resolved/soft-closed tickets, and CLOSED TIME for
    Closed/Completed tickets, with the other field as a fallback. 1900 placeholders
    are removed by _valid_datetime_series.
    """
    status_col = find_col(df, ["Status", "Call Status"]) if df is not None and not df.empty else None
    if not status_col:
        return (pd.Series(pd.NaT, index=df.index if df is not None else [], dtype="datetime64[ns]"),
                pd.Series(False, index=df.index if df is not None else [], dtype=bool))
    status = df[status_col].map(norm)
    soft_col = find_col(df, ["Soft Closure Date", "Soft Closed Date", "SoftClosureDate", "Closure Date"])
    closed_col = find_col(df, ["CLOSED TIME", "Closed Time", "ClosedDate", "Closed Date", "Closed Timestamp"])
    soft_ts = (_valid_datetime_series(df[soft_col]) if soft_col else
               pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]"))
    closed_ts = (_valid_datetime_series(df[closed_col]) if closed_col else
                 pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]"))
    is_soft = status.map(lambda value: "resolved" in value or "softclosure" in value)
    event_ts = closed_ts.copy()
    soft_status_idx = is_soft[is_soft].index
    other_status_idx = is_soft[~is_soft].index
    if len(soft_status_idx):
        event_ts.loc[soft_status_idx] = soft_ts.loc[soft_status_idx].fillna(closed_ts.loc[soft_status_idx])
    if len(other_status_idx):
        event_ts.loc[other_status_idx] = closed_ts.loc[other_status_idx].fillna(soft_ts.loc[other_status_idx])
    completed_mask = status.map(lambda value: ("resolved" in value) or ("closed" in value) or ("completed" in value))
    return event_ts, completed_mask


_DCR_CACHE: Dict[Any, Any] = {}


def _daily_completed_rows(df: pd.DataFrame, analysis_date: date) -> pd.DataFrame:
    """Memoised: the same report/date is asked for several times per scope change, parse it once."""
    if df is None or df.empty:
        return pd.DataFrame()
    key = (id(df), len(df), analysis_date)
    hit = _DCR_CACHE.get(key)
    if hit is None:
        if len(_DCR_CACHE) > 8:
            _DCR_CACHE.pop(next(iter(_DCR_CACHE)))
        _DCR_CACHE[key] = hit = (_daily_completed_rows_impl(df, analysis_date), df)   # keep df alive: ids stay unique
    return hit[0].copy()


def _daily_completed_rows_impl(df: pd.DataFrame, analysis_date: date) -> pd.DataFrame:
    """Distinct-source rows eligible for daily completion counting on analysis_date."""
    if df is None or df.empty:
        return pd.DataFrame()
    ticket_col = get_ticket_col(df)
    if not ticket_col:
        return pd.DataFrame()
    event_ts, completed_mask = _completion_timestamp_series(df)
    day_mask = event_ts.dt.date.eq(analysis_date)
    out = df.loc[completed_mask & day_mask].copy()
    if out.empty:
        return out
    call_type_col = find_col(out, ["Call Type", "CallType"])
    if call_type_col:
        # Closures leave out Courtesy Visit and Mandatory Calls (not Dealer Defective).
        drop = out[call_type_col].map(lambda v: norm(v) in SOFT_EXCLUDE_MARKERS)
        out = out.loc[~drop].copy()
    if out.empty:
        return out
    # Preserve the timestamp calculated against the source rows after filtering.
    out["__completion_timestamp"] = event_ts.loc[out.index]
    out["__ticket_key"] = out[ticket_col].map(clean_text)
    out = out.loc[out["__ticket_key"].ne("")].copy()
    return out


def _productivity_source_for_date(
    reports: List[Dict[str, Any]], analysis_date: date,
    selected_soft_order: Optional[int] = None,
    selected_calls_order: Optional[int] = None,
) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
    """Choose a dated completion source, preferring Soft Closure then Calls Registered.

    The three-file upload workflow does not include a separate Soft Closure workbook.
    Calls Registered has the required Technician Name, Status, Soft Closure Date and
    CLOSED TIME columns, so it is used as a fallback when it contains dated completion
    rows. This source may not include calls booked before its report period; the note
    returned with the chart makes that coverage limitation explicit.
    """
    for report_type, selected_order in (("soft_closure", selected_soft_order), ("calls_registered", selected_calls_order)):
        candidates = []
        for report in reports or []:
            if report.get("report_type") != report_type:
                continue
            frame = report.get("df", pd.DataFrame())
            if not frame.empty and not _daily_completed_rows(frame, analysis_date).empty:
                candidates.append(report)
        if not candidates:
            continue
        if selected_order is not None:
            matched = [r for r in candidates if int(r.get("upload_order", -1)) == int(selected_order)]
            if matched:
                return matched[0], report_type
        return max(candidates, key=_report_sort_key), report_type
    return None, None


def _service_ambassador_productivity(
    reports: List[Dict[str, Any]], franchise_name: str, analysis_date: date,
    selected_report_order: Optional[int] = None,
    selected_calls_report_order: Optional[int] = None,
) -> Tuple[pd.DataFrame, str]:
    """Daily distinct completed calls per technician for a single franchise."""
    empty = pd.DataFrame(columns=["Service Ambassador", "Calls Done", "Share (%)"])
    report, source_type = _productivity_source_for_date(
        reports, analysis_date, selected_report_order, selected_calls_report_order
    )
    if report is None:
        if any(r.get("report_type") in {"soft_closure", "calls_registered"} for r in reports or []):
            return empty, f"No completed rows with a valid timestamp were found for {analysis_date:%d %b %Y}."
        return empty, "Upload the Soft Closure report (with Technician Name, Status and Soft Closure Date) to calculate daily SA productivity."
    df = report.get("df", pd.DataFrame())          # read-only (see above)
    franchise_col = find_col(df, ["Franchise Name", "FrName", "Franchise"])
    tech_col = find_col(df, ["Technician Name", "Service Ambassador", "Service Ambassador Name", "Technician"])
    if not franchise_col or not tech_col:
        return empty, "The completion report needs franchise and technician columns for daily productivity."
    completed_rows = _daily_completed_rows(df, analysis_date)
    if completed_rows.empty:
        return empty, f"No completed tickets with valid timestamps were found for {analysis_date:%d %b %Y}."
    completed_rows = completed_rows.loc[completed_rows[franchise_col].map(norm) == norm(franchise_name)].copy()
    if completed_rows.empty:
        return empty, "No completed rows for this franchise were found in the selected source report."
    completed_rows["__technician"] = completed_rows[tech_col].map(lambda value: clean_text(value) or "Unspecified SA")
    completed_rows = completed_rows.sort_values("__completion_timestamp", kind="stable").drop_duplicates("__ticket_key", keep="last")
    summary = completed_rows.groupby("__technician", dropna=False).agg(**{"Calls Done": ("__ticket_key", "nunique")}).reset_index()
    summary = summary.rename(columns={"__technician": "Service Ambassador"})
    total = int(summary["Calls Done"].sum())
    summary["Share (%)"] = (summary["Calls Done"] * 100.0 / total).round(1) if total else 0.0
    summary = summary.sort_values(["Calls Done", "Service Ambassador"], ascending=[False, True], kind="stable").reset_index(drop=True)
    source_label = "Soft Closure report" if source_type == "soft_closure" else "Calls Registered report"
    return summary, f"Distinct completed tickets on {analysis_date:%d %b %Y} · source: {source_label}"


def _service_ambassador_target_hierarchy(
    reports: List[Dict[str, Any]],
    analysis_date: date,
    pending_roster: pd.DataFrame,
    scope_mode: str = "branch",
    selection: str = "",
    selected_report_order: Optional[int] = None,
    selected_calls_report_order: Optional[int] = None,
    daily_target: int = 6,
) -> Tuple[pd.DataFrame, str]:
    """Daily SA productivity grouped Executive -> Franchise -> SA.

    Uses a dated Soft Closure report when available; otherwise derives completions from
    Calls Registered rows by using Technician Name, Status, Soft Closure Date and CLOSED
    TIME. Only distinct tickets with a valid completion timestamp on analysis_date count.
    The Calls Registered fallback is limited to tickets present in that registration
    report's period, so older-booked calls closed on the day may not be represented.
    """
    columns = [
        "Executive", "Franchise", "Service Ambassador", "Calls Done", "Daily Target",
        "Target Achievement (%)", "Calls Short of Target", "Franchise Calls Done",
        "Franchise SA Count", "Franchise Target Achievement (%)", "Executive Calls Done",
        "Executive SA Count", "Executive Target Achievement (%)",
    ]
    empty = pd.DataFrame(columns=columns)
    mode = (scope_mode or "branch").strip().lower()
    report, source_type = _productivity_source_for_date(
        reports, analysis_date, selected_report_order, selected_calls_report_order
    )
    if report is None:
        if any(r.get("report_type") in {"soft_closure", "calls_registered"} for r in reports or []):
            return empty, f"No completed rows with a valid closure timestamp were found for {analysis_date:%d %b %Y}."
        return empty, "Upload the Soft Closure report (with Technician Name, Status and Soft Closure Date) for the selected date."
    source = report.get("df", pd.DataFrame())      # read-only: same object keeps the parsed-date cache valid
    if source.empty:
        return empty, "The selected completion report contains no rows."

    ticket_col = get_ticket_col(source)
    franchise_col = find_col(source, ["Franchise Name", "FrName", "Franchise"])
    executive_col = find_col(source, ["Branch Exe Name", "Service Executive Name", "Branch Executive Name", "Executive Name"])
    technician_col = find_col(source, ["Technician Name", "Service Ambassador", "Service Ambassador Name", "Technician"])
    if not ticket_col or not franchise_col or not technician_col:
        return empty, "The completion report needs ticket, franchise and technician columns for daily productivity."

    completion_rows = _daily_completed_rows(source, analysis_date)
    if completion_rows.empty:
        return empty, f"No resolved/closed tickets with valid completion timestamps were found on {analysis_date:%d %b %Y}."

    def row_in_scope(frame: pd.DataFrame) -> pd.DataFrame:
        out = frame
        if mode == "franchise":
            col = find_col(out, ["Franchise Name", "FrName", "Franchise"])
            if col is None:
                return out.iloc[0:0].copy()
            out = out.loc[out[col].map(norm) == norm(selection)]
        elif mode == "executive":
            col = find_col(out, ["Branch Exe Name", "Service Executive Name", "Branch Executive Name", "Executive Name"])
            if col is None:
                return out.iloc[0:0].copy()
            out = out.loc[out[col].map(norm) == norm(selection)]
        return out

    completion_rows = row_in_scope(completion_rows).copy()
    if completion_rows.empty:
        return empty, f"No completed tickets matched this {mode} selection on {analysis_date:%d %b %Y}."
    completion_rows["__executive"] = completion_rows[executive_col].map(lambda v: clean_text(v) or "Unspecified executive") if executive_col else "Unspecified executive"
    completion_rows["__franchise"] = completion_rows[franchise_col].map(lambda v: clean_text(v) or "Unspecified franchise")
    completion_rows["__sa"] = completion_rows[technician_col].map(lambda v: clean_text(v) or "Unspecified SA")
    completion_rows = completion_rows.sort_values("__completion_timestamp", kind="stable").drop_duplicates("__ticket_key", keep="last")

    # Productivity roster is derived from SAs with a recorded completion on this date.
    # Zero-completion/absence cannot be inferred without a separate daily SA roster.
    grouped = completion_rows.groupby(["__executive", "__franchise", "__sa"], dropna=False).agg(
        **{"Calls Done": ("__ticket_key", "nunique")}
    ).reset_index().rename(columns={
        "__executive": "Executive", "__franchise": "Franchise", "__sa": "Service Ambassador"
    })
    result = grouped.copy()
    result["Daily Target"] = int(daily_target)
    result["Target Achievement (%)"] = (result["Calls Done"] * 100.0 / daily_target).round(1)
    result["Calls Short of Target"] = (daily_target - result["Calls Done"]).clip(lower=0).astype(int)

    fr_roll = result.groupby(["Executive", "Franchise"], dropna=False).agg(
        **{"Franchise Calls Done": ("Calls Done", "sum"), "Franchise SA Count": ("Service Ambassador", "nunique")}
    ).reset_index()
    fr_roll["Franchise Target Achievement (%)"] = (
        fr_roll["Franchise Calls Done"] / (fr_roll["Franchise SA Count"] * daily_target).replace(0, pd.NA) * 100
    ).fillna(0).round(1)
    ex_roll = result.groupby("Executive", dropna=False).agg(
        **{"Executive Calls Done": ("Calls Done", "sum"), "Executive SA Count": ("Service Ambassador", "nunique")}
    ).reset_index()
    ex_roll["Executive Target Achievement (%)"] = (
        ex_roll["Executive Calls Done"] / (ex_roll["Executive SA Count"] * daily_target).replace(0, pd.NA) * 100
    ).fillna(0).round(1)
    result = result.merge(fr_roll, on=["Executive", "Franchise"], how="left").merge(ex_roll, on="Executive", how="left")
    result = result[columns].sort_values(
        ["Executive", "Franchise", "Calls Done", "Service Ambassador"],
        ascending=[True, True, False, True], kind="stable"
    ).reset_index(drop=True)

    if source_type == "calls_registered":
        note = (f"Distinct tickets with a resolved/closed status and valid completion timestamp on {analysis_date:%d %b %Y}, counted from the Calls Registered export. "
                "This reflects calls present in that report's registration period; older-booked calls closed that day may be absent. "
                "Only SAs with a recorded completion are shown; zero-completion SAs require a daily roster.")
    else:
        note = (f"Daily distinct completed tickets on {analysis_date:%d %b %Y}, counted from the Soft Closure report. "
                "Only SAs with a recorded completion are shown; zero-completion SAs require a daily roster.")
    return result, note


def scope_analysis(analysis: Dict[str, Any], scope_mode: str = "branch", selection: str = "") -> Dict[str, Any]:
    """Return a view-specific analysis while preserving age-only ordering.

    scope_mode is one of branch, franchise, executive. Scoped CSAT and registered-call
    figures are calculated only when those source reports contain a matching scope field.
    """
    mode = (scope_mode or "branch").strip().lower()
    if mode not in {"branch", "franchise", "executive"}:
        mode = "branch"
    if mode != "branch" and not clean_text(selection):
        raise ValueError("Choose a franchise or service executive for this view.")

    scoped = dict(analysis)
    scoped["scope_mode"] = mode
    scoped["scope_selection"] = clean_text(selection)
    scoped["scope_label"] = (
        "Ahmedabad Branch" if mode == "branch" else
        f"Franchise: {clean_text(selection)}" if mode == "franchise" else
        f"Service Executive: {clean_text(selection)}"
    )

    all_priorities = analysis["priorities"].copy()
    priorities, _ = _filter_to_scope(all_priorities, mode, selection)
    # Age is the only sort key in every view. Stable sorting keeps source order for ties.
    priorities["Days Old"] = pd.to_numeric(priorities.get("Days Old", pd.Series(index=priorities.index, dtype=float)), errors="coerce").fillna(0).astype(int)
    priorities = priorities.sort_values("Days Old", ascending=False, kind="stable").reset_index(drop=True)
    if "Order" in priorities.columns:
        priorities["Order"] = range(1, len(priorities) + 1)
    scoped["priorities"] = priorities
    scoped["top20"] = priorities.head(20).copy()

    # Calculate descriptive mixes strictly from the scoped queue/Top 20.
    top20 = scoped["top20"].copy()
    exec_col = find_col(top20, ["Service Executive Name"])
    franchise_col = find_col(top20, ["Franchise Name"])
    status_col = find_col(top20, ["Status"])
    if len(top20):
        if exec_col:
            exec_vals = canonical_labels(top20[exec_col])
            counts = exec_vals.value_counts()
            top20["Executive % of Top 20"] = exec_vals.map(counts).astype(float) * 100 / len(top20)
            ex_summary = pd.DataFrame({"Executive": counts.index, "Top 20 Calls": counts.values})
            ex_summary["Share of Top 20 (%)"] = ex_summary["Top 20 Calls"] * 100 / len(top20)
        else:
            top20["Executive % of Top 20"] = 100.0
            ex_summary = pd.DataFrame({"Executive": ["Unspecified"], "Top 20 Calls": [len(top20)], "Share of Top 20 (%)": [100.0]})
        if franchise_col:
            fr_vals = canonical_labels(top20[franchise_col])
            counts_fr = fr_vals.value_counts()
            top20["Franchise % of Top 20"] = fr_vals.map(counts_fr).astype(float) * 100 / len(top20)
            fr_top_summary = pd.DataFrame({"Franchise": counts_fr.index, "Top 20 Calls": counts_fr.values})
            fr_top_summary["Share of Top 20 (%)"] = fr_top_summary["Top 20 Calls"] * 100 / len(top20)
        else:
            top20["Franchise % of Top 20"] = 100.0
            fr_top_summary = pd.DataFrame({"Franchise": ["Unspecified"], "Top 20 Calls": [len(top20)], "Share of Top 20 (%)": [100.0]})
        if status_col:
            st_vals = top20[status_col].map(lambda v: clean_text(v) or "Unspecified")
            counts_st = st_vals.value_counts()
            st_top_summary = pd.DataFrame({"Status": counts_st.index, "Top 20 Calls": counts_st.values})
            st_top_summary["Share of Top 20 (%)"] = st_top_summary["Top 20 Calls"] * 100 / len(top20)
        else:
            st_top_summary = pd.DataFrame(columns=["Status", "Top 20 Calls", "Share of Top 20 (%)"])
        ex_summary = ex_summary.sort_values(["Top 20 Calls", "Executive"], ascending=[False, True], kind="stable").reset_index(drop=True)
        fr_top_summary = fr_top_summary.sort_values(["Top 20 Calls", "Franchise"], ascending=[False, True], kind="stable").reset_index(drop=True)
        st_top_summary = st_top_summary.sort_values("Top 20 Calls", ascending=False, kind="stable").reset_index(drop=True)
        scoped["top20"] = top20
    else:
        scoped["top20_executive_summary"] = pd.DataFrame(columns=["Executive", "Top 20 Calls", "Share of Top 20 (%)"])
        ex_summary = scoped["top20_executive_summary"]
        fr_top_summary = pd.DataFrame(columns=["Franchise", "Top 20 Calls", "Share of Top 20 (%)"])
        st_top_summary = pd.DataFrame(columns=["Status", "Top 20 Calls", "Share of Top 20 (%)"])
    scoped["top20_executive_summary"] = ex_summary
    scoped["top20_franchise_summary"] = fr_top_summary
    scoped["top20_status_summary"] = st_top_summary

    # Reconcile source-row counts and exclusions for the selected scope without
    # re-running the expensive full-ticket consolidation on every dropdown rerun.
    # The branch analysis already contains the active, one-row-per-ticket queue.
    current = analysis["current_pending_report"]
    all_reports = analysis.get("reports", [])
    current_source_df = current.get("df", pd.DataFrame())
    current_source_scoped, scope_col_supported = _filter_to_scope(current_source_df, mode, selection)
    ticket_col = get_ticket_col(current_source_scoped)
    raw_scope_ids = (
        {clean_text(v) for v in current_source_scoped[ticket_col].tolist() if clean_text(v)}
        if ticket_col else set()
    )
    call_type_exclusion_mask_scoped = excluded_pending_call_type_mask(current_source_scoped)
    call_type_excluded_ids_scoped = _ticket_ids_for_mask(current_source_scoped, call_type_exclusion_mask_scoped)
    filtered_source_scoped = current_source_scoped.loc[~call_type_exclusion_mask_scoped].copy()
    cancellation_reason_mask_scoped = excluded_pending_reason_mask(filtered_source_scoped)
    cancellation_request_ids_scoped = _ticket_ids_for_mask(filtered_source_scoped, cancellation_reason_mask_scoped)
    candidate_scope_ids = raw_scope_ids - call_type_excluded_ids_scoped - cancellation_request_ids_scoped
    scoped["current_source_distinct_tickets"] = len(raw_scope_ids)
    active_ids = set(priorities["Ticket No"].map(clean_text)) if "Ticket No" in priorities.columns else set()

    # Count source rows belonging to currently active tickets; reuse the branch queue.
    if ticket_col:
        scoped_ticket_keys = filtered_source_scoped[ticket_col].map(clean_text)
        active_rows_scoped = filtered_source_scoped.loc[scoped_ticket_keys.isin(active_ids)].copy()
    else:
        active_rows_scoped = filtered_source_scoped.iloc[0:0].copy()
    scoped["current_pending_rows"] = len(active_rows_scoped)
    scoped["current_unique_tickets"] = len(priorities)

    # Reconcile all whole-ticket exclusions within the selected franchise/executive.
    status_masks = excluded_pending_status_masks(filtered_source_scoped)
    negative_ids = _ticket_ids_for_mask(filtered_source_scoped, status_masks["negative_response"]) & candidate_scope_ids
    reallocation_ids = _ticket_ids_for_mask(filtered_source_scoped, status_masks["reallocation"]) & candidate_scope_ids
    snapshot_dt = pd.Timestamp(current.get("snapshot_dt"))
    soft_source_ids = soft_closure_ticket_ids_as_of(all_reports, snapshot_dt) & candidate_scope_ids
    soft_ids = soft_source_ids - active_ids
    negative_only = (negative_ids - active_ids) - soft_ids
    reallocation_only = (reallocation_ids - active_ids) - soft_ids - negative_ids
    scoped["excluded_call_type_tickets"] = len(call_type_excluded_ids_scoped)
    scoped["soft_closed_tickets_excluded"] = len(soft_ids)
    scoped["negative_response_tickets_excluded"] = len(negative_only)
    scoped["reallocation_tickets_excluded"] = len(reallocation_only)
    scoped["cancellation_request_tickets_excluded"] = len(cancellation_request_ids_scoped)
    scoped["excluded_pending_tickets"] = len(raw_scope_ids - active_ids)
    scoped["excluded_pending_rows"] = (int((~current_source_scoped[ticket_col].map(clean_text).isin(active_ids)).sum())
                                        if ticket_col else len(current_source_scoped))
    scoped["prior_unique_tickets"] = None

    # Scope comparison movement: count new/continuing from the current scope and missing from the previous scope.
    comp = analysis.get("comparison", pd.DataFrame()).copy()
    if mode != "branch" and not comp.empty:
        if mode == "franchise":
            prev_key, cur_key = "Previous Franchise", "Current Franchise"
        else:
            prev_key, cur_key = "Previous Executive", "Current Executive"
        if prev_key in comp.columns and cur_key in comp.columns:
            prev_match = comp[prev_key].map(norm) == norm(selection)
            cur_match = comp[cur_key].map(norm) == norm(selection)
            movement_col = find_col(comp, ["Movement"])
            movement_text = comp[movement_col].map(clean_text) if movement_col else pd.Series("", index=comp.index)
            new_mask = movement_text.str.startswith("Newly present") & cur_match
            missing_mask = movement_text.str.startswith("No longer present") & prev_match
            common_scope = prev_match & cur_match
            continuing_mask = common_scope & movement_text.str.startswith(("Present",))
            changed_mask = common_scope & movement_text.str.contains("status changed", case=False)
            age_mask = common_scope & movement_text.str.contains("age increased", case=False)
            scoped["movement_counts"] = {"new": int(new_mask.sum()), "continuing": int(continuing_mask.sum()),
                                         "missing": int(missing_mask.sum()), "status_changed": int(changed_mask.sum()),
                                         "age_increased": int(age_mask.sum())}
            scoped["comparison"] = comp.loc[new_mask | missing_mask | common_scope].copy().reset_index(drop=True)
        else:
            scoped["movement_counts"] = {"new": 0, "continuing": 0, "missing": 0, "status_changed": 0, "age_increased": 0}
            scoped["comparison"] = pd.DataFrame()
    else:
        scoped["movement_counts"] = analysis["movement_counts"]
        scoped["comparison"] = comp

    # Scoped status, call type, age-band and franchise/executive/technician summaries.
    scoped["status_summary"] = _simple_counts(priorities, ["Status"], "Status")
    scoped["call_type_summary"] = _simple_counts(priorities, ["Call Type"], "Call Type")
    scoped["pendency_reason_summary"], scoped["pendency_reason_metrics"] = _pendency_reason_outputs(priorities)
    scoped["age_summary"] = _age_summary_frame(priorities)
    scoped["older_7"] = int((priorities["Days Old"] >= 7).sum())
    scoped["escalated"] = int(priorities.get("Has Escalation", pd.Series(False, index=priorities.index)).astype(bool).sum())
    scoped["repeat_calls"] = int(priorities.get("Is Repeat Call", pd.Series(False, index=priorities.index)).astype(bool).sum())
    scoped["overdue_scheduled"] = int(priorities.get("Scheduled Overdue", pd.Series(False, index=priorities.index)).astype(bool).sum())

    scoped["franchise_summary"] = _franchise_summary_frame(priorities)
    scoped["executive_summary"] = _executive_summary_frame(priorities)
    scoped["age_pivot_executive"] = age_pivot(priorities, ["Service Executive Name"], "Executive")
    scoped["age_pivot_franchise"] = age_pivot(priorities, ["Franchise Name"], "Franchise")
    scoped["age_pivot_branch"] = age_pivot(priorities, [], "Branch")

    tech_col = find_col(priorities, ["Technician Name"])
    if tech_col:
        tech = priorities.copy()
        tech["Technician"] = tech[tech_col].map(lambda v: clean_text(v) or "Unspecified")
        scoped["technician_summary"] = tech.groupby("Technician", dropna=False).agg(
            **{"Pending Tickets": ("Ticket No", "count"), "Aged >2 Days": ("Days Old", lambda x: int((x > 2).sum())),
               "Aged 7+ Days": ("Days Old", lambda x: int((x >= 7).sum()))}
        ).reset_index().sort_values(["Pending Tickets", "Aged 7+ Days"], ascending=False, kind="stable").reset_index(drop=True)
    else:
        scoped["technician_summary"] = pd.DataFrame(columns=["Technician", "Pending Tickets", "Aged >2 Days", "Aged 7+ Days"])

    # Daily Service Ambassador output is scoped consistently in all three views.
    # It uses exact completion dates and the six-call daily mandate.
    # SA productivity is a daily figure for TODAY's date (the machine's current date), not the report's end date.
    sa_today = date.today()
    scoped["sa_analysis_date"] = sa_today
    productivity_hierarchy, productivity_hierarchy_note = _service_ambassador_target_hierarchy(
        analysis.get("reports", []), sa_today, priorities,
        scope_mode=mode, selection=clean_text(selection),
        selected_report_order=analysis.get("selected_report_orders", {}).get("soft_closure"),
        selected_calls_report_order=analysis.get("selected_report_orders", {}).get("calls_registered"),
        daily_target=6,
    )
    scoped["sa_productivity_hierarchy"] = productivity_hierarchy
    scoped["sa_productivity_hierarchy_note"] = productivity_hierarchy_note

    if mode == "franchise":
        productivity, productivity_note = _service_ambassador_productivity(
            analysis.get("reports", []), clean_text(selection), sa_today,
            selected_report_order=analysis.get("selected_report_orders", {}).get("soft_closure"),
            selected_calls_report_order=analysis.get("selected_report_orders", {}).get("calls_registered"),
        )
        scoped["service_ambassador_productivity"] = productivity
        scoped["service_ambassador_productivity_note"] = productivity_note
    else:
        scoped["service_ambassador_productivity"] = pd.DataFrame(
            columns=["Service Ambassador", "Calls Done", "Share (%)"]
        )
        scoped["service_ambassador_productivity_note"] = ""

    # Missing identifiers are counted on the retained call-type source rows.
    missing_ticket_col = get_ticket_col(filtered_source_scoped)
    missing_ticket_count = int(filtered_source_scoped[missing_ticket_col].map(lambda x: not bool(clean_text(x))).sum()) if missing_ticket_col else len(filtered_source_scoped)
    if "Scheduled Date" in priorities:
        _sd = priorities["Scheduled Date"]
        _parsed = _valid_datetime_series(_sd)                   # one vectorised parse instead of one per row
        missing_schedule = int((_sd.map(clean_text).eq("") | _parsed.isna()).sum())
    else:
        missing_schedule = len(priorities)
    scoped["data_quality_metrics"] = {
        "missing_executive": int(priorities.get("Missing Executive", pd.Series(False, index=priorities.index)).astype(bool).sum()),
        "missing_technician": int(priorities.get("Missing Technician", pd.Series(False, index=priorities.index)).astype(bool).sum()),
        "missing_schedule": missing_schedule,
        "missing_ticket_number": missing_ticket_count,
        "rows_beyond_distinct_tickets": max(0, len(active_rows_scoped) - len(priorities)),
        "soft_closed_tickets_excluded": len(soft_ids),
        "negative_response_tickets_excluded": len(negative_only),
        "reallocation_tickets_excluded": len(reallocation_only),
        "cancellation_request_tickets_excluded": len(cancellation_request_ids_scoped),
        "excluded_call_type_tickets": len(call_type_excluded_ids_scoped),
        "current_source_distinct_tickets": len(raw_scope_ids),
    }

    # Scope the satisfaction and registered-call datasets only when their own report has the required field.
    csat_report = analysis.get("csat_report")
    csat_source = csat_report.get("df", pd.DataFrame()) if csat_report else pd.DataFrame()
    csat_filtered, csat_key_supported = _filter_to_scope(csat_source, mode, selection)
    if mode != "branch" and not csat_key_supported:
        csat_filtered = csat_source.iloc[0:0].copy()
    scoped["csat"] = csat_filtered
    scoped["csat_summary"], scoped["csat_metrics"] = _feedback_outputs(csat_filtered)
    scoped["not_happy_detail"] = _not_happy_detail(csat_filtered)
    scoped["csat_scope_supported"] = csat_key_supported
    previous_csat_report = analysis.get("csat_previous_report")
    previous_csat_df = previous_csat_report.get("df", pd.DataFrame()) if previous_csat_report else pd.DataFrame()
    previous_csat_filtered, prev_csat_supported = _filter_to_scope(previous_csat_df, mode, selection)
    prev_sum, prev_metrics = _feedback_outputs(previous_csat_filtered)
    css_delta = None
    if prev_metrics.get("css_pct") is not None and scoped["csat_metrics"].get("css_pct") is not None:
        css_delta = round(scoped["csat_metrics"]["css_pct"] - prev_metrics["css_pct"], 2)
    scoped["csat_movement"] = dict(analysis.get("csat_movement", {}))
    scoped["csat_movement"]["css_delta_pp"] = css_delta
    scoped["csat_movement"]["previous_rows"] = prev_metrics.get("total") if previous_csat_report else None
    scoped["csat_movement"]["current_rows"] = scoped["csat_metrics"].get("total", 0)

    # Scope Calls Registered figures too, when a matching column is available.
    reg = analysis.get("registered", pd.DataFrame()).copy()
    reg_day = analysis.get("registered_for_day", pd.DataFrame()).copy()
    reg_scoped, reg_supported = _filter_to_scope(reg, mode, selection)
    reg_day_scoped, reg_day_supported = _filter_to_scope(reg_day, mode, selection)
    if mode != "branch" and (not reg_supported or not reg_day_supported):
        scoped["registered_count"] = None
        scoped["registered_for_day"] = reg_day.iloc[0:0].copy()
    else:
        scoped["registered_for_day"] = reg_day_scoped
        col_reg = get_ticket_col(reg_day_scoped)
        scoped["registered_count"] = len({clean_text(x) for x in reg_day_scoped[col_reg] if clean_text(x)}) if col_reg and analysis.get("registered_count") is not None else analysis.get("registered_count")
    scoped["registered"] = reg_scoped

    # Add scope metadata for reporting and group-update snapshots.
    scoped["scope_summary"] = {
        "mode": mode,
        "selection": clean_text(selection),
        "active_tickets": len(priorities),
        "aged_over_2": int((priorities["Days Old"] > 2).sum()),
        "aged_7_plus": int((priorities["Days Old"] >= 7).sum()),
        "oldest_days": int(priorities["Days Old"].max()) if not priorities.empty else None,
        "status_counts": scoped["status_summary"].to_dict("records"),
        "csat_scoped": bool(csat_key_supported or mode == "branch"),
    }
    return scoped


def _date_label(value: Any) -> str:
    try:
        return pd.Timestamp(value).strftime("%d %b %Y")
    except Exception:
        return clean_text(value)


def _snapshot_status(analysis: Dict[str, Any]) -> str:
    snap = analysis["current_pending_report"]["snapshot_dt"]
    # Conservative label: a late snapshot can be called an EOD snapshot, but never assume it is complete.
    if snap.date() == analysis["analysis_date"] and snap.hour >= 18:
        return "LATE-DAY SNAPSHOT · confirm all source reports are final"
    return "INTRADAY SNAPSHOT · not a confirmed end-of-day closeout"


def make_priority_png(analysis: Dict[str, Any]) -> bytes:
    """Render the 20 oldest tickets with a scope-appropriate descriptive chart."""
    import matplotlib.pyplot as plt
    import numpy as np
    import textwrap

    mode = analysis.get("scope_mode", "branch")
    selection = clean_text(analysis.get("scope_selection", ""))
    data = analysis["top20"].copy().head(20)
    snap = analysis["current_pending_report"]["snapshot_dt"]
    fig = plt.figure(figsize=(21, 11.2), dpi=DRAW_DPI, facecolor="#FFFFFF")

    if mode == "franchise":
        title = f"Pending calls — {selection}: 20 oldest tickets"
        context = f"Franchise view: {selection}"
    elif mode == "executive":
        title = f"Pending calls — {selection}: 20 oldest tickets"
        context = f"Executive view: all franchises assigned to {selection}"
    else:
        title = "Pending calls — 20 oldest tickets"
        context = "Ahmedabad Service Branch"
    fig.text(0.018, 0.962, title, fontsize=20, color="#303236", va="top")
    fig.text(0.018, 0.925,
             f"{context}  |  As of {snap.strftime('%d %b %Y, %I:%M %p')}  |  Ordered by call age, oldest first",
             fontsize=10, color="#5B6570", va="top")
    fig.text(0.982, 0.962, f"{analysis['current_unique_tickets']:,} ACTIVE PENDING TICKETS",
             fontsize=11, weight="bold", ha="right", va="top", color="#303030")

    ax = fig.add_axes([0.012, 0.305, 0.976, 0.555])
    ax.axis("off")
    col_def = [
        ("Order", "No.", 0.035),
        ("Ticket No", "Ticket No.", 0.085),
        ("Days Old", "Days Old", 0.055),
        ("Customer Name", "Customer", 0.125),
        ("Franchise Name", "Franchise", 0.130),
        ("Service Executive Name", "Service Executive", 0.130),
        ("Technician Name", "Technician", 0.110),
        ("Call Type", "Call Type", 0.105),
        ("Status", "Status", 0.100),
    ]
    if mode == "branch":
        col_def.append(("Executive % of Top 20", "Exec. % of Top 20", 0.080))
    elif mode == "executive":
        col_def.append(("Franchise % of Top 20", "Franchise % of Top 20", 0.080))
    # The scope is already obvious from the view, so its own column is not repeated on every row.
    if mode == "executive":
        col_def = [c for c in col_def if c[0] != "Service Executive Name"]
    elif mode == "franchise":
        col_def = [c for c in col_def if c[0] != "Franchise Name"]
    present = [(src, label, width) for src, label, width in col_def if src in data.columns]
    total = sum(c[2] for c in present) or 1
    col_widths = [c[2] / total for c in present]

    rows = []
    for _, row in data.iterrows():
        vals = []
        for src, _, _ in present:
            value = clean_text(row.get(src, ""))
            if src in {"Executive % of Top 20", "Franchise % of Top 20"} and value:
                try:
                    value = f"{float(value):.1f}%"
                except (TypeError, ValueError):
                    pass
            vals.append(value)
        rows.append(vals)
    # wrap long text inside its cell instead of cutting it off
    wrapped, line_counts = [], []
    for vals in rows:
        out_vals, n_lines = [], 1
        for (src, _, _), value, w_frac in zip(present, vals, col_widths):
            chars = max(6, int(w_frac * 20.5 / 0.074))
            if src in {"Order", "Days Old", "Ticket No", "Executive % of Top 20", "Franchise % of Top 20"}:
                out_vals.append(value)
                continue
            value = textwrap.fill(value, width=chars, break_long_words=True)
            n_lines = max(n_lines, value.count("\n") + 1)
            out_vals.append(value)
        wrapped.append(out_vals)
        line_counts.append(n_lines)
    rows = wrapped

    table = ax.table(
        cellText=rows,
        colLabels=[label for _, label, _ in present],
        cellLoc="left", colLoc="center", loc="center",
        colWidths=col_widths, bbox=[0.0, 0.0, 1.0, 1.0],
    )
    table.auto_set_font_size(False)
    table.set_fontsize(8.2)
    centered = {"Order", "Days Old", "Executive % of Top 20", "Franchise % of Top 20"}
    for (r, c), cell in table.get_celld().items():
        cell.set_edgecolor("#D0D4D8")
        cell.set_linewidth(0.55)
        if r == 0:
            cell.set_facecolor("#EEEEEE")
            cell.get_text().set_color("#202326")
            cell.get_text().set_weight("bold")
            cell.get_text().set_fontsize(8.1)
            cell.set_height(0.045)
            cell.get_text().set_ha("center")
        else:
            cell.set_facecolor("#FFFFFF")
            cell.get_text().set_color("#202326")
            cell.set_height(0.034 * (1 + 0.62 * (line_counts[r - 1] - 1)))
            if present[c][0] in centered:
                cell.get_text().set_ha("center")
            if present[c][0] == "Order":
                cell.get_text().set_weight("bold")

    # The lower chart changes by view; it is descriptive only and never affects ordering.
    if mode == "franchise":
        chart = analysis.get("top20_status_summary", pd.DataFrame()).copy()
        category_col = "Status"
        chart_title = "Top 20 calls by status — franchise update"
    elif mode == "executive":
        chart = analysis.get("top20_franchise_summary", pd.DataFrame()).copy()
        category_col = "Franchise"
        if len(chart) <= 1:
            chart = analysis.get("top20_status_summary", pd.DataFrame()).copy()
            category_col = "Status"
            chart_title = "Top 20 calls by status — executive update"
        else:
            chart_title = "Top 20 calls across your franchises"
    else:
        chart = analysis.get("top20_executive_summary", pd.DataFrame()).copy()
        category_col = "Executive"
        chart_title = "Top 20 calls by service executive"

    if not chart.empty and category_col in chart.columns and "Top 20 Calls" in chart.columns:
        chart["Top 20 Calls"] = pd.to_numeric(chart["Top 20 Calls"], errors="coerce").fillna(0)
        chart["Share of Top 20 (%)"] = pd.to_numeric(chart.get("Share of Top 20 (%)", 0), errors="coerce").fillna(0)
        chart[category_col] = chart[category_col].map(lambda v: clean_text(v) or "Unspecified")
        chart = chart.sort_values("Top 20 Calls", ascending=False, kind="stable").copy()
        if len(chart) > 6:
            main = chart.head(5).copy()
            rest = chart.iloc[5:]
            main = pd.concat([main, pd.DataFrame([{
                category_col: "Other", "Top 20 Calls": int(rest["Top 20 Calls"].sum()),
                "Share of Top 20 (%)": float(rest["Share of Top 20 (%)"].sum()),
            }])], ignore_index=True)
            chart = main
        labels = [textwrap.fill(v, width=29, break_long_words=False) for v in chart[category_col].astype(str)]
        y = np.arange(len(chart))
        counts = chart["Top 20 Calls"].to_numpy(dtype=float)
        shares = chart["Share of Top 20 (%)"].to_numpy(dtype=float)
        chart_ax = fig.add_axes([0.19, 0.075, 0.735, 0.155])
        chart_ax.barh(y, counts, color="#3A78A5", height=0.58)
        chart_ax.set_yticks(y)
        chart_ax.set_yticklabels(labels, fontsize=7.8, color="#263746")
        chart_ax.invert_yaxis()
        chart_ax.set_title(chart_title, loc="left", fontsize=10.5, color="#18344D", fontweight="bold", pad=5)
        chart_ax.tick_params(axis="x", labelsize=7.5, colors="#435365", length=0, pad=3)
        chart_ax.tick_params(axis="y", length=0, pad=7)
        chart_ax.xaxis.grid(True, color="#E3E8ED", linewidth=0.65)
        chart_ax.set_axisbelow(True)
        for spine in chart_ax.spines.values():
            spine.set_visible(False)
        xmax = max(float(counts.max()), 1.0)
        chart_ax.set_xlim(0, xmax * 1.42)
        chart_ax.set_xlabel("Number of calls in Top 20", fontsize=7.5, color="#435365", labelpad=2)
        for yy, count, share in zip(y, counts, shares):
            chart_ax.text(count + xmax * 0.025, yy, f"{int(count)} calls  ·  {share:.1f}%",
                          va="center", ha="left", fontsize=7.6, color="#263746", weight="bold")
    else:
        fig.text(0.018, 0.15, "No chartable calls in this view.", fontsize=9, color="#435365")

    note = "Sorted only by Days Old, highest to lowest. No weighted score or escalation-based ranking is used."
    fig.text(0.018, 0.025, note, fontsize=8.7, color="#4F5963", va="bottom")
    buf = io.BytesIO()
    fig.savefig(buf, format="png", bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    return buf.getvalue()


def make_management_png(analysis: Dict[str, Any]) -> bytes:
    """Create a cleaner one-page management report with honest pendency-reason coverage."""
    import matplotlib.pyplot as plt
    import numpy as np
    import textwrap

    navy = "#18344D"
    teal = "#0E8F96"
    amber = "#B7791F"
    red = "#C0392B"
    green = "#1E8E5A"
    blue = "#3A78A5"
    ink = "#1F2D3A"
    muted = "#5B6B7A"
    grid = "#E3E8ED"
    page = "#F4F6F9"
    mode = analysis.get("scope_mode", "branch")
    selection = clean_text(analysis.get("scope_selection", ""))

    # 12.8 x 9.2 in at the same 260 dpi (was 16 x 10.5): every label is 25% larger relative to the page and
    # there are about 28% fewer pixels to draw and encode.
    fig = plt.figure(figsize=(12.8, 9.2), dpi=260, facecolor=page)
    if mode == "franchise":
        heading = "SERVICE OPERATIONS | FRANCHISE DAILY UPDATE"
        scope_subtitle = f"Franchise: {selection}"
    elif mode == "executive":
        heading = "SERVICE OPERATIONS | EXECUTIVE DAILY BRIEF"
        scope_subtitle = f"Service Executive: {selection} · Assigned franchise queues"
    else:
        heading = "SERVICE OPERATIONS | DAILY MANAGEMENT BRIEF"
        scope_subtitle = "Ahmedabad Branch"

    snap = analysis["current_pending_report"]["snapshot_dt"]
    fig.text(0.04, 0.963, heading, fontsize=18.5, weight="bold", color=navy, va="top")
    fig.text(0.04, 0.923,
             f"{scope_subtitle}  ·  {_date_label(analysis['analysis_date'])}  ·  {_snapshot_status(analysis)}",
             fontsize=9.2, color=muted, va="top")
    fig.text(0.96, 0.963, f"AS OF {snap.strftime('%d %b %Y  %I:%M %p')}",
             fontsize=9.1, weight="bold", color=teal, ha="right", va="top")

    current = int(analysis["current_unique_tickets"])
    css_rounded = analysis.get("csat_metrics", {}).get("css_pct_rounded")
    aged_over_2 = int(analysis.get("scope_summary", {}).get(
        "aged_over_2", (analysis.get("priorities", pd.DataFrame()).get("Days Old", pd.Series(dtype=float)) > 2).sum()
    ))
    older_7 = int(analysis.get("older_7", 0))
    reasons_meta = analysis.get("pendency_reason_metrics", {})
    reason_cov = float(reasons_meta.get("coverage_pct", 0.0) or 0.0)
    kpis = [
        ("ACTIVE PENDING", f"{current:,}", navy),
        ("AGED >2 DAYS", f"{aged_over_2:,}", amber),
        ("AGED 7+ DAYS", f"{older_7:,}", red),
        ("CSS", f"{css_rounded}%" if css_rounded is not None else "—", green),
    ]
    card_xs = [0.04, 0.275, 0.51, 0.745]
    for x, (label, value, value_color) in zip(card_xs, kpis):
        fig.patches.append(plt.Rectangle((x, 0.825), 0.215, 0.073, transform=fig.transFigure,
                                         facecolor="#FFFFFF", edgecolor="#D0D4D8", linewidth=0.9, zorder=-10))
        fig.text(x + 0.012, 0.872, label, fontsize=8.0, color=muted, weight="bold", va="center")
        fig.text(x + 0.012, 0.842, value, fontsize=17, color=value_color, weight="bold", va="center")

    def style_axis(ax, title, title_size=10.3):
        ax.set_facecolor("#FFFFFF")
        ax.set_title(title, loc="left", color=navy, fontsize=title_size, fontweight="bold", pad=7)
        ax.tick_params(axis="both", labelsize=7.7, colors=ink, length=0, pad=3)
        ax.grid(axis="x", color=grid, linewidth=0.65)
        ax.set_axisbelow(True)
        for spine in ax.spines.values():
            spine.set_visible(False)

    def empty_axis(ax, title, note="No matching data available for this view."):
        ax.clear()
        ax.set_facecolor("#FFFFFF")
        ax.axis("off")
        ax.set_title(title, loc="left", color=navy, fontsize=10.3, fontweight="bold", pad=7)
        ax.text(0.02, 0.50, note, color=muted, fontsize=8.8, transform=ax.transAxes, va="center")

    def fit_labels(ax, texts, fontsize, max_lines=2):
        """Wrap y-axis labels to the room left of the axes inside their panel (pixel-measured), so a long
        franchise/SA name wraps instead of spilling out of the panel. Shrinks the font a little, then
        trims with an ellipsis, if it still needs more than max_lines."""
        x0 = ax.get_position().x0
        panel_left = 0.04 if x0 < 0.5 else 0.515
        room_px = max(40.0, (x0 - panel_left - 0.010) * fig.get_figwidth() * fig.dpi - 6)
        rend = fig.canvas.get_renderer()
        for size in (fontsize, fontsize - 0.5, fontsize - 1.0, fontsize - 1.5):
            out = [_wrap_cell(ax, rend, t, room_px, fontsize=size) for t in texts]
            if all(len(x) <= max_lines for x in out):
                break
        res = []
        for lines in out:
            if len(lines) > max_lines:
                lines = lines[:max_lines]
                lines[-1] = lines[-1].rstrip()[:-1] + "…"
            res.append("\n".join(lines))
        return res, size

    def draw_hbar(ax, frame, label_col, value_col, title, share_col=None, max_rows=5, label_wrap=23):
        df = frame.copy() if frame is not None else pd.DataFrame()
        if df.empty or label_col not in df.columns or value_col not in df.columns:
            empty_axis(ax, title)
            return
        df[value_col] = pd.to_numeric(df[value_col], errors="coerce").fillna(0)
        df = df.loc[df[value_col] > 0].sort_values(value_col, ascending=False, kind="stable").head(max_rows).copy()
        if df.empty:
            empty_axis(ax, title, "No records to display.")
            return
        df[label_col] = df[label_col].map(lambda x: clean_text(x) or "Unspecified")
        labels, lab_size = fit_labels(ax, df[label_col].astype(str).tolist(), 7.3, max_lines=3)
        vals = df[value_col].to_numpy(dtype=float)
        y = np.arange(len(df))
        ax.barh(y, vals, color=blue, height=0.57)
        ax.set_yticks(y)
        ax.set_yticklabels(labels, fontsize=lab_size, color=ink)
        ax.invert_yaxis()
        style_axis(ax, title)
        ax.tick_params(axis="y", labelsize=lab_size, colors=ink, pad=4)
        xmax = max(float(vals.max()), 1.0)
        ax.set_xlim(0, xmax * 1.48)
        if share_col and share_col in df.columns:
            shares = pd.to_numeric(df[share_col], errors="coerce").fillna(0).to_numpy(dtype=float)
        else:
            total = float(pd.to_numeric(frame[value_col], errors="coerce").fillna(0).sum()) or 1.0
            shares = vals * 100.0 / total
        for yy, val, share in zip(y, vals, shares):
            ax.text(val + xmax * 0.025, yy, f"{int(val):,}  ·  {share:.1f}%", va="center", ha="left",
                    fontsize=7.3, color=ink, weight="bold")

    # Four evenly spaced panels: age, recorded reasons, view-specific operations, SA target attainment.
    # Feedback mix is removed; OK and Not Happy counts are shown compactly in the footer.
    panels = [(0.04, 0.515, 0.445, 0.265), (0.515, 0.515, 0.445, 0.265),
              (0.04, 0.275, 0.445, 0.220), (0.515, 0.275, 0.445, 0.220)]
    for x, y, w, h in panels:
        fig.patches.append(plt.Rectangle((x, y), w, h, transform=fig.transFigure,
                                         facecolor="#FFFFFF", edgecolor="#D0D4D8", linewidth=0.9, zorder=-10))

    # Panel 1 — ageing.
    ax_age = fig.add_axes([0.105, 0.545, 0.345, 0.19])
    age = analysis.get("age_summary", pd.DataFrame()).copy()
    if not age.empty and {"Age Bucket", "Unique Tickets"}.issubset(age.columns):
        age["Unique Tickets"] = pd.to_numeric(age["Unique Tickets"], errors="coerce").fillna(0)
        labels = age["Age Bucket"].astype(str).tolist()
        vals = age["Unique Tickets"].to_numpy(dtype=float)
        yy = np.arange(len(age))
        palette = ["#9AB0C0", "#7C9DB5", "#4C8DB5", "#1FA3A8", "#D9962A", "#D8505A"]
        ax_age.barh(yy, vals, color=palette[:len(vals)], height=0.61)
        ax_age.set_yticks(yy)
        ax_age.set_yticklabels(labels, fontsize=7.6, color=ink)
        ax_age.invert_yaxis()
        style_axis(ax_age, "Pending backlog by age")
        xmax = max(float(vals.max()) if len(vals) else 0, 1.0)
        ax_age.set_xlim(0, xmax * 1.18)
        for yv, val in zip(yy, vals):
            ax_age.text(val + xmax * 0.018, yv, f"{int(val):,}", va="center", ha="left", fontsize=7.6, color=ink, weight="bold")
    else:
        empty_axis(ax_age, "Pending backlog by age", "No pending calls in this view.")

    # Panel 2 — recorded reasons only. Percentages use reason-recorded tickets as denominator.
    ax_reason = fig.add_axes([0.605, 0.55, 0.315, 0.185])
    reason_frame = analysis.get("pendency_reason_summary", pd.DataFrame()).copy()
    reason_meta = analysis.get("pendency_reason_metrics", {})
    reason_total = int(reason_meta.get("recorded_reason_tickets", 0) or 0)
    reason_all = int(reason_meta.get("total_tickets", current) or 0)
    reason_missing = int(reason_meta.get("unrecorded_reason_tickets", max(0, reason_all - reason_total)) or 0)
    coverage = float(reason_meta.get("coverage_pct", 0.0) or 0.0)
    if not reason_frame.empty and {"Reason", "Tickets"}.issubset(reason_frame.columns) and reason_total > 0:
        reason_frame["Tickets"] = pd.to_numeric(reason_frame["Tickets"], errors="coerce").fillna(0)
        reason_frame = reason_frame.loc[reason_frame["Tickets"] > 0].sort_values("Tickets", ascending=False, kind="stable")
        if len(reason_frame) > 5:
            top = reason_frame.head(4).copy()
            other = reason_frame.iloc[4:]
            other_count = int(other["Tickets"].sum())
            other_pct = round(100.0 * other_count / reason_total, 1)
            top = pd.concat([top, pd.DataFrame([{"Reason": "Other recorded reasons", "Tickets": other_count,
                                                   "Share of Recorded Reasons (%)": other_pct}])], ignore_index=True)
            reason_frame = top
        if "Share of Recorded Reasons (%)" not in reason_frame.columns:
            reason_frame["Share of Recorded Reasons (%)"] = reason_frame["Tickets"] * 100.0 / reason_total
        reason_frame["Share of Recorded Reasons (%)"] = pd.to_numeric(
            reason_frame["Share of Recorded Reasons (%)"], errors="coerce").fillna(0)
        reason_frame = reason_frame.sort_values("Share of Recorded Reasons (%)", ascending=False, kind="stable")
        reason_labels = [textwrap.fill(clean_text(v) or "Unspecified", width=23, break_long_words=False)
                         for v in reason_frame["Reason"].astype(str)]
        reason_shares = reason_frame["Share of Recorded Reasons (%)"].to_numpy(dtype=float)
        reason_counts = reason_frame["Tickets"].to_numpy(dtype=int)
        y_reason = np.arange(len(reason_frame))
        ax_reason.barh(y_reason, reason_shares, color=blue, height=0.57)
        ax_reason.set_yticks(y_reason)
        ax_reason.set_yticklabels(reason_labels, fontsize=7.2, color=ink)
        ax_reason.invert_yaxis()
        style_axis(ax_reason, "Reason for pendency · share of recorded reasons", title_size=9.7)
        ax_reason.tick_params(axis="y", labelsize=7.2, colors=ink, pad=3)
        max_share = max(float(reason_shares.max()) if len(reason_shares) else 0, 1.0)
        axis_limit = min(100.0, max_share * 1.65)
        ax_reason.set_xlim(0, axis_limit)
        ax_reason.set_xlabel("Share of recorded reasons (%)", fontsize=6.8, color=muted, labelpad=1)
        for yv, share, count in zip(y_reason, reason_shares, reason_counts):
            label = f"{share:.1f}%  ·  {count} ticket(s)"
            if share >= axis_limit * 0.78:
                ax_reason.text(share - max_share * 0.025, yv, label, va="center", ha="right",
                               fontsize=6.8, color="#FFFFFF", weight="bold")
            else:
                ax_reason.text(share + max_share * 0.025, yv, label, va="center", ha="left",
                               fontsize=7.0, color=ink, weight="bold")
        ax_reason.text(0.0, -0.19,
                       f"Reason recorded: {reason_total:,}/{reason_all:,} tickets ({coverage:.1f}%) · Not recorded: {reason_missing:,}",
                       transform=ax_reason.transAxes, fontsize=6.8, color=muted, va="top", clip_on=False)
    else:
        empty_axis(ax_reason, "Reason for pendency", "No nonblank Pending Reason values in the selected queue.")
        ax_reason.text(0.02, -0.11,
                       f"Reason recorded: {reason_total:,}/{reason_all:,} tickets ({coverage:.1f}%) · Not recorded: {reason_missing:,}",
                       transform=ax_reason.transAxes, fontsize=7.1, color=muted, va="top", clip_on=False)

    # Panel 3 — context appropriate to the selected view. The branch executive chart remains on the Top 20 image.
    ax_ops = fig.add_axes([0.105, 0.305, 0.345, 0.155])
    if mode == "franchise":
        # The separate SA target chart (panel 4) shows completed calls vs the 6/day mandate.
        # Use this panel for complementary open workload, avoiding two near-identical productivity charts.
        technician_frame = analysis.get("technician_summary", pd.DataFrame()).copy()
        draw_hbar(ax_ops, technician_frame, "Technician", "Pending Tickets",
                  "Open pending workload by technician", max_rows=5, label_wrap=23)
    elif mode == "executive":
        fr_frame = analysis.get("franchise_summary", pd.DataFrame()).copy()
        if len(fr_frame) > 1:
            draw_hbar(ax_ops, fr_frame, "Franchise", "Pending Tickets", "Pending workload by franchise", max_rows=5)
        else:
            status_frame = analysis.get("status_summary", pd.DataFrame()).copy()
            draw_hbar(ax_ops, status_frame, "Status", "Unique Tickets", "Your pending calls by status", max_rows=5)
    else:
        fr_frame = analysis.get("franchise_summary", pd.DataFrame()).copy()
        if not fr_frame.empty and "Aged >2 Days" in fr_frame.columns:
            fr_frame["Aged >2 Days"] = pd.to_numeric(fr_frame["Aged >2 Days"], errors="coerce").fillna(0)
            fr_frame = fr_frame.loc[fr_frame["Aged >2 Days"] > 0]
        draw_hbar(ax_ops, fr_frame, "Franchise", "Aged >2 Days", "Franchises with calls aged >2 days", max_rows=5, label_wrap=22)

    # Panel 4 — Executive view: open workload by technician (SA productivity moved to the Franchise tab);
    # other views keep the daily SA target chart.
    if mode == "executive":
        ax_sa = fig.add_axes([0.605, 0.305, 0.315, 0.155])
        draw_hbar(ax_sa, analysis.get("technician_summary", pd.DataFrame()).copy(), "Technician", "Pending Tickets",
                  "Open pending workload by technician", max_rows=5, label_wrap=23)
    else:
        # Panel 4 — daily SA productivity against the six-call mandate.
        # Keep individual labels readable. In a single Executive/Franchise scope, show SA names
        # only and place the parent hierarchy in a subtitle; in a multi-team branch view, attach
        # parent names only when needed to distinguish repeated SA names.
        ax_sa = fig.add_axes([0.625, 0.312, 0.300, 0.145])
        sa_frame = analysis.get("sa_productivity_hierarchy", pd.DataFrame()).copy()
        sa_note = clean_text(analysis.get("sa_productivity_hierarchy_note", ""))
        if not sa_frame.empty and {"Executive", "Franchise", "Service Ambassador", "Calls Done"}.issubset(sa_frame.columns):
            sa_frame["Calls Done"] = pd.to_numeric(sa_frame["Calls Done"], errors="coerce").fillna(0).astype(int)
            all_sa_frame = sa_frame.copy()
            sa_frame = sa_frame.sort_values(
                ["Calls Done", "Executive", "Franchise", "Service Ambassador"],
                ascending=[False, True, True, True], kind="stable"
            ).head(6).copy()
            exec_values = all_sa_frame["Executive"].map(lambda v: clean_text(v) or "Unspecified executive").drop_duplicates().tolist()
            franchise_values = all_sa_frame["Franchise"].map(lambda v: clean_text(v) or "Unspecified franchise").drop_duplicates().tolist()
            simple_single_group = len(exec_values) == 1 and len(franchise_values) == 1
            sa_name_counts = all_sa_frame["Service Ambassador"].map(lambda v: norm(v)).value_counts()
            labels = []
            for _, row in sa_frame.iterrows():
                sa = clean_text(row.get("Service Ambassador", "")) or "Unspecified SA"
                ex = clean_text(row.get("Executive", "")) or "Unspecified executive"
                fr = clean_text(row.get("Franchise", "")) or "Unspecified franchise"
                if simple_single_group or sa_name_counts.get(norm(sa), 0) == 1:
                    labels.append(sa)
                else:
                    labels.append(f"{sa} · {fr} · {ex}")
            labels, sa_lab_size = fit_labels(ax_sa, labels, 7.0, max_lines=3)
            values = sa_frame["Calls Done"].to_numpy(dtype=float)
            y_sa = np.arange(len(sa_frame))
            ax_sa.barh(y_sa, values, color=blue, height=0.58)
            ax_sa.set_yticks(y_sa)
            ax_sa.set_yticklabels(labels, fontsize=sa_lab_size, color=ink)
            ax_sa.invert_yaxis()
            style_axis(ax_sa, "SA completed calls · 6/day target (top 6)", title_size=9.3)
            ax_sa.tick_params(axis="y", labelsize=sa_lab_size, colors=ink, pad=3)
            xmax = max(6.0, float(values.max()) if len(values) else 6.0)
            ax_sa.set_xlim(0, xmax * 1.48)
            ax_sa.axvline(6, color=red, linestyle="--", linewidth=1.0, alpha=0.8)
            for yy, value, (_, row) in zip(y_sa, values, sa_frame.iterrows()):
                pct = float(row.get("Target Achievement (%)", 0) or 0)
                ax_sa.text(value + max(xmax * 0.025, 0.08), yy, f"{int(value)}/6 · {pct:.0f}%",
                           va="center", ha="left", fontsize=7.0, color=ink, weight="bold")
            if simple_single_group:
                hierarchy_label = f"{exec_values[0]}  →  {franchise_values[0]}"
            else:
                hierarchy_label = "Grouped by executive → franchise → SA"
            if "Calls Registered export" in sa_note:
                source_note = "Source: Calls Registered; older-booked closures may be absent."
            else:
                source_note = "Source: dated Soft Closure report."
            tail = f"{hierarchy_label} · {source_note}"
            ax_sa.text(0.0, -0.15, textwrap.fill(tail, width=56),
                       transform=ax_sa.transAxes, fontsize=6.0, color=muted, va="top", clip_on=False)
        else:
            empty_axis(ax_sa, "SA daily productivity vs 6-call target", sa_note or "Upload the Soft Closure report with Technician Name, Status and Soft Closure Date to calculate daily target attainment.")

    # Compact three-column footer: movement, the requested OK/Not Happy counts, and data notes.
    fig.patches.append(plt.Rectangle((0.04, 0.065), 0.92, 0.165, transform=fig.transFigure,
                                     facecolor="#FFFFFF", edgecolor="#D0D4D8", linewidth=0.9, zorder=0))
    mc = analysis.get("movement_counts", {})
    fig.text(0.055, 0.202, "SNAPSHOT MOVEMENT", fontsize=7.8, color=teal, weight="bold", va="center")
    if analysis.get("previous_pending_report"):
        movement = (f"New: {int(mc.get('new', 0)):,} · Continuing: {int(mc.get('continuing', 0)):,} · "
                    f"No longer listed: {int(mc.get('missing', 0)):,}")
    else:
        movement = "Upload an earlier snapshot to compare movement."
    fig.text(0.055, 0.176, textwrap.fill(movement, width=46), fontsize=7.3, color=ink, va="top")
    fig.text(0.055, 0.118, "Missing from a later snapshot does not prove closure.", fontsize=6.8, color=red, va="top")

    fig.lines.append(plt.Line2D([0.345, 0.345], [0.085, 0.215], transform=fig.transFigure, color="#D0D4D8", linewidth=0.8))
    fig.text(0.365, 0.202, "CUSTOMER FEEDBACK COUNTS", fontsize=7.8, color=teal, weight="bold", va="center")
    fb_metrics = analysis.get("csat_metrics", {})
    ok_count = fb_metrics.get("ok")
    not_happy_count = fb_metrics.get("not_happy")
    fig.text(0.365, 0.164, f"OK  {int(ok_count):,}" if ok_count is not None else "OK  —",
             fontsize=11.0, color=amber, weight="bold", va="center")
    fig.text(0.465, 0.164, f"NOT HAPPY  {int(not_happy_count):,}" if not_happy_count is not None else "NOT HAPPY  —",
             fontsize=10.0, color=red, weight="bold", va="center")
    nh_ids = [str(t) for t in (fb_metrics.get("not_happy_tickets") or [])]
    if nh_ids:
        nh_lines = textwrap.wrap("Not Happy ticket IDs: " + ", ".join(nh_ids), width=50)
        if len(nh_lines) > 4:                       # keep inside the footer box
            nh_lines = nh_lines[:3] + [textwrap.shorten(" ".join(nh_lines[3:]), width=50, placeholder=" …")]
        nh_text = "\n".join(nh_lines)
    else:
        nh_text = "Not Happy ticket IDs: none"
    fig.text(0.365, 0.142, nh_text, fontsize=6.4, color=red, va="top", linespacing=1.25)
    fig.text(0.365, 0.075, "From the selected feedback report; CSS shown above.", fontsize=6.0, color=muted, va="top")

    fig.lines.append(plt.Line2D([0.625, 0.625], [0.085, 0.215], transform=fig.transFigure, color="#D0D4D8", linewidth=0.8))
    fig.text(0.645, 0.202, "DATA NOTES", fontsize=7.8, color=teal, weight="bold", va="center")
    dq = analysis.get("data_quality_metrics", {})
    exclude_line = (f"Excluded: {int(dq.get('excluded_call_type_tickets', 0)):,} {excluded_call_type_label()}; "
                    f"{int(dq.get('cancellation_request_tickets_excluded', 0)):,} cancellation-request; "
                    f"{int(dq.get('soft_closed_tickets_excluded', 0)):,} soft-closed. "
                    "Negative Response and Re-Allocation statuses remain included.")
    fig.text(0.645, 0.176, textwrap.fill(exclude_line, width=49), fontsize=6.8, color=ink, va="top")
    sa_all = analysis.get("sa_productivity_hierarchy", pd.DataFrame()).copy()
    sa_total_done = int(pd.to_numeric(sa_all.get("Calls Done", pd.Series(dtype=float)), errors="coerce").fillna(0).sum()) if not sa_all.empty else 0
    sa_total_target = int(pd.to_numeric(sa_all.get("Daily Target", pd.Series(dtype=float)), errors="coerce").fillna(0).sum()) if not sa_all.empty else 0
    sa_count = int(sa_all["Service Ambassador"].nunique()) if not sa_all.empty and "Service Ambassador" in sa_all.columns else 0
    sa_attainment = (100.0 * sa_total_done / sa_total_target) if sa_total_target else None
    if sa_attainment is not None:
        source_line = f"SA target: {sa_attainment:.1f}% ({sa_total_done}/{sa_total_target} calls across {sa_count} observed SAs)."
    else:
        source_line = "SA target attainment unavailable: no valid daily closure data."
    if mode != "executive":
        fig.text(0.645, 0.119, textwrap.fill(source_line, width=49), fontsize=6.8, color=muted, va="top")
    fig.text(0.96, 0.027, "INTERNAL WORKING REPORT  ·  Snapshot-based figures; validate source coverage", 
             ha="right", va="center", fontsize=7.2, color=muted)

    buf = io.BytesIO()
    fig.savefig(buf, format="png", facecolor=fig.get_facecolor(), pil_kwargs={"compress_level": 1})
    plt.close(fig)
    return buf.getvalue()



def make_sa_productivity_png(analysis: Dict[str, Any]) -> bytes:
    """Franchise view tab: service ambassador (SA) productivity against the daily target."""
    scope = analysis.get("scope_label", "Ahmedabad Branch")
    mode = analysis.get("scope_mode", "branch")
    day = analysis.get("sa_analysis_date", analysis["analysis_date"])
    frame = analysis.get("sa_productivity_hierarchy", pd.DataFrame())
    note = clean_text(analysis.get("sa_productivity_hierarchy_note", ""))
    subtitle = f"{scope}  |  Closures on {_date_label(day)}"
    footer = "Done / Target = distinct completed calls on the day against the daily target. " + note

    if frame is None or frame.empty or "Service Ambassador" not in frame.columns:
        return _draw_table("Service ambassador productivity", subtitle, ["Service Ambassador", "Done / Target", "Achieved"],
                           [3.2, 1.6, 1.3], ["left", "center", "center"],
                           [["No completed calls found for this day", "", ""]], [[None, None, None]], None, None,
                           footer, row_h=0.40, font=10.5)

    df = frame.copy()
    df["Calls Done"] = pd.to_numeric(df["Calls Done"], errors="coerce").fillna(0).astype(int)
    df["Daily Target"] = pd.to_numeric(df.get("Daily Target", 6), errors="coerce").fillna(6).astype(int)
    df["Target Achievement (%)"] = pd.to_numeric(df.get("Target Achievement (%)", 0), errors="coerce").fillna(0.0)
    df = df.sort_values(["Calls Done", "Service Ambassador"], ascending=[False, True], kind="stable")

    # Columns that only repeat the scope the person already picked are left out.
    cols = [("Service Ambassador", "Service Ambassador", 2.6, "left")]
    if mode != "franchise":
        cols.append(("Franchise", "Franchise", 2.6, "left"))
    cols += [("done", "Done / Target", 1.3, "center"), ("pct", "Achieved", 1.1, "center")]

    body, fills = [], []
    for _, r in df.iterrows():
        pct = float(r["Target Achievement (%)"])
        vals = {"Service Ambassador": clean_text(r["Service Ambassador"]), "Franchise": clean_text(r.get("Franchise", "")),
                "done": f"{int(r['Calls Done'])}/{int(r['Daily Target'])}", "pct": f"{pct:.0f}%"}
        body.append([vals[k] for k, *_ in cols])
        fills.append([_scale_color(pct, 0.0, 75.0, 100.0, True) if k == "pct" else None for k, *_ in cols])

    done_all, target_all = int(df["Calls Done"].sum()), int(df["Daily Target"].sum())
    pct_all = 100.0 * done_all / target_all if target_all else 0.0
    tot_vals = {"Service Ambassador": f"Total ({len(df)} SAs)", "Franchise": "",
                "done": f"{done_all}/{target_all}", "pct": f"{pct_all:.0f}%"}
    total_row = [tot_vals[k] for k, *_ in cols]
    total_fills = [_scale_color(pct_all, 0.0, 75.0, 100.0, True) if k == "pct" else HEADER_FILL for k, *_ in cols]
    return _draw_table("Service ambassador productivity", subtitle, [c[1] for c in cols], [c[2] for c in cols],
                       [c[3] for c in cols], body, fills, total_row, total_fills, footer, row_h=0.40, font=10.5)


def make_pdf(priority_png: bytes, management_png: bytes) -> bytes:
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas
    from PIL import Image

    buf = io.BytesIO()
    page_size = landscape(A4)
    pdf = canvas.Canvas(buf, pagesize=page_size)
    page_w, page_h = page_size
    for img_bytes in [priority_png, management_png]:
        img = Image.open(io.BytesIO(img_bytes))
        iw, ih = img.size
        scale = min((page_w - 22) / iw, (page_h - 22) / ih)
        w, h = iw * scale, ih * scale
        x, y = (page_w - w) / 2, (page_h - h) / 2
        pdf.drawImage(ImageReader(img), x, y, width=w, height=h, preserveAspectRatio=True, mask="auto")
        pdf.showPage()
    pdf.save()
    return buf.getvalue()


def make_excel(analysis: Dict[str, Any]) -> bytes:
    """Create a polished, multi-sheet review workbook in memory."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter", datetime_format="dd-mmm-yyyy hh:mm", date_format="dd-mmm-yyyy") as writer:
        wb = writer.book
        navy = "#12304A"
        teal = "#148A8A"
        pale = "#EAF1F5"
        header_fmt = wb.add_format({"bold": True, "font_color": "white", "bg_color": navy, "text_wrap": True, "valign": "vcenter", "border": 0})
        title_fmt = wb.add_format({"bold": True, "font_size": 18, "font_color": navy})
        subtitle_fmt = wb.add_format({"font_color": "#5D6C7B", "font_size": 10})
        section_fmt = wb.add_format({"bold": True, "font_color": "white", "bg_color": teal, "font_size": 11})
        key_fmt = wb.add_format({"bold": True, "font_color": navy, "bg_color": pale, "border": 1, "border_color": "#D9E1E8"})
        val_fmt = wb.add_format({"bold": True, "font_size": 14, "font_color": navy, "border": 1, "border_color": "#D9E1E8", "align": "center"})
        note_fmt = wb.add_format({"text_wrap": True, "valign": "top", "font_color": "#465563"})

        overview = wb.add_worksheet("Management Summary")
        writer.sheets["Management Summary"] = overview
        overview.set_column("A:A", 31)
        overview.set_column("B:B", 30)
        overview.set_column("C:F", 18)
        overview.merge_range("A1:F1", "SERVICE OPERATIONS ANALYSIS", title_fmt)
        overview.merge_range("A2:F2", f"Ahmedabad Branch · Analysis date {_date_label(analysis['analysis_date'])} · Snapshot {analysis['current_pending_report']['snapshot_dt'].strftime('%d %b %Y %H:%M')}", subtitle_fmt)
        overview.merge_range("A4:F4", "KEY METRICS", section_fmt)
        kpis = [
            ("Unique pending tickets", analysis["current_unique_tickets"]),
            ("Eligible rows in pending export", analysis["current_pending_rows"]),
            ("Pending aged 7+ days", analysis["older_7"]),
            ("Escalated tickets", analysis["escalated"]),
            ("Repeat-call flags", analysis["repeat_calls"]),
            ("Overdue scheduled calls", analysis["overdue_scheduled"]),
            ("Newly present vs previous snapshot", analysis["movement_counts"]["new"] if analysis["previous_pending_report"] else "N/A"),
            ("No longer listed vs previous snapshot", analysis["movement_counts"]["missing"] if analysis["previous_pending_report"] else "N/A"),
            ("Customer Satisfaction Score (CSS, exact)", f"{analysis['csat_metrics']['css_pct']:.2f}%" if analysis["csat_metrics"].get("css_pct") is not None else "N/A"),
            ("Customer Satisfaction Score (rounded for image)", f"{analysis['csat_metrics']['css_pct_rounded']}%" if analysis["csat_metrics"].get("css_pct_rounded") is not None else "N/A"),
            ("Happy feedback share (feedback mix only)", f"{analysis['csat_metrics']['happy_pct']:.2f}%" if analysis["csat_metrics"]["happy_pct"] is not None else "N/A"),
            ("Not-happy feedback share", f"{analysis['csat_metrics']['not_happy_pct']:.2f}%" if analysis["csat_metrics"]["not_happy_pct"] is not None else "N/A"),
            ("CSS formula", "(Happy count - Not Happy count) / total nonblank feedback responses × 100"),
            ("CSS change vs previous CSAT snapshot (percentage points)", f"{analysis['csat_movement']['css_delta_pp']:.2f}" if analysis['csat_movement'].get('css_delta_pp') is not None else "N/A"),
            *([("Calls registered on analysis date", analysis["registered_count"])] if analysis.get("registered_count") is not None else []),
            ("Calls closed on closure date (Soft Closure report)", _soft_closed_count(analysis) if _soft_closed_count(analysis) is not None
             else (analysis["closed_count"] if analysis.get("closed_count") is not None else "N/A")),
        ]
        for idx, (key, val) in enumerate(kpis):
            row = 4 + idx
            overview.write(row, 0, key, key_fmt)
            overview.write(row, 1, val, val_fmt)
        overview.merge_range("D5:F5", "INTERPRETATION NOTES", section_fmt)
        notes = [
            "The 20-call list is sorted only by Days Old, highest to lowest. Equal-age calls retain their source order.",
            "Repeated ticket rows can reflect multiple component/spare details; ranking consolidates by Ticket No and aggregates those details.",
            "A ticket missing from a later pending export is not automatically labelled closed.",
            "The selected snapshot timestamp is taken from the filename when available; otherwise the date-range label is used and export time is unknown.",
            _snapshot_status(analysis),
        ]
        for i, note in enumerate(notes, start=6):
            overview.merge_range(i - 1, 3, i - 1, 5, note, note_fmt)
            overview.set_row(i - 1, 35)

        tables: List[Tuple[str, pd.DataFrame]] = []
        top_cols = [c for c in ["Order", "Ticket No", "Days Old", "Franchise Name", "Customer Name", "Service Executive Name", "Technician Name", "Call Type", "Status", "Executive % of Top 20", "Missing Executive", "Missing Technician", "Source Row Count", "Spare", "SpareDesc", "Additive", "AdditiveDesc", "Accessories", "AccessoriesDesc"] if c in analysis["top20"].columns]
        tables.append(("20 Oldest Calls", analysis["top20"][top_cols].copy()))
        tables.append(("Top 20 by Executive", analysis.get("top20_executive_summary", pd.DataFrame()).copy()))
        tables.append(("Current Pending", analysis["priorities"].copy()))
        tables.append(("Snapshot Comparison", analysis["comparison"].copy()))
        tables.append(("Backlog by Franchise", analysis["franchise_summary"].copy()))
        tables.append(("Executive Workload", analysis["executive_summary"].copy()))
        tables.append(("Ageing Summary", analysis["age_summary"].copy()))
        tables.append(("Age Pivot - Executive", analysis.get("age_pivot_executive", pd.DataFrame()).copy()))
        tables.append(("Age Pivot - Franchise", analysis.get("age_pivot_franchise", pd.DataFrame()).copy()))
        tables.append(("Status Summary", analysis["status_summary"].copy()))
        tables.append(("CSAT Summary", analysis["csat_summary"].copy()))
        tables.append(("CSAT Snapshot Comparison", analysis["csat_comparison"].copy()))
        nh_detail = analysis.get("not_happy_detail")
        if nh_detail is not None and not nh_detail.empty:
            tables.append(("Not Happy Tickets", nh_detail.copy()))
        tables.append(("Data Quality", analysis["data_quality"].copy()))

        if not analysis["registered"].empty:
            tables.append(("Calls Registered", analysis["registered"].copy()))
        else:
            _sc_done, _sc_day = _bot_soft_closure_rows(analysis)
            if _sc_done is not None and not _sc_done.empty:
                _sc_done = _sc_done.loc[~excluded_executive_mask(_sc_done)].copy()
                tables.append((f"Soft Closures {_sc_day:%d %b}", _sc_done))
        if not analysis["csat"].empty:
            csat = analysis["csat"]
            chosen_cols = [find_col(csat, [alias]) for alias in ["TicketNo", "Call Type", "Status", "Closed Date", "FrName", "Technician Name", "Branch Exe Name", "Description", "FeedBack", "FeedBack Date"]]
            chosen_cols = [c for c in chosen_cols if c]
            tables.append(("CSAT Feedback Detail", csat[chosen_cols].copy()))

        source_rows = []
        for r in analysis["reports"]:
            source_rows.append({
                "File": r["filename"], "Detected type": r["report_type"], "Source rows": r["rows"],
                "Period": r["metadata"], "Snapshot / sort time": r["snapshot_dt"], "Timestamp basis": r["snapshot_source"],
            })
        tables.append(("Source Files", pd.DataFrame(source_rows)))

        for sheet_name, df in tables:
            # Excel tab name limit is 31 chars; names above fit.
            df = df.copy()
            df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=0)
            ws = writer.sheets[sheet_name]
            ws.freeze_panes(1, 0)
            if len(df.columns):
                ws.autofilter(0, 0, max(1, len(df)), len(df.columns) - 1)
                for col_num, col in enumerate(df.columns):
                    vals = df[col].head(500).map(clean_text).tolist() if not df.empty else []
                    max_len = max([len(clean_text(col))] + [min(len(v), 45) for v in vals])
                    width = min(max(max_len + 2, 11), 38)
                    if norm(col) in {"customername", "suggestednextaction", "franchisename", "technicianname", "serviceexecutivename", "note"}:
                        width = min(max(width, 24), 42)
                    ws.set_column(col_num, col_num, width)
                for col_num, col in enumerate(df.columns):
                    ws.write(0, col_num, col, header_fmt)
                ws.set_row(0, 30)
    buf.seek(0)
    return buf.getvalue()


# =====================================================================================
# Heatmap-style report images (red / yellow / green scale)
#   make_group_heatmap_png(analysis, "executive" | "franchise", show_coverage=False)
#   make_top_pending_heatmap_png(analysis)
#   make_branch_summary_png(analysis, show_coverage=False)
# (merged here from the former heatmap_reports.py so the app needs no extra file)
# =====================================================================================
# Excel's default 3-colour scale.
RED, YELLOW, GREEN = (248, 105, 107), (255, 235, 132), (99, 190, 123)
HEADER_FILL = "#000000"   # header and Total rows: black with white text
GRID = "#C4C9D0"
TEXT = "#1F2328"

# ">3 Days" / ">4 Days" columns = MORE THAN 3 / 4 days (strictly greater), as in the IFB Pending Call Bot.
AGED_A, AGED_B, AGED_C, AGED_D = 2, 3, 4, 7
DRAW_DPI = 160   # same resolution as the original images (the PIL table renderer is fast at any dpi)


def _age_band(days: pd.Series) -> pd.Series:
    """Map Days Old to exactly one column key: a (2-3], b (3-4], c (4-7], d (>7); '' when <= 2."""
    d = pd.to_numeric(days, errors="coerce").fillna(0)
    out = pd.Series("", index=d.index, dtype=object)
    out[(d > AGED_A) & (d <= AGED_B)] = "a"
    out[(d > AGED_B) & (d <= AGED_C)] = "b"
    out[(d > AGED_C) & (d <= AGED_D)] = "c"
    out[d > AGED_D] = "d"
    return out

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



def _soft_closed_count(analysis: Dict[str, Any]):
    """Distinct tickets soft-closed on the closure day (latest day in the Soft Closure report), after the usual
    exclusions. None when no Soft Closure report is uploaded."""
    done, _day = _bot_soft_closure_rows(analysis)
    if done is None:
        return None
    done = done.loc[~excluded_executive_mask(done)]
    tk = get_ticket_col(done)
    return len({clean_text(v) for v in done[tk] if clean_text(v)}) if tk else len(done)


def _bot_soft_closure_rows(analysis: Dict[str, Any], all_days: bool = False):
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
    if not all_days:                                               # all_days=True: whole period in the file (coverage)
        df = df.loc[sc.dt.normalize().eq(day_ts)].copy()
    ct = find_col(df, ["Call Type", "CallType"])
    if ct:
        df = df.loc[~df[ct].map(lambda v: norm(v) in SOFT_EXCLUDE_MARKERS)].copy()
    return df, day_ts.date()



def build_group_table(analysis: Dict[str, Any], group: str = "executive") -> Dict[str, Any]:
    """Compute one row per executive/franchise plus a Grand Total row."""
    blank = "Not assigned" if group == "executive" else "Unspecified"
    mode = analysis.get("scope_mode", "branch")
    selection = analysis.get("scope_selection", "")
    day = analysis["analysis_date"]
    rows: Dict[str, Dict[str, Any]] = {}

    def row(key: str, label: str) -> Dict[str, Any]:
        if key not in rows:
            rows[key] = {"label": label, "a": 0, "b": 0, "c": 0, "d": 0, "pending": 0,
                         "closures": None, "closures_total": None, "css_n": None, "happy": 0, "nothappy": 0}
        return rows[key]

    # --- pending (already scoped by scope_analysis)
    # Exclusive age bands, so a call is counted in exactly ONE column:
    #   >2 = older than 2 up to 3 days, >3 = older than 3 up to 4, >4 = older than 4 up to 7, >7 = older than 7.
    pend = _keys(analysis["priorities"], group, blank)
    if pend is not None and not pend.empty:
        days = pd.to_numeric(pend["Days Old"], errors="coerce").fillna(0)
        band = _age_band(days)
        pend = pend.assign(__band=band).loc[band.ne("")]
        for key, label in pend[["__key", "__label"]].drop_duplicates("__key").itertuples(index=False):
            row(key, label)
        if not pend.empty:
            counts = pend.groupby(["__key", "__band"], sort=False).size()
            labels = pend.drop_duplicates("__key").set_index("__key")["__label"]
            for (key, b), n in counts.items():
                r = row(key, labels[key])
                r[b] += int(n)
                r["pending"] += int(n)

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

    # --- closures over the WHOLE period of the uploaded data (denominator for Coverage; not just one day)
    has_closures_total = False
    all_done, _d = _bot_soft_closure_rows(analysis, all_days=True)
    if all_done is None:
        orders = analysis.get("selected_report_orders", {}) or {}
        cr = next((r for r in analysis.get("reports", []) if r.get("report_type") == "calls_registered"
                   and int(r.get("upload_order", -1)) == int(orders.get("calls_registered", -2))), None)
        if cr is None:
            crs = [r for r in analysis.get("reports", []) if r.get("report_type") == "calls_registered"]
            cr = max(crs, key=lambda r: int(r.get("upload_order", 0))) if crs else None
        if cr is not None and cr.get("df") is not None and not cr["df"].empty:
            cdf = cr["df"]
            ev_ts, comp = _completion_timestamp_series(cdf)
            tkc = get_ticket_col(cdf)
            if tkc:
                all_done = cdf.loc[comp & ev_ts.notna()].copy()
                ctc = find_col(all_done, ["Call Type", "CallType"])
                if ctc:
                    all_done = all_done.loc[~all_done[ctc].map(lambda v: norm(v) in SOFT_EXCLUDE_MARKERS)]
                all_done = all_done.drop_duplicates(subset=tkc, keep="first")
    if all_done is not None and not all_done.empty:
        all_done, _ = _filter_to_scope(all_done, mode, selection)
        all_done = _keys(all_done.loc[~excluded_executive_mask(all_done)], group, blank)
        if all_done is not None:
            has_closures_total = True
            for key, label, n in all_done.groupby(["__key", "__label"], sort=False).size().reset_index().itertuples(index=False):
                r = row(key, label)
                r["closures_total"] = (r["closures_total"] or 0) + int(n)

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

    # --- fill gaps so every row has numbers when the source exists
    for r in rows.values():
        if has_closures and r["closures"] is None:
            r["closures"] = 0
        if has_closures_total and r["closures_total"] is None:
            r["closures_total"] = 0
        if has_csat and r["css_n"] is None:
            r["css_n"] = 0

    def derive(r: Dict[str, Any]) -> None:
        n = r["css_n"]
        r["css_pct"] = (100.0 * (r["happy"] - r["nothappy"]) / n) if n else (0.0 if n == 0 else None)
        cl = r["closures_total"]          # coverage = total feedback received / total closures over the whole period
        r["coverage"] = (100.0 * n / cl) if (cl and n is not None) else (0.0 if cl == 0 and n is not None else None)

    # Total Pending = the sum of the age columns (bands are exclusive, so nothing is double counted).
    for r in rows.values():
        r["pending"] = r["a"] + r["b"] + r["c"] + r["d"]

    # Worst first: most pending calls on top, then more calls older than 4 / 3 days, then name.
    data = sorted(rows.values(), key=lambda r: (-r["pending"], -r["d"], -r["c"], -r["b"], -r["a"], r["label"].lower()))
    for r in data:
        derive(r)

    total = {"label": "Grand Total", "a": 0, "b": 0, "c": 0, "d": 0, "pending": 0,
             "closures": 0 if has_closures else None, "closures_total": 0 if has_closures_total else None,
             "css_n": 0 if has_csat else None,
             "happy": 0, "nothappy": 0}
    for r in data:
        for k in ("a", "b", "c", "d", "pending", "happy", "nothappy"):
            total[k] += r[k]
        for k in ("closures", "closures_total", "css_n"):
            if total[k] is not None:
                total[k] += r[k] or 0
    derive(total)
    return {"rows": data, "total": total, "day": day, "group": group,
            "closure_day": closure_day, "closure_source": closure_source}


AGE_THRESHOLDS = [("a", AGED_A), ("b", AGED_B), ("c", AGED_C), ("d", AGED_D)]


def drilldown_calls(analysis: Dict[str, Any], group: str, label: Optional[str] = None,
                    threshold: Optional[int] = None) -> pd.DataFrame:
    """Full call details behind one number of the group table.

    label=None -> every group (Grand Total row); threshold=None -> the Total Pending cell.
    A column cell lists only the calls in that exclusive band (e.g. '>3' = older than 3 up to 4 days;
    a 6-day call belongs to '>4'). Total Pending lists every call older than 2 days, so it always
    equals the sum of the columns.
    """
    blank = "Not assigned" if group == "executive" else "Unspecified"
    pr = analysis["priorities"]
    keyed = _keys(pr, group, blank)
    if keyed is None or keyed.empty:
        return pd.DataFrame()
    days = pd.to_numeric(keyed["Days Old"], errors="coerce").fillna(0)
    band = _age_band(days)
    mask = band.ne("")
    if threshold is not None:
        key = next((k for k, t in AGE_THRESHOLDS if t == threshold), None)
        mask &= band.eq(key)
    if label is not None:
        mask &= keyed["__label"].eq(label)
    out = keyed.loc[mask].assign(__days=days[mask]).sort_values("__days", ascending=False, kind="stable")
    out = out.drop(columns=[c for c in out.columns if str(c).startswith("__")])
    return out.reset_index(drop=True)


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


def _wrap_cell(probe_ax, renderer, text: str, max_px: float, **kw) -> List[str]:
    """Word-wrap text to max_px wide (breaking over-long words by character) instead of trimming it."""
    text = (text or "").strip()
    if not text:
        return [""]
    probe = probe_ax.text(0, 0, "", **kw)

    def width(t: str) -> float:
        probe.set_text(t)
        return probe.get_window_extent(renderer).width

    lines: List[str] = []
    cur = ""
    for word in text.split():
        trial = (cur + " " + word).strip()
        if width(trial) <= max_px:
            cur = trial
            continue
        if cur:
            lines.append(cur)
            cur = ""
        while word and width(word) > max_px:       # a single word wider than the cell
            k = len(word)
            while k > 1 and width(word[:k]) > max_px:
                k -= 1
            lines.append(word[:k])
            word = word[k:]
        cur = word
    if cur:
        lines.append(cur)
    probe.remove()
    return lines or [""]


_PIL_FONTS: Dict[Any, Any] = {}


def _pil_font(size_pt: float, bold: bool):
    """DejaVu Sans (the same face matplotlib uses) as a PIL font, cached per size."""
    from PIL import ImageFont
    import matplotlib
    key = (round(size_pt, 2), bold, DRAW_DPI)
    if key not in _PIL_FONTS:
        name = "DejaVuSans-Bold.ttf" if bold else "DejaVuSans.ttf"
        path = os.path.join(matplotlib.get_data_path(), "fonts", "ttf", name)
        _PIL_FONTS[key] = ImageFont.truetype(path, size=max(6, int(round(size_pt * DRAW_DPI / 72.0))))
    return _PIL_FONTS[key]


def _wrap_to_px(text: str, max_px: float, font) -> List[str]:
    """Word-wrap text to max_px for a PIL font (over-long words are broken by character)."""
    text = (text or "").strip()
    if not text:
        return [""]
    if font.getlength(text) <= max_px:
        return [text]
    lines: List[str] = []
    cur = ""
    for word in text.split():
        trial = (cur + " " + word).strip()
        if font.getlength(trial) <= max_px:
            cur = trial
            continue
        if cur:
            lines.append(cur)
            cur = ""
        while word and font.getlength(word) > max_px:
            n = len(word)
            while n > 1 and font.getlength(word[:n]) > max_px:
                n -= 1
            lines.append(word[:n])
            word = word[n:]
        cur = word
    if cur:
        lines.append(cur)
    return lines or [""]


def _draw_table(title: str, subtitle: str, headers: List[str], widths: List[float], aligns: List[str],
                body: List[List[str]], fills: List[List[Optional[str]]], total_row: Optional[List[str]],
                total_fills: Optional[List[Optional[str]]], footer: str, row_h: float = 0.40,
                font: float = 10.5, fixed_width: Optional[float] = None, title_size: float = 15,
                sub_size: float = 9, foot_size: float = 8, return_image: bool = False):
    """Same report table as before, drawn directly with PIL (many times faster than matplotlib).
    return_image=True hands back the PIL image itself, so callers that stack tables skip a PNG encode/decode."""
    try:
        from PIL import Image, ImageDraw
        f_norm, f_bold = _pil_font(font, False), _pil_font(font, True)
        f_title, f_sub, f_foot = _pil_font(title_size, True), _pil_font(sub_size, False), _pil_font(foot_size, False)
    except Exception:
        png = _draw_table_mpl(title, subtitle, headers, widths, aligns, body, fills, total_row, total_fills,
                              footer, row_h, font, fixed_width, title_size)
        if return_image:
            from PIL import Image
            return Image.open(io.BytesIO(png)).convert("RGB")
        return png

    dpi = float(DRAW_DPI)
    if fixed_width:
        k = fixed_width / sum(widths)
        widths = [w * k for w in widths]
    W = sum(widths)
    pad = 0.18
    line_in = font * 1.28 / 72.0
    width_memo: Dict[Any, float] = {}

    def tw(text: str, bold: bool) -> float:
        key = (text, bold)
        if key not in width_memo:
            width_memo[key] = (f_bold if bold else f_norm).getlength(text)
        return width_memo[key]

    def wrap(text: str, max_px: float, bold: bool) -> List[str]:
        text = (text or "").strip()
        if not text:
            return [""]
        if tw(text, bold) <= max_px:
            return [text]
        lines: List[str] = []
        cur = ""
        for word in text.split():
            trial = (cur + " " + word).strip()
            if tw(trial, bold) <= max_px:
                cur = trial
                continue
            if cur:
                lines.append(cur)
                cur = ""
            while word and tw(word, bold) > max_px:        # a single word wider than the cell
                n = len(word)
                while n > 1 and tw(word[:n], bold) > max_px:
                    n -= 1
                lines.append(word[:n])
                word = word[n:]
            cur = word
        if cur:
            lines.append(cur)
        return lines or [""]

    def wrap_row(vals: List[str], bold: bool):
        cells = [wrap(str(v), (widths[c] - 0.16) * dpi, bold) for c, v in enumerate(vals)]
        n = max(len(x) for x in cells)
        return cells, max(row_h, n * line_in + 0.14)

    head_cells, head_h = wrap_row(headers, True)
    head_h = max(head_h, row_h * 1.15)
    body_cells, body_hs = [], []
    for vals in body:
        cells, h = wrap_row(vals, False)
        body_cells.append(cells)
        body_hs.append(h)
    total_cells, total_h = (wrap_row(total_row, True) if total_row else (None, 0.0))

    foot_lines = textwrap.wrap(footer, max(40, int(W * 12.5))) if footer else []
    # Title and subtitle wrap to the table width instead of running off the right edge.
    head_px = W * dpi
    title_lines = _wrap_to_px(title, head_px, f_title)
    sub_lines = _wrap_to_px(subtitle, head_px, f_sub) if subtitle else []
    t_line = title_size * 1.25 / 72.0
    s_line = sub_size * 1.40 / 72.0
    title_h = ((0.78 if subtitle else 0.50) + max(0.0, (title_size - 15) * 0.012)
               + (len(title_lines) - 1) * t_line + max(len(sub_lines) - 1, 0) * s_line)
    foot_h = (0.22 + 0.19 * len(foot_lines)) if foot_lines else 0.02
    H = title_h + head_h + sum(body_hs) + total_h + foot_h + pad
    img = Image.new("RGB", (int(round((W + 2 * pad) * dpi)), int(round((H + pad) * dpi))), "white")
    d = ImageDraw.Draw(img)

    for i, ln in enumerate(title_lines):
        d.text((pad * dpi, (pad + 0.30 + i * t_line) * dpi), ln, font=f_title, fill=TEXT, anchor="lm")
    sub_top = 0.60 + (len(title_lines) - 1) * t_line
    for i, ln in enumerate(sub_lines):
        d.text((pad * dpi, (pad + sub_top + i * s_line) * dpi), ln, font=f_sub, fill="#5B6570", anchor="lm")

    x0, y0 = pad * dpi, (pad + title_h) * dpi
    xs = [x0]
    for w in widths:
        xs.append(xs[-1] + w * dpi)
    pitch = font * dpi / 72.0 * 1.3

    def cell(top, h, c, lines, fill, bold=False):
        d.rectangle([xs[c], top, xs[c + 1], top + h], fill=fill or "#FFFFFF", outline=GRID, width=1)
        fnt = f_bold if bold else f_norm
        ink = "#FFFFFF" if fill == HEADER_FILL else TEXT
        cy = top + h / 2
        for i, ln in enumerate(lines):
            y = cy + (i - (len(lines) - 1) / 2.0) * pitch
            if aligns[c] == "left":
                d.text((xs[c] + 0.08 * dpi, y), ln, font=fnt, fill=ink, anchor="lm")
            else:
                d.text(((xs[c] + xs[c + 1]) / 2, y), ln, font=fnt, fill=ink, anchor="mm")

    y = y0
    for c, lines in enumerate(head_cells):
        cell(y, head_h * dpi, c, lines, HEADER_FILL, bold=True)
    y += head_h * dpi
    for r, cells in enumerate(body_cells):
        for c, lines in enumerate(cells):
            cell(y, body_hs[r] * dpi, c, lines, fills[r][c])
        y += body_hs[r] * dpi
    if total_cells:
        for c, lines in enumerate(total_cells):
            cell(y, total_h * dpi, c, lines, total_fills[c] if total_fills else HEADER_FILL, bold=True)
        y += total_h * dpi
    try:
        d.rounded_rectangle([xs[0], y0, xs[-1], y], radius=int(0.14 * dpi), outline="#AEB5BF", width=2)
    except Exception:
        d.rectangle([xs[0], y0, xs[-1], y], outline="#AEB5BF", width=2)
    for i, line in enumerate(foot_lines):
        d.text((pad * dpi, y + (0.22 + 0.19 * i) * dpi), line, font=f_foot, fill="#5B6570", anchor="lm")

    if return_image:
        return img
    buf = io.BytesIO()
    img.save(buf, format="PNG", compress_level=1)
    return buf.getvalue()


def _draw_table_mpl(title: str, subtitle: str, headers: List[str], widths: List[float], aligns: List[str],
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
    pad = 0.18
    line_in = font * 1.28 / 72.0                      # one text line, in inches

    # ---- measure: wrap every cell, then size each row to its tallest cell
    mfig = plt.figure(figsize=(W + 2 * pad, 4), dpi=DRAW_DPI)
    max_ax = mfig.add_axes([0, 0, 1, 1])
    mrend = mfig.canvas.get_renderer()
    px_per_in = mfig.dpi

    wrap_memo: Dict[Any, List[str]] = {}

    def wrap_row(vals: List[str], bold: bool) -> Tuple[List[List[str]], float]:
        kw = dict(fontsize=font, fontweight="bold" if bold else "normal")
        cells = []
        for c, v in enumerate(vals):
            max_px = (widths[c] - 0.16) * px_per_in
            mk = (str(v), bold, round(max_px, 1))
            if mk not in wrap_memo:
                wrap_memo[mk] = _wrap_cell(max_ax, mrend, str(v), max_px, **kw)
            cells.append(wrap_memo[mk])
        n = max(len(x) for x in cells)
        return cells, max(row_h, n * line_in + 0.14)

    head_cells, head_h = wrap_row(headers, True)
    head_h = max(head_h, row_h * 1.15)
    body_cells, body_hs = [], []
    for vals in body:
        cells, h = wrap_row(vals, False)
        body_cells.append(cells)
        body_hs.append(h)
    total_cells, total_h = (wrap_row(total_row, True) if total_row else (None, 0.0))
    # Title and subtitle wrap to the table width instead of running off the right edge.
    title_lines = _wrap_cell(max_ax, mrend, title, W * px_per_in, fontsize=title_size, fontweight="bold")
    sub_lines = (_wrap_cell(max_ax, mrend, subtitle, W * px_per_in, fontsize=9) if subtitle else [])
    plt.close(mfig)

    foot_lines = textwrap.wrap(footer, max(40, int(W * 12.5))) if footer else []
    t_line = title_size * 1.25 / 72.0
    s_line = 9 * 1.40 / 72.0
    title_h = (0.78 if subtitle else 0.50) + (len(title_lines) - 1) * t_line + max(len(sub_lines) - 1, 0) * s_line
    foot_h = (0.22 + 0.19 * len(foot_lines)) if foot_lines else 0.02
    H = title_h + head_h + sum(body_hs) + total_h + foot_h + pad
    fig = plt.figure(figsize=(W + 2 * pad, H + pad), dpi=DRAW_DPI, facecolor="white")
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, (W + 2 * pad) * scale)
    ax.set_ylim((H + pad) * scale, 0)
    ax.axis("off")

    for i, ln in enumerate(title_lines):
        ax.text(pad * scale, (pad + 0.30 + i * t_line) * scale, ln, fontsize=title_size, fontweight="bold",
                color=TEXT, va="center")
    sub_top = 0.60 + (len(title_lines) - 1) * t_line
    for i, ln in enumerate(sub_lines):
        ax.text(pad * scale, (pad + sub_top + i * s_line) * scale, ln, fontsize=9, color="#5B6570", va="center")

    x0, y0 = pad * scale, (pad + title_h) * scale
    xs = [x0]
    for w in widths:
        xs.append(xs[-1] + w * scale)

    def cell(r_top, h, c, lines, fill, bold=False):
        ax.add_patch(Rectangle((xs[c], r_top), xs[c + 1] - xs[c], h, facecolor=fill or "white",
                               edgecolor=GRID, linewidth=0.8))
        kw = dict(fontsize=font, fontweight="bold" if bold else "normal",
                  color="#FFFFFF" if fill == HEADER_FILL else TEXT, va="center", linespacing=1.18)
        txt = "\n".join(lines)
        cy = r_top + h / 2
        if aligns[c] == "left":
            ax.text(xs[c] + 0.08 * scale, cy, txt, ha="left", **kw)
        else:
            ax.text((xs[c] + xs[c + 1]) / 2, cy, txt, ha="center", multialignment="center", **kw)

    y = y0
    for c, lines in enumerate(head_cells):
        cell(y, head_h * scale, c, lines, HEADER_FILL, bold=True)
    y += head_h * scale
    for r, cells in enumerate(body_cells):
        for c, lines in enumerate(cells):
            cell(y, body_hs[r] * scale, c, lines, fills[r][c])
        y += body_hs[r] * scale
    if total_cells:
        for c, lines in enumerate(total_cells):
            cell(y, total_h * scale, c, lines, total_fills[c] if total_fills else HEADER_FILL, bold=True)
        y += total_h * scale

    ax.add_patch(FancyBboxPatch((xs[0], y0), xs[-1] - xs[0], y - y0, boxstyle="round,pad=0,rounding_size=14",
                                facecolor="none", edgecolor="#AEB5BF", linewidth=1.2, mutation_aspect=1))
    for i, line in enumerate(foot_lines):
        ax.text(pad * scale, y + (0.22 + 0.19 * i) * scale, line, fontsize=8, color="#5B6570", va="center")

    buf = io.BytesIO()
    fig.savefig(buf, format="png", facecolor="white", pil_kwargs={"compress_level": 1})
    plt.close(fig)
    return buf.getvalue()


def _pct(v: Optional[float]) -> str:
    return "—" if v is None else f"{int(round(v))}%"


def _num(v: Optional[int]) -> str:
    return "—" if v is None else f"{int(v):,}"


def make_group_heatmap_png(analysis: Dict[str, Any], group: str = "executive", show_coverage: bool = False) -> bytes:
    """Executive-wise (or franchise-wise) heatmap table in the shared report format."""
    t = build_group_table(analysis, group)
    rows, total, day = t["rows"], t["total"], t["closure_day"]
    name = "Executive" if group == "executive" else "Franchise"
    # (key, header, width, high_is_good or None for uncoloured, formatter)
    cols = [("a", f">{AGED_A} Days", 1.05, False, _num), ("b", f">{AGED_B} Days", 1.05, False, _num),
            ("c", f">{AGED_C} Days", 1.05, False, _num), ("d", f">{AGED_D} Days", 1.05, False, _num),
            ("pending", "Total Pending", 1.35, False, _num), ("closures", f"Closures {day:%d/%m}", 1.5, True, _num),
            ("css_pct", "CSS %", 1.05, True, _pct)]
    if show_coverage:
        cols.append(("coverage", "Coverage", 1.2, True, _pct))
    headers = [name] + [c[1] for c in cols]
    widths = [2.7] + [c[2] for c in cols]
    aligns = ["center"] * len(headers)
    spec = [(c[0], c[3], c[4]) for c in cols]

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
        missing.append("closures (no Soft Closure report rows for this date)")
    if total["css_n"] is None:
        missing.append("CSS % (no Customer Satisfaction report)")
    snap = analysis["current_pending_report"]["snapshot_dt"]
    scope = analysis.get("scope_label", "Ahmedabad Branch")
    subtitle = f"{scope}  |  Pending as of {snap:%d %b %Y, %I:%M %p}"
    footer = ("Colour scale per column: green = better, red = worse. "
              f">{AGED_A} / >{AGED_B} / >{AGED_C} / >{AGED_D} Days = each call is counted once, in the band it falls in (e.g. a 6-day call is under >{AGED_C}). "
              "Total Pending = sum of the >2, >3, >4 and >7 day columns. "
              "CSS % = (Happy − Not Happy) ÷ feedback received."
              + (" Coverage = total feedback received ÷ total closures, from the start of the uploaded data to the end (not a single day)." if show_coverage else "")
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
    _mode = analysis.get("scope_mode", "branch")
    if _mode == "executive":
        cols = [c for c in cols if c[0] != "Service Executive Name"]
    elif _mode == "franchise":
        cols = [c for c in cols if c[0] != "Franchise Name"]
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
    scope = analysis.get("scope_label", "Ahmedabad Branch")
    subtitle = (f"{scope}  |  As of {snap:%d %b %Y, %I:%M %p}  |  "
                f"{analysis['current_unique_tickets']:,} active pending tickets  |  Oldest first")
    return _draw_table(f"Top {len(top)} pending calls", subtitle, [c[1] for c in cols], [c[2] for c in cols],
                       [c[3] for c in cols], body, fills, None, None,
                       "Sorted only by Days Old, highest to lowest. Shading: red = oldest, green = newest in this list.",
                       row_h=0.36, font=9.5)


# --------------------------------------------------------------------------- branch summary
def _section(title, headers, widths, rows, fills, fixed_width, font=12.2, subtitle="", total=None):
    """One compact table section; shows a 'No data' row when empty."""
    if not rows:
        rows = [["No data available"] + [""] * (len(headers) - 1)]
        fills = [[None] * len(headers)]
    aligns = ["left"] + ["center"] * (len(headers) - 1)
    return _draw_table(title, subtitle, headers, widths, aligns, rows, fills, total,
                       [HEADER_FILL] * len(headers) if total else None, "", row_h=0.47, font=font,
                       fixed_width=fixed_width, title_size=15, return_image=True)


def _colour_column(values: List[Optional[float]], high_is_good: bool) -> List[Optional[str]]:
    vals = sorted(v for v in values if v is not None)
    if not vals:
        return [None] * len(values)
    n = len(vals)
    mid = vals[n // 2] if n % 2 else (vals[n // 2 - 1] + vals[n // 2]) / 2
    return [_scale_color(v, vals[0], mid, vals[-1], high_is_good) for v in values]


def _text_png(lines: List[str], width_in: float, size: float = 8.2) -> bytes:
    import matplotlib.pyplot as plt
    # wrap every note to the page width so nothing runs off the right edge
    chars = max(40, int((width_in - 0.4) / (size * 0.0078)))
    wrapped: List[str] = []
    for line in lines:
        wrapped.extend(textwrap.wrap(line, chars) or [""])
    lines = wrapped
    h = 0.12 + 0.21 * len(lines)
    fig = plt.figure(figsize=(width_in, h), dpi=DRAW_DPI, facecolor="white")
    for i, line in enumerate(lines):
        fig.text(0.18 / width_in, 1 - (0.14 + 0.21 * i) / h, line, fontsize=size, color="#5B6570", va="center")
    buf = io.BytesIO()
    fig.savefig(buf, format="png", facecolor="white", pil_kwargs={"compress_level": 1})
    plt.close(fig)
    return buf.getvalue()


def _text_img(lines: List[str], width_in: float, size: float = 10.5, ink: str = "#4A5560"):
    """Footnote block drawn with PIL (no matplotlib figure), wrapped to the page width."""
    from PIL import Image, ImageDraw
    dpi = float(DRAW_DPI)
    fnt = _pil_font(size, False)
    pad = 0.18
    max_px = (width_in - 2 * pad) * dpi
    wrapped: List[str] = []
    for line in lines:
        wrapped.extend(_wrap_to_px(line, max_px, fnt))
    pitch = size * 1.5 / 72.0
    h = 0.12 + pitch * len(wrapped) + 0.05
    img = Image.new("RGB", (int(round(width_in * dpi)), int(round(h * dpi))), "white")
    d = ImageDraw.Draw(img)
    for i, ln in enumerate(wrapped):
        d.text((pad * dpi, (0.14 + pitch * i) * dpi), ln, font=fnt, fill=ink, anchor="lm")
    return img


def _sa_closures_today(analysis: Dict[str, Any], daily_target: int = 6):
    """Calls closed on the closure day (the same "today" as the Closures column), per Service Ambassador.
    Only that one day is counted, from the Soft Closure report, with the same exclusions as the Closures
    column. Returns (rows, day) where rows = [(sa, franchise, done)] sorted by done, or (None, None)."""
    done, cday = _bot_soft_closure_rows(analysis)
    if done is None or done.empty:
        return None, None
    mode, sel = analysis.get("scope_mode", "branch"), analysis.get("scope_selection", "")
    done, _ = _filter_to_scope(done, mode, sel)
    done = done.loc[~excluded_executive_mask(done)]
    tech_col = find_col(done, ["Technician Name", "Service Ambassador", "Service Ambassador Name", "Technician"])
    fr_col = find_col(done, FRANCHISE_ALIASES)
    tk = get_ticket_col(done)
    if done.empty or not tech_col or not tk:
        return None, None
    frame = pd.DataFrame({
        "sa": done[tech_col].map(lambda v: clean_text(v) or "Unspecified SA"),
        "fr": done[fr_col].map(lambda v: clean_text(v) or "Unspecified franchise") if fr_col else "",
        "tk": done[tk].map(clean_text)})
    frame = frame[frame["tk"].ne("")].drop_duplicates("tk", keep="first")
    grp = frame.groupby(["sa", "fr"], dropna=False)["tk"].nunique().reset_index(name="n")
    grp = grp.sort_values(["n", "sa"], ascending=[False, True], kind="stable")
    return [(r.sa, r.fr, int(r.n)) for r in grp.itertuples(index=False)], cday


def make_branch_summary_png(analysis: Dict[str, Any], show_coverage: bool = False) -> bytes:
    """One-page branch summary. It stacks ~9 tables into one tall image, drawn at 220 dpi so text stays sharp when zoomed."""
    global DRAW_DPI
    saved, DRAW_DPI = DRAW_DPI, 220
    try:
        return _make_branch_summary_png_impl(analysis, show_coverage)
    finally:
        DRAW_DPI = saved


def _make_branch_summary_png_impl(analysis: Dict[str, Any], show_coverage: bool = False) -> bytes:
    """Clean one-page branch summary built from stacked heatmap-style tables."""
    from PIL import Image

    FULL = 12.4                                   # page width in inches (was 16.8): same dpi, bigger text, fewer pixels
    HALF = (FULL + 0.36) / 2 - 0.36
    snap = analysis["current_pending_report"]["snapshot_dt"]
    scope = analysis.get("scope_label", "Ahmedabad Branch")
    tbl = build_group_table(analysis, "executive")
    day = tbl["closure_day"]
    tot = tbl["total"]
    pri = analysis["priorities"]
    days = pd.to_numeric(pri["Days Old"], errors="coerce").fillna(0).astype(int) if len(pri) else pd.Series([], dtype=int)

    # 1) headline strip
    ages = {r["Age Bucket"]: int(r["Unique Tickets"]) for _, r in analysis["age_summary"].iterrows()}
    head_h = ["Total Pending", "2 Days", "3 Days", "4–6 Days", "7+ Days", ">2 Days",
              f"Closures {day:%d/%m}", "CSS %"] + (["Coverage"] if show_coverage else [])
    head_v = [_num(tot["pending"]), _num(ages.get("2 days", 0)),
              _num(ages.get("3 days", 0)), _num(ages.get("4–6 days", 0)), _num(ages.get("7+ days", 0)),
              _num(int((days > 2).sum())), _num(tot["closures"]), _pct(tot["css_pct"])] + ([_pct(tot["coverage"])] if show_coverage else [])
    red_soft, amber_soft = "#F8B4B5", "#FFE699"
    head_f: List[Optional[str]] = [None] * len(head_v)
    head_f[4] = red_soft if ages.get("7+ days", 0) else None
    head_f[5] = amber_soft if int((days > 2).sum()) else None
    subtitle = f"{scope}  |  Pending as of {snap:%d %b %Y, %I:%M %p}"
    parts = [_draw_table("Service Operations — Branch Summary", subtitle, head_h,
                         [1.3] + [0.9] * 5 + [1.2, 0.9] + ([1.0] if show_coverage else []), ["center"] * len(head_h), [head_v], [head_f],
                         None, None, "", row_h=0.62, font=14, fixed_width=FULL, title_size=21, sub_size=11.5,
                         return_image=True)]

    # 2) executive-wise table (same as the executive heatmap)
    ex_rows = tbl["rows"]
    keys = [("a", False, _num), ("b", False, _num), ("c", False, _num), ("d", False, _num), ("pending", False, _num),
            ("closures", True, _num), ("css_pct", True, _pct)]
    if show_coverage:
        keys.append(("coverage", True, _pct))
    cols_fill = {k: _colour_column([r.get(k) for r in ex_rows], good) for k, good, _ in keys if good is not None}
    body = [[r["label"]] + [fmt(r.get(k)) for k, _, fmt in keys] for r in ex_rows]
    fills = [[None] + [cols_fill[k][i] if k in cols_fill else None for k, _, _ in keys] for i in range(len(ex_rows))]
    total_row = [tot["label"]] + [fmt(tot.get(k)) for k, _, fmt in keys]
    parts.append(_section("Executive-wise", ["Executive", f">{AGED_A} Days", f">{AGED_B} Days",
                                             f">{AGED_C} Days", f">{AGED_D} Days", "Total Pending", f"Closures {day:%d/%m}", "CSS %"]
                          + (["Coverage"] if show_coverage else []),
                          [2.7, 1.05, 1.05, 1.05, 1.05, 1.35, 1.5, 1.05] + ([1.2] if show_coverage else []), body, fills, FULL,
                          font=12.8, total=total_row))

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
    sa_rows, sa_fills = [], []
    sa_title = "SA closures today vs 6/day target"
    sa_today, sa_day = None, None
    try:
        sa_today, sa_day = _sa_closures_today(analysis, 6)
    except Exception:
        sa_today = None
    if sa_today is not None:
        sa_title = f"SA closures today ({sa_day:%d %b}) vs 6/day target"
        for sa_name, sa_fr, n_done in sa_today[:6]:
            p_ = 100.0 * n_done / 6
            sa_rows.append([sa_name, sa_fr, f"{n_done}/6", f"{p_:.0f}%"])
            sa_fills.append([None, None, None, _scale_color(p_, 0.0, 75.0, 100.0, True)])
    else:
        sa = analysis.get("sa_productivity_hierarchy", pd.DataFrame())
        if sa is not None and not sa.empty:
            sa6 = sa.sort_values("Calls Done", ascending=False, kind="stable").head(6)
            pct = [float(v) for v in pd.to_numeric(sa6["Target Achievement (%)"], errors="coerce").fillna(0)]
            sa_rows = [[clean_text(r["Service Ambassador"]), clean_text(r["Franchise"]), f"{int(r['Calls Done'])}/{int(r['Daily Target'])}",
                        f"{p:.0f}%"] for (_, r), p in zip(sa6.iterrows(), pct)]
            sa_fills = [[None, None, None, _scale_color(p_, 0.0, 75.0, 100.0, True)] for p_ in pct]
    sa_sec = _section(sa_title,
                      ["Service Ambassador", "Franchise", "Done / Target", "Achieved"], [2.0, 2.4, 1.3, 1.45],
                      sa_rows, sa_fills, HALF)
    fm = analysis.get("csat_metrics", {})
    fb_rows = []
    if fm.get("total"):
        t_ = fm["total"]
        for lab, n in (("HAPPY", fm["happy"]), ("OK", fm["ok"]), ("NOT HAPPY", fm["not_happy"])):
            fb_rows.append([lab, _num(n), f"{100.0 * n / t_:.0f}%"])
        fb_rows.append(["CSS %", "", _pct(fm.get("css_pct"))])
    nh_ids_all = [clean_text(t) for t in (fm.get("not_happy_tickets") or [])]
    for r_ in fb_rows:
        r_.append(", ".join(nh_ids_all) if (r_[0] == "NOT HAPPY" and nh_ids_all) else "")
    fb_fill = [[None, None, None, None] for _ in fb_rows]
    fb_sec = _section("Customer feedback", ["Feedback", "Count", "Share", "Not Happy ticket IDs"],
                      [1.5, 1.05, 0.95, 3.2], fb_rows, fb_fill, HALF)
    parts.append(("row", [sa_sec, fb_sec]))

    nh = analysis.get("not_happy_detail")
    if nh is not None and not nh.empty:
        scope_mode = analysis.get("scope_mode", "branch")
        nh_cols = [("Ticket No", "Ticket No", 1.8), ("Franchise", "Franchise", 3.0), ("Executive", "Executive", 2.4),
                   ("Technician", "Technician", 2.4), ("Call Type", "Call Type", 1.8)]
        if scope_mode == "executive":
            nh_cols = [c_ for c_ in nh_cols if c_[0] != "Executive"]
        elif scope_mode == "franchise":
            nh_cols = [c_ for c_ in nh_cols if c_[0] != "Franchise"]
        NH_CAP = 40                                   # keeps the image (and its draw time) bounded
        nh_rows = [[clean_text(v) for v in vals] for vals in nh[[k for k, _, _ in nh_cols]].head(NH_CAP).itertuples(index=False, name=None)]
        if len(nh) > NH_CAP:
            nh_rows.append([f"+ {len(nh) - NH_CAP} more"] + [""] * (len(nh_cols) - 1))
        parts.append(_section(f"Not Happy tickets ({len(nh)})", [h for _, h, _ in nh_cols],
                              [w for _, _, w in nh_cols], nh_rows, [[None] * len(nh_cols) for _ in nh_rows],
                              FULL, font=12.4))

    # 5) footer notes
    dq = analysis.get("data_quality_metrics", {})
    notes = [
        "Total Pending = sum of the >2, >3, >4 and >7 day columns. "
        f"Pending leaves out Courtesy Visit / Dealer Defective calls ({int(dq.get('excluded_call_type_tickets', 0)):,}), "
        f"soft-closure / cancellation-request verification ({int(dq.get('cancellation_request_tickets_excluded', 0)):,}) and soft-closed tickets ({int(dq.get('soft_closed_tickets_excluded', 0)):,}). "
        "Closures leave out Courtesy Visit and Mandatory Calls. "
        "Calls with no executive and excluded executives are left out.",
        f"Colour scale per column: green = better, red = worse. >{AGED_A} / >{AGED_B} / >{AGED_C} / >{AGED_D} Days = each call is counted once, in the band it falls in (e.g. a 6-day call is under >{AGED_C}). "
        "CSS % = (Happy − Not Happy) ÷ feedback received." + (" Coverage = total feedback received ÷ total closures, from the start of the uploaded data to the end (not a single day)." if show_coverage else ""),
    ]
    mc = analysis.get("movement_counts", {})
    if analysis.get("previous_pending_report"):
        notes.insert(2, f"Since previous snapshot — new: {int(mc.get('new', 0)):,}; continuing: {int(mc.get('continuing', 0)):,}; "
                        f"no longer listed: {int(mc.get('missing', 0)):,} (absence does not prove closure).")

    # ---- compose
    def img(b):
        return b if hasattr(b, "size") else Image.open(io.BytesIO(b)).convert("RGB")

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
    rows_img.append(_text_img(notes, FULL + 0.36, size=10.5))
    width = max(i.width for i in rows_img)
    out = Image.new("RGB", (width, sum(i.height for i in rows_img)), "white")
    y = 0
    for i in rows_img:
        out.paste(i, (0, y))
        y += i.height
    buf = io.BytesIO()
    out.save(buf, format="PNG", compress_level=1)
    return buf.getvalue()


def excluded_label() -> str:
    from service_ops_engine_v3 import excluded_call_type_label
    return excluded_call_type_label()


# ---------------------------------------------------------------- shared Excel sheet style (used by the tabs' downloads)
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

_HEAD_FILL = PatternFill("solid", fgColor="000000")
_HEAD_LINE = Side(style="thin", color="000000")


def _write(ws, headers, rows, widths, total_last=False):
    ws.append(headers)
    for row in rows:
        ws.append(row)
    for line in ws.iter_rows():
        dark = line[0].row == 1 or (total_last and line[0].row == ws.max_row)
        for cell in line:
            if isinstance(cell.value, str):
                cell.data_type = "s"          # typed text is never run as a formula
            cell.border = Border(left=_HEAD_LINE, right=_HEAD_LINE, top=_HEAD_LINE, bottom=_HEAD_LINE)
            cell.font = Font(name="Arial", bold=dark, color="FFFFFF" if dark else "000000")
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if dark:
                cell.fill = _HEAD_FILL
    for i, width in enumerate(widths):
        ws.column_dimensions[ws.cell(1, i + 1).column_letter].width = width
    ws.freeze_panes = "B2"

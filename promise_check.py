"""Promise Check: upload yesterday's pending-call remarks sheet(s) and today's, and get the calls whose remark
yesterday promised a closure (mail cancel, on field, will close, part received, ETC reached ...) but that are
still pending today. Stand-alone add-on: reads only the files uploaded in its own tab."""
from __future__ import annotations

import io
import re
from datetime import datetime

import pandas as pd
from openpyxl import Workbook

import service_ops_engine_v3 as E
from pending_consolidation import _write
import pending_paste as PP

# Extra header names the franchise sheets may use for the same thing, added on top of pending_paste.FIELDS
# for this tab only (restored afterwards so the other tabs behave exactly as before).
EXTRA_ALIASES = {
    "Customer": ["customer", "custname", "name"],
    "Days Old": ["dayold", "days", "ageing", "agedays", "pendingdays"],
    "Pending Reason": ["reason", "pendingreasons", "reasonforpending"],
    "Remarks": ["comment", "comments", "franchiseremarks", "remarksbyfranchise", "latestremarks", "update"],
    "Part": ["sparedesc", "sparedescription", "partdescription"],
    "Part Code": ["sparecode", "partno", "spare"],
    "ETC": ["etcdate", "expectedclosuredate"],
}


def read_reports(files) -> tuple:
    saved = {k: list(v) for k, v in PP.FIELDS.items()}
    try:
        for field, extra in EXTRA_ALIASES.items():
            PP.FIELDS[field] = PP.FIELDS.get(field, []) + [a for a in extra if a not in PP.FIELDS.get(field, [])]
        return PP.read_reports(files)
    finally:
        PP.FIELDS.clear()
        PP.FIELDS.update(saved)


# What a remark must say to count as "supposed to close". Comma separated, editable on screen.
# Matched as whole words / phrases, ignoring upper / lower case.
DEFAULT_KEYWORDS = {
    "Cancel": "cancel, cancelled, canceled, cancellation, cx, mail cancel, cancel mail",
    "On field": "on field, onfield, on the way, visit, visiting, attend, attending, reached, at site, going to site",
    "Will close": "close today, will close, to be closed, closing, closed today, complete, completed, resolved, "
                  "tomorrow, today",
    "Part received": "part received, spare received, part available, material received, part arrived",
}
ETC_LABEL = "ETC date reached"
STILL, GONE, UNKNOWN, CLOSED = "Still pending", "Closed / not in today's file", "Franchise missing in today's file", \
    "Marked closed today"
COLUMNS = ["Franchise", "Ticket No", "Customer", "Call Type", "Days Old (today)", "Promise", "Yesterday's remark",
           "Today's remark", "Remark changed?", "ETC", "ASE", "Result"]
WIDTHS = [30, 14, 26, 14, 10, 18, 50, 50, 12, 12, 24, 26]


def _norm_text(v) -> str:
    return re.sub(r"\s+", " ", str(v or "").strip().lower())


def _patterns(keywords: dict) -> dict:
    out = {}
    for label, text in keywords.items():
        words = [w.strip().lower() for w in str(text).split(",") if w.strip()]
        if words:
            out[label] = re.compile(r"(?<![a-z0-9])(" + "|".join(re.escape(w) for w in words) + r")(?![a-z0-9])")
    return out


def _etc_date(value):
    d = pd.to_datetime(value, errors="coerce", dayfirst=True)
    return None if pd.isna(d) else d.normalize()


def _franchise(rec: dict) -> str:
    return E.clean_text(rec.get("Franchise") or rec.get("file") or "") or "Unspecified"


def compare(old: dict, new: dict, keywords: dict, today: pd.Timestamp, use_etc: bool = True) -> pd.DataFrame:
    """old / new = {ticket: record} from read_reports. One row per yesterday's call that promised a closure."""
    pats = _patterns(keywords)
    new_franchises = {E.norm(_franchise(r)) for r in new.values()}
    rows = []
    for t, o in old.items():
        if o.get("green") or o.get("Closed On"):
            continue                                     # already closed yesterday: nothing was promised
        remark = (o.get("Remarks") or "").strip()
        text = _norm_text(remark)
        promises = [label for label, p in pats.items() if text and p.search(text)]
        etc = _etc_date(o.get("ETC"))
        if use_etc and etc is not None and etc <= today:
            promises.append(ETC_LABEL)
        if not promises:
            continue
        n = new.get(t)
        if n is None:
            result = GONE if E.norm(_franchise(o)) in new_franchises else UNKNOWN
        elif n.get("green") or n.get("Closed On"):
            result = CLOSED
        else:
            result = STILL
        now_remark = (n.get("Remarks") or "").strip() if n else ""
        age = pd.to_numeric((n or o).get("Days Old"), errors="coerce")
        rows.append([_franchise(o), t, o.get("Customer", ""), o.get("Call Type", ""),
                     "" if pd.isna(age) else int(age), ", ".join(promises), remark, now_remark,
                     ("" if n is None else "No" if _norm_text(now_remark) == text else "Yes"),
                     o.get("ETC", ""), o.get("ASE", ""), result])
    df = pd.DataFrame(rows, columns=COLUMNS)
    if df.empty:
        return df
    df["_a"] = pd.to_numeric(df["Days Old (today)"], errors="coerce").fillna(0)
    df = df.sort_values(["Franchise", "_a", "Ticket No"], ascending=[True, False, True],
                        key=lambda s: s.str.casefold() if s.dtype == object else s)
    return df.drop(columns="_a").reset_index(drop=True)


def summary_table(df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for name, g in df.groupby("Franchise"):
        rows.append({"Franchise": name, "Promised to close": len(g),
                     "Still pending": int((g["Result"] == STILL).sum()),
                     "...with no remark update": int(((g["Result"] == STILL) & (g["Remark changed?"] == "No")).sum()),
                     "Closed": int(g["Result"].isin([CLOSED, GONE]).sum()),
                     "Franchise file missing": int((g["Result"] == UNKNOWN).sum())})
    out = pd.DataFrame(rows).sort_values(["Still pending", "Franchise"], ascending=[False, True],
                                         key=lambda s: s.str.casefold() if s.dtype == object else s
                                         ).reset_index(drop=True)
    if not out.empty:
        out.loc[len(out)] = ["Total"] + [int(out[c].sum()) for c in out.columns[1:]]
    return out


def to_excel(df: pd.DataFrame) -> bytes:
    wb = Workbook()
    summary = summary_table(df)
    ws = wb.active
    ws.title = "Summary"
    _write(ws, list(summary.columns), summary.values.tolist(), [34] + [18] * (len(summary.columns) - 1))
    for title, mask in (("Still Pending", df["Result"] == STILL),
                        ("Closed", df["Result"].isin([CLOSED, GONE])),
                        ("All Promises", df["Result"].notna())):
        ws = wb.create_sheet(title)
        part = df[mask]
        _write(ws, COLUMNS, part.values.tolist(), WIDTHS)
        ws.auto_filter.ref = ws.dimensions
        ws.freeze_panes = "A2"
        for r in range(2, ws.max_row + 1):                      # ticket numbers stay text
            ws.cell(r, 2).number_format = "@"
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _read(st, files, label):
    calls, problems = read_reports([(f.name, f.getvalue()) for f in files])
    for m in problems:
        st.warning(f"{label}: {m}")
    return calls


def render_promise_check(st) -> None:
    a, b = st.columns(2)
    old_files = a.file_uploader("1. Yesterday's remarks sheet(s)", type=["xlsx", "xlsm", "xls", "csv"],
                                accept_multiple_files=True, key="promise_old")
    new_files = b.file_uploader("2. Today's remarks sheet(s)", type=["xlsx", "xlsm", "xls", "csv"],
                                accept_multiple_files=True, key="promise_new")
    if not old_files or not new_files:
        st.info("Upload yesterday's and today's remarks sheets (several franchise files can be selected together).")
        return
    old, new = _read(st, old_files, "Yesterday"), _read(st, new_files, "Today")
    if not old or not new:
        return
    today = pd.Timestamp(st.date_input("Today's date", value=datetime.now().date(), key="promise_today"))
    with st.expander("What counts as a promise to close (change if needed)", expanded=False):
        keywords = {label: st.text_input(label, text, key=f"promise_kw_{E.norm(label)}")
                    for label, text in DEFAULT_KEYWORDS.items()}
        use_etc = st.checkbox("Also count calls whose ETC date in yesterday's sheet is today or earlier",
                              value=True, key="promise_etc")
        st.caption("Words are matched whole, ignoring capitals, in yesterday's remark. “tomorrow” and “today” are "
                   "treated as promises because the remark was written the day before.")
    df = compare(old, new, keywords, today, use_etc)
    n_old_remarks = sum(1 for r in old.values() if (r.get("Remarks") or "").strip())
    if n_old_remarks == 0:
        st.warning("No remarks were found in yesterday's sheet(s). Check that a 'Remarks' column exists.")
    if df.empty:
        st.info("No call in yesterday's remarks promised a closure.")
        return
    still = df[df["Result"] == STILL]
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Promised to close", len(df))
    m2.metric("Still pending today", len(still))
    m3.metric("No remark update", int((still["Remark changed?"] == "No").sum()))
    m4.metric("Closed", int(df["Result"].isin([CLOSED, GONE]).sum()))
    if (df["Result"] == UNKNOWN).any():
        st.caption(f"{int((df['Result'] == UNKNOWN).sum())} call(s) belong to franchises that have no file in today's "
                   "upload, so their status is unknown.")
    st.dataframe(summary_table(df), hide_index=True, use_container_width=True)
    options = sorted(still["Franchise"].unique(), key=str.casefold)
    chosen = st.multiselect("Select franchises (leave empty for all)", options, key="promise_franchises")
    view = still[still["Franchise"].isin(chosen)] if chosen else still
    st.markdown("**Calls that were supposed to close but are still pending**")
    st.dataframe(view, hide_index=True, use_container_width=True)
    st.download_button("↓  Download Excel", data=to_excel(df),
                       file_name=f"promise_check_{today:%Y-%m-%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="promise_download")

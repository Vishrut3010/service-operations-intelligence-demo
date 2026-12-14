"""Franchise Consolidation: upload every franchise's pending sheet (with remarks) and download one workbook
with a tab per category. Stand-alone add-on: reads only the files uploaded in its own tab."""
from __future__ import annotations

import io
import os
import re
from datetime import date, datetime

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.hyperlink import Hyperlink

import service_ops_engine_v3 as E
from pending_followup import GREEN, _bounds, _find_header, _ticket

CLOSING, SPARE, APPT = "Closing Today", "Spare Pending", "Customer Appointment"
APPROVAL, UNREACHED = "Approval - Escalation", "Not Reachable"
OTHERS, BLANK, CLOSED = "Others", "No Remarks", "Closed"
CLOSING_2, CLOSING_4 = "Closing Today >2 days", "Closing Today >4 days"
REMAIN_2, REMAIN_4 = "Remaining >2 days", "Remaining >4 days"
CATEGORIES = [CLOSING, SPARE, APPT, APPROVAL, UNREACHED, OTHERS, BLANK]

# ---------------------------------------------------------------- spelling correction
VOCAB = ("spare pending closing close closed today tomorrow cancel cancellation duplicate field route "
         "appointment customer approval estimate awaited company trainer warehouse received available "
         "verification motor harness bearing panel solve solved escalation reachable responding switched").split()
ALIASES = {"feild": "field", "fild": "field", "fiel": "field", "spair": "spare", "spar": "spare", "sper": "spare", "spears": "spare", "spares": "spare",
           "cal": "call", "coll": "call", "appt": "appointment", "tmrw": "tomorrow", "parts": "part"}
KEEP = {"space", "share", "filed", "closet", "lose", "drain"}   # real words: never "correct" these


def _distance(a: str, b: str) -> int:
    """Edit distance where two swapped letters count as one mistake."""
    d = [[i + j if i * j == 0 else 0 for j in range(len(b) + 1)] for i in range(len(a) + 1)]
    for i in range(1, len(a) + 1):
        for j in range(1, len(b) + 1):
            d[i][j] = min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] != b[j - 1]))
            if i > 1 and j > 1 and a[i - 1] == b[j - 2] and a[i - 2] == b[j - 1]:
                d[i][j] = min(d[i][j], d[i - 2][j - 2] + 1)
    return d[-1][-1]


def _fix(word: str) -> str:
    if word in ALIASES:
        return ALIASES[word]
    if word in VOCAB or word in KEEP or len(word) < 4 or not word.isalpha():
        return word
    best, score = word, 99
    for v in VOCAB:
        if len(v) < 5 or v[0] != word[0]:
            continue
        d = _distance(word, v)
        if d <= (2 if len(v) >= 7 else 1) and d < score:
            best, score = v, d
    return best


def normalise(text) -> str:
    return " ".join(_fix(w) for w in re.findall(r"[a-z0-9]+", str(text or "").lower()))


# ---------------------------------------------------------------- categories
PART = r"(\bspare\b|\bpart\b|\bpcb|\bpbd|motor|\bdrum\b|harness|\block\b|\bstock\b|bearing|\bpanel?\b|\bkit\b)"
WAIT = r"(\bpending\b|\bto be\b|\bawaited\b|\bnahi\b|\bnahee\b|\border|\bnot (\w+ )?(available|received)\b|\bstock not\b)"


def classify(remark: str) -> str:
    t = normalise(remark)
    has = lambda pattern: re.search(pattern, t) is not None
    if not t:
        return BLANK
    later = has(r"\b(tomorrow|next week|avse)\b") or has(r"\b\d{1,2} \d{1,2} (20)?\d\d\b")
    if has(r"\bcancel"):
        return APPT if later and has(r"\b(customer|appointment|avse)\b") else CLOSING
    if has(r"\bduplicate\b"):
        return CLOSING
    if has(r"\b(not|cant|cannot|wont) (be )?(clos\w+|solved?|ok)\b"):
        return SPARE if has(PART) and has(WAIT) else OTHERS
    arrived = has(r"\bwith (\w+ )?spare\b|\b(spare|part) (is )?(available|received)\b")
    if has(r"\b(approval|escalation|ho office)\b|\btalk with (trainer|company)\b"):
        return APPROVAL
    if not arrived and ((has(PART) and has(WAIT)) or has(r"^(pbd|pcb) ?\d+$")):
        return SPARE
    if has(r"\bnot (reachable|responding|picking|lifting)\b|\bswitched off\b|\bno response\b"):
        return UNREACHED
    if has(r"\b(appointment|rescheduled|postponed?|out of station|tomorrow|next week)\b"):
        return CLOSING if has(r"\btoday\b") else APPT
    if arrived or has(r"\b(on|in|at) (the )?(field|route)\b|\b(today|clos\w+|solved?|done)\b|\bmachine ok\b|\bdemo ok\b"):
        return CLOSING
    return OTHERS


def _from_pending_reason(reason: str) -> str:
    """Used only when the Remarks cell is blank."""
    r = E.norm(reason)
    if "sparesnotavailable" in r:
        return SPARE
    if "appointment" in r:
        return APPT
    if "cancel" in r:
        return CLOSING
    return BLANK


# ---------------------------------------------------------------- reading the uploads
def franchise_from_name(filename: str) -> str:
    stem = os.path.splitext(os.path.basename(filename))[0]
    stem = re.sub(r"(?i)^pending[_ ]*franchise[_ ]*", "", stem)
    stem = re.sub(r"[_ ]*\d{4}-\d{2}-\d{2}.*$", "", stem)
    return re.sub(r"[_ ]+", " ", stem).strip() or filename


def _text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


FIELDS = {"Days Old": "daysold", "Repeat Call": "repeatcall", "Customer Name": "customername",
          "Model": "model", "Technician Name": "technicianname", "Pending Reason": "pendingreason",
          "Remarks": "remarks", "Part": "column1", "Part Code": "column2", "Order No": "column3",
          "Order Date": "column4", "Indent Generated": "indentgenerated"}
# New "Aged >2 Days" sheets carry named indent columns; older sheets used Column1..Column4.
ALT_KEYS = {"Part Code": "partcode", "Order Date": "indentdate"}


def read_sheets(files) -> tuple:
    """files = [(name, bytes)]. Returns ({ticket: record}, [problems])."""
    calls, problems = {}, []
    for name, raw in files:
        try:
            wb = load_workbook(io.BytesIO(raw), data_only=True)
        except Exception as exc:
            problems.append(f"{name}: could not be opened ({type(exc).__name__}).")
            continue
        found = 0
        for ws in wb.worksheets:
            header = _find_header(ws)
            if not header:
                continue
            row0, tcol = header
            first, last, end = _bounds(ws, row0, tcol)
            heads = {E.norm(c.value): c.column for c in ws[row0] if c.value is not None}
            fcol = heads.get("franchisename") or heads.get("frname")
            for r in range(row0 + 1, end + 1):
                ticket = _ticket(ws.cell(r, tcol).value)
                if not ticket:
                    continue
                found += 1
                rec = calls.setdefault(ticket, {"Ticket No": ticket, "Franchise": "", "green": False})
                rec["Franchise"] = rec["Franchise"] or (_text(ws.cell(r, fcol).value) if fcol else "") \
                    or franchise_from_name(name)
                rec["green"] |= str(ws.cell(r, tcol).fill.fgColor.rgb).endswith(GREEN)
                for label, key in FIELDS.items():
                    for k in (ALT_KEYS.get(label), key):
                        if k in heads and not rec.get(label):
                            rec[label] = _text(ws.cell(r, heads[k]).value)
        if not found:
            problems.append(f"{name}: no 'Ticket No' column with calls was found.")
    return calls, problems


def build_tables(calls: dict) -> dict:
    tables = {c: [] for c in CATEGORIES + [CLOSED]}
    for rec in calls.values():
        age = pd.to_numeric(rec.get("Days Old"), errors="coerce")
        rec["Days Old"] = None if pd.isna(age) else int(age)
        remark = rec.get("Remarks", "")
        if rec["green"]:
            category = CLOSED
        elif remark:
            category = classify(remark)
        elif pd.isna(age) or age > 2:
            category = _from_pending_reason(rec.get("Pending Reason", ""))
        else:
            continue                      # new call with no remark: not listed
        tables[category].append(rec)
    for rows in tables.values():
        rows.sort(key=lambda x: (x["Franchise"].casefold(), -(x["Days Old"] or 0)))
    return tables


def summary_frame(tables: dict) -> pd.DataFrame:
    names = sorted({r["Franchise"] for rows in tables.values() for r in rows}, key=str.casefold)
    cols = [c for c in CATEGORIES if tables[c]]          # a category with 0 calls gets no column
    data = []
    for n in names:
        counts = {c: sum(r["Franchise"] == n for r in tables[c]) for c in cols}
        mine = [r for r in tables[CLOSING] if r["Franchise"] == n]
        row = {"Franchise": n}
        for c in cols:
            row[c] = counts[c]
            if c == CLOSING:                     # of the calls closing today: how many are older than 2 / 4 days
                row[CLOSING_2] = sum((r["Days Old"] or 0) > 2 for r in mine)
                row[CLOSING_4] = sum((r["Days Old"] or 0) > 4 for r in mine)
                # still pending after today's closures: every other pending call of that age
                rest = [r for k in CATEGORIES if k != CLOSING for r in tables[k] if r["Franchise"] == n]
                row[REMAIN_2] = sum((r["Days Old"] or 0) > 2 for r in rest)
                row[REMAIN_4] = sum((r["Days Old"] or 0) > 4 for r in rest)
        row["Total pending"] = sum(counts.values())
        if tables[CLOSED]:
            row[CLOSED] = sum(r["Franchise"] == n for r in tables[CLOSED])
        data.append(row)
    df = pd.DataFrame(data)
    if not df.empty:                             # a column that is 0 for every franchise is not shown
        df = df[["Franchise"] + [c for c in df.columns[1:] if df[c].sum() > 0]]
        df.loc[len(df)] = ["Total"] + [int(df[c].sum()) for c in df.columns[1:]]
    return df


# ---------------------------------------------------------------- workbook
BLACK = PatternFill("solid", fgColor="000000")
THIN = Side(style="thin", color="000000")


def _write(ws, headers, rows, widths, total_last=False):
    ws.append(headers)
    for row in rows:
        ws.append(row)
    for line in ws.iter_rows():
        dark = line[0].row == 1 or (total_last and line[0].row == ws.max_row)
        for cell in line:
            if isinstance(cell.value, str):
                cell.data_type = "s"          # typed text is never run as a formula
            cell.border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
            cell.font = Font(name="Arial", bold=dark, color="FFFFFF" if dark else "000000")
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if dark:
                cell.fill = BLACK
    for i, width in enumerate(widths):
        ws.column_dimensions[ws.cell(1, i + 1).column_letter].width = width
    ws.freeze_panes = "B2"


def _link_summary(ws, tables, headers):
    """Every non-zero number in the Summary jumps to the first matching call on its sheet: the franchise's
    first call for a franchise row, the top of the sheet for the Total row. Columns that span categories
    (>2 / >4 days, Total pending) jump to the first sheet that has such a call."""
    older = lambda n: (lambda r: (r["Days Old"] or 0) > n)
    anyone = lambda r: True
    others = [k for k in CATEGORIES if k != CLOSING]
    rules = {c: ([c], anyone) for c in CATEGORIES + [CLOSED]}
    rules.update({CLOSING_2: ([CLOSING], older(2)), CLOSING_4: ([CLOSING], older(4)),
                  REMAIN_2: (others, older(2)), REMAIN_4: (others, older(4)),
                  "Total pending": (CATEGORIES, anyone)})
    last = ws.max_row
    for c, head in enumerate(headers, start=1):
        if head not in rules:
            continue
        cats, test = rules[head]
        for r in range(2, last + 1):
            cell = ws.cell(r, c)
            if not cell.value:
                continue
            name = None if r == last else ws.cell(r, 1).value
            target = None
            for cat in cats:
                for i, rec in enumerate(tables[cat]):
                    if (name is None or rec["Franchise"] == name) and test(rec):
                        target = (cat, 1 if name is None else i + 2)
                        break
                if target:
                    break
            if not target:
                continue
            cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{target[0]}'!A{target[1]}")
            cell.font = Font(name="Arial", bold=(r == last), underline="single",
                             color="FFFFFF" if r == last else "0563C1")


def to_excel(tables: dict) -> bytes:
    wb = Workbook()
    summary = summary_frame(tables)
    ws = wb.active
    ws.title = "Summary"
    _write(ws, list(summary.columns), summary.values.tolist(), [32] + [18] * (len(summary.columns) - 1), True)
    base = ["Franchise", "Days Old", "Repeat Call", "Ticket No", "Customer Name", "Model",
            "Technician Name", "Remarks", "Pending Reason"]
    widths = [28, 10, 12, 15, 26, 24, 22, 48, 34]
    for category in CATEGORIES + [CLOSED]:
        if not tables[category]:                  # no sheet for a category with no calls
            continue
        extra = ["Indent Generated", "Part", "Part Code", "Order No", "Order Date"] if category == SPARE else []
        ws = wb.create_sheet(category)
        _write(ws, base + extra, [[r.get(h, "") for h in base + extra] for r in tables[category]],
               widths + [16, 22, 20, 16, 14][:len(extra)])
        ws.auto_filter.ref = ws.dimensions
        for line in ws.iter_rows(min_row=2):
            if line[2].value == "Yes":
                line[2].fill = PatternFill("solid", fgColor="FF9999")
    _link_summary(wb["Summary"], tables, list(summary.columns))
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ---------------------------------------------------------------- Streamlit tab
def render_pending_consolidation(st) -> None:
    files = st.file_uploader("Franchise pending sheets (select all together)", type=["xlsx", "xlsm"],
                             accept_multiple_files=True, key="consolidation_files")
    if not files:
        return
    calls, problems = read_sheets([(f.name, f.getvalue()) for f in files])
    for message in problems:
        st.warning(message)
    if not calls:
        return
    tables = build_tables(calls)
    st.dataframe(summary_frame(tables), hide_index=True, use_container_width=True)
    st.download_button("↓  Download consolidated Excel", data=to_excel(tables),
                       file_name=f"franchise_consolidation_{datetime.now():%Y-%m-%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="consolidation_download")

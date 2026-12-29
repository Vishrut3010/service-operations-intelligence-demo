from __future__ import annotations

import io
import hashlib
import os
from pathlib import Path

import pandas as pd
import streamlit as st

import matplotlib
matplotlib.use("Agg")

from service_ops_engine_v3 import (
    analyze_reports, parse_report, make_management_png, make_priority_png, scope_analysis,
    make_branch_summary_png, make_group_heatmap_png, make_top_pending_heatmap_png,
    make_sa_productivity_png, build_group_table, drilldown_calls, AGE_THRESHOLDS, EXEC_ALIASES,
    FRANCHISE_ALIASES, find_col, clean_text, _colour_column, _scale_color, _pct, _num, HEADER_FILL,
)

import service_ops_engine_v3 as _engine_module

# Changes whenever the engine file changes, so old cached report images are never reused after an update.
try:
    ENGINE_VERSION = str(int(os.path.getmtime(_engine_module.__file__)))
except Exception:
    ENGINE_VERSION = "0"

APP_TITLE = "Service Operations Intelligence"

st.set_page_config(
    page_title=APP_TITLE,
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# Official logo artwork supplied by the user, embedded so deployment needs no extra asset files.
IFB_LOGO_DATA_URI = "data:image/png;base64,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"

st.markdown(
    """
    <style>
      :root {
        --navy: #172634;
        --navy-2: #223444;
        --ifb-red: #D6424E;
        --ink: #EDF2F7;
        --muted: #B3C0CC;
        --line: #344657;
        --paper: #1A2733;
        --page: #101820;
        --brand-serif: "Rockwell Extra Bold", Rockwell, "Roboto Slab", Georgia, serif;
        --body-sans: Arial, "Helvetica Neue", Helvetica, sans-serif;
      }
      html, body, [data-testid="stAppViewContainer"], [data-testid="stMain"] {
        font-family: var(--body-sans) !important;
        color: var(--ink) !important;
        background: var(--page) !important;
      }
      #MainMenu, footer, header { visibility: hidden; }
      [data-testid="stAppViewContainer"] {
        background: radial-gradient(ellipse at top left, #1B2A37 0%, #101820 58%, #0D141B 100%) !important;
      }
      [data-testid="stMain"] .block-container {
        max-width: 1450px;
        padding-top: 1.65rem;
        padding-bottom: 2.2rem;
      }
      .hero {
        position: relative;
        overflow: hidden;
        display: flex;
        align-items: center;
        gap: 21px;
        min-height: 145px;
        padding: 25px 27px;
        margin-bottom: 22px;
        border: 1px solid #344758;
        border-radius: 19px;
        background: linear-gradient(112deg, #1A2733 0%, #1D2D3B 55%, #243441 100%);
        box-shadow: 0 12px 32px rgba(0, 0, 0, .24);
      }
      .brand-logo {
        position: relative;
        z-index: 2;
        display: block;
        flex: 0 0 auto;
        width: 138px;
        height: auto;
        object-fit: contain;
        border: 1px solid #E6E9EC;
        border-radius: 9px;
        background: #FFFFFF;
        padding: 3px;
      }
      .hero-copy { position: relative; z-index: 2; min-width: 0; }
      .eyebrow {
        margin: 0 0 7px 0;
        color: #FF737B;
        font-family: var(--body-sans);
        font-size: 10px;
        line-height: 1.3;
        font-weight: 800;
        letter-spacing: .16em;
      }
      .hero h1 {
        margin: 0;
        color: #F4F7FA;
        font-family: var(--brand-serif);
        font-size: clamp(23px, 3.5vw, 31px);
        font-weight: 800;
        line-height: 1.12;
        letter-spacing: -.025em;
      }
      .hero p {
        margin: 9px 0 0 0;
        color: #BDCAD4;
        font-family: var(--body-sans);
        font-size: 13px;
        line-height: 1.45;
      }
      .upload-title {
        display: flex;
        align-items: center;
        gap: 11px;
        margin: 2px 0 4px 0;
        color: #F0F4F8;
        font-family: var(--body-sans);
        font-size: 16px;
        font-weight: 750;
      }
      .upload-subtitle {
        margin: 0 0 13px 0;
        color: #AEBCC8;
        font-family: var(--body-sans);
        font-size: 12px;
        line-height: 1.5;
      }
      .upload-symbol {
        width: 33px;
        height: 33px;
        border-radius: 10px;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        color: #FFFFFF;
        background: #3A2730;
        font-size: 18px;
      }
      [data-testid="stForm"] { border: 0; padding: 0; }
      div[data-testid="stFileUploader"] {
        padding: 10px 12px;
        border: 1px dashed #506273;
        border-radius: 14px;
        background: rgba(27, 40, 52, .92) !important;
      }
      div[data-testid="stFileUploader"] section {
        border: 0 !important;
        background: transparent !important;
      }
      div[data-testid="stFileUploader"] section > div,
      div[data-testid="stFileUploaderDropzone"] {
        background: transparent !important;
        color: #EAF0F5 !important;
      }
      div[data-testid="stFileUploader"] button,
      div[data-testid="stFileUploader"] section button,
      div[data-testid="stFileUploaderDropzone"] button,
      div[data-testid="stFileUploaderDropzone"] button[kind="secondary"],
      div[data-testid="stFileUploaderDropzone"] button[data-testid="stBaseButton-secondary"] {
        color: #F5F7FA !important;
        -webkit-text-fill-color: #F5F7FA !important;
        background: #354858 !important;
        border: 1px solid #D6424E !important;
        opacity: 1 !important;
        visibility: visible !important;
        text-shadow: none !important;
        box-shadow: none !important;
      }
      div[data-testid="stFileUploaderDropzone"] button span {
        color: inherit !important;
        -webkit-text-fill-color: inherit !important;
      }
      div[data-testid="stFileUploader"] button:hover,
      div[data-testid="stFileUploader"] section button:hover,
      div[data-testid="stFileUploaderDropzone"] button:hover {
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
        background: #C93642 !important;
        border-color: #F06C75 !important;
      }
      div[data-testid="stFileUploader"] button:focus,
      div[data-testid="stFileUploader"] button:focus-visible,
      div[data-testid="stFileUploaderDropzone"] button:focus,
      div[data-testid="stFileUploaderDropzone"] button:focus-visible {
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
        background: #354858 !important;
        outline: 2px solid rgba(255, 115, 123, .55) !important;
        outline-offset: 2px !important;
      }
      div[data-testid="stDownloadButton"] button {
        width: 100%;
        min-height: 53px;
        white-space: normal;
        border-radius: 12px;
        font-family: var(--body-sans);
        font-size: 13px;
        font-weight: 750;
        border: 1px solid #526170;
        box-shadow: 0 6px 16px rgba(0, 0, 0, .24);
        transition: transform .12s ease, box-shadow .12s ease;
      }
      div[data-testid="stDownloadButton"] button:hover {
        transform: translateY(-1px);
        box-shadow: 0 9px 22px rgba(0, 0, 0, .32);
      }
      div[data-testid="stHorizontalBlock"] > div:first-child div[data-testid="stDownloadButton"] button {
        background: linear-gradient(135deg, #D6424E, #AE2733) !important;
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
      }
      div[data-testid="stHorizontalBlock"] > div:nth-child(2) div[data-testid="stDownloadButton"] button {
        background: linear-gradient(135deg, #354858, #263541) !important;
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
      }
      /* Dark, high-contrast status alerts. */
      [data-testid="stAlert"], div.stAlert, [role="alert"] {
        background: #3A311D !important;
        border: 1px solid #8B7131 !important;
        border-left: 5px solid #E5B94B !important;
        border-radius: 11px !important;
        color: #FFE7A3 !important;
        box-shadow: none !important;
      }
      [data-testid="stAlert"] *, div.stAlert *, [role="alert"] * {
        color: #FFE7A3 !important;
        -webkit-text-fill-color: #FFE7A3 !important;
        text-shadow: none !important;
        opacity: 1 !important;
      }
      [data-testid="stAlert"] svg, div.stAlert svg, [role="alert"] svg {
        color: #F1C75B !important;
        fill: #F1C75B !important;
      }
      div[data-testid="stFileUploader"] small,
      div[data-testid="stFileUploader"] [data-testid="stMarkdownContainer"],
      div[data-testid="stFileUploader"] [data-testid="stMarkdownContainer"] p {
        color: #B8C6D1 !important;
        -webkit-text-fill-color: #B8C6D1 !important;
        opacity: 1 !important;
      }
      .ready-line {
        display: flex;
        align-items: center;
        gap: 9px;
        margin: 20px 0 13px 0;
        padding: 11px 14px;
        border: 1px solid #354858;
        border-radius: 11px;
        background: rgba(30, 45, 58, .9);
        color: #D1DCE5;
        font-family: var(--body-sans);
        font-size: 12px;
        font-weight: 700;
      }
      .ready-dot {
        width: 8px;
        height: 8px;
        border-radius: 50%;
        background: #54C18B;
        box-shadow: 0 0 0 4px rgba(84,193,139,.13);
      }
      /* Persistent dark tab navigation with high contrast in every state. */
      div[data-testid="stRadio"] div[role="radiogroup"] {
        display: flex !important;
        flex-wrap: nowrap !important;
        align-items: stretch !important;
        gap: 8px !important;
        width: 100% !important;
        box-sizing: border-box !important;
        overflow-x: auto !important;
        scrollbar-width: none !important;
        padding: 6px !important;
        margin: 6px 0 14px 0 !important;
        background: #151F29 !important;
        border: 1px solid #344657 !important;
        border-radius: 14px !important;
      }
      div[data-testid="stRadio"] div[role="radiogroup"] > div[data-baseweb="radio"] {
        flex: 1 1 auto !important;
        min-width: max-content !important;
        margin: 0 !important;
        padding: 0 !important;
        border: 0 !important;
        background: transparent !important;
      }
      div[data-testid="stRadio"] div[role="radiogroup"] label[data-baseweb="radio"],
      div[data-testid="stRadio"] div[role="radiogroup"] > div[data-baseweb="radio"] label,
      div[data-testid="stRadio"] div[role="radiogroup"] > label,
      div[data-testid="stRadio"] div[role="radiogroup"] label {
        box-sizing: border-box !important;
        width: 100% !important;
        min-height: 40px !important;
        display: flex !important;
        align-items: center !important;
        justify-content: center !important;
        margin: 0 !important;
        padding: 8px 16px !important;
        border: 1px solid #405465 !important;
        border-radius: 10px !important;
        background: #243442 !important;
        color: #E9F0F5 !important;
        -webkit-text-fill-color: #E9F0F5 !important;
        opacity: 1 !important;
        cursor: pointer !important;
      }
      div[data-testid="stRadio"] div[role="radiogroup"] label *,
      div[data-testid="stRadio"] div[role="radiogroup"] label p,
      div[data-testid="stRadio"] div[role="radiogroup"] label span,
      div[data-testid="stRadio"] div[role="radiogroup"] label div,
      div[data-testid="stRadio"] div[role="radiogroup"] label [data-testid="stMarkdownContainer"] {
        color: inherit !important;
        -webkit-text-fill-color: inherit !important;
        opacity: 1 !important;
        text-shadow: none !important;
        font-weight: 800 !important;
      }
      div[data-testid="stRadio"] div[role="radiogroup"] label > div:first-child { display: none !important; }
      div[data-testid="stRadio"] div[role="radiogroup"] label > div:not(:has([data-testid="stMarkdownContainer"])),
      div[data-testid="stRadio"] div[role="radiogroup"] label input { display: none !important; }
      div[data-testid="stRadio"] div[role="radiogroup"] > div[data-baseweb="radio"]:has(input:checked) label,
      div[data-testid="stRadio"] div[role="radiogroup"] label:has(input:checked),
      div[data-testid="stRadio"] div[role="radiogroup"] label[aria-checked="true"] {
        background: #C93642 !important;
        border-color: #F06C75 !important;
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
        box-shadow: 0 3px 12px rgba(214,66,78,.24) !important;
      }
      div[data-testid="stRadio"] div[role="radiogroup"] > div[data-baseweb="radio"]:has(input:checked) label *,
      div[data-testid="stRadio"] div[role="radiogroup"] label:has(input:checked) *,
      div[data-testid="stRadio"] div[role="radiogroup"] label[aria-checked="true"] * {
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
      }
      div[data-testid="stRadio"] div[role="radiogroup"] label:hover:not(:has(input:checked)) {
        background: #354858 !important;
        border-color: #D6424E !important;
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
      }
      div[data-testid="stRadio"] div[role="radiogroup"] label:hover:not(:has(input:checked)) * {
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
      }
      div[data-testid="stRadio"] div[role="radiogroup"] label p {
        margin: 0 !important;
        font-size: 14px !important;
        line-height: 1.25 !important;
        white-space: nowrap !important;
        word-break: keep-all !important;
        overflow-wrap: normal !important;
        text-align: center !important;
      }
      div[data-testid="stRadio"] div[role="radiogroup"] input:focus-visible + div {
        outline: 2px solid #FF737B !important;
        outline-offset: 2px !important;
      }
      [data-testid="stSelectbox"] label,
      [data-testid="stMultiSelect"] label,
      [data-testid="stFileUploader"] label {
        color: #E7EDF3 !important;
        -webkit-text-fill-color: #E7EDF3 !important;
        font-weight: 750 !important;
      }
      [data-testid="stSelectbox"] div[data-baseweb="select"] > div,
      [data-testid="stMultiSelect"] div[data-baseweb="select"] > div {
        background: #1D2B37 !important;
        border-color: #4A5D6D !important;
        color: #EDF2F7 !important;
      }
      [data-testid="stSelectbox"] div[data-baseweb="select"] *,
      [data-testid="stMultiSelect"] div[data-baseweb="select"] * {
        color: #EDF2F7 !important;
        -webkit-text-fill-color: #EDF2F7 !important;
      }
      [data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] *,
      [data-testid="stMarkdownContainer"], [data-testid="stMarkdownContainer"] p,
      .stMarkdown, .stMarkdown p, .stText, label {
        color: #D5DEE6;
      }
      [data-testid="stExpander"] {
        background: #192631 !important;
        border: 1px solid #344657 !important;
        border-radius: 10px !important;
      }
      [data-testid="stExpander"] summary,
      [data-testid="stExpander"] summary * { color: #EAF0F5 !important; }
      /* The heatmap grid can leave a floating cell preview (e.g. a red "15" box) on top of the calls pop-up.
         While a dialog is open, hide that grid overlay layer and keep the dialog above everything else. */
      body:has([data-testid="stDialog"]) #portal .gdg-clip-region,
      body:has([data-testid="stDialog"]) #portal .gdg-style,
      body:has([data-testid="stDialog"]) #portal [class*="gdg-"],
      body:has(div[role="dialog"]) #portal .gdg-clip-region,
      body:has(div[role="dialog"]) #portal .gdg-style,
      body:has(div[role="dialog"]) #portal [class*="gdg-"] {
        display: none !important;
        visibility: hidden !important;
      }
      [data-testid="stDialog"], div[role="dialog"] { z-index: 1000050 !important; }
      @media (max-width: 760px) {
        [data-testid="stMain"] .block-container { padding-left: 1rem; padding-right: 1rem; }
        .hero { padding: 20px 16px; gap: 13px; min-height: 126px; }
        .brand-logo { width: 105px; }
        .hero h1 { font-size: 22px; }
        .hero p { font-size: 12px; }
        div[data-testid="stRadio"] div[role="radiogroup"] { gap: 5px !important; padding: 5px !important; }
        div[data-testid="stRadio"] div[role="radiogroup"] label { padding: 7px 11px !important; min-height: 38px !important; }
        div[data-testid="stRadio"] div[role="radiogroup"] label p { font-size: 11px !important; }
      }
    </style>
    <div class="hero">
      <img class="brand-logo" src="IFB_LOGO_HTML_PLACEHOLDER" alt="IFB — Set yourself free" />
      <div class="hero-copy">
        <div class="eyebrow">BRANCH SERVICE OPERATIONS</div>
        <h1>Service Operations Intelligence</h1>
      </div>
    </div>
    """.replace("IFB_LOGO_HTML_PLACEHOLDER", IFB_LOGO_DATA_URI),
    unsafe_allow_html=True,
)

# Upload-time box; filled in further down once the reports are known.
upload_time_slot = st.empty()

st.markdown(
    """
    <div class="upload-title"><span class="upload-symbol">↑</span> Upload your reports</div>
    <div class="upload-subtitle">Upload the Pending Calls, Soft Closure and Customer Satisfaction (CSS) reports. Calls Registered is not needed.</div>
    """,
    unsafe_allow_html=True,
)

# Inside a form the app analyses once, when "Load reports" is pressed. Without it, every file that finished
# uploading re-ran the whole parse + analysis on a partial set of files, which made uploads feel slow.
with st.form("upload_form"):
    uploaded = st.file_uploader(
        "Choose Excel or CSV files",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
        label_visibility="collapsed",
        help="Select several reports together, including hourly snapshots.",
    )
    st.form_submit_button("Load reports", type="primary", use_container_width=True)

def read_csv_report(filename: str, data: bytes, order: int) -> dict:
    df = pd.read_csv(io.BytesIO(data), dtype=object)
    from service_ops_engine_v3 import _classify

    report_type = _classify(df)
    # CSV exports sometimes have overlapping columns; use the supplied report name
    # to disambiguate a Soft Closure export from Calls Registered.
    name_hint = filename.casefold().replace("_", " ").replace("-", " ")
    if "soft closure" in name_hint or "soft_closure" in filename.casefold():
        report_type = "soft_closure"
    if report_type == "unknown":
        raise ValueError("The CSV columns do not match a supported report type.")
    snapshot_dt = pd.Timestamp.now().floor("min")
    return {
        "filename": filename,
        "bytes": len(data),
        "report_type": report_type,
        "df": df,
        "header_row_excel": 1,
        "metadata": "CSV report (date range not embedded)",
        "period_start": None,
        "period_end": None,
        "snapshot_dt": snapshot_dt,
        "snapshot_source": "upload time fallback (CSV has no embedded export timestamp)",
        "upload_order": order,
        "rows": len(df),
    }


def parse_uploaded_files(files) -> tuple[list[dict], list[str]]:
    reports: list[dict] = []
    errors: list[str] = []
    for idx, file in enumerate(files):
        try:
            raw = file.getvalue()
            if file.name.lower().endswith(".csv"):
                parsed = read_csv_report(file.name, raw, idx)
            else:
                parsed = parse_report(file.name, raw, idx)
            reports.append(parsed)
        except Exception as exc:
            errors.append(f"{file.name}: {exc}")
    return reports, errors
@st.cache_resource(show_spinner=False, max_entries=2, ttl=7200)
def cached_parse_reports(fingerprint: str, _files):
    """Parse each uploaded file once. Keyed by a short fingerprint (the file bytes are never re-hashed or
    copied on a rerun), and the same objects are handed back instantly."""
    file_items = tuple((f.name, f.getvalue()) for f in _files)

    def _one(args):
        idx, (filename, raw) = args
        try:
            if filename.lower().endswith(".csv"):
                return idx, read_csv_report(filename, raw, idx), None
            return idx, parse_report(filename, raw, idx), None
        except Exception as exc:
            return idx, None, f"{filename}: {type(exc).__name__}: {exc}"

    from concurrent.futures import ThreadPoolExecutor
    jobs = list(enumerate(file_items))
    workers = max(1, min(len(jobs), (os.cpu_count() or 2), 8))
    if workers > 1:
        with ThreadPoolExecutor(max_workers=workers) as pool:
            results = list(pool.map(_one, jobs))
    else:
        results = [_one(j) for j in jobs]
    reports = [r for _, r, e in results if r is not None]
    errors = [e for _, r, e in results if e is not None]
    return reports, errors


def report_period_end_date(report: dict):
    end = report.get("period_end")
    if end is not None and not pd.isna(end):
        return pd.Timestamp(end).date()
    return pd.Timestamp(report.get("snapshot_dt")).date()


def has_reliable_export_timestamp(report: dict) -> bool:
    return str(report.get("snapshot_source", "")).strip().lower() == "timestamp in filename"


def report_choice_label(report: dict) -> str:
    period_start = report.get("period_start")
    period_end = report.get("period_end")
    if period_start is not None and period_end is not None:
        period_text = f"{pd.Timestamp(period_start):%d %b} – {pd.Timestamp(period_end):%d %b %Y}"
    else:
        period_text = f"Period not embedded · {report_period_end_date(report):%d %b %Y} inferred from export/upload"
    if has_reliable_export_timestamp(report):
        time_text = f"exported {pd.Timestamp(report['snapshot_dt']):%d %b %Y %H:%M:%S}"
    else:
        time_text = "export time not present in filename"
    return f"{report['filename']} · {period_text} · {time_text} · {report.get('rows', 0):,} rows"


def latest_candidates_for_type(reports: list[dict], report_type: str, cutoff_date=None):
    """Return best automatic choice, latest-date candidates and ambiguity flag."""
    eligible = [r for r in reports if r.get("report_type") == report_type and
                (cutoff_date is None or report_period_end_date(r) <= cutoff_date)]
    if not eligible:
        return None, [], False
    latest_date = max(report_period_end_date(r) for r in eligible)
    candidates = [r for r in eligible if report_period_end_date(r) == latest_date]
    if len(candidates) == 1:
        return candidates[0], candidates, False
    # If every candidate has a real filename timestamp and those timestamps differ,
    # choose the newest timestamp automatically. Date-range-end placeholders and upload
    # times are not treated as reliable export timestamps.
    all_precise = all(has_reliable_export_timestamp(r) for r in candidates)
    distinct_timestamps = len({str(r.get("snapshot_dt")) for r in candidates}) == len(candidates)
    if all_precise and distinct_timestamps:
        chosen = max(candidates, key=lambda r: pd.Timestamp(r["snapshot_dt"]))
        return chosen, candidates, False
    # Same reporting end date with missing/identical export time is genuinely ambiguous.
    # Require a human choice instead of relying on upload order or row count.
    default = sorted(candidates, key=lambda r: (str(r.get("filename", "")).casefold(), int(r.get("upload_order", 0))))[0]
    return default, candidates, True


@st.cache_resource(show_spinner=False, max_entries=3, ttl=7200)
def cached_analyze_selected(fingerprint: str, _files,
                           selected_orders_tuple: tuple[tuple[str, int], ...],
                           analysis_date_text: str):
    reports, errors = cached_parse_reports(fingerprint, _files)
    selected_orders = {str(k): int(v) for k, v in selected_orders_tuple}
    try:
        from datetime import date as _date
        base_analysis = analyze_reports(reports, _date.fromisoformat(analysis_date_text),
                                        selected_report_orders=selected_orders)
        status_message = ""
    except Exception as exc:
        base_analysis = None
        status_message = ("Could not analyse the reports. Check the uploaded file formats and try again. "
                          f"Details: {type(exc).__name__}: {exc}")
    return reports, errors, base_analysis, status_message


def safe_filename(value: str) -> str:
    import re
    text = re.sub(r"[^A-Za-z0-9_-]+", "_", str(value)).strip("_")
    return text[:70] or "selected"


def get_scoped_analysis(base_analysis: dict, scope_mode: str, selection: str = "") -> dict:
    """Memoize scoped analysis within this browser session for faster tab switching."""
    fingerprint = st.session_state.get("_upload_fingerprint", "no_upload")
    cache = st.session_state.setdefault("_scoped_analysis_cache", {})
    key = (fingerprint, scope_mode, selection)
    if key in cache:
        return cache[key]
    import time as _t
    _t0 = _t.perf_counter()
    result = scope_analysis(base_analysis, scope_mode, selection)
    st.session_state.setdefault("_timings", {})[f"scope {scope_mode}"] = round(_t.perf_counter() - _t0, 2)
    cache[key] = result
    # Bound session memory when executives move through many franchises.
    while len(cache) > 8:
        cache.pop(next(iter(cache)))
    return result


REPORT_LABELS = {
    "executive": "Executive-wise Heatmap",
    "franchise": "Franchise-wise Heatmap",
    "top": "Top Pending Calls (Heatmap)",
    "management": "Management Summary",
    "priority": "Oldest Pending Calls",
    "sa": "SA Productivity",
    "closure": "Closure Progress",
}


def _build_report_png(key: str, va: dict, show_coverage: bool) -> bytes:
    import time as _t
    _t0 = _t.perf_counter()
    try:
        return _build_report_png_inner(key, va, show_coverage)
    finally:
        st.session_state.setdefault("_timings", {})[f"draw {key}"] = round(_t.perf_counter() - _t0, 2)


def _build_report_png_inner(key: str, va: dict, show_coverage: bool) -> bytes:
    if key == "priority":
        return make_priority_png(va)
    if key == "management":
        if va.get("scope_mode", "branch") == "branch":
            return make_branch_summary_png(va, show_coverage=show_coverage)
        return make_management_png(va)
    if key == "top":
        return make_top_pending_heatmap_png(va)
    if key == "sa":
        return make_sa_productivity_png(va)
    if key == "closure":
        from closure_progress import make_closure_progress_png
        return make_closure_progress_png(va)
    return make_group_heatmap_png(va, key, show_coverage=show_coverage)



_DIALOG = getattr(st, "dialog", None) or getattr(st, "experimental_dialog", None)


_POPUP_COLUMNS = [("Ticket No", "Ticket"), ("Days Old", "Days"), ("Customer Name", "Customer"),
                  ("Franchise Name", "Franchise"), ("Service Executive Name", "Executive"),
                  ("Technician Name", "Technician"), ("Call Type", "Call Type"), ("Status", "Status")]


def _show_calls_popup(title: str, calls: pd.DataFrame, group: str, key: str) -> None:
    """Small pop-up: just the essentials of each call."""
    skip = "Service Executive Name" if group == "executive" else "Franchise Name"   # already shown by the row clicked
    present = [(src, label) for src, label in _POPUP_COLUMNS if src in calls.columns and src != skip]
    table = pd.DataFrame({label: calls[src].map(clean_text) for src, label in present})

    def body() -> None:
        height = min(40 + 35 * max(len(table), 1), 420)
        st.dataframe(table, use_container_width=True, hide_index=True, height=height)

    shown_title = f"{title} ({len(table):,})"
    if _DIALOG is None:                                 # very old Streamlit: show inline instead
        st.subheader(shown_title)
        body()
        return
    try:
        _DIALOG(shown_title, width="large")(body)()
    except TypeError:
        _DIALOG(shown_title)(body)()


def render_interactive_heatmap(va: dict, group: str, view_key: str, name_suffix: str, show_coverage: bool) -> None:
    """The heatmap as ONE native table element (instant to draw). Click a number to open its calls."""
    gt_cache = st.session_state.setdefault("_group_table_cache", {})
    gt_key = (st.session_state.get("_upload_fingerprint", "no_upload"), view_key, name_suffix, group,
              int(va.get("current_unique_tickets", 0)), ENGINE_VERSION)
    if gt_key not in gt_cache:
        gt_cache[gt_key] = build_group_table(va, group)
        while len(gt_cache) > 6:
            gt_cache.pop(next(iter(gt_cache)))
    table = gt_cache[gt_key]
    rows, total, day = table["rows"], table["total"], table["closure_day"]
    name = "Executive" if group == "executive" else "Franchise"
    spec = [(k, f">{t} Days", False, _num, t) for k, t in AGE_THRESHOLDS]
    spec.append(("pending", "Total Pending", False, _num, None))
    spec.append(("closures", f"Closures {day:%d/%m}", True, _num, "n/a"))
    spec.append(("css_pct", "CSS %", True, _pct, "n/a"))
    if show_coverage:
        spec.append(("coverage", "Coverage", True, _pct, "n/a"))
    heads = [name] + [h for _, h, _, _, _ in spec]

    # Build the display table and its colours once per table (cached with the group table).
    view_cache = st.session_state.setdefault("_table_view_cache", {})
    vkey = (gt_key, bool(show_coverage))
    if vkey not in view_cache:
        fills = {k: _colour_column([r.get(k) for r in rows], good) for k, _, good, _, _ in spec}
        all_rows = list(rows) + [total]
        data = [[r["label"]] + [fmt(r.get(k)) for k, _, _, fmt, _ in spec] for r in all_rows]
        df = pd.DataFrame(data, columns=heads)
        styles = []
        for i, r in enumerate(all_rows):
            is_total = i == len(rows)
            st_row = [f"background-color:{HEADER_FILL};color:#FFFFFF;font-weight:700;text-align:left" if is_total
                      else "text-align:left;color:#1F2328;background-color:#FFFFFF"]
            for k, _, _, _, _ in spec:
                f = HEADER_FILL if is_total else (fills[k][i] if i < len(fills[k]) else None)
                col = "#FFFFFF" if (is_total and f == HEADER_FILL) else "#1F2328"
                st_row.append(f"background-color:{f or '#FFFFFF'};color:{col};text-align:center;"
                              f"font-weight:{700 if is_total else 400}")
            styles.append(st_row)
        styler = df.style.apply(lambda _d: pd.DataFrame(styles, index=df.index, columns=df.columns), axis=None)
        view_cache[vkey] = (df, styler)
        while len(view_cache) > 6:
            view_cache.pop(next(iter(view_cache)))
    df, styler = view_cache[vkey]

    st.caption("Click any call count to open the calls behind it. Each call is counted once, in the age band "
               "it falls in (>2 = 2-3 days, >3 = 3-4 days, >4 = 4-7 days, >7 = over 7 days).")
    height = min(38 + 35 * len(df), 700)
    sel_key = f"hm_sel_{view_key}_{name_suffix}_{group}_{int(show_coverage)}"
    picked = None            # (row position, column header)
    try:
        event = st.dataframe(styler, hide_index=True, use_container_width=True, height=height, key=sel_key,
                             on_select="rerun", selection_mode="single-cell")
        cells = list(getattr(getattr(event, "selection", None), "cells", None) or [])
        if cells:
            r_pos, c_ref = cells[0][0], cells[0][1]
            c_name = c_ref if isinstance(c_ref, str) else (heads[int(c_ref)] if int(c_ref) < len(heads) else None)
            picked = (int(r_pos), c_name)
    except (TypeError, st.errors.StreamlitAPIException):
        # Older Streamlit without cell selection: plain table plus a compact picker.
        st.dataframe(styler, hide_index=True, use_container_width=True, height=height)
        c1, c2 = st.columns([2, 1])
        who = c1.selectbox(name, [r["label"] for r in rows] + ["Grand Total"], key=sel_key + "_who")
        what = c2.selectbox("Column", heads[1:5] + ["Total Pending"], key=sel_key + "_what")
        if st.button("Show calls", key=sel_key + "_go"):
            picked = ((len(rows) if who == "Grand Total" else [r["label"] for r in rows].index(who)), what)

    last_key = sel_key + "_last"
    if picked is None:
        st.session_state.pop(last_key, None)
    elif st.session_state.get(last_key) != picked or not st.session_state.get(last_key + "_shown", True):
        st.session_state[last_key] = picked
        r_pos, c_name = picked
        col_idx = heads.index(c_name) if c_name in heads else 0
        if col_idx >= 1 and r_pos <= len(rows):
            k, _, _, _, threshold = spec[col_idx - 1]
            if threshold != "n/a":
                is_total = r_pos == len(rows)
                label = None if is_total else rows[r_pos]["label"]
                dd_cache = st.session_state.setdefault("_drill_cache", {})
                dd_key = (gt_key, label, threshold)
                if dd_key not in dd_cache:
                    dd_cache[dd_key] = drilldown_calls(va, group, label, threshold)
                    while len(dd_cache) > 20:
                        dd_cache.pop(next(iter(dd_cache)))
                nxt = {t: n for (_, t), (_, n) in zip(AGE_THRESHOLDS, AGE_THRESHOLDS[1:])}
                what_txt = ("Total Pending" if threshold is None else
                            f"older than {threshold} days" + (f" up to {nxt[threshold]}" if threshold in nxt else ""))
                shown = "Grand Total" if is_total else rows[r_pos]["label"]
                _show_calls_popup(f"{shown} · {what_txt}", dd_cache[dd_key], group, sel_key)
    st.caption("Colour scale per column: green = better, red = worse. Total Pending = sum of the age columns "
               "(no call is counted twice).")


# A click on a number only re-runs this table (not the whole page), which keeps it fast.
_FRAGMENT = getattr(st, "fragment", None) or getattr(st, "experimental_fragment", None)
if _FRAGMENT is not None:
    render_interactive_heatmap = _FRAGMENT(render_interactive_heatmap)


def render_top20_table(va: dict, kind: str = "top") -> None:
    """The 20 oldest pending calls as a native, heat-coloured table (Pending Reason and share columns included)."""
    mode = va.get("scope_mode", "branch")
    top = va.get("top20")
    if top is None or top.empty:
        top = va["priorities"].head(20).copy()
    if "Order" not in top.columns:
        top = top.assign(Order=range(1, len(top) + 1))
    if top is None or top.empty:
        st.info("No pending calls to show.")
        return
    cols = [("Order", "No."), ("Ticket No", "Ticket No"), ("Days Old", "Days Old"), ("Customer Name", "Customer Name"),
            ("Franchise Name", "Franchise Name"), ("Service Executive Name", "Service Executive Name"),
            ("Technician Name", "Technician Name"), ("Call Type", "Call Type"), ("Status", "Status")]
    if "Pending Reason" in top.columns and not top["Pending Reason"].map(clean_text).eq("").all():
        cols.append(("Pending Reason", "Pending Reason"))
    if mode == "branch":
        cols.append(("Executive % of Top 20", "Exec. % of Top 20"))
    elif mode == "executive":
        cols.append(("Franchise % of Top 20", "Franchise % of Top 20"))
    if mode == "executive":
        cols = [c for c in cols if c[0] != "Service Executive Name"]
    elif mode == "franchise":
        cols = [c for c in cols if c[0] != "Franchise Name"]
    data = top.head(20)
    table = pd.DataFrame(index=range(len(data)))
    for src, label in [c for c in cols if c[0] in data.columns]:
        vals = []
        for v in data[src].tolist():
            text = clean_text(v)
            if src.endswith("% of Top 20") and text:
                try:
                    text = f"{float(text):.1f}%"
                except (TypeError, ValueError):
                    pass
            vals.append(text)
        table[label] = vals
    # Heatmap colouring (same scale as the other heatmaps): older calls and bigger shares are redder.
    heat = {}
    for src, label in [c for c in cols if c[0] in data.columns]:
        if src == "Days Old" or src.endswith("% of Top 20"):
            nums = pd.to_numeric(data[src], errors="coerce")
            if src == "Days Old":
                heat[label] = [_scale_color(0.0 if pd.isna(v) else float(v), 0.0, 3.0, 7.0, False) for v in nums]
            else:
                heat[label] = _colour_column([None if pd.isna(v) else float(v) for v in nums], False)
    styles = []
    for i in range(len(table)):
        row = []
        for label in table.columns:
            fill = (heat.get(label) or [None] * len(table))[i]
            centred = label in {"No.", "Ticket No", "Days Old"} or label.endswith("% of Top 20")
            row.append(f"background-color:{fill or '#FFFFFF'};color:#1F2328;"
                       f"text-align:{'center' if centred else 'left'};font-weight:{700 if label == 'No.' else 400}")
        styles.append(row)
    styler = table.style.apply(lambda _d: pd.DataFrame(styles, index=table.index, columns=table.columns), axis=None)
    st.caption("20 oldest pending calls, ordered by call age (oldest first). Colour scale: green = newer, red = older.")
    st.dataframe(styler, hide_index=True, use_container_width=True, height=min(40 + 35 * len(table), 760))


INDENT_COLUMNS = ["Indent Generated", "Part Code", "Indent Date"]
AGED_SHEET, MID_SHEET, OLD_SHEET = "Aged >2 Days", "Aged >4 to 7 Days", "Aged >7 Days"


def _build_scope_excel(va: dict) -> bytes:
    """Excel for the CURRENT selection only (branch / franchise / executive):
    Summary, Aged >2 Days (oldest first) and Current Pending (all, oldest first)."""
    pending = va["priorities"].copy()
    if "Days Old" in pending.columns:
        pending["Days Old"] = pd.to_numeric(pending["Days Old"], errors="coerce").fillna(0).astype(int)
        pending = pending.sort_values("Days Old", ascending=False, kind="stable").reset_index(drop=True)
        aged = pending.loc[pending["Days Old"] > 2].reset_index(drop=True)
    else:
        aged = pending.iloc[0:0].copy()
    if "Order" in pending.columns:
        pending["Order"] = range(1, len(pending) + 1)
    if "Order" in aged.columns:
        aged["Order"] = range(1, len(aged) + 1)

    days = pending["Days Old"] if "Days Old" in pending.columns else pd.Series(dtype=int)

    def _front(df):
        """Days Old and Repeat Call right after Order; drop their duplicate source columns."""
        df = df.copy()
        flag = next((c for c in ("Is Repeat Call", "Repeat Call Flag", "repeatcall flag") if c in df.columns), None)
        if flag:
            df["Repeat Call"] = ["Yes" if clean_text(v).lower() in {"true", "x", "yes", "y", "1"} else "No"
                                 for v in df[flag]]
        drop = [c for c in df.columns
                if (str(c).strip().lower() == "days old" and c != "Days Old" and "Days Old" in df.columns)
                or c in ("Is Repeat Call", "Repeat Call Flag", "repeatcall flag")]
        df = df.drop(columns=drop)
        first = [c for c in ("Order", "Days Old", "Repeat Call", "Ticket No") if c in df.columns]
        return df[first + [c for c in df.columns if c not in first]]

    keep = ["Order", "Days Old", "Repeat Call", "Ticket No", "Franchise Name", "Customer Name", "Call Type",
            "Product", "Model", "Serial Number", "Machine Status", "Technician Name", "Pending Reason", "Status"]
    aged, pending = (d[[c for c in keep if c in d.columns]] for d in (_front(aged), _front(pending)))
    aged, pending = (d.assign(Remarks="") for d in (aged, pending))   # blank column to type in
    for col in INDENT_COLUMNS:                                         # indent entry, >2 days calls only
        aged[col] = ""
    # Two extra age bands cut out of the >2 days calls (the full Aged >2 Days sheet stays as it is).
    age = pd.to_numeric(aged["Days Old"], errors="coerce") if "Days Old" in aged.columns else pd.Series(dtype=float)
    mid = aged.loc[(age > 4) & (age <= 7)].reset_index(drop=True)
    old = aged.loc[age > 7].reset_index(drop=True)
    for band in (mid, old):
        if "Order" in band.columns:
            band["Order"] = range(1, len(band) + 1)
    summary = pd.DataFrame([
        {"Item": "View", "Value": va.get("scope_label", "")},
        {"Item": "Analysis date", "Value": str(va.get("analysis_date", ""))},
        {"Item": "Total pending calls", "Value": int(len(pending))},
        {"Item": "Aged >2 days", "Value": int((days > 2).sum())},
        {"Item": "Aged >3 days", "Value": int((days > 3).sum())},
        {"Item": "Aged >7 days", "Value": int((days > 7).sum())},
        {"Item": "Aged above 4 and up to 7 days", "Value": int(len(mid))},
    ])

    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.utils import get_column_letter

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for name, df in (("Summary", summary), ("Aged >2 Days", aged), (MID_SHEET, mid), (OLD_SHEET, old),
                         ("Current Pending", pending)):
            df = df.rename(columns={"Product": "Machine Category"})      # WM, DW, AC, RF ...
            if df.empty and not len(df.columns):
                df = pd.DataFrame({"Note": ["No calls for this selection."]})
            df.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]
            for c, col in enumerate(df.columns, start=1):
                cell = ws.cell(row=1, column=c)
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="000000")
                cell.alignment = Alignment(wrap_text=True, vertical="center")
                vals = [len(clean_text(v)) for v in df[col].head(500)] if len(df) else []
                ws.column_dimensions[get_column_letter(c)].width = min(max([len(str(col))] + vals) + 2, 45)
            # Heat map on the age cells (same scale as the Top 20 table): green = newer, red = older.
            if name != "Summary":
                for c, col in enumerate(df.columns, start=1):
                    if str(col).strip().lower() != "days old":
                        continue
                    for r, age in enumerate(pd.to_numeric(df[col], errors="coerce"), start=2):
                        if pd.isna(age):
                            continue
                        colour = _scale_color(float(age), 0.0, 3.0, 7.0, False)
                        if colour:
                            ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=colour.lstrip("#"))
            if name in (AGED_SHEET, MID_SHEET, OLD_SHEET) and "Indent Generated" in df.columns:
                from openpyxl.worksheet.datavalidation import DataValidation
                n = max(len(df), 1) + 1
                ic = get_column_letter(df.columns.get_loc("Indent Generated") + 1)
                dc = get_column_letter(df.columns.get_loc("Indent Date") + 1)
                pc = get_column_letter(df.columns.get_loc("Part Code") + 1)
                yn = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
                ws.add_data_validation(yn)
                yn.add(f"{ic}2:{ic}{n}")
                for r in range(2, n + 1):
                    ws[f"{dc}{r}"].number_format = "dd.mm.yyyy"
                    ws[f"{pc}{r}"].number_format = "@"
                for col, width in (("Indent Generated", 16), ("Part Code", 20), ("Indent Date", 14)):
                    ws.column_dimensions[get_column_letter(df.columns.get_loc(col) + 1)].width = width
            if "Remarks" in df.columns:
                ws.column_dimensions[get_column_letter(df.columns.get_loc("Remarks") + 1)].width = 40
            ws.freeze_panes = "A2"
            # Repeat calls marked "Yes" in red.
            if "Repeat Call" in df.columns:
                c = df.columns.get_loc("Repeat Call") + 1
                for r, flag in enumerate(df["Repeat Call"], start=2):
                    if flag == "Yes":
                        ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor="F8696B")
            # Real Excel table (filter/sort buttons), thin black grid, no blue banding.
            last_row = max(len(df) + 1, 2)      # a table needs at least one row under the header
            edge = Side(style="thin", color="000000")
            for row in ws.iter_rows(min_row=1, max_row=last_row, max_col=len(df.columns)):
                for cell in row:
                    cell.border = Border(left=edge, right=edge, top=edge, bottom=edge)
            table = Table(displayName=f"Table{list(writer.sheets).index(name) + 1}",
                          ref=f"A1:{get_column_letter(len(df.columns))}{last_row}")
            table.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False)
            ws.add_table(table)
    return buf.getvalue()


def render_outputs(view_analysis: dict, view_key: str, name_suffix: str = "") -> None:
    if view_analysis["current_unique_tickets"] <= 0:
        st.info("No active pending calls match this selection. Try another franchise or executive.")
        return

    mode = view_analysis.get("scope_mode", "branch")
    options = ["top", "management"]
    if mode in {"branch", "franchise"}:
        options.insert(0, "executive")
    if mode in {"branch", "executive"}:
        options.insert(1 if "executive" in options else 0, "franchise")
    if mode == "franchise":
        options.append("sa")          # SA productivity lives only under the Franchise view
    options.append("closure")         # Closure Progress vs the day's reference report (every tab)

    st.markdown(
        '<div class="ready-line"><span class="ready-dot"></span> Pick a report - it is drawn on demand (under a second)</div>',
        unsafe_allow_html=True,
    )
    pick = st.radio("Report", options, format_func=REPORT_LABELS.get, horizontal=True,
                    key=f"report_pick_{view_key}_{name_suffix}", label_visibility="collapsed")
    show_coverage = st.checkbox("Include coverage column", value=False,
                                key=f"show_cov_{view_key}_{name_suffix}")

    if pick != "closure":   # Closure Progress has its own Excel download
        try:
            st.download_button(
                label="↓  Download as Excel (this selection)",
                data=_build_scope_excel(view_analysis),
                file_name=f"pending_{view_key}{name_suffix}_{view_analysis['analysis_date'].isoformat()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key=f"download_xlsx_{view_key}_{name_suffix}",
            )
        except Exception as exc:
            st.caption(f"Excel download unavailable ({type(exc).__name__}).")

    upload_fingerprint = st.session_state.get("_upload_fingerprint", "no_upload")
    if pick in {"executive", "franchise"}:
        # Live table first (instant). The PNG is only drawn if you ask for it.
        render_interactive_heatmap(view_analysis, pick, view_key, name_suffix, show_coverage)
        png_key = (upload_fingerprint, view_key, name_suffix, str(view_analysis.get("analysis_date", "")),
                   int(view_analysis.get("current_unique_tickets", 0)), pick, bool(show_coverage), ENGINE_VERSION)
        png_cache = st.session_state.setdefault("_report_png_cache", {})
        if png_key in png_cache or st.button("↓  Create PNG to download", key=f"mkpng_{pick}_{view_key}_{name_suffix}"):
            if png_key not in png_cache:
                with st.spinner("Drawing image…"):
                    png_cache[png_key] = _build_report_png(pick, view_analysis, show_coverage)
            st.download_button(
                label=f"↓  Download {REPORT_LABELS[pick]}", data=png_cache[png_key],
                file_name=f"{pick}_{view_key}{name_suffix}_{view_analysis['analysis_date'].isoformat()}.png",
                mime="image/png", use_container_width=True, type="primary",
                key=f"download_{pick}_{view_key}_{name_suffix}")
        return

    if pick == "top":
        # Live table first; the PNG is only drawn if you ask for it.
        render_top20_table(view_analysis)
        png_key = (upload_fingerprint, view_key, name_suffix, str(view_analysis.get("analysis_date", "")),
                   int(view_analysis.get("current_unique_tickets", 0)), pick, False, ENGINE_VERSION)
        png_cache = st.session_state.setdefault("_report_png_cache", {})
        if png_key in png_cache or st.button("↓  Create PNG to download", key=f"mkpng_{pick}_{view_key}_{name_suffix}"):
            if png_key not in png_cache:
                with st.spinner("Drawing image…"):
                    png_cache[png_key] = _build_report_png(pick, view_analysis, False)
            st.download_button(
                label=f"↓  Download {REPORT_LABELS[pick]}", data=png_cache[png_key],
                file_name=f"{pick}_{view_key}{name_suffix}_{view_analysis['analysis_date'].isoformat()}.png",
                mime="image/png", use_container_width=True, type="primary",
                key=f"download_{pick}_{view_key}_{name_suffix}")
        return

    # Only the picked image is drawn; each one is cached for the session so revisits are instant.
    cache_key = (upload_fingerprint, view_key, name_suffix, str(view_analysis.get("analysis_date", "")),
                 int(view_analysis.get("current_unique_tickets", 0)), pick, bool(show_coverage), ENGINE_VERSION)
    image_cache = st.session_state.setdefault("_report_png_cache", {})
    try:
        if cache_key not in image_cache:
            image_cache[cache_key] = _build_report_png(pick, view_analysis, show_coverage)
            while len(image_cache) > 12:
                image_cache.pop(next(iter(image_cache)))
        png = image_cache[cache_key]
    except Exception as exc:
        st.error(f"Could not draw {REPORT_LABELS[pick]} - {type(exc).__name__}: {exc}")
        st.exception(exc)
        # Never leave the page empty: fall back to the original management summary.
        try:
            png = make_management_png(view_analysis)
            pick = "management"
            st.info("Showing the basic Management Summary instead. Please send the error above so the heatmap can be fixed.")
        except Exception as exc2:
            st.error(f"The basic Management Summary also failed - {type(exc2).__name__}: {exc2}")
            return

    st.download_button(
        label=f"↓  Download {REPORT_LABELS[pick]}",
        data=png,
        file_name=f"{pick}_{view_key}{name_suffix}_{view_analysis['analysis_date'].isoformat()}.png",
        mime="image/png",
        use_container_width=True,
        type="primary",
        key=f"download_{pick}_{view_key}_{name_suffix}",
    )
    st.image(png, use_container_width=True)
    if pick == "management":
        from management_mail import render_mail_draft
        render_mail_draft(st, view_analysis, f"{view_key}{name_suffix}")


# The latest file of each report type is picked automatically (no confirmation step).
reports: list[dict] = []
errors: list[str] = []
base_analysis = None
status_message = "Upload at least one Pending Calls report above to populate these views. Supporting Soft Closure and Customer Satisfaction reports can be uploaded alongside it."
report_selection_orders: dict[str, int] = {}
selected_analysis_date = None
period_ambiguities: list[tuple[str, list[dict], int]] = []
upload_fingerprint = "no_upload"

if uploaded:
    # Cheap fingerprint from name + size + Streamlit's own file id; the bytes are hashed only once per upload.
    quick_key = tuple((f.name, f.size, getattr(f, "file_id", "")) for f in uploaded)
    fp_memo = st.session_state.setdefault("_fp_memo", {})
    if quick_key not in fp_memo:
        digest = hashlib.sha256()
        for f in uploaded:
            digest.update(f.name.encode("utf-8", errors="replace"))
            digest.update(hashlib.sha256(f.getvalue()).digest())
        fp_memo.clear()
        fp_memo[quick_key] = digest.hexdigest()
    upload_fingerprint = fp_memo[quick_key]
    st.session_state["_upload_fingerprint"] = upload_fingerprint
    # Remember when this set of files was loaded (IST); reruns of the same upload keep the same time.
    from zoneinfo import ZoneInfo as _ZI_up
    st.session_state.setdefault("_upload_times", {}).setdefault(upload_fingerprint, pd.Timestamp.now(tz=_ZI_up("Asia/Kolkata")))

    import time as _tm_mod
    _t_read = _tm_mod.perf_counter()
    with st.spinner("Reading files…"):
        reports, errors = cached_parse_reports(upload_fingerprint, uploaded)
    st.session_state.setdefault("_timings", {})["read files"] = round(_tm_mod.perf_counter() - _t_read, 2)

    pending_auto, pending_candidates, pending_ambiguous = latest_candidates_for_type(reports, "pending_calls")
    if pending_auto is not None:
        selected_pending = pending_auto
        report_selection_orders["pending_calls"] = int(selected_pending["upload_order"])

        selected_analysis_date = report_period_end_date(selected_pending)
        # Pick the latest available version of each supporting report as of the chosen
        # pending snapshot's report date. Keep all older files loaded for comparisons.
        type_labels = {
            "customer_satisfaction": "Customer Satisfaction",
            "calls_registered": "Calls Registered",
            "soft_closure": "Soft Closure / Productivity",
        }
        for report_type in type_labels:
            auto_choice, _cands, _amb = latest_candidates_for_type(reports, report_type, selected_analysis_date)
            if auto_choice is not None:
                report_selection_orders[report_type] = int(auto_choice["upload_order"])

        _t_an = _tm_mod.perf_counter()
        with st.spinner("Generating reports…"):
            reports, errors, base_analysis, status_message = cached_analyze_selected(
                upload_fingerprint, uploaded, tuple(sorted(report_selection_orders.items())), selected_analysis_date.isoformat()
            )
        st.session_state["_timings"]["analyse"] = round(_tm_mod.perf_counter() - _t_an, 2)
        import gc as _gc
        _gc.collect()                                  # hand back memory from the previous upload

    elif reports:
        status_message = "Files were uploaded, but no Pending Calls report was detected. Please include a Pending Calls report; Soft Closure and Customer Satisfaction files are supporting reports."
    elif errors:
        status_message = "None of the uploaded files could be read. Check the file formats and try again."

    if errors:
        with st.expander("Some files could not be read"):
            for issue in errors:
                st.write(f"- {issue}")

def _fmt_stamp(dt) -> str:
    return f"{dt:%I:%M %p}".lstrip("0") + f" \u00a0·\u00a0 {dt:%d %b %Y} \u00a0·\u00a0 {dt:%A}"


def _render_upload_time(slot) -> None:
    """Heading under the title (IST): when the current set of reports was uploaded."""
    ts = st.session_state.get("_upload_times", {}).get(upload_fingerprint)
    txt = _fmt_stamp(ts) if ts is not None else "No reports uploaded yet"
    slot.markdown(
        f"""
        <div style="margin:2px 0 18px 0;padding:14px 20px;border-radius:14px;
                    background:rgba(255,255,255,.05);border:1px solid rgba(255,255,255,.10);">
          <div style="color:#8FB8DE;font-size:10px;font-weight:800;letter-spacing:.16em;">REPORTS UPLOADED AT</div>
          <div style="color:#F4F7FA;font-size:clamp(20px,3vw,27px);font-weight:800;line-height:1.2;margin-top:4px;">{txt}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


_render_upload_time(upload_time_slot)

view_choice = st.radio(
    "Report view",
    ["Branch", "Franchise", "Executive", "Follow-up", "Consolidation", "AMC", "Closures", "CSS", "NR", "Escalations", "Promise", "Bulk Filter"],
    horizontal=True,
    key="report_view_choice",
    label_visibility="collapsed",
)

if view_choice == "Branch":
    st.caption("Branch-level view · Active pending calls ordered only by Days Old, oldest first.")
    if base_analysis is None:
        st.info(status_message or "Upload a Pending Calls report above to see the reports.")
    else:
        try:
            render_outputs(get_scoped_analysis(base_analysis, "branch"), "branch")
        except Exception as exc:
            st.error(f"Could not generate the branch view - {type(exc).__name__}: {exc}")
            st.exception(exc)

elif view_choice == "Franchise":
    st.caption("Select one franchise to generate a shareable update for its franchise group.")
    if base_analysis is None:
        st.info(status_message)
    else:
        active_queue = base_analysis["priorities"]
        franchise_col = "Franchise Name" if "Franchise Name" in active_queue.columns else None
        franchise_options = sorted(
            {str(v).strip() for v in active_queue[franchise_col].tolist()
             if str(v).strip() and str(v).strip().lower() not in {"nan", "none"}},
            key=str.casefold,
        ) if franchise_col else []
        if not franchise_options:
            st.warning("No franchise names were found in the active pending-call report.")
        else:
            selected_franchise = st.selectbox(
                "Select franchise", franchise_options, key="selected_franchise", label_visibility="visible"
            )
            try:
                franchise_analysis = get_scoped_analysis(base_analysis, "franchise", selected_franchise)
                st.caption(
                    f"{franchise_analysis['current_unique_tickets']:,} active pending tickets · "
                    f"{franchise_analysis['scope_summary']['aged_over_2']:,} aged over 2 days · "
                    f"{franchise_analysis['scope_summary']['aged_7_plus']:,} aged 7+ days"
                )
                st.caption(
                    "Daily Service Ambassador productivity counts distinct resolved/closed tickets "
                    "with a valid closure timestamp on today's date; target is 6 calls per observed SA."
                )
                render_outputs(franchise_analysis, "franchise", safe_filename(selected_franchise))
            except Exception as exc:
                st.error(f"Could not generate the selected franchise view ({type(exc).__name__}). Try clearing/re-uploading the source reports, or check the app logs for details.")

elif view_choice == "Follow-up":
    st.caption("Calls in your old sheet that are no longer pending are filled green.")
    if base_analysis is None:
        st.info(status_message or "Upload a Pending Calls report above first.")
    else:
        try:
            from pending_followup import render_pending_followup
            render_pending_followup(st, base_analysis)
            import closure_progress as _cp_follow
            _cp_follow.resolve_baseline(base_analysis)   # keeps the day's reference saving as before
        except Exception as exc:
            st.error(f"Pending Follow-up is unavailable ({type(exc).__name__}: {exc})")

elif view_choice == "Consolidation":
    st.caption("Upload all franchise pending sheets to get one Excel with a tab for each remark category.")
    try:
        from pending_consolidation import render_pending_consolidation
        render_pending_consolidation(st)
        if base_analysis is not None:
            import closure_progress as _cp_cons
            _cp_cons.resolve_baseline(base_analysis)   # keeps the day's reference saving as before
    except Exception as exc:
        st.error(f"Franchise Consolidation is unavailable ({type(exc).__name__}: {exc})")

elif view_choice == "AMC":
    st.caption("Upload the service-contract export, select your franchises and get their AMC details.")
    try:
        from amc_details import render_amc_details
        render_amc_details(st, base_analysis)
    except Exception as exc:
        st.error(f"AMC Details is unavailable ({type(exc).__name__}: {exc})")

elif view_choice == "Closures":
    st.caption("Select franchises to see calls closed in 9 AM–1 PM, 1 PM–4 PM and 4 PM–8 PM, with the total.")
    if base_analysis is None:
        st.info(status_message or "Upload a Pending Calls report and a Soft Closure report above first.")
    else:
        try:
            from closure_slots import render_closure_slots
            render_closure_slots(st, base_analysis)
            import closure_progress as _cp_slots
            _cp_slots.resolve_baseline(base_analysis)   # keeps the day's reference saving as before
        except Exception as exc:
            st.error(f"Closures by Time is unavailable ({type(exc).__name__}: {exc})")

elif view_choice == "Escalations":
    st.caption("Escalated calls, franchise-wise and executive-wise, split into Installation and Service calls.")
    if base_analysis is None:
        st.info(status_message or "Upload a Pending Calls report above first.")
    else:
        try:
            from escalation_calls import render_escalation_calls
            render_escalation_calls(st, base_analysis)
        except Exception as exc:
            st.error(f"Escalations is unavailable ({type(exc).__name__}: {exc})")

elif view_choice == "Promise":
    st.caption("Upload yesterday's and today's remarks sheets to see the calls that were promised to close "
               "(cancel, on field, will close ...) but are still pending.")
    try:
        from promise_check import render_promise_check
        render_promise_check(st)
    except Exception as exc:
        st.error(f"Promise Check is unavailable ({type(exc).__name__}: {exc})")

elif view_choice == "Bulk Filter":
    st.caption("Upload bulk data and see only the rows of chosen franchises or executives.")
    try:
        from bulk_filter import render_bulk_filter
        render_bulk_filter(st, reports if uploaded else [])
    except Exception as exc:
        st.error(f"Bulk Filter is unavailable ({type(exc).__name__}: {exc})")

elif view_choice == "CSS":
    st.caption("Customers whose call was closed 0, 1 or 2 days ago (feedback link still live), franchise-wise or executive-wise, "
               "split into Installation and Service calls.")
    if base_analysis is None:
        st.info(status_message or "Upload a Pending Calls report and a Soft Closure report above first.")
    else:
        try:
            from css_feedback import render_css_feedback
            render_css_feedback(st, base_analysis)     # feedback received today, franchise / executive-wise
        except Exception as exc:
            st.error(f"Feedback counts are unavailable ({type(exc).__name__}: {exc})")
        st.divider()
        try:
            from css_links import render_css_links
            render_css_links(st, base_analysis)
            import closure_progress as _cp_css
            _cp_css.resolve_baseline(base_analysis)   # keeps the day's reference saving as before
        except Exception as exc:
            st.error(f"CSS Feedback is unavailable ({type(exc).__name__}: {exc})")

elif view_choice == "NR":
    st.caption("Negative Response (NR) calls, franchise-wise and executive-wise, split into Installation and Service calls.")
    if base_analysis is None:
        st.info(status_message or "Upload a Pending Calls report above first.")
    else:
        try:
            from nr_calls import render_nr_calls
            render_nr_calls(st, base_analysis)
        except Exception as exc:
            st.error(f"NR Calls is unavailable ({type(exc).__name__}: {exc})")

else:
    st.caption("Select your name to generate a personal view across all franchises assigned to you.")
    if base_analysis is None:
        st.info(status_message)
    else:
        active_queue = base_analysis["priorities"]
        executive_col = "Service Executive Name" if "Service Executive Name" in active_queue.columns else None
        executive_options = sorted(
            {str(v).strip() for v in active_queue[executive_col].tolist()
             if str(v).strip() and str(v).strip().lower() not in {"nan", "none"}},
            key=str.casefold,
        ) if executive_col else []
        if not executive_options:
            st.warning("No service executive names were found in the active pending-call report.")
        else:
            selected_executive = st.selectbox(
                "Select service executive", executive_options, key="selected_executive", label_visibility="visible"
            )
            try:
                executive_analysis = get_scoped_analysis(base_analysis, "executive", selected_executive)
                exec_franchises = executive_analysis["franchise_summary"]
                franchise_count = int(exec_franchises["Franchise"].nunique()) if not exec_franchises.empty and "Franchise" in exec_franchises.columns else 0
                st.caption(
                    f"{executive_analysis['current_unique_tickets']:,} active pending tickets across "
                    f"{franchise_count:,} franchise(s) · "
                    f"{executive_analysis['scope_summary']['aged_7_plus']:,} aged 7+ days"
                )
                render_outputs(executive_analysis, "executive", safe_filename(selected_executive))
            except Exception as exc:
                st.error(f"Could not generate the selected executive view ({type(exc).__name__}). Try a different selection or check the app logs for details.")



# Problem Finder add-on: button-triggered, read-only, isolated so it can never break the views above.
if base_analysis is not None and view_choice not in ("Follow-up", "Consolidation", "AMC", "Closures", "CSS", "NR", "Escalations", "Promise", "Bulk Filter"):
    try:
        from problem_finder import render_problem_finder
        # Follow the open tab: branch, the selected franchise, or the selected executive.
        _pf_mode, _pf_sel = "branch", ""
        if view_choice == "Franchise" and st.session_state.get("selected_franchise"):
            _pf_mode, _pf_sel = "franchise", st.session_state["selected_franchise"]
        elif view_choice == "Executive" and st.session_state.get("selected_executive"):
            _pf_mode, _pf_sel = "executive", st.session_state["selected_executive"]
        _pf_branch = get_scoped_analysis(base_analysis, "branch")
        _pf_view = _pf_branch if _pf_mode == "branch" else get_scoped_analysis(base_analysis, _pf_mode, _pf_sel)
        render_problem_finder(st, _pf_view, _pf_branch)
    except Exception as _pf_exc:
        import traceback as _tb
        st.caption(f"Problem Finder is unavailable ({type(_pf_exc).__name__}: {_pf_exc}).")
        with st.expander("Problem Finder error details"):
            st.code(_tb.format_exc())

# Closure Progress add-on: first Pending report = reference, later reports show closure improvement.
# Read-only and isolated, so it can never break the views above.
if base_analysis is not None and view_choice not in ("Follow-up", "Consolidation", "AMC", "Closures", "CSS", "NR", "Escalations", "Promise", "Bulk Filter"):
    try:
        from closure_progress import render_closure_progress
        # Follow the open tab: whole branch, the selected franchise, or the selected executive.
        _cp_mode, _cp_sel = "branch", ""
        if view_choice == "Franchise" and st.session_state.get("selected_franchise"):
            _cp_mode, _cp_sel = "franchise", st.session_state["selected_franchise"]
        elif view_choice == "Executive" and st.session_state.get("selected_executive"):
            _cp_mode, _cp_sel = "executive", st.session_state["selected_executive"]
        render_closure_progress(st, base_analysis, _cp_mode, _cp_sel)
    except Exception as _cp_exc:
        import traceback as _tb
        st.caption(f"Closure progress is unavailable ({type(_cp_exc).__name__}: {_cp_exc}).")
        with st.expander("Closure progress error details"):
            st.code(_tb.format_exc())

_tm = st.session_state.get("_timings")
if _tm:
    st.caption("⏱ last timings (s): " + " · ".join(f"{k} {v}" for k, v in _tm.items()))

# Persistent prototype disclaimer at the bottom of every view.
st.markdown(
    """
    <div style="margin-top:2.8rem; padding:1rem 1.2rem; border-top:1px solid #344657;
                color:#B3C0CC; font-family:Arial, sans-serif; font-size:12px;
                line-height:1.6; text-align:center;">
      <span style="color:#EDF2F7; font-weight:700; letter-spacing:.04em;">PROTOTYPE DISCLAIMER</span>
      <span style="padding:0 .45rem; color:#D6424E;">·</span>
      This Service Operations Intelligence tool is a prototype developed by Vishrut
      under the <strong style="color:#F3F6F9;">“To Branch With Love”</strong> project.
    </div>

    """,
    unsafe_allow_html=True,
)

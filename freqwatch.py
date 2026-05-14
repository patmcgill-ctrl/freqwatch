"""
FreqWatch — Frequency Distribution Intelligence

Drop The Trade Desk "Frequency Savings & Distribution (Kokai)" xlsx exports
using the Upload Snapshot button in the sidebar. Each file is one snapshot of
the campaign's cumulative frequency distribution. The app stacks snapshots by
date so you can watch the distribution evolve over the flight.
"""

import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import openpyxl
import plotly.graph_objects as go
import re
import base64
import tempfile
from pathlib import Path
from datetime import date, datetime

# ── Configuration ─────────────────────────────────────────────────────────────
DATA_DIR = Path(tempfile.gettempdir()) / "freqwatch"
TODAY    = date.today()

# ── Logo loader ───────────────────────────────────────────────────────────────
_SCRIPT_DIR = Path(__file__).parent
def _logo_b64() -> str:
    # Prefer the TKO wordmark; fall back to legacy filenames so older deploys still work.
    for p in [_SCRIPT_DIR / "tko_logo.png", DATA_DIR / "tko_logo.png",
              _SCRIPT_DIR / "hp_logo.png", DATA_DIR / "hp_logo.png"]:
        try:
            return base64.b64encode(p.read_bytes()).decode()
        except Exception:
            continue
    return ""

LOGO_B64 = _logo_b64()

st.set_page_config(
    page_title="FreqWatch — Frequency Distribution",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Injected CSS (TKO brand system) ──────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Poppins:wght@300;400;500;600;700;800;900&family=Sora:wght@600;700;800&display=swap');

:root {
  --bg:         #FFFFFF;
  --surface:    #FFFFFF;
  --sidebar-bg: #0A0A0A;
  --border:     #E5E5E5;
  --border2:    #CCCCCC;
  --gold:       #F6BD00;
  --gold-hi:    #FDC42C;
  --gold-lo:    #FFF4D1;
  --red:        #D22D2D;
  --red-lo:     #FCE7E7;
  --black:      #000000;
  --ink:        #0A0A0A;
  --text:       #0A0A0A;
  --dim:        #585858;
  --good:       #1B7A3E;
  --good-bg:    #E7F4ED;
  --warn:       #B45309;
  --warn-bg:    #FEF6E4;
  --error:      #D22D2D;
  --error-bg:   #FCE7E7;
}

*, *::before, *::after { box-sizing: border-box; }
.stApp, .main, [data-testid="stAppViewContainer"] { background: var(--bg) !important; }
.block-container { max-width: 100% !important; padding: 4rem 2.25rem 1.75rem 2.25rem !important; }
body, h1, h2, h3, p, span, div, label, button, input, select, textarea {
  font-family: 'Poppins', -apple-system, sans-serif !important;
  color: var(--text); -webkit-font-smoothing: antialiased; }
/* Restore Material Symbols font on Streamlit icon spans */
[data-testid="stIconMaterial"],
[data-testid="stSidebar"] [data-testid="stIconMaterial"] {
  font-family: 'Material Symbols Rounded' !important;
  font-feature-settings: normal !important;
  font-variation-settings: normal !important;
  visibility: visible !important;
  color: #BBBBBB !important; }

/* Sidebar collapse button — gold chip on the dark sidebar */
[data-testid="stSidebarCollapseButton"] button,
[data-testid="collapsedControl"] button {
  background: var(--gold) !important; border: none !important;
  border-radius: 4px !important;
  width: 32px !important; height: 32px !important;
  min-width: unset !important; min-height: unset !important; padding: 0 !important;
  box-shadow: 0 2px 12px rgba(246,189,0,.35) !important;
  display: flex !important; align-items: center !important; justify-content: center !important;
  transition: background .15s, box-shadow .15s !important; }
[data-testid="stSidebarCollapseButton"] button:hover,
[data-testid="collapsedControl"] button:hover {
  background: #FFFFFF !important;
  box-shadow: 0 2px 14px rgba(246,189,0,.5) !important; }
[data-testid="stSidebarCollapseButton"] span,
[data-testid="stSidebarCollapseButton"] [data-testid="stIconMaterial"],
[data-testid="collapsedControl"] span,
[data-testid="collapsedControl"] [data-testid="stIconMaterial"] {
  color: var(--black) !important; font-size: 16px !important;
  transition: color .15s !important; }

/* Expander chevron — SVG arrow */
[data-testid="stExpander"] summary svg,
[data-testid="stSidebar"] [data-testid="stExpander"] summary svg {
  color: #888 !important; fill: #888 !important; stroke: #888 !important;
  opacity: 1 !important; }
[data-testid="stExpander"] summary svg path,
[data-testid="stSidebar"] [data-testid="stExpander"] summary svg path {
  fill: #888 !important; stroke: #888 !important; }
[data-testid="stExpander"] summary svg polyline,
[data-testid="stExpander"] summary svg line,
[data-testid="stSidebar"] [data-testid="stExpander"] summary svg polyline,
[data-testid="stSidebar"] [data-testid="stExpander"] summary svg line {
  fill: none !important; stroke: #888 !important; stroke-width: 2.5px !important; }

/* Sidebar — black surface with gold accents */
[data-testid="stSidebar"] {
  background: var(--sidebar-bg) !important;
  border-right: 1px solid var(--black) !important; }
[data-testid="stSidebarContent"] { padding-top: 1.25rem !important; }
[data-testid="stSidebar"] p, [data-testid="stSidebar"] span,
[data-testid="stSidebar"] div, [data-testid="stSidebar"] strong,
[data-testid="stSidebar"] h1, [data-testid="stSidebar"] h2, [data-testid="stSidebar"] h3 {
  color: #F5F5F5 !important;
  font-family: 'Poppins', -apple-system, sans-serif !important; }
[data-testid="stSidebar"] label,
[data-testid="stSidebar"] [data-testid="stWidgetLabel"],
[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p {
  color: var(--gold) !important; font-size: 11px !important;
  font-weight: 700 !important; opacity: 1 !important;
  letter-spacing: .08em !important; text-transform: uppercase !important; }
[data-testid="stSidebar"] hr { border-color: #2A2A2A !important; }
[data-testid="stSidebar"] [data-testid="stCaptionContainer"],
[data-testid="stSidebar"] [data-testid="stCaptionContainer"] p {
  color: #999 !important; font-size: 11.5px !important; }
[data-testid="stSidebar"] [data-testid="stExpander"] {
  background: #161616 !important;
  border: 1px solid #2A2A2A !important;
  border-radius: 4px !important; }
[data-testid="stSidebar"] [data-testid="stExpander"] summary p,
[data-testid="stSidebar"] [data-testid="stExpander"] summary span {
  color: #F5F5F5 !important; font-weight: 600 !important; font-size: 13px !important; }

/* Buttons */
button[kind="secondary"] {
  background: transparent !important;
  border: 1.5px solid var(--gold) !important;
  color: var(--gold) !important;
  border-radius: 4px !important;
  font-family: 'Poppins', sans-serif !important;
  font-weight: 700 !important; font-size: 12px !important;
  letter-spacing: .06em !important; text-transform: uppercase !important;
  box-shadow: none !important; }
button[kind="secondary"]:hover {
  background: var(--gold) !important; color: var(--black) !important; }
button[kind="primary"] {
  background: var(--gold) !important;
  color: var(--black) !important;
  border: none !important; border-radius: 4px !important;
  font-family: 'Poppins', sans-serif !important;
  font-weight: 700 !important; font-size: 12px !important;
  letter-spacing: .06em !important; text-transform: uppercase !important; }
button[kind="primary"]:hover {
  background: var(--gold-hi) !important; }

/* Metric cards — high-contrast, no border-radius softness */
[data-testid="stMetric"] {
  background: var(--surface);
  border: 1px solid var(--border);
  border-left: 3px solid var(--gold);
  border-radius: 2px;
  padding: 16px 20px !important;
  box-shadow: 0 1px 4px rgba(0,0,0,.04) !important; }
[data-testid="stMetricLabel"] {
  font-size: 10px !important; font-weight: 800 !important;
  letter-spacing: .08em !important; text-transform: uppercase !important;
  color: var(--dim) !important; }
[data-testid="stMetricValue"] {
  font-size: 28px !important; font-weight: 800 !important;
  color: var(--ink) !important;
  font-family: 'Sora', 'Poppins', sans-serif !important;
  font-feature-settings: 'tnum' !important;
  letter-spacing: -.02em !important; }
[data-testid="stMetricDelta"] {
  font-size: 12px !important; font-weight: 700 !important; }
hr { border-color: var(--border) !important; margin: 1.25rem 0 !important; }

/* Tabs — gold underline, all-caps */
[data-testid="stTabs"] [role="tablist"] {
  border-bottom: 2px solid var(--border) !important; gap: 0 !important; }
[data-testid="stTabs"] [role="tab"] {
  font-family: 'Poppins', sans-serif !important;
  font-size: 11px !important; font-weight: 800 !important;
  letter-spacing: .1em !important; text-transform: uppercase !important;
  color: var(--dim) !important; background: transparent !important;
  border: none !important; border-bottom: 2px solid transparent !important;
  border-radius: 0 !important; padding: 10px 20px !important;
  margin-bottom: -2px !important; }
[data-testid="stTabs"] [role="tab"]:hover {
  color: var(--ink) !important; }
[data-testid="stTabs"] [role="tab"][aria-selected="true"] {
  color: var(--ink) !important;
  border-bottom-color: var(--gold) !important; }
[data-testid="stTabs"] [data-baseweb="tab-highlight"] {
  background-color: var(--gold) !important; height: 3px !important; }

/* File uploader — dashed border, gold pickup */
[data-testid="stFileUploader"] {
  background: #FAFAFA !important;
  border: 1.5px dashed var(--border2) !important;
  border-radius: 4px !important; padding: 4px !important; }
[data-testid="stFileUploader"] label { display: none !important; }
[data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"] {
  background: transparent !important; border: none !important; }
[data-testid="stFileUploader"] button {
  background: var(--ink) !important;
  border: 1px solid var(--ink) !important;
  color: var(--gold) !important;
  border-radius: 3px !important;
  font-family: 'Poppins', sans-serif !important;
  font-size: 11px !important; font-weight: 700 !important;
  letter-spacing: .06em !important; text-transform: uppercase !important; }
[data-testid="stFileUploader"] button:hover {
  background: var(--gold) !important; color: var(--ink) !important; }
[data-testid="stFileUploader"] small, [data-testid="stFileUploader"] span {
  font-size: 11px !important; color: var(--dim) !important; }

/* Header — TKO logo + product wordmark, gold underbar */
.fw-header {
  display: flex; align-items: center; gap: 22px;
  margin-bottom: 1.75rem; padding-bottom: 1.25rem;
  border-bottom: 4px solid var(--gold); }
.fw-header-logo {
  height: 54px; width: auto; display: block; flex-shrink: 0; }
.fw-header-rule {
  width: 1.5px; height: 44px; background: var(--ink);
  flex-shrink: 0; opacity: .9; }
.fw-header-text { display: flex; flex-direction: column; gap: 2px; min-width: 0; }
.fw-logo {
  font-family: 'Sora', 'Poppins', sans-serif;
  font-size: 24px; font-weight: 900;
  letter-spacing: -.035em;
  color: var(--ink); line-height: 1; }
.fw-logo em {
  font-style: normal; color: var(--ink);
  background: var(--gold);
  padding: 1px 8px 2px 8px; }
.fw-logo span {
  font-family: 'Poppins', sans-serif;
  font-size: 10.5px; font-weight: 700;
  color: var(--ink);
  display: block; margin-top: 6px;
  letter-spacing: .14em; text-transform: uppercase; }
.fw-pill {
  display: inline-flex; align-items: center; gap: 7px;
  font-size: 11px; font-weight: 700; color: var(--ink);
  background: var(--surface);
  border: 1.5px solid var(--ink);
  border-radius: 0; padding: 5px 12px;
  margin-left: auto;
  letter-spacing: .04em; text-transform: uppercase;
  font-feature-settings: 'tnum'; }
.fw-pill-dot { width: 7px; height: 7px; border-radius: 50%; background: var(--gold); flex-shrink: 0; }

/* File-log badges (sidebar — on dark) */
.fw-file-ok  { color: var(--gold);  font-size: 12px; padding: 3px 8px; font-weight: 600; }
.fw-file-err { color: #FFCDCD; font-size: 12px; padding: 5px 10px;
  background: rgba(210,45,45,.18); border-left: 3px solid var(--red);
  border-radius: 2px; margin-top: 4px; font-weight: 500; }
.fw-file-unk { color: #999;   font-size: 12px; padding: 3px 8px; font-style: italic; }

/* Empty state */
.fw-empty {
  text-align: center; padding: 64px 20px;
  color: var(--dim); font-size: 14px;
  border: 1.5px dashed var(--border2);
  background: #FAFAFA; border-radius: 4px; }

/* Section subhead — small caps tag with gold accent */
.fw-section-head {
  font-family: 'Poppins', sans-serif;
  font-size: 10px; font-weight: 800; letter-spacing: .14em;
  text-transform: uppercase; color: var(--ink);
  margin: 1.5rem 0 .75rem 0;
  display: inline-flex; align-items: center; gap: 8px; }
.fw-section-head::before {
  content: ""; width: 22px; height: 3px;
  background: var(--gold); display: inline-block; }

/* Selectbox & widgets */
[data-testid="stSelectbox"] label,
[data-testid="stMultiSelect"] label {
  font-size: 10px !important; font-weight: 800 !important;
  letter-spacing: .08em !important; text-transform: uppercase !important;
  color: var(--ink) !important; }
[data-testid="stSelectbox"] > div > div,
[data-testid="stMultiSelect"] > div > div {
  background: var(--surface) !important;
  border: 1.5px solid var(--ink) !important;
  border-radius: 2px !important; }
</style>
""", unsafe_allow_html=True)

# ── Helpers ───────────────────────────────────────────────────────────────────
def to_num(v) -> float:
    if v is None or str(v).strip() in ("", "--", "-", "N/A", "nan"):
        return 0.0
    try:
        return float(str(v).replace("$", "").replace(",", "").replace("%", "").strip())
    except (ValueError, TypeError):
        return 0.0


def fmt_int(v) -> str:
    if v is None:
        return "—"
    return f"{int(round(float(v))):,}"


def fmt_pct(v, decimals: int = 1) -> str:
    if v is None:
        return "—"
    return f"{float(v):.{decimals}f}%"


# ── Snapshot loader ───────────────────────────────────────────────────────────
# File-naming pattern from TTD Kokai exports:
#   "...2026-05-05_2026-05-12_195739694.xlsx"
# The last YYYY-MM-DD before the trailing report ID is the report end date.
_DATE_RE = re.compile(r"(\d{4}-\d{2}-\d{2})")


def parse_snapshot_date(filename: str) -> str | None:
    """Return the latest YYYY-MM-DD found in the filename, or None."""
    matches = _DATE_RE.findall(filename)
    if not matches:
        return None
    try:
        return max(datetime.strptime(m, "%Y-%m-%d").date()
                   for m in matches).isoformat()
    except ValueError:
        return None


def parse_period(filename: str) -> tuple[str | None, str | None]:
    """Return (period_start, period_end) — earliest and latest dates in filename."""
    matches = _DATE_RE.findall(filename)
    try:
        dates = sorted({datetime.strptime(m, "%Y-%m-%d").date()
                        for m in matches})
    except ValueError:
        return None, None
    if not dates:
        return None, None
    return dates[0].isoformat(), dates[-1].isoformat()


def load_snapshot(path: Path) -> dict | None:
    """
    Load a single TTD frequency-distribution xlsx and return a snapshot dict:
      {
        "filename": str, "snapshot_date": "YYYY-MM-DD",
        "period_start": ..., "period_end": ...,
        "advertiser": str | None, "campaign": str | None,
        "unique_persons": int | None,
        "freq_per_person": float | None,
        "impressions": int | None,
        "advertiser_cost": float | None,
        "distribution": [{"freq": 1, "pct_persons": 47.3, ...}, ...]
      }
    Returns None if the file is malformed.
    """
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        # Frequency Distribution sheet — required
        dist_sheet = "Frequency Distribution_data"
        if dist_sheet not in wb.sheetnames:
            return None

        rows = list(wb[dist_sheet].iter_rows(values_only=True))
        if len(rows) < 2:
            return None
        header = [str(c).strip() if c is not None else "" for c in rows[0]]

        def col_idx(name_part: str) -> int | None:
            for i, c in enumerate(header):
                if name_part.lower() in c.lower():
                    return i
            return None

        i_freq    = col_idx("Frequency Exposure")
        i_persons = col_idx("Unique Persons Percentage")
        i_hh      = col_idx("Unique Households Percentage")
        i_ids     = col_idx("Unique IDs Percentage")
        if i_freq is None or i_persons is None:
            return None

        distribution = []
        for r in rows[1:]:
            if r is None or i_freq >= len(r) or r[i_freq] is None:
                continue
            try:
                freq = int(float(r[i_freq]))
            except (ValueError, TypeError):
                continue
            distribution.append({
                "freq": freq,
                "pct_persons":    to_num(r[i_persons]) if i_persons < len(r) else 0.0,
                "pct_households": to_num(r[i_hh])      if i_hh is not None and i_hh < len(r) else 0.0,
                "pct_ids":        to_num(r[i_ids])     if i_ids is not None and i_ids < len(r) else 0.0,
            })
        if not distribution:
            return None

        # Campaign-level rollups (optional — use the Advertiser sheet if present)
        unique_persons = None
        freq_per_person = None
        impressions = None
        advertiser_cost = None
        advertiser = None
        campaign = None

        adv_sheet = "Advertiser Frequency Savin_data"
        if adv_sheet in wb.sheetnames:
            adv_rows = list(wb[adv_sheet].iter_rows(values_only=True))
            if len(adv_rows) >= 2 and adv_rows[0] and adv_rows[1]:
                ah = [str(c).strip() if c is not None else "" for c in adv_rows[0]]
                ar = list(adv_rows[1])

                def adv_idx(part):
                    for i, c in enumerate(ah):
                        if part.lower() in c.lower():
                            return i
                    return None

                def adv_get(part):
                    j = adv_idx(part)
                    return ar[j] if j is not None and j < len(ar) else None

                advertiser      = adv_get("Advertiser Name")
                unique_persons  = to_num(adv_get("Unique Persons"))   or None
                freq_per_person = to_num(adv_get("Frequency Per Person")) or None
                impressions     = to_num(adv_get("Impressions"))      or None
                advertiser_cost = to_num(adv_get("Advertiser Cost"))  or None

        # Campaign name — first row of Campaign Frequency Savings_data
        camp_sheet = "Campaign Frequency Savings_data"
        if camp_sheet in wb.sheetnames:
            cr = list(wb[camp_sheet].iter_rows(values_only=True))
            if len(cr) >= 2 and cr[1]:
                campaign = str(cr[1][0]).strip() if cr[1][0] is not None else None

        filename = path.name
        snap_date = parse_snapshot_date(filename) or datetime.fromtimestamp(
            path.stat().st_mtime).date().isoformat()
        period_start, period_end = parse_period(filename)

        return {
            "filename": filename,
            "snapshot_date": snap_date,
            "period_start": period_start,
            "period_end": period_end,
            "advertiser": str(advertiser) if advertiser else None,
            "campaign": campaign,
            "unique_persons": int(unique_persons) if unique_persons else None,
            "freq_per_person": freq_per_person,
            "impressions": int(impressions) if impressions else None,
            "advertiser_cost": advertiser_cost,
            "distribution": distribution,
        }
    finally:
        wb.close()


def load_reach_snapshot(path: Path) -> dict | None:
    """
    Load a TTD 'Reach and Frequency Daily' xlsx and return:
      {
        "filename": str, "snapshot_date": "YYYY-MM-DD",
        "period_start": ..., "period_end": ...,
        "campaigns": [{"name": str, "unique_persons": int, "freq_per_person": float,
                       "impressions": int, "unique_households": int}, ...],
        "ad_groups": [{...same shape...}, ...],
      }
    Returns None if the file isn't a Reach report (no Campaign Reach_data /
    Ad Group Reach_data sheets).
    """
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        camp_sheet = "Campaign Reach_data"
        ag_sheet   = "Ad Group Reach_data"
        if camp_sheet not in wb.sheetnames and ag_sheet not in wb.sheetnames:
            return None

        def _parse_sheet(sheet_name: str, name_col_hint: str) -> list[dict]:
            if sheet_name not in wb.sheetnames:
                return []
            rows = list(wb[sheet_name].iter_rows(values_only=True))
            if len(rows) < 2:
                return []
            header = [str(c).strip() if c is not None else "" for c in rows[0]]

            def col(part: str) -> int | None:
                for i, c in enumerate(header):
                    if part.lower() in c.lower():
                        return i
                return None

            i_name    = col(name_col_hint) if col(name_col_hint) is not None else 0
            i_persons = col("Unique Persons")
            i_freq    = col("Frequency Per Person")
            i_impr    = col("Impressions")
            i_hh      = col("Unique Households")
            out = []
            for r in rows[1:]:
                if not r or r[i_name] is None:
                    continue
                nm = str(r[i_name]).strip()
                if not nm or nm.lower() in ("sample", "grand total"):
                    continue
                up   = to_num(r[i_persons]) if i_persons is not None and i_persons < len(r) else 0.0
                fp   = to_num(r[i_freq])    if i_freq    is not None and i_freq    < len(r) else 0.0
                imp  = to_num(r[i_impr])    if i_impr    is not None and i_impr    < len(r) else 0.0
                hh   = to_num(r[i_hh])      if i_hh      is not None and i_hh      < len(r) else 0.0
                out.append({
                    "name": nm,
                    "unique_persons":    int(up),
                    "freq_per_person":   fp,
                    "impressions":       int(imp),
                    "unique_households": int(hh),
                })
            # Largest reach first — bars descend left-to-right
            out.sort(key=lambda d: d["unique_persons"], reverse=True)
            return out

        campaigns = _parse_sheet(camp_sheet, "Campaign")
        ad_groups = _parse_sheet(ag_sheet,   "Ad Group")
        if not campaigns and not ad_groups:
            return None

        filename = path.name
        snap_date = parse_snapshot_date(filename) or datetime.fromtimestamp(
            path.stat().st_mtime).date().isoformat()
        period_start, period_end = parse_period(filename)

        return {
            "filename": filename,
            "snapshot_date": snap_date,
            "period_start": period_start,
            "period_end":   period_end,
            "campaigns":    campaigns,
            "ad_groups":    ad_groups,
        }
    finally:
        wb.close()


def scan_folder() -> tuple[list, list, list]:
    """
    Return (freq_snapshots, reach_snapshots, file_log).

    Routes each xlsx by its sheet structure: Frequency Distribution_data → freq;
    Campaign Reach_data / Ad Group Reach_data → reach.
    """
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    freq_snaps, reach_snaps, file_log = [], [], []
    for path in sorted(DATA_DIR.iterdir()):
        name = path.name
        if name.startswith(".") or name.startswith("~") or name.startswith("$"):
            continue
        if path.suffix.lower() not in (".xlsx", ".xls"):
            continue
        try:
            # Try frequency distribution first; if that returns None, try reach.
            snap = load_snapshot(path)
            if snap is not None:
                freq_snaps.append(snap)
                file_log.append({"name": name, "status": "ok", "kind": "freq",
                                 "snapshot_date": snap["snapshot_date"]})
                continue
            reach = load_reach_snapshot(path)
            if reach is not None:
                reach_snaps.append(reach)
                file_log.append({"name": name, "status": "ok", "kind": "reach",
                                 "snapshot_date": reach["snapshot_date"]})
                continue
            file_log.append({"name": name, "status": "unknown"})
        except Exception as exc:
            file_log.append({"name": name, "status": "error", "error": str(exc)})

    # De-duplicate by snapshot_date for each type
    def _dedupe(snaps: list) -> list:
        by_date: dict = {}
        for s in snaps:
            prev = by_date.get(s["snapshot_date"])
            if not prev or s["filename"] > prev["filename"]:
                by_date[s["snapshot_date"]] = s
        return sorted(by_date.values(), key=lambda s: s["snapshot_date"])

    return _dedupe(freq_snaps), _dedupe(reach_snaps), file_log


# ── Distribution math ─────────────────────────────────────────────────────────
# Bins above TAIL_THRESHOLD are folded into a single "{TAIL_THRESHOLD}×+" tail bin.
# 20 keeps the effective-frequency story visible (1×, 2-4×, 5-9×, 10-19×, 20×+).
TAIL_THRESHOLD = 20


def _grouped_bins(max_freq_seen: int) -> list[int]:
    """The bins we'll actually display: 1..TAIL_THRESHOLD individually + a tail bin."""
    top = min(max_freq_seen, TAIL_THRESHOLD)
    bins = list(range(1, top + 1))
    if max_freq_seen > TAIL_THRESHOLD:
        bins.append(TAIL_THRESHOLD + 1)  # sentinel = "TAIL_THRESHOLD×+"
    return bins


def distribution_matrix(snapshots: list, metric: str = "pct_persons") -> tuple[list[str], list[int], list[list[float]]]:
    """
    Return (dates, bins, matrix) where matrix[b][d] = % for bin b on date d.
    Bins above TAIL_THRESHOLD are summed into a tail bin sentinel = TAIL_THRESHOLD+1.
    """
    dates = [s["snapshot_date"] for s in snapshots]
    max_freq_seen = 0
    for s in snapshots:
        for d in s["distribution"]:
            if d["freq"] > max_freq_seen:
                max_freq_seen = d["freq"]
    bins = _grouped_bins(max_freq_seen)
    if not bins:
        return dates, [], []

    bin_to_row = {b: i for i, b in enumerate(bins)}
    tail_row = bin_to_row.get(TAIL_THRESHOLD + 1)
    matrix = [[0.0] * len(dates) for _ in bins]
    for d_idx, s in enumerate(snapshots):
        for d in s["distribution"]:
            v = float(d.get(metric, 0.0))
            if d["freq"] <= TAIL_THRESHOLD:
                row = bin_to_row.get(d["freq"])
                if row is not None:
                    matrix[row][d_idx] += v
            elif tail_row is not None:
                matrix[tail_row][d_idx] += v
    return dates, bins, matrix


def snapshot_kpis(snap: dict) -> dict:
    """Compute the headline KPIs from a single snapshot."""
    dist = snap["distribution"]
    pct = {d["freq"]: d["pct_persons"] for d in dist}
    pct_1x      = pct.get(1, 0.0)
    pct_2_4x    = sum(v for k, v in pct.items() if 2 <= k <= 4)
    pct_5_9x    = sum(v for k, v in pct.items() if 5 <= k <= 9)
    pct_10plus  = sum(v for k, v in pct.items() if k >= 10)
    return {
        "reach":       snap.get("unique_persons"),
        "avg_freq":    snap.get("freq_per_person"),
        "pct_1x":      pct_1x,
        "pct_2_4x":    pct_2_4x,
        "pct_5_9x":    pct_5_9x,
        "pct_10plus":  pct_10plus,
    }


def delta(curr: float | None, prev: float | None, kind: str = "abs") -> str | None:
    """Format a delta vs. previous snapshot for st.metric."""
    if curr is None or prev is None:
        return None
    diff = float(curr) - float(prev)
    if abs(diff) < 1e-9:
        return None
    if kind == "pct_points":
        return f"{diff:+.1f}pp"
    if kind == "freq":
        return f"{diff:+.2f}"
    if kind == "int":
        return f"{diff:+,.0f}"
    return f"{diff:+.1f}"


# ── Chart builders ────────────────────────────────────────────────────────────
# TKO frequency-bin color ramp.
_FREQ_PALETTE = [
    "#0A0A0A", "#262626", "#3D3D3D", "#5C4A0F", "#7A5E0F",  # 1-5: black → ink → dark gold
    "#9C7A0F", "#C29200", "#E0A800", "#F6BD00", "#FDC42C",  # 6-10: rising gold (effective freq peak ~5-9)
    "#FFD55A", "#F4B842", "#E89B33", "#DC7E26", "#CF6019",  # 11-15: gold → orange
    "#C4400F", "#B82C0A", "#A52308", "#8C1C06", "#6F1503",  # 16+: oranges → deep red
]


def _bin_color(freq: int, max_bin: int) -> str:
    idx = min(max(freq - 1, 0), len(_FREQ_PALETTE) - 1)
    return _FREQ_PALETTE[idx]


def _bin_label(freq: int, max_bin: int) -> str:
    if freq == TAIL_THRESHOLD + 1:
        return f"{TAIL_THRESHOLD}×+"
    return f"{freq}×"


def _plotly_layout(**overrides) -> dict:
    base = dict(
        font=dict(family="Poppins, -apple-system, sans-serif",
                  size=12, color="#0A0A0A"),
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        margin=dict(l=60, r=20, t=40, b=50),
        legend=dict(orientation="v", x=1.02, y=1, bgcolor="rgba(0,0,0,0)",
                    font=dict(size=11), title=dict(text="FREQUENCY",
                                                   font=dict(size=10, color="#0A0A0A"))),
        xaxis=dict(gridcolor="#F0F0F0", linecolor="#0A0A0A",
                   tickfont=dict(size=11, color="#585858"),
                   title=dict(font=dict(size=11, color="#0A0A0A"))),
        yaxis=dict(gridcolor="#F0F0F0", linecolor="#0A0A0A",
                   tickfont=dict(size=11, color="#585858"),
                   title=dict(font=dict(size=11, color="#0A0A0A"))),
        hoverlabel=dict(bgcolor="#0A0A0A", bordercolor="#F6BD00",
                        font=dict(family="Poppins", size=12, color="#FFFFFF")),
    )
    base.update(overrides)
    return base


def reach_bar_line_chart(rows: list[dict], dimension_label: str) -> go.Figure:
    """
    Two side-by-side horizontal-bar panels sharing a Y axis.
      Left  — Unique Persons (black/ink bars, value labels in count)
      Right — Frequency Per Person (gold bars, value labels in "×")
    """
    if not rows:
        return go.Figure()

    from plotly.subplots import make_subplots

    def _short(s: str, n: int = 40) -> str:
        return s if len(s) <= n else s[: n - 1] + "…"

    names_full  = [r["name"] for r in rows]
    names_short = [_short(n) for n in names_full]
    persons     = [r["unique_persons"] for r in rows]
    freq        = [r["freq_per_person"] for r in rows]
    impressions = [r["impressions"] for r in rows]

    fig = make_subplots(
        rows=1, cols=2,
        subplot_titles=("UNIQUE PERSONS", "FREQUENCY PER PERSON"),
        horizontal_spacing=0.18,
        shared_yaxes=True,
    )

    fig.add_trace(go.Bar(
        x=persons,
        y=names_short,
        orientation="h",
        marker=dict(color="#0A0A0A", line=dict(color="#0A0A0A", width=0)),
        text=[f"{v:,}" for v in persons],
        textposition="outside",
        textfont=dict(family="Sora, Poppins, sans-serif", size=10, color="#0A0A0A"),
        customdata=list(zip(names_full, impressions)),
        hovertemplate=("<b>%{customdata[0]}</b><br>"
                       "Unique Persons: %{x:,}<br>"
                       "Impressions: %{customdata[1]:,}<extra></extra>"),
        showlegend=False,
    ), row=1, col=1)

    fig.add_trace(go.Bar(
        x=freq,
        y=names_short,
        orientation="h",
        marker=dict(color="#F6BD00", line=dict(color="#0A0A0A", width=1)),
        text=[f"{v:.1f}×" for v in freq],
        textposition="outside",
        textfont=dict(family="Sora, Poppins, sans-serif", size=10, color="#0A0A0A"),
        customdata=names_full,
        hovertemplate=("<b>%{customdata}</b><br>"
                       "Frequency Per Person: %{x:.2f}×<extra></extra>"),
        showlegend=False,
    ), row=1, col=2)

    fig.update_yaxes(autorange="reversed",
                     tickfont=dict(family="Poppins", size=10, color="#0A0A0A"))

    pers_max = max(persons) * 1.18 if persons else 10
    freq_max = max(freq)    * 1.25 if freq    else 10
    fig.update_xaxes(row=1, col=1, range=[0, pers_max],
                     gridcolor="#F0F0F0", linecolor="#0A0A0A",
                     tickfont=dict(size=10, color="#585858"),
                     tickformat=",")
    fig.update_xaxes(row=1, col=2, range=[0, freq_max],
                     gridcolor="#F0F0F0", linecolor="#0A0A0A",
                     tickfont=dict(size=10, color="#585858"),
                     ticksuffix="×")

    for ann in fig.layout.annotations:
        ann.font = dict(family="Sora, Poppins, sans-serif",
                        size=11, color="#0A0A0A")

    fig.update_layout(**_plotly_layout(
        height=max(360, 80 + 42 * len(rows)),
        margin=dict(l=240, r=70, t=60, b=50),
        showlegend=False,
        bargap=0.30,
    ))
    return fig


def animated_histogram_chart(snapshots: list) -> go.Figure:
    """
    Animated bar chart: one frame per snapshot date.
    """
    dates, bins, matrix = distribution_matrix(snapshots, "pct_persons")
    if not bins or not dates:
        return go.Figure()
    max_bin = max(bins)
    x_labels = [_bin_label(b, max_bin) for b in bins]
    colors   = [_bin_color(b, max_bin) for b in bins]

    y_max = max((matrix[bi][di] for bi in range(len(bins)) for di in range(len(dates))),
                default=0.0)
    y_max = max(10.0, y_max * 1.15)

    def _frame_for(d_idx: int) -> go.Frame:
        y_vals = [matrix[bi][d_idx] for bi in range(len(bins))]
        return go.Frame(
            name=dates[d_idx],
            data=[go.Bar(
                x=x_labels, y=y_vals,
                marker=dict(color=colors),
                text=[f"{v:.1f}%" for v in y_vals],
                textposition="outside",
                textfont=dict(size=10, color="#6B6560"),
                hovertemplate="<b>%{x}</b><br>%{y:.1f}% of unique persons<extra></extra>",
            )],
        )

    initial = _frame_for(0)
    fig = go.Figure(data=initial.data,
                    frames=[_frame_for(i) for i in range(len(dates))])

    play_pause = [
        dict(label="▶ Play",
             method="animate",
             args=[None, {"frame": {"duration": 750, "redraw": True},
                          "fromcurrent": True,
                          "transition": {"duration": 350, "easing": "cubic-in-out"}}]),
        dict(label="⏸ Pause",
             method="animate",
             args=[[None], {"frame": {"duration": 0, "redraw": False},
                            "mode": "immediate",
                            "transition": {"duration": 0}}]),
    ]
    slider = dict(
        active=0,
        currentvalue=dict(prefix="Snapshot: ", font=dict(size=12, color="#1A1714"),
                          xanchor="left"),
        pad=dict(t=40, b=10),
        len=0.85, x=0.12, y=-0.05,
        steps=[dict(method="animate",
                    args=[[d], {"frame": {"duration": 0, "redraw": True},
                                "mode": "immediate",
                                "transition": {"duration": 200}}],
                    label=d) for d in dates],
        bgcolor="#E2DDD7", bordercolor="#CCC6BE", borderwidth=1,
        font=dict(size=10, color="#6B6560"),
    )

    fig.update_layout(**_plotly_layout(
        height=470,
        xaxis_title="Frequency exposure",
        yaxis_title="Share of unique persons",
        yaxis=dict(range=[0, y_max], ticksuffix="%",
                   gridcolor="#F2EDE8", linecolor="#E2DDD7",
                   tickfont=dict(size=11, color="#6B6560"),
                   title=dict(font=dict(size=12, color="#6B6560"))),
        showlegend=False,
        margin=dict(l=60, r=20, t=40, b=110),
        updatemenus=[dict(
            type="buttons", direction="left", showactive=False,
            x=0.02, y=-0.07, xanchor="left", yanchor="top",
            buttons=play_pause,
            bgcolor="#FEF3E8", bordercolor="#F5902B", borderwidth=1,
            font=dict(size=11, color="#1A1714"),
            pad=dict(r=6, t=6, b=6, l=6),
        )],
        sliders=[slider],
    ))
    return fig


def latest_histogram_chart(snap: dict) -> go.Figure:
    """Bar chart of the latest snapshot's frequency distribution (tail-binned)."""
    dates, bins, matrix = distribution_matrix([snap], "pct_persons")
    if not bins:
        return go.Figure()
    max_bin = max(bins)
    y_vals  = [matrix[i][0] for i in range(len(bins))]
    fig = go.Figure(go.Bar(
        x=[_bin_label(b, max_bin) for b in bins],
        y=y_vals,
        marker=dict(color=[_bin_color(b, max_bin) for b in bins]),
        text=[f"{v:.1f}%" for v in y_vals],
        textposition="outside",
        textfont=dict(size=10, color="#6B6560"),
        hovertemplate="<b>%{x}</b><br>%{y:.1f}% of unique persons<extra></extra>",
    ))
    fig.update_layout(**_plotly_layout(
        height=340,
        xaxis_title="Frequency exposure",
        yaxis_title="Share of unique persons",
        yaxis=dict(ticksuffix="%",
                   gridcolor="#F2EDE8", linecolor="#E2DDD7",
                   tickfont=dict(size=11, color="#6B6560"),
                   title=dict(font=dict(size=12, color="#6B6560"))),
        showlegend=False,
    ))
    return fig


# ── Main app ──────────────────────────────────────────────────────────────────
def main():
    if "snapshots" not in st.session_state:
        snaps, reach, log = scan_folder()
        st.session_state.snapshots = snaps
        st.session_state.reach     = reach
        st.session_state.file_log  = log
        st.session_state.last_scan = datetime.now()

    if "show_uploader" not in st.session_state:
        st.session_state.show_uploader = False

    snapshots    = st.session_state.snapshots
    reach_snaps  = st.session_state.get("reach", [])
    file_log     = st.session_state.file_log

    # ── Sidebar ───────────────────────────────────────────────────────────────
    with st.sidebar:
        st.markdown("---")
        if st.button("⬆ Upload Snapshot", use_container_width=True):
            st.session_state.show_uploader = not st.session_state.show_uploader
        if st.session_state.show_uploader:
            uploaded = st.file_uploader(
                "Upload files",
                type=["xlsx", "xls"],
                accept_multiple_files=True,
                label_visibility="collapsed",
            )
            if uploaded:
                DATA_DIR.mkdir(parents=True, exist_ok=True)
                for uf in uploaded:
                    (DATA_DIR / uf.name).write_bytes(uf.read())
                st.session_state.show_uploader = False
                snaps, reach, log = scan_folder()
                st.session_state.snapshots = snaps
                st.session_state.reach     = reach
                st.session_state.file_log  = log
                st.session_state.last_scan = datetime.now()
                st.rerun()

        with st.expander("How to prepare your data"):
            st.markdown(
                '<div style="font-size:12.5px;line-height:1.55;color:var(--text)">'
                'In The Trade Desk, run the <strong>Frequency Savings &amp; Distribution (Kokai)</strong> '
                'report. Set the date range from the flight start through your snapshot date '
                '(so each export is a cumulative view). Export as <strong>.xlsx</strong>. '
                'The filename\'s embedded date range (e.g. <em>…2026-05-05_2026-05-12_…</em>) '
                'is used as the snapshot date — no renaming needed.'
                '</div>',
                unsafe_allow_html=True,
            )

        if st.button("↻ Scan", type="primary", use_container_width=True):
            snaps, reach, log = scan_folder()
            st.session_state.snapshots = snaps
            st.session_state.reach     = reach
            st.session_state.file_log  = log
            st.session_state.last_scan = datetime.now()
            st.rerun()
        st.caption("Upload .xlsx snapshots using the button above.")

        if file_log:
            st.markdown("---")
            st.markdown("**Files loaded**")
            for f in file_log:
                if f["status"] == "ok":
                    kind_label = "REACH" if f.get("kind") == "reach" else "FREQ"
                    kind_color = "#9C7A0F" if f.get("kind") == "reach" else "#0A0A0A"
                    st.markdown(
                        f'<div class="fw-file-ok">✓ {f["name"]}<br>'
                        f'<span style="color:var(--dim);font-size:11px">'
                        f'snapshot {f["snapshot_date"]} &nbsp;·&nbsp; '
                        f'<span style="color:{kind_color};font-weight:700;'
                        f'letter-spacing:.08em">{kind_label}</span>'
                        f'</span></div>',
                        unsafe_allow_html=True,
                    )
                elif f["status"] == "error":
                    st.markdown(
                        f'<div class="fw-file-err">✗ {f["name"]}<br>{f.get("error","")}</div>',
                        unsafe_allow_html=True,
                    )
                else:
                    st.markdown(
                        f'<div class="fw-file-unk">? {f["name"]} (unrecognized format)</div>',
                        unsafe_allow_html=True,
                    )

    # ── Header ────────────────────────────────────────────────────────────────
    ok_files = sum(1 for f in file_log if f["status"] == "ok")
    scan_time = st.session_state.last_scan.strftime("%-I:%M %p") if st.session_state.last_scan else "—"
    logo_html = (
        f'<img class="fw-header-logo" src="data:image/png;base64,{LOGO_B64}" alt="TKO Political">'
        f'<div class="fw-header-rule"></div>'
        if LOGO_B64 else ''
    )
    st.markdown(f"""
    <div class="fw-header">
      {logo_html}
      <div class="fw-header-text">
        <div class="fw-logo"><em>FreqWatch</em><span>Frequency Distribution Intelligence</span></div>
      </div>
      <div class="fw-pill">
        <span class="fw-pill-dot"></span>
        {scan_time} &nbsp;·&nbsp; {ok_files} snapshot{'s' if ok_files != 1 else ''}
      </div>
    </div>
    """, unsafe_allow_html=True)

    # ── Empty state ───────────────────────────────────────────────────────────
    if not snapshots:
        st.markdown(
            '<div class="fw-empty">'
            '📊 Upload one or more Trade Desk <strong>Frequency Savings &amp; Distribution (Kokai)</strong> '
            'xlsx exports using <strong>⬆ Upload Snapshot</strong> in the sidebar.'
            '</div>',
            unsafe_allow_html=True,
        )
        return

    # ── Campaign selector (if multiple advertisers/campaigns in folder) ──────
    advertisers = sorted({s["advertiser"] for s in snapshots if s["advertiser"]})
    if len(advertisers) > 1:
        adv_pick = st.selectbox("Advertiser", ["All"] + advertisers, index=1)
        if adv_pick != "All":
            snapshots = [s for s in snapshots if s["advertiser"] == adv_pick]

    # ── KPI rail (latest vs. previous) ────────────────────────────────────────
    latest = snapshots[-1]
    prev   = snapshots[-2] if len(snapshots) >= 2 else None
    k_latest = snapshot_kpis(latest)
    k_prev   = snapshot_kpis(prev) if prev else None

    label_top = f"As of {latest['snapshot_date']}"
    if prev:
        label_top += f"  •  Δ vs. {prev['snapshot_date']}"
    if latest.get("campaign"):
        label_top = f"<strong>{latest['campaign']}</strong> &nbsp;·&nbsp; {label_top}"
    if latest.get("advertiser"):
        label_top = f"{latest['advertiser']} &nbsp;·&nbsp; {label_top}"
    st.markdown(
        f'<div style="font-size:11.5px;color:var(--dim);margin-bottom:.75rem">{label_top}</div>',
        unsafe_allow_html=True,
    )

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Reach (Unique Persons)",
              fmt_int(k_latest["reach"]),
              delta=delta(k_latest["reach"], k_prev["reach"] if k_prev else None, "int"))
    k2.metric("Avg. Frequency",
              f"{k_latest['avg_freq']:.2f}" if k_latest["avg_freq"] else "—",
              delta=delta(k_latest["avg_freq"], k_prev["avg_freq"] if k_prev else None, "freq"))
    k3.metric("Reached 1× only",
              fmt_pct(k_latest["pct_1x"]),
              delta=delta(k_latest["pct_1x"], k_prev["pct_1x"] if k_prev else None, "pct_points"),
              delta_color="inverse")
    k4.metric("Reached 2–4×",
              fmt_pct(k_latest["pct_2_4x"]),
              delta=delta(k_latest["pct_2_4x"], k_prev["pct_2_4x"] if k_prev else None, "pct_points"))
    k5.metric("Reached 5–9×",
              fmt_pct(k_latest["pct_5_9x"]),
              delta=delta(k_latest["pct_5_9x"], k_prev["pct_5_9x"] if k_prev else None, "pct_points"))
    k6.metric("Reached 10×+",
              fmt_pct(k_latest["pct_10plus"]),
              delta=delta(k_latest["pct_10plus"], k_prev["pct_10plus"] if k_prev else None, "pct_points"),
              delta_color="inverse")

    # ── Charts ────────────────────────────────────────────────────────────────
    tab1, tab2, tab3, tab4 = st.tabs([
        "Animated histogram",
        "Latest snapshot",
        "Campaign Reach",
        "Ad Group Reach",
    ])

    with tab1:
        st.markdown('<div class="fw-section-head">Frequency distribution · animated across snapshots</div>',
                    unsafe_allow_html=True)
        if len(snapshots) == 1:
            st.markdown(
                '<div style="font-size:12px;color:var(--dim);margin-bottom:.5rem">'
                'Only one snapshot loaded — the animation needs at least two dates to play. '
                'Upload another export and the bars will scrub through the flight.'
                '</div>',
                unsafe_allow_html=True,
            )
        st.plotly_chart(animated_histogram_chart(snapshots), use_container_width=True,
                        config={"displaylogo": False})

    with tab2:
        st.markdown(
            f'<div class="fw-section-head">'
            f'Distribution as of {latest["snapshot_date"]}'
            f'</div>',
            unsafe_allow_html=True,
        )
        st.plotly_chart(latest_histogram_chart(latest), use_container_width=True,
                        config={"displaylogo": False})

    latest_reach = reach_snaps[-1] if reach_snaps else None

    def _reach_empty_state(missing_kind: str):
        st.markdown(
            '<div class="fw-empty" style="text-align:left">'
            'No <strong>Reach &amp; Frequency Daily</strong> export loaded yet. '
            'In The Trade Desk, run the <em>Reach and Frequency Daily</em> report for '
            'your flight window, export as .xlsx, and upload it using '
            '<strong>⬆ Upload Snapshot</strong> in the sidebar. The same upload '
            'accepts both Frequency Distribution and Reach exports — they\'re routed by '
            'sheet structure.'
            '</div>',
            unsafe_allow_html=True,
        )

    with tab3:
        st.markdown(
            f'<div class="fw-section-head">'
            f'Campaign reach &amp; frequency'
            f'{" · as of " + latest_reach["snapshot_date"] if latest_reach else ""}'
            f'</div>',
            unsafe_allow_html=True,
        )
        if not latest_reach or not latest_reach.get("campaigns"):
            _reach_empty_state("Campaign Reach")
        else:
            st.plotly_chart(
                reach_bar_line_chart(latest_reach["campaigns"], "Campaign"),
                use_container_width=True,
                config={"displaylogo": False},
            )

    with tab4:
        st.markdown(
            f'<div class="fw-section-head">'
            f'Ad group reach &amp; frequency'
            f'{" · as of " + latest_reach["snapshot_date"] if latest_reach else ""}'
            f'</div>',
            unsafe_allow_html=True,
        )
        if not latest_reach or not latest_reach.get("ad_groups"):
            _reach_empty_state("Ad Group Reach")
        else:
            st.plotly_chart(
                reach_bar_line_chart(latest_reach["ad_groups"], "Ad Group"),
                use_container_width=True,
                config={"displaylogo": False},
            )

    # ── Footnote ──────────────────────────────────────────────────────────────
    st.markdown(
        f"<div style='margin-top:2rem;font-size:11px;color:var(--dim);text-align:right'>"
        f"{len(snapshots)} snapshot{'s' if len(snapshots) != 1 else ''} loaded</div>",
        unsafe_allow_html=True,
    )


if __name__ == "__main__":
    main()

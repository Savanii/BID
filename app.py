from pathlib import Path
import io
import math
import re
import os
import shutil
import subprocess
import tempfile
from datetime import datetime, date, time, timedelta

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter


# ==============================================================================
# JSW DHARAMTAR PORT — BID LEDGER APPLICATION
# DIGITAL PROCUREMENT WORKSPACE • COMMERCIAL EVALUATION & COMPARISON SYSTEM
#
# STANDARD OPERATING PROCEDURE (SOP) — DOCUMENT ID: SOP-JSW-DP-PROC-001
# Version: 2.4 (Production Release) | Custodian: Commercial & Sourcing Dept.
#
# 1. PURPOSE:
#    Automate ingestion, normalization, side-by-side comparison, L1 detection,
#    savings calculation, and management-ready Excel export for procurement tenders.
#
# 2. OPERATIONAL MODES:
#    - Supplier Comparison: Materials, equipment, spares. Matched on Material Code.
#    - Service Comparison: Work contracts, AMC, operations. Matched on Activity No.
#
# 3. INPUT SPECIFICATIONS:
#    - Bid History: Quotations across bidding rounds, submit timestamps, LPO data.
#    - PR File: Sanctioned baseline rates and totals (Valuation/Gross Price).
#    - Questions & Terms: Incoterms, payment terms, delivery, LD, and Technical Rating.
#
# 4. CORE BUSINESS LOGIC & FORMULAS:
#    - Initially Quoted (First Bid): Earliest Event Bid Version / Submit timestamp.
#    - Negotiated (Last Bid): Latest Event Bid Version / Submit timestamp.
#    - Technical Disqualification: Vendors with "technically rejected", "disqualified",
#      or "non-compliant" ratings are flagged red and EXCLUDED from L1 calculation.
#    - L1 Unit Price: min(Quotation_s,Last) across qualified non-rejected vendors.
#    - L1 Value: L1 Unit Price * Item Quantity.
#    - Actual Savings: PR Total Value - L1 Value.
#    - Savings %: (Actual Savings / PR Total Value) * 100.
#    - L1 Grand Total: Sum of (L1 Unit Price * Quantity) for all items.
#
# 5. DATA SECURITY:
#    All file processing is performed locally in RAM. No data is sent externally.
# ==============================================================================

st.set_page_config(
    page_title="JSW Dharamtar Port — Bid Ledger",
    page_icon="⚓",
    layout="wide",
    initial_sidebar_state="collapsed",
)



# -------------------- Styling --------------------

st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;600;700;800&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500;600&display=swap');

:root{
  --jsw-blue:#00539B;
  --jsw-blue-dark:#003B70;
  --jsw-blue-deep:#002B50;
  --jsw-red:#E31E24;
  --jsw-cyan:#00A4E4;
  --ink:#12263A;
  --text:#1D2B36;
  --text-dim:#647785;
  --rule:#D8E2EA;
  --gold:#F5B82E;
  --gold-soft:#FFF3CF;
}

html, body, [class*="css"]{
  font-family:'Inter',sans-serif;
}

.stApp{
  background:
    radial-gradient(circle at 10% 0%, rgba(0,164,228,.08), transparent 28%),
    linear-gradient(180deg,#F7FAFC 0%,#EEF4F8 100%);
  color:var(--text);
}

.block-container{
  max-width:100%;
  padding-top:0.8rem;
  padding-bottom:2rem;
}

/* Hide Streamlit chrome that is not part of the application */
#MainMenu, footer, header { visibility:hidden; }

.jsw-mode-card{
  width:min(980px,100%);
  margin:4rem auto;
  background:#fff;
  border:1px solid #D8E2EA;
  border-radius:22px;
  padding:34px;
  box-shadow:0 18px 55px rgba(0,55,95,.12);
}

.jsw-mode-brand{
  display:flex;
  align-items:center;
  gap:14px;
  margin-bottom:30px;
}

.jsw-logo-box{
  width:110px;
  height:68px;
  border-radius:8px;
  background:#fff;
  box-shadow:0 5px 18px rgba(0,0,0,.12);
  display:flex;
  align-items:center;
  justify-content:center;
  overflow:hidden;
}

.jsw-logo-box img{
  width:100%;
  height:100%;
  object-fit:contain;
  transform:scale(2.2);
}

.jsw-mode-brand strong{
  display:block;
  font:800 17px Manrope,sans-serif;
  color:var(--ink);
}

.jsw-mode-brand span{
  display:block;
  font:11px 'IBM Plex Mono',monospace;
  color:#647785;
  margin-top:4px;
  text-transform:uppercase;
  letter-spacing:.08em;
}

.jsw-mode-title{
  font:800 clamp(28px,4vw,44px) Manrope,sans-serif;
  color:var(--jsw-blue-dark);
  margin:0 0 10px;
  letter-spacing:-.035em;
}

.jsw-mode-sub{
  margin:0 0 26px;
  color:#647785;
  line-height:1.6;
  max-width:720px;
}

.jsw-topband{
  position:relative;
  overflow:hidden;
  min-height:260px;
  padding:0 42px 32px;
  color:#fff;
  border-bottom:5px solid var(--jsw-red);
  border-radius:0 0 4px 4px;
  background:
    linear-gradient(90deg,rgba(0,38,73,.96) 0%,rgba(0,57,105,.88) 44%,rgba(0,57,105,.42) 100%),
    url('https://www.jsw.in/wp-content/uploads/2025/05/infra_sldr3.jpg') center/cover no-repeat;
}

.jsw-brandbar{
  display:flex;
  align-items:center;
  justify-content:space-between;
  gap:20px;
  padding:18px 0 28px;
}

.jsw-brand{
  display:flex;
  align-items:center;
  gap:13px;
}

.jsw-mark{
  display:flex;
  align-items:center;
  justify-content:center;
  width:112px;
  height:70px;
  padding:7px 10px;
  background:#fff;
  border-radius:8px;
  box-shadow:0 5px 18px rgba(0,0,0,.2);
  overflow:hidden;
}

.jsw-mark img{
  width:100%;
  height:100%;
  object-fit:contain;
  transform:scale(2.2);
}

.jsw-brand-copy strong{
  display:block;
  font-size:15px;
  letter-spacing:.04em;
  text-transform:uppercase;
}

.jsw-port-chip{
  border:1px solid rgba(255,255,255,.28);
  background:rgba(255,255,255,.10);
  border-radius:999px;
  padding:8px 13px;
  font-size:11px;
  font-weight:700;
  letter-spacing:.08em;
  text-transform:uppercase;
}

.jsw-eyebrow{
  font:11px 'IBM Plex Mono',monospace;
  letter-spacing:.18em;
  text-transform:uppercase;
  color:#A9E6FF;
  margin:0 0 8px;
}

.jsw-hero-title{
  font:800 clamp(30px,4vw,52px) Manrope,sans-serif;
  margin:0 0 8px;
  letter-spacing:-.035em;
  line-height:1.04;
}

.jsw-hero-title span{ color:#6DD7FF; }

.jsw-hero-sub{
  margin:0;
  font-size:14px;
  color:#D8EAF5;
  max-width:720px;
  line-height:1.65;
}

.jsw-pills{
  display:flex;
  flex-wrap:wrap;
  gap:9px;
  margin-top:18px;
}

.jsw-pill{
  padding:7px 11px;
  border-radius:999px;
  background:rgba(255,255,255,.11);
  border:1px solid rgba(255,255,255,.18);
  color:#EAF7FF;
  font-size:11px;
  font-weight:700;
}

.kpi-card{
  border:1px solid #D8E2EA;
  border-radius:12px;
  background:linear-gradient(135deg,#fff,#F5FAFD);
  box-shadow:0 5px 18px rgba(0,55,95,.06);
  padding:14px;
  min-height:76px;
}

.kpi-icon{
  width:38px;
  height:38px;
  border-radius:10px;
  background:#E8F6FD;
  display:flex;
  align-items:center;
  justify-content:center;
  font-size:18px;
  margin-bottom:6px;
}

.kpi-title{
  font-size:14px;
  font-weight:800;
  color:#12263A;
}

.kpi-sub{
  font-size:10px;
  color:#647785;
  margin-top:3px;
  text-transform:uppercase;
  letter-spacing:.06em;
}

.section-label{
  font:700 10px 'IBM Plex Mono',monospace;
  letter-spacing:.08em;
  text-transform:uppercase;
  color:#647785;
  margin:8px 0 5px;
}

.help-text{
  font-size:11px;
  color:#647785;
  line-height:1.5;
  margin:0 0 8px;
}

.legend{
  display:flex;
  align-items:center;
  gap:8px;
  padding:12px 3px 10px;
  font-size:12px;
  color:#647785;
}

.legend-swatch{
  width:12px;
  height:12px;
  border-radius:3px;
  background:#FFF3CF;
  border:1px solid #F5B82E;
  display:inline-block;
}

.preview-wrap{
  width:100%;
  overflow:auto;
  border:1px solid #D8E2EA;
  border-radius:12px;
  box-shadow:0 10px 30px rgba(0,55,95,.08);
  background:#fff;
}

.ledger{
  border-collapse:separate;
  border-spacing:0;
  width:max-content;
  min-width:100%;
  font-size:12px;
  background:#fff;
}

.ledger th{
  background:#003B70;
  color:#fff;
  font-family:'IBM Plex Mono',monospace;
  font-weight:500;
  font-size:11px;
  text-align:left;
  padding:10px 12px;
  border-bottom:3px solid #E31E24;
  white-space:nowrap;
  position:sticky;
  top:0;
  z-index:5;
}

.ledger td{
  padding:8px 12px;
  border-bottom:1px solid #D8E2EA;
  vertical-align:top;
  white-space:pre-wrap;
  max-width:340px;
  overflow-wrap:anywhere;
  background:#fff;
}

.ledger .label{
  position:sticky;
  left:0;
  z-index:4;
  min-width:290px;
  max-width:290px;
  font-family:'IBM Plex Mono',monospace;
  font-weight:700;
  color:#003B70;
  border-right:1px solid #B8C9D7;
  background:#fff;
}

.ledger .item-label{
  background:#EAF3F9;
  font-family:'Manrope',sans-serif;
  font-size:14px;
  font-weight:800;
}

.ledger .item-row td{
  background:#EAF3F9;
  font-weight:700;
  border-top:2px solid #BBD7E7;
}

.ledger .item-row td.label{
  background:#EAF3F9;
}

.ledger .section-row td{
  background:#D9EAF7 !important;
  color:#003B70 !important;
  font-weight:800 !important;
}

.ledger .commercial td{
  background:#fff !important;
  color:#003B70;
  box-shadow:none !important;
  font-weight:400;
}

.ledger .blank{
  background:#FFF2CC !important;
  color:#8A6500 !important;
  box-shadow:inset 0 0 0 1px #F5B82E !important;
}

.ledger .lowest{
  background:#E7F6EC !important;
  color:#146C43 !important;
  font-weight:800 !important;
  box-shadow:inset 0 0 0 1px #42A86B !important;
}

.ledger .highest{
  background:#fff !important;
  color:#222 !important;
  font-weight:400 !important;
  box-shadow:none !important;
}

/* White spacer column placed after every vendor block */
.ledger .vsp{
  width:28px !important;
  min-width:28px !important;
  max-width:28px !important;
  padding:0 !important;
  background:#fff !important;
  border:none !important;
  box-shadow:none !important;
}

.l1-badge{
  display:inline-block;
  margin-left:6px;
  padding:2px 5px;
  border-radius:999px;
  background:#F5B82E;
  color:#4B3500;
  font:600 9px 'IBM Plex Mono',monospace;
}

.ledger td.rejected-cell{
  background:#FCE8E6 !important;
  color:#C00000 !important;
}

.ledger th.rejected-th{
  background:#E31E24 !important;
  color:#fff !important;
}

.small-note{
  color:#647785;
  font-size:11px;
}

div[data-testid="stDownloadButton"] button{
  background:#E31E24 !important;
  color:#fff !important;
  border-color:#E31E24 !important;
  font-weight:800 !important;
}

div[data-testid="stFileUploader"] section{
  border:1.5px dashed #9DB8CC;
  border-radius:12px;
  background:#F9FCFE;
  min-height:104px;
  padding:8px 10px;
  transition:all .2s ease;
}
div[data-testid="stFileUploader"] section:hover{
  border-color:#00539B;
  background:#F3F9FD;
}
div[data-testid="stFileUploader"] button{
  background:#00539B !important;
  color:#fff !important;
  border-radius:7px !important;
  font-weight:700 !important;
}
div[data-testid="stFileUploader"] small{
  color:#647785 !important;
}
.upload-panel{
  background:#fff;
  border:1px solid #D8E2EA;
  border-radius:15px;
  padding:15px 16px 12px;
  box-shadow:0 7px 22px rgba(0,55,95,.06);
  height:100%;
}
.upload-panel .upload-title{
  display:flex;
  align-items:center;
  gap:9px;
  color:#003B70;
  font:800 14px Manrope,sans-serif;
  margin-bottom:3px;
}
.upload-panel .upload-sub{
  color:#647785;
  font-size:11px;
  line-height:1.45;
  margin-bottom:8px;
}
.status-panel{
  background:#F7FAFC;
  border:1px solid #D8E2EA;
  border-radius:12px;
  padding:10px 12px;
  margin-top:10px;
}
.status-ok{color:#146C43;font-weight:700;}
.status-muted{color:#647785;}


.stButton > button{
  border-radius:9px !important;
  font-weight:700 !important;
}

@media(max-width:900px){
  .jsw-topband{padding-left:20px;padding-right:20px;}
  .jsw-port-chip{display:none;}
  .jsw-mode-card{margin:2rem auto;}
}
</style>
""",
    unsafe_allow_html=True,
)


# -------------------- Constants & Logo Resolution --------------------

# Embedded base64 logo (Guarantees logo is always visible on every site/machine)
FALLBACK_LOGO_B64 = "iVBORw0KGgoAAAANSUhEUgAAAMgAAADICAYAAACtWK6eAAAAGXRFWHRTb2Z0d2FyZQBBZG9iZSBJbWFnZVJlYWR5ccllPAAAAyFpVFh0WE1MOmNvbS5hZG9iZS54bXAAAAAAADw/eHBhY2tldCBiZWdpbj0i77u/IiBpZD0iVzVNME1wQ2VoaUh6cmVTek5UY3prYzlkIj8+IDx4OnhtcG1ldGEgeG1sbnM6eD0iYWRvYmU6bnM6bWV0YS8iIHg6eG1wdGs9IkFkb2JlIFhNUCBDb3JlIDUuNS1jMDE0IDc5LjE1MTQ4MSwgMjAxMy8wMy8xMy0xMjowOToxNSAgICAgICAgIj4gPHJkZjpSREYgeG1sbnM6cmRmPSJodHRwOi8vd3d3LnczLm9yZy8xOTk5LzAyLzIyLXJkZi1zeW50YXgtbnMjIj4gPHJkZjpEZXNjcmlwdGlvbiByZGY6YWJvdXQ9IiIgeG1sbnM6eG1wPSJodHRwOi8vbnMuYWRvYmUuY29tL3hhcC8xLjAvIiB4bWxuczp4bXBNTT0iaHR0cDovL25zLmFkb2JlLmNvbS94YXAvMS4wL21tLyIgeG1sbnM6c3RSZWY9Imh0dHA6Ly9ucy5hZG9iZS5jb20veGFwLzEuMC9zVHlwZS9SZXNvdXJjZVJlZiMiIHhtcDpDcmVhdG9yVG9vbD0iQWRvYmUgUGhvdG9zaG9wIENDIChXaW5kb3dzKSIgeG1wTU06SW5zdGFuY2VJRD0ieG1wLmlpZDo1OTMzOTQ3Q0E3OTgxMUVCQTg3M0FGQ0UwRUJCODEwNCIgeG1wTU06RG9jdW1lbnRJRD0ieG1wLmRpZDo1OTMzOTQ3REE3OTgxMUVCQTg3M0FGQ0UwRUJCODEwNCI+IDx4bXBNTTpEZXJpdmVkRnJvbSBzdFJlZjppbnN0YW5jZUlEPSJ4bXAuaWlkOjU5MzM5NDdBQTc5ODExRUJBODczQUZDRTBFQkI4MTA0IiBzdFJlZjpkb2N1bWVudElEPSJ4bXAuZGlkOjU5MzM5NDdCQTc5ODExRUJBODczQUZDRTBFQkI4MTA0Ii8+IDwvcmRmOkRlc2NyaXB0aW9uPiA8L3JkZjpSREY+IDwveDp4bXBtZXRhPiA8P3hwYWNrZXQgZW5kPSJyIj8+JziIbgAAH1ZJREFUeNrsnQuUXWd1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"

# Multi-site search directories for JSW logo
LOGO_SEARCH_DIRS = [
    Path(__file__).parent / "Images",
    Path(__file__).parent,
    Path.cwd() / "Images",
    Path.cwd(),
    Path(r"C:\Users\Admin\Downloads\BID\Images"),
    Path(r"C:\Users\Admin\Downloads\BID"),
    Path(r"D:\BID\Images"),
    Path(r"D:\BID"),
]

# Supported logo filenames
LOGO_CANDIDATES = [
    "jsw.png",
    "Logo.png",
    "logo.png",
    "JSW.png",
    "jsw-logo.png",
    "JSW-logo.png",
    "Jsw-Steel-Logo-Small.png",
    "jsw.jpg",
    "JSW.jpg",
    "jsw.jpeg",
    "JSW.jpeg",
]

def get_logo_path():
    for directory in LOGO_SEARCH_DIRS:
        try:
            if not directory.exists():
                continue
            for filename in LOGO_CANDIDATES:
                logo_path = directory / filename
                if logo_path.exists() and logo_path.is_file():
                    return str(logo_path.resolve())
        except Exception:
            continue
    return ""

def logo_data_uri():
    logo_path = get_logo_path()
    if logo_path:
        try:
            import base64
            import mimetypes
            mime = mimetypes.guess_type(logo_path)[0] or "image/png"
            data = Path(logo_path).read_bytes()
            if data:
                return f"data:{mime};base64,{base64.b64encode(data).decode('ascii')}"
        except Exception:
            pass
    # Fallback to embedded base64 logo: ensures the logo is always rendered on every site
    return f"data:image/png;base64,{FALLBACK_LOGO_B64}"

LOGO_PATH = get_logo_path()
LOGO_SRC = logo_data_uri()


TARGET_TERMS = [
    ("Taxes, Duties & Freight Charges", None, True),
    ("P&F %", "pf", False),
    ("Freight Charges", "freight", False),
    ("GST", "gst", False),
    ("Tax Codes", "taxCodes", False),
    ("Sub Total (B)", "subtotal", False),
    ("Total (A+B)", "totalAB", False),
    ("LCITC in Crores", "lcitc", False),
    ("JSW Terms & Conditions", None, True),
    ("Lot /Item Bid version", "lotBid", False),
    ("Event Bid version", "eventBid", False),
    ("Incoterms", "incoterms", False),
    ("Incoterms Location", "incotermsLocation", False),
    ("Delivery schedule (In Weeks)", "delivery", False),
    ("Price Validity", "priceValidity", False),
    ("Standard Payment Terms", "payment", False),
    ("Warranty", "warranty", False),
    ("Is LD Clause Applicable ?", "ldApplicable", False),
    ("LD Clause", "ldClause", False),
    ("LD for non achievement of performance parameters", "ldPerformance", False),
    ("Cumulative LD", "cumulativeLd", False),
    ("Supplier - Please select vendor category", "category", False),
    ("Please Select Acceptance of GTC(General Terms and Condition)", "gtc", False),
    ("Scope of Work/Supply", "scope", False),
]


# -------------------- Helpers --------------------

def norm(v):
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except Exception:
        pass
    return str(v).strip()


def is_numeric(v):
    if v is None or norm(v) == "":
        return False
    if isinstance(v, bool):
        return False
    try:
        s = norm(v).replace(",", "")
        # JS version deliberately permits currency/other non-digit chars.
        s = re.sub(r"[^\d.\-]", "", s)
        if s in {"", "-", ".", "-."}:
            return False
        float(s)
        return True
    except Exception:
        return False


def to_num(v):
    s = norm(v).replace(",", "")
    s = re.sub(r"[^\d.\-]", "", s)
    return float(s)


def format_num(v):
    if not is_numeric(v):
        return ""
    return f"{int(round(to_num(v))):,}"


def header_index(headers, name):
    n = name.lower()
    for i, h in enumerate(headers):
        if norm(h).lower() == n:
            return i
    return -1


def find_header(headers, names):
    for name in names:
        idx = header_index(headers, name)
        if idx >= 0:
            return idx
    for name in names:
        n = name.lower()
        for i, h in enumerate(headers):
            if n in norm(h).lower():
                return i
    return -1


def val(row, headers, names):
    """Look up a value by header name on an actual data row (pandas Series).

    IMPORTANT: `row` must be a full-width row that lines up positionally with
    `headers` (e.g. a raw dataframe row). Passing a small summary dict here
    (like the {lotBid, eventBid, submitDate, submitTime} bid-identity dict)
    will silently return "" for most fields, because `len(row)` no longer
    matches the header layout.
    """
    idx = find_header(headers, names)
    if idx < 0:
        return ""
    if hasattr(row, "iloc"):
        return row.iloc[idx] if idx < len(row) else ""
    return ""


def first_non_blank(rows, headers, names):
    for _, r in rows.iterrows():
        v = val(r, headers, names)
        if norm(v) != "":
            return v
    return ""


def clean_lpo_number(v):
    """Return only the actual LPO number from a composite source value.

    Examples:
        0930007365,INR,20230331 -> 0930007365
        0930007365 -> 0930007365
    """
    s = norm(v)
    if not s:
        return ""
    # Bid History may store LPO Number as: LPO_NO,CURRENCY,DATE
    # We only want the first component.
    return s.split(",", 1)[0].strip()


def normalize_vendor_name(v):
    """Normalize supplier/vendor names so RFP vendor headers match Bid History."""
    s = norm(v)
    if not s:
        return ""
    s = re.sub(r"\s*\(ACM_[^)]+\)\s*$", "", s, flags=re.I)
    s = re.sub(r"\s+", " ", s)
    s = re.sub(r"[.·]+$", "", s).strip()
    return s.casefold()


def build_supplier_terms_lookup(terms_file):
    """Read the third Questions & Terms workbook and map answers by supplier."""
    if terms_file is None:
        return {}, "Not uploaded"

    sheets, names = read_excel_file(terms_file)
    if not names:
        return {}, "Questions & Terms file has no sheets"

    sheet_name = None
    for n in names:
        nl = norm(n).casefold()
        if "question" in nl or "term" in nl:
            sheet_name = n
            break
    if not sheet_name:
        for n in names:
            nl = norm(n).casefold()
            if "technical" in nl or "eval" in nl:
                sheet_name = n
                break
    if not sheet_name:
        sheet_name = names[0]

    raw = sheets[sheet_name]
    if raw.empty or len(raw) < 2:
        return {}, "Questions & Terms file is empty or incomplete"

    header_row = -1
    for i in range(min(15, len(raw))):
        row_vals = [norm(x).lower() for x in raw.iloc[i]]
        if any("name" in x for x in row_vals) or any("term" in x for x in row_vals) or any("question" in x for x in row_vals):
            header_row = i
            break
    if header_row < 0:
        header_row = 0

    headers = [norm(x) for x in raw.iloc[header_row].tolist()]
    answer_row = raw.iloc[header_row + 1] if len(raw) > header_row + 1 else pd.Series()
    name_idx = find_header(headers, ["Name", "Question", "Term", "Description"])
    type_idx = find_header(headers, ["Type"])
    term_idx = find_header(headers, ["Term"])

    if name_idx < 0 and term_idx < 0:
        return {}, 'Column "Name" or "Term" not found in Questions & Terms file'
    if name_idx < 0:
        name_idx = term_idx

    vendor_answer_cols = []
    for col_idx, header in enumerate(headers):
        marker = norm(answer_row.iloc[col_idx] if col_idx < len(answer_row) else "")
        if marker.casefold() == "answer":
            vendor_key = normalize_vendor_name(header)
            if vendor_key:
                vendor_answer_cols.append((col_idx, vendor_key))

    # Fallback: if no explicit "Answer" marker row exists, use any column after the question columns
    if not vendor_answer_cols:
        for col_idx, header in enumerate(headers):
            if col_idx in (name_idx, type_idx, term_idx):
                continue
            vendor_key = normalize_vendor_name(header)
            if vendor_key:
                vendor_answer_cols.append((col_idx, vendor_key))

    if not vendor_answer_cols:
        return {}, 'No supplier "Answer" columns found in Questions & Terms file'

    aliases = {
        "incoterms": ["Incoterms"],
        "incotermsLocation": ["Incoterms Location"],
        "delivery": ["Delivery schedule (In Weeks)", "Delivery schedule (In weeks)"],
        "priceValidity": [
            "Price Validity",
            "Price validity",
            "Validity of Price",
            "Price Validity (in days)",
        ],
        "payment": ["Standard Payment Terms"],
        "warranty": ["Warranty", "Warranty for replaced parts"],
        "ldApplicable": [
            "Is LD Clause Applicable ?",
            "Is LD clause applicable?",
            "Is LD clause applicable",
        ],
        "ldClause": ["LD Clause"],
        "ldPerformance": ["LD for non achievement of performance parameters"],
        "cumulativeLd": ["Cumulative LD"],
        "category": ["Supplier - Please select vendor category"],
        "gtc": ["Please Select Acceptance of GTC(General Terms and Condition)"],
        "scope": ["Scope of Work/Supply"],
        "freight": [
            "Freight Charges",
            "Freight charges",
            "Freight",
            "Freight Charge",
            "Freight Charges (in Rs)",
            "Freight Charges (in INR)",
            "Freight Charges (In INR)",
            "Freight Charges (In Rs)",
        ],
        "contactNumber": [
            "Contact Number",
            "Contact No",
            "Contact Number (Kindly provide your 10 digits contact number for ease of communication in case of any queries related to Commercial details)",
            "Mobile Number",
            "Mobile No",
        ],
        "email": [
            "Email",
            "Email ID",
            "Email Address",
            "E-mail",
            "E-mail ID",
        ],
        "technicalRating": [
            "Technical Rating",
            "Technical rating",
            "Technical Score",
            "Technical score",
            "Technical Evaluation Rating",
            "Technical Evaluation Score",
            "Technical Rating / Score",
            "Technical Recommendation",
            "Technical recommendation",
            "Technical Status",
            "Technical status",
            "Technical Evaluation",
            "Technical evaluation",
            "Technical Clearance",
            "Technical clearance",
            "Technical Acceptance",
            "Technical compliance",
            "Technical Compliance",
            "Technical remarks",
            "Technical Remarks",
            "Tech Rating",
            "Tech Score",
            "Vendor Technical Rating",
        ],
    }

    def qnorm(value):
        return re.sub(r"\s+", " ", norm(value).casefold()).strip()

    alias_to_field = {}
    for field, names_for_field in aliases.items():
        for question in names_for_field:
            alias_to_field[qnorm(question)] = field

    lookup = {vendor_key: {} for _, vendor_key in vendor_answer_cols}

    # The header can occur below the first row, so begin after the detected
    # header and the following Answer-marker row (not at a fixed row index).
    for _, row in raw.iloc[header_row + 2:].iterrows():
        row_type = norm(row.iloc[type_idx]).casefold() if type_idx >= 0 and type_idx < len(row) else ""

        # Question rows normally use Name; line items use Term. Some versions
        # of the workbook place the technical assessment text in Term, so use
        # it as a fallback when Name is empty or does not identify the rating.
        name_question = norm(row.iloc[name_idx]) if name_idx < len(row) else ""
        term_question = norm(row.iloc[term_idx]) if term_idx >= 0 and term_idx < len(row) else ""
        if row_type == "line item" and term_idx >= 0:
            question = term_question or name_question
        else:
            question = name_question or term_question
            if term_question and not re.search(r"technical|tech\b", question, re.I) and re.search(r"technical|tech\b", term_question, re.I):
                question = term_question
        if not question:
            continue

        field = alias_to_field.get(qnorm(question))
        if not field and qnorm(question).startswith("warranty for replaced parts"):
            field = "warranty"
        # Questions & Terms files can use slightly different wording for the
        # technical assessment field. Treat a question containing both
        # "technical" and "rating/score/evaluation" as Technical Rating.
        if not field:
            q = qnorm(question)
            if "technical" in q or re.search(r"\btech\b", q):
                if any(word in q for word in (
                    "rating", "score", "evaluation", "recommendation",
                    "status", "acceptance", "clearance", "compliance",
                    "remarks", "result", "suitability", "approval", "qualified",
                    "assessment", "technicality"
                )):
                    field = "technicalRating"
                elif not any(w in q for w in ("commercial", "tax", "gst", "price", "delivery", "payment", "freight")):
                    field = "technicalRating"
        if not field:
            continue

        # Technical assessment rows are sometimes labelled with a Type other
        # than "Question" (for example Technical Evaluation/Rating). Do not
        # discard a successfully identified technical rating because of that.
        if row_type and row_type != "question" and not (
            field == "scope" and row_type == "line item"
        ) and field != "technicalRating":
            continue

        for col_idx, vendor_key in vendor_answer_cols:
            value = norm(row.iloc[col_idx] if col_idx < len(row) else "")
            if value and not lookup[vendor_key].get(field):
                lookup[vendor_key][field] = value

    count = sum(1 for values in lookup.values() if values)
    return lookup, f"{count} vendor term profiles loaded from Questions & Terms"


def get_supplier_terms(terms_lookup, supplier):
    if not terms_lookup:
        return {}
    key = normalize_vendor_name(supplier)
    if key in terms_lookup:
        return terms_lookup[key]
    for vendor_key, values in terms_lookup.items():
        if key and (key in vendor_key or vendor_key in key):
            return values
    # Word-overlap fallback
    key_words = set(w for w in key.split() if len(w) > 3)
    if key_words:
        for vendor_key, values in terms_lookup.items():
            vk_words = set(w for w in vendor_key.split() if len(w) > 3)
            if key_words & vk_words:
                return values
    return {}


def parse_bid_version(v):
    s = norm(v)
    if not s:
        return -1
    m = re.search(r"[-+]?\d+(?:\.\d+)?", s)
    return float(m.group(0)) if m else -1


def parse_compact_date_digits(s):
    if not re.fullmatch(r"\d{6,8}", s):
        return None
    year = s[-4:]
    rest = s[:-4]
    y = int(year)
    if y < 1900 or y > 2200:
        return None

    for ml in (1, 2):
        if ml >= len(rest):
            continue
        dl = len(rest) - ml
        if dl < 1 or dl > 2:
            continue
        mo = int(rest[:ml])
        d = int(rest[ml:])
        if 1 <= mo <= 12 and 1 <= d <= 31:
            try:
                datetime(y, mo, d)
                return mo, d, y
            except ValueError:
                pass
    return None


def format_submit_date(v):
    if v is None or norm(v) == "":
        return ""

    if isinstance(v, pd.Timestamp):
        return v.strftime("%d/%m/%Y")

    if isinstance(v, datetime):
        return v.strftime("%d/%m/%Y")

    if isinstance(v, date):
        return v.strftime("%d/%m/%Y")

    s = norm(v)

    m = re.match(r"^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$", s)
    if m:
        # Source is month/day/year.
        return f"{int(m.group(2)):02d}/{int(m.group(1)):02d}/{m.group(3)}"

    if re.fullmatch(r"\d{6,8}", s):
        parsed = parse_compact_date_digits(s)
        if parsed:
            mo, d, y = parsed
            return f"{d:02d}/{mo:02d}/{y}"

    if re.fullmatch(r"\d{4,6}(?:\.\d+)?", s):
        n = float(s)
        if 20000 < n < 60000:
            dt = datetime(1899, 12, 30) + timedelta(days=round(n))
            return dt.strftime("%d/%m/%Y")

    return s


def format_submit_time(v):
    if v is None or norm(v) == "":
        return ""

    if isinstance(v, pd.Timestamp):
        return v.strftime("%H:%M:%S")

    if isinstance(v, datetime):
        return v.strftime("%H:%M:%S")

    if isinstance(v, time):
        return v.strftime("%H:%M:%S")

    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if 0 < float(v) < 1:
            total = round(float(v) * 86400)
            h = total // 3600
            total -= h * 3600
            mi = total // 60
            sec = total - mi * 60
            return f"{h:02d}:{mi:02d}:{sec:02d}"

    s = norm(v)

    if re.fullmatch(r"0?\.\d+", s):
        frac = float(s)
        if 0 < frac < 1:
            total = round(frac * 86400)
            h = total // 3600
            total -= h * 3600
            mi = total // 60
            sec = total - mi * 60
            return f"{h:02d}:{mi:02d}:{sec:02d}"

    m = re.match(r"^(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?", s)
    if m:
        return f"{int(m.group(1)):02d}:{int(m.group(2)):02d}:{int(m.group(3) or 0):02d}"

    m = re.match(r"^(\d{1,2})(\d{2})(\d{2})$", s)
    if m:
        h, mi, sec = map(int, m.groups())
        if h <= 23 and mi <= 59 and sec <= 59:
            return f"{h:02d}:{mi:02d}:{sec:02d}"

    return s


def bid_datetime_value(row, headers):
    d = format_submit_date(val(row, headers, ["Submit Date"]))
    t = format_submit_time(val(row, headers, ["Submit Time"]))
    if not d:
        return 0

    try:
        dm = [int(x) for x in d.split("/")]
        tm = [int(x) for x in (t or "00:00:00").split(":")]
        if len(dm) != 3:
            return 0
        return datetime(dm[2], dm[1] - 0 + 0, 1).replace(
            month=dm[1], day=dm[0],
            hour=tm[0] if tm else 0,
            minute=tm[1] if len(tm) > 1 else 0,
            second=tm[2] if len(tm) > 2 else 0,
        ).timestamp()
    except Exception:
        return 0


def compare_bid_rows(a, b, headers):
    ae = parse_bid_version(val(a, headers, ["Event Bid Version", "Event Bid version"]))
    be = parse_bid_version(val(b, headers, ["Event Bid Version", "Event Bid version"]))
    if ae != be:
        return -1 if ae < be else 1

    ad = bid_datetime_value(a, headers)
    bd = bid_datetime_value(b, headers)
    if ad != bd:
        return -1 if ad < bd else 1

    al = parse_bid_version(val(a, headers, ["Lot/Item Bid Version", "Lot /Item Bid version"]))
    bl = parse_bid_version(val(b, headers, ["Lot/Item Bid Version", "Lot /Item Bid version"]))
    return -1 if al < bl else (1 if al > bl else 0)


def sort_rows_by_bid(df, headers):
    if df.empty:
        return df.copy()
    return df.assign(
        __event=df.apply(lambda r: parse_bid_version(val(r, headers, ["Event Bid Version", "Event Bid version"])), axis=1),
        __dt=df.apply(lambda r: bid_datetime_value(r, headers), axis=1),
        __lot=df.apply(lambda r: parse_bid_version(val(r, headers, ["Lot/Item Bid Version", "Lot /Item Bid version"])), axis=1),
    ).sort_values(["__event", "__dt", "__lot"], kind="stable").drop(
        columns=["__event", "__dt", "__lot"]
    )


def same_bid_group(a, b, headers):
    """Whether two rows belong to the same bid submission.

    Both `a` and `b` must be actual data rows (pandas Series) that line up
    with `headers` — never the compact {lotBid, eventBid, submitDate,
    submitTime} summary dict produced for display purposes.
    """
    if a is None or b is None:
        return False

    ae = norm(val(a, headers, ["Event Bid Version", "Event Bid version"]))
    be = norm(val(b, headers, ["Event Bid Version", "Event Bid version"]))
    ad = bid_datetime_value(a, headers)
    bd = bid_datetime_value(b, headers)

    if ae and be and ae == be and ad == bd:
        return True

    al = norm(val(a, headers, ["Lot/Item Bid Version", "Lot /Item Bid version"]))
    bl = norm(val(b, headers, ["Lot/Item Bid Version", "Lot /Item Bid version"]))
    return bool(al and bl and al == bl and ad == bd)


def get_vendor_bid_rows(rows, headers):
    """Identify each supplier's first and last submitted bid.

    Returns both a compact display dict (first/last) used for the
    Requisition/Lot/Event/Submit-Date preview rows, AND the actual full data
    rows (firstRow/lastRow) that must be used for any header-based lookup
    (same_bid_group / bid_field_value / aggregate_bid_field / item-price
    matching). The compact dict is too narrow for positional header lookups
    and must never be passed into val()/same_bid_group().
    """
    base_id = first_non_blank(rows, headers, ["Requisition ID"])

    mask = rows.apply(
        lambda r: any(
            norm(val(r, headers, names)) != ""
            for names in [
                ["Event Bid Version", "Event Bid version"],
                ["Lot/Item Bid Version", "Lot /Item Bid version"],
                ["Submit Date"],
                ["Submit Time"],
            ]
        ),
        axis=1,
    )
    identity_rows = rows[mask]
    if identity_rows.empty:
        return {"baseId": base_id, "first": None, "last": None, "firstRow": None, "lastRow": None}

    sorted_df = sort_rows_by_bid(identity_rows, headers)

    def make_bid(r):
        if r is None:
            return None
        return {
            "lotBid": val(r, headers, ["Lot/Item Bid Version", "Lot /Item Bid version"]),
            "eventBid": val(r, headers, ["Event Bid Version", "Event Bid version"]),
            "submitDate": val(r, headers, ["Submit Date"]),
            "submitTime": val(r, headers, ["Submit Time"]),
        }

    first = sorted_df.iloc[0]
    last = sorted_df.iloc[-1]
    return {
        "baseId": base_id,
        "first": make_bid(first),
        "last": make_bid(last),
        "firstRow": first,
        "lastRow": last,
    }


def bid_field_value(supplier_rows, bid_row, headers, names):
    """Look up a field's value for the given bid.

    `bid_row` must be an actual full data row (pandas Series) — pass
    firstRow/lastRow from get_vendor_bid_rows(), not the compact
    first/last summary dict.
    """
    if bid_row is None:
        return ""

    # Exact bid-group match first.
    matching = supplier_rows[
        supplier_rows.apply(lambda r: same_bid_group(r, bid_row, headers), axis=1)
    ]
    for _, r in matching.iterrows():
        v = val(r, headers, names)
        if norm(v) != "":
            return norm(v)

    bid_event = norm(val(bid_row, headers, ["Event Bid Version", "Event Bid version"]))
    bid_date = bid_datetime_value(bid_row, headers)
    bid_lot = norm(val(bid_row, headers, ["Lot/Item Bid Version", "Lot /Item Bid version"]))

    # Commercial rows frequently carry Event Bid Version but not the same
    # Lot/Item version or submission timestamp as item rows.
    if bid_event:
        rows = supplier_rows[supplier_rows.apply(
            lambda r: norm(val(r, headers, ["Event Bid Version", "Event Bid version"])) == bid_event,
            axis=1,
        )]
        for _, r in rows.iterrows():
            v = val(r, headers, names)
            if norm(v) != "":
                return norm(v)

    # Fallback to the same submission timestamp.
    if bid_date:
        rows = supplier_rows[supplier_rows.apply(
            lambda r: bid_datetime_value(r, headers) == bid_date, axis=1
        )]
        for _, r in rows.iterrows():
            v = val(r, headers, names)
            if norm(v) != "":
                return norm(v)

    # Final fallback to Lot/Item Bid Version.
    if bid_lot:
        rows = supplier_rows[supplier_rows.apply(
            lambda r: norm(val(r, headers, ["Lot/Item Bid Version", "Lot /Item Bid version"])) == bid_lot,
            axis=1,
        )]
        for _, r in rows.iterrows():
            v = val(r, headers, names)
            if norm(v) != "":
                return norm(v)

    return ""

def clean_material_code(v):
    s = norm(v)
    if not s:
        return ""

    m = re.match(r"^(\d+)", s)
    if m:
        return m.group(1).lstrip("0") or "0"

    sci = re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)[eE][+-]?\d+", s)
    if sci:
        try:
            return format(int(float(s)), "d")
        except Exception:
            return s
    return s


def clean_item_text(v):
    s = norm(v)
    if not s:
        return ""

    m = re.search(r"SYSTEM\s*LUMEN\s+OUTPUT\s*:", s, re.I)
    if m:
        s = s[m.start():]
        s = re.sub(r"^SYSTEM\s*LUMEN\s+", "", s, flags=re.I)

    driver = re.search(r";?\s*DRIVER(?:\s+SURGE\s+PROTECTION)?", s, re.I)
    if driver:
        s = s[:driver.start()] + "DRIVER"

    return s.strip()


def expand_scientific_text(v):
    s = norm(v)
    if not s:
        return ""
    if not re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)[eE][+-]?\d+", s):
        return s
    try:
        return format(int(float(s)), "d")
    except Exception:
        return s


def excel_value(v):
    if v is None or norm(v) == "":
        return ""
    if isinstance(v, str):
        s = v.strip()
        if re.search(r"[A-Za-z%/:]", s):
            return s
    if is_numeric(v):
        n = to_num(v)
        return int(round(n))
    return v


def display_meta_value(field, v):
    if field == "submitDate":
        return format_submit_date(v)
    if field == "submitTime":
        return format_submit_time(v)
    return norm(v)


def item_sort_key(v):
    parts = norm(v).split(".")
    out = []
    for p in parts:
        try:
            out.append((0, int(p)))
        except Exception:
            out.append((1, p.lower()))
    return out


def format_item_order(v):
    s = norm(v)
    if not s:
        return ""
    m = re.fullmatch(r"(\d+)\.(\d+)", s)
    if m:
        return f"{m.group(1)}.{int(m.group(2)):02d}"
    return s


# -------------------- File loading --------------------

def read_excel_file(uploaded_file):
    if uploaded_file is None:
        return None, []

    name = uploaded_file.name.lower()
    data = uploaded_file.getvalue()

    if name.endswith(".csv"):
        df = pd.read_csv(io.BytesIO(data), header=None, dtype=object)
        return {"Sheet1": df}, ["Sheet1"]

    try:
        xls = pd.ExcelFile(io.BytesIO(data))
    except ImportError as exc:
        # .xls files require xlrd. If xlrd is not installed, fall back to
        # LibreOffice when available so the Questions & Terms .xls file can
        # still be uploaded without changing the user's workbook.
        if not name.endswith(".xls") or shutil.which("libreoffice") is None:
            raise exc

        with tempfile.TemporaryDirectory() as tmp:
            source = os.path.join(tmp, "source.xls")
            with open(source, "wb") as fh:
                fh.write(data)

            result = subprocess.run(
                [
                    "libreoffice",
                    "--headless",
                    "--convert-to",
                    "xlsx",
                    "--outdir",
                    tmp,
                    source,
                ],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                check=False,
            )
            converted = os.path.join(tmp, "source.xlsx")
            if result.returncode != 0 or not os.path.exists(converted):
                raise RuntimeError(
                    "Could not read the .xls file. Please install xlrd or LibreOffice."
                ) from exc

            with open(converted, "rb") as fh:
                converted_data = fh.read()
            xls = pd.ExcelFile(io.BytesIO(converted_data))
            sheets = {}
            for sheet in xls.sheet_names:
                sheets[sheet] = pd.read_excel(
                    io.BytesIO(converted_data),
                    sheet_name=sheet,
                    header=None,
                    dtype=object,
                )
            return sheets, xls.sheet_names

    sheets = {}
    for sheet in xls.sheet_names:
        sheets[sheet] = pd.read_excel(
            io.BytesIO(data),
            sheet_name=sheet,
            header=None,
            dtype=object,
        )
    return sheets, xls.sheet_names


def locate_header_row(raw_df, required_name):
    for i in range(len(raw_df)):
        row = raw_df.iloc[i]
        if any(norm(x).lower() == required_name.lower() for x in row):
            return i
    return -1


def prepare_bid_dataframe(raw_df):
    header_row = locate_header_row(raw_df, "Supplier")
    if header_row < 0:
        raise ValueError('This workbook does not contain the expected "Supplier" column.')

    headers = [norm(x) for x in raw_df.iloc[header_row].tolist()]
    df = raw_df.iloc[header_row + 1:].copy()
    df.columns = [f"__c{i}" for i in range(len(df.columns))]
    df = df.loc[df.apply(lambda r: any(norm(x) != "" for x in r), axis=1)].reset_index(drop=True)

    # Keep the actual header labels in a separate ordered list while using
    # positional access through the DataFrame.
    return df, headers


def row_val(row, headers, names):
    idx = find_header(headers, names)
    if idx < 0 or idx >= len(row):
        return ""
    return row.iloc[idx]


# -------------------- PR lookup --------------------

def build_pr_lookup(pr_file, mode):
    if pr_file is None:
        return {}, "Not uploaded"

    sheets, names = read_excel_file(pr_file)
    raw = sheets[names[0]]

    if mode == "service":
        header_row = -1
        for i in range(min(20, len(raw))):
            vals = {norm(x).lower() for x in raw.iloc[i]}
            if any(any(k in v for k in ["activity", "service", "item number", "rfq item", "material", "line"]) for v in vals) and any(any(k in v for k in ["price", "value", "rate", "valuation", "gross", "net", "amount"]) for v in vals):
                header_row = i
                break
        if header_row < 0:
            for i in range(len(raw)):
                vals = {norm(x).lower() for x in raw.iloc[i]}
                if {"activity number", "gross price", "net value"} & vals or {"activity", "price", "value"} & vals:
                    header_row = i
                    break
        if header_row < 0:
            return {}, "Required Service PR columns not found"

        headers = [norm(x) for x in raw.iloc[header_row].tolist()]
        rows = raw.iloc[header_row + 1:].copy()
        lookup = {}

        code_idx = find_header(headers, [
            "Activity number", "Activity Number", "Activity", "Activity No", "Activity No.",
            "Service Number", "Service number", "Service Code", "Service code", "Service No", "Service No.",
            "Material", "Material Code", "Item Code"
        ])
        item_idx = find_header(headers, [
            "Item", "Item number", "Item Number", "PR Item", "PR item", "Requisition Item",
            "Line", "Line number", "Line Number", "Line Item", "Line No", "Line No.",
            "Service Line", "Service line", "SR.NO.", "Sr. No.", "Sr.No.", "Item Order"
        ])
        rate_idx = find_header(headers, [
            "Gross Price", "Gross price", "Valuation Price", "Valuation price",
            "Price", "Rate", "PR Rate", "Unit Price", "Unit Rate", "Price / Unit"
        ])
        total_idx = find_header(headers, [
            "Net Value", "Net value", "Total Value", "Total value", "Net Price",
            "Total Price", "PR Total", "Value", "Amount", "Total Amount"
        ])
        text_idx = find_header(headers, [
            "Short Text", "Short text", "Service Long Text", "Description", "Service Description", "Item Name", "Item Text"
        ])
        qty_idx = find_header(headers, [
            "Quantity", "Quantity.", "Qty", "PR Qty", "Base Quantity"
        ])
        uom_idx = find_header(headers, [
            "Base Unit of Measure", "Unit of Measure", "UOM", "Unit"
        ])

        if code_idx < 0 and item_idx < 0 and rate_idx < 0 and total_idx < 0:
            return {}, "Activity number or price columns not found in Service PR file"

        service_rows_list = []
        for _, r in rows.iterrows():
            code = norm(r.iloc[code_idx]) if code_idx >= 0 else ""
            line_val = norm(r.iloc[item_idx]) if item_idx >= 0 else ""
            rate_val = r.iloc[rate_idx] if rate_idx >= 0 else ""
            total_val = r.iloc[total_idx] if total_idx >= 0 else ""
            short_text = norm(r.iloc[text_idx]) if text_idx >= 0 else row_val(r, headers, ["Short Text"])
            qty_val = r.iloc[qty_idx] if qty_idx >= 0 else row_val(r, headers, ["Quantity"])
            uom_val = norm(r.iloc[uom_idx]) if uom_idx >= 0 else row_val(r, headers, ["Base Unit of Measure"])

            # Skip empty rows or outline summary total rows
            row_all_text = " ".join(norm(x).lower() for x in r)
            if not code and not line_val and not rate_val and not total_val and not short_text:
                continue
            if "total" in short_text.lower() or "summary" in short_text.lower() or "grand total" in row_all_text:
                continue
            # If no code, no line, and no quantity, but has a total, it's a summary row
            if not code and not line_val and not is_numeric(qty_val) and is_numeric(total_val):
                continue

            rec = {
                "serviceCode": code,
                "line": line_val,
                "prRate": rate_val,
                "prTotal": total_val,
                "shortText": short_text,
                "prQty": qty_val,
                "prUom": uom_val,
            }
            service_rows_list.append(rec)

        # Store the list of all PR line item records
        lookup["_service_rows"] = service_rows_list

        code_counts = {}
        for rec in service_rows_list:
            c = rec["serviceCode"]
            if c:
                code_counts[c] = code_counts.get(c, 0) + 1

        for idx, rec in enumerate(service_rows_list):
            lookup[f"service_idx|{idx}"] = rec
            code = rec["serviceCode"]
            line_val = rec["line"]

            if line_val:
                lookup[f"service_line|{line_val}"] = rec
                if is_numeric(line_val):
                    lookup[f"service_line|{int(round(to_num(line_val)))}"] = rec

            if code:
                if code_counts.get(code) == 1:
                    lookup[f"service_code_unique|{code}"] = rec
                lookup.setdefault(f"service_code_list|{code}", []).append(rec)
                if line_val:
                    lookup[f"service_code_line|{code}|{line_val}"] = rec
                lookup[f"service|{code}"] = rec

        count = len(service_rows_list)
        return lookup, f"{count} Service PR rows loaded"

    header_row = -1
    for i in range(len(raw)):
        vals = {norm(x).lower() for x in raw.iloc[i]}
        if {"material", "valuation price", "total value"} & vals:
            header_row = i
            break

    if header_row < 0:
        return {}, "Required PR columns not found"

    headers = [norm(x) for x in raw.iloc[header_row].tolist()]
    rows = raw.iloc[header_row + 1:].copy()
    lookup = {}

    material_idx = find_header(headers, ["Material"])
    rate_idx = find_header(headers, ["Valuation Price"])
    total_idx = find_header(headers, ["Total Value"])

    if material_idx < 0:
        return {}, "Material column not found in PR file"

    for _, r in rows.iterrows():
        material = clean_material_code(r.iloc[material_idx])
        if not material:
            continue
        lookup["material|" + material] = {
            "material": material,
            "prRate": r.iloc[rate_idx] if rate_idx >= 0 else "",
            "prTotal": r.iloc[total_idx] if total_idx >= 0 else "",
        }

    count = len([k for k in lookup if k.startswith("material|")])
    return lookup, f"{count} PR rows loaded • matched by complete Material Code only"


# -------------------- LPO lookup --------------------

def build_lpo_lookup(lpo_file):
    """Build LPO Number / LPO Vendor Code lookup from the uploaded RFP workbook."""
    if lpo_file is None:
        return {}, "Not uploaded"

    sheets, names = read_excel_file(lpo_file)
    if not names:
        return {}, "LPO file has no sheets"

    raw = sheets[names[0]]

    header_row = -1
    for i in range(len(raw)):
        vals = {norm(x).lower() for x in raw.iloc[i]}
        if "lpo number" in vals and (
            "lpo vendor code" in vals or
            "lpo vendor" in vals or
            "lpo vender" in vals
        ):
            header_row = i
            break

    if header_row < 0:
        return {}, 'Required LPO columns "LPO Number" and "LPO Vendor Code" not found'

    headers = [norm(x) for x in raw.iloc[header_row].tolist()]
    rows = raw.iloc[header_row + 1:].copy()

    lpo_num_idx = find_header(headers, ["LPO Number"])
    lpo_vendor_idx = find_header(headers, ["LPO Vendor Code"])

    if lpo_num_idx < 0:
        return {}, 'Column "LPO Number" not found in LPO file'
    if lpo_vendor_idx < 0:
        return {}, 'Column "LPO Vendor Code" not found in LPO file'

    material_idxs = [i for i, h in enumerate(headers)
                     if norm(h).lower() == "material code"]
    rfq_idxs = [i for i, h in enumerate(headers)
                if norm(h).lower() == "rfq item number"]
    req_idxs = [i for i, h in enumerate(headers)
                if norm(h).lower() == "requisition id"]

    lookup = {}

    def add_record(key, lpo_number, lpo_vendor):
        if not key or (not lpo_number and not lpo_vendor):
            return
        old = lookup.get(key, {})
        if lpo_number and not old.get("lpoNumber"):
            old["lpoNumber"] = lpo_number
        if lpo_vendor and not old.get("lpoVendorCode"):
            old["lpoVendorCode"] = lpo_vendor
        lookup[key] = old

    for _, row in rows.iterrows():
        lpo_number = norm(row.iloc[lpo_num_idx]) if lpo_num_idx < len(row) else ""
        # Keep ONLY the LPO number.
        # Example source value: 0930007365,INR,20230331
        # Required output:     0930007365
        if lpo_number:
            lpo_number = lpo_number.split(",", 1)[0].strip()
        lpo_vendor = norm(row.iloc[lpo_vendor_idx]) if lpo_vendor_idx < len(row) else ""

        if not lpo_number and not lpo_vendor:
            continue

        for idx in material_idxs:
            if idx < len(row):
                material = clean_material_code(row.iloc[idx])
                if material:
                    add_record("material|" + material, lpo_number, lpo_vendor)

        for idx in rfq_idxs:
            if idx < len(row):
                rfq = norm(row.iloc[idx])
                if rfq:
                    add_record("rfq|" + rfq, lpo_number, lpo_vendor)

        for idx in req_idxs:
            if idx < len(row):
                req = norm(row.iloc[idx])
                if req:
                    add_record("req|" + req, lpo_number, lpo_vendor)

    count = len([k for k in lookup if k.startswith("material|")])
    return lookup, f"{count} LPO item mappings loaded"


# -------------------- Build model --------------------

def get_pr_record(item_info, pr_lookup, mode, item_index=0, code_occurrence=0):
    if not pr_lookup:
        return None

    if mode == "service":
        code = norm(item_info.get("serviceCode"))
        rfq = norm(item_info.get("rfq"))
        item_name = norm(item_info.get("item"))

        rec = None
        # 1. Match by (serviceCode, rfq)
        if code and rfq and f"service_code_line|{code}|{rfq}" in pr_lookup:
            rec = pr_lookup[f"service_code_line|{code}|{rfq}"]
        # 2. Match by rfq line number
        elif rfq and f"service_line|{rfq}" in pr_lookup:
            rec = pr_lookup[f"service_line|{rfq}"]
        elif rfq and is_numeric(rfq) and f"service_line|{int(round(to_num(rfq)))}" in pr_lookup:
            rec = pr_lookup[f"service_line|{int(round(to_num(rfq)))}"]
        # 3. Match by item_order / item name (e.g. 7.01 or 1)
        elif item_name and f"service_line|{item_name}" in pr_lookup:
            rec = pr_lookup[f"service_line|{item_name}"]
        # 4. Match by unique serviceCode
        elif code and f"service_code_unique|{code}" in pr_lookup:
            rec = pr_lookup[f"service_code_unique|{code}"]
        # 5. Match by serviceCode list occurrence
        elif code and f"service_code_list|{code}" in pr_lookup:
            code_list = pr_lookup[f"service_code_list|{code}"]
            if code_occurrence < len(code_list):
                rec = code_list[code_occurrence]
            else:
                rec = code_list[-1]
        # 6. Match by sequential row index (item 0 -> PR row 0, item 1 -> PR row 1)
        elif f"service_idx|{item_index}" in pr_lookup:
            rec = pr_lookup[f"service_idx|{item_index}"]
        # 7. Fallback to service|code
        elif code and f"service|{code}" in pr_lookup:
            rec = pr_lookup[f"service|{code}"]

        return rec
    else:
        material = clean_material_code(item_info.get("materialCode"))
        return pr_lookup.get("material|" + material) if material else None


def get_pr_value(item_info, pr_lookup, mode, field, item_index=0, code_occurrence=0):
    rec = get_pr_record(item_info, pr_lookup, mode, item_index, code_occurrence)
    if not rec:
        return ""

    val = rec.get(field, "")
    # In service mode, if prTotal is requested, ensure each line item has its own total
    if mode == "service" and field == "prTotal":
        qty = item_info.get("qty")
        rate = rec.get("prRate", "")
        # If total is empty, or if rate and total are identical but qty != 1: compute qty * rate
        if (not val or val == "") and is_numeric(qty) and is_numeric(rate):
            return round(to_num(qty) * to_num(rate), 2)
        if is_numeric(qty) and is_numeric(rate) and is_numeric(val):
            expected = to_num(qty) * to_num(rate)
            actual = to_num(val)
            # If actual is vastly greater than expected (e.g. outline grand total), use line expected
            if expected > 0 and actual > expected * 1.5:
                return round(expected, 2)

    return val


def aggregate_bid_field(supplier_rows, bid_row, headers, value_names):
    """Aggregate a per-item commercial field for the selected bid.

    Returns the SUM of numeric values matching the bid.
    `bid_row` must be an actual full data row (pandas Series).
    """
    if bid_row is None:
        return ""

    matching = supplier_rows[
        supplier_rows.apply(
            lambda r: same_bid_group(r, bid_row, headers),
            axis=1,
        )
    ]

    if matching.empty:
        bid_event = norm(
            val(
                bid_row,
                headers,
                ["Event Bid Version", "Event Bid version"],
            )
        )
        if bid_event:
            matching = supplier_rows[
                supplier_rows.apply(
                    lambda r: norm(
                        val(
                            r,
                            headers,
                            ["Event Bid Version", "Event Bid version"],
                        )
                    ) == bid_event,
                    axis=1,
                )
            ]

    nums = []
    for _, r in matching.iterrows():
        v = val(r, headers, value_names)
        if is_numeric(v):
            nums.append(to_num(v))

    if not nums:
        return ""

    base_total = sum(nums)
    return f"{base_total:,.2f}"


def supplier_value(model, supplier, item, field, bid_type="last"):
    rec = model["records"].get((supplier, item))
    if not rec:
        return ""
    row = rec.get(bid_type)
    if row is None:
        return ""

    names = {
        "price": ["Price"],
        "extended": ["Extended Price"],
        "rank": ["Rank"],
        "actualSavings": ["Actual Savings"],
    }
    return val(row, model["headers"], names.get(field, [field]))


def grand_totals(model, supplier, bid_type="last"):
    # Do NOT total Unit Value.
    # Only Total Value (Unit Value × Qty) is totaled across items.
    total_value_sum = 0.0
    has_total = False

    for item in model["items"]:
        unit = supplier_value(model, supplier, item, "price", bid_type)
        qty = model["item_info"].get(item, {}).get("qty")

        if is_numeric(unit) and is_numeric(qty):
            total_value_sum += to_num(unit) * to_num(qty)
            has_total = True

    return {
        "unit": "",
        "totalValue": int(round(total_value_sum)) if has_total else "",
    }


def build_model(raw_df, headers, mode, pr_lookup, lpo_lookup=None, terms_lookup=None):
    lpo_lookup = lpo_lookup or {}
    terms_lookup = terms_lookup or {}

    supplier_idx = find_header(headers, ["Supplier"])
    item_idx = find_header(headers, ["Item Order"])

    if supplier_idx < 0 or item_idx < 0:
        raise ValueError('The uploaded file must contain "Supplier" and "Item Order" columns.')

    supplier_rows_all = raw_df[
        raw_df.apply(
            lambda r: (
                norm(r.iloc[supplier_idx]) != ""
                and not re.match(r"^help and options", norm(r.iloc[supplier_idx]), re.I)
            ),
            axis=1,
        )
    ].copy()

    valid = supplier_rows_all[
        supplier_rows_all.apply(lambda r: norm(r.iloc[item_idx]) != "", axis=1)
    ].copy()

    suppliers = list(dict.fromkeys(
        norm(r.iloc[supplier_idx]) for _, r in supplier_rows_all.iterrows()
        if norm(r.iloc[supplier_idx])
    ))

    items = list(dict.fromkeys(
        norm(r.iloc[item_idx]) for _, r in valid.iterrows()
        if norm(r.iloc[item_idx])
    ))
    items.sort(key=item_sort_key)

    item_info = {}
    records = {}
    supplier_meta = {}

    code_occurrences = {}
    for item_idx_pos, item in enumerate(items):
        rows = valid[
            valid.apply(lambda r: norm(r.iloc[item_idx]) == item, axis=1)
        ]

        if mode == "service":
            info = {
                "rfq": first_non_blank(rows, headers, ["RFQ item number", "RFQ Item Number", "SR.NO.", "Sr. No.", "Sr.No.", "Item", "Line"]),
                "serviceClass": first_non_blank(rows, headers, ["Service Class"]),
                "serviceCode": first_non_blank(rows, headers, ["Service Code", "Service code", "Activity number", "Activity Number", "Activity", "Activity No", "Service No", "Material Code"]),
                "item": first_non_blank(rows, headers, ["Item Name"]),
                "itemText": first_non_blank(rows, headers, ["Service Long Text", "Item Name", "Description", "Short Text"]),
                "uom": first_non_blank(rows, headers, ["UOM", "Unit"]),
                "qty": first_non_blank(rows, headers, ["Quantity", "Qty"]),
                "prRate": "",
                "prTotal": "",
                "lpoRs": first_non_blank(rows, headers, ["LPO Rs"]),
                "lpoPs": first_non_blank(rows, headers, ["LPO Ps"]),
                "lpoPrice": first_non_blank(rows, headers, ["LPO Price.", "LPO Price"]),
                "currency": first_non_blank(rows, headers, ["Currency"]),
                "lpoNumber": clean_lpo_number(first_non_blank(rows, headers, ["LPO Number"])),
                "lpoVendorCode": first_non_blank(rows, headers, ["LPO Vendor Code", "LPO Vendor"]),
            }
        else:
            info = {
                "rfq": first_non_blank(rows, headers, ["RFQ item number", "RFQ Item Number", "SR.NO.", "Sr. No.", "Sr.No."]),
                "materialGroup": first_non_blank(rows, headers, ["Material Group"]),
                "materialCode": clean_material_code(
                    first_non_blank(rows, headers, ["Material Code"])
                ),
                "item": first_non_blank(rows, headers, ["Item Name"]),
                "itemText": clean_item_text(
                    first_non_blank(rows, headers, ["Item Text"])
                ),
                "uom": first_non_blank(rows, headers, ["UOM"]),
                "qty": first_non_blank(rows, headers, ["Quantity"]),
                "prRate": "",
                "prTotal": "",
                "lpoRs": first_non_blank(rows, headers, ["LPO Rs"]),
                "lpoPs": first_non_blank(rows, headers, ["LPO Ps"]),
                "lpoPrice": first_non_blank(rows, headers, ["LPO Price.", "LPO Price"]),
                "currency": first_non_blank(rows, headers, ["Currency"]),
                "lpoNumber": clean_lpo_number(first_non_blank(rows, headers, ["LPO Number"])),
                "lpoVendorCode": first_non_blank(rows, headers, ["LPO Vendor Code", "LPO Vendor"]),
            }

        scode = norm(info.get("serviceCode"))
        c_occ = code_occurrences.get(scode, 0)
        code_occurrences[scode] = c_occ + 1

        rec = get_pr_record(info, pr_lookup, mode, item_index=item_idx_pos, code_occurrence=c_occ)
        info["prRate"] = get_pr_value(info, pr_lookup, mode, "prRate", item_index=item_idx_pos, code_occurrence=c_occ)
        info["prTotal"] = get_pr_value(info, pr_lookup, mode, "prTotal", item_index=item_idx_pos, code_occurrence=c_occ)

        if mode == "service" and rec:
            if norm(info["qty"]) == "" and norm(rec.get("prQty")) != "":
                info["qty"] = rec["prQty"]
            if norm(info["uom"]) == "" and norm(rec.get("prUom")) != "":
                info["uom"] = rec["prUom"]
            if norm(info["itemText"]) == "" and norm(rec.get("shortText")) != "":
                info["itemText"] = rec["shortText"]
            if norm(info["serviceCode"]) == "" and norm(rec.get("serviceCode")) != "":
                info["serviceCode"] = rec["serviceCode"]

        # LPO Number and LPO Vendor Code are read directly from the
        # Bid History rows for this item. No separate LPO/RFP upload is required.
        item_info[item] = info

    for supplier in suppliers:
        supplier_rows = supplier_rows_all[
            supplier_rows_all.apply(
                lambda r: norm(r.iloc[supplier_idx]) == supplier, axis=1
            )
        ].copy()

        bids = get_vendor_bid_rows(supplier_rows, headers)
        # Compact dicts — used ONLY for the on-screen Lot/Event/Submit-Date
        # display rows.
        first_bid = bids["first"]
        last_bid = bids["last"]
        # Actual full data rows — REQUIRED for any header-based lookup
        # (same_bid_group / bid_field_value / aggregate_bid_field / item
        # price matching). This is the fix: previously the compact dicts
        # above were passed into those lookups, which always resolved to ""
        # because the dict is too narrow for positional header indexing.
        first_bid_row = bids["firstRow"]
        last_bid_row = bids["lastRow"]

        for item in items:
            item_rows = supplier_rows[
                supplier_rows.apply(
                    lambda r: norm(r.iloc[item_idx]) == item, axis=1
                )
            ].copy()
            if item_rows.empty:
                continue

            first_rows = (
                item_rows[
                    item_rows.apply(
                        lambda r: same_bid_group(r, first_bid_row, headers), axis=1
                    )
                ]
                if first_bid_row is not None else item_rows.iloc[0:0]
            )
            last_rows = (
                item_rows[
                    item_rows.apply(
                        lambda r: same_bid_group(r, last_bid_row, headers), axis=1
                    )
                ]
                if last_bid_row is not None else item_rows.iloc[0:0]
            )

            sorted_item = sort_rows_by_bid(item_rows, headers)
            records[(supplier, item)] = {
                "first": first_rows.iloc[0] if not first_rows.empty else (
                    sorted_item.iloc[0] if not sorted_item.empty else None
                ),
                "last": last_rows.iloc[0] if not last_rows.empty else (
                    sorted_item.iloc[-1] if not sorted_item.empty else None
                ),
            }

        if mode == "service":
            delivery_names = ["Delivery schedule (In Weeks)"]
        else:
            delivery_names = [
                "Supplier - Delivery Lead time in days",
                "Delivery schedule (In Weeks)",
            ]

        term_values = get_supplier_terms(terms_lookup, supplier)

        tech_rating = term_values.get("technicalRating", "")
        tech_headers = [
            "Technical Rating", "Technical rating", "Technical Score", "Technical score",
            "Tech Rating", "Tech Score", "Technical Evaluation", "Technical Status",
            "Technical Recommendation", "Technical Clearance", "Technical Compliance",
            "Technical Approval", "Technical", "Tech Status", "Vendor Technical Rating",
            "Technical Evaluation Rating", "Technical Evaluation Score"
        ]
        if not tech_rating:
            tech_rating = bid_field_value(supplier_rows, last_bid_row, headers, tech_headers)
        if not tech_rating:
            tech_rating = bid_field_value(supplier_rows, first_bid_row, headers, tech_headers)
        if not tech_rating:
            tech_rating = first_non_blank(supplier_rows, headers, tech_headers)

        contact_num = term_values.get("contactNumber", "")
        if not contact_num:
            contact_num = first_non_blank(supplier_rows, headers, ["Contact Number", "Contact No", "Mobile Number", "Mobile No", "Phone Number", "Phone"])

        email_val = term_values.get("email", "")
        if not email_val:
            email_val = first_non_blank(supplier_rows, headers, ["Email", "Email ID", "Email Address", "E-mail", "E-mail ID"])

        freight_names = [
            "Freight Charges", "Freight charges", "Freight", "Freight Charge",
            "Freight Charges (in Rs)", "Freight Charges (in INR)",
            "Freight Charges (In INR)", "Freight Charges (In Rs)",
        ]
        ff = term_values.get("freight") or bid_field_value(supplier_rows, first_bid_row, headers, freight_names)
        if not ff:
            agg_ff = aggregate_bid_field(supplier_rows, first_bid_row, headers, freight_names)
            if is_numeric(agg_ff) and to_num(agg_ff) != 0:
                ff = agg_ff

        fl = term_values.get("freight") or bid_field_value(supplier_rows, last_bid_row, headers, freight_names)
        if not fl:
            agg_fl = aggregate_bid_field(supplier_rows, last_bid_row, headers, freight_names)
            if is_numeric(agg_fl) and to_num(agg_fl) != 0:
                fl = agg_fl

        supplier_meta[supplier] = {
            "contactNumber": contact_num,
            "email": email_val,
            "technicalRating": tech_rating,
            "requisitionId": bids["baseId"],
            "firstBid": first_bid,
            "lastBid": last_bid,
            "lotBidFirst": (first_bid or {}).get("lotBid", ""),
            "lotBidLast": (last_bid or {}).get("lotBid", ""),
            "lotBid": (last_bid or {}).get("lotBid", ""),
            "eventBidFirst": (first_bid or {}).get("eventBid", ""),
            "eventBidLast": (last_bid or {}).get("eventBid", ""),
            "eventBid": (last_bid or {}).get("eventBid", ""),
            "pfFirst": bid_field_value(supplier_rows, first_bid_row, headers, ["P&F %"]),
            "pfLast": bid_field_value(supplier_rows, last_bid_row, headers, ["P&F %"]),
            "pf": bid_field_value(supplier_rows, last_bid_row, headers, ["P&F %"]),
            "freightFirst": ff,
            "freightLast": fl,
            "freight": fl,
            "gstFirst": bid_field_value(supplier_rows, first_bid_row, headers, ["GST"]),
            "gstLast": bid_field_value(supplier_rows, last_bid_row, headers, ["GST"]),
            "gst": bid_field_value(supplier_rows, last_bid_row, headers, ["GST"]),
            "taxCodesFirst": bid_field_value(supplier_rows, first_bid_row, headers, ["Tax Codes"]),
            "taxCodesLast": bid_field_value(supplier_rows, last_bid_row, headers, ["Tax Codes"]),
            "taxCodes": bid_field_value(supplier_rows, last_bid_row, headers, ["Tax Codes"]),
            "subtotalFirst": "",
            "subtotalLast": "",
            "subtotal": "",
            "totalFirst": aggregate_bid_field(supplier_rows, first_bid_row, headers, ["Total Cost inclusive of all taxes"]),
            "totalLast": aggregate_bid_field(supplier_rows, last_bid_row, headers, ["Total Cost inclusive of all taxes"]),
            "total": aggregate_bid_field(supplier_rows, last_bid_row, headers, ["Total Cost inclusive of all taxes"]),
            "lcitcFirst": bid_field_value(supplier_rows, first_bid_row, headers, ["LCITC in Crores"]),
            "lcitcLast": bid_field_value(supplier_rows, last_bid_row, headers, ["LCITC in Crores"]),
            "lcitc": bid_field_value(supplier_rows, last_bid_row, headers, ["LCITC in Crores"]),
            "incoterms": term_values.get("incoterms") or bid_field_value(supplier_rows, last_bid_row, headers, ["Incoterms"]),
            "incotermsFirst": term_values.get("incoterms") or bid_field_value(supplier_rows, first_bid_row, headers, ["Incoterms"]),
            "incotermsLast": term_values.get("incoterms") or bid_field_value(supplier_rows, last_bid_row, headers, ["Incoterms"]),
            "incotermsLocation": term_values.get("incotermsLocation") or bid_field_value(supplier_rows, last_bid_row, headers, ["Incoterms Location"]),
            "incotermsLocationFirst": term_values.get("incotermsLocation") or bid_field_value(supplier_rows, first_bid_row, headers, ["Incoterms Location"]),
            "incotermsLocationLast": term_values.get("incotermsLocation") or bid_field_value(supplier_rows, last_bid_row, headers, ["Incoterms Location"]),
            "delivery": term_values.get("delivery") or bid_field_value(supplier_rows, last_bid_row, headers, delivery_names),
            "deliveryFirst": term_values.get("delivery") or bid_field_value(supplier_rows, first_bid_row, headers, delivery_names),
            "deliveryLast": term_values.get("delivery") or bid_field_value(supplier_rows, last_bid_row, headers, delivery_names),
            "priceValidity": term_values.get("priceValidity") or bid_field_value(supplier_rows, last_bid_row, headers, ["Price Validity", "Price validity", "Validity of Price"]),
            "priceValidityFirst": term_values.get("priceValidity") or bid_field_value(supplier_rows, first_bid_row, headers, ["Price Validity", "Price validity", "Validity of Price"]),
            "priceValidityLast": term_values.get("priceValidity") or bid_field_value(supplier_rows, last_bid_row, headers, ["Price Validity", "Price validity", "Validity of Price"]),
            "payment": term_values.get("payment") or bid_field_value(supplier_rows, last_bid_row, headers, ["Standard Payment Terms"]),
            "paymentFirst": term_values.get("payment") or bid_field_value(supplier_rows, first_bid_row, headers, ["Standard Payment Terms"]),
            "paymentLast": term_values.get("payment") or bid_field_value(supplier_rows, last_bid_row, headers, ["Standard Payment Terms"]),
            "warranty": term_values.get("warranty") or bid_field_value(supplier_rows, last_bid_row, headers, ["Warranty"]),
            "warrantyFirst": term_values.get("warranty") or bid_field_value(supplier_rows, first_bid_row, headers, ["Warranty"]),
            "warrantyLast": term_values.get("warranty") or bid_field_value(supplier_rows, last_bid_row, headers, ["Warranty"]),
            "ldApplicable": term_values.get("ldApplicable") or bid_field_value(supplier_rows, last_bid_row, headers, ["Is LD Clause Applicable ?"]),
            "ldApplicableFirst": term_values.get("ldApplicable") or bid_field_value(supplier_rows, first_bid_row, headers, ["Is LD Clause Applicable ?"]),
            "ldApplicableLast": term_values.get("ldApplicable") or bid_field_value(supplier_rows, last_bid_row, headers, ["Is LD Clause Applicable ?"]),
            "ldClause": term_values.get("ldClause") or bid_field_value(supplier_rows, last_bid_row, headers, ["LD Clause"]),
            "ldClauseFirst": term_values.get("ldClause") or bid_field_value(supplier_rows, first_bid_row, headers, ["LD Clause"]),
            "ldClauseLast": term_values.get("ldClause") or bid_field_value(supplier_rows, last_bid_row, headers, ["LD Clause"]),
            "ldPerformance": term_values.get("ldPerformance") or bid_field_value(supplier_rows, last_bid_row, headers, ["LD for non achievement of performance parameters"]),
            "ldPerformanceFirst": term_values.get("ldPerformance") or bid_field_value(supplier_rows, first_bid_row, headers, ["LD for non achievement of performance parameters"]),
            "ldPerformanceLast": term_values.get("ldPerformance") or bid_field_value(supplier_rows, last_bid_row, headers, ["LD for non achievement of performance parameters"]),
            "cumulativeLd": term_values.get("cumulativeLd") or bid_field_value(supplier_rows, last_bid_row, headers, ["Cumulative LD"]),
            "cumulativeLdFirst": term_values.get("cumulativeLd") or bid_field_value(supplier_rows, first_bid_row, headers, ["Cumulative LD"]),
            "cumulativeLdLast": term_values.get("cumulativeLd") or bid_field_value(supplier_rows, last_bid_row, headers, ["Cumulative LD"]),
            "category": term_values.get("category") or bid_field_value(supplier_rows, last_bid_row, headers, ["Supplier - Please select vendor category"]),
            "categoryFirst": term_values.get("category") or bid_field_value(supplier_rows, first_bid_row, headers, ["Supplier - Please select vendor category"]),
            "categoryLast": term_values.get("category") or bid_field_value(supplier_rows, last_bid_row, headers, ["Supplier - Please select vendor category"]),
            "gtc": term_values.get("gtc") or bid_field_value(supplier_rows, last_bid_row, headers, ["Please Select Acceptance of GTC(General Terms and Condition)"]),
            "gtcFirst": term_values.get("gtc") or bid_field_value(supplier_rows, first_bid_row, headers, ["Please Select Acceptance of GTC(General Terms and Condition)"]),
            "gtcLast": term_values.get("gtc") or bid_field_value(supplier_rows, last_bid_row, headers, ["Please Select Acceptance of GTC(General Terms and Condition)"]),
            "scopeFirst": term_values.get("scope") or bid_field_value(supplier_rows, first_bid_row, headers, ["Scope of Work/Supply"]),
            "scopeLast": term_values.get("scope") or bid_field_value(supplier_rows, last_bid_row, headers, ["Scope of Work/Supply"]),
            "scope": term_values.get("scope") or bid_field_value(supplier_rows, last_bid_row, headers, ["Scope of Work/Supply"]),
        }

    model = {
        "headers": headers,
        "df": raw_df,
        "suppliers": suppliers,
        "items": items,
        "item_info": item_info,
        "records": records,
        "supplier_meta": supplier_meta,
    }

    # Sub Total (B) = Total * GST%
    # Total (A+B) = Total (A) + GST + Freight
    for supplier in suppliers:
        m = supplier_meta.get(supplier, {})
        gt_first = grand_totals(model, supplier, "first")
        gt_last = grand_totals(model, supplier, "last")

        total_first_val = to_num(gt_first.get("totalValue")) if is_numeric(gt_first.get("totalValue")) else None
        total_last_val = to_num(gt_last.get("totalValue")) if is_numeric(gt_last.get("totalValue")) else None

        gst_first_str = m.get("gstFirst") or m.get("gst") or m.get("gstLast") or ""
        gst_last_str = m.get("gstLast") or m.get("gst") or m.get("gstFirst") or ""

        # Sub Total (B) = Total * GST%
        sub_first = None
        if total_first_val is not None and is_numeric(gst_first_str):
            rate_first = to_num(gst_first_str)
            frac_first = rate_first / 100.0 if rate_first > 1 else rate_first
            sub_first = total_first_val * frac_first
            m["subtotalFirst"] = int(round(sub_first))
        else:
            m["subtotalFirst"] = ""

        sub_last = None
        if total_last_val is not None and is_numeric(gst_last_str):
            rate_last = to_num(gst_last_str)
            frac_last = rate_last / 100.0 if rate_last > 1 else rate_last
            sub_last = total_last_val * frac_last
            m["subtotalLast"] = int(round(sub_last))
            m["subtotal"] = int(round(sub_last))
        else:
            m["subtotalLast"] = ""
            m["subtotal"] = ""

        # Freight amount
        freight_first_str = m.get("freightFirst") or m.get("freight") or ""
        freight_first_val = 0.0
        if norm(freight_first_str).endswith("%"):
            if total_first_val is not None and is_numeric(freight_first_str):
                freight_first_val = total_first_val * (to_num(freight_first_str) / 100.0)
        elif is_numeric(freight_first_str):
            freight_first_val = to_num(freight_first_str)

        freight_last_str = m.get("freightLast") or m.get("freight") or ""
        freight_last_val = 0.0
        if norm(freight_last_str).endswith("%"):
            if total_last_val is not None and is_numeric(freight_last_str):
                freight_last_val = total_last_val * (to_num(freight_last_str) / 100.0)
        elif is_numeric(freight_last_str):
            freight_last_val = to_num(freight_last_str)

        # Total (A+B) = Total + GST + Freight
        gst_first_amt = sub_first if sub_first is not None else 0.0
        if total_first_val is not None:
            m["totalFirst"] = int(round(total_first_val + gst_first_amt + freight_first_val))
        elif is_numeric(m.get("totalFirst")):
            m["totalFirst"] = int(round(to_num(m.get("totalFirst")) + freight_first_val))

        gst_last_amt = sub_last if sub_last is not None else 0.0
        if total_last_val is not None:
            m["totalLast"] = int(round(total_last_val + gst_last_amt + freight_last_val))
            m["total"] = m["totalLast"]
        elif is_numeric(m.get("totalLast")):
            m["totalLast"] = int(round(to_num(m.get("totalLast")) + freight_last_val))
            m["total"] = m["totalLast"]

    return model


def is_technically_rejected(model, supplier):
    m = model.get("supplier_meta", {}).get(supplier, {})
    tr = norm(m.get("technicalRating", "")).casefold()
    return any(w in tr for w in ("technically rejected", "rejected", "disqualified", "not recommended", "not qualified", "non-compliant", "non compliant", "unacceptable"))


def calculate_l1_grand_total(model):
    total = 0.0
    has_total = False
    suppliers = model.get("suppliers", [])
    for item in model.get("items", []):
        qty = model.get("item_info", {}).get(item, {}).get("qty")
        if not is_numeric(qty):
            continue
        quotation_prices = [
            to_num(supplier_value(model, s, item, "price", "last"))
            for s in suppliers
            if is_numeric(supplier_value(model, s, item, "price", "last"))
            and not is_technically_rejected(model, s)
        ]
        if quotation_prices:
            total += min(quotation_prices) * to_num(qty)
            has_total = True
    return int(round(total)) if has_total else ""


def item_has_vendor_quote(model, item):
    """Return True when at least one vendor has entered a numeric quotation for this item."""
    for supplier in model.get("suppliers", []):
        for bid_type in ("first", "last"):
            price = supplier_value(model, supplier, item, "price", bid_type)
            if is_numeric(price):
                return True
    return False


def item_actual_savings(model, item, bid_type="last"):
    # Actual Savings = PR Total Value - L1 Value
    # Saving % = (Actual Savings / PR Total Value) * 100
    # The percentage is displayed below the savings value.
    qty = model["item_info"].get(item, {}).get("qty")
    pr_total = model["item_info"].get(item, {}).get("prTotal")

    # Do not show PR-based savings when nobody has quoted this item.
    if not item_has_vendor_quote(model, item):
        return ""

    if not is_numeric(qty) or not is_numeric(pr_total):
        return ""

    l1_prices = [
        to_num(supplier_value(model, supplier, item, "price", bid_type))
        for supplier in model["suppliers"]
        if is_numeric(supplier_value(model, supplier, item, "price", bid_type))
        and not is_technically_rejected(model, supplier)
    ]

    if not l1_prices:
        return ""

    l1_value = min(l1_prices) * to_num(qty)
    pr_value = to_num(pr_total)

    # Correct formula: PR Total Value - L1 Value
    savings = pr_value - l1_value

    if pr_value != 0:
        percentage = (savings / pr_value) * 100
        return f"{int(round(savings)):,}\n{percentage:.2f}%"

    return f"{int(round(savings)):,}\nN/A"


def fixed_item_row(model, item, mode):
    x = model["item_info"].get(item, {})
    qty = to_num(x["qty"]) if is_numeric(x.get("qty")) else 0
    lpo_price = to_num(x["lpoPrice"]) if is_numeric(x.get("lpoPrice")) else 0

    lpu_value = (
        round(lpo_price * qty)
        if is_numeric(x.get("lpoPrice")) and is_numeric(x.get("qty"))
        else ""
    )

    quotation_prices = [
        to_num(supplier_value(model, s, item, "price", "last"))
        for s in model["suppliers"]
        if is_numeric(supplier_value(model, s, item, "price", "last"))
        and not is_technically_rejected(model, s)
    ]

    l1 = min(quotation_prices) if quotation_prices else ""
    l1_value = round(l1 * qty) if l1 != "" and is_numeric(x.get("qty")) else ""

    if mode == "service":
        return [
            format_item_order(item),
            x.get("rfq", ""),
            x.get("serviceCode", ""),
            x.get("item", ""),
            x.get("itemText", ""),
            x.get("qty", ""),
            x.get("uom", ""),
            x.get("prRate", "") if item_has_vendor_quote(model, item) else "",
            x.get("prTotal", "") if item_has_vendor_quote(model, item) else "",
            x.get("lpoRs") or x.get("lpoPrice") or "",
            lpu_value,
            x.get("lpoNumber", ""),
            x.get("lpoVendorCode", ""),
            x.get("currency", ""),
            l1,
            l1_value,
        ]

    return [
        format_item_order(item),
        x.get("rfq", ""),
        x.get("materialCode", ""),
        x.get("item", ""),
        x.get("itemText", ""),
        x.get("qty", ""),
        x.get("uom", ""),
        x.get("prRate", ""),
        x.get("prTotal", ""),
        x.get("lpoRs") or x.get("lpoPrice") or "",
        lpu_value,
        x.get("lpoNumber", ""),
        x.get("lpoVendorCode", ""),
        x.get("currency", ""),
        l1,
        l1_value,
    ]


# -------------------- HTML preview --------------------

def esc(v):
    s = norm(v)
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&#39;")
        .replace("\n", "<br>")
    )


def build_preview_html(model, mode, search_text=""):
    suppliers = model["suppliers"]
    items = model["items"]

    # White spacer cell placed after every vendor block.
    SP = '<td class="vsp"></td>'

    detail_headers = (
        ["Details", "RFQ item number", "Service Code", "Service / Item", "Service Long Text", "Qty", "UOM"]
        if mode == "service"
        else ["Details", "RFQ item number", "Material Code", "Item", "Item text", "Qty", "UOM"]
    )
    pr_headers = ["PR U/Rate", "PR total Value"]
    right_headers = ["LPO price", "LPO Value", "LPO Number", "LPO Vendor Code", "Currency", "L1 of L1", "L1 Value"]

    search = norm(search_text).lower()

    # Requisition ID in heading after Supplier / Service Comparison in []
    req_ids = []
    for s in suppliers:
        rid = norm(model["supplier_meta"].get(s, {}).get("requisitionId", ""))
        if rid and rid not in req_ids:
            req_ids.append(rid)
    req_str = ", ".join(req_ids)
    req_suffix = f" [Requisition ID: {req_str}]" if req_str else ""
    title_text = f"JSW Dharamtar Port — {'Service' if mode == 'service' else 'Supplier'} Comparison{req_suffix}"

    total_table_cols = len(detail_headers) + len(suppliers) * 5 + 3 + len(pr_headers) + len(right_headers)

    html = f"""
    <div class="legend">
      <span class="legend-swatch"></span>
      Each vendor shows <b>Quoted</b> and <b>Negotiated</b>.
      Under each bid: <b>Unit Value</b> and <b>Total Value</b>.
      L1 is calculated from the Last Bidding Unit Value.
    </div>
    <div class="preview-wrap">
    <table class="ledger">
    <thead>
      <tr>
        <th colspan="{total_table_cols}" style="font-size:14px;font-weight:800;padding:12px 14px;background:#003B70;color:#fff;text-align:left;border-bottom:3px solid #E31E24;">
          {esc(title_text)}
        </th>
      </tr>
      <tr>
    """

    for h in detail_headers:
        html += f'<th rowspan="3">{esc(h)}</th>'

    for supplier in suppliers:
        m = model["supplier_meta"].get(supplier, {})
        contact = norm(m.get("contactNumber", ""))
        email = norm(m.get("email", ""))
        contact_line = f"Contact: {contact}" if contact else "Contact: "
        email_line = f"Email: {email}" if email else "Email: "
        technical_rating = norm(m.get("technicalRating", ""))
        technical_line = f"Technical Rating: {technical_rating}" if technical_rating else "Technical Rating: "
        is_rejected = is_technically_rejected(model, supplier)

        if is_rejected:
            th_style = 'style="background:#E31E24 !important;color:#fff;"'
            tech_badge = f'<span style="background:#fff;color:#E31E24;padding:1px 5px;border-radius:3px;font-weight:800;">Technical Rating: {esc(technical_rating)}</span>'
        else:
            th_style = ''
            tech_badge = f'<span class="vendor-contact">{esc(technical_line)}</span>'

        vendor_title = (
            f"{esc(supplier)}<br>"
            f'<span class="vendor-contact">{esc(contact_line)}</span><br>'
            f'<span class="vendor-contact">{esc(email_line)}</span><br>'
            f'{tech_badge}'
        )
        html += f'<th colspan="4" {th_style}>{vendor_title}</th>'
        html += '<th class="vsp" rowspan="3"></th>'

    html += "<th rowspan='3'>Actual Savings</th>"
    html += '<th class="vsp" rowspan="3"></th>'
    for h in pr_headers:
        html += f'<th rowspan="3">{esc(h)}</th>'
    html += '<th class="vsp" rowspan="3"></th>'
    for h in right_headers:
        html += f'<th rowspan="3">{esc(h)}</th>'
    html += "</tr><tr>"

    for supplier in suppliers:
        if is_technically_rejected(model, supplier):
            html += "<th class='sub-th' colspan='2' style='background:#C00000 !important;color:#fff;'>Initially Quoted</th><th class='sub-th' colspan='2' style='background:#C00000 !important;color:#fff;'>Negotiated</th>"
        else:
            html += "<th colspan='2'>Initially Quoted</th><th colspan='2'>Negotiated</th>"

    html += "</tr><tr>"

    for supplier in suppliers:
        if is_technically_rejected(model, supplier):
            html += "<th class='sub-th' style='background:#D93025 !important;color:#fff;'>Unit Value</th><th class='sub-th' style='background:#D93025 !important;color:#fff;'>Total Value</th><th class='sub-th' style='background:#D93025 !important;color:#fff;'>Unit Value</th><th class='sub-th' style='background:#D93025 !important;color:#fff;'>Total Value</th>"
        else:
            html += "<th>Unit Value</th><th>Total Value</th><th>Unit Value</th><th>Total Value</th>"

    html += "</tr></thead><tbody>"

    # Row 5: Submission Date
    sub_label = "Submission Date"
    if not (search and search not in sub_label.lower() and search not in "submit date"):
        html += '<tr class="commercial">'
        html += f'<td class="label">{esc(sub_label)}</td>'
        for _ in range(len(detail_headers) - 1):
            html += "<td></td>"

        for supplier in suppliers:
            m = model["supplier_meta"].get(supplier, {})
            first = m.get("firstBid") or {}
            last = m.get("lastBid") or {}
            fv = first.get("submitDate", "")
            lv = last.get("submitDate", "")

            html += f'<td colspan="2">{esc(display_meta_value("submitDate", fv))}</td>'
            html += f'<td colspan="2">{esc(display_meta_value("submitDate", lv))}</td>'
            html += SP

        html += "<td></td>"
        html += SP
        for _ in pr_headers:
            html += "<td></td>"
        html += SP
        for _ in right_headers:
            html += "<td></td>"
        html += "</tr>"

    for item in items:
        fixed = fixed_item_row(model, item, mode)

        if search and not any(search in norm(v).lower() for v in fixed):
            continue

        detail_count = len(detail_headers)
        html += '<tr class="item-row">'
        for i, v in enumerate(fixed[:detail_count]):
            cls = "label item-label" if i == 0 else ""
            html += f'<td class="{cls}">{esc(v)}</td>'

        last_prices = [
            to_num(supplier_value(model, s, item, "price", "last"))
            for s in suppliers
            if is_numeric(supplier_value(model, s, item, "price", "last"))
            and not is_technically_rejected(model, s)
        ]
        low = min(last_prices) if last_prices else None
        high = max(last_prices) if last_prices else None
        qty = model["item_info"].get(item, {}).get("qty")

        for supplier in suppliers:
            first_unit = supplier_value(model, supplier, item, "price", "first")
            last_unit = supplier_value(model, supplier, item, "price", "last")

            first_total = (
                to_num(first_unit) * to_num(qty)
                if is_numeric(first_unit) and is_numeric(qty)
                else ""
            )
            last_total = (
                to_num(last_unit) * to_num(qty)
                if is_numeric(last_unit) and is_numeric(qty)
                else ""
            )

            is_rejected = is_technically_rejected(model, supplier)

            for unit, total, is_last in [
                (first_unit, first_total, False),
                (last_unit, last_total, True),
            ]:
                ucls = ""
                tcls = ""

                if norm(unit) == "":
                    ucls = "blank"
                    tcls = "blank"
                elif is_rejected:
                    ucls = "rejected-cell"
                    tcls = "rejected-cell"
                elif is_last and is_numeric(unit):
                    n = to_num(unit)
                    if low is not None and n == low:
                        ucls = "lowest"
                        tcls = "lowest"
                    elif high is not None and n == high:
                        ucls = "highest"
                        tcls = "highest"

                badge = (
                    '<span class="l1-badge">L1</span>'
                    if "lowest" in ucls else ""
                )
                disp_u = format_num(unit) if is_numeric(unit) else esc(unit)
                disp_t = format_num(total) if is_numeric(total) else esc(total)
                html += f'<td class="{ucls}">{disp_u}{badge}</td>'
                html += f'<td class="{tcls}">{disp_t}</td>'

            html += SP

        html += f'<td>{esc(item_actual_savings(model, item, "last"))}</td>'
        html += SP
        for k, v in enumerate(fixed[detail_count:]):
            if k in (0, 1, 2, 3, 7, 8) and is_numeric(v):
                disp_v = format_num(v)
            else:
                disp_v = esc(v)
            html += f'<td>{disp_v}</td>'
        html += '</tr>'

    if not search or "total" in search:
        first_sums = [grand_totals(model, s, "first") for s in suppliers]
        last_sums = [grand_totals(model, s, "last") for s in suppliers]

        # Grand totals for the fixed PR/LPO columns.
        # PR Total Value = sum of PR total values across all items.
        # LPO Value Total = sum of LPO Price * Qty (LPU Value) across all items.
        pr_grand_total = int(round(sum(
            to_num(model["item_info"].get(item, {}).get("prTotal"))
            for item in items
            if item_has_vendor_quote(model, item)
            and is_numeric(model["item_info"].get(item, {}).get("prTotal"))
        )))
        lpo_grand_total = int(round(sum(
            to_num(model["item_info"].get(item, {}).get("lpoPrice")) *
            to_num(model["item_info"].get(item, {}).get("qty"))
            for item in items
            if is_numeric(model["item_info"].get(item, {}).get("lpoPrice"))
            and is_numeric(model["item_info"].get(item, {}).get("qty"))
        )))

        l1_grand_total = calculate_l1_grand_total(model)

        html += '<tr class="commercial"><td class="label">Total</td>'
        for _ in range(len(detail_headers) - 1):
            html += "<td></td>"

        for i, supplier in enumerate(suppliers):
            fs = first_sums[i]
            ls = last_sums[i]
            # Do not total Unit Value; only Total Value is totaled.
            for v in ["", fs["totalValue"], "", ls["totalValue"]]:
                html += f'<td>{esc(format_num(v))}</td>'
            html += SP

        html += "<td></td>"
        html += SP
        html += "<td></td>"
        html += f'<td>{esc(format_num(pr_grand_total))}</td>'
        html += SP
        html += f'<td></td><td>{esc(format_num(lpo_grand_total))}</td><td></td><td></td><td></td><td></td><td>{esc(format_num(l1_grand_total))}</td>'
        html += "</tr>"

    for label, field, is_section in TARGET_TERMS:
        if mode == "service" and field == "category":
            continue
        if search and search not in label.lower():
            continue

        if is_section:
            # 4 data columns + 1 spacer per vendor.
            total_cols = len(detail_headers) + len(suppliers) * 5 + 3 + len(pr_headers) + len(right_headers)
            html += f'<tr class="section-row"><td colspan="{total_cols}">{esc(label)}</td></tr>'
            continue

        html += '<tr class="commercial">'
        html += f'<td class="label">{esc(label)}</td>'
        for _ in range(len(detail_headers) - 1):
            html += "<td></td>"

        for supplier in suppliers:
            m = model["supplier_meta"].get(supplier, {})
            if field == "totalAB":
                tf = m.get("totalFirst", "")
                tl = m.get("totalLast", "")
                disp_tf = format_num(tf) if is_numeric(tf) else esc(tf)
                disp_tl = format_num(tl) if is_numeric(tl) else esc(tl)
                html += "<td></td>"
                html += f'<td>{disp_tf}</td>'
                html += "<td></td>"
                html += f'<td>{disp_tl}</td>'
            elif field == "subtotal":
                first_value = m.get("subtotalFirst", m.get("subtotal", ""))
                last_value = m.get("subtotalLast", m.get("subtotal", ""))
                disp_fv = format_num(first_value) if is_numeric(first_value) else esc(first_value)
                disp_lv = format_num(last_value) if is_numeric(last_value) else esc(last_value)
                html += f'<td colspan="2">{disp_fv}</td>'
                html += f'<td colspan="2">{disp_lv}</td>'
            elif field == "freight":
                first_value = m.get("freightFirst", m.get("freight", ""))
                last_value = m.get("freightLast", m.get("freight", ""))
                disp_fv = format_num(first_value) if is_numeric(first_value) and not str(first_value).endswith("%") else esc(first_value)
                disp_lv = format_num(last_value) if is_numeric(last_value) and not str(last_value).endswith("%") else esc(last_value)
                html += f'<td colspan="2">{disp_fv}</td>'
                html += f'<td colspan="2">{disp_lv}</td>'
            elif field in ("lotBid", "eventBid"):
                first = m.get("firstBid") or {}
                last = m.get("lastBid") or {}
                fv = first.get(field, "")
                lv = last.get(field, "")
                html += f'<td colspan="2">{esc(display_meta_value(field, fv))}</td>'
                html += f'<td colspan="2">{esc(display_meta_value(field, lv))}</td>'
            else:
                first_value = m.get(field + "First", m.get(field, ""))
                last_value = m.get(field + "Last", m.get(field, ""))
                if field == "scope":
                    html += f'<td colspan="2">{esc(first_value)}</td>'
                    html += f'<td colspan="2">{esc(last_value)}</td>'
                else:
                    html += f'<td colspan="2">{esc(first_value)}</td>'
                    html += f'<td colspan="2">{esc(last_value)}</td>'

            html += SP

        html += "<td></td>"
        for _ in pr_headers:
            html += "<td></td>"
        html += SP
        for _ in right_headers:
            html += "<td></td>"
        html += "</tr>"

    html += "</tbody></table></div>"
    return html


# -------------------- Excel export --------------------

def style_cell(cell, value, fill=None, bold=False, color="FF222222", number=False):
    cell.value = excel_value(value)
    cell.font = Font(name="Calibri", size=10, bold=bold, color=color)
    cell.alignment = Alignment(vertical="center", horizontal="left", wrap_text=True)

    thin = Side(style="thin", color="FFD9D9D9")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)

    if number and is_numeric(value):
        cell.number_format = "#,##0"


def header_cell(cell, value, fill):
    cell.value = value
    cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFFFF")
    cell.fill = PatternFill("solid", fgColor=fill)
    cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)

    thin = Side(style="thin", color="FFD9D9D9")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def build_excel(model, mode):
    wb = Workbook()
    ws = wb.active
    ws.title = "Service Comparison" if mode == "service" else "Supplier Comparison"
    ws.sheet_view.showGridLines = True

    suppliers = model["suppliers"]
    items = model["items"]
    supplier_count = len(suppliers)

    detail_count = 7
    vendor_start = detail_count + 2
    vendor_cols = 4
    vendor_stride = vendor_cols + 1          # 4 data columns + 1 spacer
    savings_col = vendor_start + supplier_count * vendor_stride
    savings_spacer_col = savings_col + 1
    right_start = savings_col + 2
    right_gap_col = right_start + 2
    lpo_start = right_start + 3
    right_cols = 10
    last_col = right_start + right_cols - 1

    header_fill = "FF003B70"
    sub_header_fill = "FF5B7FA3"
    white = "FFFFFFFF"
    item_fill = "FFEAF3F9"
    low_fill = "FFE2F0D9"

    TITLE_ROW_HEIGHT = 28

    spacer_cols = [detail_count + 1, savings_spacer_col, right_gap_col] + [
        vendor_start + si * vendor_stride + vendor_cols
        for si in range(supplier_count)
    ]

    for col in range(1, last_col + 1):
        if col in spacer_cols:
            ws.column_dimensions[get_column_letter(col)].width = 8
        else:
            ws.column_dimensions[get_column_letter(col)].width = 1

    # Requisition ID in heading
    req_ids = []
    for s in suppliers:
        rid = norm(model["supplier_meta"].get(s, {}).get("requisitionId", ""))
        if rid and rid not in req_ids:
            req_ids.append(rid)
    req_str = ", ".join(req_ids)
    req_suffix = f" [Requisition ID: {req_str}]" if req_str else ""

    # Row 1: title (single line, left aligned, never wrapped)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    c = ws.cell(1, 1)
    c.value = f"JSW Dharamtar Port — {'Service' if mode == 'service' else 'Supplier'} Comparison{req_suffix}"
    c.font = Font(name="Calibri", size=15, bold=True, color="FFFFFFFF")
    c.fill = PatternFill("solid", fgColor=header_fill)
    c.alignment = Alignment(vertical="center", horizontal="left", wrap_text=False, indent=1)
    ws.row_dimensions[1].height = TITLE_ROW_HEIGHT

    if mode == "service":
        left_labels = ["Details", "RFQ item number", "Service Code", "Service / Item", "Service Long Text", "Qty", "UOM"]
    else:
        left_labels = ["Details", "RFQ item number", "Material Code", "Item", "Item text", "Qty", "UOM"]
    pr_labels = ["PR U/Rate", "PR total Value"]
    lpo_labels = ["LPO price", "LPO Value", "LPO Number", "LPO Vendor Code", "Currency", "L1 of L1", "L1 Value"]

    for i, label in enumerate(left_labels, 1):
        ws.merge_cells(start_row=2, start_column=i, end_row=4, end_column=i)
        header_cell(ws.cell(2, i), label, header_fill)

    # ---- Vendor headers + dynamic height calculation for row 2 ----
    # A vendor block is 14+15+14+15 = 58 characters wide. Bold Calibri 10
    # fits roughly 48 characters per line, so long names wrap onto extra lines.
    CHARS_PER_LINE = 48
    LINE_HEIGHT_PT = 14
    max_lines = 4

    def wrapped_lines(text):
        text = re.sub(r"\s+", " ", norm(text)).strip()
        return max(1, math.ceil(len(text) / CHARS_PER_LINE))

    for si, supplier in enumerate(suppliers):
        start = vendor_start + si * vendor_stride
        ws.merge_cells(start_row=2, start_column=start, end_row=2, end_column=start + 3)
        m = model["supplier_meta"].get(supplier, {})
        contact = norm(m.get("contactNumber", ""))
        email = norm(m.get("email", ""))
        technical_rating = norm(m.get("technicalRating", ""))
        is_rejected = is_technically_rejected(model, supplier)
        v_fill = "FFE31E24" if is_rejected else header_fill
        v_sub_fill = "FFC00000" if is_rejected else sub_header_fill

        # Collapse stray spaces/newlines inside the supplier name
        clean_supplier = re.sub(r"\s+", " ", norm(supplier)).strip()

        vendor_header = (
            f"{clean_supplier}\n"
            f"Contact: {contact}\n"
            f"Email: {email}\n"
            f"Technical Rating: {technical_rating}"
        )
        header_cell(ws.cell(2, start), vendor_header, v_fill)
        ws.cell(2, start).alignment = Alignment(
            vertical="center", horizontal="center", wrap_text=True
        )

        lines_needed = (
            wrapped_lines(clean_supplier)
            + wrapped_lines(f"Contact: {contact}")
            + wrapped_lines(f"Email: {email}")
            + wrapped_lines(f"Technical Rating: {technical_rating}")
        )
        max_lines = max(max_lines, lines_needed)

        ws.merge_cells(start_row=3, start_column=start, end_row=3, end_column=start + 1)
        header_cell(ws.cell(3, start), "Initially Quoted", v_sub_fill)

        ws.merge_cells(start_row=3, start_column=start + 2, end_row=3, end_column=start + 3)
        header_cell(ws.cell(3, start + 2), "Negotiated", v_sub_fill)

        for j, text in enumerate(["Unit Value", "Total Value", "Unit Value", "Total Value"]):
            header_cell(ws.cell(4, start + j), text, v_sub_fill)

        ws.column_dimensions[get_column_letter(start)].width = 14
        ws.column_dimensions[get_column_letter(start + 1)].width = 15
        ws.column_dimensions[get_column_letter(start + 2)].width = 14
        ws.column_dimensions[get_column_letter(start + 3)].width = 15

    # Height of row 2 so the full vendor card is visible
    header_row_height = max(60.0, max_lines * LINE_HEIGHT_PT + 8)

    ws.merge_cells(start_row=2, start_column=savings_col, end_row=4, end_column=savings_col)
    header_cell(ws.cell(2, savings_col), "Actual Savings", header_fill)

    for r in range(2, 5):
        style_cell(ws.cell(r, savings_spacer_col), "", fill=white)

    for j, label in enumerate(pr_labels):
        col = right_start + j
        ws.merge_cells(start_row=2, start_column=col, end_row=4, end_column=col)
        header_cell(ws.cell(2, col), label, header_fill)

    for r in range(2, 5):
        style_cell(ws.cell(r, right_gap_col), "", fill=white)

    for j, label in enumerate(lpo_labels):
        col = lpo_start + j
        ws.merge_cells(start_row=2, start_column=col, end_row=4, end_column=col)
        header_cell(ws.cell(2, col), label, header_fill)

    ws.row_dimensions[2].height = header_row_height
    ws.row_dimensions[3].height = 14
    ws.row_dimensions[4].height = 14

    row_num = 4

    # Row 5: Submission Date
    row_num += 1
    style_cell(ws.cell(row_num, 1), "Submission Date", fill=white, bold=True, color="FF003B70")
    for col in range(2, vendor_start):
        style_cell(ws.cell(row_num, col), "", fill=white)

    for si, supplier in enumerate(suppliers):
        start = vendor_start + si * vendor_stride
        m = model["supplier_meta"].get(supplier, {})
        first = m.get("firstBid") or {}
        last = m.get("lastBid") or {}
        fv = first.get("submitDate", "")
        lv = last.get("submitDate", "")

        style_cell(ws.cell(row_num, start), display_meta_value("submitDate", fv), fill=white)
        ws.merge_cells(start_row=row_num, start_column=start, end_row=row_num, end_column=start + 1)

        style_cell(ws.cell(row_num, start + 2), display_meta_value("submitDate", lv), fill=white)
        ws.merge_cells(start_row=row_num, start_column=start + 2, end_row=row_num, end_column=start + 3)

    style_cell(ws.cell(row_num, savings_col), "", fill=white)
    style_cell(ws.cell(row_num, savings_spacer_col), "", fill=white)
    for col in range(right_start, last_col + 1):
        style_cell(ws.cell(row_num, col), "", fill=white)

    # Items
    for idx, item in enumerate(items):
        row_num += 1
        fixed = fixed_item_row(model, item, mode)

        fixed_details = fixed[:detail_count]
        fixed_right = fixed[detail_count:]

        for ci, value in enumerate(fixed_details, 1):
            fill = item_fill if ci == 1 else ("FFFFFFFF" if idx % 2 else "FFFAFAFA")
            if norm(value) == "":
                fill = "FFFFFFFF"

            cell = ws.cell(row_num, ci)
            cell.font = Font(
                name="Calibri",
                size=10,
                bold=(ci == 1),
                color="FF003B70" if ci == 1 else "FF222222",
            )
            cell.alignment = Alignment(vertical="top", horizontal="left", wrap_text=True)
            thin = Side(style="thin", color="FFD9D9D9")
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            cell.fill = PatternFill("solid", fgColor=fill)

            if ci in (2, 6) and is_numeric(value):
                n = to_num(value)
                cell.value = int(round(n)) if abs(n - round(n)) < 1e-4 else n
                cell.number_format = "#,##0" if ci == 6 else "0"
            else:
                cell.value = norm(value)
                cell.number_format = "@"

        last_prices = [
            to_num(supplier_value(model, s, item, "price", "last"))
            for s in suppliers
            if is_numeric(supplier_value(model, s, item, "price", "last"))
            and not is_technically_rejected(model, s)
        ]
        lowest = min(last_prices) if last_prices else None
        qty = model["item_info"].get(item, {}).get("qty")

        for si, supplier in enumerate(suppliers):
            fu = supplier_value(model, supplier, item, "price", "first")
            lu = supplier_value(model, supplier, item, "price", "last")

            ft = to_num(fu) * to_num(qty) if is_numeric(fu) and is_numeric(qty) else ""
            lt = to_num(lu) * to_num(qty) if is_numeric(lu) and is_numeric(qty) else ""

            is_rejected = is_technically_rejected(model, supplier)

            for b, (unit, total) in enumerate([(fu, ft), (lu, lt)]):
                unit_col = vendor_start + si * vendor_stride + b * 2
                total_col = unit_col + 1

                fill_u = None
                fill_t = None
                text_color = "FF222222"

                if norm(unit) == "":
                    fill_u = "FFFFF3CF"
                    fill_t = "FFFFF3CF"
                elif is_rejected:
                    fill_u = "FFFCE8E6"
                    fill_t = "FFFCE8E6"
                    text_color = "FFC00000"
                elif b == 1 and is_numeric(unit) and lowest is not None and to_num(unit) == lowest:
                    fill_u = low_fill
                    fill_t = low_fill
                    text_color = "FF146C43"

                style_cell(
                    ws.cell(row_num, unit_col), unit, fill=fill_u, number=True,
                    bold=(fill_u == low_fill), color=text_color,
                )
                style_cell(
                    ws.cell(row_num, total_col), total, fill=fill_t, number=True,
                    bold=(fill_t == low_fill), color=text_color,
                )

        style_cell(ws.cell(row_num, savings_col), item_actual_savings(model, item, "last"), fill=white)
        style_cell(ws.cell(row_num, savings_spacer_col), "", fill=white)

        # PR section: PR U/Rate and PR total Value
        for j, value in enumerate(fixed_right[:2]):
            col = right_start + j
            fill = "FFFFFFFF" if norm(value) == "" else (item_fill if j == 1 else "FFFFFFFF")
            cell = ws.cell(row_num, col)
            cell.font = Font(name="Calibri", size=10, color="FF222222")
            cell.alignment = Alignment(vertical="top", horizontal="left", wrap_text=True)
            thin = Side(style="thin", color="FFD9D9D9")
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            cell.fill = PatternFill("solid", fgColor=fill)
            if is_numeric(value):
                cell.value = int(round(to_num(value)))
                cell.number_format = "#,##0"
            else:
                cell.value = norm(value)
                cell.number_format = "@"

        # LPO/L1 section
        lpo_values = fixed_right[2:2 + len(lpo_labels)]
        while len(lpo_values) < len(lpo_labels):
            lpo_values.append("")

        for j, value in enumerate(lpo_values):
            col = lpo_start + j
            cell = ws.cell(row_num, col)
            cell.font = Font(name="Calibri", size=10, color="FF222222")
            cell.alignment = Alignment(vertical="top", horizontal="left", wrap_text=True)
            thin = Side(style="thin", color="FFD9D9D9")
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            cell.fill = PatternFill("solid", fgColor="FFFFFFFF")
            if j in (0, 1, 5, 6) and is_numeric(value):
                cell.value = int(round(to_num(value)))
                cell.number_format = "#,##0"
            else:
                cell.value = norm(value)
                cell.number_format = "@"

    # Total
    row_num += 1
    style_cell(ws.cell(row_num, 1), "Total", fill=white, bold=True, color="FF003B70")

    pr_grand_total = int(round(sum(
        to_num(model["item_info"].get(item, {}).get("prTotal"))
        for item in items
        if is_numeric(model["item_info"].get(item, {}).get("prTotal"))
    )))
    lpo_grand_total = int(round(sum(
        to_num(model["item_info"].get(item, {}).get("lpoPrice")) *
        to_num(model["item_info"].get(item, {}).get("qty"))
        for item in items
        if is_numeric(model["item_info"].get(item, {}).get("lpoPrice"))
        and is_numeric(model["item_info"].get(item, {}).get("qty"))
    )))

    for col in range(2, vendor_start):
        style_cell(ws.cell(row_num, col), "", fill=white)

    first_sums = [grand_totals(model, s, "first") for s in suppliers]
    last_sums = [grand_totals(model, s, "last") for s in suppliers]

    for si, supplier in enumerate(suppliers):
        start = vendor_start + si * vendor_stride
        vals = ["", first_sums[si]["totalValue"], "", last_sums[si]["totalValue"]]
        for j, v in enumerate(vals):
            style_cell(
                ws.cell(row_num, start + j), v,
                fill=item_fill, bold=True, color="FF003B70", number=True,
            )

    style_cell(ws.cell(row_num, savings_col), "", fill=white)
    style_cell(ws.cell(row_num, savings_spacer_col), "", fill=white)
    total_right_pr = ["", pr_grand_total]
    for j, value in enumerate(total_right_pr):
        style_cell(
            ws.cell(row_num, right_start + j), value,
            fill=item_fill if j == 1 else white, bold=(j == 1),
            color="FF003B70" if j == 1 else "FF222222", number=(j == 1),
        )
    style_cell(ws.cell(row_num, right_gap_col), "", fill=white)
    l1_grand_total = calculate_l1_grand_total(model)
    total_right_lpo = ["", lpo_grand_total, "", "", "", "", l1_grand_total]
    for j, value in enumerate(total_right_lpo):
        is_val = (j == 1 or j == 6)
        style_cell(
            ws.cell(row_num, lpo_start + j), value,
            fill=item_fill if is_val else white, bold=is_val,
            color="FF003B70" if is_val else "FF222222", number=is_val,
        )

    # Commercial terms
    section_rows = set()
    for label, field, is_section in TARGET_TERMS:
        if mode == "service" and field == "category":
            continue
        row_num += 1

        if is_section:
            section_rows.add(row_num)
            ws.merge_cells(start_row=row_num, start_column=1, end_row=row_num, end_column=last_col)
            c = ws.cell(row_num, 1)
            c.value = label
            c.font = Font(name="Calibri", size=10, bold=True, color="FF003B70")
            c.fill = PatternFill("solid", fgColor="FFD9EAF7")
            c.alignment = Alignment(vertical="center", horizontal="left")
            thin = Side(style="thin", color="FFD9D9D9")
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            continue

        style_cell(ws.cell(row_num, 1), label, fill=white, bold=True, color="FF003B70")
        for col in range(2, vendor_start):
            style_cell(ws.cell(row_num, col), "", fill=white)

        for si, supplier in enumerate(suppliers):
            start = vendor_start + si * vendor_stride
            m = model["supplier_meta"].get(supplier, {})

            if field == "totalAB":
                style_cell(ws.cell(row_num, start), "", fill=white)
                style_cell(ws.cell(row_num, start + 1), m.get("totalFirst", ""), fill=white, number=True)
                style_cell(ws.cell(row_num, start + 2), "", fill=white)
                style_cell(ws.cell(row_num, start + 3), m.get("totalLast", ""), fill=white, number=True)
            elif field == "subtotal":
                first_value = m.get("subtotalFirst", m.get("subtotal", ""))
                last_value = m.get("subtotalLast", m.get("subtotal", ""))
                style_cell(ws.cell(row_num, start), first_value, fill=white, number=True)
                ws.merge_cells(start_row=row_num, start_column=start, end_row=row_num, end_column=start + 1)
                style_cell(ws.cell(row_num, start + 2), last_value, fill=white, number=True)
                ws.merge_cells(start_row=row_num, start_column=start + 2, end_row=row_num, end_column=start + 3)
            elif field == "freight":
                first_value = m.get("freightFirst", m.get("freight", ""))
                last_value = m.get("freightLast", m.get("freight", ""))
                is_num_f = is_numeric(first_value) and not str(first_value).endswith("%")
                is_num_l = is_numeric(last_value) and not str(last_value).endswith("%")
                style_cell(ws.cell(row_num, start), first_value, fill=white, number=is_num_f)
                ws.merge_cells(start_row=row_num, start_column=start, end_row=row_num, end_column=start + 1)
                style_cell(ws.cell(row_num, start + 2), last_value, fill=white, number=is_num_l)
                ws.merge_cells(start_row=row_num, start_column=start + 2, end_row=row_num, end_column=start + 3)
            elif field in ("lotBid", "eventBid"):
                first = m.get("firstBid") or {}
                last = m.get("lastBid") or {}
                fv = first.get(field, "")
                lv = last.get(field, "")
                style_cell(ws.cell(row_num, start), display_meta_value(field, fv), fill=white)
                ws.merge_cells(start_row=row_num, start_column=start, end_row=row_num, end_column=start + 1)
                style_cell(ws.cell(row_num, start + 2), display_meta_value(field, lv), fill=white)
                ws.merge_cells(start_row=row_num, start_column=start + 2, end_row=row_num, end_column=start + 3)
            elif field == "scope":
                style_cell(ws.cell(row_num, start), m.get("scopeFirst", ""), fill=white)
                ws.merge_cells(start_row=row_num, start_column=start, end_row=row_num, end_column=start + 1)
                style_cell(ws.cell(row_num, start + 2), m.get("scopeLast", ""), fill=white)
                ws.merge_cells(start_row=row_num, start_column=start + 2, end_row=row_num, end_column=start + 3)
            else:
                first_value = m.get(field + "First", m.get(field, ""))
                last_value = m.get(field + "Last", m.get(field, ""))
                style_cell(ws.cell(row_num, start), first_value, fill=white)
                ws.merge_cells(start_row=row_num, start_column=start, end_row=row_num, end_column=start + 1)
                style_cell(ws.cell(row_num, start + 2), last_value, fill=white)
                ws.merge_cells(start_row=row_num, start_column=start + 2, end_row=row_num, end_column=start + 3)

        style_cell(ws.cell(row_num, savings_col), "", fill=white)
        style_cell(ws.cell(row_num, savings_spacer_col), "", fill=white)
        for col in range(right_start, last_col + 1):
            style_cell(ws.cell(row_num, col), "", fill=white)

    ws.auto_filter.ref = None

    # ============================================================
    # PURE WHITE SPACER COLUMNS
    # ============================================================
    white_fill = PatternFill(fill_type="solid", fgColor="FFFFFFFF")
    no_border = Border()

    for spacer_col in spacer_cols:
        ws.column_dimensions[get_column_letter(spacer_col)].width = 1
        for r in range(1, ws.max_row + 1):
            cell = ws.cell(r, spacer_col)
            if isinstance(cell, MergedCell):
                continue
            cell.fill = white_fill
            cell.border = no_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.value = ""

    # Item / Item Text columns: wrap data cells, keep headers on one line
    item_text_cols = [4, 5]
    for row in range(6, ws.max_row + 1):
        for col in item_text_cols:
            ws.cell(row, col).alignment = Alignment(
                horizontal="left", vertical="top", wrap_text=True
            )
    for row in range(1, 5):
        for col in item_text_cols:
            cell = ws.cell(row, col)
            if isinstance(cell, MergedCell):
                continue
            if row == 1:
                continue  # keep the title's own left alignment
            cell.alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=False
            )

    # ============================================================
    # FINAL COLUMN WIDTHS
    # ============================================================
    ws.column_dimensions["A"].width = 10.6
    ws.column_dimensions["B"].width = 6
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 20
    ws.column_dimensions["F"].width = 7
    ws.column_dimensions["G"].width = 6

    for si, supplier in enumerate(suppliers):
        start = vendor_start + si * vendor_stride
        ws.column_dimensions[get_column_letter(start)].width = 14
        ws.column_dimensions[get_column_letter(start + 1)].width = 15
        ws.column_dimensions[get_column_letter(start + 2)].width = 14
        ws.column_dimensions[get_column_letter(start + 3)].width = 15

    ws.column_dimensions[get_column_letter(savings_col)].width = 14
    for j in range(len(pr_labels)):
        ws.column_dimensions[get_column_letter(right_start + j)].width = 14
    for j in range(len(lpo_labels)):
        ws.column_dimensions[get_column_letter(lpo_start + j)].width = 12

    for spacer_col in spacer_cols:
        ws.column_dimensions[get_column_letter(spacer_col)].width = 1

    # ============================================================
    # BOLD OUTLINE AROUND EACH VENDOR BLOCK
    # ============================================================
    outline_side = Side(style="medium", color="FF003B70")

    def outline_range(r1, r2, c1, c2):
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cell = ws.cell(r, c)
                b = cell.border
                cell.border = Border(
                    left=outline_side if c == c1 else b.left,
                    right=outline_side if c == c2 else b.right,
                    top=outline_side if r == r1 else b.top,
                    bottom=outline_side if r == r2 else b.bottom,
                )

    segments = []
    seg_start = None
    for r in range(2, ws.max_row + 1):
        if r in section_rows:
            if seg_start is not None:
                segments.append((seg_start, r - 1))
                seg_start = None
        elif seg_start is None:
            seg_start = r
    if seg_start is not None:
        segments.append((seg_start, ws.max_row))

    for si in range(supplier_count):
        start = vendor_start + si * vendor_stride
        for r1, r2 in segments:
            outline_range(r1, r2, start, start + 3)

    fixed_outline_ranges = [
        (1, detail_count),
        (savings_col, savings_col),
        (right_start, right_start + len(pr_labels) - 1),
        (lpo_start, last_col),
    ]
    for c1, c2 in fixed_outline_ranges:
        for r1, r2 in segments:
            outline_range(r1, r2, c1, c2)

    # ============================================================
    # FREEZE PANES + PRINT SETUP
    # "A5" freezes only the 4 header rows. Freezing column A ("B5")
    # was cutting the merged title in row 1 down to the width of column A.
    # ============================================================
    ws.freeze_panes = "A5"

    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5

    # ============================================================
    # FINAL ROW HEIGHTS (set once, at the very end)
    #   Row 1      = title
    #   Row 2      = vendor cards, height computed from the longest header
    #   Rows 3-4   = sub headers
    #   Rows 5+    = data rows
    # ============================================================
    for r in range(5, ws.max_row + 1):
        ws.row_dimensions[r].height = 12
    ws.row_dimensions[1].height = TITLE_ROW_HEIGHT
    ws.row_dimensions[2].height = header_row_height
    ws.row_dimensions[3].height = 14
    ws.row_dimensions[4].height = 14

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


# -------------------- Session state --------------------

if "mode" not in st.session_state:
    st.session_state.mode = None

if "model" not in st.session_state:
    st.session_state.model = None

if "pr_lookup" not in st.session_state:
    st.session_state.pr_lookup = {}

if "pr_status" not in st.session_state:
    st.session_state.pr_status = "Not uploaded"

# LPO lookup is intentionally kept as an empty compatibility value.
# LPO Number / LPO Vendor Code are sourced from Bid History; no separate LPO upload is required.
if "lpo_lookup" not in st.session_state:
    st.session_state.lpo_lookup = {}

if "selected_sheet" not in st.session_state:
    st.session_state.selected_sheet = None

if "main_file_name" not in st.session_state:
    st.session_state.main_file_name = ""

if "main_signature" not in st.session_state:
    st.session_state.main_signature = None

if "pr_signature" not in st.session_state:
    st.session_state.pr_signature = None

if "terms_lookup" not in st.session_state:
    st.session_state.terms_lookup = {}

if "terms_status" not in st.session_state:
    st.session_state.terms_status = "Not uploaded"

if "terms_signature" not in st.session_state:
    st.session_state.terms_signature = None

if "model_signature" not in st.session_state:
    st.session_state.model_signature = None


def reset_app():
    st.session_state.model = None
    st.session_state.pr_lookup = {}
    st.session_state.pr_status = "Not uploaded"
    st.session_state.lpo_lookup = {}
    st.session_state.terms_lookup = {}
    st.session_state.terms_status = "Not uploaded"
    st.session_state.terms_signature = None
    st.session_state.selected_sheet = None
    st.session_state.main_file_name = ""


# -------------------- Mode selection --------------------

if st.session_state.mode is None:
    st.markdown(
        f"""
        <div class="jsw-mode-card">
          <div class="jsw-mode-brand">
            <div class="jsw-logo-box">
              <img src="{LOGO_SRC}" alt="JSW">
            </div>
            <div>
              <strong>JSW Dharamtar Port</strong>
              <span>Digital Procurement Workspace</span>
            </div>
          </div>

          <h1 class="jsw-mode-title">Bid Ledger</h1>
          <p class="jsw-mode-sub">
            Select the type of commercial comparison you want to prepare.
            Supplier and Service use separate upload flows because their source
            Excel structures are different, while the final comparison format remains consistent.
          </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    c1, c2 = st.columns(2, gap="large")

    with c1:
        st.markdown(
            """
            <div class="kpi-card" style="min-height:190px;">
              <div class="kpi-icon">🏢</div>
              <div class="kpi-title" style="font-size:20px;">Supplier Comparison</div>
              <div class="small-note" style="margin-top:8px;">
                Upload supplier bid history + PR Excel and convert them into the
                supplier comparison format with L1, L1 Value, supplier prices and commercial terms.
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if st.button("Open Supplier Comparison →", use_container_width=True, type="primary"):
            st.session_state.mode = "supplier"
            reset_app()
            st.rerun()

    with c2:
        st.markdown(
            """
            <div class="kpi-card" style="min-height:190px;">
              <div class="kpi-icon">🛠️</div>
              <div class="kpi-title" style="font-size:20px;">Service Comparison</div>
              <div class="small-note" style="margin-top:8px;">
                Upload service bid history + Service PR Excel. Service Code is
                matched with the PR Activity number and converted into the same management-ready style.
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if st.button("Open Service Comparison →", use_container_width=True):
            st.session_state.mode = "service"
            reset_app()
            st.rerun()

    st.markdown("<br><div class='small-note'>JSW Dharamtar Port • Bid Ledger</div>", unsafe_allow_html=True)
    st.stop()


# -------------------- Main application --------------------

mode = st.session_state.mode
mode_title = "Service Comparison" if mode == "service" else "Supplier Comparison"
mode_sub = (
    "Compare service quotations side by side, identify the lowest service rate instantly, "
    "and export a clean management-ready workbook."
    if mode == "service"
    else
    "Compare supplier quotations side by side, identify the lowest bid instantly, "
    "and export a clean management-ready workbook."
)

st.markdown(
    f"""
    <div class="jsw-topband">
      <div class="jsw-brandbar">
        <div class="jsw-brand">
          <div class="jsw-mark">
            <img src="{LOGO_SRC}" alt="JSW">
          </div>
          <div class="jsw-brand-copy">
            <strong>JSW Dharamtar Port</strong>
          </div>
        </div>
        <div class="jsw-port-chip">Dharamtar • Maharashtra</div>
      </div>

      <p class="jsw-eyebrow">Digital Procurement Workspace</p>
      <h1 class="jsw-hero-title">Bid Ledger <span>{mode_title}</span></h1>
      <p class="jsw-hero-sub">{mode_sub}</p>

      <div class="jsw-pills">
        <span class="jsw-pill">✓ Side-by-side comparison</span>
        <span class="jsw-pill">✓ L1 identification</span>
        <span class="jsw-pill">✓ Excel export</span>
        <span class="jsw-pill">✓ Streamlit processing</span>
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)

k1, k2, k3, k4 = st.columns(4, gap="small")
for col, icon, title, sub in [
    (k1, "⚓", "Port Operations", "Dharamtar Port"),
    (k2, "📊", "Supplier Analysis", "First & last bid tracking"),
    (k3, "🏆", "L1 Detection", "Lowest value highlighted"),
    (k4, "↗", "Excel Ready", "Styled export"),
]:
    with col:
        st.markdown(
            f"""
            <div class="kpi-card">
              <div class="kpi-icon">{icon}</div>
              <div class="kpi-title">{title}</div>
              <div class="kpi-sub">{sub}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

st.markdown("<br>", unsafe_allow_html=True)

# -------------------- Upload workspace --------------------
st.markdown(
    """
    <div style="margin:6px 0 12px;">
      <div style="font:800 19px Manrope,sans-serif;color:#003B70;">Upload & Prepare</div>
      <div class="small-note" style="margin-top:3px;">
        Upload the source files. The third Questions & Terms file supplies vendor
        commercial questions and terms for both comparison types.
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)

up1, up2, up3, act = st.columns([1.2, 1.2, 1.2, .55], gap="medium")

with up1:
    st.markdown(
        """
        <div class="upload-panel">
          <div class="upload-title">📊 Bid History</div>
          <div class="upload-sub">
            Supplier / service quotation history. LPO Number and LPO Vendor Code
            are taken from this file.
          </div>
        """,
        unsafe_allow_html=True,
    )
    main_file = st.file_uploader(
        "Upload bid history",
        type=["xls", "xlsx", "csv"],
        key=f"main_file_{mode}",
        label_visibility="collapsed",
    )
    st.markdown("</div>", unsafe_allow_html=True)

with up2:
    st.markdown(
        """
        <div class="upload-panel">
          <div class="upload-title">📋 Purchase Requisition</div>
          <div class="upload-sub">
            PR U/Rate and PR total Value are matched using the complete
            Material Code or Activity Number.
          </div>
        """,
        unsafe_allow_html=True,
    )
    pr_file = st.file_uploader(
        "Upload PR Excel",
        type=["xls", "xlsx", "csv"],
        key=f"pr_file_{mode}",
        label_visibility="collapsed",
    )
    st.markdown("</div>", unsafe_allow_html=True)

with up3:
        st.markdown(
                """
                <div class="upload-panel">
                    <div class="upload-title">📑 Questions & Terms</div>
                    <div class="upload-sub">
                        Vendor commercial questions, terms and scope. Values are matched
                        to the vendor name from the Bid History.
                    </div>
                """,
                unsafe_allow_html=True,
        )
        terms_file = st.file_uploader(
                "Upload Questions & Terms Excel",
                type=["xls", "xlsx", "csv"],
                key=f"terms_file_{mode}",
                label_visibility="collapsed",
        )
        st.markdown("</div>", unsafe_allow_html=True)

with act:
    st.markdown(
        """
        <div class="upload-panel">
          <div class="upload-title">⚙ Actions</div>
          <div class="upload-sub">Start again or switch comparison type.</div>
        """,
        unsafe_allow_html=True,
    )
    if st.button("⌂ Change Type", use_container_width=True):
        reset_app()
        st.session_state.mode = None
        st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)

st.markdown(
    f"""
    <div class="status-panel">
      <span class="section-label" style="margin:0 0 5px;">Current status</span>
      <div style="display:flex;gap:24px;flex-wrap:wrap;font-size:11px;">
        <span class="{'status-ok' if main_file is not None else 'status-muted'}">
          {'✓' if main_file is not None else '○'} Bid History
          {'— ' + esc(main_file.name) if main_file is not None else '— waiting for upload'}
        </span>
        <span class="{'status-ok' if pr_file is not None else 'status-muted'}">
          {'✓' if pr_file is not None else '○'} PR File
          {'— ' + esc(pr_file.name) if pr_file is not None else '— waiting for upload'}
        </span>
        <span class="{'status-ok' if terms_file is not None else 'status-muted'}">
          {'✓' if terms_file is not None else '○'} Questions & Terms
          {'— ' + esc(terms_file.name) if terms_file is not None else '— waiting for upload'}
        </span>
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)

help_text = (
    "For Service Comparison, **Service Code ↔ Activity number** is matched exactly. "
    "**PR U/Rate** and **PR total Value** come from the PR file. "
    "**LPO Number** and **LPO Vendor Code** come directly from Bid History."
    if mode == "service"
    else
    "For Supplier Comparison, **complete Material Code** is matched exactly. "
    "**PR U/Rate** and **PR total Value** come from the PR file. "
    "**LPO Number** and **LPO Vendor Code** come directly from Bid History."
)
st.markdown(f"<div class='help-text'>{help_text}</div>", unsafe_allow_html=True)

# Load Questions & Terms whenever it changes.
if terms_file is not None:
    terms_signature = (terms_file.name, len(terms_file.getvalue()))
    if st.session_state.get("terms_signature") != terms_signature:
        try:
            lookup, status = build_supplier_terms_lookup(terms_file)
            st.session_state.terms_lookup = lookup
            st.session_state.terms_status = status
            st.session_state.terms_signature = terms_signature
            st.session_state.model = None
            st.session_state.model_signature = None
        except Exception as e:
            st.error(f"Could not read Questions & Terms file: {e}")

# Load PR whenever it changes.
if pr_file is not None:
    pr_signature = (pr_file.name, len(pr_file.getvalue()))
    if st.session_state.get("pr_signature") != pr_signature:
        lookup, status = build_pr_lookup(pr_file, mode)
        st.session_state.pr_lookup = lookup
        st.session_state.pr_status = status
        st.session_state.pr_signature = pr_signature
        # Rebuild current main model if already uploaded.
        if main_file is not None and st.session_state.model is not None:
            try:
                sheets, names = read_excel_file(main_file)
                selected = st.session_state.selected_sheet or names[0]
                raw = sheets[selected]
                df, headers = prepare_bid_dataframe(raw)
                st.session_state.model = build_model(
                    df,
                    headers,
                    mode,
                    lookup,
                    st.session_state.get("lpo_lookup", {}),
                    st.session_state.get("terms_lookup", {}),
                )
            except Exception as e:
                st.error(f"Could not rebuild after PR upload: {e}")

# Load main workbook whenever it changes.
if main_file is not None:
    main_signature = (main_file.name, len(main_file.getvalue()))
    if st.session_state.get("main_signature") != main_signature:
        try:
            sheets, names = read_excel_file(main_file)
            st.session_state.main_sheets = sheets
            st.session_state.main_sheet_names = names
            st.session_state.selected_sheet = names[0]
            st.session_state.main_signature = main_signature
            st.session_state.main_file_name = main_file.name
        except Exception as e:
            st.error(f"Could not read the uploaded workbook: {e}")
            st.stop()

# Sheet selector
if st.session_state.get("main_sheet_names"):
    names = st.session_state.main_sheet_names
    if len(names) > 1:
        st.markdown("<div class='section-label'>Advanced</div>", unsafe_allow_html=True)
        selected_sheet = st.selectbox(
            "Sheet",
            names,
            index=names.index(st.session_state.selected_sheet)
            if st.session_state.selected_sheet in names else 0,
        )
        if selected_sheet != st.session_state.selected_sheet:
            st.session_state.selected_sheet = selected_sheet
            st.session_state.model = None
            st.rerun()

# Build model
if st.session_state.get("main_sheets") and st.session_state.selected_sheet:
    try:
        raw = st.session_state.main_sheets[st.session_state.selected_sheet]
        df, headers = prepare_bid_dataframe(raw)

        # Rebuild if no model or selected sheet changed.
        model_signature = (
            st.session_state.main_file_name,
            st.session_state.selected_sheet,
            len(df),
            len(headers),
            tuple(sorted(st.session_state.pr_lookup.keys()))[:5],
            tuple(sorted(st.session_state.get("lpo_lookup", {}).keys()))[:5],
            tuple(
                sorted(
                    (vendor, tuple(sorted(values.items())))
                    for vendor, values in st.session_state.get("terms_lookup", {}).items()
                )
            )[:5],
        )

        if st.session_state.get("model_signature") != model_signature:
            st.session_state.model = build_model(
                df,
                headers,
                mode,
                st.session_state.pr_lookup,
                st.session_state.get("lpo_lookup", {}),
                st.session_state.get("terms_lookup", {}),
            )
            st.session_state.model_signature = model_signature

    except Exception as e:
        st.error(f"Cannot convert this file: {e}")
        st.stop()

model = st.session_state.model

if model is None:
    st.markdown(
        """
        <div class="jsw-mode-card" style="margin:25px 0;padding:70px 20px;text-align:center;">
          <h2 style="font:800 25px Manrope,sans-serif;color:#003B70;">Upload a file to begin</h2>
          <p class="small-note">
            Upload the Bid History workbook and the PR workbook for the selected comparison type.
          </p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.stop()

# Search / compact controls
st.markdown("<div class='section-label' style='margin-top:18px;'>Comparison preview</div>", unsafe_allow_html=True)
c1, c2, c3 = st.columns([2.2, 1, 1], gap="small")
with c1:
    search = st.text_input(
        "Filter rows in preview",
        placeholder="e.g. price, delivery, material, service",
    )
with c2:
    st.metric("Items / Services", len(model["items"]))
with c3:
    st.metric("Vendors", len(model["suppliers"]))

st.markdown(
    "<div class='small-note'>"
    "Blank quotation cells are yellow only on item rows. "
    "Taxes, Duties & Freight Charges and JSW Terms rows remain white/blue and are never yellow. "
    "Highest-value red highlighting is intentionally removed."
    "</div>",
    unsafe_allow_html=True,
)

# Preview
html = build_preview_html(model, mode, search)
st.markdown(html, unsafe_allow_html=True)

# Export
st.markdown("<br>", unsafe_allow_html=True)
ec1, ec2 = st.columns([1, 3])

with ec1:
    try:
        excel_bytes = build_excel(model, mode)
        filename = (
            "service-comparison-converted.xlsx"
            if mode == "service"
            else "supplier-comparison-converted.xlsx"
        )
        st.download_button(
            "⇩ Export converted Excel",
            data=excel_bytes,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary",
        )
    except Exception as e:
        st.error(f"Could not build the Excel file: {e}")

with ec2:
    st.markdown(
        """
        <div class="small-note" style="padding-top:10px;">
          The conversion keeps the original application's core rules:
          first/last bid selection is based on Event Bid Version + submission date/time,
          PR values are matched by complete Material Code or Activity number,
          L1 is based on the last-bidding unit quotation, and Standard Payment Terms
          remain complete text.
        </div>
        """,
        unsafe_allow_html=True,
    )

st.markdown(
    "<div class='small-note' style='margin-top:25px;padding:18px 0;border-top:1px solid #D8E2EA;'>"
    "<b style='color:#00539B;'>JSW Dharamtar Port</b> • Bid Ledger • "
    "Files are processed by this Streamlit application and are not sent to an external JavaScript service."
    "</div>",
    unsafe_allow_html=True,
)
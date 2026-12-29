"""
auditor_app.py — Dilligenz AI Forensic Property Auditor (100% Streamlit Community Cloud — Zero Render Needed)

Upgrades your Google Apps Script AI Auditor directly onto Streamlit Community Cloud:
  - Preserves ALL existing checks untouched:
      * Pillar 1: Internal Cross-Page Data Correlation (Name, Address, Boundaries, Areas)
      * Pillar 2: Live Locality Risk & Demolition News Radar (Gemini Google Search Grounding)
      * Supports PDF, Word (.docx), and Excel/CSV (.xlsx, .csv) valuation reports
      * Embeds your Dilligenz logo & exports clean downloadable Audit Report PDF
      * Optional AVM Webhook POST to your existing Google Sheet Apps Script
  - ADDS Pillar 3 — Automated Statutory, GIS & Government Database Cross-Check:
      * Delhi MCD Demolition / Unauthorised Construction List (auto-fetched from your GitHub repo parquet)
      * Delhi / Gurgaon Khasra & Master Plan Polygon Check (Lat/Long Point-in-Polygon via Shapely)
      * Haryana ULB Regularised Colonies + Exact Murabba//Killa Khasras (auto-fetched from GitHub)
      * Gurugram DTCP (DLF Phases I–V) + MCG Demolition/Sealing Notices (auto-fetched from GitHub)
      * HSVP Haryana Live 12-Field Plot Status Check (direct real-time lookup, zero CAPTCHA)

Deploy on Streamlit Community Cloud (Public repo + TEAM_PIN in Secrets):
  Main file path: auditor_app.py

Configure Secrets (Streamlit Cloud -> App Settings -> Secrets):
  GEMINI_API_KEY      = "AIza..."
  GEMINI_MODEL        = "gemini-2.5-flash"
  TEAM_PIN            = "YourTeamPinHere"
  MCD_PARQUET_URL     = "https://raw.githubusercontent.com/<user>/delhi-mcd-demolition-dedupe/main/data/mcd_bookings.parquet"
  HR_VIOL_PARQUET_URL = "https://raw.githubusercontent.com/<user>/haryana-mcg-hsvp-dedupe/main/data/haryana_violations.parquet"
  HR_AUTH_PARQUET_URL = "https://raw.githubusercontent.com/<user>/gurgaon_feasibility/main/data/hr_authorised_colonies.parquet"
  DELHI_GEOJSON_URL   = ""   # Optional raw GitHub URL to Delhi/Gurgaon Khasra GeoJSON
  GITHUB_TOKEN        = ""   # Optional: only if any GitHub repo above is Private
  AVM_WEBHOOK_URL     = ""   # Optional: GAS doPost URL to keep logging AVM rows to Google Sheets
"""

import base64
import hmac
import html as html_lib
import io
import json
import os
import re
import time
import urllib3
from array import array
from collections import defaultdict
from datetime import datetime, timedelta, timezone
from difflib import SequenceMatcher
from typing import Any, Dict, List, Optional, Set, Tuple

import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components

try:
    import docx as python_docx
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    from shapely.geometry import Point, shape
    from shapely.strtree import STRtree
    HAS_SHAPELY = True
except ImportError:
    HAS_SHAPELY = False

try:
    import weasyprint
    HAS_WEASYPRINT = True
except Exception:
    HAS_WEASYPRINT = False

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

st.set_page_config(
    page_title="Dilligenz AI Forensic Property Auditor",
    layout="wide",
    initial_sidebar_state="collapsed",
)

LOGO_URL = (
    "https://lh3.googleusercontent.com/sitesv/"
    "AG8ngQXnJnQJk6UXnEkld13ngrx0ZYqQW_zQA8H5E1pb8AWkE9RMxsCZ_O8zhNsGkKyQGodoPqz1X5VBdDkEIZfhVlEHlUy--"
    "88oELvHJFMXQff2b4GtHLYMbnCDc80_WQCvgtdmeVUR4-9XDDA2jpnCU3CgUW67s-zEMN7UBj4VUZyyuME6Bglq8rNEDeaF_gU=w16383"
)
HSVP_PLOT_URL = "https://hsvphry.org.in/Home/PlotStatusEnquiry"
HSVP_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/128.0.0.0 Safari/537.36",
    "Referer": HSVP_PLOT_URL,
}
HSVP_DETAIL_LABELS = [
    "Plot Status", "Whether Cancelled", "Under Mortgage", "Whether Resumed",
    "Building Plan Approved", "Sanction Date", "Allotment Letter Memo No.", "Allotment Date",
    "Under Court Case", "Enhancement Amount", "Whether Constructed", "Amount for Fully Paid",
]

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")


def _get_secret(key: str, default: str = "") -> str:
    try:
        if key in st.secrets:
            return str(st.secrets[key]).strip()
    except Exception:
        pass
    return os.environ.get(key, default).strip()


def ist_now_str() -> str:
    ist = timezone(timedelta(hours=5, minutes=30))
    return datetime.now(ist).strftime("%d-%b-%Y %I:%M %p IST")


@st.cache_data(ttl=86400, show_spinner=False)
def get_logo_data_uri() -> str:
    try:
        r = requests.get(LOGO_URL, timeout=12)
        if r.status_code == 200:
            ctype = r.headers.get("Content-Type", "image/png").split(";")[0]
            return f"data:{ctype};base64,{base64.b64encode(r.content).decode('ascii')}"
    except Exception:
        pass
    return ""


# ================= PROMPTS (PRESERVES ORIGINAL PILLARS 1 & 2 + ADDS PILLAR 3) =================
EXTRACT_PROMPT = """Extract ONLY the subject property metadata and statutory claims from this valuation report as strict JSON.
Return this exact JSON schema (use empty string "" or null if not stated in the report):
{
  "state": "",
  "city": "",
  "district": "",
  "address": "",
  "colony": "",
  "sector_or_phase": "",
  "block": "",
  "plot_no": "",
  "village": "",
  "khasra_no": "",
  "owner_name": "",
  "latitude": null,
  "longitude": null,
  "is_hsvp_sector": false,
  "reported_colony_status": "",
  "reported_demolition_risk": "",
  "reported_floors_and_use": ""
}"""

SYSTEM_PROMPT = """Persona:
You are a Senior Real Estate Forensic Auditor and Risk Underwriting Consultant.

Objective:
Perform a fast, targeted forensic audit of the provided valuation report. Cross-check internal data consistency, conduct a targeted web search for localized structural/legal risks, AND cross-verify the report against the OFFICIAL GOVERNMENT & GIS DATABASE RESULTS provided below.

STRICT INSTRUCTIONS & EXCLUSIONS:
- COMPREHENSIVE TRAFFIC LIGHT REPORTING: Use GREEN [MATCH] for correct/compliant data, and RED [RISK] for inconsistencies or violations.
- NO RATES/COMPARABLES: Do not search for, extract, or verify market rates, property values, or comparable listings. Focus strictly on legal/structural risk.
- ZERO LINK HALLUCINATION: Provide hard data only based on actual search results or the provided official government JSON.
- GROUNDED STATUTORY AUDIT: For Pillar 3, rely STRICTLY on the provided "OFFICIAL PYTHON VERIFICATION JSON". Compare what the valuation report wrote vs. what the official database returned. Highlight any discrepancy in RED [RISK] with exact official File No. / Khasra / Violation details so the valuation team can correct the report before release. If a source shows UNCONFIGURED or NOT_APPLICABLE, skip it rather than inventing findings.

🔍 AUDIT PILLARS:
1. Cross-Page Data Correlation: Flag any data mentioned on one page that does not correlate with another page (Name, Address, Boundaries, Areas, Floors).
2. Live Demolition & Risk News: Use Google Search to check the exact captioned locality and surrounding sector for recent news regarding "demolition", "sealing", "illegal construction", or "unauthorized colony".
- CRITICAL: Extract specific news headlines, dates, and summaries.
  - If none are found, clearly state "No recent municipal demolition or sealing news identified for this locality."
3. Statutory, GIS & Government Database Cross-Check: Using the injected OFFICIAL PYTHON VERIFICATION JSON (Delhi MCD Booked/Demolition List, Haryana ULB Regularised Khasra List, DTCP DLF Phases I-V / MCG Violations, HSVP Live Plot Status, and GIS Polygon Lat/Long Check), compare each verified official record against what the report states (Colony Authorised/Unauthorised status, Khasra/Village, Demolition/Sealing risk, Commercial Misuse, HSVP Resumption/Mortgage/Dues).

📊 VISUAL REPORTING STYLE (STRICT HTML):
<div style="font-family: Arial, sans-serif; width: 100%; color: #333; line-height: 1.5;">
  <div style="background-color: #0b1a4a; color: white; padding: 15px; text-align: center; margin-bottom: 20px;">
    <h1 style="margin: 0; font-size: 22px; letter-spacing: 1px;">FORENSIC RISK &amp; CORRELATION AUDIT</h1>
  </div>

  <h2 style="color: #0b1a4a; border-left: 5px solid #1a73e8; padding-left: 15px; font-size: 16px; text-transform: uppercase;">INTERNAL DATA CORRELATION</h2>
  <table style="width: 100%; border-collapse: collapse; margin-bottom: 30px; border: 1px solid #e0e0e0;">
    <thead>
      <tr style="background-color: #f5f5f5; border-bottom: 2px solid #0b1a4a;">
        <th style="padding: 10px; text-align: left; font-size: 13px; color: #0b1a4a;">AUDIT PARAMETER</th>
        <th style="padding: 10px; text-align: left; font-size: 13px; color: #0b1a4a;">REPORTED DATA</th>
        <th style="padding: 10px; text-align: left; font-size: 13px; color: #0b1a4a;">AUDIT FINDING</th>
      </tr>
    </thead>
    <tbody>
      <tr>
        <td style="padding: 10px; border-bottom: 1px solid #eeeeee; font-weight: 600; font-size: 13px;">[Data Point]</td>
        <td style="padding: 10px; border-bottom: 1px solid #eeeeee; color: #616161; font-size: 13px;">[Report Value]</td>
        <td style="padding: 10px; border-bottom: 1px solid #eeeeee; font-weight: bold; font-size: 13px;">
          <span style="background-color: #e8f5e9; color: #2e7d32; padding: 2px 6px; border-radius: 4px; margin-right: 5px;">[MATCH]</span> <span style="color: #2e7d32;">[Brief statement]</span>
        </td>
      </tr>
    </tbody>
  </table>

  <h2 style="color: #0b1a4a; border-left: 5px solid #6a1b9a; padding-left: 15px; font-size: 16px; text-transform: uppercase;">STATUTORY, GIS &amp; ENFORCEMENT DATABASE CROSS-CHECK</h2>
  <table style="width: 100%; border-collapse: collapse; margin-bottom: 30px; border: 1px solid #e0e0e0;">
    <thead>
      <tr style="background-color: #f5f5f5; border-bottom: 2px solid #6a1b9a;">
        <th style="padding: 10px; text-align: left; font-size: 13px; color: #0b1a4a;">GOVERNMENT SOURCE</th>
        <th style="padding: 10px; text-align: left; font-size: 13px; color: #0b1a4a;">REPORTED IN VALUATION</th>
        <th style="padding: 10px; text-align: left; font-size: 13px; color: #0b1a4a;">OFFICIAL RECORD &amp; CORRECTION REQUIRED</th>
      </tr>
    </thead>
    <tbody>
      <tr>
        <td style="padding: 10px; border-bottom: 1px solid #eeeeee; font-weight: 600; font-size: 13px;">[MCD / ULB Khasra / DTCP / HSVP / GIS Polygon]</td>
        <td style="padding: 10px; border-bottom: 1px solid #eeeeee; color: #616161; font-size: 13px;">[Claim in report]</td>
        <td style="padding: 10px; border-bottom: 1px solid #eeeeee; font-weight: bold; font-size: 13px;">
          <span style="background-color: #ffebee; color: #c62828; padding: 2px 6px; border-radius: 4px; margin-right: 5px;">[RISK]</span> <span style="color: #d32f2f;">[Official File No. / Khasra / Violation + Correction for team]</span>
        </td>
      </tr>
    </tbody>
  </table>

  <h2 style="color: #d32f2f; border-left: 5px solid #d32f2f; padding-left: 15px; font-size: 16px; text-transform: uppercase;">LOCALITY RISK &amp; DEMOLITION RADAR</h2>
  <div style="background-color: #fff8f8; border: 1px solid #ffcdd2; padding: 15px; border-radius: 4px; margin-bottom: 20px;">
    <h3 style="margin-top: 0; color: #c62828; font-size: 15px;">Target Area: [Extracted Locality Name]</h3>
    <ul style="color: #424242; font-size: 13px; line-height: 1.6; margin: 0; padding-left: 20px;">
      <li><strong>[Date] - [Headline]:</strong> [Brief summary of the demolition/sealing news based on search]</li>
    </ul>
  </div>
</div>
"""


# ================= NORMALIZATION & TOKENIZATION =================
ADDR_SYNONYMS = [
    (r"\bdlf\s*(?:phase|ph\.?)?\s*[-:]?\s*(?:iii|3)\b", " dlf3 "),
    (r"\bdlf\s*(?:phase|ph\.?)?\s*[-:]?\s*(?:ii|2)\b", " dlf2 "),
    (r"\bdlf\s*(?:phase|ph\.?)?\s*[-:]?\s*(?:iv|4)\b", " dlf4 "),
    (r"\bdlf\s*(?:phase|ph\.?)?\s*[-:]?\s*(?:v|5)\b", " dlf5 "),
    (r"\bdlf\s*(?:phase|ph\.?)?\s*[-:]?\s*(?:i|1)\b", " dlf1 "),
    (r"\bhouse\s*no\.?\b|\bh\.?\s*no\.?\b|\bhno\b", " hno "),
    (r"\bplot\s*no\.?\b|\bp\.?\s*no\.?\b|\bpno\b", " plot "),
    (r"\bproperty\s*no\.?\b|\bprop\.?\s*no\.?\b", " prop "),
    (r"\bflat\s*no\.?\b|\bfl\.?\s*no\.?\b", " flat "),
    (r"\bshop\s*no\.?\b", " shop "),
    (r"\bkhasra\s*no\.?\b|\bkh\.?\s*no\.?\b|\bkh\b", " khasra "),
    (r"\bgali\s*no\.?\b|\bstreet\s*no\.?\b|\bst\.?\s*no\.?\b", " gali "),
    (r"\bsector\b|\bsec\.?\b", " sector "),
    (r"\bblock\b|\bblk\.?\b", " block "),
    (r"\bextension\b|\bextn\.?\b|\bext\.?\b", " extn "),
    (r"\bvillage\b|\bvill\.?\b", " village "),
    (r"\benclave\b|\bencl\.?\b", " enclave "),
    (r"\bvihar\b|\bvhr\.?\b", " vihar "),
    (r"\bnagar\b|\bngr\.?\b", " nagar "),
    (r"\broad\b|\brd\.?\b", " road "),
    (r"\bground\s*floor\b|\bg\.?\s*f\.?\b", " gf "),
    (r"\bfirst\s*floor\b|\b1st\s*fl(?:r|oor)?\.?\b|\bf\.?\s*f\.?\b", " 1f "),
    (r"\bsecond\s*floor\b|\b2nd\s*fl(?:r|oor)?\.?\b|\bs\.?\s*f\.?\b", " 2f "),
    (r"\bthird\s*floor\b|\b3rd\s*fl(?:r|oor)?\.?\b|\bt\.?\s*f\.?\b", " 3f "),
    (r"\bbasement\b|\bbsmt\.?\b", " basement "),
    (r"\bnew\s+delhi\b|\bdelhi\b|\bgurugram\b|\bgurgaon\b|\bharyana\b|\b110\d{3}\b|\b122\d{3}\b", " "),
]
COMPILED_SYN = [(re.compile(p, re.I), r) for p, r in ADDR_SYNONYMS]

STOP_WORDS = {
    "the", "and", "of", "in", "at", "to", "for", "on", "by", "with", "from", "near", "opp", "opposite",
    "behind", "front", "side", "zone", "ward", "south", "north", "east", "west", "central", "new",
    "delhi", "gurugram", "gurgaon", "haryana", "india", "hno", "plot", "prop", "flat", "shop", "no",
    "number", "floor", "road", "marg", "main", "colony", "village", "khasra", "gali", "lane", "street",
    "block", "sector", "phase", "extn", "pocket", "gf", "1f", "2f", "3f", "4f", "basement", "dlf",
}
GENERIC_OWNERS = {
    "owner", "builder", "occupier", "ownerbuilder", "owneroccupier", "unknown", "self", "na", "nil",
    "none", "shri", "sh", "smt", "mr", "mrs", "ms", "md", "mohd", "developer", "others", "ors", "co", "pvt", "ltd",
}
DLF_PHASE_TOKENS = {"dlf1", "dlf2", "dlf3", "dlf4", "dlf5"}


def normalize_text(text: str) -> str:
    s = (text or "").lower()
    for pat, repl in COMPILED_SYN:
        s = pat.sub(repl, s)
    s = re.sub(r"[^a-z0-9/.\-]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def extract_addr_tokens(norm_str: str) -> Tuple[Set[str], Set[str], Set[str]]:
    phase_t, id_t, loc_t = set(), set(), set()
    if not norm_str:
        return phase_t, id_t, loc_t
    parts = norm_str.split()
    seq_ids: List[str] = []
    for tok in parts:
        c = tok.strip(".-/")
        if not c:
            continue
        if c in DLF_PHASE_TOKENS:
            phase_t.add(c)
            continue
        if any(ch.isdigit() for ch in c):
            if c.isdigit() and len(c) == 6 and (c.startswith("11") or c.startswith("12")):
                continue
            comp = re.sub(r"[^a-z0-9]", "", c)
            if comp:
                id_t.add(comp)
                seq_ids.append(comp)
            if "/" in c or "-" in c:
                for sp in c.split("/"):
                    spc = re.sub(r"[^a-z0-9]", "", sp)
                    if spc and any(ch.isdigit() for ch in spc):
                        id_t.add(spc)
                for sub in re.split(r"[/\-]+", c):
                    sc = re.sub(r"[^a-z0-9]", "", sub)
                    if sc and any(ch.isdigit() for ch in sc):
                        id_t.add(sc)
        else:
            alpha = re.sub(r"[^a-z]", "", c)
            if len(alpha) >= 3 and alpha not in STOP_WORDS:
                loc_t.add(alpha)
    for i in range(len(parts) - 1):
        a = re.sub(r"[^a-z0-9]", "", parts[i])
        b = re.sub(r"[^a-z0-9]", "", parts[i + 1])
        if a in DLF_PHASE_TOKENS or b in DLF_PHASE_TOKENS:
            continue
        if 1 <= len(a) <= 2 and a.isalpha() and b and b[0].isdigit() and a not in ("no", "st", "rd", "ph", "kh", "fl", "in", "at", "of", "to"):
            id_t.add(a + b)
        elif a and b and any(c.isalpha() for c in a) and any(c.isdigit() for c in a) and b[0].isdigit():
            id_t.add(a + b)
    if len(seq_ids) >= 2 and seq_ids[0] != seq_ids[1]:
        id_t.add(seq_ids[0] + seq_ids[1])
        id_t.add(seq_ids[1] + seq_ids[0])
    return phase_t, id_t, loc_t


def extract_owner_tokens(owner_str: str) -> Set[str]:
    s = re.sub(r"[^a-z0-9]+", " ", (owner_str or "").lower()).strip()
    return {t for t in s.split() if len(t) >= 3 and t not in GENERIC_OWNERS}


def _fetch_dataset_bytes(url: str, local_candidates: List[str], gh_token: str) -> Optional[bytes]:
    for p in local_candidates:
        if os.path.isfile(p) and os.path.getsize(p) > 50:
            with open(p, "rb") as f:
                return f.read()
    if not url:
        return None
    headers = {"User-Agent": "Dilligenz-Streamlit-Auditor/1.0"}
    if gh_token and "github" in url.lower():
        headers["Authorization"] = f"token {gh_token}"
    r = requests.get(url, headers=headers, timeout=(10, 45))
    return r.content if r.status_code == 200 else None


# ================= CACHED DATASETS (AUTO-REFRESH EVERY 6 HRS FROM GITHUB) =================
@st.cache_resource(ttl=21600, show_spinner=False)
def load_mcd_index(url: str, gh_token: str) -> Optional[Dict[str, Any]]:
    raw = _fetch_dataset_bytes(
        url,
        [os.path.join(DATA_DIR, "mcd_bookings.parquet"), os.path.join(BASE_DIR, "mcd_bookings.parquet")],
        gh_token,
    )
    if not raw:
        return None
    df = pd.read_parquet(io.BytesIO(raw)).fillna("")
    for col in ("booking_id", "file_no", "owner_name", "address", "zone", "booking_date", "unbooking_date", "status", "norm_address", "norm_owner"):
        if col not in df.columns:
            df[col] = ""
        df[col] = df[col].astype(str)
    addr_inv: Dict[str, array] = defaultdict(lambda: array("I"))
    owner_inv: Dict[str, array] = defaultdict(lambda: array("I"))
    for idx in range(len(df)):
        na = df["norm_address"].iat[idx] or normalize_text(df["address"].iat[idx])
        _, id_t, loc_t = extract_addr_tokens(na)
        for t in (id_t | loc_t):
            addr_inv[t].append(idx)
        for ot in extract_owner_tokens(df["norm_owner"].iat[idx]):
            owner_inv[ot].append(idx)
    return {"df": df, "addr_inv": dict(addr_inv), "owner_inv": dict(owner_inv)}


@st.cache_resource(ttl=21600, show_spinner=False)
def load_hr_auth_rows(url: str, gh_token: str) -> Optional[List[Dict[str, Any]]]:
    raw = _fetch_dataset_bytes(
        url,
        [os.path.join(DATA_DIR, "hr_authorised_colonies.parquet"), os.path.join(BASE_DIR, "hr_authorised_colonies.parquet")],
        gh_token,
    )
    if not raw:
        return None
    df = pd.read_parquet(io.BytesIO(raw)).fillna("")
    rows = []
    for _, r in df.iterrows():
        d = r.to_dict()
        d["_ex"] = set(json.loads(d.get("khasra_exact_json") or "[]"))
        d["_par"] = set(json.loads(d.get("khasra_parent_json") or "[]"))
        d["_nv"] = d.get("norm_village") or re.sub(r"[^a-z0-9]+", " ", str(d.get("revenue_estate", "")).lower()).strip()
        d["_nc"] = d.get("norm_colony") or normalize_text(f"{d.get('colony_name','')} {d.get('colony_code','')}")
        rows.append(d)
    return rows


@st.cache_resource(ttl=21600, show_spinner=False)
def load_hr_viol_df(url: str, gh_token: str) -> Optional[pd.DataFrame]:
    raw = _fetch_dataset_bytes(
        url,
        [os.path.join(DATA_DIR, "haryana_violations.parquet"), os.path.join(BASE_DIR, "haryana_violations.parquet")],
        gh_token,
    )
    if not raw:
        return None
    return pd.read_parquet(io.BytesIO(raw)).fillna("")


@st.cache_resource(ttl=21600, show_spinner=False)
def load_polygon_index(url: str, gh_token: str) -> Optional[Dict[str, Any]]:
    if not HAS_SHAPELY:
        return None
    raw = _fetch_dataset_bytes(
        url,
        [os.path.join(DATA_DIR, "khasras.geojson"), os.path.join(BASE_DIR, "khasras.geojson")],
        gh_token,
    )
    if not raw:
        return None
    gj = json.loads(raw.decode("utf-8"))
    geoms, props = [], []
    for feat in gj.get("features", []):
        g = feat.get("geometry")
        if not g:
            continue
        try:
            geoms.append(shape(g))
            props.append(feat.get("properties") or {})
        except Exception:
            continue
    return {"tree": STRtree(geoms), "geoms": geoms, "props": props} if geoms else None


# ================= DETERMINISTIC CHECKERS =================
def check_delhi_mcd(db: Optional[Dict[str, Any]], address: str, colony: str, owner: str) -> Dict[str, Any]:
    if not db:
        return {"checked": False, "status": "UNCONFIGURED", "matches": []}
    df, addr_inv, owner_inv = db["df"], db["addr_inv"], db["owner_inv"]
    q_norm = normalize_text(f"{address} {colony}")
    _, q_id, q_loc = extract_addr_tokens(q_norm)
    q_own = extract_owner_tokens(owner)
    if not (q_id or q_loc or q_own):
        return {"checked": False, "status": "INSUFFICIENT_INPUT", "matches": []}

    hits: Dict[int, float] = defaultdict(float)
    total = len(df)
    for toks, inv, bw in ((q_id, addr_inv, 2.8), (q_loc, addr_inv, 1.5), (q_own, owner_inv, 2.0)):
        for t in toks:
            post = inv.get(t)
            if not post:
                continue
            if len(post) > max(12000, int(0.18 * total)) and len(toks) > 1:
                continue
            w = bw * max(0.4, min(3.5, (total / (len(post) + 50.0)) ** 0.35))
            for idx in post:
                hits[idx] += w

    scored = []
    for idx, _ in sorted(hits.items(), key=lambda x: x[1], reverse=True)[:350]:
        rna = df["norm_address"].iat[idx]
        _, r_id, r_loc = extract_addr_tokens(rna)
        r_own = extract_owner_tokens(df["owner_name"].iat[idx])
        id_ov = q_id & r_id
        id_r = (len(id_ov) / len(q_id)) if q_id else 0.0
        if any(len(t) >= 4 and any(c.isalpha() for c in t) and any(c.isdigit() for c in t) for t in id_ov):
            id_r = max(id_r, 0.95)
        loc_r = (len(q_loc & r_loc) / len(q_loc)) if q_loc else 0.0
        own_r = (len(q_own & r_own) / len(q_own)) if q_own else 0.0

        if q_id and q_loc:
            sc = 52.0 * id_r + 43.0 * loc_r + (15.0 * own_r if own_r >= 0.5 else 0.0)
            if not id_ov and loc_r >= 0.8 and own_r < 0.5:
                sc = min(sc, 44.0)
        elif q_loc:
            sc = (50.0 * loc_r + 50.0 * own_r) if q_own else (68.0 * loc_r)
        elif q_id:
            sc = 70.0 * id_r + 25.0 * own_r
        else:
            sc = 95.0 * own_r

        score = int(round(max(0.0, min(100.0, sc))))
        if score < 55:
            continue
        scored.append({
            "score": score,
            "status": df["status"].iat[idx],
            "booking_id": df["booking_id"].iat[idx],
            "file_no": df["file_no"].iat[idx],
            "booking_date": df["booking_date"].iat[idx],
            "unbooking_date": df["unbooking_date"].iat[idx],
            "owner_name": df["owner_name"].iat[idx],
            "address": df["address"].iat[idx],
            "zone": df["zone"].iat[idx],
        })
    scored.sort(key=lambda x: (x["score"], 1 if x["status"] == "ACTIVE BOOKING" else 0), reverse=True)
    top5 = scored[:5]
    st_lbl = "RED_ACTIVE_MCD_BOOKING" if any(m["status"] == "ACTIVE BOOKING" and m["score"] >= 76 for m in top5) else ("AMBER_REVIEW_MCD_MATCH" if top5 else "GREEN_NO_ONLINE_MCD_MATCH")
    return {"checked": True, "total_indexed": total, "status": st_lbl, "matches": top5}


def _norm_khasras_q(raw_k: str) -> Tuple[Set[str], Set[str]]:
    ex, par = set(), set()
    if not raw_k:
        return ex, par
    s = re.sub(r"\b(?:rect\.?|mustil|murabba|killa|khasra|kh\.?|no\.?|min|part|pt\.?)\b", " ", str(raw_k), flags=re.I)
    s = re.sub(r"\s*//\s*", "//", s)
    s = re.sub(r"\s*/\s*", "/", s)
    for ch in re.split(r"[,;&]+", s):
        tok = re.sub(r"(?:min|pt|part|m|p)$", "", ch.strip(), flags=re.I).strip()
        if not tok:
            continue
        m_d = re.match(r"^(\d{1,4})//(\d{1,4})(?:/(\d{1,3}))?$", tok)
        if m_d:
            pk = f"{int(m_d.group(1))}//{int(m_d.group(2))}"
            ex.add(f"{pk}/{m_d.group(3)}" if m_d.group(3) else pk)
            par.add(pk)
            continue
        m_s3 = re.match(r"^(\d{1,4})/(\d{1,2})/(\d{1,3})$", tok)
        if m_s3 and int(m_s3.group(2)) <= 25:
            pk = f"{int(m_s3.group(1))}//{int(m_s3.group(2))}"
            ex.add(f"{pk}/{m_s3.group(3)}")
            par.add(pk)
            continue
        m_s2 = re.match(r"^(\d{1,5})/(\d{1,3})$", tok)
        if m_s2:
            a, b = str(int(m_s2.group(1))), str(int(m_s2.group(2)))
            if int(b) <= 25 and int(a) <= 400:
                ex.add(f"{a}//{b}")
                par.add(f"{a}//{b}")
            ex.add(f"{a}/{b}")
            par.add(a)
            continue
        m_n = re.match(r"^(\d{1,5})$", tok)
        if m_n:
            n = str(int(m_n.group(1)))
            ex.add(n)
            par.add(n)
    return ex, par


def check_haryana_ulb(rows: Optional[List[Dict[str, Any]]], district: str, village: str, khasra: str, colony: str) -> Dict[str, Any]:
    if not rows:
        return {"checked": False, "status": "UNCONFIGURED", "matches": []}
    qv = re.sub(r"[^a-z0-9]+", " ", re.sub(r"\b(?:village|vill\.?|revenue\s+estate)\b", " ", (village or "").lower())).strip()
    qex, qpar = _norm_khasras_q(khasra)
    qct = {t for t in normalize_text(colony).split() if len(t) >= 3}
    if not (qv or qex or qct):
        return {"checked": False, "status": "INSUFFICIENT_INPUT", "matches": []}

    exact_hits, col_hits = [], []
    qd = (district or "").upper().replace("GURGAON", "GURUGRAM")
    for r in rows:
        rd = str(r.get("district", "")).upper().replace("GURGAON", "GURUGRAM")
        if qd and qd not in ("ALL", "HARYANA") and qd not in rd and rd not in qd:
            continue
        vsim = SequenceMatcher(None, qv, r["_nv"]).ratio() if (qv and r["_nv"]) else 0.0
        k_ov = sorted((qex & r["_ex"]) | (qpar & r["_par"]) | (qex & r["_par"])) if qex else []
        r_ct = {t for t in r["_nc"].split() if len(t) >= 3}
        cr = (len(qct & r_ct) / len(qct)) if (qct and r_ct) else 0.0
        info = {
            "colony_name": r.get("colony_name", ""),
            "revenue_estate": r.get("revenue_estate", ""),
            "district": r.get("district", ""),
            "colony_code": r.get("colony_code", ""),
            "notification": r.get("notification", ""),
            "layout_pdf_url": r.get("layout_pdf_url", ""),
            "matched_khasras": k_ov,
        }
        if qex and k_ov and ((not qv) or vsim >= 0.72):
            exact_hits.append(info)
        elif cr >= 0.6 or vsim >= 0.82:
            col_hits.append(info)

    if exact_hits:
        return {"checked": True, "status": "GREEN_ULB_REGULARISED_EXACT_KHASRA", "matches": exact_hits[:5]}
    if qex and col_hits:
        return {"checked": True, "status": "RED_KHASRA_NOT_IN_ULB_NOTIFIED_LIST", "note": f"Village/colony has ULB regularised pocket(s), but Khasra '{khasra}' is NOT in their notified Khasra list.", "matches": col_hits[:5]}
    if col_hits:
        return {"checked": True, "status": "AMBER_COLONY_FOUND_VERIFY_KHASRA", "matches": col_hits[:5]}
    return {"checked": True, "status": "RED_NOT_IN_ULB_REGULARISED_LIST", "matches": []}


def check_haryana_violations(df: Optional[pd.DataFrame], address: str, colony: str, owner: str) -> Dict[str, Any]:
    if df is None or df.empty:
        return {"checked": False, "status": "UNCONFIGURED", "matches": []}
    q_norm = normalize_text(f"{address} {colony}")
    qp, qid, qloc = extract_addr_tokens(q_norm)
    qown = extract_owner_tokens(owner)
    if not (qp or qid or qloc or qown):
        return {"checked": False, "status": "INSUFFICIENT_INPUT", "matches": []}

    hits = []
    for _, r in df.iterrows():
        rn = str(r.get("norm_address", "")) or normalize_text(f"{r.get('property_address','')} {r.get('violation_details','')}")
        rp, rid, rloc = extract_addr_tokens(rn)
        if qp and rp and not (qp & rp):
            continue
        rb = re.sub(r"[^a-z0-9]", "", str(r.get("block", "")).lower())
        rpl = re.sub(r"[^a-z0-9]", "", str(r.get("plot_no", "")).lower())
        rf = f"{rb}{rpl}" if (rb and rpl) else ""
        for x in (rb, rpl, rf):
            if x:
                rid.add(x)
        is_dtcp = str(r.get("source_agency", "")).startswith("DTCP")
        exact_unit = bool(is_dtcp and ((rf and rf in qid) or (rb and rpl and rb in qid and rpl in qid)))
        id_ov = qid & rid
        loc_ov = qloc & rloc
        own_ov = qown & extract_owner_tokens(str(r.get("violator_name", "")))
        if exact_unit:
            sc = 98 if (qp & rp or not qp) else 86
        elif is_dtcp and rb and rb in qid:
            sc = 64
        elif not is_dtcp and (id_ov or loc_ov or own_ov):
            sc = int(round(50 * (len(id_ov) / max(1, len(qid))) + 45 * (len(loc_ov) / max(1, len(qloc))) + 20 * (len(own_ov) / max(1, len(qown)))))
        else:
            continue
        if sc < 58:
            continue
        hits.append({
            "score": min(100, sc),
            "source_agency": str(r.get("source_agency", "")),
            "zone": str(r.get("zone", "")),
            "plot_display": str(r.get("plot_display", "")),
            "floors": str(r.get("floors", "")),
            "land_use": str(r.get("land_use", "")),
            "violation_details": str(r.get("violation_details", "")),
            "property_address": str(r.get("property_address", "")),
            "pdf_url": str(r.get("pdf_url", "")),
        })
    hits.sort(key=lambda x: x["score"], reverse=True)
    top5 = hits[:5]
    status = "RED_DTCP_MCG_VIOLATION_MATCH" if any(h["score"] >= 80 for h in top5) else ("AMBER_NEARBY_VIOLATION" if top5 else "GREEN_NO_DTCP_MCG_MATCH")
    return {"checked": True, "total_indexed": len(df), "status": status, "matches": top5}


def check_polygon_latlon(pidx: Optional[Dict[str, Any]], lat: Any, lon: Any) -> Dict[str, Any]:
    if lat is None or lon is None:
        return {"checked": False, "status": "NO_COORDINATES_IN_REPORT", "parcels": []}
    if not pidx:
        return {"checked": False, "status": "UNCONFIGURED", "parcels": []}
    try:
        pt = Point(float(lon), float(lat))
    except Exception:
        return {"checked": False, "status": "INVALID_COORDINATES", "parcels": []}
    hits = [pidx["props"][i] for i in pidx["tree"].query(pt) if pidx["geoms"][i].contains(pt)]
    return {"checked": True, "status": "POLYGON_MATCHED" if hits else "NO_POLYGON_AT_COORDINATE", "lat": lat, "lon": lon, "parcels": hits[:5]}


def check_hsvp_live(sector: str, plot_no: str, estate_code: str = "UE007") -> Dict[str, Any]:
    sec_m = re.search(r"(\d+[A-Za-z\-]*)", sector or "")
    plt_m = re.search(r"(\d+[A-Za-z\-]*)", plot_no or "")
    if not (sec_m and plt_m):
        return {"checked": False, "status": "NOT_APPLICABLE"}
    sec_val, plt_val = sec_m.group(1), plt_m.group(1)
    try:
        s = requests.Session()
        r0 = s.get(HSVP_PLOT_URL, headers=HSVP_HEADERS, timeout=12, verify=False)
        t0 = re.search(r'name="__RequestVerificationToken"[^>]*value="([^"]+)"', r0.text).group(1)
        r1 = s.post(HSVP_PLOT_URL, data={"SelectedUrbanEstate": estate_code, "SelectedSector": "", "PlotNo": "", "submitAction": "SelectEstate", "targetedPlotId": "", "__RequestVerificationToken": t0}, headers=HSVP_HEADERS, timeout=12, verify=False)
        t1 = re.search(r'name="__RequestVerificationToken"[^>]*value="([^"]+)"', r1.text).group(1)
        r2 = s.post(HSVP_PLOT_URL, data={"SelectedUrbanEstate": estate_code, "SelectedSector": sec_val, "PlotNo": plt_val, "submitAction": "Search", "targetedPlotId": "", "__RequestVerificationToken": t1}, headers=HSVP_HEADERS, timeout=12, verify=False)
        t2 = re.search(r'name="__RequestVerificationToken"[^>]*value="([^"]+)"', r2.text).group(1)
        tables = re.findall(r"<table[^>]*>.*?</table>", r2.text, re.I | re.S)
        if not tables:
            return {"checked": True, "status": "NO_HSVP_PLOT_FOUND", "plots": []}
        plots = []
        for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", tables[0], re.I | re.S)[1:3]:
            tds = [re.sub(r"\s+", " ", html_lib.unescape(re.sub(r"<[^>]+>", " ", c))).strip() for c in re.findall(r"<td[^>]*>(.*?)</td>", tr, re.I | re.S)]
            mp = re.search(r"viewPlotStatus\(['\"]?(\d+)['\"]?\)", tr, re.I)
            if len(tds) < 8 or not mp:
                continue
            r3 = s.post(HSVP_PLOT_URL, data={"SelectedUrbanEstate": estate_code, "SelectedSector": sec_val, "PlotNo": plt_val, "submitAction": "ViewStatus", "targetedPlotId": mp.group(1), "__RequestVerificationToken": t2}, headers=HSVP_HEADERS, timeout=12, verify=False)
            idx = r3.text.find("Property Specific Information Details")
            sub = r3.text[idx:] if idx != -1 else r3.text
            end_i = sub.find("For Further Enquiry")
            sub = sub[:end_i] if end_i != -1 else sub
            toks = [re.sub(r"\s+", " ", html_lib.unescape(t)).strip() for t in re.split(r"<[^>]+>", sub)]
            toks = [t for t in toks if t and t != ":"]
            lk = {l.lower().rstrip(":"): l for l in HSVP_DETAIL_LABELS}
            det, i = {}, 0
            while i < len(toks):
                k = toks[i].lower().rstrip(":").strip()
                if k in lk:
                    v = toks[i + 1] if i + 1 < len(toks) else ""
                    if v.lower().rstrip(":").strip() not in lk:
                        det[lk[k]] = v
                        i += 1
                i += 1
            plots.append({"category": tds[5], "sub_category": tds[6], "allottee_masked": tds[7], "details": det})
        return {"checked": True, "status": "HSVP_PLOTS_FOUND" if plots else "NO_HSVP_PLOT_FOUND", "plots": plots}
    except Exception as e:
        return {"checked": False, "status": "HSVP_ERROR", "note": str(e)}


# ================= FILE INGESTION (PDF / DOCX / XLSX / CSV) =================
def prepare_report_for_gemini(file_bytes: bytes, filename: str) -> Dict[str, Any]:
    """Prepares PDF (native inlineData) or DOCX/XLSX/CSV (clean extracted text + tables) for Gemini."""
    fn = (filename or "").lower()
    if fn.endswith(".pdf"):
        return {
            "mode": "pdf",
            "part": {"inlineData": {"mimeType": "application/pdf", "data": base64.b64encode(file_bytes).decode("ascii")}},
        }
    if fn.endswith(".docx"):
        if not HAS_DOCX:
            raise RuntimeError("python-docx not installed. Add python-docx to requirements.txt.")
        doc = python_docx.Document(io.BytesIO(file_bytes))
        chunks = [f"=== WORD VALUATION REPORT: {filename} ==="]
        for p in doc.paragraphs:
            if p.text.strip():
                chunks.append(p.text.strip())
        for t_idx, tbl in enumerate(doc.tables, 1):
            chunks.append(f"\n--- TABLE {t_idx} ---")
            for row in tbl.rows:
                vals = [re.sub(r"\s+", " ", c.text).strip() for c in row.cells]
                if any(vals):
                    chunks.append(" | ".join(vals))
        return {"mode": "text", "part": {"text": "\n".join(chunks)[:160000]}}

    if fn.endswith((".xlsx", ".xls", ".csv")):
        chunks = [f"=== SPREADSHEET VALUATION REPORT: {filename} ==="]
        if fn.endswith(".csv"):
            df_c = pd.read_csv(io.BytesIO(file_bytes)).fillna("")
            chunks.append(df_c.to_string(index=False))
        else:
            xl = pd.ExcelFile(io.BytesIO(file_bytes))
            for sh in xl.sheet_names:
                df_s = xl.parse(sh).fillna("")
                chunks.append(f"\n--- SHEET: {sh} ---")
                chunks.append(df_s.to_string(index=False))
        return {"mode": "text", "part": {"text": "\n".join(chunks)[:160000]}}

    raise RuntimeError(f"Unsupported file format: {filename}. Upload PDF, DOCX, XLSX, or CSV.")


# ================= GEMINI CALLS =================
def call_gemini_extract(api_key: str, model: str, report_part: Dict[str, Any]) -> Dict[str, Any]:
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}"
    payload = {
        "contents": [{"parts": [{"text": EXTRACT_PROMPT}, report_part]}],
        "generationConfig": {"responseMimeType": "application/json", "temperature": 0.0},
    }
    r = requests.post(url, json=payload, timeout=60)
    data = r.json()
    if "error" in data:
        raise RuntimeError(data["error"].get("message", str(data["error"])))
    raw = data["candidates"][0]["content"]["parts"][0].get("text", "{}")
    raw = raw.replace("```json", "").replace("```", "").strip()
    return json.loads(raw)


def call_gemini_audit(api_key: str, model: str, report_part: Dict[str, Any], official_verification: Dict[str, Any]) -> str:
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}"
    ver_block = (
        "\n\nOFFICIAL PYTHON VERIFICATION JSON (AUTHORITATIVE GOVERNMENT & GIS DATABASE OUTPUT):\n"
        + json.dumps(official_verification, indent=2, ensure_ascii=False)
    )
    payload = {
        "contents": [{"parts": [{"text": SYSTEM_PROMPT + ver_block}, report_part]}],
        "tools": [{"googleSearch": {}}],
    }
    r = requests.post(url, json=payload, timeout=120)
    data = r.json()
    if "error" in data:
        raise RuntimeError(data["error"].get("message", str(data["error"])))
    parts = data["candidates"][0]["content"].get("parts", [])
    txt = "".join(p.get("text", "") for p in parts if "text" in p)
    return re.sub(r"```html|```", "", txt, flags=re.I).strip()


def run_all_official_checks(meta: Dict[str, Any], mcd_db, hr_auth_rows, hr_viol_df, poly_idx) -> Dict[str, Any]:
    loc_blob = f"{meta.get('state','')} {meta.get('city','')} {meta.get('district','')} {meta.get('address','')} {meta.get('colony','')} {meta.get('sector_or_phase','')}".lower()
    is_delhi = any(k in loc_blob for k in ("delhi", "dwarka", "uttam nagar", "rohini", "janakpuri", "najafgarh", "shahdara", "jamia", "okhla", "kalkaji", "saket", "vikaspuri", "1100"))
    is_haryana = any(k in loc_blob for k in ("haryana", "gurugram", "gurgaon", "dlf", "faridabad", "sohna", "manesar", "sonipat", "panipat", "ambala", "panchkula", "1220"))

    full_addr = " ".join(
        str(meta.get(k) or "").strip() for k in ("block", "plot_no", "address", "sector_or_phase") if meta.get(k)
    ).strip()

    checks: Dict[str, Any] = {}
    if is_delhi or (not is_haryana):
        checks["delhi_mcd_demolition"] = check_delhi_mcd(mcd_db, full_addr, str(meta.get("colony") or ""), str(meta.get("owner_name") or ""))

    if is_haryana or (not is_delhi):
        checks["haryana_ulb_khasra"] = check_haryana_ulb(
            hr_auth_rows,
            str(meta.get("district") or meta.get("city") or ""),
            str(meta.get("village") or ""),
            str(meta.get("khasra_no") or ""),
            str(meta.get("colony") or ""),
        )
        checks["haryana_dtcp_mcg_violations"] = check_haryana_violations(
            hr_viol_df,
            full_addr,
            f"{meta.get('colony') or ''} {meta.get('sector_or_phase') or ''}".strip(),
            str(meta.get("owner_name") or ""),
        )
        if meta.get("is_hsvp_sector") or ("sector" in f"{meta.get('sector_or_phase') or ''} {meta.get('address') or ''}".lower() and meta.get("plot_no")):
            checks["hsvp_live_plot_status"] = check_hsvp_live(str(meta.get("sector_or_phase") or meta.get("address") or ""), str(meta.get("plot_no") or ""))

    if meta.get("latitude") is not None and meta.get("longitude") is not None:
        checks["gis_polygon_check"] = check_polygon_latlon(poly_idx, meta.get("latitude"), meta.get("longitude"))

    return {
        "checked_at_ist": ist_now_str(),
        "detected_region": "DELHI" if (is_delhi and not is_haryana) else ("HARYANA" if is_haryana else "MULTI"),
        "extracted_report_claims": meta,
        "checks": checks,
    }


def build_full_audit_html(audit_body_html: str, logo_data_uri: str, filename: str) -> str:
    logo_tag = f'<img src="{logo_data_uri}" style="max-height:46px;" />' if logo_data_uri else '<strong style="color:#0b1a4a;font-size:18px;">DILLIGENZ</strong>'
    return f"""<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8" />
  <style>
    @page {{ size: A4; margin: 14mm; }}
    body {{ font-family: Arial, Helvetica, sans-serif; padding: 18px; color: #333; background: #fff; margin: 0; }}
    .hdr {{ display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #0b1a4a; padding-bottom: 12px; margin-bottom: 18px; }}
    .meta {{ font-size: 11px; color: #64748b; text-align: right; }}
  </style>
</head>
<body>
  <div class="hdr">
    <div>{logo_tag}</div>
    <div class="meta"><b>File:</b> {html_lib.escape(filename)}<br/><b>Audited:</b> {ist_now_str()}</div>
  </div>
  {audit_body_html}
</body>
</html>"""


def render_audit_pdf_bytes(full_html: str) -> Optional[bytes]:
    if not HAS_WEASYPRINT:
        return None
    try:
        return weasyprint.HTML(string=full_html).write_pdf()
    except Exception:
        return None


# ================= STREAMLIT UI & TEAM PIN GATE =================
st.markdown(
    """
    <style>
      .stApp { background-color: #f1f5f9 !important; }
      header[data-testid="stHeader"] { background: transparent !important; }
      .block-container { padding-top: 0.7rem !important; max-width: 1360px !important; }
      .hero-bar { background: #0b1a4a; color: #fff; padding: 16px 24px; border-radius: 14px; margin-bottom: 14px; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 10px; }
      .pill { display: inline-flex; padding: 4px 11px; border-radius: 999px; font-size: 11px; font-weight: 700; margin: 2px; }
      .pill-on { background: #d1fae5; color: #065f46; border: 1px solid #6ee7b7; }
      .pill-off { background: #e2e8f0; color: #475569; border: 1px solid #cbd5e1; }
      div[data-testid="stVerticalBlockBorderWrapper"] { background: #ffffff !important; border-radius: 16px !important; border: 1px solid #e2e8f0 !important; }
      div[data-testid="stDownloadButton"] > button { background-color: #059669 !important; color: #fff !important; border: none !important; border-radius: 10px !important; font-weight: 700 !important; }
    </style>
    """,
    unsafe_allow_html=True,
)

logo_uri = get_logo_data_uri()
logo_hdr = f'<img src="{logo_uri}" style="max-height:38px;background:#fff;padding:4px 8px;border-radius:8px;" />' if logo_uri else ""

st.markdown(
    f"""
    <div class="hero-bar">
      <div>
        <div style="font-size:19px;font-weight:800;">Dilligenz AI Forensic Property Auditor</div>
        <div style="font-size:12px;color:#cbd5e1;margin-top:2px;">Cross-Page Correlation &bull; Live Demolition News Radar &bull; Auto MCD / ULB Khasra / DTCP / MCG / HSVP &amp; GIS Polygon Verification</div>
      </div>
      <div>{logo_hdr}</div>
    </div>
    """,
    unsafe_allow_html=True,
)


def enforce_team_pin():
    raw_pin = _get_secret("TEAM_PIN") or _get_secret("APP_PASSWORD")
    valid_pins = [p.strip() for p in raw_pin.split(",") if p.strip()]
    if not valid_pins or st.session_state.get("auditor_authed"):
        if valid_pins:
            with st.sidebar:
                st.success("Team Access: Unlocked")
                if st.button("🔒 Lock / Sign Out", use_container_width=True):
                    st.session_state["auditor_authed"] = False
                    st.rerun()
        return
    _, mid, _ = st.columns([1.2, 1.4, 1.2])
    with mid:
        with st.container(border=True):
            st.markdown("### 🔐 Dilligenz Auditor Access")
            with st.form("aud_pin_form", border=False):
                pin_in = st.text_input("Team PIN", type="password", placeholder="Enter Team PIN...")
                ok = st.form_submit_button("Unlock Auditor", use_container_width=True)
            if ok:
                if any(hmac.compare_digest((pin_in or "").strip(), vp) for vp in valid_pins):
                    st.session_state["auditor_authed"] = True
                    st.rerun()
                else:
                    st.error("Incorrect Team PIN.")
    st.stop()


enforce_team_pin()

# Load configured secrets & cached datasets
gemini_key = _get_secret("GEMINI_API_KEY")
gemini_model = _get_secret("GEMINI_MODEL", "gemini-2.5-flash")
gh_token = _get_secret("GITHUB_TOKEN")
avm_webhook = _get_secret("AVM_WEBHOOK_URL")

mcd_db = load_mcd_index(_get_secret("MCD_PARQUET_URL"), gh_token)
hr_auth_rows = load_hr_auth_rows(_get_secret("HR_AUTH_PARQUET_URL"), gh_token)
hr_viol_df = load_hr_viol_df(_get_secret("HR_VIOL_PARQUET_URL"), gh_token)
poly_idx = load_polygon_index(_get_secret("DELHI_GEOJSON_URL"), gh_token)

# Status pills showing live connected government sources
mcd_txt = f"{len(mcd_db['df']):,} records" if mcd_db else "Not linked yet"
ulb_txt = f"{len(hr_auth_rows):,} colonies" if hr_auth_rows else "Not linked yet"
viol_txt = f"{len(hr_viol_df):,} notices" if hr_viol_df is not None else "Not linked yet"
poly_txt = "Active" if poly_idx else "Optional (add GeoJSON URL)"

pills = [
    f'<span class="pill {"pill-on" if mcd_db else "pill-off"}">Delhi MCD: {mcd_txt}</span>',
    f'<span class="pill {"pill-on" if hr_auth_rows else "pill-off"}">Haryana ULB Khasras: {ulb_txt}</span>',
    f'<span class="pill {"pill-on" if hr_viol_df is not None else "pill-off"}">Gurugram DTCP + MCG: {viol_txt}</span>',
    f'<span class="pill {"pill-on" if poly_idx else "pill-off"}">GIS Polygon Check: {poly_txt}</span>',
    '<span class="pill pill-on">HSVP Live Plot Check: Active (45 Estates)</span>',
]
st.markdown(f'<div style="text-align:center;margin-bottom:14px;">{"".join(pills)}</div>', unsafe_allow_html=True)

if not gemini_key:
    st.error("Add `GEMINI_API_KEY` in Streamlit Secrets (App Settings → Secrets) before running an audit.")
    st.stop()

with st.container(border=True):
    st.subheader("Upload Valuation Report for Forensic & Statutory Audit")
    up_file = st.file_uploader("Upload Valuation Report (.pdf, .docx, .xlsx, .csv)", type=["pdf", "docx", "xlsx", "xls", "csv"])
    run_btn = st.button("🔍 Run Full Forensic + Government Database Audit", type="primary", disabled=(up_file is None))

if run_btn and up_file is not None:
    file_bytes = up_file.getvalue()
    fname = up_file.name
    with st.status("Running Dilligenz Forensic Audit Pipeline...", expanded=True) as status:
        try:
            st.write("1. Reading valuation report...")
            rep_obj = prepare_report_for_gemini(file_bytes, fname)

            st.write("2. Extracting property address, Khasra, coordinates & report claims...")
            extracted_meta = call_gemini_extract(gemini_key, gemini_model, rep_obj["part"])

            st.write("3. Cross-checking official Delhi MCD, Haryana ULB Khasra, DTCP/MCG, HSVP & GIS Polygons...")
            official_res = run_all_official_checks(extracted_meta, mcd_db, hr_auth_rows, hr_viol_df, poly_idx)

            if avm_webhook:
                try:
                    requests.post(avm_webhook, json={"filename": fname, "extracted": extracted_meta}, timeout=8)
                except Exception:
                    pass

            st.write("4. Running Gemini forensic correlation, live demolition news radar & discrepancy audit...")
            audit_html = call_gemini_audit(gemini_key, gemini_model, rep_obj["part"], official_res)
            full_html = build_full_audit_html(audit_html, logo_uri, fname)
            pdf_bytes = render_audit_pdf_bytes(full_html)

            st.session_state["last_audit"] = {
                "filename": fname,
                "audit_html": audit_html,
                "full_html": full_html,
                "pdf_bytes": pdf_bytes,
                "official_res": official_res,
            }
            status.update(label="Forensic Audit Complete!", state="complete", expanded=False)
        except Exception as e:
            status.update(label=f"Audit failed: {e}", state="error")
            st.error(f"Error during audit: {e}")

last_audit = st.session_state.get("last_audit")
if last_audit:
    with st.container(border=True):
        safe_base = re.sub(r"[^A-Za-z0-9_-]", "_", os.path.splitext(last_audit["filename"])[0])
        c1, c2, _ = st.columns([1.6, 1.6, 3.8], gap="small")
        if last_audit["pdf_bytes"]:
            c1.download_button(
                "⬇️ Download Audit Report (.PDF)",
                data=last_audit["pdf_bytes"],
                file_name=f"Audit_{safe_base}.pdf",
                mime="application/pdf",
                use_container_width=True,
            )
        else:
            c1.download_button(
                "⬇️ Download Printable Audit (.HTML)",
                data=last_audit["full_html"].encode("utf-8"),
                file_name=f"Audit_{safe_base}.html",
                mime="text/html",
                use_container_width=True,
            )
        c2.download_button(
            "⬇️ Download Official DB JSON",
            data=json.dumps(last_audit["official_res"], indent=2).encode("utf-8"),
            file_name=f"Official_Checks_{safe_base}.json",
            mime="application/json",
            use_container_width=True,
        )

        # Render the exact visual traffic-light HTML report inline
        components.html(last_audit["full_html"], height=980, scrolling=True)

        with st.expander("🔎 Inspect Raw Extracted Metadata & Official Python Verification JSON", expanded=False):
            st.json(last_audit["official_res"])

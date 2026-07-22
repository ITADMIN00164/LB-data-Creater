import io
import math
import re

import pandas as pd
import requests
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font

# ════════════════════════════════════════════════════════════════════════════
# CONFIG SHARED ACROSS BOTH EXAMS
# ════════════════════════════════════════════════════════════════════════════
WEIGHTAGE = 3
GROUP_NAME = "ACADEMICS"

REQUIRED_COLUMNS = {"CLASS", "SCHOOL_NAME", "DISTRICT_NAME", "A", "B", "C", "D"}

OUTPUT_COLUMNS = (
    ["PROGRAM_NAME", "MONTH_DATE", "WEIGHTAGE", "DISTRICT_NAME", "COMMUNITY_NAME", "UDISE", "SCHOOL_NAME"]
    + [f"KEY{i}" for i in range(1, 16)]
    + [f"VALUE{i}" for i in range(1, 16)]
    + ["SCORE", "LABEL", "GROUP_NAME"]
)

SUMMARY_COLS = [
    "CLASS", "PROGRAM_NAME", "Total Schools",
    "Total Appeared", "A (First)", "B (Second)", "C (Third)", "D (Fourth)",
    "Passed (A+B+C)", "Failed (D)", "Pass %",
]

# Each exam keeps its OWN key labels and its own identity — never shared.
EXAMS = {
    "nmmse": {
        "display_name": "NMMSE / JNV",
        "full_name": "National Means-cum-Merit Scholarship Exam / JNV",
        "accent": "#1B3A5C",
        "accent_dark": "#0E1F30",
        "accent_soft": "#E7EEF4",
        "accent_mid": "#C7D6E4",
        "stamp": "NMMSE · JNV",
        "seal_no": "REG. NO. 01",
        "upload_hint": "Drop the raw NMMSE / JNV result file — must contain a 'School Summary' sheet.",
        "key_labels": [
            "कुल दर्ज संख्या", "प्रथम श्रेणी", "द्वितीय श्रेणी",
            "तृतीय श्रेणी", "चतुर्थ श्रेणी", "परीक्षा में उत्तीर्ण विद्यार्थी", "उत्तीर्ण %",
        ],
    },
    "scholarship": {
        "display_name": "Scholarship Exam",
        "full_name": "Scholarship Exam",
        "accent": "#A8432F",
        "accent_dark": "#3A1810",
        "accent_soft": "#F7EAE5",
        "accent_mid": "#E8C9BC",
        "stamp": "SCHOLARSHIP",
        "seal_no": "REG. NO. 02",
        "upload_hint": "Drop the raw Scholarship Exam result file — must contain a 'School Summary' sheet.",
        "key_labels": [
            "परीक्षेत बसलेले विद्यार्थी", "प्रथम श्रेणी", "द्वितीय श्रेणी",
            "तृतीय श्रेणी", "चतुर्थ श्रेणी", "परीक्षेत उत्तीर्ण विद्यार्थी", "उत्तीर्ण (%)",
        ],
    },
}

GOLD = "#B8902E"
PAPER = "#F6F2E9"
PAPER_RAISED = "#FFFDF8"
INK = "#241D14"


# ════════════════════════════════════════════════════════════════════════════
# SHARED HELPERS (identical math/validation for both exams)
# ════════════════════════════════════════════════════════════════════════════

def round_half_up(x):
    return math.floor(x + 0.5)


def validate_date(s):
    """Return True if s matches YYYY-MM-DD and is a real date."""
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", s):
        return False
    try:
        pd.Timestamp(s)
        return True
    except Exception:
        return False


def process(input_file, key_labels, program_name_map, month_date, label_name_map,
            district_name_map, community_name):
    """Core leaderboard builder. Identical logic regardless of exam type —
    only `key_labels` (and the user-supplied program/label text) differ."""
    warnings = []

    raw = pd.read_excel(input_file, sheet_name="School Summary")
    raw.columns = [c.strip() for c in raw.columns]

    missing = REQUIRED_COLUMNS - set(raw.columns)
    if missing:
        raise ValueError(f"Missing required column(s) in input file: {missing}")

    def parse_udise(val):
        try:
            return int(str(val).split("-")[0])
        except (ValueError, TypeError):
            return None

    raw["UDISE"] = raw["SCHOOL_NAME"].apply(parse_udise)
    bad_udise = raw[raw["UDISE"].isna()]
    if not bad_udise.empty:
        names = ", ".join(bad_udise["SCHOOL_NAME"].astype(str).tolist())
        warnings.append(f"{len(bad_udise)} row(s) had unparseable UDISE and were skipped: {names}")
    raw = raw[raw["UDISE"].notna()].copy()
    raw["UDISE"] = raw["UDISE"].astype("int64")

    for col in ["A", "B", "C", "D"]:
        raw[col] = pd.to_numeric(raw[col], errors="coerce")
    bad_scores = raw[raw[["A", "B", "C", "D"]].isna().any(axis=1)]
    if not bad_scores.empty:
        warnings.append(f"{len(bad_scores)} row(s) had non-numeric A/B/C/D and were skipped.")
    raw = raw.dropna(subset=["A", "B", "C", "D"]).copy()

    out_rows = []
    for cls in sorted(raw["CLASS"].unique()):
        sub = raw[raw["CLASS"] == cls].copy()

        sub["VALUE1"] = sub["A"] + sub["B"] + sub["C"] + sub["D"]
        sub["VALUE2"] = sub["A"]
        sub["VALUE3"] = sub["B"]
        sub["VALUE4"] = sub["C"]
        sub["VALUE5"] = sub["D"]
        sub["VALUE6"] = sub["A"] + sub["B"] + sub["C"]

        sub["VALUE7_NUM"] = sub.apply(
            lambda r: round_half_up(r["VALUE6"] / r["VALUE1"] * 100) if r["VALUE1"] > 0 else 0,
            axis=1,
        ).astype(int)

        sub = sub.sort_values(
            by=["VALUE2", "VALUE3", "VALUE4", "VALUE5", "UDISE"],
            ascending=[False, False, False, False, True],
            kind="stable",
        ).reset_index(drop=True)

        n = len(sub)
        scores, seq = [], n
        for _, r in sub.iterrows():
            if r["VALUE6"] == 0 and r["VALUE5"] > 0:
                scores.append(0)
            else:
                scores.append(seq)
                seq -= 1
        sub["SCORE"] = scores

        program_name = program_name_map[cls]
        label_name = label_name_map[cls]

        for _, r in sub.iterrows():
            district_code = r["DISTRICT_NAME"]
            district_name = district_name_map.get(district_code, str(district_code))

            row = {
                "PROGRAM_NAME": program_name,
                "MONTH_DATE": month_date,
                "WEIGHTAGE": WEIGHTAGE,
                "DISTRICT_NAME": district_name,
                "COMMUNITY_NAME": community_name,
                "UDISE": r["UDISE"],
                "SCHOOL_NAME": r["SCHOOL_NAME"],
            }
            for i, lbl in enumerate(key_labels, start=1):
                row[f"KEY{i}"] = lbl
            for i in range(len(key_labels) + 1, 16):
                row[f"KEY{i}"] = ""

            row["VALUE1"] = int(r["VALUE1"])
            row["VALUE2"] = int(r["VALUE2"])
            row["VALUE3"] = int(r["VALUE3"])
            row["VALUE4"] = int(r["VALUE4"])
            row["VALUE5"] = int(r["VALUE5"])
            row["VALUE6"] = int(r["VALUE6"])
            row["VALUE7"] = f"{int(r['VALUE7_NUM'])}%"
            for i in range(8, 16):
                row[f"VALUE{i}"] = ""

            row["SCORE"] = int(r["SCORE"])
            row["LABEL"] = label_name
            row["GROUP_NAME"] = GROUP_NAME
            out_rows.append(row)

    if not out_rows:
        raise ValueError("No valid rows to output. Check your input file.")

    out_df = pd.DataFrame(out_rows, columns=OUTPUT_COLUMNS)

    wb = Workbook()

    # ── Sheet1: main output ──────────────────────────────────────────────
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(OUTPUT_COLUMNS)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for row in out_df.itertuples(index=False):
        ws.append(list(row))
    for i, col in enumerate(OUTPUT_COLUMNS, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = max(12, min(30, len(col) + 4))

    # ── Sheet2: class-wise summary ───────────────────────────────────────
    ws2 = wb.create_sheet(title="Summary")
    ws2.append(SUMMARY_COLS)
    for cell in ws2[1]:
        cell.font = Font(bold=True)

    for cls in sorted(raw["CLASS"].unique()):
        sub = raw[raw["CLASS"] == cls]
        total_schools = int(sub["UDISE"].nunique())
        total = int((sub["A"] + sub["B"] + sub["C"] + sub["D"]).sum())
        a_count = int(sub["A"].sum())
        b_count = int(sub["B"].sum())
        c_count = int(sub["C"].sum())
        d_count = int(sub["D"].sum())
        passed = a_count + b_count + c_count
        failed = d_count
        pass_pct = f"{round_half_up(passed / total * 100) if total > 0 else 0}%"
        ws2.append([
            cls,
            program_name_map.get(cls, str(cls)),
            total_schools,
            total, a_count, b_count, c_count, d_count,
            passed, failed, pass_pct,
        ])

    for i, col in enumerate(SUMMARY_COLS, start=1):
        ws2.column_dimensions[ws2.cell(row=1, column=i).column_letter].width = max(14, len(col) + 4)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue(), len(out_df), warnings


# ════════════════════════════════════════════════════════════════════════════
# PAGE SETUP & GLOBAL STYLE
# ════════════════════════════════════════════════════════════════════════════

st.set_page_config(page_title="Result Ledger · NMMSE & Scholarship", page_icon="📜", layout="centered")

if "active_exam" not in st.session_state:
    st.session_state.active_exam = "nmmse"

st.markdown(
    f"""
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link href="https://fonts.googleapis.com/css2?family=Source+Serif+4:opsz,wght@8..60,500;8..60,600;8..60,700;8..60,800&family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@500;700&display=swap" rel="stylesheet">

    <style>
    #MainMenu, header, footer {{ visibility: hidden; }}
    .block-container {{ padding-top: 1.6rem; max-width: 760px; }}

    html, body, [class*="css"] {{ font-family: 'Inter', sans-serif; color: {INK}; }}

    .stApp {{
        background:
          radial-gradient(circle at 12% 8%, rgba(184,144,46,0.06), transparent 40%),
          {PAPER};
    }}

    /* ── Masthead ───────────────────────────────────────────────────── */
    .ledger-masthead {{ margin-bottom: 22px; }}
    .ledger-title-row {{
        display: flex; align-items: flex-start; justify-content: space-between;
        gap: 28px;
        border-bottom: 3px double {INK};
        padding-bottom: 16px;
    }}
    .ledger-vol {{
        font-family: 'JetBrains Mono', monospace;
        font-size: 0.72rem;
        color: #8a7e68;
        text-align: right;
        letter-spacing: 0.05em;
        white-space: nowrap;
        padding-top: 2px;
    }}
    .ledger-subtitle {{
        font-size: 0.95rem;
        color: #564c3a;
        line-height: 1.5;
    }}

    /* ── Custom tab strip (die-cut divider tabs) ───────────────────── */
    .tabstrip {{ display: flex; gap: 0; margin-bottom: 0; }}
    div[data-testid="column"] {{ padding: 0 2px !important; }}

    .stButton > button {{
        width: 100%;
        border-radius: 10px 10px 0 0 !important;
        border: 1px solid #DCD3BC !important;
        border-bottom: none !important;
        font-family: 'Source Serif 4', serif !important;
        font-weight: 700 !important;
        font-size: 1rem !important;
        padding: 14px 10px !important;
        transition: transform 0.12s ease, box-shadow 0.12s ease;
        box-shadow: none !important;
    }}
    .stButton > button:hover {{
        transform: translateY(-2px);
    }}
    .stButton > button:focus {{
        outline: 2px solid {GOLD} !important;
        outline-offset: 2px;
    }}

    .tab-divider {{
        border-bottom: 1px solid #DCD3BC;
        margin-bottom: 28px;
    }}

    /* ── Panel header: kicker + heading, integrated like the masthead ── */
    .panel-header-row {{
        display: flex;
        align-items: baseline;
        justify-content: space-between;
        margin-top: 6px;
    }}
    .ledger-kicker {{
        font-family: 'JetBrains Mono', monospace;
        font-size: 0.74rem;
        letter-spacing: 0.14em;
        font-weight: 700;
        text-transform: uppercase;
    }}
    .seal-no {{
        font-family: 'JetBrains Mono', monospace;
        font-size: 0.68rem;
        color: #9a8e76;
        letter-spacing: 0.05em;
    }}

    .exam-heading {{
        font-family: 'Source Serif 4', serif;
        font-weight: 700;
        font-size: 1.7rem;
        margin: 4px 0 4px 0;
    }}
    .exam-sub {{
        font-size: 0.9rem;
        color: #6b6052;
        margin-bottom: 18px;
        padding-bottom: 14px;
        border-bottom: 1px solid #DCD3BC;
    }}

    /* ── Custom upload drop zone ─────────────────────────────────── */
    .dropzone-label {{
        font-family: 'JetBrains Mono', monospace;
        font-size: 0.7rem;
        letter-spacing: 0.08em;
        text-transform: uppercase;
        color: #8a7e68;
        margin-bottom: 6px;
    }}
    [data-testid="stFileUploaderDropzone"] {{
        background: {PAPER_RAISED} !important;
        border: 2px dashed #C9BB9C !important;
        border-radius: 10px !important;
        transition: border-color 0.15s ease, background 0.15s ease;
    }}
    [data-testid="stFileUploaderDropzone"]:hover {{
        background: #FFFCF3 !important;
    }}
    [data-testid="stFileUploaderDropzone"] button {{
        border-radius: 6px !important;
        font-weight: 600 !important;
    }}

    /* ── Section dividers inside forms ─────────────────────────────── */
    .section-tag {{
        font-family: 'JetBrains Mono', monospace;
        font-size: 0.68rem;
        letter-spacing: 0.1em;
        text-transform: uppercase;
        color: {GOLD};
        font-weight: 700;
        margin: 26px 0 2px 0;
        display: flex;
        align-items: center;
        gap: 8px;
    }}
    .section-tag::after {{
        content: "";
        flex: 1;
        height: 1px;
        background: #DCD3BC;
    }}
    .class-card-tag {{
        font-family: 'JetBrains Mono', monospace;
        font-size: 0.74rem;
        letter-spacing: 0.05em;
        color: #FFFFFF;
        background: var(--card-accent, #888);
        display: inline-block;
        padding: 3px 10px;
        border-radius: 4px 4px 0 0;
        margin: 18px 0 0 2px;
        font-weight: 700;
    }}
    .class-card-body {{
        border: 1px solid #DCD3BC;
        border-top: 3px solid var(--card-accent, #888);
        border-radius: 0 6px 6px 6px;
        padding: 14px 16px 4px 16px;
        background: {PAPER_RAISED};
        margin-bottom: 4px;
    }}

    /* ── Inputs ──────────────────────────────────────────────────── */
    .stTextInput input {{
        border-radius: 6px !important;
        border: 1px solid #D3C8AC !important;
        background: #FFFFFF !important;
    }}
    .stTextInput input:focus {{
        border-color: var(--focus-accent, {GOLD}) !important;
        box-shadow: 0 0 0 1px var(--focus-accent, {GOLD}) !important;
    }}
    .stTextInput label, .stCaption {{
        font-size: 0.84rem !important;
    }}

    /* ── Custom annotation boxes replacing st.success/warning/error ── */
    .annot {{
        border-radius: 6px;
        padding: 12px 16px;
        font-size: 0.88rem;
        margin: 10px 0;
        border-left: 4px solid;
        line-height: 1.5;
    }}
    .annot-ok {{ background: #EEF4ED; border-color: #4C7A52; color: #2C4A30; }}
    .annot-warn {{ background: #FBF1DE; border-color: {GOLD}; color: #5C4A1E; }}
    .annot-err {{ background: #FBEAE7; border-color: #A8432F; color: #6B2A1C; }}
    .annot-info {{ background: #EFEBE0; border-color: #9a8e68; color: #4d4332; }}
    .annot b {{ font-family: 'JetBrains Mono', monospace; letter-spacing: 0.03em; }}

    /* ── Primary generate button ─────────────────────────────────── */
    div[data-testid="stFormSubmitButton"] button {{
        background: var(--cta-accent, {INK}) !important;
        color: #FFFFFF !important;
        border: none !important;
        border-radius: 8px !important;
        padding: 12px 0 !important;
        font-size: 1rem !important;
        font-weight: 700 !important;
        font-family: 'Inter', sans-serif !important;
        letter-spacing: 0.01em;
        margin-top: 18px;
    }}
    div[data-testid="stFormSubmitButton"] button:hover {{
        filter: brightness(1.12);
    }}

    .stDownloadButton button {{
        background: {GOLD} !important;
        color: #FFFFFF !important;
        border: none !important;
        border-radius: 8px !important;
        font-weight: 700 !important;
        padding: 12px 22px !important;
    }}
    .stDownloadButton button:hover {{ filter: brightness(1.1); }}

    [data-testid="stForm"] {{
        border: 1px solid #DCD3BC;
        border-radius: 10px;
        padding: 22px 24px 12px 24px;
        background: {PAPER_RAISED};
    }}

    .ledger-footer {{
        text-align: center;
        font-family: 'JetBrains Mono', monospace;
        font-size: 0.68rem;
        color: #9a8e76;
        letter-spacing: 0.08em;
        margin-top: 40px;
        padding-top: 16px;
        border-top: 1px solid #DCD3BC;
    }}
    </style>

    <div class="ledger-masthead">
        <div class="ledger-title-row">
            <p class="ledger-subtitle" style="margin:0;">Turn raw school-summary exports into ranked, formatted leaderboards. Each exam keeps its own register below — nothing is shared between them.</p>
            <div class="ledger-vol">VOL. 2026<br/>TWO REGISTERS</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)


# ════════════════════════════════════════════════════════════════════════════
# CUSTOM TAB STRIP — real buttons + session_state, styled as ledger dividers
# ════════════════════════════════════════════════════════════════════════════

tab_cols = st.columns(2)
for col, key in zip(tab_cols, EXAMS.keys()):
    exam = EXAMS[key]
    is_active = st.session_state.active_exam == key
    with col:
        if st.button(
            f"{'📘' if key == 'nmmse' else '📗'}  {exam['display_name']}",
            key=f"tabbtn_{key}",
            use_container_width=True,
        ):
            st.session_state.active_exam = key
            st.rerun()

# Inline style override per-tab-button based on active state (id-targeted via key order)
active_idx = 0 if st.session_state.active_exam == "nmmse" else 1
active_color = EXAMS[st.session_state.active_exam]["accent"]
inactive_color = "#FFFFFF"
st.markdown(
    f"""
    <style>
    div[data-testid="stHorizontalBlock"] > div:nth-child({active_idx + 1}) .stButton button {{
        background: {active_color} !important;
        color: #FFFFFF !important;
        border-color: {active_color} !important;
    }}
    div[data-testid="stHorizontalBlock"] > div:nth-child({2 - active_idx}) .stButton button {{
        background: #EFEAD9 !important;
        color: #8a7e68 !important;
    }}
    </style>
    <div class="tab-divider"></div>
    """,
    unsafe_allow_html=True,
)


# ════════════════════════════════════════════════════════════════════════════
# GOOGLE SHEETS CONFIG LOADER
# ════════════════════════════════════════════════════════════════════════════
#
# ONE tab in the Sheet holds ALL config data. Row 1 = headers. Layout:
#
#   Col A (0) : Date
#   Col B (1) : Community
#   Col C (2) : District
#   Col D (3) : NMMSE/JNV Program_Name
#   Col E (4) : NMMSE/JNV Label_Name
#   Col F (5) : Scholarship Class 1 Program_Name
#   Col G (6) : Scholarship Class 1 Label_Name
#   Col H (7) : Scholarship Class 2 Program_Name
#   Col I (8) : Scholarship Class 2 Label_Name  ← read by position, not name
#                                                  (header may be a duplicate)
#
# Columns are read BY POSITION (0-indexed) — so even if two columns share
# the same header name the correct data is always picked up.
# To add a new district/exam: just add a row in the Sheet. No code changes.
# ════════════════════════════════════════════════════════════════════════════

GOOGLE_SHEET_ID = "1ZzGFc-6YcbbJ1X4TPkDpPjMiZCK1G3UDEF0yPaNv8-4"
SHEET_TAB_NAME  = "Sheet1"   # update if your tab is named differently

# Column positions (0-indexed) — change only if you reorder columns in the Sheet
COL_IDX = {
    "date":       0,   # A
    "community":  1,   # B
    "district":   2,   # C
    "nmmse_prog": 3,   # D
    "nmmse_lbl":  4,   # E
    "sch1_prog":  5,   # F
    "sch1_lbl":   6,   # G
    "sch2_prog":  7,   # H
    "sch2_lbl":   8,   # I  ← position-based to avoid duplicate-header issues
}


def _gsheet_csv_url(sheet_id: str, tab_name: str) -> str:
    from urllib.parse import quote
    return (
        f"https://docs.google.com/spreadsheets/d/{sheet_id}"
        f"/gviz/tq?tqx=out:csv&sheet={quote(tab_name)}"
    )


def _clean_series(s: pd.Series) -> list[str]:
    """Non-blank stripped strings from a Series."""
    return [
        str(v).strip()
        for v in s
        if pd.notna(v) and str(v).strip() not in ("", "nan", "NaN")
    ]


def _clean_pairs(prog: pd.Series, lbl: pd.Series) -> list[tuple[str, str]]:
    """(program_name, label) pairs; skips blank program rows; mirrors label if blank."""
    pairs = []
    for p, l in zip(prog, lbl):
        p_s = str(p).strip() if pd.notna(p) else ""
        l_s = str(l).strip() if pd.notna(l) else ""
        if p_s and p_s not in ("nan", "NaN"):
            pairs.append((p_s, l_s if (l_s and l_s not in ("nan", "NaN")) else p_s))
    return pairs


@st.cache_data(ttl=300, show_spinner=False)
def load_config_from_sheets(sheet_id: str, tab_name: str, col_idx: dict) -> dict:
    cfg = {"_errors": [], "_col_headers": []}

    try:
        url = _gsheet_csv_url(sheet_id, tab_name)
        resp = requests.get(url, timeout=10)
        resp.raise_for_status()
        # header=0: row 1 becomes column names; we access data by integer position
        df = pd.read_csv(io.StringIO(resp.text), header=0, dtype=str)
        cfg["_col_headers"] = list(df.columns)
    except Exception as e:
        cfg["_errors"].append(f"Could not fetch sheet: {e}")
        for k in ("dates", "communities", "districts",
                  "nmmse_programs", "scholar_class1", "scholar_class2"):
            cfg[k] = []
        return cfg

    def _col(key):
        idx = col_idx[key]
        if idx < len(df.columns):
            return df.iloc[:, idx]
        cfg["_errors"].append(
            f"Column index {idx} ({key}) does not exist — sheet has only {len(df.columns)} columns."
        )
        return pd.Series(dtype=str)

    cfg["dates"]          = _clean_series(_col("date"))
    cfg["communities"]    = _clean_series(_col("community"))
    cfg["districts"]      = _clean_series(_col("district"))
    cfg["nmmse_programs"] = _clean_pairs(_col("nmmse_prog"), _col("nmmse_lbl"))
    cfg["scholar_class1"] = _clean_pairs(_col("sch1_prog"),  _col("sch1_lbl"))
    cfg["scholar_class2"] = _clean_pairs(_col("sch2_prog"),  _col("sch2_lbl"))

    return cfg


# ── Load config at startup ────────────────────────────────────────────────
_raw_cfg = load_config_from_sheets(GOOGLE_SHEET_ID, SHEET_TAB_NAME, COL_IDX)

DATE_OPTIONS      = _raw_cfg["dates"]
COMMUNITY_OPTIONS = _raw_cfg["communities"]
DISTRICT_OPTIONS  = _raw_cfg["districts"]
NMMSE_PROGRAMS    = _raw_cfg["nmmse_programs"]
SCHOLAR_CLASS1    = _raw_cfg["scholar_class1"]
SCHOLAR_CLASS2    = _raw_cfg["scholar_class2"]

# ── Sidebar ───────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### 📋 Config · Google Sheets")

    _cfg_errors  = _raw_cfg.get("_errors", [])
    _cfg_headers = _raw_cfg.get("_col_headers", [])

    if _cfg_errors:
        st.error(
            "**Sheet load issues:**\n\n"
            + "\n".join(f"- {e}" for e in _cfg_errors)
        )
    else:
        st.success(
            f"✓ Sheet loaded\n\n"
            f"**{len(DATE_OPTIONS)}** dates · "
            f"**{len(COMMUNITY_OPTIONS)}** communities · "
            f"**{len(DISTRICT_OPTIONS)}** districts\n\n"
            f"**{len(NMMSE_PROGRAMS)}** NMMSE/JNV · "
            f"**{len(SCHOLAR_CLASS1)}** Scholar Cls 1 · "
            f"**{len(SCHOLAR_CLASS2)}** Scholar Cls 2"
        )

    st.caption(f"Tab: `{SHEET_TAB_NAME}` · Auto-refreshes every 5 min")

    if st.button("🔄 Refresh from Sheets now"):
        st.cache_data.clear()
        st.rerun()

    with st.expander("📝 Column headers detected"):
        if _cfg_headers:
            for i, h in enumerate(_cfg_headers):
                st.caption(f"Col {i} → `{h}`")
        else:
            st.caption("None — sheet may not have loaded yet.")


# ════════════════════════════════════════════════════════════════════════════
# EXAM PANEL RENDERER — fully isolated state per exam via key prefix
# ════════════════════════════════════════════════════════════════════════════

def _class_options(exam_key: str, cls_index: int) -> list[tuple[str, str]] | None:
    """
    Return (program_name, label) pairs for the given exam and 1-indexed class position.
    NMMSE/JNV: all programs in one flat list (no per-class split).
    Scholarship: class 1 → SCHOLAR_CLASS1, class 2 → SCHOLAR_CLASS2.
    Returns None to trigger text-input fallback for unexpected classes.
    """
    if exam_key == "scholarship":
        if cls_index == 1:
            return SCHOLAR_CLASS1
        elif cls_index == 2:
            return SCHOLAR_CLASS2
        return None
    else:  # nmmse
        if cls_index <= 2:
            return NMMSE_PROGRAMS
        return None


def render_exam_panel(exam_key, exam):
    accent = exam["accent"]
    accent_dark = exam["accent_dark"]
    is_scholarship = exam_key == "scholarship"

    st.markdown(
        f"""
        <div class="panel-header-row">
            <span class="ledger-kicker" style="color:{accent};">{exam['stamp']}</span>
            <span class="seal-no">{exam['seal_no']}</span>
        </div>
        <div class="exam-heading" style="color:{accent_dark};">Leaderboard Data</div>
        <div class="exam-sub">Leaderboard builder — upload, fill in the register, generate.</div>
        <div class="dropzone-label">Step 1 — Source file</div>
        """,
        unsafe_allow_html=True,
    )

    uploaded_file = st.file_uploader(
        exam["upload_hint"],
        type=["xlsx"],
        key=f"{exam_key}_uploader",
        label_visibility="collapsed",
    )

    if uploaded_file is None:
        st.markdown(
            f"""<div class="annot annot-info"><b>WAITING ·</b> upload a file above to begin. Classes and districts inside it will be detected automatically.</div>""",
            unsafe_allow_html=True,
        )
        return

    try:
        peek = pd.read_excel(uploaded_file, sheet_name="School Summary")
        peek.columns = [c.strip() for c in peek.columns]
    except Exception as e:
        st.markdown(f"""<div class="annot annot-err"><b>ERROR ·</b> could not read the uploaded file: {e}</div>""", unsafe_allow_html=True)
        return

    missing_peek = REQUIRED_COLUMNS - set(peek.columns)
    if missing_peek:
        st.markdown(
            f"""<div class="annot annot-err"><b>MISSING COLUMNS ·</b> {missing_peek}</div>""",
            unsafe_allow_html=True,
        )
        return

    classes = sorted(peek["CLASS"].unique())
    district_codes = sorted(peek["DISTRICT_NAME"].unique())

    st.markdown(
        f"""<div class="annot annot-ok"><b>FILE LOADED ·</b> classes detected: {', '.join(str(c) for c in classes)}</div>""",
        unsafe_allow_html=True,
    )

    st.markdown(
        f'<style>:root {{ --focus-accent: {accent}; --cta-accent: {accent_dark}; }}</style>',
        unsafe_allow_html=True,
    )

    with st.form(f"{exam_key}_form"):
        st.markdown('<div class="section-tag">General details</div>', unsafe_allow_html=True)
        col1, col2 = st.columns(2)
        with col1:
            month_date_input = st.selectbox(
                "MONTH_DATE",
                options=DATE_OPTIONS,
                key=f"{exam_key}_month_date",
            )
        with col2:
            community_name_input = st.selectbox(
                "COMMUNITY_NAME",
                options=COMMUNITY_OPTIONS,
                key=f"{exam_key}_community_name",
            )

        st.markdown('<div class="section-tag">Per-class details</div>', unsafe_allow_html=True)
        program_name_map = {}
        label_name_map = {}

        for cls_idx, cls in enumerate(classes, start=1):
            st.markdown(
                f'<div class="class-card-tag" style="--card-accent:{accent};">CLASS {cls}</div>'
                f'<div class="class-card-body">',
                unsafe_allow_html=True,
            )
            c1, c2 = st.columns(2)
            class_opts = _class_options(exam_key, cls_idx)

            if class_opts is not None and len(class_opts) > 0:
                combined_options = [f"{pn} | {lbl}" for pn, lbl in class_opts]
                with c1:
                    selected_combined = st.selectbox(
                        "PROGRAM_NAME | LABEL",
                        options=combined_options,
                        key=f"{exam_key}_program_label_{cls}",
                    )
                with c2:
                    st.markdown(
                        "<div style='padding-top:28px; font-size:0.82rem; color:#6b6052;'>"
                        "Label auto-filled from selection ↑"
                        "</div>",
                        unsafe_allow_html=True,
                    )
                sel_idx = combined_options.index(selected_combined)
                program_name_map[cls] = class_opts[sel_idx][0]
                label_name_map[cls]   = class_opts[sel_idx][1]
            elif class_opts is not None and len(class_opts) == 0:
                # Sheet loaded but this column returned no data
                st.warning(
                    "⚠️ No options loaded from Google Sheets for this class. "
                    "Check the sidebar for column errors, then click Refresh.",
                    icon=None,
                )
                with c1:
                    program_name_map[cls] = st.text_input(
                        "PROGRAM_NAME (manual)", key=f"{exam_key}_program_{cls}"
                    )
                with c2:
                    label_name_map[cls] = st.text_input(
                        "LABEL (manual)", key=f"{exam_key}_label_{cls}"
                    )
            else:
                # Unexpected class: fall back to text inputs
                with c1:
                    program_name_map[cls] = st.text_input(
                        "PROGRAM_NAME", key=f"{exam_key}_program_{cls}"
                    )
                with c2:
                    label_name_map[cls] = st.text_input(
                        "LABEL", key=f"{exam_key}_label_{cls}"
                    )

            st.markdown('</div>', unsafe_allow_html=True)

        st.markdown('<div class="section-tag">District name mapping</div>', unsafe_allow_html=True)
        district_name_map = {}

        st.caption("Select the display name for each district code detected in your file.")
        for code in district_codes:
            default_idx = 0
            str_code = str(code)
            if str_code in DISTRICT_OPTIONS:
                default_idx = DISTRICT_OPTIONS.index(str_code)
            district_name_map[code] = st.selectbox(
                f"District name for code '{code}'",
                options=DISTRICT_OPTIONS,
                index=default_idx,
                key=f"{exam_key}_district_{code}",
            )

        st.markdown('<div class="section-tag">Output</div>', unsafe_allow_html=True)
        output_filename_input = st.text_input(
            "Output file name (without .xlsx)",
            placeholder=f"{exam_key}_output",
            key=f"{exam_key}_output_name",
        )

        submitted = st.form_submit_button(f"Generate {exam['display_name']} Leaderboard")

    if submitted:
        errors = []

        if not month_date_input:
            errors.append("MONTH_DATE cannot be empty.")
        if not community_name_input:
            errors.append("COMMUNITY_NAME cannot be empty.")

        # Validate text-input fallback fields only
        for cls in classes:
            pn = program_name_map.get(cls, "")
            lb = label_name_map.get(cls, "")
            if isinstance(pn, str) and not pn.strip():
                errors.append(f"PROGRAM_NAME for Class {cls} cannot be empty.")
            if isinstance(lb, str) and not lb.strip():
                errors.append(f"LABEL for Class {cls} cannot be empty.")

        if not output_filename_input.strip():
            errors.append("Output file name cannot be empty.")

        if errors:
            for e in errors:
                st.markdown(f"""<div class="annot annot-err"><b>FIX ·</b> {e}</div>""", unsafe_allow_html=True)
            return

        resolved_district_map = dict(district_name_map)
        month_date_val = month_date_input
        community_name_val = community_name_input

        try:
            uploaded_file.seek(0)
            wb_bytes, row_count, proc_warnings = process(
                uploaded_file,
                exam["key_labels"],
                program_name_map,
                month_date_val,
                label_name_map,
                resolved_district_map,
                community_name_val,
            )
        except Exception as e:
            st.markdown(f"""<div class="annot annot-err"><b>PROCESSING FAILED ·</b> {e}</div>""", unsafe_allow_html=True)
            return

        for w in proc_warnings:
            st.markdown(f"""<div class="annot annot-warn"><b>SKIPPED ·</b> {w}</div>""", unsafe_allow_html=True)

        st.markdown(
            f"""<div class="annot annot-ok"><b>DONE ·</b> saved {row_count} row(s) to Sheet1, with a class-wise summary on Sheet2.</div>""",
            unsafe_allow_html=True,
        )

        output_filename = output_filename_input.strip() + ".xlsx"
        st.download_button(
            label=f"⬇  Download {exam['display_name']} output",
            data=wb_bytes,
            file_name=output_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"{exam_key}_download",
        )


render_exam_panel(st.session_state.active_exam, EXAMS[st.session_state.active_exam])

st.markdown(
    '<div class="ledger-footer">RESULT LEDGER · TWO EXAMS, TWO REGISTERS, ONE TOOL</div>',
    unsafe_allow_html=True,
)

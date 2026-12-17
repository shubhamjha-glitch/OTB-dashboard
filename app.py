import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO
from pathlib import Path
from datetime import datetime, date
import tempfile
import os
import re
import sys
import platform


# ============================================================
# RUNTIME MODE: WINDOWS DESKTOP vs STREAMLIT CLOUD
# ============================================================
IS_WINDOWS = sys.platform.startswith("win")
HAS_PYWIN32 = False
if IS_WINDOWS:
    try:
        import win32com.client as win32
        HAS_PYWIN32 = True
    except Exception:
        HAS_PYWIN32 = False

DESKTOP_LIVE_PIVOT_AVAILABLE = IS_WINDOWS and HAS_PYWIN32

# ============================================================
# PAGE CONFIG
# ============================================================
st.set_page_config(
    page_title="BUY PLAN – OTB",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.title("📊 BUY PLAN – OTB")
st.caption(f"As On {datetime.now().strftime('%d-%b-%Y')}")
if DESKTOP_LIVE_PIVOT_AVAILABLE:
    st.caption("🖥️ Windows Desktop mode: Excel Live Pivot is available.")
elif IS_WINDOWS:
    st.caption("🖥️ Windows detected, but pywin32 is not installed. Normal Excel downloads remain available.")
else:
    st.caption("☁️ Cloud/Linux mode: normal OTB Excel downloads are available; Live Pivot is desktop-only.")

# ============================================================
# STARTING MONTH CONTROL
# ============================================================
MONTH_OPTIONS = pd.date_range("2026-12-01", "2028-12-01", freq="MS").to_pydatetime().tolist()
MONTH_LABELS = [d.strftime("%B %Y") for d in MONTH_OPTIONS]
selected_month_label = st.sidebar.selectbox(
    "Starting Month Change Option",
    MONTH_LABELS,
    index=0,
    help="Select the first month of the OTB window. The app will use this month and the next two months for the 3-month BP view.",
)
START_MONTH = pd.Timestamp(MONTH_OPTIONS[MONTH_LABELS.index(selected_month_label)]).normalize()
MONTH_DATES = [START_MONTH + pd.DateOffset(months=i) for i in range(3)]
MONTH_SHORT = START_MONTH.strftime("%b").upper()
MONTH_YEAR = START_MONTH.strftime("%b-%y").upper()
MONTH_BP_FIELD = f"BP_{MONTH_YEAR}"
MONTH_BP_FIELDS = [f"BP_{d.strftime('%b-%y').upper()}" for d in MONTH_DATES]
MONTH_CODE = "".join(d.strftime("%b")[0].upper() for d in MONTH_DATES)
THREE_MONTH_BP_FIELD = f"BP_{MONTH_CODE}"
GRC_FIELD = f"GRC_{MONTH_SHORT}"
PPO_FIELD = f"PPO_{MONTH_SHORT}"
FR_FIELD = f"FR_{MONTH_SHORT}%"
VI_FIELD = f"VI_{MONTH_SHORT}%"
REQ_FIELD = f"REQ_{MONTH_SHORT}"
OTB_FIELD = f"OTB_{MONTH_SHORT}"
PO_FR_FIELD = f"PO_FR%_{MONTH_SHORT}"
THREE_MONTH_OTB_FIELD = f"OTB_{MONTH_CODE}"
THREE_MONTH_PO_FR_FIELD = f"PO_FR% {MONTH_CODE}"

st.info(
    f"Selected OTB starting month: **{START_MONTH.strftime('%B %Y')}** | "
    f"3-month BP field expected: **{THREE_MONTH_BP_FIELD}** "
    f"({', '.join(d.strftime('%b %Y') for d in MONTH_DATES)})."
)

# ============================================================
# CONSTANTS
# ============================================================
HIERARCHY = ["DIVISION", "SECTION", "DEPARTMENT", "ART_NM", "ATTRIBUTE"]
ARTICLE_HIERARCHY = ["DIVISION", "SECTION", "DEPARTMENT", "ART_NM"]

REGULAR_DATA_FIELDS = [
    "DIVISION", "SECTION", "DEPARTMENT", "ART_NM", "ATTRIBUTE",
    "ART_STATUS", "PREFERENCE", *MONTH_BP_FIELDS, THREE_MONTH_BP_FIELD,
    "BP_WINTER", GRC_FIELD, PPO_FIELD, "PPO_ALL", "TNA_Q", "CRRT_PO",
]
WINTER_DATA_FIELDS = [
    "DIVISION", "SECTION", "DEPARTMENT", "ART_NM", "ATTRIBUTE",
    "PREFERENCE", "ART_STATUS", MONTH_BP_FIELD, "BP_WINTER", GRC_FIELD,
    PPO_FIELD, "PPO_ALL", "TNA_Q", "CRRT_PO",
]
REGULAR_OUTPUT = REGULAR_DATA_FIELDS + [
    FR_FIELD, VI_FIELD, REQ_FIELD, OTB_FIELD, PO_FR_FIELD,
    THREE_MONTH_OTB_FIELD, THREE_MONTH_PO_FR_FIELD,
]
WINTER_OUTPUT = WINTER_DATA_FIELDS + [
    FR_FIELD, VI_FIELD, REQ_FIELD, OTB_FIELD, PO_FR_FIELD,
    "OTB_WINTER", "PO_FR% WINTER",
]
# Excel calculated-field references containing a hyphen are quoted as field names.
_bp_ref = f"'{MONTH_BP_FIELD}'"
REGULAR_CALCULATED_FIELDS = {
    FR_FIELD: f"=MIN(IFERROR({GRC_FIELD}/{_bp_ref},0),1)",
    VI_FIELD: f"=MIN(IFERROR(({GRC_FIELD}+TNA_Q)/{_bp_ref},0),1)",
    REQ_FIELD: f"=IFERROR({_bp_ref}-({GRC_FIELD}+TNA_Q),0)",
    OTB_FIELD: f"=IFERROR({_bp_ref}-({GRC_FIELD}+{PPO_FIELD}),0)",
    PO_FR_FIELD: f"=MIN(IFERROR(({GRC_FIELD}+{PPO_FIELD})/{_bp_ref},0),1)",
    THREE_MONTH_OTB_FIELD: f"=IFERROR({THREE_MONTH_BP_FIELD}-({GRC_FIELD}+PPO_ALL+CRRT_PO),0)",
    THREE_MONTH_PO_FR_FIELD: f"=MIN(IFERROR(({GRC_FIELD}+PPO_ALL+CRRT_PO)/{THREE_MONTH_BP_FIELD},0),1)",
}
WINTER_CALCULATED_FIELDS = {
    FR_FIELD: f"=MIN(IFERROR({GRC_FIELD}/{_bp_ref},0),1)",
    VI_FIELD: f"=MIN(IFERROR(({GRC_FIELD}+TNA_Q)/{_bp_ref},0),1)",
    REQ_FIELD: f"=IFERROR({_bp_ref}-({GRC_FIELD}+TNA_Q),0)",
    OTB_FIELD: f"=IFERROR({_bp_ref}-({GRC_FIELD}+{PPO_FIELD}),0)",
    PO_FR_FIELD: f"=MIN(IFERROR(({GRC_FIELD}+{PPO_FIELD})/{_bp_ref},0),1)",
    "OTB_WINTER": f"=IFERROR(BP_WINTER-({GRC_FIELD}+PPO_ALL+CRRT_PO),0)",
    "PO_FR% WINTER": f"=MIN(IFERROR(({GRC_FIELD}+PPO_ALL+CRRT_PO)/BP_WINTER,0),1)",
}
NUMERIC_BASE = [
    *MONTH_BP_FIELDS, THREE_MONTH_BP_FIELD, "BP_WINTER", GRC_FIELD, PPO_FIELD,
    "PPO_ALL", "TNA_Q", "CRRT_PO",
]
PERCENT_COLS = [FR_FIELD, VI_FIELD, PO_FR_FIELD, THREE_MONTH_PO_FR_FIELD, "PO_FR% WINTER"]

# ============================================================
# HELPERS
# ============================================================
def clean_columns(df):
    df = df.copy()
    df.columns = [re.sub(r"\s+", " ", str(c).strip()).upper() for c in df.columns]
    return df


def clean_text(x):
    if pd.isna(x):
        return ""
    return str(x).strip()


def numeric_series(s):
    return pd.to_numeric(
        s.astype(str).str.replace(",", "", regex=False).str.replace("%", "", regex=False),
        errors="coerce",
    ).fillna(0)


def numeric(df, cols):
    df = df.copy()
    for c in cols:
        if c in df.columns:
            df[c] = numeric_series(df[c])
    return df


def read_excel_file(uploaded_file, sheet_name=0, header=0):
    name = uploaded_file.name.lower()
    data = uploaded_file.getvalue()
    engine = "pyxlsb" if name.endswith(".xlsb") else None
    return pd.read_excel(BytesIO(data), sheet_name=sheet_name, header=header, engine=engine)


def find_sheet(uploaded_file, candidates):
    name = uploaded_file.name.lower()
    data = uploaded_file.getvalue()
    engine = "pyxlsb" if name.endswith(".xlsb") else None
    try:
        xls = pd.ExcelFile(BytesIO(data), engine=engine)
        names = xls.sheet_names
        upper = {str(x).strip().upper(): x for x in names}
        for candidate in candidates:
            if candidate.upper() in upper:
                return upper[candidate.upper()]
        return names[0] if names else 0
    except Exception:
        return 0


def normalize_base_data(df):
    df = clean_columns(df)
    # Some GM workbooks have the real headers in the first data row.
    if len(df):
        first = df.iloc[0].astype(str).str.strip().str.upper().tolist()
        if "DIVISION" in first and ("ART_NM" in first or "ART NM" in first or "ARTICLE NAME" in first):
            df.columns = first
            df = df.iloc[1:].reset_index(drop=True)
    df = df.dropna(axis=1, how="all").dropna(axis=0, how="all")
    return clean_columns(df)


def detect_col(df, aliases):
    normalized = {re.sub(r"[^A-Z0-9]", "", str(c).upper()): c for c in df.columns}
    for alias in aliases:
        key = re.sub(r"[^A-Z0-9]", "", alias.upper())
        if key in normalized:
            return normalized[key]
    for c in df.columns:
        cc = re.sub(r"[^A-Z0-9]", "", str(c).upper())
        for alias in aliases:
            aa = re.sub(r"[^A-Z0-9]", "", alias.upper())
            if aa and (aa in cc or cc in aa):
                return c
    return None


def ensure_base_columns(df, columns):
    df = df.copy()
    for c in columns:
        if c not in df.columns:
            df[c] = 0
    return df

# ============================================================
# BASE BUY PLAN
# ============================================================
def prepare_regular(df):
    df = normalize_base_data(df)
    missing_months = [c for c in MONTH_BP_FIELDS if c not in df.columns]
    if missing_months:
        raise ValueError("Regular Buy Plan is missing monthly BP columns: " + ", ".join(missing_months))
    df = ensure_base_columns(df, HIERARCHY + ["PREFERENCE", "ART_STATUS"] + NUMERIC_BASE)
    df = numeric(df, NUMERIC_BASE)
    for c in HIERARCHY + ["PREFERENCE", "ART_STATUS"]:
        df[c] = df[c].map(clean_text)
    return df


def prepare_winter(df):
    df = normalize_base_data(df)
    df = ensure_base_columns(df, HIERARCHY + ["PREFERENCE", "ART_STATUS"] + NUMERIC_BASE)
    df = numeric(df, NUMERIC_BASE)
    for c in HIERARCHY + ["PREFERENCE", "ART_STATUS"]:
        df[c] = df[c].map(clean_text)
    return df

# ============================================================
# EXACT USER FORMULAS
# ============================================================
def calculate_regular(df):
    df = df.copy()
    required = [MONTH_BP_FIELD, THREE_MONTH_BP_FIELD, GRC_FIELD, PPO_FIELD,
                "PPO_ALL", "TNA_Q", "CRRT_PO"]
    for c in required:
        if c not in df.columns:
            df[c] = 0
        df[c] = numeric_series(df[c])
    bp = df[MONTH_BP_FIELD]
    bp_3m = df[THREE_MONTH_BP_FIELD]
    grc = df[GRC_FIELD]
    tna = df["TNA_Q"]
    ppo = df[PPO_FIELD]
    ppo_all = df["PPO_ALL"]
    crrt = df["CRRT_PO"]
    df[VI_FIELD] = np.minimum(np.where(bp != 0, (grc + tna) / bp, 0), 1)
    df[REQ_FIELD] = (bp - (grc + tna)).replace([np.inf, -np.inf], 0).fillna(0)
    df[OTB_FIELD] = (bp - (grc + ppo)).replace([np.inf, -np.inf], 0).fillna(0)
    df[PO_FR_FIELD] = np.minimum(np.where(bp != 0, (grc + ppo) / bp, 0), 1)
    df[THREE_MONTH_OTB_FIELD] = (bp_3m - (grc + ppo_all + crrt)).replace([np.inf, -np.inf], 0).fillna(0)
    df[THREE_MONTH_PO_FR_FIELD] = np.minimum(
        np.where(bp_3m != 0, (grc + ppo_all + crrt) / bp_3m, 0), 1
    )
    df[FR_FIELD] = np.minimum(np.where(bp != 0, grc / bp, 0), 1)
    return df


def calculate_winter(df):
    df = df.copy()
    required = [MONTH_BP_FIELD, "BP_WINTER", GRC_FIELD, PPO_FIELD,
                "PPO_ALL", "TNA_Q", "CRRT_PO"]
    for c in required:
        if c not in df.columns:
            df[c] = 0
        df[c] = numeric_series(df[c])
    bp = df[MONTH_BP_FIELD]
    bp_winter = df["BP_WINTER"]
    grc = df[GRC_FIELD]
    tna = df["TNA_Q"]
    ppo = df[PPO_FIELD]
    ppo_all = df["PPO_ALL"]
    crrt = df["CRRT_PO"]
    df["OTB_WINTER"] = (bp_winter - (grc + ppo_all + crrt)).replace([np.inf, -np.inf], 0).fillna(0)
    df["PO_FR% WINTER"] = np.minimum(
        np.where(bp_winter != 0, (grc + ppo_all + crrt) / bp_winter, 0), 1
    )
    df[FR_FIELD] = np.minimum(np.where(bp != 0, grc / bp, 0), 1)
    df[VI_FIELD] = np.minimum(np.where(bp != 0, (grc + tna) / bp, 0), 1)
    df[REQ_FIELD] = (bp - (grc + tna)).replace([np.inf, -np.inf], 0).fillna(0)
    df[OTB_FIELD] = (bp - (grc + ppo)).replace([np.inf, -np.inf], 0).fillna(0)
    df[PO_FR_FIELD] = np.minimum(np.where(bp != 0, (grc + ppo) / bp, 0), 1)
    return df

# ============================================================
# GRC REPORT
# ============================================================
def prepare_grc(uploaded_file, report_month=None):
    sheet = find_sheet(uploaded_file, ["GRC REPORT", "GRC", "DATA"])
    df = clean_columns(read_excel_file(uploaded_file, sheet_name=sheet))

    aliases = {
        "ENTRY_DATE": ["ENTRY DATE"],
        "DIVISION": ["DIVISION"],
        "SECTION": ["SECTION"],
        "DEPARTMENT": ["DEPARTMENT"],
        "ART_NM": ["ARTICLE NAME", "ART_NM"],
        "ATTRIBUTE": ["ATTRIBUTE1", "ATTRIBUTE"],
        "GRC_QTY": ["GRC QTY", "GRC_QTY"],
    }
    cols = {k: detect_col(df, v) for k, v in aliases.items()}
    missing = [k for k, v in cols.items() if v is None]
    if missing:
        raise ValueError("GRC Report is missing required columns: " + ", ".join(missing))

    df["_ENTRY_DATE"] = pd.to_datetime(df[cols["ENTRY_DATE"]], errors="coerce", dayfirst=True)
    start = pd.Timestamp(report_month or START_MONTH).normalize().replace(day=1)
    end = start + pd.offsets.MonthBegin(1)
    df = df[(df["_ENTRY_DATE"] >= start) & (df["_ENTRY_DATE"] < end)].copy()

    out = pd.DataFrame({
        "DIVISION": df[cols["DIVISION"]].map(clean_text),
        "SECTION": df[cols["SECTION"]].map(clean_text),
        "DEPARTMENT": df[cols["DEPARTMENT"]].map(clean_text),
        "ART_NM": df[cols["ART_NM"]].map(clean_text),
        "ATTRIBUTE": df[cols["ATTRIBUTE"]].map(clean_text),
        GRC_FIELD: numeric_series(df[cols["GRC_QTY"]]),
    })
    return out.groupby(HIERARCHY, dropna=False, as_index=False)[GRC_FIELD].sum()

# ============================================================
# TNA - ARTICLE LEVEL, NO ATTRIBUTE
# ============================================================
def prepare_tna(uploaded_file):
    sheet = find_sheet(uploaded_file, ["TNA", "TNA QTY", "DATA"])
    df = normalize_base_data(read_excel_file(uploaded_file, sheet_name=sheet))

    aliases = {
        "DIVISION": ["DIVISION", "DIV"],
        "SECTION": ["SECTION", "SEC"],
        "DEPARTMENT": ["DEPARTMENT", "DEPT"],
        "ART_NM": ["ARTICLE NAME", "ART_NM", "ARTICLE", "ARTCLE NAME"],
        "TNA_Q": ["TNA Q", "TNA_Q", "TNA QTY", "TNA", "QTY"],
    }
    cols = {k: detect_col(df, v) for k, v in aliases.items()}
    missing = [k for k, v in cols.items() if v is None]
    if missing:
        raise ValueError("TNA file is missing required columns: " + ", ".join(missing))

    out = pd.DataFrame({
        "DIVISION": df[cols["DIVISION"]].map(clean_text),
        "SECTION": df[cols["SECTION"]].map(clean_text),
        "DEPARTMENT": df[cols["DEPARTMENT"]].map(clean_text),
        "ART_NM": df[cols["ART_NM"]].map(clean_text),
        "TNA_Q": numeric_series(df[cols["TNA_Q"]]),
    })
    return out.groupby(ARTICLE_HIERARCHY, dropna=False, as_index=False)["TNA_Q"].sum()

# ============================================================
# CURRENT PPO - ARTICLE LEVEL, MONTH LOGIC
# Selected-month PPO = selected month + all earlier delivery months
# PPO_ALL = total PPO quantity across all supplied months
# ============================================================
def parse_month_series(s):
    raw = s.astype(str).str.strip()
    parsed = pd.to_datetime(raw, errors="coerce", dayfirst=True)

    # Try common Excel month labels if direct parsing failed.
    mask = parsed.isna()
    if mask.any():
        for fmt in ["%b-%y", "%B-%y", "%b-%Y", "%B-%Y", "%m-%Y", "%m/%Y", "%Y-%m"]:
            tmp = pd.to_datetime(raw.where(mask), format=fmt, errors="coerce")
            parsed = parsed.fillna(tmp)
            mask = parsed.isna()
            if not mask.any():
                break
    return parsed


def prepare_ppo(uploaded_file):
    """
    CURRENT PPO file is used ONLY for CRRT_PO.

    User rule:
      Current PPO = CRRT_PO.
      If Current PPO is not uploaded, CRRT_PO = 0.

    The PO Pending + Schedule Date file is used separately for the selected-month PPO
    and PPO_ALL.
    """
    sheet = find_sheet(uploaded_file, ["CURRENT PPO", "PPO", "DATA"])
    df = normalize_base_data(read_excel_file(uploaded_file, sheet_name=sheet))

    aliases = {
        "DIVISION": ["DIVISION", "DIV"],
        "SECTION": ["SECTION", "SEC"],
        "DEPARTMENT": ["DEPARTMENT", "DEPT"],
        "ART_NM": ["ARTICLE NAME", "ART_NM", "ARTICLE", "ARTCLE NAME"],
        "ATTRIBUTE": ["ATTRIBUTE1", "ATTRIBUTE", "ATTR"],
        "QTY": ["MNL PO QTY", "MNL_PO_QTY", "CURRENT PPO", "PPO QTY", "PPO_QTY", "PO QTY", "QTY"],
    }
    cols = {k: detect_col(df, v) for k, v in aliases.items()}
    required = ["DIVISION", "SECTION", "DEPARTMENT", "ART_NM", "QTY"]
    missing = [k for k in required if cols[k] is None]
    if missing:
        raise ValueError("Current PPO file is missing required columns: " + ", ".join(missing))

    out = pd.DataFrame({
        "DIVISION": df[cols["DIVISION"]].map(clean_text),
        "SECTION": df[cols["SECTION"]].map(clean_text),
        "DEPARTMENT": df[cols["DEPARTMENT"]].map(clean_text),
        "ART_NM": df[cols["ART_NM"]].map(clean_text),
        "CRRT_PO": numeric_series(df[cols["QTY"]]),
    })

    # Current PPO has no Attribute in the standard report, so it is
    # aggregated at article level and then applied to matching OTB rows.
    grouped = out.groupby(ARTICLE_HIERARCHY, dropna=False, as_index=False)["CRRT_PO"].sum()
    return grouped, out


# ============================================================
# PO PENDING + SCHEDULE DATE
# CRRT_PO = current pending PO qty after schedule-date matching
# ============================================================
def prepare_po_pending(po_file, schedule_file, report_month=None):
    """
    PO Pending + Schedule Date supplies the selected-month PPO and PPO_ALL.

    User rules:
      * Selected-month PPO = PO Pending Qty for the selected month delivery + all
        deliveries before the end of the selected month.
      * PPO_ALL = ALL PO Pending Qty, regardless of delivery month.
      * CRRT_PO is NOT taken from PO Pending. CRRT_PO comes from the
        separate Current PPO file.
    """
    po_sheet = find_sheet(po_file, ["PO PENDING", "PO_PENDING", "DATA"])
    sch_sheet = find_sheet(schedule_file, ["SCHEDULE DATE", "SCHEDULE", "DATA"])
    po = clean_columns(read_excel_file(po_file, sheet_name=po_sheet))
    sch = clean_columns(read_excel_file(schedule_file, sheet_name=sch_sheet))

    po_aliases = {
        "DIVISION": ["DIVISION"],
        "SECTION": ["SECTION"],
        "DEPARTMENT": ["DEPARTMENT"],
        "ART_NM": ["ARTCLE NAME", "ARTICLE NAME", "ART_NM"],
        "ATTRIBUTE": ["ATTRIBUTE1", "ATTRIBUTE", "ATTR"],
        "ORDER_NO": ["ORDER NO.", "ORDER NO", "ORDER_NO"],
        "PENDING_QTY": ["PENDING QTY", "PENDING_QTY"],
    }
    po_cols = {k: detect_col(po, v) for k, v in po_aliases.items()}
    missing = [k for k, v in po_cols.items() if v is None]
    if missing:
        raise ValueError("PO Pending file is missing required columns: " + ", ".join(missing))

    sch_order = detect_col(sch, ["ORDER NO", "ORDER_NO", "ORDER NO."])
    sch_date = detect_col(sch, ["SCHEDULE DATE", "SCHEDULE_DATE"])
    if sch_order is None or sch_date is None:
        raise ValueError("Schedule Date file must contain ORDER NO and SCHEDULE DATE.")

    po["_ORDER_KEY"] = po[po_cols["ORDER_NO"]].astype(str).str.strip().str.upper()
    sch["_ORDER_KEY"] = sch[sch_order].astype(str).str.strip().str.upper()
    sch["_SCHEDULE_DATE"] = pd.to_datetime(sch[sch_date], errors="coerce", dayfirst=True)

    # One schedule date per order prevents duplicate PO quantities.
    sch_map = (
        sch.dropna(subset=["_ORDER_KEY"])
        .groupby("_ORDER_KEY", as_index=False)["_SCHEDULE_DATE"]
        .max()
    )

    merged = po.merge(sch_map, on="_ORDER_KEY", how="left")
    merged["_PENDING_QTY"] = numeric_series(merged[po_cols["PENDING_QTY"]])
    merged = merged[merged["_PENDING_QTY"] != 0].copy()

    for target in ["DIVISION", "SECTION", "DEPARTMENT", "ART_NM", "ATTRIBUTE"]:
        merged[target] = merged[po_cols[target]].map(clean_text)

    merged["DELIVERY DATE"] = merged["_SCHEDULE_DATE"]
    merged["DELIVERY MONTH"] = np.where(
        merged["_SCHEDULE_DATE"].notna(),
        merged["_SCHEDULE_DATE"].dt.strftime("%b-%y"),
        "Unknown",
    )

    # Apply the selected starting month to the monthly PPO window.
    selected_start = pd.Timestamp(report_month or START_MONTH).normalize().replace(day=1)
    selected_end = selected_start + pd.offsets.MonthBegin(1)
    merged["PPO_SELECTED_FLAG"] = (
        merged["_SCHEDULE_DATE"].notna()
        & (merged["_SCHEDULE_DATE"] < selected_end)
    )

    # Selected-month PPO includes the selected month and every earlier delivery date.
    # PPO_ALL remains every non-zero PO Pending quantity, regardless of delivery month.
    merged[PPO_FIELD] = np.where(merged["PPO_SELECTED_FLAG"], merged["_PENDING_QTY"], 0)
    merged["PPO_ALL"] = merged["_PENDING_QTY"]

    po_month = (
        merged.groupby("DELIVERY MONTH", dropna=False, as_index=False)["_PENDING_QTY"]
        .sum()
        .rename(columns={"_PENDING_QTY": "PO_PENDING_QTY"})
    )

    po_hierarchy = (
        merged.groupby(HIERARCHY, dropna=False, as_index=False)[[PPO_FIELD, "PPO_ALL"]]
        .sum()
    )

    return merged, po_month, po_hierarchy


# ============================================================
# MERGE HELPERS
# ============================================================
def merge_article_level(df, ext, value_cols):
    if ext is None or ext.empty:
        for c in value_cols:
            df[c] = 0
        return df
    out = df.drop(columns=value_cols, errors="ignore").merge(ext, on=ARTICLE_HIERARCHY, how="left")
    for c in value_cols:
        out[c] = numeric_series(out[c]) if c in out.columns else 0
    return out


def merge_hierarchy_level(df, ext, value_cols):
    if ext is None or ext.empty:
        for c in value_cols:
            df[c] = 0
        return df
    out = df.drop(columns=value_cols, errors="ignore").merge(ext, on=HIERARCHY, how="left")
    for c in value_cols:
        out[c] = numeric_series(out[c]) if c in out.columns else 0
    return out

# ============================================================
# EXCEL FORMATTING
# ============================================================
def style_excel_sheet(ws, freeze="A2"):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    # Required user format: Aptos, size 8.
    for row in ws.iter_rows():
        for cell in row:
            cell.font = Font(name="Aptos", size=8, bold=(cell.row == 1))
            cell.alignment = Alignment(vertical="center")

    if ws.max_row >= 1:
        for cell in ws[1]:
            cell.font = Font(name="Aptos", size=8, bold=True)

    ws.freeze_panes = freeze
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.showGridLines = False

    for col_cells in ws.columns:
        letter = get_column_letter(col_cells[0].column)
        max_len = 0
        for cell in col_cells[:1000]:
            value = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(value))
        ws.column_dimensions[letter].width = min(max(max_len + 2, 9), 30)


def dataframe_to_excel(df, sheet_name="DATA"):
    bio = BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)
        ws = writer.book[sheet_name]
        style_excel_sheet(ws)
        for cell in ws[1]:
            cell.font = __import__("openpyxl").styles.Font(name="Aptos", size=8, bold=True)
        for idx, col in enumerate(df.columns, start=1):
            if "%" in str(col):
                for r in range(2, ws.max_row + 1):
                    ws.cell(r, idx).number_format = "0.0%"
    bio.seek(0)
    return bio.getvalue()


# ============================================================
# WINDOWS DESKTOP LIVE PIVOT
# Requires Microsoft Excel + pywin32
# ============================================================
def create_live_pivot_excel(df, mode="regular"):
    if not DESKTOP_LIVE_PIVOT_AVAILABLE:
        raise RuntimeError(
            "Live Pivot requires Windows, Microsoft Excel Desktop and pywin32. "
            "Cloud/Linux uses the normal OTB Excel download instead."
        )
    if df is None or df.empty:
        raise ValueError(f"No {mode} data available for PivotTable.")

    mode = mode.lower()
    if mode == "regular":
        data_fields = REGULAR_DATA_FIELDS
        row_fields = ["DIVISION", "SECTION", "DEPARTMENT", "ART_NM",
                      "ATTRIBUTE", "ART_STATUS", "PREFERENCE"]
        calculated_fields = REGULAR_CALCULATED_FIELDS
    else:
        data_fields = WINTER_DATA_FIELDS
        row_fields = ["DIVISION", "SECTION", "DEPARTMENT", "ART_NM",
                      "ATTRIBUTE", "PREFERENCE", "ART_STATUS"]
        calculated_fields = WINTER_CALCULATED_FIELDS

    missing = [c for c in data_fields if c not in df.columns]
    if missing:
        raise ValueError(f"{mode.title()} DATA is missing fields: {', '.join(missing)}")

    source_df = df[data_fields].copy()

    temp_dir = tempfile.mkdtemp(prefix="buyplan_otb_")
    source_path = os.path.join(temp_dir, f"{mode.upper()}_DATA.xlsx")
    output_path = os.path.join(
        temp_dir, f"BUY_PLAN_OTB_{mode.upper()}_LIVE_PIVOT.xlsx"
    )

    with pd.ExcelWriter(source_path, engine="openpyxl") as writer:
        source_df.to_excel(writer, index=False, sheet_name="DATA")
        style_excel_sheet(writer.book["DATA"])

    excel = None
    wb = None
    try:
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb = excel.Workbooks.Open(os.path.abspath(source_path))
        ws = wb.Worksheets("DATA")

        last_row = ws.UsedRange.Rows.Count
        last_col = ws.UsedRange.Columns.Count
        source_range = ws.Range(ws.Cells(1, 1), ws.Cells(last_row, last_col))

        table = ws.ListObjects.Add(1, source_range, None, 1)
        table.Name = "OTBData"

        pivot_ws = wb.Worksheets.Add(After=ws)
        pivot_ws.Name = "LIVE PIVOT"
        pivot_ws.Range("A1").Value = f"BUY PLAN – OTB | {mode.upper()} LIVE PIVOT"

        cache = wb.PivotCaches().Create(SourceType=1, SourceData="OTBData")
        pivot = cache.CreatePivotTable(
            TableDestination="'LIVE PIVOT'!R3C1",
            TableName=f"OTB_{mode.upper()}_Pivot"
        )

        # Row hierarchy
        for pos, field in enumerate(row_fields, start=1):
            pf = pivot.PivotFields(field)
            pf.Orientation = 1  # xlRowField
            pf.Position = pos
            for i in range(1, 13):
                try:
                    pf.Subtotals[i] = False
                except Exception:
                    pass

        try:
            pivot.RowAxisLayout(1)  # xlTabularRow
        except Exception:
            pass
        try:
            pivot.RepeatAllLabels(2)  # xlRepeatLabels
        except Exception:
            pass

        # Base numeric values
        for field in [c for c in data_fields if c not in row_fields]:
            pf = pivot.PivotFields(field)
            data_field = pivot.AddDataField(pf, f"Sum of {field}", -4157)
            data_field.NumberFormat = "#,##0.00"

        # True Pivot Calculated Fields
        calc_collection = pivot.CalculatedFields()
        for name, formula in calculated_fields.items():
            try:
                calc_collection.Item(name).Delete()
            except Exception:
                pass

            try:
                calc_collection.Add(name, formula, True)
                pivot.RefreshTable()
                try:
                    wb.RefreshAll()
                except Exception:
                    pass

                pf = pivot.PivotFields(name)
                pf.Orientation = 4  # xlDataField
                try:
                    pf.Function = -4157  # xlSum
                except Exception:
                    pass
                try:
                    pf.Name = name
                except Exception:
                    pass
                try:
                    pf.NumberFormat = "0.0%" if "%" in name else "#,##0.00"
                except Exception:
                    pass
            except Exception as exc:
                raise RuntimeError(
                    f"Could not add calculated field '{name}'. "
                    f"Formula: {formula}. Excel error: {exc}"
                )

        # No subtotals / grand totals
        for field in row_fields:
            pf = pivot.PivotFields(field)
            for i in range(1, 13):
                try:
                    pf.Subtotals[i] = False
                except Exception:
                    pass

        pivot.RowGrand = False
        pivot.ColumnGrand = False

        ws.Cells.Font.Name = "Aptos"
        ws.Cells.Font.Size = 8
        pivot_ws.Cells.Font.Name = "Aptos"
        pivot_ws.Cells.Font.Size = 8
        try:
            pivot_ws.Columns.AutoFit()
        except Exception:
            pass

        wb.SaveAs(os.path.abspath(output_path), FileFormat=51)
        wb.Close(SaveChanges=True)
        wb = None

        with open(output_path, "rb") as f:
            return f.read()

    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass


# ============================================================
# CLOUD-SAFE OTB EXCEL OUTPUT
# Works on Streamlit Cloud/Linux - no pywin32 / Excel Desktop
# ============================================================
def create_otb_excel(df, mode="regular"):
    """
    Create a cloud-safe Excel workbook containing:
      1) source/base DATA
      2) calculated OTB output

    This intentionally does not create a native Excel PivotTable because
    Streamlit Cloud runs on Linux and Microsoft Excel/COM is unavailable.
    """
    mode = mode.lower()
    if df is None or df.empty:
        raise ValueError(f"No {mode} data available.")

    if mode == "regular":
        data_fields = REGULAR_DATA_FIELDS
        output_fields = REGULAR_OUTPUT
        data_sheet = "REGULAR DATA"
        otb_sheet = "OTB-REGULAR"
        calculated = calculate_regular(df.copy())
    else:
        data_fields = WINTER_DATA_FIELDS
        output_fields = WINTER_OUTPUT
        data_sheet = "WINTER DATA"
        otb_sheet = "OTB-WINTER"
        calculated = calculate_winter(df.copy())

    source_df = df[[c for c in data_fields if c in df.columns]].copy()
    output_df = calculated[[c for c in output_fields if c in calculated.columns]].copy()

    bio = BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        source_df.to_excel(writer, index=False, sheet_name=data_sheet)
        output_df.to_excel(writer, index=False, sheet_name=otb_sheet)

        for sheet in [data_sheet, otb_sheet]:
            ws = writer.book[sheet]
            style_excel_sheet(ws)
            for idx, col in enumerate(
                source_df.columns if sheet == data_sheet else output_df.columns, start=1
            ):
                if "%" in str(col):
                    for r in range(2, ws.max_row + 1):
                        ws.cell(r, idx).number_format = "0.0%"

    bio.seek(0)
    return bio.getvalue()

# ============================================================
# SIDEBAR INPUTS
# ============================================================
st.sidebar.header("📁 Input Files")
st.sidebar.caption("Upload the daily / revised files used for BUY PLAN – OTB.")

gm_file = st.sidebar.file_uploader(
    "1. GM_PRPO / Buy Plan Excel", type=["xlsx", "xls", "xlsb"], key="gm_file"
)
po_file = st.sidebar.file_uploader(
    "2. PO Pending", type=["xlsx", "xls", "xlsb"], key="po_file"
)
schedule_file = st.sidebar.file_uploader(
    "3. Schedule Date / Delivery Date", type=["xlsx", "xls", "xlsb"], key="schedule_file"
)
grc_file = st.sidebar.file_uploader(
    "4. GRC Report – Selected Starting Month", type=["xlsx", "xls", "xlsb"], key="grc_file"
)
tna_file = st.sidebar.file_uploader(
    "5. TNA Qty – Optional", type=["xlsx", "xls", "xlsb"], key="tna_file"
)
ppo_file = st.sidebar.file_uploader(
    "6. Current PPO – Optional", type=["xlsx", "xls", "xlsb"], key="ppo_file"
)

process = st.sidebar.button("🚀 Generate BUY PLAN – OTB", type="primary", use_container_width=True)

# ============================================================
# SESSION STATE
# ============================================================
for key, default in {
    "regular": None,
    "winter": None,
    "regular_data": None,
    "winter_data": None,
    "po_pending": None,
    "po_month": None,
    "ppo_detail": None,
    "error": None,
}.items():
    if key not in st.session_state:
        st.session_state[key] = default

# ============================================================
# PROCESS
# ============================================================
if process:
    st.session_state.error = None
    if gm_file is None:
        st.session_state.error = "Please upload the GM_PRPO / Buy Plan Excel file."
    else:
        try:
            with st.spinner("Reading files and generating BUY PLAN – OTB..."):
                regular_sheet = find_sheet(gm_file, ["REGULAR DATA", "REGULAR", "OTB-REGULAR"])
                winter_sheet = find_sheet(gm_file, ["WINTER DATA", "WINTER", "OTB-WINTER"])
                regular = prepare_regular(read_excel_file(gm_file, sheet_name=regular_sheet))
                winter = prepare_winter(read_excel_file(gm_file, sheet_name=winter_sheet))

                # GRC: selected starting month only.
                if grc_file is not None:
                    grc = prepare_grc(grc_file, START_MONTH)
                    regular = merge_hierarchy_level(regular, grc, [GRC_FIELD])
                    winter = merge_hierarchy_level(winter, grc, [GRC_FIELD])
                else:
                    regular[GRC_FIELD] = 0
                    winter[GRC_FIELD] = 0

                # TNA: article level, no ATTRIBUTE. Apply once to each attribute row.
                if tna_file is not None:
                    tna = prepare_tna(tna_file)
                    regular = merge_article_level(regular, tna, ["TNA_Q"])
                    winter = merge_article_level(winter, tna, ["TNA_Q"])
                else:
                    regular["TNA_Q"] = 0
                    winter["TNA_Q"] = 0

                # PO Pending + Schedule Date -> selected-month PPO and PPO_ALL.
                # Selected-month PPO includes all delivery dates through month-end.
                # PPO_ALL = ALL PO Pending Qty.
                if po_file is not None and schedule_file is not None:
                    po_detail, po_month, po_hierarchy = prepare_po_pending(po_file, schedule_file, START_MONTH)
                    regular = merge_hierarchy_level(regular, po_hierarchy, [PPO_FIELD, "PPO_ALL"])
                    winter = merge_hierarchy_level(winter, po_hierarchy, [PPO_FIELD, "PPO_ALL"])
                    st.session_state.po_pending = po_detail
                    st.session_state.po_month = po_month
                else:
                    regular[PPO_FIELD] = 0
                    regular["PPO_ALL"] = 0
                    winter[PPO_FIELD] = 0
                    winter["PPO_ALL"] = 0
                    st.session_state.po_pending = None
                    st.session_state.po_month = None

                # Current PPO = CRRT_PO. If Current PPO is not uploaded, CRRT_PO = 0.
                if ppo_file is not None:
                    ppo, ppo_detail = prepare_ppo(ppo_file)
                    regular = merge_article_level(regular, ppo, ["CRRT_PO"])
                    winter = merge_article_level(winter, ppo, ["CRRT_PO"])
                    st.session_state.ppo_detail = ppo_detail
                else:
                    regular["CRRT_PO"] = 0
                    winter["CRRT_PO"] = 0
                    st.session_state.ppo_detail = None

                # DATA sheets contain ONLY base/source fields.
                # OTB formulas are NOT stored in DATA; they are Pivot Calculated Fields.
                for c in REGULAR_DATA_FIELDS:
                    if c not in regular.columns: regular[c] = 0
                for c in WINTER_DATA_FIELDS:
                    if c not in winter.columns: winter[c] = 0

                regular_data = regular[REGULAR_DATA_FIELDS].copy()
                winter_data = winter[WINTER_DATA_FIELDS].copy()
                regular_view = calculate_regular(regular_data.copy())[REGULAR_OUTPUT]
                winter_view = calculate_winter(winter_data.copy())[WINTER_OUTPUT]

                st.session_state.regular_data = regular_data
                st.session_state.winter_data = winter_data
                st.session_state.regular = regular_view
                st.session_state.winter = winter_view

            st.success("BUY PLAN – OTB generated successfully.")
        except Exception as e:
            st.session_state.error = str(e)

if st.session_state.error:
    st.error(st.session_state.error)

regular = st.session_state.regular
winter = st.session_state.winter
po_month = st.session_state.po_month

if regular is None or winter is None:
    st.info("Upload the GM_PRPO / Buy Plan workbook and click **Generate BUY PLAN – OTB**.")
    st.markdown(
        """
        ### Input logic
        - **GM_PRPO / Buy Plan:** base BP quantities and article attributes/status.
        - **PO Pending + Schedule Date:** selected-month PPO and `PPO_ALL` from Pending Qty + delivery date.
        - **Selected-month PPO:** selected month delivery + all delivery dates before the end of the selected month.
        - **PPO_ALL:** all PO Pending Qty, regardless of delivery month.
        - **GRC Report:** GRC filtered to the selected starting month.
        - **TNA:** optional article-level TNA; missing upload = 0.
        - **Current PPO:** same as `CRRT_PO`; missing upload = 0.
        """
    )
    st.stop()

# ============================================================
# FILTERS
# ============================================================
st.sidebar.divider()
st.sidebar.header("🔎 Filters")
filter_values = {}
for col in HIERARCHY:
    values = sorted([x for x in regular[col].dropna().unique().tolist() if str(x).strip() != ""], key=lambda x: str(x))
    filter_values[col] = st.sidebar.multiselect(
        col.title().replace("_", " "), values, default=[], key=f"filter_{col}"
    )

def apply_filters(df, filters):
    out = df.copy()
    for col, values in filters.items():
        if values:
            out = out[out[col].isin(values)]
    return out

regular_f = apply_filters(regular, filter_values)
winter_f = apply_filters(winter, filter_values)

sort_metric_options = [
    c for c in [*MONTH_BP_FIELDS, THREE_MONTH_BP_FIELD, "BP_WINTER", GRC_FIELD,
                "TNA_Q", PPO_FIELD, "PPO_ALL", "CRRT_PO", REQ_FIELD, OTB_FIELD,
                THREE_MONTH_OTB_FIELD, "OTB_WINTER", FR_FIELD, VI_FIELD,
                PO_FR_FIELD, THREE_MONTH_PO_FR_FIELD, "PO_FR% WINTER"]
    if c in regular_f.columns or c in winter_f.columns
]
sort_metric = st.sidebar.selectbox("Sort Metric", sort_metric_options, index=0)
sort_desc = st.sidebar.checkbox("Highest first", value=True)

# ============================================================
# TABS
# ============================================================
tab_dashboard, tab_regular, tab_winter, tab_download = st.tabs(
    ["📊 Dashboard", "🟦 Regular OTB", "🟨 Winter OTB", "⬇️ Downloads"]
)

# ============================================================
# DASHBOARD
# ============================================================
with tab_dashboard:
    st.subheader("BUY PLAN – OTB Dashboard")
    bp_nov = regular_f[MONTH_BP_FIELD].sum()
    grc = regular_f[GRC_FIELD].sum()
    tna = regular_f["TNA_Q"].sum()
    ppo = regular_f["PPO_ALL"].sum()
    crrt = regular_f["CRRT_PO"].sum()
    otb = regular_f[OTB_FIELD].sum()
    fr = grc / bp_nov if bp_nov else 0

    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.metric(f"BP {MONTH_SHORT}", f"{bp_nov:,.0f}")
    c2.metric(f"GRC {MONTH_SHORT}", f"{grc:,.0f}")
    c3.metric("TNA Qty", f"{tna:,.0f}")
    c4.metric("PPO ALL", f"{ppo:,.0f}")
    c5.metric("CRRT PO", f"{crrt:,.0f}")
    c6.metric(f"FR {MONTH_SHORT}", f"{fr:.1%}")

    st.divider()
    st.subheader("1. High Plan Department Qty")
    dept = (
        regular_f.groupby("DEPARTMENT", dropna=False, as_index=False)
        .agg(
            BP_MONTH=(MONTH_BP_FIELD, "sum"),
            BP_3M=(THREE_MONTH_BP_FIELD, "sum"),
            OTB_MONTH=(OTB_FIELD, "sum"),
            GRC_MONTH=(GRC_FIELD, "sum"),
        )
        .sort_values("BP_MONTH", ascending=False)
        .head(20)
    )
    st.dataframe(dept, use_container_width=True, hide_index=True)

    st.subheader("2. High / Low Fill Rate Achievement – Department")
    fr_dept = (
        regular_f.groupby("DEPARTMENT", dropna=False)
        .agg(BP=(MONTH_BP_FIELD, "sum"), GRC=(GRC_FIELD, "sum"))
        .reset_index()
    )
    fr_dept["FR_ACH%"] = np.minimum(np.where(fr_dept["BP"] != 0, fr_dept["GRC"] / fr_dept["BP"], 0), 1)
    high_fr = fr_dept.sort_values("FR_ACH%", ascending=False).head(10)
    low_fr = fr_dept.sort_values("FR_ACH%", ascending=True).head(10)
    a, b = st.columns(2)
    with a:
        st.markdown("**Highest Fill Rate**")
        st.dataframe(high_fr.style.format({"FR_ACH%": "{:.1%}"}), use_container_width=True, hide_index=True)
    with b:
        st.markdown("**Lowest Fill Rate**")
        st.dataframe(low_fr.style.format({"FR_ACH%": "{:.1%}"}), use_container_width=True, hide_index=True)

    st.subheader("3. Month-wise PO Pending Qty and GRC Qty")
    if po_month is not None and not po_month.empty:
        month_df = po_month.copy()
        # GRC is the selected starting month only.
        current_label = START_MONTH.strftime("%b-%y").upper()
        month_df["GRC_QTY"] = np.where(month_df["DELIVERY MONTH"].astype(str).str.upper() == current_label, grc, 0)
        st.bar_chart(month_df.set_index("DELIVERY MONTH")[["PO_PENDING_QTY", "GRC_QTY"]])
        st.dataframe(month_df, use_container_width=True, hide_index=True)
    else:
        st.info("Upload both PO Pending and Schedule Date to show month-wise pending PO.")

    st.subheader("4. TNA Qty")
    st.success(f"TNA Qty: **{tna:,.0f}**" if tna > 0 else "No TNA file uploaded / TNA quantity is considered zero.")

# ============================================================
# DATA TABLES
# ============================================================
def show_data_table(df, columns):
    view = df[[c for c in columns if c in df.columns]].copy()
    if sort_metric in view.columns:
        view = view.sort_values(sort_metric, ascending=not sort_desc)
    st.write(f"**Rows:** {len(view):,}")
    cfg = {}
    for c in view.columns:
        if "%" in c:
            cfg[c] = st.column_config.NumberColumn(c, format="%.1f%%")
        elif c not in HIERARCHY and c not in ["ART_STATUS", "PREFERENCE"]:
            cfg[c] = st.column_config.NumberColumn(c, format="%,.2f")
    st.dataframe(view, use_container_width=True, height=650, hide_index=True, column_config=cfg)

with tab_regular:
    st.subheader("🟦 Regular OTB")
    show_data_table(regular_f, REGULAR_OUTPUT)

with tab_winter:
    st.subheader("🟨 Winter OTB")
    show_data_table(winter_f, WINTER_OUTPUT)

# ============================================================
# DOWNLOADS
# ============================================================
with tab_download:
    st.subheader("⬇️ Excel Downloads")
    st.caption("Cloud-safe Excel downloads include both the base DATA sheet and the calculated OTB output sheet. No Microsoft Excel Desktop or pywin32 is required.")

    st.markdown("### 🟦 Regular")
    regular_data_f = apply_filters(st.session_state.regular_data, filter_values)
    regular_bytes = dataframe_to_excel(regular_data_f, "REGULAR DATA")
    st.download_button(
        "⬇️ Download Regular OTB Excel", regular_bytes,
        "BUY_PLAN_OTB_REGULAR.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    regular_otb_bytes = create_otb_excel(regular_data_f, "regular")
    st.download_button(
        "⬇️ Download Regular OTB + Data",
        regular_otb_bytes,
        f"BUY_PLAN_OTB_REGULAR_{MONTH_SHORT}_{START_MONTH.year}_OTB.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        key="download_regular_otb",
    )

    if DESKTOP_LIVE_PIVOT_AVAILABLE:
        if st.button("📊 Generate Regular Live PivotTable", use_container_width=True, key="gen_regular_live"):
            with st.spinner("Creating Regular Live PivotTable in Microsoft Excel..."):
                try:
                    st.session_state["regular_live_pivot"] = create_live_pivot_excel(
                        regular_data_f, "regular"
                    )
                    st.success("Regular Live PivotTable created.")
                except Exception as e:
                    st.error(str(e))

        if st.session_state.get("regular_live_pivot"):
            st.download_button(
                "⬇️ Download Regular Live Pivot",
                st.session_state["regular_live_pivot"],
                f"BUY_PLAN_OTB_REGULAR_{MONTH_SHORT}_{START_MONTH.year}_LIVE_PIVOT.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="download_regular_live_pivot",
            )


    st.markdown("### 🟨 Winter")
    winter_data_f = apply_filters(st.session_state.winter_data, filter_values)
    winter_bytes = dataframe_to_excel(winter_data_f, "WINTER DATA")
    st.download_button(
        "⬇️ Download Winter OTB Excel", winter_bytes,
        "BUY_PLAN_OTB_WINTER.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    winter_otb_bytes = create_otb_excel(winter_data_f, "winter")
    st.download_button(
        "⬇️ Download Winter OTB + Data",
        winter_otb_bytes,
        f"BUY_PLAN_OTB_WINTER_{MONTH_SHORT}_{START_MONTH.year}_OTB.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        key="download_winter_otb",
    )

    if DESKTOP_LIVE_PIVOT_AVAILABLE:
        if st.button("📊 Generate Winter Live PivotTable", use_container_width=True, key="gen_winter_live"):
            with st.spinner("Creating Winter Live PivotTable in Microsoft Excel..."):
                try:
                    st.session_state["winter_live_pivot"] = create_live_pivot_excel(
                        winter_data_f, "winter"
                    )
                    st.success("Winter Live PivotTable created.")
                except Exception as e:
                    st.error(str(e))

        if st.session_state.get("winter_live_pivot"):
            st.download_button(
                "⬇️ Download Winter Live Pivot",
                st.session_state["winter_live_pivot"],
                f"BUY_PLAN_OTB_WINTER_{MONTH_SHORT}_{START_MONTH.year}_LIVE_PIVOT.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="download_winter_live_pivot",
            )


st.divider()
st.caption(f"BUY PLAN – OTB | Starting Month: {START_MONTH.strftime('%B %Y')} | 3-Month BP: {MONTH_CODE} | Regular + Winter | Cloud-safe output.")

# -*- coding: utf-8 -*-
"""
📊 Personal Finance Dashboard — Streamlit Web App  (v2)
Connects to "Personal_Finance_Dashboard - Year - Month.xlsx" (10-sheet workbook)
and gives you a live, editable, Excel-linked dashboard.

Run with:  streamlit run app.py
"""

import io
import os
from datetime import date

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import plotly.express as px
import streamlit as st
from openpyxl import load_workbook

# ============================================================================
# 0. PAGE CONFIG
# ============================================================================
st.set_page_config(
    page_title="Personal Finance Dashboard",
    page_icon="💰",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ============================================================================
# 1. CUSTOM CSS — Premium Dark Glassmorphic UI
# ============================================================================
CUSTOM_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

html, body, [class*="css"] { font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif; }

.stApp {
    background: radial-gradient(circle at 15% 0%, #16223f 0%, #0f172a 45%, #0b1220 100%);
    color: #e7f6f2;
}
section[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #0f1b33 0%, #0b1220 100%);
    border-right: 1px solid rgba(0,242,254,0.12);
}
section[data-testid="stSidebar"] * { color: #d6e8f5; }

h1, h2, h3, h4 { color: #f2fbff !important; letter-spacing: .2px; }
h1 { font-weight: 800 !important; }
h2, h3 { font-weight: 700 !important; }

/* ---- Sidebar nav radio styled like a menu ---- */
div[role="radiogroup"] label {
    background: rgba(255,255,255,0.03);
    border: 1px solid rgba(0,242,254,0.14);
    border-radius: 12px;
    padding: 8px 12px;
    margin-bottom: 6px;
    width: 100%;
}
div[role="radiogroup"] label:hover { border-color: rgba(0,242,254,0.45); }

/* ---- KPI / Metric Cards ---- */
.metric-card {
    background: rgba(17, 34, 64, 0.75);
    backdrop-filter: blur(10px);
    -webkit-backdrop-filter: blur(10px);
    border: 1px solid rgba(0, 242, 254, 0.22);
    border-radius: 16px;
    padding: 18px 20px;
    box-shadow: 0 8px 26px rgba(0,0,0,0.40), 0 0 20px rgba(0,242,254,0.06) inset;
    margin-bottom: 10px;
    height: 100%;
    transition: transform .15s ease, border-color .15s ease;
}
.metric-card:hover { transform: translateY(-2px); border-color: rgba(0,242,254,0.55); }
.metric-card .mc-label { font-size: 12.5px; font-weight: 700; color: #7fd9e8; opacity: .95; margin-bottom: 6px; text-transform: uppercase; letter-spacing:.4px;}
.metric-card .mc-value { font-size: 25px; font-weight: 800; color: #ffffff; line-height: 1.15; }
.metric-card .mc-sub { font-size: 12px; color: #93a6c2; margin-top: 6px; }
.metric-card .mc-pos { color: #02c39a; font-weight: 700; }
.metric-card .mc-neg { color: #ff6b6b; font-weight: 700; }
.metric-card .mc-badge {
    display:inline-block; margin-top:8px; padding:2px 10px; border-radius:999px;
    font-size:11px; font-weight:700;
}
.badge-good { background: rgba(2,195,154,0.18); color:#02c39a; border:1px solid rgba(2,195,154,0.4);}
.badge-warn { background: rgba(244,169,97,0.18); color:#f4a261; border:1px solid rgba(244,169,97,0.4);}
.badge-bad  { background: rgba(231,111,81,0.18); color:#e76f51; border:1px solid rgba(231,111,81,0.4);}

.hero-card {
    background: linear-gradient(135deg, rgba(0,242,254,0.14), rgba(79,172,254,0.10));
    border: 1px solid rgba(0,242,254,0.35);
    border-radius: 20px;
    padding: 22px 26px;
    box-shadow: 0 10px 30px rgba(0,0,0,0.4);
    backdrop-filter: blur(10px);
}
.hero-card .hc-label { font-size: 13px; font-weight:700; color:#9fe8f2; text-transform:uppercase; letter-spacing:.5px;}
.hero-card .hc-value { font-size: 34px; font-weight:800; color:#ffffff; margin-top:4px;}

.section-title {
    display:flex; align-items:center; gap:8px;
    font-size: 20px; font-weight: 800; margin: 18px 0 8px 0; color:#f2fbff;
    border-left: 4px solid #00f2fe; padding-left: 10px;
}

.stButton>button, .stDownloadButton>button {
    background: linear-gradient(135deg, #00f2fe, #4facfe);
    color: #06182b; border: none; border-radius: 12px; font-weight: 800;
    padding: 10px 18px; box-shadow: 0 4px 16px rgba(0,242,254,0.35);
}
.stButton>button:hover, .stDownloadButton>button:hover {
    filter: brightness(1.08); box-shadow: 0 6px 20px rgba(0,242,254,0.5);
}

[data-testid="stDataFrame"], [data-testid="stDataEditor"] {
    border-radius: 14px; overflow: hidden;
    border: 1px solid rgba(0,242,254,0.18);
}

hr { border-color: rgba(0,242,254,0.14); }
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

# ============================================================================
# 2. SHEET / COLUMN LAYOUT CONSTANTS  (must match the workbook exactly)
# ============================================================================
SH_DASH = "01_Dashboard"
SH_IE = "02_Income_Expense"
SH_CF = "03_Cash_Flow"
SH_EF = "04_Emergency_Fund"
SH_DEBT = "05_Debt"
SH_ASSET = "06_Assets"
SH_SI = "08_Saving_Investment"
SH_SET = "10_Settings"

IE_COLS = ["Date / ວັນທີ", "Type / ປະເພດ", "Category / ໝວດ", "Description / ລາຍລະອຽດ",
           "Account / ບັນຊີ", "Need_Want / ຈຳເປັນ-ຢາກໄດ້", "Amount / ຈຳນວນເງິນ",
           "Month / ເດືອນ", "Year / ປີ", "Note / ໝາຍເຫດ"]
IE_HEADER_ROW = 2

DEBT_COLS = ["Debt ID / ລະຫັດໜີ້", "Debt Name / ຊື່ໜີ້ສິນ", "Lender / ຜູ້ໃຫ້ກູ້",
             "Original Principal / ຕົ້ນທຶນເດີມ", "Principal Paid / ຊຳລະແລ້ວ",
             "Remaining Principal / ຄົງເຫຼືອ", "Interest Rate / ອັດຕາດອກເບ້ຍ",
             "Monthly Payment / ຊຳລະລາຍເດືອນ", "Due Date / ວັນຄົບກຳນົດ", "Start Date / ວັນເລີ່ມ",
             "End Date / ວັນສິ້ນສຸດ", "Status / ສະຖານະ", "Notes / ໝາຍເຫດ"]
DEBT_HEADER_ROW = 2

ASSET_COLS = ["Asset ID / ລະຫັດ", "Asset Name / ຊື່ຊັບສິນ", "Category / ໝວດ", "Purchase Date / ວັນຊື້",
              "Purchase Cost / ລາຄາຊື້", "Current Value / ມູນຄ່າປັດຈຸບັນ", "Account / ບັນຊີ",
              "Liquidity / ສະພາບຄ່ອງ", "Notes / ໝາຍເຫດ"]
ASSET_HEADER_ROW = 2

EF_COLS = ["Monthly Essential Expense / ລາຍຈ່າຍຈຳເປັນຕໍ່ເດືອນ", "Target Months / ເປົ້າໝາຍ (ເດືອນ)",
           "Target Fund / ຍອດເປົ້າໝາຍ", "Current Fund / ຍອດປັດຈຸບັນ", "Remaining / ຄົງເຫຼືອ",
           "Progress % / ຄວາມຄືບໜ້າ", "Status / ສະຖານະ"]
EF_HEADER_ROW = 2

SI_LOG_COLS = ["Date / ວັນທີ", "Type / ປະເພດ", "Category / ໝວດ", "Account/Platform / ບັນຊີ-ແພລດຟອມ",
               "Amount / ຈຳນວນເງິນ", "Goal / ເປົ້າໝາຍ", "Notes / ໝາຍເຫດ"]
SI_LOG_HEADER_ROW = 13

SET_COLS = ["Years / ປີ", "Month # / ເລກເດືອນ", "Month Name / ຊື່ເດືອນ", "Income Categories / ໝວດລາຍຮັບ",
            "Expense Categories / ໝວດລາຍຈ່າຍ", "Accounts / ບັນຊີ", "Need_Want / ຈຳເປັນ/ຢາກໄດ້",
            "Debt Status / ສະຖານະໜີ້ສິນ", "Asset Categories / ໝວດຊັບສິນ",
            "Investment Categories / ໝວດການລົງທຶນ", "EF Target Months / ເປົ້າໝາຍ ດ.ສຸກເສີນ",
            "Type / ປະເພດ", "Liquidity / ສະພາບຄ່ອງ", "Saving Category / ໝວດການອອມ",
            "Saving/Investment Type / ປະເພດອອມ/ລົງທຶນ", "_spacer_",
            "All Categories (Income+Expense) — used by Category dropdown"]
SET_HEADER_ROW = 2

LAO_MONTHS = ["ມັງກອນ", "ກຸມພາ", "ມີນາ", "ເມສາ", "ພຶດສະພາ", "ມິຖຸນາ", "ກໍລະກົດ", "ສິງຫາ",
              "ກັນຍາ", "ຕຸລາ", "ພະຈິກ", "ທັນວາ"]

# Premium palette (used consistently for both cell fills of the app and charts)
C_TEAL = "#00A896"
C_BLUE = "#028090"
C_EMERALD = "#02C39A"
C_GOLD = "#F4C95D"
C_ORANGE = "#F4A261"
C_RED = "#E76F51"
C_PURPLE = "#7C3AED"
CHART_PALETTE = [C_EMERALD, C_BLUE, C_ORANGE, C_RED, C_PURPLE, C_GOLD, C_TEAL,
                 "#5EE6C2", "#7BDFF2", "#00E0B8"]

DEFAULT_FILE = "Personal_Finance_Dashboard_-_Year_-_Month.xlsx"


# ============================================================================
# 3. LOAD WORKBOOK -> DATAFRAMES
# ============================================================================
def _read_table(wb, sheet, header_row, columns):
    ws = wb[sheet]
    ncols = len(columns)
    rows = []
    for r in range(header_row + 1, ws.max_row + 1):
        vals = [ws.cell(row=r, column=c + 1).value for c in range(ncols)]
        if all(v is None or (isinstance(v, str) and v.strip() == "") for v in vals):
            continue
        rows.append(vals)
    return pd.DataFrame(rows, columns=columns)


def load_workbook_data(file_bytes: bytes):
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    data = {
        "income_expense": _read_table(wb, SH_IE, IE_HEADER_ROW, IE_COLS),
        "debt": _read_table(wb, SH_DEBT, DEBT_HEADER_ROW, DEBT_COLS),
        "assets": _read_table(wb, SH_ASSET, ASSET_HEADER_ROW, ASSET_COLS),
        "ef": _read_table(wb, SH_EF, EF_HEADER_ROW, EF_COLS),
        "saving_log": _read_table(wb, SH_SI, SI_LOG_HEADER_ROW, SI_LOG_COLS),
        "settings": _read_table(wb, SH_SET, SET_HEADER_ROW, SET_COLS),
    }
    try:
        start_cash = wb[SH_CF]["B5"].value or 0
    except Exception:
        start_cash = 0
    if not isinstance(start_cash, (int, float)):
        start_cash = 0
    data["start_cash"] = float(start_cash)

    ie = data["income_expense"]
    if ie is None or ie.empty:
        ie = pd.DataFrame(columns=IE_COLS)
    ie["Amount / ຈຳນວນເງິນ"] = pd.to_numeric(ie.get("Amount / ຈຳນວນເງິນ"), errors="coerce").fillna(0.0)
    ie["Month / ເດືອນ"] = pd.to_numeric(ie.get("Month / ເດືອນ"), errors="coerce")
    ie["Year / ປີ"] = pd.to_numeric(ie.get("Year / ປີ"), errors="coerce")
    data["income_expense"] = ie

    debt = data["debt"]
    if debt is None or debt.empty:
        debt = pd.DataFrame(columns=DEBT_COLS)
    for c in ["Original Principal / ຕົ້ນທຶນເດີມ", "Principal Paid / ຊຳລະແລ້ວ", "Interest Rate / ອັດຕາດອກເບ້ຍ",
              "Monthly Payment / ຊຳລະລາຍເດືອນ"]:
        debt[c] = pd.to_numeric(debt.get(c), errors="coerce").fillna(0.0)
    data["debt"] = debt

    assets = data["assets"]
    if assets is None or assets.empty:
        assets = pd.DataFrame(columns=ASSET_COLS)
    for c in ["Purchase Cost / ລາຄາຊື້", "Current Value / ມູນຄ່າປັດຈຸບັນ"]:
        assets[c] = pd.to_numeric(assets.get(c), errors="coerce").fillna(0.0)
    data["assets"] = assets

    ef = data["ef"]
    if ef is None or len(ef) == 0:
        ef = pd.DataFrame([{"Monthly Essential Expense / ລາຍຈ່າຍຈຳເປັນຕໍ່ເດືອນ": 0.0,
                             "Target Months / ເປົ້າໝາຍ (ເດືອນ)": 3.0}])
    ef["Monthly Essential Expense / ລາຍຈ່າຍຈຳເປັນຕໍ່ເດືອນ"] = pd.to_numeric(
        ef.get("Monthly Essential Expense / ລາຍຈ່າຍຈຳເປັນຕໍ່ເດືອນ"), errors="coerce").fillna(0.0)
    ef["Target Months / ເປົ້າໝາຍ (ເດືອນ)"] = pd.to_numeric(
        ef.get("Target Months / ເປົ້າໝາຍ (ເດືອນ)"), errors="coerce").fillna(0.0)
    data["ef"] = ef

    silog = data["saving_log"]
    if silog is None or silog.empty:
        silog = pd.DataFrame(columns=SI_LOG_COLS)
    silog["Amount / ຈຳນວນເງິນ"] = pd.to_numeric(silog.get("Amount / ຈຳນວນເງິນ"), errors="coerce").fillna(0.0)
    data["saving_log"] = silog

    if data["settings"] is None or data["settings"].empty:
        data["settings"] = pd.DataFrame(columns=SET_COLS)

    return data


# ============================================================================
# 4. FORMULA-EQUIVALENT COMPUTATIONS (mirrors the workbook's named formulas)
# ============================================================================
def sumifs(df, amount_col, **filters):
    if df is None or df.empty:
        return 0.0
    d = df
    for col, val in filters.items():
        if val is None or col not in d.columns:
            continue
        d = d[d[col] == val]
    return float(d[amount_col].sum()) if len(d) else 0.0


def prev_period(year, month):
    if month <= 1:
        return year - 1, 12
    return year, month - 1


def compute_dashboard(dfs, year, month):
    ie = dfs.get("income_expense", pd.DataFrame(columns=IE_COLS))
    A, TY, TC, TNW, TM, TYR = ("Amount / ຈຳນວນເງິນ", "Type / ປະເພດ", "Category / ໝວດ",
                               "Need_Want / ຈຳເປັນ-ຢາກໄດ້", "Month / ເດືອນ", "Year / ປີ")

    total_income = sumifs(ie, A, **{TY: "Income", TM: month, TYR: year})
    total_expense = sumifs(ie, A, **{TY: "Expense", TM: month, TYR: year})
    cash_flow = total_income - total_expense

    debt = dfs.get("debt", pd.DataFrame(columns=DEBT_COLS))
    if debt is None or debt.empty:
        debt_total_remaining = 0.0
        debt_monthly_payment = 0.0
        debt_paid_pct = 0.0
    else:
        debt_total_remaining = float((debt["Original Principal / ຕົ້ນທຶນເດີມ"] -
                                       debt["Principal Paid / ຊຳລະແລ້ວ"]).sum())
        debt_monthly_payment = float(debt["Monthly Payment / ຊຳລະລາຍເດືອນ"].sum())
        orig_sum = float(debt["Original Principal / ຕົ້ນທຶນເດີມ"].sum())
        paid_sum = float(debt["Principal Paid / ຊຳລະແລ້ວ"].sum())
        debt_paid_pct = (paid_sum / orig_sum) if orig_sum else 0.0

    assets = dfs.get("assets", pd.DataFrame(columns=ASSET_COLS))
    if assets is None or assets.empty:
        asset_total = 0.0
        asset_ef = 0.0
    else:
        asset_total = float(assets["Current Value / ມູນຄ່າປັດຈຸບັນ"].sum())
        asset_ef = float(assets.loc[assets["Category / ໝວດ"] == "Emergency Fund",
                                     "Current Value / ມູນຄ່າປັດຈຸບັນ"].sum())

    net_worth = asset_total - debt_total_remaining

    ef_df = dfs.get("ef")
    if ef_df is None or len(ef_df) == 0:
        ef_essential, ef_months = 0.0, 0.0
    else:
        ef_row = ef_df.iloc[0]
        ef_essential = float(ef_row.get("Monthly Essential Expense / ລາຍຈ່າຍຈຳເປັນຕໍ່ເດືອນ", 0.0) or 0.0)
        ef_months = float(ef_row.get("Target Months / ເປົ້າໝາຍ (ເດືອນ)", 0.0) or 0.0)
    ef_target = ef_essential * ef_months
    ef_current = asset_ef
    ef_remaining = max(ef_target - ef_current, 0.0)
    ef_progress = (ef_current / ef_target) if ef_target else 0.0
    ef_months_covered = (ef_current / ef_essential) if ef_essential else 0.0
    if ef_target == 0:
        ef_status = "—"
    elif ef_progress >= 1:
        ef_status = "🟢 COMPLETE / ສຳເລັດ"
    elif ef_progress >= 0.75:
        ef_status = "🟢 GOOD / ດີ"
    elif ef_progress >= 0.5:
        ef_status = "🟡 BUILDING / ກຳລັງສະສົມ"
    else:
        ef_status = "🔴 NEED TO BUILD / ຕ້ອງເລັ່ງສະສົມ"

    saving_month = sumifs(ie, A, **{TY: "Expense", TNW: "Saving", TM: month, TYR: year})
    invest_month = sumifs(ie, A, **{TY: "Expense", TNW: "Investment", TM: month, TYR: year})
    saving_all = sumifs(ie, A, **{TY: "Expense", TNW: "Saving"})
    invest_all = sumifs(ie, A, **{TY: "Expense", TNW: "Investment"})
    saving_rate = (saving_month / total_income) if total_income else 0.0
    invest_rate = (invest_month / total_income) if total_income else 0.0
    dti_ratio = (debt_monthly_payment / total_income) if total_income else 0.0

    if ie is not None and not ie.empty:
        exp_month = ie[(ie[TY] == "Expense") & (ie[TM] == month) & (ie[TYR] == year)]
        expense_by_cat = exp_month.groupby(TC)[A].sum().sort_values(ascending=False)
        need_want = exp_month.groupby(TNW)[A].sum()
    else:
        expense_by_cat = pd.Series(dtype=float)
        need_want = pd.Series(dtype=float)

    return dict(
        total_income=total_income, total_expense=total_expense, cash_flow=cash_flow,
        debt_total_remaining=debt_total_remaining, debt_monthly_payment=debt_monthly_payment,
        debt_paid_pct=debt_paid_pct, dti_ratio=dti_ratio,
        asset_total=asset_total, asset_ef=asset_ef, net_worth=net_worth,
        ef_essential=ef_essential, ef_months=ef_months, ef_target=ef_target, ef_current=ef_current,
        ef_remaining=ef_remaining, ef_progress=ef_progress, ef_months_covered=ef_months_covered,
        ef_status=ef_status, saving_month=saving_month, invest_month=invest_month,
        saving_all=saving_all, invest_all=invest_all, saving_rate=saving_rate, invest_rate=invest_rate,
        expense_by_cat=expense_by_cat, need_want=need_want,
    )


def compute_health_score(cur, prev):
    """0-100 composite score. Weighting: Cash Flow 20, Saving Rate 20, Emergency
    Fund 20, Debt 15, Net Worth Trend 15, Investment Rate 10 — all derived from
    real computed metrics (never hard-coded)."""
    def clamp(x, lo=0.0, hi=1.0):
        return max(lo, min(hi, x))

    ti = cur["total_income"]
    cf_ratio = (cur["cash_flow"] / ti) if ti else 0.0
    cash_flow_score = 20 * clamp(0.5 + cf_ratio)

    saving_score = 20 * clamp((cur["saving_rate"] + cur["invest_rate"]) / 0.30)

    ef_score = 20 * clamp(cur["ef_progress"])

    debt_score = 15 * clamp(1 - cur["dti_ratio"] / 0.50)

    nw_prev = prev["net_worth"]
    nw_cur = cur["net_worth"]
    if nw_prev:
        nw_growth = (nw_cur - nw_prev) / abs(nw_prev)
    else:
        nw_growth = 1.0 if nw_cur > 0 else 0.0
    networth_score = 15 * clamp(0.5 + nw_growth * 5)

    invest_score = 10 * clamp(cur["invest_rate"] / 0.15)

    total = cash_flow_score + saving_score + ef_score + debt_score + networth_score + invest_score
    total = round(clamp(total, 0, 100), 1)

    if total >= 80:
        status, badge = "🟢 GOOD / ດີ", "badge-good"
    elif total >= 60:
        status, badge = "🟡 WARNING / ເຕືອນ", "badge-warn"
    else:
        status, badge = "🔴 NEED ATTENTION / ຕ້ອງປັບປຸງ", "badge-bad"

    return dict(score=total, status=status, badge=badge,
                breakdown={"Cash Flow": cash_flow_score, "Saving+Invest Rate": saving_score,
                           "Emergency Fund": ef_score, "Debt": debt_score,
                           "Net Worth Trend": networth_score, "Investment Rate": invest_score})


def compute_cash_flow_table(dfs, year, start_cash):
    ie = dfs.get("income_expense", pd.DataFrame(columns=IE_COLS))
    A, TY, TNW, TM, TYR = ("Amount / ຈຳນວນເງິນ", "Type / ປະເພດ", "Need_Want / ຈຳເປັນ-ຢາກໄດ້",
                            "Month / ເດືອນ", "Year / ປີ")
    rows = []
    beginning = start_cash
    for m in range(1, 13):
        income = sumifs(ie, A, **{TY: "Income", TM: m, TYR: year})
        expense = sumifs(ie, A, **{TY: "Expense", TM: m, TYR: year})
        net = income - expense
        saving = sumifs(ie, A, **{TY: "Expense", TNW: "Saving", TM: m, TYR: year})
        invest = sumifs(ie, A, **{TY: "Expense", TNW: "Investment", TM: m, TYR: year})
        ending = beginning + net
        rows.append({"Month": LAO_MONTHS[m - 1], "Beginning Cash": beginning, "Income": income,
                      "Expense": expense, "Net Cash Flow": net, "Saving": saving, "Investment": invest,
                      "Ending Cash": ending})
        beginning = ending
    return pd.DataFrame(rows)


def compute_monthly_report(dfs, year):
    ie = dfs.get("income_expense", pd.DataFrame(columns=IE_COLS))
    A, TY, TC, TNW, TM, TYR = ("Amount / ຈຳນວນເງິນ", "Type / ປະເພດ", "Category / ໝວດ",
                               "Need_Want / ຈຳເປັນ-ຢາກໄດ້", "Month / ເດືອນ", "Year / ປີ")
    rows = []
    for m in range(1, 13):
        income = sumifs(ie, A, **{TY: "Income", TM: m, TYR: year})
        expense = sumifs(ie, A, **{TY: "Expense", TM: m, TYR: year})
        cashflow = income - expense
        saving = sumifs(ie, A, **{TY: "Expense", TNW: "Saving", TM: m, TYR: year})
        invest = sumifs(ie, A, **{TY: "Expense", TNW: "Investment", TM: m, TYR: year})
        debt_pay = sumifs(ie, A, **{TY: "Expense", TC: "Debt Payment", TM: m, TYR: year})
        saving_rate = (saving / income) if income else 0.0
        invest_rate = (invest / income) if income else 0.0
        rows.append({"Month": LAO_MONTHS[m - 1], "Income": income, "Expense": expense, "Cash Flow": cashflow,
                      "Saving": saving, "Investment": invest, "Debt Payment": debt_pay,
                      "Saving Rate": saving_rate, "Investment Rate": invest_rate})
    return pd.DataFrame(rows)


# ============================================================================
# 5. EXPORT — write edited data back into the ORIGINAL workbook (keeps formulas)
# ============================================================================
def _set(ws, row, col, value):
    """openpyxl's ws.cell(row, col, value=None) silently NO-OPS when value is
    None (it only assigns when value is not None) — so it can never be used to
    clear a cell. Always set .value explicitly instead (fixes ghost leftover
    data surviving an export after rows are edited/removed)."""
    cell = ws.cell(row=row, column=col)
    cell.value = value
    return cell


def _clear_range(ws, row_start, row_end, col_start, col_end):
    for r in range(row_start, row_end + 1):
        for c in range(col_start, col_end + 1):
            _set(ws, r, c, None)


def _safe(v):
    if v is None:
        return None
    if isinstance(v, float) and np.isnan(v):
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    return v


def build_export_bytes(base_bytes, dfs, selected_year, selected_month, start_cash):
    wb = load_workbook(io.BytesIO(base_bytes), data_only=False)

    # ---- 02_Income_Expense ----
    ws = wb[SH_IE]
    df = dfs["income_expense"]
    _clear_range(ws, IE_HEADER_ROW + 1, max(ws.max_row, IE_HEADER_ROW + len(df) + 5), 1, len(IE_COLS))
    for i, (_, row) in enumerate(df.iterrows()):
        r = IE_HEADER_ROW + 1 + i
        for j, col in enumerate(IE_COLS):
            val = row[col]
            if col == "Date / ວັນທີ" and isinstance(val, pd.Timestamp):
                val = val.to_pydatetime()
            _set(ws, r, j + 1, _safe(val))
    n2 = max(len(df), 1)
    last2 = IE_HEADER_ROW + n2
    for name, letter in [("TxnDate", "A"), ("TxnType", "B"), ("TxnCat", "C"), ("TxnAcc", "E"),
                          ("TxnNW", "F"), ("TxnAmount", "G"), ("TxnMonth", "H"), ("TxnYear", "I")]:
        if name in wb.defined_names:
            wb.defined_names[name].attr_text = f"'{SH_IE}'!${letter}${IE_HEADER_ROW + 1}:${letter}${last2}"

    # ---- 04_Emergency_Fund (only inputs A3 / B3) ----
    ws = wb[SH_EF]
    ef_row = dfs["ef"].iloc[0]
    _set(ws, 3, 1, _safe(float(ef_row["Monthly Essential Expense / ລາຍຈ່າຍຈຳເປັນຕໍ່ເດືອນ"])))
    _set(ws, 3, 2, _safe(float(ef_row["Target Months / ເປົ້າໝາຍ (ເດືອນ)"])))

    # ---- 05_Debt ----
    ws = wb[SH_DEBT]
    df = dfs["debt"]
    _clear_range(ws, DEBT_HEADER_ROW + 1, max(ws.max_row, DEBT_HEADER_ROW + len(df) + 5), 1, len(DEBT_COLS))
    for i, (_, row) in enumerate(df.iterrows()):
        r = DEBT_HEADER_ROW + 1 + i
        for j, col in enumerate(DEBT_COLS):
            if col == "Remaining Principal / ຄົງເຫຼືອ":
                _set(ws, r, j + 1, f'=IF(D{r}="","",D{r}-E{r})')
                continue
            if col == "Status / ສະຖານະ":
                _set(ws, r, j + 1,
                     (f'=IF(D{r}="","",IF(F{r}<=0,"✅ PAID / ຈ່າຍໝົດ",'
                      f'IF(AND(I{r}<>"",I{r}<TODAY()),"⚠ OVERDUE / ເກີນກຳນົດ",'
                      f'"🔵 ACTIVE / ດຳເນີນຢູ່")))'))
                continue
            val = row[col]
            if isinstance(val, pd.Timestamp):
                val = val.to_pydatetime()
            _set(ws, r, j + 1, _safe(val))
    n5 = max(len(df), 1)
    last5 = DEBT_HEADER_ROW + n5
    ws["B37"] = f"=SUM(F{DEBT_HEADER_ROW+1}:F{last5})"
    ws["B38"] = f"=SUM(H{DEBT_HEADER_ROW+1}:H{last5})"
    ws["B41"] = f"=IFERROR(SUM(E{DEBT_HEADER_ROW+1}:E{last5})/SUM(D{DEBT_HEADER_ROW+1}:D{last5}),0)"

    # ---- 06_Assets ----
    ws = wb[SH_ASSET]
    df = dfs["assets"]
    _clear_range(ws, ASSET_HEADER_ROW + 1, max(ws.max_row, ASSET_HEADER_ROW + len(df) + 5), 1, len(ASSET_COLS))
    for i, (_, row) in enumerate(df.iterrows()):
        r = ASSET_HEADER_ROW + 1 + i
        for j, col in enumerate(ASSET_COLS):
            val = row[col]
            if isinstance(val, pd.Timestamp):
                val = val.to_pydatetime()
            _set(ws, r, j + 1, _safe(val))
    n6 = max(len(df), 1)
    last6 = ASSET_HEADER_ROW + n6
    ws["B54"] = f"=SUMIFS($F${ASSET_HEADER_ROW+1}:$F${last6},$C${ASSET_HEADER_ROW+1}:$C${last6},A54)"
    ws["B60"] = f"=SUM(F{ASSET_HEADER_ROW+1}:F{last6})"

    # ---- 08_Saving_Investment allocation log ----
    ws = wb[SH_SI]
    df = dfs["saving_log"]
    _clear_range(ws, SI_LOG_HEADER_ROW + 1, max(ws.max_row, SI_LOG_HEADER_ROW + len(df) + 5), 1, len(SI_LOG_COLS))
    for i, (_, row) in enumerate(df.iterrows()):
        r = SI_LOG_HEADER_ROW + 1 + i
        for j, col in enumerate(SI_LOG_COLS):
            val = row[col]
            if isinstance(val, pd.Timestamp):
                val = val.to_pydatetime()
            _set(ws, r, j + 1, _safe(val))

    # ---- 10_Settings ----
    ws = wb[SH_SET]
    df = dfs["settings"]
    _clear_range(ws, SET_HEADER_ROW + 1, max(ws.max_row, SET_HEADER_ROW + len(df) + 5), 1, len(SET_COLS))
    for i, (_, row) in enumerate(df.iterrows()):
        r = SET_HEADER_ROW + 1 + i
        for j, col in enumerate(SET_COLS):
            if col == "_spacer_":
                continue
            _set(ws, r, j + 1, _safe(row[col]))

    # ---- Selectors & starting cash ----
    wb[SH_DASH]["D3"] = int(selected_year)
    wb[SH_DASH]["D4"] = int(selected_month)
    wb[SH_CF]["B5"] = _safe(float(start_cash))

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ============================================================================
# 6. UI HELPERS
# ============================================================================
def fmt_money(x):
    try:
        return f"{x:,.0f} ₭"
    except Exception:
        return str(x)


def fmt_pct(x):
    try:
        return f"{x*100:,.1f}%"
    except Exception:
        return str(x)


def mom_badge(diff):
    if diff > 0:
        return "badge-good", f"▲ {fmt_money(diff)}"
    if diff < 0:
        return "badge-bad", f"▼ {fmt_money(abs(diff))}"
    return "badge-warn", "— No change"


def metric_card_mom(label, icon, cur_val, prev_val, higher_is_better=True, is_status=False):
    """KPI card with current value + vs-previous-month diff/% + status badge."""
    diff = cur_val - prev_val
    pct = (diff / abs(prev_val) * 100) if prev_val else None
    good = (diff >= 0) if higher_is_better else (diff <= 0)
    badge_cls = "badge-good" if good else ("badge-warn" if diff == 0 else "badge-bad")
    arrow = "▲" if diff > 0 else ("▼" if diff < 0 else "—")
    pct_txt = f" ({pct:+.1f}%)" if pct is not None else ""
    st.markdown(
        f"""<div class="metric-card">
                <div class="mc-label">{icon} {label}</div>
                <div class="mc-value">{fmt_money(cur_val)}</div>
                <div class="mc-sub">Prev: {fmt_money(prev_val)}</div>
                <div class="mc-badge {badge_cls}">{arrow} {fmt_money(abs(diff))}{pct_txt}</div>
            </div>""",
        unsafe_allow_html=True,
    )


def metric_card(label, value, sub=None, icon="", positive=None):
    sub_html = ""
    if sub:
        cls = "mc-pos" if positive is True else ("mc-neg" if positive is False else "")
        sub_html = f'<div class="mc-sub {cls}">{sub}</div>'
    st.markdown(
        f"""<div class="metric-card">
                <div class="mc-label">{icon} {label}</div>
                <div class="mc-value">{value}</div>
                {sub_html}
            </div>""",
        unsafe_allow_html=True,
    )


def section_title(text):
    st.markdown(f'<div class="section-title">{text}</div>', unsafe_allow_html=True)


def empty_state(msg="💡 ກະລຸນາເລືອກຂໍ້ມູນ ຫຼື ອັບໂຫຼດໄຟລ໌ Excel"):
    st.info(msg)


def plotly_theme(fig, title=None, height=360):
    fig.update_layout(
        template="plotly_dark",
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Inter, sans-serif", color="#e7f6f2"),
        title=title,
        height=height,
        margin=dict(l=10, r=10, t=50 if title else 20, b=10),
        legend=dict(bgcolor="rgba(0,0,0,0)"),
    )
    return fig


# ============================================================================
# 7. SESSION STATE / DATA LOADING
# ============================================================================
def init_state_from_bytes(file_bytes, filename):
    try:
        dfs = load_workbook_data(file_bytes)
    except Exception as e:
        st.error(f"❌ Could not read this Excel file: {e}")
        st.stop()
    st.session_state.base_bytes = file_bytes
    st.session_state.file_name = filename
    st.session_state.df_ie = dfs["income_expense"]
    st.session_state.df_debt = dfs["debt"]
    st.session_state.df_assets = dfs["assets"]
    st.session_state.df_ef = dfs["ef"]
    st.session_state.df_silog = dfs["saving_log"]
    st.session_state.df_settings = dfs["settings"]
    st.session_state.start_cash = dfs["start_cash"]
    st.session_state.loaded = True


st.sidebar.markdown("## 💰 Finance Dashboard")
st.sidebar.caption("Excel-linked · Premium Dark Glassmorphic UI")

uploaded = st.sidebar.file_uploader("📂 Upload Excel File (.xlsx)", type=["xlsx"])

if uploaded is not None and st.session_state.get("file_name") != uploaded.name:
    init_state_from_bytes(uploaded.read(), uploaded.name)
elif not st.session_state.get("loaded"):
    if os.path.exists(DEFAULT_FILE):
        with open(DEFAULT_FILE, "rb") as f:
            init_state_from_bytes(f.read(), DEFAULT_FILE)
    else:
        st.info("👋 Upload your **Personal_Finance_Dashboard - Year - Month.xlsx** file "
                "from the sidebar to get started.")
        st.stop()

dfs = {
    "income_expense": st.session_state.df_ie,
    "debt": st.session_state.df_debt,
    "assets": st.session_state.df_assets,
    "ef": st.session_state.df_ef,
    "saving_log": st.session_state.df_silog,
    "settings": st.session_state.df_settings,
}

set_df = st.session_state.df_settings


def _opts(col):
    if set_df is None or set_df.empty or col not in set_df.columns:
        return []
    return sorted([v for v in set_df[col].dropna().unique().tolist() if str(v).strip() != ""])


years_list = _opts("Years / ປີ") or [2025.0, 2026.0, 2027.0]
years_list = sorted({int(y) for y in years_list})
income_cats = _opts("Income Categories / ໝວດລາຍຮັບ")
expense_cats = _opts("Expense Categories / ໝວດລາຍຈ່າຍ")
all_cats = _opts("All Categories (Income+Expense) — used by Category dropdown") or sorted(set(income_cats + expense_cats))
accounts_list = _opts("Accounts / ບັນຊີ")
need_want_list = _opts("Need_Want / ຈຳເປັນ/ຢາກໄດ້")
asset_cats = _opts("Asset Categories / ໝວດຊັບສິນ")
liquidity_list = _opts("Liquidity / ສະພາບຄ່ອງ")
debt_status_list = _opts("Debt Status / ສະຖານະໜີ້ສິນ")
saving_type_list = _opts("Saving/Investment Type / ປະເພດອອມ/ລົງທຶນ") or ["Saving", "Investment"]
saving_cat_list = _opts("Saving Category / ໝວດການອອມ")

# ---- sidebar filters ----
st.sidebar.markdown("---")
st.sidebar.markdown("### 🗓️ Period Filter")
today = date.today()
default_year = today.year if today.year in years_list else (years_list[-1] if years_list else today.year)
sel_year = st.sidebar.selectbox("ປີ (Year)", years_list,
                                 index=years_list.index(default_year) if default_year in years_list else 0)
sel_month = st.sidebar.selectbox("ເດືອນ (Month)", list(range(1, 13)),
                                  index=min(today.month, 12) - 1,
                                  format_func=lambda m: f"{m:02d} — {LAO_MONTHS[m-1]}")
prev_year, prev_month = prev_period(sel_year, sel_month)

st.sidebar.markdown("---")
st.sidebar.markdown("### 💵 Starting Cash Balance")
st.session_state.start_cash = st.sidebar.number_input(
    "Beginning cash (Month 1) / ເງິນສົດຕົ້ນປີ", min_value=0.0,
    value=float(st.session_state.start_cash), step=100000.0, format="%.0f",
)

st.sidebar.markdown("---")
st.sidebar.markdown("### 🧭 Navigation")
NAV_OPTIONS = [
    "📊 Executive Overview",
    "💵 Transactions",
    "💳 Debt & Assets",
    "🛟 Emergency Fund",
    "📈 Saving & Investment",
    "📅 Monthly Report",
    "⚙️ Settings",
]
page = st.sidebar.radio("Go to", NAV_OPTIONS, label_visibility="collapsed")

st.sidebar.markdown("---")

# ============================================================================
# 8. TITLE
# ============================================================================
st.markdown("# 📊 Personal Finance Dashboard")
st.caption(f"ຕິດຕາມສະຖານະການເງິນສ່ວນບຸກຄົນ · Currency: **LAK (₭)** &nbsp;|&nbsp; "
           f"Period: **{LAO_MONTHS[sel_month-1]} / {sel_year}**")

# ============================================================================
# PAGE — 📊 EXECUTIVE OVERVIEW
# ============================================================================
if page == "📊 Executive Overview":
    cur = compute_dashboard(dfs, sel_year, sel_month)
    prev = compute_dashboard(dfs, prev_year, prev_month)
    health = compute_health_score(cur, prev)

    hc1, hc2 = st.columns([2, 1])
    with hc1:
        st.markdown(
            f"""<div class="hero-card">
                    <div class="hc-label">💎 Net Worth / ມູນຄ່າສຸດທິ</div>
                    <div class="hc-value">{fmt_money(cur['net_worth'])}</div>
                </div>""", unsafe_allow_html=True)
    with hc2:
        st.markdown(
            f"""<div class="hero-card">
                    <div class="hc-label">🏆 Financial Health Score</div>
                    <div class="hc-value">{health['score']} / 100</div>
                    <div class="mc-badge {health['badge']}">{health['status']}</div>
                </div>""", unsafe_allow_html=True)

    section_title("💠 KPI Cards (vs Previous Month)")
    r1c1, r1c2, r1c3, r1c4 = st.columns(4)
    with r1c1:
        metric_card_mom("Total Income", "💰", cur["total_income"], prev["total_income"], higher_is_better=True)
    with r1c2:
        metric_card_mom("Total Expense", "💸", cur["total_expense"], prev["total_expense"], higher_is_better=False)
    with r1c3:
        metric_card_mom("Cash Flow", "💵", cur["cash_flow"], prev["cash_flow"], higher_is_better=True)
    with r1c4:
        metric_card_mom("Emergency Fund", "🛟", cur["ef_current"], prev["ef_current"], higher_is_better=True)

    r2c1, r2c2, r2c3, r2c4 = st.columns(4)
    with r2c1:
        metric_card_mom("Total Debt", "💳", cur["debt_total_remaining"], prev["debt_total_remaining"],
                         higher_is_better=False)
    with r2c2:
        metric_card_mom("Total Assets", "🏦", cur["asset_total"], prev["asset_total"], higher_is_better=True)
    with r2c3:
        metric_card_mom("Net Worth", "💎", cur["net_worth"], prev["net_worth"], higher_is_better=True)
    with r2c4:
        metric_card_mom("Saving & Investment", "📈", cur["saving_month"] + cur["invest_month"],
                         prev["saving_month"] + prev["invest_month"], higher_is_better=True)

    section_title("📈 Charts")
    cc1, cc2 = st.columns(2)
    with cc1:
        if len(cur["expense_by_cat"]) > 0:
            fig = go.Figure(go.Pie(
                labels=cur["expense_by_cat"].index, values=cur["expense_by_cat"].values, hole=0.6,
                marker=dict(colors=CHART_PALETTE, line=dict(color="#0f172a", width=2)),
                textinfo="label+percent",
            ))
            plotly_theme(fig, title="Expense by Category")
            st.plotly_chart(fig, use_container_width=True)
        else:
            empty_state("No expense transactions for this period yet.")
    with cc2:
        if len(cur["need_want"]) > 0:
            fig = go.Figure(go.Pie(
                labels=cur["need_want"].index, values=cur["need_want"].values, hole=0.6,
                marker=dict(colors=[C_EMERALD, C_ORANGE, C_BLUE, C_RED], line=dict(color="#0f172a", width=2)),
                textinfo="label+percent",
            ))
            plotly_theme(fig, title="Need vs Want")
            st.plotly_chart(fig, use_container_width=True)
        else:
            empty_state("No Need/Want tagged expenses for this period yet.")

    cc3, cc4 = st.columns(2)
    with cc3:
        gauge = go.Figure(go.Indicator(
            mode="gauge+number", value=round(cur["ef_progress"] * 100, 1), number={"suffix": "%"},
            title={"text": "Emergency Fund Progress"},
            gauge={"axis": {"range": [0, 100]}, "bar": {"color": C_EMERALD},
                   "bgcolor": "rgba(255,255,255,0.05)",
                   "steps": [{"range": [0, 50], "color": "rgba(231,111,81,0.25)"},
                             {"range": [50, 75], "color": "rgba(244,169,97,0.25)"},
                             {"range": [75, 100], "color": "rgba(2,195,154,0.25)"}]},
        ))
        plotly_theme(gauge, height=320)
        st.plotly_chart(gauge, use_container_width=True)
    with cc4:
        hgauge = go.Figure(go.Indicator(
            mode="gauge+number", value=health["score"],
            title={"text": "Financial Health Score"},
            gauge={"axis": {"range": [0, 100]}, "bar": {"color": C_TEAL},
                   "bgcolor": "rgba(255,255,255,0.05)",
                   "steps": [{"range": [0, 60], "color": "rgba(231,111,81,0.25)"},
                             {"range": [60, 80], "color": "rgba(244,169,97,0.25)"},
                             {"range": [80, 100], "color": "rgba(2,195,154,0.25)"}]},
        ))
        plotly_theme(hgauge, height=320)
        st.plotly_chart(hgauge, use_container_width=True)

    section_title("🔄 Cash Flow Trend")
    cf_table = compute_cash_flow_table(dfs, sel_year, st.session_state.start_cash)
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=cf_table["Month"], y=cf_table["Income"], name="Income",
                              mode="lines", line=dict(color=C_EMERALD, width=3), fill="tozeroy",
                              fillcolor="rgba(2,195,154,0.15)"))
    fig.add_trace(go.Scatter(x=cf_table["Month"], y=cf_table["Expense"], name="Expense",
                              mode="lines", line=dict(color=C_RED, width=3), fill="tozeroy",
                              fillcolor="rgba(231,111,81,0.12)"))
    fig.add_trace(go.Scatter(x=cf_table["Month"], y=cf_table["Ending Cash"], name="Ending Cash",
                              mode="lines+markers", line=dict(color=C_BLUE, width=2, dash="dot")))
    plotly_theme(fig, height=380)
    st.plotly_chart(fig, use_container_width=True)

    section_title("💳 Debt Progress")
    debt_df = dfs["debt"]
    if debt_df is not None and not debt_df.empty:
        paid = debt_df["Principal Paid / ຊຳລະແລ້ວ"]
        remaining = debt_df["Original Principal / ຕົ້ນທຶນເດີມ"] - paid
        fig = go.Figure()
        fig.add_trace(go.Bar(y=debt_df["Debt Name / ຊື່ໜີ້ສິນ"], x=paid, name="Paid",
                              orientation="h", marker_color=C_EMERALD))
        fig.add_trace(go.Bar(y=debt_df["Debt Name / ຊື່ໜີ້ສິນ"], x=remaining, name="Remaining",
                              orientation="h", marker_color=C_RED))
        fig.update_layout(barmode="stack")
        plotly_theme(fig, height=max(300, 60 * len(debt_df)))
        st.plotly_chart(fig, use_container_width=True)
    else:
        empty_state("No debt records yet.")

    with st.expander("🧮 How the Financial Health Score is calculated"):
        bd = health["breakdown"]
        for k, v in bd.items():
            st.write(f"- **{k}**: {v:.1f} pts")
        st.caption("Score is recomputed live from your real transactions, debt, assets, and "
                   "emergency-fund data — nothing here is hard-coded.")

# ============================================================================
# PAGE — 💵 TRANSACTIONS
# ============================================================================
elif page == "💵 Transactions":
    section_title("💵 Income & Expense Transaction Log / ບັນທຶກທຸລະກຳ")
    st.caption("Double-click any cell to edit. Use the **+** row at the bottom to add a new transaction, "
               "or select a row and press delete to remove it.")

    df_ie_current = st.session_state.df_ie
    if df_ie_current is None:
        empty_state()
        df_ie_current = pd.DataFrame(columns=IE_COLS)

    edited_ie = st.data_editor(
        df_ie_current,
        num_rows="dynamic",
        use_container_width=True,
        height=460,
        column_config={
            "Date / ວັນທີ": st.column_config.DateColumn("Date", format="YYYY-MM-DD"),
            "Type / ປະເພດ": st.column_config.SelectboxColumn("Type", options=["Income", "Expense"]),
            "Category / ໝວດ": st.column_config.SelectboxColumn("Category", options=all_cats or None),
            "Description / ລາຍລະອຽດ": st.column_config.TextColumn("Description"),
            "Account / ບັນຊີ": st.column_config.SelectboxColumn("Account", options=accounts_list or None),
            "Need_Want / ຈຳເປັນ-ຢາກໄດ້": st.column_config.SelectboxColumn("Need/Want/Saving/Invest",
                                                                          options=need_want_list or None),
            "Amount / ຈຳນວນເງິນ": st.column_config.NumberColumn("Amount (₭)", format="%.0f"),
            "Month / ເດືອນ": st.column_config.NumberColumn("Month", min_value=1, max_value=12, step=1),
            "Year / ປີ": st.column_config.NumberColumn("Year", step=1),
            "Note / ໝາຍເຫດ": st.column_config.TextColumn("Note"),
        },
        key="editor_ie",
    )
    edited_ie = edited_ie.copy() if edited_ie is not None else pd.DataFrame(columns=IE_COLS)
    if "Date / ວັນທີ" in edited_ie.columns and not edited_ie.empty:
        dts = pd.to_datetime(edited_ie["Date / ວັນທີ"], errors="coerce")
        edited_ie["Month / ເດືອນ"] = np.where(dts.notna(), dts.dt.month, edited_ie["Month / ເດືອນ"])
        edited_ie["Year / ປີ"] = np.where(dts.notna(), dts.dt.year, edited_ie["Year / ປີ"])
    edited_ie["Amount / ຈຳນວນເງິນ"] = pd.to_numeric(edited_ie.get("Amount / ຈຳນວນເງິນ"), errors="coerce").fillna(0.0)
    st.session_state.df_ie = edited_ie
    dfs["income_expense"] = edited_ie

    m2 = compute_dashboard(dfs, sel_year, sel_month)
    q1, q2, q3 = st.columns(3)
    with q1:
        metric_card("Income (selected period)", fmt_money(m2["total_income"]), icon="💰")
    with q2:
        metric_card("Expense (selected period)", fmt_money(m2["total_expense"]), icon="💸")
    with q3:
        metric_card("Net Cash Flow", fmt_money(m2["cash_flow"]), icon="🔄", positive=(m2["cash_flow"] >= 0))

    if edited_ie is not None and not edited_ie.empty:
        by_type = edited_ie[(edited_ie["Year / ປີ"] == sel_year) & (edited_ie["Month / ເດືອນ"] == sel_month)]
        if not by_type.empty:
            fig = px.bar(by_type.groupby("Type / ປະເພດ")["Amount / ຈຳນວນເງິນ"].sum().reset_index(),
                         x="Type / ປະເພດ", y="Amount / ຈຳນວນເງິນ", color="Type / ປະເພດ",
                         color_discrete_sequence=[C_EMERALD, C_RED])
            plotly_theme(fig, title="Income vs Expense (selected period)", height=320)
            st.plotly_chart(fig, use_container_width=True)
        else:
            empty_state("No transactions logged for this period yet.")
    else:
        empty_state("No transactions yet — add your first one above.")

# ============================================================================
# PAGE — 💳 DEBT & ASSETS
# ============================================================================
elif page == "💳 Debt & Assets":
    section_title("💳 Debt Tracker / ຕິດຕາມໜີ້ສິນ")
    debt_source = st.session_state.df_debt if st.session_state.df_debt is not None else pd.DataFrame(columns=DEBT_COLS)
    debt_view = debt_source.copy()
    if not debt_view.empty:
        debt_view["Remaining Principal / ຄົງເຫຼືອ"] = (
            debt_view["Original Principal / ຕົ້ນທຶນເດີມ"] - debt_view["Principal Paid / ຊຳລະແລ້ວ"])

    edited_debt = st.data_editor(
        debt_view,
        num_rows="dynamic",
        use_container_width=True,
        height=320,
        column_config={
            "Original Principal / ຕົ້ນທຶນເດີມ": st.column_config.NumberColumn("Original Principal (₭)", format="%.0f"),
            "Principal Paid / ຊຳລະແລ້ວ": st.column_config.NumberColumn("Principal Paid (₭)", format="%.0f"),
            "Remaining Principal / ຄົງເຫຼືອ": st.column_config.NumberColumn("Remaining (auto)", format="%.0f",
                                                                            disabled=True),
            "Interest Rate / ອັດຕາດອກເບ້ຍ": st.column_config.NumberColumn("Interest Rate", format="%.4f"),
            "Monthly Payment / ຊຳລະລາຍເດືອນ": st.column_config.NumberColumn("Monthly Payment (₭)", format="%.0f"),
            "Due Date / ວັນຄົບກຳນົດ": st.column_config.DateColumn("Due Date"),
            "Start Date / ວັນເລີ່ມ": st.column_config.DateColumn("Start Date"),
            "End Date / ວັນສິ້ນສຸດ": st.column_config.DateColumn("End Date"),
            "Status / ສະຖານະ": st.column_config.SelectboxColumn("Status", options=debt_status_list or None),
        },
        key="editor_debt",
    )
    edited_debt = edited_debt.copy() if edited_debt is not None else pd.DataFrame(columns=DEBT_COLS)
    if not edited_debt.empty:
        edited_debt["Original Principal / ຕົ້ນທຶນເດີມ"] = pd.to_numeric(
            edited_debt["Original Principal / ຕົ້ນທຶນເດີມ"], errors="coerce").fillna(0.0)
        edited_debt["Principal Paid / ຊຳລະແລ້ວ"] = pd.to_numeric(
            edited_debt["Principal Paid / ຊຳລະແລ້ວ"], errors="coerce").fillna(0.0)
        edited_debt["Remaining Principal / ຄົງເຫຼືອ"] = (
            edited_debt["Original Principal / ຕົ້ນທຶນເດີມ"] - edited_debt["Principal Paid / ຊຳລະແລ້ວ"])
        st.session_state.df_debt = edited_debt[DEBT_COLS]
    else:
        st.session_state.df_debt = pd.DataFrame(columns=DEBT_COLS)
    dfs["debt"] = st.session_state.df_debt

    section_title("🏦 Asset Tracker / ຕິດຕາມຊັບສິນ")
    asset_source = st.session_state.df_assets if st.session_state.df_assets is not None else pd.DataFrame(columns=ASSET_COLS)
    edited_assets = st.data_editor(
        asset_source,
        num_rows="dynamic",
        use_container_width=True,
        height=320,
        column_config={
            "Category / ໝວດ": st.column_config.SelectboxColumn("Category", options=asset_cats or None),
            "Purchase Date / ວັນຊື້": st.column_config.DateColumn("Purchase Date"),
            "Purchase Cost / ລາຄາຊື້": st.column_config.NumberColumn("Purchase Cost (₭)", format="%.0f"),
            "Current Value / ມູນຄ່າປັດຈຸບັນ": st.column_config.NumberColumn("Current Value (₭)", format="%.0f"),
            "Account / ບັນຊີ": st.column_config.SelectboxColumn("Account", options=accounts_list or None),
            "Liquidity / ສະພາບຄ່ອງ": st.column_config.SelectboxColumn("Liquidity", options=liquidity_list or None),
        },
        key="editor_assets",
    )
    edited_assets = edited_assets.copy() if edited_assets is not None else pd.DataFrame(columns=ASSET_COLS)
    if not edited_assets.empty:
        edited_assets["Current Value / ມູນຄ່າປັດຈຸບັນ"] = pd.to_numeric(
            edited_assets["Current Value / ມູນຄ່າປັດຈຸບັນ"], errors="coerce").fillna(0.0)
    st.session_state.df_assets = edited_assets
    dfs["assets"] = edited_assets

    m3 = compute_dashboard(dfs, sel_year, sel_month)
    r1, r2, r3 = st.columns(3)
    with r1:
        metric_card("Total Debt (Remaining)", fmt_money(m3["debt_total_remaining"]), icon="💳")
    with r2:
        metric_card("Total Assets", fmt_money(m3["asset_total"]), icon="🏦")
    with r3:
        metric_card("Net Worth", fmt_money(m3["net_worth"]), icon="📊", positive=(m3["net_worth"] >= 0))

    cc1, cc2 = st.columns(2)
    with cc1:
        if not edited_debt.empty:
            fig = go.Figure()
            fig.add_trace(go.Bar(y=edited_debt["Debt Name / ຊື່ໜີ້ສິນ"],
                                  x=edited_debt["Principal Paid / ຊຳລະແລ້ວ"],
                                  name="Paid", orientation="h", marker_color=C_EMERALD))
            fig.add_trace(go.Bar(y=edited_debt["Debt Name / ຊື່ໜີ້ສິນ"],
                                  x=edited_debt["Remaining Principal / ຄົງເຫຼືອ"],
                                  name="Remaining", orientation="h", marker_color=C_RED))
            fig.update_layout(barmode="stack")
            plotly_theme(fig, title="Debt Progress", height=max(300, 55 * len(edited_debt)))
            st.plotly_chart(fig, use_container_width=True)
        else:
            empty_state("No debt records yet — add one above.")
    with cc2:
        if not edited_assets.empty:
            by_cat = edited_assets.groupby("Category / ໝວດ")["Current Value / ມູນຄ່າປັດຈຸບັນ"].sum()
            fig = go.Figure(go.Pie(labels=by_cat.index, values=by_cat.values, hole=0.6,
                                    marker=dict(colors=CHART_PALETTE, line=dict(color="#0f172a", width=2)),
                                    textinfo="label+percent"))
            plotly_theme(fig, title="Assets by Category", height=max(300, 55 * len(edited_assets)))
            st.plotly_chart(fig, use_container_width=True)
        else:
            empty_state("No asset records yet — add one above.")

# ============================================================================
# PAGE — 🛟 EMERGENCY FUND
# ============================================================================
elif page == "🛟 Emergency Fund":
    section_title("🛟 Emergency Fund / ເງິນສຳຮອງສຸກເສີນ")
    ef_source = st.session_state.df_ef
    if ef_source is None or ef_source.empty:
        ef_source = pd.DataFrame([{"Monthly Essential Expense / ລາຍຈ່າຍຈຳເປັນຕໍ່ເດືອນ": 0.0,
                                    "Target Months / ເປົ້າໝາຍ (ເດືອນ)": 3.0}])
    ef_row = ef_source.iloc[0]

    ec1, ec2 = st.columns(2)
    with ec1:
        new_essential = st.number_input(
            "Monthly Essential Expense / ລາຍຈ່າຍຈຳເປັນຕໍ່ເດືອນ (₭)",
            min_value=0.0, value=float(ef_row["Monthly Essential Expense / ລາຍຈ່າຍຈຳເປັນຕໍ່ເດືອນ"]),
            step=100000.0, format="%.0f",
        )
    with ec2:
        new_months = st.number_input(
            "Target Months / ເປົ້າໝາຍ (ເດືອນ)", min_value=0.0,
            value=float(ef_row["Target Months / ເປົ້າໝາຍ (ເດືອນ)"]), step=1.0,
        )
    st.session_state.df_ef = pd.DataFrame([{
        "Monthly Essential Expense / ລາຍຈ່າຍຈຳເປັນຕໍ່ເດືອນ": new_essential,
        "Target Months / ເປົ້າໝາຍ (ເດືອນ)": new_months,
    }])
    dfs["ef"] = st.session_state.df_ef

    m4 = compute_dashboard(dfs, sel_year, sel_month)
    e1, e2, e3, e4 = st.columns(4)
    with e1:
        metric_card("Target Fund", fmt_money(m4["ef_target"]), icon="🎯")
    with e2:
        metric_card("Current Fund", fmt_money(m4["ef_current"]), icon="🛟")
    with e3:
        metric_card("Months Covered", f"{m4['ef_months_covered']:.1f}", icon="📆")
    with e4:
        metric_card("Status", m4["ef_status"], icon="📌")

    gauge = go.Figure(go.Indicator(
        mode="gauge+number", value=round(m4["ef_progress"] * 100, 1), number={"suffix": "%"},
        title={"text": "Progress / ຄວາມຄືບໜ້າ"},
        gauge={"axis": {"range": [0, 100]}, "bar": {"color": C_EMERALD},
               "bgcolor": "rgba(255,255,255,0.05)",
               "steps": [{"range": [0, 50], "color": "rgba(231,111,81,0.25)"},
                         {"range": [50, 75], "color": "rgba(244,169,97,0.25)"},
                         {"range": [75, 100], "color": "rgba(2,195,154,0.25)"}]},
    ))
    plotly_theme(gauge, height=320)
    st.plotly_chart(gauge, use_container_width=True)
    st.caption("💡 Current Fund is pulled automatically from **06_Assets** where "
               "Category = *Emergency Fund*. Edit that amount in the Debt & Assets page.")

# ============================================================================
# PAGE — 📈 SAVING & INVESTMENT
# ============================================================================
elif page == "📈 Saving & Investment":
    section_title("💰 Saving & Investment / ເງິນອອມ ແລະ ການລົງທຶນ")
    m4 = compute_dashboard(dfs, sel_year, sel_month)

    s1, s2, s3, s4 = st.columns(4)
    with s1:
        metric_card("Total Saving (all-time)", fmt_money(m4["saving_all"]), icon="💰")
    with s2:
        metric_card("Total Investment (all-time)", fmt_money(m4["invest_all"]), icon="📈")
    with s3:
        metric_card("Monthly Saving Rate", fmt_pct(m4["saving_rate"]), icon="🧮")
    with s4:
        metric_card("Monthly Investment Rate", fmt_pct(m4["invest_rate"]), icon="🧮")

    cc1, cc2 = st.columns(2)
    with cc1:
        g1 = go.Figure(go.Indicator(
            mode="gauge+number", value=round(m4["saving_rate"] * 100, 1), number={"suffix": "%"},
            title={"text": "Saving Rate (target 30%)"},
            gauge={"axis": {"range": [0, 50]}, "bar": {"color": C_EMERALD},
                   "bgcolor": "rgba(255,255,255,0.05)",
                   "threshold": {"line": {"color": C_GOLD, "width": 4}, "value": 30}},
        ))
        plotly_theme(g1, height=300)
        st.plotly_chart(g1, use_container_width=True)
    with cc2:
        g2 = go.Figure(go.Indicator(
            mode="gauge+number", value=round(m4["invest_rate"] * 100, 1), number={"suffix": "%"},
            title={"text": "Investment Rate (target 15%)"},
            gauge={"axis": {"range": [0, 30]}, "bar": {"color": C_BLUE},
                   "bgcolor": "rgba(255,255,255,0.05)",
                   "threshold": {"line": {"color": C_GOLD, "width": 4}, "value": 15}},
        ))
        plotly_theme(g2, height=300)
        st.plotly_chart(g2, use_container_width=True)

    st.markdown("---")
    st.markdown("##### 📒 Allocation Log / ບັນທຶກການຈັດສັນເງິນ")
    st.caption("Tracks *where* saving/investment cash was directed — not a second cash-flow entry.")
    silog_source = st.session_state.df_silog if st.session_state.df_silog is not None else pd.DataFrame(columns=SI_LOG_COLS)
    edited_silog = st.data_editor(
        silog_source,
        num_rows="dynamic",
        use_container_width=True,
        height=280,
        column_config={
            "Date / ວັນທີ": st.column_config.DateColumn("Date"),
            "Type / ປະເພດ": st.column_config.SelectboxColumn("Type", options=saving_type_list or None),
            "Category / ໝວດ": st.column_config.SelectboxColumn("Category", options=saving_cat_list or None),
            "Amount / ຈຳນວນເງິນ": st.column_config.NumberColumn("Amount (₭)", format="%.0f"),
        },
        key="editor_silog",
    )
    edited_silog = edited_silog.copy() if edited_silog is not None else pd.DataFrame(columns=SI_LOG_COLS)
    if not edited_silog.empty:
        edited_silog["Amount / ຈຳນວນເງິນ"] = pd.to_numeric(edited_silog["Amount / ຈຳນວນເງິນ"], errors="coerce").fillna(0.0)
    st.session_state.df_silog = edited_silog
    dfs["saving_log"] = edited_silog
    if edited_silog.empty:
        empty_state("No saving/investment allocations logged yet — add one above.")

# ============================================================================
# PAGE — 📅 MONTHLY REPORT
# ============================================================================
elif page == "📅 Monthly Report":
    section_title(f"📅 Monthly Financial Report — {sel_year}")
    report = compute_monthly_report(dfs, sel_year)

    if report is not None and not report.empty:
        display = report.copy()
        for c in ["Income", "Expense", "Cash Flow", "Saving", "Investment", "Debt Payment"]:
            display[c] = display[c].map(fmt_money)
        for c in ["Saving Rate", "Investment Rate"]:
            display[c] = report[c].map(fmt_pct)
        st.dataframe(display, use_container_width=True, height=460, hide_index=True)

        section_title("📊 Annual Summary")
        best_income_row = report.loc[report["Income"].idxmax()]
        worst_cf_row = report.loc[report["Cash Flow"].idxmin()]
        highest_exp_row = report.loc[report["Expense"].idxmax()]
        a1, a2, a3, a4 = st.columns(4)
        with a1:
            metric_card("Best Income Month", f"{best_income_row['Month']} — {fmt_money(best_income_row['Income'])}", icon="🏆")
        with a2:
            metric_card("Highest Expense Month", f"{highest_exp_row['Month']} — {fmt_money(highest_exp_row['Expense'])}", icon="💸")
        with a3:
            metric_card("Weakest Cash Flow Month", f"{worst_cf_row['Month']} — {fmt_money(worst_cf_row['Cash Flow'])}", icon="⚠️")
        with a4:
            metric_card("Avg Monthly Expense", fmt_money(report["Expense"].mean()), icon="📉")

        fig = go.Figure()
        fig.add_trace(go.Scatter(x=report["Month"], y=report["Income"], name="Income",
                                  mode="lines+markers", line=dict(color=C_EMERALD, width=3)))
        fig.add_trace(go.Scatter(x=report["Month"], y=report["Expense"], name="Expense",
                                  mode="lines+markers", line=dict(color=C_RED, width=3)))
        fig.add_trace(go.Bar(x=report["Month"], y=report["Cash Flow"], name="Cash Flow",
                              marker_color="rgba(2,195,154,0.35)"))
        plotly_theme(fig, title="Income / Expense / Cash Flow Trend", height=380)
        st.plotly_chart(fig, use_container_width=True)

        fig2 = go.Figure()
        fig2.add_trace(go.Bar(x=report["Month"], y=report["Saving"], name="Saving", marker_color=C_EMERALD))
        fig2.add_trace(go.Bar(x=report["Month"], y=report["Investment"], name="Investment", marker_color=C_BLUE))
        fig2.add_trace(go.Bar(x=report["Month"], y=report["Debt Payment"], name="Debt Payment", marker_color=C_RED))
        fig2.update_layout(barmode="group")
        plotly_theme(fig2, title="Saving vs Investment vs Debt Payment", height=380)
        st.plotly_chart(fig2, use_container_width=True)

        annual = pd.DataFrame({
            "Category": ["Income", "Expense", "Saving", "Investment", "Debt Payment"],
            "Annual Total": [report["Income"].sum(), report["Expense"].sum(), report["Saving"].sum(),
                              report["Investment"].sum(), report["Debt Payment"].sum()],
        })
        fig3 = go.Figure(go.Bar(x=annual["Category"], y=annual["Annual Total"],
                                 marker_color=CHART_PALETTE[:len(annual)]))
        plotly_theme(fig3, title=f"Annual Breakdown — {sel_year}", height=360)
        st.plotly_chart(fig3, use_container_width=True)
    else:
        empty_state("No transactions recorded for this year yet.")

    cur = compute_dashboard(dfs, sel_year, sel_month)
    st.markdown("##### 📊 Snapshot at selected period")
    n1, n2, n3 = st.columns(3)
    with n1:
        metric_card("Total Debt (current)", fmt_money(cur["debt_total_remaining"]), icon="💳")
    with n2:
        metric_card("Total Assets (current)", fmt_money(cur["asset_total"]), icon="🏦")
    with n3:
        metric_card("Net Worth (current)", fmt_money(cur["net_worth"]), icon="📊")

# ============================================================================
# PAGE — ⚙️ SETTINGS
# ============================================================================
elif page == "⚙️ Settings":
    section_title("⚙️ Settings — Dropdown Lists & Lookup Tables")
    st.caption("These lists power the dropdown menus used throughout the app "
               "(categories, accounts, statuses, etc.). Do not reorder Years / Month columns.")
    settings_source = st.session_state.df_settings if st.session_state.df_settings is not None else pd.DataFrame(columns=SET_COLS)
    settings_view = settings_source.drop(columns=["_spacer_"], errors="ignore")
    edited_settings = st.data_editor(
        settings_view,
        num_rows="dynamic",
        use_container_width=True,
        height=520,
        key="editor_settings",
    )
    edited_settings = edited_settings.copy() if edited_settings is not None else pd.DataFrame(
        columns=[c for c in SET_COLS if c != "_spacer_"])
    if "_spacer_" not in edited_settings.columns:
        edited_settings["_spacer_"] = None
    st.session_state.df_settings = edited_settings[SET_COLS]
    dfs["settings"] = st.session_state.df_settings
    if settings_view.empty:
        empty_state("Settings lists are empty — add categories/accounts above to power the dropdowns.")

# ============================================================================
# 9. SAVE / EXPORT (sidebar)
# ============================================================================
st.sidebar.markdown("### 💾 Save & Export")
try:
    export_bytes = build_export_bytes(
        st.session_state.base_bytes,
        {
            "income_expense": st.session_state.df_ie,
            "debt": st.session_state.df_debt,
            "assets": st.session_state.df_assets,
            "ef": st.session_state.df_ef,
            "saving_log": st.session_state.df_silog,
            "settings": st.session_state.df_settings,
        },
        sel_year, sel_month, st.session_state.start_cash,
    )
    st.sidebar.download_button(
        "💾 ບັນທຶກ/ດາວໂຫລດ Excel",
        data=export_bytes,
        file_name=f"Personal_Finance_Dashboard_{sel_year}_{sel_month:02d}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
    st.sidebar.caption("✅ All formulas & named ranges (Dashboard KPIs, Net Worth, Monthly Report) "
                       "recalculate automatically when the file is opened in Excel.")
except Exception as e:
    st.sidebar.error(f"Export failed: {e}")

st.sidebar.markdown("---")
st.sidebar.caption("Built with Streamlit · Pandas · Plotly · Openpyxl")

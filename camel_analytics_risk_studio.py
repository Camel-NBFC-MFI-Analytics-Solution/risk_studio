# =====================================================================
#  Camel NBFC Analytics - Risk Analytics Studio (Streamlit)
#  Developed by camel_nbfc_analytics_solution
# ---------------------------------------------------------------------
#  Upload-only risk analytics. NO database connection is used.
#  The user uploads a CSV / Excel file, maps columns (auto-detected),
#  and gets: KPI summary, colour charts and a downloadable Excel report.
#
#  Modules (tabs):
#     1. Home & Data Formats      5. Non-Starter
#     2. Static Pool (Vintage)    6. Fraud EWS
#     3. Roll Rate                7. PAR & Bucket Health
#     4. QMA                      8. Collection Efficiency
#
#  Layout : full-width, website-style (top nav bar + hero + footer)
#  Install: pip install streamlit pandas numpy plotly openpyxl
#  Run    : streamlit run camel_risk_analytics_app.py --server.port 8502
#  Theme  : keep .streamlit\config.toml in the same folder (optional)
# =====================================================================

import io
import re
from datetime import date, datetime

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ---------------------------------------------------------------------
# 1. BRANDING  (edit here only)
# ---------------------------------------------------------------------
APP_NAME = "Camel NBFC Analytics"
APP_SUB = "Risk Analytics Studio"
DEVELOPER = "camel_nbfc_analytics_solution"
CONTACT_EMAIL = "camel_nbfc_analytics_solution_fk123@gmail.com"
CONTACT_ADDRESS = "Shop No. 3, Nitayanand Nagar, Ghatkopar West, Mumbai - 400086"
COMPANY_LINE = f"Risk analytics for NBFCs, MFIs & HFCs · {CONTACT_ADDRESS} · {CONTACT_EMAIL}"

# Colour palette (professional: navy / blue / slate + standard green-to-red risk scale)
NAVY, TEAL, AMBER, ORANGE, RED, SLATE = "#0F2747", "#1F5FA8", "#F2B134", "#F08A3C", "#D64545", "#64748B"
RISK_SCALE = [[0.0, "#1A9850"], [0.3, "#FEE08B"], [0.65, "#F46D43"], [1.0, "#A50026"]]

# DPD buckets used everywhere in the app
BUCKETS = ["0 Current", "1-30", "31-60", "61-90", "91-180", "180+"]
CLOSED = "Closed / Exited"
BUCKET_COLORS = {
    "0 Current": "#1A9850", "1-30": "#FEE08B", "31-60": "#FDAE61",
    "61-90": "#F46D43", "91-180": "#D73027", "180+": "#A50026", CLOSED: "#94A3B8",
}
BAND_COLORS = {"High": "#D73027", "Medium": "#FDAE61", "Low": "#FEE08B", "No flag": "#1A9850"}

# ---------------------------------------------------------------------
# 2. DATA DICTIONARY - standard column names, aliases and module formats
# ---------------------------------------------------------------------
COLUMN_DOCS = {
    # column            : (type, description, example)
    "loan_id":           ("Text", "Unique loan account number", "LN0000123"),
    "customer_id":       ("Text", "Unique customer / client ID", "CUST000045"),
    "snapshot_date":     ("Date", "Month-end (as-of) date. One row per loan per month", "2026-03-31"),
    "disbursement_date": ("Date", "Loan disbursement date", "2025-06-14"),
    "first_emi_date":    ("Date", "First instalment due date", "2025-07-14"),
    "disbursed_amount":  ("Number", "Loan amount disbursed (Rs)", "45000"),
    "pos":               ("Number", "Principal outstanding on snapshot date (Rs)", "28750.50"),
    "dpd":               ("Number", "Days past due on snapshot date (0 = current)", "45"),
    "emi_paid_count":    ("Number", "Number of instalments paid till date", "3"),
    "state":             ("Text", "State name", "Maharashtra"),
    "district":          ("Text", "District name", "Pune"),
    "branch":            ("Text", "Branch name or code", "PUN-01"),
    "officer_id":        ("Text", "Field officer / SFO employee ID", "EMP0012"),
    "product":           ("Text", "Product (JLG / IL / SHG ...)", "JLG"),
    "mobile_no":         ("Text", "Customer mobile number", "9876543210"),
    "bank_account_no":   ("Text", "Disbursement bank account number", "123456789012"),
    "kyc_id":            ("Text", "Masked KYC reference (Aadhaar ref / Voter ID)", "KYC4567812345"),
    "application_date":  ("Date", "Application / login date", "2025-06-10"),
    "dob":               ("Date", "Customer date of birth", "1988-04-21"),
    "due_month":         ("Date", "Demand month (any date within the month)", "2026-03-01"),
    "demand_amount":     ("Number", "EMI demand for the month (Rs)", "2100"),
    "collected_amount":  ("Number", "Collected against the current month demand (Rs)", "2100"),
    "arrear_collected":  ("Number", "Collected against old overdue (Rs)", "500"),
}

ALIASES = {
    "loan_id": ["loan_id", "loanid", "loan_no", "loan_number", "loan_account_no", "loan_account_number", "lan", "loan_acc_no"],
    "customer_id": ["customer_id", "cust_id", "client_id", "customer_no", "member_id", "borrower_id"],
    "snapshot_date": ["snapshot_date", "as_of_date", "asof_date", "as_on_date", "report_date", "month_end", "month_end_date", "snapshot", "data_date"],
    "disbursement_date": ["disbursement_date", "disb_date", "disbursal_date", "disbursed_date", "disbursement_dt", "loan_date"],
    "first_emi_date": ["first_emi_date", "first_due_date", "first_installment_date", "first_repayment_date", "emi_start_date"],
    "disbursed_amount": ["disbursed_amount", "disb_amount", "disbursement_amount", "loan_amount", "sanction_amount", "disbursed_amt"],
    "pos": ["pos", "principal_outstanding", "pos_amount", "outstanding_principal", "principal_os", "os_principal", "outstanding", "pos_in_crs"],
    "dpd": ["dpd", "days_past_due", "dpd_days", "overdue_days", "current_dpd", "smpl_dpd"],
    "emi_paid_count": ["emi_paid_count", "emis_paid", "installments_paid", "no_of_emi_paid", "paid_installments", "inst_paid"],
    "state": ["state", "state_name"],
    "district": ["district", "district_name"],
    "branch": ["branch", "branch_name", "branch_id", "branch_code"],
    "officer_id": ["officer_id", "sfo_id", "employee_id", "emp_id", "lo_id", "field_officer_id", "ro_id"],
    "product": ["product", "product_name", "product_type", "loan_product", "scheme"],
    "mobile_no": ["mobile_no", "mobile", "mobile_number", "phone", "phone_no", "contact_no"],
    "bank_account_no": ["bank_account_no", "bank_account", "bank_ac_no", "beneficiary_account", "account_number"],
    "kyc_id": ["kyc_id", "aadhaar", "aadhaar_no", "aadhar", "voter_id", "kyc_no", "kyc_number"],
    "application_date": ["application_date", "app_date", "login_date", "sourcing_date"],
    "dob": ["dob", "date_of_birth", "birth_date"],
    "due_month": ["due_month", "month", "demand_month", "collection_month"],
    "demand_amount": ["demand_amount", "demand", "due_amount", "emi_demand", "current_demand"],
    "collected_amount": ["collected_amount", "collection", "collected", "collection_amount", "current_collection"],
    "arrear_collected": ["arrear_collected", "arrear_collection", "od_collected", "overdue_collected"],
}

DATE_FIELDS = {"snapshot_date", "disbursement_date", "first_emi_date", "application_date", "dob", "due_month"}
NUM_FIELDS = {"disbursed_amount", "pos", "dpd", "emi_paid_count", "demand_amount", "collected_amount", "arrear_collected"}
ID_FIELDS = {"loan_id", "customer_id", "mobile_no", "bank_account_no", "kyc_id", "officer_id"}

MODULES = {
    "static_pool": dict(
        title="Static Pool (Vintage)", icon="📊",
        purpose="Tracks each disbursement-month cohort over months-on-book (MOB) and shows what % of the cohort is delinquent at every MOB.",
        logic="Delinquency % at MOB n = POS of loans with DPD > threshold at MOB n ÷ amount disbursed in that cohort (or loan count ÷ loans disbursed).",
        data_shape="Monthly snapshot - one row per loan per month-end.",
        required=["loan_id", "snapshot_date", "disbursement_date", "disbursed_amount", "dpd"],
        optional=["pos", "state", "branch", "product"]),
    "roll_rate": dict(
        title="Roll Rate", icon="🔄",
        purpose="Shows how loans move between DPD buckets from one month to the next (forward roll, stable, cure, closed).",
        logic="Each loan's bucket in month M is compared with its bucket in M+1. Loans missing in M+1 are treated as Closed / Exited.",
        data_shape="Monthly snapshot - at least 2 consecutive month-ends.",
        required=["loan_id", "snapshot_date", "dpd"],
        optional=["pos", "state", "branch", "product"]),
    "qma": dict(
        title="QMA (Early Mortality)", icon="⏱️",
        purpose="Quick Mortality Analysis - % of loans in each disbursement cohort that crossed the DPD threshold within the first N months on book.",
        logic="Loan is QMA if max DPD within MOB 0..N > threshold (default DPD > 30 within 5 MOB). Cohorts are 'Matured' only when every loan has completed N MOB.",
        data_shape="Monthly snapshot - one row per loan per month-end.",
        required=["loan_id", "snapshot_date", "disbursement_date", "dpd"],
        optional=["disbursed_amount", "state", "branch", "product"]),
    "non_starter": dict(
        title="Non-Starter", icon="🚫",
        purpose="Identifies loans that never paid a single instalment after the first EMI fell due.",
        logic="Non-starter = first EMI due + grace days ≤ as-of date AND instalments paid = 0 AND DPD > 0. Rate = non-starters ÷ eligible loans.",
        data_shape="Loan-level file (latest position). If snapshot_date is present you can pick the as-of month.",
        required=["loan_id", "disbursement_date", "first_emi_date", "dpd", "emi_paid_count"],
        optional=["snapshot_date", "disbursed_amount", "pos", "state", "branch", "officer_id", "product"]),
    "fraud_ews": dict(
        title="Fraud EWS", icon="🛡️",
        purpose="Rule-based early warning score for possible fraud / ghost / proxy lending patterns.",
        logic="10 red-flag rules (non-starter, early default, shared mobile / bank / KYC, repeat loans, ticket outlier, same-day disbursal, officer cluster, age). Score = sum of weights of rules hit (max 100).",
        data_shape="Loan-level file. Rules run only when their columns are available.",
        required=["loan_id", "customer_id", "disbursement_date", "disbursed_amount", "dpd"],
        optional=["snapshot_date", "pos", "first_emi_date", "emi_paid_count", "mobile_no", "bank_account_no", "kyc_id",
                  "application_date", "dob", "officer_id", "branch", "state", "product"]),
    "par": dict(
        title="PAR & Bucket Health", icon="📈",
        purpose="Portfolio-at-risk (PAR 1/30/60/90), DPD bucket mix, trend and geography / product concentration.",
        logic="PAR x = POS of loans with DPD > x ÷ total POS, on the selected as-of month.",
        data_shape="Monthly snapshot - one or more month-ends.",
        required=["loan_id", "snapshot_date", "pos", "dpd"],
        optional=["state", "district", "branch", "product"]),
    "collection": dict(
        title="Collection Efficiency", icon="💰",
        purpose="Monthly collection efficiency against demand, with branch / state level shortfall view.",
        logic="Current CE % = collected against current demand ÷ demand. Overall CE % = (current + arrear collection) ÷ demand.",
        data_shape="Loan-level or branch-level rows per demand month.",
        required=["due_month", "demand_amount", "collected_amount"],
        optional=["arrear_collected", "state", "branch", "product", "loan_id"]),
}

# ---------------------------------------------------------------------
# 3. STYLE  (full-width, website-style layout)
# ---------------------------------------------------------------------
CSS = """
<style>
:root{--navy:#0F2747;--navy2:#163A66;--blue:#1F5FA8;--sky:#9CC3F0;--ink:#1E293B;--muted:#64748B;--line:#E2E8F0;--bg:#F5F7FA;}

/* full width page + hide Streamlit's own toolbar / menu / sidebar toggle */
.stApp{background:var(--bg);}
header[data-testid="stHeader"]{display:none;}
#MainMenu, footer, [data-testid="stToolbar"], [data-testid="stDecoration"],
[data-testid="stSidebar"], [data-testid="collapsedControl"], [data-testid="stSidebarCollapsedControl"]{display:none !important;}
.block-container{max-width:100% !important;padding:0 2.5rem 0 2.5rem !important;}

/* ---------- top navigation bar ---------- */
.cm-nav{background:var(--navy);margin:0 -2.5rem;padding:12px 2.5rem;display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:12px;border-bottom:3px solid var(--blue);}
.cm-brand{display:flex;align-items:center;gap:12px;}
.cm-logo{width:44px;height:44px;border-radius:11px;background:#fff;display:flex;align-items:center;justify-content:center;font-size:24px;box-shadow:0 2px 6px rgba(0,0,0,.2);}
.cm-name{font-weight:800;color:#fff;font-size:1.25rem;line-height:1.1;}
.cm-name span{color:var(--sky);}
.cm-tagline{color:#B8C7DB;font-size:.8rem;margin-top:2px;}
.cm-nav-right{display:flex;align-items:center;gap:10px;flex-wrap:wrap;}
.cm-chip{display:inline-flex;align-items:center;gap:6px;background:rgba(255,255,255,.08);border:1px solid rgba(255,255,255,.18);color:#E2E8F0;border-radius:20px;padding:5px 12px;font-size:.78rem;}
.cm-chip .dot{width:7px;height:7px;border-radius:50%;background:#4ADE80;}

/* ---------- hero ---------- */
.cm-hero{margin:0 -2.5rem 18px -2.5rem;padding:34px 2.5rem 38px 2.5rem;color:#fff;
  background:radial-gradient(circle at 88% 15%, rgba(156,195,240,.25) 0, transparent 40%),
             linear-gradient(120deg,#0F2747 0%,#163A66 55%,#1F5FA8 100%);}
.cm-hero-grid{display:grid;grid-template-columns:1.6fr 1fr;gap:34px;align-items:center;}
.cm-eyebrow{display:inline-block;background:rgba(255,255,255,.12);border:1px solid rgba(255,255,255,.25);border-radius:20px;padding:4px 12px;font-size:.76rem;color:#E2E8F0;margin-bottom:12px;}
.cm-hero h1{color:#fff;font-size:2.1rem;line-height:1.2;margin:0 0 10px 0;font-weight:800;padding:0;}
.cm-hero h1 span{color:var(--sky);}
.cm-hero p{color:#D6E2F0;font-size:1rem;max-width:760px;margin:0;}
.cm-steps-mini{display:grid;grid-template-columns:repeat(2,1fr);gap:10px;}
.cm-step-mini{background:rgba(255,255,255,.08);border:1px solid rgba(255,255,255,.18);border-radius:12px;padding:12px 14px;}
.cm-step-mini b{color:#fff;font-size:.9rem;display:block;}
.cm-step-mini span{color:#C7D6EA;font-size:.78rem;}

/* ---------- tabs as a page menu ---------- */
.stTabs [data-baseweb="tab-list"]{gap:4px;flex-wrap:wrap;background:#fff;border:1px solid var(--line);border-radius:12px;padding:6px;box-shadow:0 1px 3px rgba(15,23,42,.05);}
.stTabs [data-baseweb="tab"]{background:transparent;border-radius:8px;padding:8px 16px;height:auto;}
.stTabs [data-baseweb="tab"] p{color:#475569;font-weight:600;font-size:.93rem;}
.stTabs [data-baseweb="tab"]:hover{background:#F1F5F9;}
.stTabs [aria-selected="true"]{background:var(--navy);}
.stTabs [aria-selected="true"] p{color:#fff !important;}
.stTabs [data-baseweb="tab-highlight"],.stTabs [data-baseweb="tab-border"]{display:none;}
.stTabs [data-baseweb="tab-panel"]{padding-top:6px;}

/* ---------- KPI cards ---------- */
.cm-kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:14px;margin:10px 0 16px 0;}
.cm-kpi{background:#fff;border:1px solid var(--line);border-top:4px solid var(--blue);border-radius:12px;padding:13px 16px;box-shadow:0 1px 3px rgba(15,23,42,.05);}
.cm-kpi.navy{border-top-color:#0F2747}.cm-kpi.amber{border-top-color:#F2B134}.cm-kpi.red{border-top-color:#D64545}
.cm-kpi .l{font-size:.72rem;color:var(--muted);text-transform:uppercase;letter-spacing:.04em;font-weight:600;}
.cm-kpi .v{font-size:1.35rem;font-weight:800;color:var(--ink);margin-top:3px;line-height:1.3;}
.cm-kpi .s{font-size:.76rem;color:var(--muted);}

/* ---------- module header, sections, notes, cards ---------- */
.cm-mod{background:#fff;border:1px solid var(--line);border-left:5px solid var(--blue);border-radius:12px;padding:16px 20px;margin:8px 0 14px 0;box-shadow:0 1px 3px rgba(15,23,42,.05);}
.cm-mod h2{color:var(--navy);font-size:1.35rem;margin:0 0 6px 0;padding:0;font-weight:800;}
.cm-mod .grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:12px;margin-top:8px;}
.cm-mod .grid div{background:#F8FAFC;border:1px solid var(--line);border-radius:8px;padding:9px 12px;font-size:.85rem;color:#334155;}
.cm-mod .grid b{color:var(--navy);display:block;font-size:.74rem;text-transform:uppercase;letter-spacing:.04em;margin-bottom:2px;}
.cm-section{font-size:1.08rem;font-weight:800;color:var(--navy);margin:22px 0 8px 0;padding-bottom:6px;border-bottom:2px solid var(--line);}
.cm-note{background:#EEF4FB;border:1px solid #D6E4F5;border-left:4px solid var(--blue);border-radius:8px;padding:10px 13px;font-size:.87rem;color:#334155;margin-bottom:8px;}
.cm-note b{color:var(--navy);}
.cm-cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(250px,1fr));gap:14px;margin:6px 0 12px 0;}
.cm-card{background:#fff;border:1px solid var(--line);border-top:4px solid var(--blue);border-radius:12px;padding:16px 18px;box-shadow:0 1px 3px rgba(15,23,42,.05);transition:transform .15s ease, box-shadow .15s ease;}
.cm-card:hover{transform:translateY(-3px);box-shadow:0 10px 22px rgba(15,39,71,.10);}
.cm-card h4{margin:0 0 6px 0;color:var(--navy);font-size:1rem;}
.cm-card p{margin:0;color:#475569;font-size:.87rem;}

/* Streamlit widgets: white panels */
[data-testid="stExpander"]{background:#fff;border:1px solid var(--line) !important;border-radius:10px;}
[data-testid="stFileUploaderDropzone"]{background:#fff;border:2px dashed #C9D8EC;border-radius:12px;}
[data-testid="stPlotlyChart"]{background:#fff;border:1px solid var(--line);border-radius:12px;padding:6px;box-shadow:0 1px 3px rgba(15,23,42,.05);}

/* ---------- footer (full width) ---------- */
.cm-foot{margin:40px -2.5rem 0 -2.5rem;background:var(--navy);color:#CBD5E1;padding:30px 2.5rem 12px 2.5rem;border-top:4px solid var(--blue);}
.cm-foot-grid{display:grid;grid-template-columns:2fr 1.3fr 1.6fr;gap:28px;}
.cm-foot h4{color:#fff;font-size:1rem;margin:0 0 10px 0;padding:0;}
.cm-foot p,.cm-foot li{font-size:.85rem;color:#CBD5E1;margin:0 0 6px 0;word-break:break-word;}
.cm-foot ul{list-style:none;padding:0;margin:0;}
.cm-foot-bottom{border-top:1px solid rgba(255,255,255,.15);margin-top:18px;padding-top:12px;display:flex;justify-content:space-between;flex-wrap:wrap;gap:8px;font-size:.8rem;color:#94A3B8;}

/* ---------- responsive ---------- */
@media (max-width:1000px){.cm-hero-grid{grid-template-columns:1fr;}.cm-foot-grid{grid-template-columns:1fr 1fr;}}
@media (max-width:640px){
 .block-container{padding:0 .9rem !important;}
 .cm-nav,.cm-hero,.cm-foot{margin-left:-.9rem;margin-right:-.9rem;padding-left:.9rem;padding-right:.9rem;}
 .cm-hero h1{font-size:1.5rem}.cm-hero p{font-size:.92rem}
 .cm-nav-right{display:none;}
 .cm-steps-mini{grid-template-columns:1fr;}
 .cm-foot-grid{grid-template-columns:1fr;}
 .cm-kpi .v{font-size:1.1rem}
 .stTabs [data-baseweb="tab"]{padding:6px 10px}
}
</style>
"""


def html(s: str):
    """Render HTML safely. Lines are stripped so Markdown never shows raw HTML as a code block."""
    st.markdown(" ".join(line.strip() for line in s.splitlines() if line.strip()), unsafe_allow_html=True)


def inject_css():
    st.markdown(CSS, unsafe_allow_html=True)


def section(title: str):
    html(f'<div class="cm-section">{title}</div>')


def note(text: str):
    html(f'<div class="cm-note">{text}</div>')


def kpi_cards(items):
    """items = list of (label, value, sub_text, tone) ; tone in '', navy, amber, red"""
    cards = "".join(
        f'<div class="cm-kpi {tone}"><div class="l">{lbl}</div><div class="v">{val}</div><div class="s">{sub}</div></div>'
        for lbl, val, sub, tone in items)
    html(f'<div class="cm-kpis">{cards}</div>')


def fmt_amt(x) -> str:
    """Indian style short amount: Cr / L / plain."""
    if x is None or pd.isna(x):
        return "-"
    x = float(x)
    if abs(x) >= 1e7:
        return f"Rs {x / 1e7:,.2f} Cr"
    if abs(x) >= 1e5:
        return f"Rs {x / 1e5:,.2f} L"
    return f"Rs {x:,.0f}"


def fmt_pct(x, d=2) -> str:
    return "-" if x is None or pd.isna(x) else f"{x:.{d}f}%"


def fmt_int(x) -> str:
    return "-" if x is None or pd.isna(x) else f"{int(x):,}"


def safe_div(a, b):
    """Element-wise a / b that returns NaN where b = 0."""
    a = np.asarray(a, dtype=float)
    b = np.asarray(b, dtype=float)
    with np.errstate(divide="ignore", invalid="ignore"):
        return np.where(b == 0, np.nan, a / np.where(b == 0, 1, b))


def show_df(df: pd.DataFrame, height=None):
    """Dataframe that works on both new and older Streamlit versions."""
    kw = {"hide_index": True}
    if height:
        kw["height"] = height
    try:
        st.dataframe(df, width="stretch", **kw)
    except Exception:
        st.dataframe(df, use_container_width=True, **kw)


def show_chart(fig):
    try:
        st.plotly_chart(fig, width="stretch", config={"displaylogo": False})
    except Exception:
        st.plotly_chart(fig, use_container_width=True, config={"displaylogo": False})


def style_fig(fig, h=380, title=None):
    fig.update_layout(
        template="plotly_white", height=h, title=title,
        paper_bgcolor="#FFFFFF", plot_bgcolor="#FFFFFF",
        margin=dict(l=10, r=10, t=50 if title else 20, b=10),
        legend=dict(orientation="h", yanchor="bottom", y=-0.32, x=0),
        font=dict(family="Segoe UI, Arial, sans-serif", size=12, color="#1E293B"),
        title_font=dict(size=15, color=NAVY),
    )
    return fig


def heatmap(z_df: pd.DataFrame, title: str, x_title: str, y_title: str, h=None, suffix=""):
    z = z_df.values.astype(float)
    text = [["" if np.isnan(v) else f"{v:.1f}{suffix}" for v in row] for row in z]
    fig = go.Figure(go.Heatmap(
        z=z, x=[str(c) for c in z_df.columns], y=[str(i) for i in z_df.index],
        text=text, texttemplate="%{text}", colorscale=RISK_SCALE, hoverongaps=False,
        xgap=1, ygap=1, colorbar=dict(title="%", thickness=12)))
    fig.update_yaxes(autorange="reversed", title=y_title, type="category")
    fig.update_xaxes(title=x_title, type="category", side="top")
    return style_fig(fig, h or max(320, 28 * len(z_df) + 120), title)


# ---------------------------------------------------------------------
# 4. FILE READING / CLEANING / COLUMN MAPPING
# ---------------------------------------------------------------------
def norm_col(c) -> str:
    return re.sub(r"[^0-9a-zA-Z]+", "_", str(c).strip().lower()).strip("_")


@st.cache_data(show_spinner=False)
def read_file(content: bytes, name: str) -> pd.DataFrame:
    if name.lower().endswith(".csv"):
        try:
            df = pd.read_csv(io.BytesIO(content), low_memory=False)
        except UnicodeDecodeError:
            df = pd.read_csv(io.BytesIO(content), low_memory=False, encoding="latin-1")
    else:
        df = pd.read_excel(io.BytesIO(content))
    df.columns = [norm_col(c) for c in df.columns]
    df = df.loc[:, ~pd.Index(df.columns).duplicated()]
    return df.dropna(how="all")


def to_date(s: pd.Series) -> pd.Series:
    if pd.api.types.is_datetime64_any_dtype(s):
        out = pd.to_datetime(s, errors="coerce")
    elif pd.api.types.is_numeric_dtype(s):                      # Excel serial numbers
        out = pd.to_datetime(s, unit="D", origin="1899-12-30", errors="coerce")
    else:
        txt = s.astype(str).str.strip()
        iso = txt.str.extract(r"^(\d{4}-\d{1,2}-\d{1,2})")[0]
        if iso.notna().mean() > 0.8:                             # yyyy-mm-dd
            out = pd.to_datetime(iso, format="%Y-%m-%d", errors="coerce")
        else:                                                    # dd-mm-yyyy / dd/mm/yyyy etc.
            out = pd.to_datetime(txt, errors="coerce", dayfirst=True, format="mixed")
    if getattr(out.dt, "tz", None) is not None:
        out = out.dt.tz_localize(None)
    return out.dt.normalize()


def to_num(s: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(s):
        return pd.to_numeric(s, errors="coerce")
    return pd.to_numeric(s.astype(str).str.replace(r"[,\s]|Rs\.?|INR", "", regex=True), errors="coerce")


def to_id(s: pd.Series) -> pd.Series:
    def conv(x):
        if pd.isna(x):
            return np.nan
        if isinstance(x, (int, np.integer)):
            return str(x)
        if isinstance(x, (float, np.floating)):
            return str(int(x)) if float(x).is_integer() else str(x)
        x = str(x).strip()
        return np.nan if x.lower() in ("", "nan", "none", "null") else x
    return s.map(conv)


def to_text(s: pd.Series) -> pd.Series:
    def conv(x):
        if pd.isna(x):
            return np.nan
        x = str(x).strip()
        return np.nan if x.lower() in ("", "nan", "none", "null") else x
    return s.map(conv)


def auto_map(cols, fields) -> dict:
    found, used = {}, set()
    for f in fields:
        for a in ALIASES.get(f, [f]):
            if a in cols and a not in used:
                found[f] = a
                used.add(a)
                break
    return found


def clean_types(df: pd.DataFrame, required) -> pd.DataFrame:
    df = df.copy()
    for c in df.columns:
        if c in DATE_FIELDS:
            df[c] = to_date(df[c])
        elif c in NUM_FIELDS:
            df[c] = to_num(df[c])
        elif c in ID_FIELDS:
            df[c] = to_id(df[c])
        else:
            df[c] = to_text(df[c])
    must = [c for c in required if c in DATE_FIELDS or c in ID_FIELDS]
    before = len(df)
    df = df.dropna(subset=must)
    for c in required:
        if c in NUM_FIELDS:
            df[c] = df[c].fillna(0)
    dropped = before - len(df)
    if dropped:
        st.warning(f"{dropped:,} row(s) removed because a mandatory ID / date was blank or not a valid date.")
    return df


def format_table(module: str) -> pd.DataFrame:
    spec = MODULES[module]
    rows = []
    for c in spec["required"] + spec["optional"]:
        t, d, e = COLUMN_DOCS[c]
        rows.append({"Column name": c, "Mandatory": "Yes" if c in spec["required"] else "Optional",
                     "Type": t, "Description": d, "Example": e})
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------
# 5. SAMPLE DATA (so anyone can test the tool without their own file)
# ---------------------------------------------------------------------
@st.cache_data(show_spinner=False)
def make_sample_data(n_loans: int = 2500, seed: int = 11) -> pd.DataFrame:
    rng = np.random.default_rng(seed)
    geo = {"Maharashtra": ["Pune", "Nashik", "Nagpur"], "Uttar Pradesh": ["Lucknow", "Varanasi"],
           "Bihar": ["Patna", "Gaya"], "Madhya Pradesh": ["Indore", "Bhopal"], "Odisha": ["Cuttack", "Puri"]}
    branches = [(s, d, f"{d[:3].upper()}-{k:02d}") for s, ds in geo.items() for d in ds for k in (1, 2)]
    officers = [(b, f"EMP{i * 3 + k + 1:04d}") for i, b in enumerate(branches) for k in range(3)]
    bad_officers = {officers[4][1], officers[17][1]}
    products = ["JLG", "JLG", "JLG", "IL", "SHG"]
    start = pd.Timestamp("2025-01-01")
    snaps = list(pd.period_range("2025-01", "2026-06", freq="M").to_timestamp(how="end").normalize())

    loans = []
    for i in range(n_loans):
        (state, dist, br), off = officers[int(rng.integers(len(officers)))]
        disb = start + pd.Timedelta(days=int(rng.integers(0, 365)))
        amt = float(rng.choice([30000, 35000, 40000, 45000, 50000, 60000]))
        if rng.random() < 0.01:
            amt *= 3
        loans.append(dict(
            loan_id=f"LN{i + 1:07d}", customer_id=f"CUST{i + 1:06d}", disbursement_date=disb,
            first_emi_date=disb + pd.Timedelta(days=30), disbursed_amount=amt,
            application_date=disb - pd.Timedelta(days=int(rng.integers(0, 2) if rng.random() < 0.03 else rng.integers(2, 12))),
            dob=disb - pd.Timedelta(days=int(rng.integers(62 * 365, 67 * 365) if rng.random() < 0.01 else rng.integers(20 * 365, 57 * 365))),
            state=state, district=dist, branch=br, officer_id=off, product=str(rng.choice(products)),
            mobile_no=f"9{int(rng.integers(100000000, 999999999))}",
            bank_account_no=f"{int(rng.integers(10**11, 10**12 - 1))}",
            kyc_id=f"KYC{int(rng.integers(10**9, 10**10 - 1))}",
            ns=rng.random() < (0.18 if off in bad_officers else 0.02),
            p_slip=0.025 * (1.6 if state in ("Bihar", "Uttar Pradesh") else 1.0) * (1.4 if disb.month in (8, 9, 10) else 1.0)))
    # inject shared identifiers and repeat loans (for Fraud EWS demo)
    for _ in range(40):
        a, b = rng.integers(0, n_loans, 2)
        loans[a]["mobile_no"] = loans[b]["mobile_no"]
    for _ in range(25):
        a, b = rng.integers(0, n_loans, 2)
        loans[a]["bank_account_no"] = loans[b]["bank_account_no"]
    for _ in range(30):
        a, b = rng.integers(0, n_loans, 2)
        loans[a]["customer_id"] = loans[b]["customer_id"]
        loans[a]["disbursement_date"] = loans[b]["disbursement_date"] + pd.Timedelta(days=int(rng.integers(3, 25)))
        loans[a]["first_emi_date"] = loans[a]["disbursement_date"] + pd.Timedelta(days=30)

    rows, tenure = [], 24
    for ln in loans:
        disb, fe, missed = ln["disbursement_date"], ln["first_emi_date"], 0
        for snap in snaps:
            if snap < disb:
                continue
            m = (snap.year - disb.year) * 12 + snap.month - disb.month
            due = min(m, tenure) if snap >= fe else 0
            closed = False
            if due > 0:
                if ln["ns"]:
                    missed = due
                elif missed == 0:
                    if rng.random() < ln["p_slip"]:
                        missed = 1
                    elif rng.random() < 0.012:
                        closed = True
                else:
                    r = rng.random()
                    if r < 0.28:
                        missed = 0
                    elif r < 0.73 + 0.02 * missed:
                        missed += 1
            if closed:
                break
            missed = min(missed, due)
            paid = due - missed
            if paid >= tenure:
                break
            if ln["ns"] and due > 0:
                dpd = max(1, (snap - fe).days)
            else:
                dpd = 0 if missed == 0 else max(1, missed * 30 - int(rng.integers(0, 25)))
            rows.append(dict(
                loan_id=ln["loan_id"], customer_id=ln["customer_id"], snapshot_date=snap,
                disbursement_date=disb, first_emi_date=fe, disbursed_amount=ln["disbursed_amount"],
                pos=round(ln["disbursed_amount"] * max(0.0, 1 - paid / tenure), 2), dpd=int(dpd),
                emi_paid_count=int(paid), state=ln["state"], district=ln["district"], branch=ln["branch"],
                officer_id=ln["officer_id"], product=ln["product"], mobile_no=ln["mobile_no"],
                bank_account_no=ln["bank_account_no"], kyc_id=ln["kyc_id"],
                application_date=ln["application_date"], dob=ln["dob"]))
            if m >= tenure:
                break
    return pd.DataFrame(rows)


@st.cache_data(show_spinner=False)
def make_sample_collection() -> pd.DataFrame:
    rng = np.random.default_rng(5)
    d = make_sample_data()
    d = d[d["snapshot_date"] >= d["first_emi_date"]].copy()
    emi = d["disbursed_amount"] * 1.12 / 24
    r = rng.random(len(d))
    d["demand_amount"] = emi.round(2)
    d["collected_amount"] = np.where(d["dpd"] == 0, emi, np.where(r < 0.3, emi * 0.5, 0)).round(2)
    d["arrear_collected"] = np.where((d["dpd"] > 0) & (d["dpd"] <= 60) & (r > 0.8), emi * 0.6, 0).round(2)
    d["due_month"] = d["snapshot_date"].dt.to_period("M").dt.to_timestamp()
    out = d.groupby(["due_month", "state", "branch", "product"], as_index=False)[
        ["demand_amount", "collected_amount", "arrear_collected"]].sum()
    return out


def sample_for(module: str) -> pd.DataFrame:
    return make_sample_collection() if module == "collection" else make_sample_data()


def template_frame(module: str) -> pd.DataFrame:
    spec = MODULES[module]
    cols = spec["required"] + spec["optional"]
    src = sample_for(module)
    t = src[[c for c in cols if c in src.columns]].head(8).copy()
    for c in t.columns:
        if pd.api.types.is_datetime64_any_dtype(t[c]):
            t[c] = t[c].dt.strftime("%Y-%m-%d")
    return t


# ---------------------------------------------------------------------
# 6. EXCEL EXPORT
# ---------------------------------------------------------------------
def to_excel_bytes(sheets: dict) -> bytes:
    from openpyxl.styles import Alignment, Font, PatternFill

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, df in sheets.items():
            if df is None:
                continue

            # Excel sheet names: max 31 chars, no special characters
            sname = re.sub(r"[\[\]\:\*\?\/\\]", "", str(name))[:31]

            out = df.copy()
            for c in out.columns:
                if isinstance(out[c].dtype, pd.PeriodDtype):
                    out[c] = out[c].astype(str)

            out.to_excel(xw, sheet_name=sname, index=False)
            ws = xw.sheets[sname]

            # Header style
            header_font = Font(bold=True, color="FFFFFF")
            header_fill = PatternFill("solid", fgColor="0F2747")
            header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for cell in next(ws.iter_rows(min_row=1, max_row=1)):
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_align

            ws.freeze_panes = "A2"

            # Column width - blanks (NaN) treated as empty text (safe on pandas 2 and 3)
            for idx, col in enumerate(out.columns, start=1):
                sample = []
                for v in out[col].head(300):
                    sample.append("" if pd.isna(v) else str(v))
                width = max([len(str(col))] + [len(v) for v in sample]) + 2
                width = min(width, 45)
                col_letter = ws.cell(row=1, column=idx).column_letter
                ws.column_dimensions[col_letter].width = width

    return buf.getvalue()


def summary_frame(module: str, params: dict, kpis: list) -> pd.DataFrame:
    rows = [("Report", "Module", MODULES[module]["title"]),
            ("Report", "Generated on", datetime.now().strftime("%d-%b-%Y %H:%M")),
            ("Report", "Logic", MODULES[module]["logic"])]
    rows += [("Parameter", k, str(v)) for k, v in params.items()]
    rows += [("KPI", lbl, str(val)) for lbl, val, _s, _t in kpis]
    rows.append(("Report", "Developed by", f"{DEVELOPER} · {APP_NAME}"))
    return pd.DataFrame(rows, columns=["Section", "Item", "Value"])


def download_excel(sheets: dict, fname: str, key: str):
    try:
        data = to_excel_bytes(sheets)
    except ImportError:
        st.error("Excel export needs openpyxl. Run:  pip install openpyxl")
        return
    st.download_button("⬇️ Download Excel report", data=data, file_name=fname, key=key, type="primary",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---------------------------------------------------------------------
# 7. SHARED INPUT BLOCK (format guide + upload + sample + mapping)
# ---------------------------------------------------------------------
def module_header(module: str):
    m = MODULES[module]
    html(f"""<div class="cm-mod"><h2>{m['icon']} {m['title']}</h2>
      <div class="grid">
        <div><b>What it shows</b>{m['purpose']}</div>
        <div><b>Logic</b>{m['logic']}</div>
        <div><b>Data shape</b>{m['data_shape']}</div>
      </div></div>""")


def data_input(module: str, key: str):
    with st.expander("📋 Required data format - check before uploading", expanded=False):
        show_df(format_table(module))
        st.caption("Column names are not case-sensitive. Spaces / symbols are converted to underscores. "
                   "Common alternative names are auto-detected and you can re-map any column after upload.")
        tmpl = template_frame(module)
        st.download_button("⬇️ Download CSV template (with sample rows)", data=tmpl.to_csv(index=False).encode("utf-8"),
                           file_name=f"template_{module}.csv", mime="text/csv", key=f"{key}_tmpl")
    c1, c2 = st.columns([4, 1])
    with c1:
        up = st.file_uploader("Upload your data (CSV or Excel)", type=["csv", "xlsx", "xls"], key=f"{key}_up")
    with c2:
        st.write("")
        st.write("")
        use_sample = st.toggle("Use sample data", value=False, key=f"{key}_sample",
                               help="Synthetic demo portfolio - lets you explore the tool without your own file.")
    if up is not None:
        try:
            raw = read_file(up.getvalue(), up.name)
        except Exception as e:
            st.error(f"Could not read the file: {e}")
            return None
        src = up.name
    elif use_sample:
        raw = sample_for(module)
        src = "Sample data"
    else:
        st.info("Upload a file or switch on **Use sample data** to run this analysis.")
        return None
    st.caption(f"Source: {src} · {len(raw):,} rows × {raw.shape[1]} columns")
    return prepare_data(raw, module, key)


def prepare_data(raw: pd.DataFrame, module: str, key: str):
    spec = MODULES[module]
    fields = spec["required"] + spec["optional"]
    cols = list(raw.columns)
    auto = auto_map(cols, fields)
    missing_auto = [f for f in spec["required"] if f not in auto]
    none_opt = "— not available —"
    mapping = {}
    with st.expander("🔗 Column mapping (auto-detected - change if your names differ)", expanded=bool(missing_auto)):
        grid = st.columns(4)
        for i, f in enumerate(fields):
            opts = [none_opt] + cols
            idx = opts.index(auto[f]) if f in auto else 0
            label = f"{f} *" if f in spec["required"] else f"{f} (optional)"
            with grid[i % 4]:
                sel = st.selectbox(label, opts, index=idx, key=f"{key}_map_{f}")
            if sel != none_opt:
                mapping[f] = sel
    missing = [f for f in spec["required"] if f not in mapping]
    if missing:
        st.error("Missing mandatory column(s): **" + ", ".join(missing) + "**. Map them in Column mapping or add them to your file.")
        return None
    df = pd.DataFrame({f: raw[src] for f, src in mapping.items()})
    df = clean_types(df, spec["required"])
    if df.empty:
        st.error("No valid rows left after cleaning. Please check date formats and IDs.")
        return None
    return df


def dpd_bucket(dpd: pd.Series) -> pd.Series:
    d = pd.to_numeric(dpd, errors="coerce").fillna(0)
    cond = [d <= 0, d <= 30, d <= 60, d <= 90, d <= 180]
    return pd.Series(np.select(cond, BUCKETS[:5], default=BUCKETS[5]), index=dpd.index)


def month_diff(later: pd.Series, earlier: pd.Series) -> pd.Series:
    return (later.dt.year - earlier.dt.year) * 12 + (later.dt.month - earlier.dt.month)


def available_dims(df, dims=("state", "district", "branch", "officer_id", "product")):
    return [c for c in dims if c in df.columns and df[c].notna().any()]


def dates_to_text(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    for c in out.columns:
        if pd.api.types.is_datetime64_any_dtype(out[c]):
            out[c] = out[c].dt.strftime("%Y-%m-%d")
    return out


# ---------------------------------------------------------------------
# 8. MODULE: STATIC POOL
# ---------------------------------------------------------------------
def render_static_pool():
    module_header("static_pool")
    df = data_input("static_pool", "sp")
    if df is None:
        return
    has_pos = "pos" in df.columns
    c1, c2, c3 = st.columns(3)
    basis_opts = (["Amount (POS ÷ disbursed)"] if has_pos else []) + ["Count (loans ÷ loans disbursed)"]
    basis = c1.selectbox("Measure", basis_opts, key="sp_basis")
    thr = c2.selectbox("Delinquency definition", [0, 30, 60, 90], index=1, format_func=lambda x: f"DPD > {x}", key="sp_thr")
    max_mob = c3.slider("Show up to MOB", 3, 36, 18, key="sp_mob")
    use_amt = basis.startswith("Amount")

    d = df.copy()
    d["cohort"] = d["disbursement_date"].dt.to_period("M").astype(str)
    d["mob"] = month_diff(d["snapshot_date"], d["disbursement_date"])
    loans = d.sort_values("snapshot_date").drop_duplicates("loan_id", keep="first")
    base = loans.groupby("cohort").agg(loans=("loan_id", "nunique"), disbursed=("disbursed_amount", "sum"))
    w = d[(d["mob"] >= 0) & (d["mob"] <= max_mob)]
    if w.empty:
        st.warning("No snapshot rows on or after disbursement. Check snapshot_date and disbursement_date.")
        return
    seen = w.groupby(["cohort", "mob"]).size().unstack("mob")
    bad = w[w["dpd"] > thr]
    if use_amt:
        num = bad.groupby(["cohort", "mob"])["pos"].sum().unstack("mob")
        den = base["disbursed"]
    else:
        num = bad.groupby(["cohort", "mob"])["loan_id"].nunique().unstack("mob")
        den = base["loans"]
    num = num.reindex(index=seen.index, columns=seen.columns).fillna(0).where(seen.notna())
    pct = num.div(den.reindex(num.index).replace(0, np.nan), axis=0) * 100

    summ = base.reindex(pct.index).copy()
    summ["mob_observed"] = seen.notna().sum(axis=1).reindex(pct.index) - 1
    for m in (3, 6, 12):
        summ[f"mob{m}_%"] = pct[m] if m in pct.columns else np.nan
    summ["latest_%"] = pct.ffill(axis=1).iloc[:, -1]
    summ["peak_%"] = pct.max(axis=1)
    summ = summ.reset_index().round(2)

    mob6 = summ["mob6_%"].mean()
    worst = summ.loc[summ["peak_%"].idxmax()] if summ["peak_%"].notna().any() else None
    kp = [("Cohorts", fmt_int(len(summ)), "disbursement months", "navy"),
          ("Loans disbursed", fmt_int(base["loans"].sum()), "unique loans", ""),
          ("Amount disbursed", fmt_amt(base["disbursed"].sum()), "all cohorts", ""),
          (f"Avg DPD>{thr} @ MOB 6", fmt_pct(mob6), "mean across cohorts", "amber"),
          ("Worst cohort (peak)", "-" if worst is None else f"{worst['cohort']}",
           "" if worst is None else fmt_pct(worst["peak_%"]), "red")]
    kpi_cards(kp)

    show_chart(heatmap(pct.rename(columns=lambda c: f"M{c}"), f"Static pool - % DPD > {thr} by MOB", "Months on book", "Disbursement cohort"))
    cohorts = list(pct.index)
    pick = st.multiselect("Cohorts to compare in curve", cohorts, default=cohorts[-6:], key="sp_pick")
    if pick:
        long = pct.loc[pick].reset_index().melt(id_vars="cohort", var_name="MOB", value_name="pct").dropna()
        fig = px.line(long, x="MOB", y="pct", color="cohort", markers=True,
                      color_discrete_sequence=px.colors.qualitative.Safe, labels={"pct": "% delinquent"})
        show_chart(style_fig(fig, 380, "Vintage curves"))
    section("Cohort summary")
    show_df(summ)
    exp_pct = pct.copy()
    exp_pct.columns = [f"MOB_{c}" for c in exp_pct.columns]
    exp_num = num.copy()
    exp_num.columns = [f"MOB_{c}" for c in exp_num.columns]
    download_excel({"Summary": summary_frame("static_pool", {"Measure": basis, "Threshold": f"DPD > {thr}", "Max MOB": max_mob}, kp),
                    "Static_Pool_%": exp_pct.round(4).reset_index(),
                    "Delinquent_Numerator": exp_num.reset_index(),
                    "Cohort_Summary": summ}, "static_pool_report.xlsx", "sp_dl")


# ---------------------------------------------------------------------
# 9. MODULE: ROLL RATE
# ---------------------------------------------------------------------
def render_roll_rate():
    module_header("roll_rate")
    df = data_input("roll_rate", "rr")
    if df is None:
        return
    has_pos = "pos" in df.columns
    d = df.copy()
    d["month"] = d["snapshot_date"].dt.to_period("M")
    d = d.sort_values("snapshot_date").drop_duplicates(["loan_id", "month"], keep="last")
    d["bucket"] = dpd_bucket(d["dpd"])
    months = sorted(d["month"].unique())
    mset = set(months)
    from_months = [m for m in months if (m + 1) in mset]
    if not from_months:
        st.warning("Roll rate needs at least two consecutive monthly snapshots (e.g. Mar and Apr).")
        return
    nxt = d[["loan_id", "month", "bucket"]].rename(columns={"bucket": "to_bucket"})
    nxt["month"] = nxt["month"] - 1
    pairs = d[d["month"].isin(from_months)].merge(nxt, on=["loan_id", "month"], how="left")
    pairs["to_bucket"] = pairs["to_bucket"].fillna(CLOSED)

    c1, c2 = st.columns(2)
    basis_opts = (["POS amount"] if has_pos else []) + ["Loan count"]
    basis = c1.selectbox("Measure", basis_opts, key="rr_basis")
    labels = ["All months (pooled)"] + [f"{m} → {m + 1}" for m in reversed(from_months)]
    period = c2.selectbox("Transition period", labels, index=1 if len(labels) > 1 else 0, key="rr_period")
    pairs["w"] = pairs["pos"] if basis == "POS amount" else 1.0
    rank = {b: i for i, b in enumerate(BUCKETS)}
    pairs["fi"] = pairs["bucket"].map(rank)
    pairs["ti"] = pairs["to_bucket"].map(rank)
    pairs["move"] = np.select([pairs["ti"].isna(), pairs["ti"] > pairs["fi"], pairs["ti"] == pairs["fi"]],
                              ["Closed", "Forward", "Stable"], default="Cure")
    sel = pairs if period.startswith("All") else pairs[pairs["month"].astype(str) == period.split(" → ")[0]]

    matrix = sel.pivot_table(index="bucket", columns="to_bucket", values="w", aggfunc="sum", fill_value=0)
    matrix = matrix.reindex(index=BUCKETS, columns=BUCKETS + [CLOSED], fill_value=0)
    pct = matrix.div(matrix.sum(axis=1).replace(0, np.nan), axis=0) * 100

    mv = sel.groupby(["bucket", "move"])["w"].sum().unstack("move").reindex(index=BUCKETS)
    mv = mv.reindex(columns=["Cure", "Stable", "Forward", "Closed"]).fillna(0)
    tot = mv.sum(axis=1)
    bsum = pd.DataFrame({"from_bucket": BUCKETS, "base": tot.values})
    for c in mv.columns:
        bsum[f"{c.lower()}_%"] = safe_div(mv[c].values, tot.values) * 100
    bsum = bsum.round(2)

    def fwd(b):
        return bsum.loc[bsum["from_bucket"] == b, "forward_%"].iloc[0]
    delinquent = mv.loc[BUCKETS[1:]]
    cure_all = float(safe_div(delinquent["Cure"].sum(), delinquent.sum().sum())) * 100
    kp = [("Current → 1-30", fmt_pct(fwd("0 Current")), "slippage from current", "amber"),
          ("1-30 → 31-60+", fmt_pct(fwd("1-30")), "forward roll", "red"),
          ("31-60 → 61-90+", fmt_pct(fwd("31-60")), "forward roll", "red"),
          ("61-90 → 90+", fmt_pct(fwd("61-90")), "flow to NPA", "red"),
          ("Cure rate (1+ DPD)", fmt_pct(cure_all), "moved to a lower bucket", "")]
    kpi_cards(kp)

    cA, cB = st.columns([3, 2])
    with cA:
        show_chart(heatmap(pct, f"Roll-rate matrix (% of {basis.lower()}) · {period}", "To bucket (next month)", "From bucket"))
    with cB:
        m2 = mv.reset_index().melt(id_vars="bucket", var_name="Movement", value_name="value")
        m2["pct"] = safe_div(m2["value"], m2["bucket"].map(tot)) * 100
        fig = px.bar(m2, y="bucket", x="pct", color="Movement", orientation="h", barmode="stack",
                     category_orders={"bucket": BUCKETS},
                     color_discrete_map={"Cure": "#1A9850", "Stable": "#94A3B8", "Forward": "#D73027", "Closed": NAVY},
                     labels={"pct": "% of bucket", "bucket": "From bucket"})
        show_chart(style_fig(fig, 400, "Movement mix by bucket"))

    # forward-roll % per from-bucket for every month (trend)
    fw = pairs.assign(fw=np.where(pairs["move"] == "Forward", pairs["w"], 0.0))
    t = fw.groupby(["month", "bucket"])[["fw", "w"]].sum().reset_index()
    t["forward_%"] = safe_div(t["fw"], t["w"]) * 100
    t = t[t["bucket"] != "180+"]
    t["month"] = t["month"].astype(str)
    fig2 = px.line(t, x="month", y="forward_%", color="bucket", markers=True,
                   color_discrete_map=BUCKET_COLORS, category_orders={"bucket": BUCKETS},
                   labels={"month": "From month", "forward_%": "Forward roll %"})
    show_chart(style_fig(fig2, 360, "Forward roll-rate trend"))

    section("Bucket movement summary")
    show_df(bsum)
    trend_wide = t.pivot(index="month", columns="bucket", values="forward_%").reindex(
        columns=[b for b in BUCKETS if b != "180+"]).round(2).reset_index()
    download_excel({"Summary": summary_frame("roll_rate", {"Measure": basis, "Period": period}, kp),
                    "Matrix_Value": matrix.round(2).reset_index().rename(columns={"bucket": "from_bucket"}),
                    "Matrix_%": pct.round(2).reset_index().rename(columns={"bucket": "from_bucket"}),
                    "Bucket_Summary": bsum, "Forward_Trend_%": trend_wide}, "roll_rate_report.xlsx", "rr_dl")


# ---------------------------------------------------------------------
# 10. MODULE: QMA
# ---------------------------------------------------------------------
def cohort_label(dt: pd.Series, grain: str) -> pd.Series:
    if grain == "Quarterly":
        return dt.dt.year.astype(str) + "-Q" + dt.dt.quarter.astype(str)
    month = dt.dt.to_period("M").astype(str)
    if grain == "Fortnightly":
        return month + pd.Series(np.where(dt.dt.day <= 15, "-F1", "-F2"), index=dt.index)
    return month


def render_qma():
    module_header("qma")
    df = data_input("qma", "qm")
    if df is None:
        return
    c1, c2, c3, c4 = st.columns(4)
    grain = c1.selectbox("Cohort grain", ["Monthly", "Fortnightly", "Quarterly"], key="qm_grain")
    n_mob = c2.slider("MOB window (N)", 1, 12, 5, key="qm_mob")
    thr = c3.selectbox("DPD threshold", [0, 30, 60, 90], index=1, format_func=lambda x: f"DPD > {x}", key="qm_thr")
    dims = available_dims(df, ("state", "branch", "product"))
    dim = c4.selectbox("Breakdown by", ["None"] + dims, key="qm_dim")

    d = df.copy()
    d["mob"] = month_diff(d["snapshot_date"], d["disbursement_date"])
    latest = d["snapshot_date"].max()
    agg = {"disbursement_date": ("disbursement_date", "first"), "last_snap": ("snapshot_date", "max")}
    if "disbursed_amount" in d.columns:
        agg["disbursed_amount"] = ("disbursed_amount", "first")
    for c in dims:
        agg[c] = (c, "first")
    loans = d.sort_values("snapshot_date").groupby("loan_id").agg(**agg)
    win = d[(d["mob"] >= 0) & (d["mob"] <= n_mob)]
    loans["max_dpd_window"] = win.groupby("loan_id")["dpd"].max().reindex(loans.index).fillna(0)
    loans["qma_flag"] = loans["max_dpd_window"] > thr
    loans["active"] = loans["last_snap"].dt.to_period("M") == latest.to_period("M")
    loans["qma_active"] = loans["qma_flag"] & loans["active"]
    loans["seasoning"] = (latest.year - loans["disbursement_date"].dt.year) * 12 + (latest.month - loans["disbursement_date"].dt.month)
    loans["cohort"] = cohort_label(loans["disbursement_date"], grain)
    has_amt = "disbursed_amount" in loans.columns
    if has_amt:
        loans["qma_amount"] = np.where(loans["qma_flag"], loans["disbursed_amount"], 0.0)

    def summarise(g_cols):
        a = dict(loans=("qma_flag", "size"), qma_loans=("qma_flag", "sum"),
                 qma_active=("qma_active", "sum"), min_seasoning=("seasoning", "min"))
        if has_amt:
            a.update(disbursed=("disbursed_amount", "sum"), qma_amount=("qma_amount", "sum"))
        s = loans.groupby(g_cols).agg(**a).reset_index()
        s["qma_%"] = safe_div(s["qma_loans"], s["loans"]) * 100
        if has_amt:
            s["qma_amount_%"] = safe_div(s["qma_amount"], s["disbursed"]) * 100
        s["status"] = np.where(s["min_seasoning"] >= n_mob, "Matured", "Seasoning")
        return s.round(2)

    summ = summarise(["cohort"])
    mat = summ[summ["status"] == "Matured"]
    mat_loans = loans[loans["seasoning"] >= n_mob]
    overall = float(safe_div(mat_loans["qma_flag"].sum(), len(mat_loans))) * 100 if len(mat_loans) else np.nan
    worst = mat.loc[mat["qma_%"].idxmax()] if not mat.empty and mat["qma_%"].notna().any() else None
    kp = [("Loans analysed", fmt_int(len(loans)), f"{len(summ)} cohorts", "navy"),
          ("QMA loans (matured)", fmt_int(mat_loans["qma_flag"].sum()), f"DPD > {thr} within {n_mob} MOB", "red"),
          ("QMA rate (matured)", fmt_pct(overall), "count based", "amber"),
          ("QMA still active", fmt_int(mat_loans["qma_active"].sum()), f"present on {latest:%d-%b-%Y}", ""),
          ("Worst cohort", "-" if worst is None else str(worst["cohort"]), "" if worst is None else fmt_pct(worst["qma_%"]), "red")]
    kpi_cards(kp)
    note(f"Cohorts marked <b>Seasoning</b> have not yet completed {n_mob} MOB on the latest snapshot ({latest:%d-%b-%Y}); their QMA % can still increase.")

    fig = px.bar(summ, x="cohort", y="qma_%", color="status", text="qma_%",
                 color_discrete_map={"Matured": NAVY, "Seasoning": "#CBD5E1"},
                 labels={"qma_%": "QMA %", "cohort": "Disbursement cohort"})
    fig.update_traces(texttemplate="%{text:.1f}", textposition="outside")
    fig.update_xaxes(type="category")
    show_chart(style_fig(fig, 380, f"QMA % by {grain.lower()} cohort"))

    dim_summ = None
    if dim != "None":
        dim_summ = summarise([dim])
        dm = mat_loans.groupby(dim).agg(loans=("qma_flag", "size"), qma=("qma_flag", "sum")).reset_index()
        dm["qma_%"] = safe_div(dm["qma"], dm["loans"]) * 100
        dm = dm.sort_values("qma_%", ascending=False).head(20)
        fig = px.bar(dm, x=dim, y="qma_%", color="qma_%", color_continuous_scale=RISK_SCALE, text="qma_%",
                     labels={"qma_%": "QMA %"})
        fig.update_traces(texttemplate="%{text:.1f}", textposition="outside")
        fig.update_xaxes(type="category")
        show_chart(style_fig(fig, 360, f"QMA % by {dim} (matured loans, top 20)"))

    section("Cohort summary")
    show_df(summ)
    qlist = dates_to_text(loans[loans["qma_flag"]].reset_index())
    with st.expander(f"QMA loan list ({len(qlist):,} loans)"):
        show_df(qlist.head(500), height=320)
    sheets = {"Summary": summary_frame("qma", {"Grain": grain, "MOB window": n_mob, "Threshold": f"DPD > {thr}"}, kp),
              "QMA_by_Cohort": summ, "QMA_Loan_List": qlist}
    if dim_summ is not None:
        sheets[f"QMA_by_{dim}"] = dim_summ
    download_excel(sheets, "qma_report.xlsx", "qm_dl")


# ---------------------------------------------------------------------
# 11. MODULE: NON-STARTER
# ---------------------------------------------------------------------
def pick_as_of(df: pd.DataFrame, key: str):
    """If snapshot_date exists the user picks a month-end; otherwise an as-of date."""
    if "snapshot_date" in df.columns and df["snapshot_date"].notna().any():
        snaps = sorted(df["snapshot_date"].dropna().unique(), reverse=True)
        as_of = st.selectbox("As-of snapshot", snaps, format_func=lambda x: pd.Timestamp(x).strftime("%d-%b-%Y"), key=key)
        as_of = pd.Timestamp(as_of)
        out = df[df["snapshot_date"] == as_of]
    else:
        as_of = pd.Timestamp(st.date_input("As-of date", value=date.today(), key=key))
        out = df
    return out.drop_duplicates("loan_id", keep="last").copy(), as_of


def render_non_starter():
    module_header("non_starter")
    df = data_input("non_starter", "ns")
    if df is None:
        return
    c1, c2, c3 = st.columns(3)
    with c1:
        d, as_of = pick_as_of(df, "ns_asof")
    grace = c2.slider("Grace days after first EMI", 0, 60, 15, key="ns_grace")
    min_loans = c3.slider("Min loans for ranking", 5, 100, 20, key="ns_min")

    d["eligible"] = (d["first_emi_date"] + pd.to_timedelta(grace, unit="D")) <= as_of
    d["non_starter"] = d["eligible"] & (d["emi_paid_count"] <= 0) & (d["dpd"] > 0)
    expo = "pos" if "pos" in d.columns else ("disbursed_amount" if "disbursed_amount" in d.columns else None)
    el = d[d["eligible"]]
    ns = d[d["non_starter"]]
    rate = float(safe_div(len(ns), len(el))) * 100 if len(el) else np.nan
    kp = [("Eligible loans", fmt_int(len(el)), f"first EMI + {grace}d ≤ {as_of:%d-%b-%Y}", "navy"),
          ("Non-starters", fmt_int(len(ns)), "0 EMI paid, DPD > 0", "red"),
          ("Non-starter rate", fmt_pct(rate), "of eligible loans", "amber"),
          ("NS exposure", fmt_amt(ns[expo].sum()) if expo else "-", expo or "no amount column", ""),
          ("NS with DPD > 90", fmt_int((ns["dpd"] > 90).sum()), "likely loss", "red")]
    kpi_cards(kp)
    if el.empty:
        st.warning("No loans have crossed first EMI + grace days on this as-of date.")
        return

    el = el.assign(disb_month=el["disbursement_date"].dt.to_period("M").astype(str))
    bym = el.groupby("disb_month").agg(eligible=("loan_id", "size"), non_starters=("non_starter", "sum")).reset_index()
    bym["ns_%"] = (safe_div(bym["non_starters"], bym["eligible"]) * 100).round(2)
    fig = px.bar(bym, x="disb_month", y="ns_%", text="ns_%", color="ns_%", color_continuous_scale=RISK_SCALE,
                 labels={"disb_month": "Disbursement month", "ns_%": "Non-starter %"})
    fig.update_traces(texttemplate="%{text:.1f}", textposition="outside")
    fig.update_xaxes(type="category")
    show_chart(style_fig(fig, 360, "Non-starter % by disbursement month"))

    sheets = {"Summary": summary_frame("non_starter", {"As-of": f"{as_of:%d-%b-%Y}", "Grace days": grace}, kp),
              "NS_by_Disb_Month": bym}
    dims = available_dims(el)
    if dims:
        dim = st.selectbox("Rank non-starters by", dims, key="ns_dim")
        for dcol in dims:
            g = el.groupby(dcol).agg(eligible=("loan_id", "size"), non_starters=("non_starter", "sum")).reset_index()
            g["ns_%"] = (safe_div(g["non_starters"], g["eligible"]) * 100).round(2)
            sheets[f"NS_by_{dcol}"] = g.sort_values("ns_%", ascending=False)
        g = sheets[f"NS_by_{dim}"]
        g = g[g["eligible"] >= min_loans].head(15)
        cA, cB = st.columns([3, 2])
        with cA:
            fig = px.bar(g, y=dim, x="ns_%", orientation="h", color="ns_%", color_continuous_scale=RISK_SCALE,
                         text="ns_%", labels={"ns_%": "Non-starter %"})
            fig.update_traces(texttemplate="%{text:.1f}%", textposition="outside")
            fig.update_yaxes(type="category", autorange="reversed")
            show_chart(style_fig(fig, 420, f"Top 15 {dim} by non-starter % (≥ {min_loans} loans)"))
        with cB:
            bk = dpd_bucket(ns["dpd"]).value_counts().reindex(BUCKETS[1:]).fillna(0).reset_index()
            bk.columns = ["bucket", "loans"]
            fig = px.pie(bk, names="bucket", values="loans", hole=0.55, color="bucket", color_discrete_map=BUCKET_COLORS)
            show_chart(style_fig(fig, 420, "Non-starters by DPD bucket"))
    nsl = dates_to_text(ns.drop(columns=["eligible", "non_starter"]))
    with st.expander(f"Non-starter loan list ({len(nsl):,})"):
        show_df(nsl.head(500), height=320)
    sheets["NS_Loan_List"] = nsl
    download_excel(sheets, "non_starter_report.xlsx", "ns_dl")


# ---------------------------------------------------------------------
# 12. MODULE: FRAUD EWS
# ---------------------------------------------------------------------
EWS_RULES = [
    # code, name, default weight, needed columns
    ("R01", "Non-starter (no EMI paid after due)", 30, ["first_emi_date", "emi_paid_count", "dpd"]),
    ("R02", "Early default (DPD > 30, slipped within 90 days of first EMI)", 20, ["disbursement_date", "dpd"]),
    ("R03", "Mobile shared by multiple customers", 15, ["mobile_no", "customer_id"]),
    ("R04", "Bank account shared by multiple customers", 15, ["bank_account_no", "customer_id"]),
    ("R05", "KYC ID shared by multiple customers", 20, ["kyc_id", "customer_id"]),
    ("R06", "Repeat loan to same customer within 30 days", 10, ["customer_id", "disbursement_date"]),
    ("R07", "Ticket size > 2x product median", 10, ["disbursed_amount"]),
    ("R08", "Same-day disbursal (application = disbursal date)", 5, ["application_date", "disbursement_date"]),
    ("R09", "Officer with abnormal bad-loan rate (> mean + 2 SD)", 15, ["officer_id", "dpd"]),
    ("R10", "Customer age outside 18-60 at disbursal", 10, ["dob", "disbursement_date"]),
]


def shared_flag(d, col):
    v = d[col].map(lambda x: "" if pd.isna(x) else str(x).strip())
    valid = v.str.len() >= 6
    n = d[valid].groupby(col)["customer_id"].transform("nunique")
    return n.reindex(d.index).fillna(1) > 1


def compute_ews(d: pd.DataFrame, as_of: pd.Timestamp) -> dict:
    flags = {}
    ref = d["snapshot_date"] if "snapshot_date" in d.columns else pd.Series(as_of, index=d.index)
    cols = set(d.columns)
    for code, _n, _w, need in EWS_RULES:
        if not set(need) <= cols:
            continue
        if code == "R01":
            f = (d["emi_paid_count"] <= 0) & (d["dpd"] > 0) & (d["first_emi_date"] <= ref)
        elif code == "R02":
            # delinquency start date = as-of date - DPD ; early if it started within 90 days of first EMI
            anchor = d["first_emi_date"] if "first_emi_date" in cols else d["disbursement_date"] + pd.Timedelta(days=30)
            start = ref - pd.to_timedelta(d["dpd"].clip(lower=0), unit="D")
            f = (d["dpd"] > 30) & (start <= anchor + pd.Timedelta(days=90))
        elif code == "R03":
            f = shared_flag(d, "mobile_no")
        elif code == "R04":
            f = shared_flag(d, "bank_account_no")
        elif code == "R05":
            f = shared_flag(d, "kyc_id")
        elif code == "R06":
            s = d.sort_values(["customer_id", "disbursement_date"])
            gap_prev = s.groupby("customer_id")["disbursement_date"].diff().dt.days
            gap_next = s.groupby("customer_id")["disbursement_date"].diff(-1).dt.days.abs()
            f = ((gap_prev <= 30) | (gap_next <= 30)).reindex(d.index, fill_value=False)
        elif code == "R07":
            med = d.groupby("product")["disbursed_amount"].transform("median") if "product" in cols \
                else pd.Series(d["disbursed_amount"].median(), index=d.index)
            f = d["disbursed_amount"] > 2 * med
        elif code == "R08":
            f = (d["disbursement_date"] - d["application_date"]).dt.days <= 0
        elif code == "R09":
            bad = (d["dpd"] > 30) | flags.get("R01", pd.Series(False, index=d.index))
            g = pd.DataFrame({"o": d["officer_id"], "b": bad}).groupby("o")["b"].agg(["size", "mean"])
            g = g[g["size"] >= 10]
            cut = g["mean"].mean() + 2 * g["mean"].std() if len(g) > 2 else np.inf
            f = d["officer_id"].isin(g[g["mean"] > cut].index)
        elif code == "R10":
            age = (d["disbursement_date"] - d["dob"]).dt.days / 365.25
            f = age.notna() & ((age < 18) | (age > 60))
        flags[code] = pd.Series(f, index=d.index).fillna(False).astype(bool)
    return flags


def render_fraud_ews():
    module_header("fraud_ews")
    note("This is a <b>screening</b> score to prioritise field verification / audit - a flag is not proof of fraud.")
    df = data_input("fraud_ews", "fe")
    if df is None:
        return
    c1, c2, c3 = st.columns(3)
    with c1:
        if "snapshot_date" in df.columns and df["snapshot_date"].notna().any():
            snaps = sorted(df["snapshot_date"].dropna().unique(), reverse=True)
            as_of = pd.Timestamp(st.selectbox("As-of snapshot", snaps, key="fe_asof",
                                              format_func=lambda x: pd.Timestamp(x).strftime("%d-%b-%Y")))
            # latest record of EVERY loan up to the as-of date (closed loans are screened too)
            d = df[df["snapshot_date"] <= as_of].sort_values("snapshot_date").drop_duplicates("loan_id", keep="last").copy()
        else:
            as_of = pd.Timestamp(st.date_input("As-of date", value=date.today(), key="fe_asof"))
            d = df.drop_duplicates("loan_id", keep="last").copy()
    hi = c2.slider("High risk score ≥", 20, 100, 50, 5, key="fe_hi")
    med = c3.slider("Medium risk score ≥", 5, 95, 25, 5, key="fe_med")
    with st.expander("⚖️ Rule weights (edit if needed)"):
        wc = st.columns(5)
        weights = {code: wc[i % 5].number_input(f"{code} weight", 0, 100, w, 5, key=f"fe_w_{code}", help=name)
                   for i, (code, name, w, _n) in enumerate(EWS_RULES)}

    d = d.reset_index(drop=True)
    flags = compute_ews(d, as_of)
    names = {c: n for c, n, _w, _n in EWS_RULES}
    status = pd.DataFrame([{"Rule": c, "Description": n, "Weight": weights[c],
                            "Status": "Applied" if c in flags else "Skipped - needs " + ", ".join(nd),
                            "Loans hit": int(flags[c].sum()) if c in flags else 0}
                           for c, n, _w, nd in EWS_RULES])
    score = pd.Series(0.0, index=d.index)
    hit_lists = [[] for _ in range(len(d))]
    for c, f in flags.items():
        score += f.astype(float) * weights[c]
        for i in np.flatnonzero(f.values):
            hit_lists[i].append(c)
    d["ews_score"] = score.clip(upper=100)
    d["ews_band"] = np.select([d["ews_score"] >= hi, d["ews_score"] >= med, d["ews_score"] > 0],
                              ["High", "Medium", "Low"], default="No flag")
    d["rules_hit"] = ["; ".join(h) for h in hit_lists]
    expo = "pos" if "pos" in d.columns else "disbursed_amount"
    high = d[d["ews_band"] == "High"]
    kp = [("Loans screened", fmt_int(len(d)), f"{len(flags)} of {len(EWS_RULES)} rules applied", "navy"),
          ("Flagged (score > 0)", fmt_int((d["ews_score"] > 0).sum()), fmt_pct((d["ews_score"] > 0).mean() * 100), "amber"),
          ("High risk", fmt_int(len(high)), fmt_pct(len(high) / max(len(d), 1) * 100), "red"),
          ("High-risk exposure", fmt_amt(high[expo].sum()), expo, "red"),
          ("Medium risk", fmt_int((d["ews_band"] == "Medium").sum()), f"score {med}-{hi - 1}", "")]
    kpi_cards(kp)

    cA, cB = st.columns([3, 2])
    with cA:
        rs = status[status["Status"] == "Applied"].copy()
        rs["label"] = rs["Rule"] + " · " + rs["Description"]
        fig = px.bar(rs.sort_values("Loans hit"), x="Loans hit", y="label", orientation="h", text="Loans hit",
                     color="Weight", color_continuous_scale=RISK_SCALE)
        fig.update_yaxes(title=None, type="category")
        show_chart(style_fig(fig, 420, "Red-flag hits by rule"))
    with cB:
        bc = d["ews_band"].value_counts().reindex(["High", "Medium", "Low", "No flag"]).fillna(0).reset_index()
        bc.columns = ["band", "loans"]
        fig = px.pie(bc, names="band", values="loans", hole=0.55, color="band", color_discrete_map=BAND_COLORS)
        show_chart(style_fig(fig, 420, "Risk band mix"))

    sheets = {"Summary": summary_frame("fraud_ews", {"As-of": f"{as_of:%d-%b-%Y}", "High ≥": hi, "Medium ≥": med}, kp),
              "Rule_Status": status}
    dims = available_dims(d, ("branch", "officer_id", "state", "product"))
    if dims:
        dim = st.selectbox("Hotspots by", dims, key="fe_dim")
        for dcol in dims:
            g = d.groupby(dcol).agg(loans=("loan_id", "size"),
                                    high=("ews_band", lambda s: int((s == "High").sum())),
                                    medium=("ews_band", lambda s: int((s == "Medium").sum())),
                                    avg_score=("ews_score", "mean")).reset_index()
            g["high_%"] = (safe_div(g["high"], g["loans"]) * 100).round(2)
            sheets[f"Hotspot_{dcol}"] = g.sort_values(["high", "medium"], ascending=False).round(2)
        g = sheets[f"Hotspot_{dim}"].head(15)
        gm = g.melt(id_vars=dim, value_vars=["high", "medium"], var_name="band", value_name="loan_count")
        gm["band"] = gm["band"].str.title()
        fig = px.bar(gm, x=dim, y="loan_count", color="band", barmode="stack", color_discrete_map=BAND_COLORS,
                     labels={"loan_count": "Loans"})
        fig.update_xaxes(type="category")
        show_chart(style_fig(fig, 360, f"Top 15 {dim} by high / medium risk loans"))

    section("Rule status")
    show_df(status)
    out = d[d["ews_score"] > 0].sort_values("ews_score", ascending=False).copy()
    out["rule_names"] = out["rules_hit"].map(lambda s: " | ".join(names[c] for c in s.split("; ") if c in names))
    out = dates_to_text(out)
    front = ["loan_id", "customer_id", "ews_score", "ews_band", "rules_hit", "rule_names"]
    out = out[front + [c for c in out.columns if c not in front]]
    with st.expander(f"Flagged loan list ({len(out):,}) - sorted by score"):
        show_df(out.head(500), height=340)
    sheets["Flagged_Loans"] = out
    download_excel(sheets, "fraud_ews_report.xlsx", "fe_dl")


# ---------------------------------------------------------------------
# 13. MODULE: PAR & BUCKET HEALTH
# ---------------------------------------------------------------------
def par_metrics(g: pd.DataFrame) -> dict:
    pos = g["pos"].sum()
    out = {"loans": g["loan_id"].nunique(), "pos": pos}
    for x in (0, 30, 60, 90):
        out[f"par{x if x else 1}_%"] = float(safe_div(g.loc[g["dpd"] > x, "pos"].sum(), pos)) * 100
    return out


def render_par():
    module_header("par")
    df = data_input("par", "pa")
    if df is None:
        return
    d = df.copy()
    d["month"] = d["snapshot_date"].dt.to_period("M")
    d = d.sort_values("snapshot_date").drop_duplicates(["loan_id", "month"], keep="last")
    d = d[d["pos"] > 0]
    if d.empty:
        st.warning("No loans with POS > 0 found.")
        return
    d["bucket"] = dpd_bucket(d["dpd"])
    months = sorted(d["month"].unique(), reverse=True)
    c1, c2 = st.columns(2)
    m_sel = c1.selectbox("As-of month", months, format_func=str, key="pa_month")
    dims = available_dims(d, ("state", "district", "branch", "product"))
    dim = c2.selectbox("Breakdown by", dims if dims else ["(no dimension columns)"], key="pa_dim")
    cur = d[d["month"] == m_sel]
    prev = d[d["month"] == m_sel - 1]
    pm = par_metrics(cur)
    pp = par_metrics(prev) if not prev.empty else None

    def delta(k):
        if pp is None:
            return "no previous month"
        ch = pm[k] - pp[k]
        return f"{'▲' if ch > 0 else '▼'} {abs(ch):.2f} pp MoM"
    kp = [("Active loans", fmt_int(pm["loans"]), f"as of {m_sel}", "navy"),
          ("POS", fmt_amt(pm["pos"]), "principal outstanding", "navy"),
          ("PAR 1+", fmt_pct(pm["par1_%"]), delta("par1_%"), "amber"),
          ("PAR 30+", fmt_pct(pm["par30_%"]), delta("par30_%"), "red"),
          ("PAR 60+", fmt_pct(pm["par60_%"]), delta("par60_%"), "red"),
          ("PAR 90+", fmt_pct(pm["par90_%"]), delta("par90_%"), "red")]
    kpi_cards(kp)

    bk = cur.groupby("bucket").agg(loans=("loan_id", "nunique"), pos=("pos", "sum")).reindex(BUCKETS).fillna(0).reset_index()
    bk["pos_%"] = (safe_div(bk["pos"], bk["pos"].sum()) * 100).round(2)
    tr = pd.DataFrame([{"month": str(m), **par_metrics(g)} for m, g in d.groupby("month")])
    cA, cB = st.columns(2)
    with cA:
        fig = px.bar(bk, x="bucket", y="pos_%", color="bucket", text="pos_%", color_discrete_map=BUCKET_COLORS,
                     labels={"pos_%": "% of POS"})
        fig.update_traces(texttemplate="%{text:.2f}%", textposition="outside")
        fig.update_layout(showlegend=False)
        show_chart(style_fig(fig, 360, "POS mix by DPD bucket"))
    with cB:
        tl = tr.melt(id_vars="month", value_vars=["par1_%", "par30_%", "par60_%", "par90_%"], var_name="metric", value_name="pct")
        fig = px.line(tl, x="month", y="pct", color="metric", markers=True,
                      color_discrete_map={"par1_%": "#1F5FA8", "par30_%": "#F08A3C", "par60_%": "#D73027", "par90_%": "#A50026"},
                      labels={"pct": "% of POS", "month": ""})
        show_chart(style_fig(fig, 360, "PAR trend"))

    sheets = {"Summary": summary_frame("par", {"As-of month": str(m_sel)}, kp), "Bucket_Mix": bk,
              "PAR_Trend": tr.round(4)}
    if dims:
        g = pd.DataFrame([{dim: k, **par_metrics(v)} for k, v in cur.groupby(dim)])
        g["pos_share_%"] = safe_div(g["pos"], g["pos"].sum()) * 100
        g = g.sort_values("pos", ascending=False).round(2)
        top10 = g["pos_share_%"].head(10).sum()
        note(f"<b>Concentration:</b> top 10 {dim} values hold <b>{top10:.1f}%</b> of POS · {len(g)} {dim} values in total.")
        gg = g.head(25)
        fig = go.Figure()
        fig.add_bar(x=gg[dim], y=gg["pos"], name="POS", marker_color="#C9D8EC", yaxis="y")
        fig.add_scatter(x=gg[dim], y=gg["par30_%"], name="PAR 30+ %", mode="lines+markers", marker_color="#F08A3C", yaxis="y2")
        fig.add_scatter(x=gg[dim], y=gg["par90_%"], name="PAR 90+ %", mode="lines+markers", marker_color="#A50026", yaxis="y2")
        fig.update_layout(yaxis=dict(title="POS"), yaxis2=dict(title="PAR %", overlaying="y", side="right", showgrid=False))
        fig.update_xaxes(type="category")
        show_chart(style_fig(fig, 400, f"POS and PAR by {dim} (top 25 by POS)"))
        section(f"PAR by {dim}")
        show_df(g)
        sheets[f"PAR_by_{dim}"] = g
    download_excel(sheets, "par_report.xlsx", "pa_dl")


# ---------------------------------------------------------------------
# 14. MODULE: COLLECTION EFFICIENCY
# ---------------------------------------------------------------------
def ce_table(g: pd.DataFrame, by, has_arr: bool) -> pd.DataFrame:
    cols = ["demand_amount", "collected_amount"] + (["arrear_collected"] if has_arr else [])
    t = g.groupby(by)[cols].sum().reset_index()
    t["current_ce_%"] = safe_div(t["collected_amount"], t["demand_amount"]) * 100
    if has_arr:
        t["overall_ce_%"] = safe_div(t["collected_amount"] + t["arrear_collected"], t["demand_amount"]) * 100
    return t.round(2)


def render_collection():
    module_header("collection")
    df = data_input("collection", "ce")
    if df is None:
        return
    d = df.copy()
    d["month"] = d["due_month"].dt.to_period("M").astype(str)
    has_arr = "arrear_collected" in d.columns
    months = sorted(d["month"].unique(), reverse=True)
    c1, c2, c3 = st.columns(3)
    m_sel = c1.selectbox("Month", months, key="ce_month")
    target = c2.slider("Target CE %", 80.0, 100.0, 98.0, 0.5, key="ce_target")
    dims = available_dims(d, ("state", "branch", "product"))
    dim = c3.selectbox("Breakdown by", dims if dims else ["(no dimension columns)"], key="ce_dim")

    tr = ce_table(d, "month", has_arr)
    cur = tr[tr["month"] == m_sel].iloc[0]
    prev = tr[tr["month"] < m_sel].tail(1)
    mom = "" if prev.empty else f"{cur['current_ce_%'] - prev['current_ce_%'].iloc[0]:+.2f} pp MoM"
    below, gd = None, None
    if dims:
        gd = ce_table(d[d["month"] == m_sel], dim, has_arr)
        below = int((gd["current_ce_%"] < target).sum())
    kp = [("Demand", fmt_amt(cur["demand_amount"]), m_sel, "navy"),
          ("Collected (current)", fmt_amt(cur["collected_amount"]), "against current demand", ""),
          ("Current CE %", fmt_pct(cur["current_ce_%"]), mom, "amber" if cur["current_ce_%"] >= target else "red"),
          ("Overall CE %", fmt_pct(cur["overall_ce_%"]) if has_arr else "-", "incl. arrear collection", ""),
          (f"{dim} below target" if dims else "Below target", "-" if below is None else fmt_int(below), f"target {target:.1f}%", "red")]
    kpi_cards(kp)

    fig = go.Figure()
    fig.add_bar(x=tr["month"], y=tr["demand_amount"], name="Demand", marker_color="#C9D8EC")
    fig.add_bar(x=tr["month"], y=tr["collected_amount"], name="Collected", marker_color="#1F5FA8")
    fig.add_scatter(x=tr["month"], y=tr["current_ce_%"], name="Current CE %", mode="lines+markers", marker_color=NAVY, yaxis="y2")
    if has_arr:
        fig.add_scatter(x=tr["month"], y=tr["overall_ce_%"], name="Overall CE %", mode="lines+markers", marker_color=ORANGE, yaxis="y2")
    fig.add_hline(y=target, line_dash="dot", line_color=RED, yref="y2")
    fig.update_layout(barmode="group", yaxis=dict(title="Amount"),
                      yaxis2=dict(title="CE %", overlaying="y", side="right", showgrid=False))
    fig.update_xaxes(type="category")
    show_chart(style_fig(fig, 400, "Demand vs collection trend"))

    sheets = {"Summary": summary_frame("collection", {"Month": m_sel, "Target CE %": target}, kp), "CE_Monthly": tr}
    if dims and gd is not None:
        gd = gd.sort_values("current_ce_%")
        gd["status"] = np.where(gd["current_ce_%"] >= target, "On / above target", "Below target")
        gg = gd.head(25)
        fig = px.bar(gg, x=dim, y="current_ce_%", color="status", text="current_ce_%",
                     color_discrete_map={"On / above target": "#1A9850", "Below target": "#D73027"},
                     labels={"current_ce_%": "Current CE %"})
        fig.update_traces(texttemplate="%{text:.1f}", textposition="outside")
        fig.add_hline(y=target, line_dash="dot", line_color=NAVY)
        fig.update_xaxes(type="category")
        show_chart(style_fig(fig, 380, f"Lowest 25 {dim} by CE % · {m_sel}"))
        section(f"CE by {dim} · {m_sel}")
        show_df(gd)
        sheets[f"CE_by_{dim}_{m_sel}"[:31]] = gd
        sheets[f"CE_{dim}_by_month"[:31]] = ce_table(d, ["month", dim], has_arr)
    download_excel(sheets, "collection_efficiency_report.xlsx", "ce_dl")


# ---------------------------------------------------------------------
# 15. HOME / DATA FORMAT GUIDE
# ---------------------------------------------------------------------
def render_home():
    section("Analytics modules")
    cards = "".join(f'<div class="cm-card"><h4>{m["icon"]} {m["title"]}</h4><p>{m["purpose"]}</p></div>' for m in MODULES.values())
    html(f'<div class="cm-cards">{cards}</div>')
    note("Upload your portfolio file in any module tab - the tool detects your columns, runs the risk logic in memory "
         "and gives you a <b>summary</b>, <b>colour charts</b> and an <b>Excel report</b>. "
         "<b>No database connection</b> is used and uploaded data is not stored.")
    section("Data format guide")
    c1, c2 = st.columns([1, 2])
    with c1:
        mod = st.selectbox("Module", list(MODULES.keys()), format_func=lambda k: f"{MODULES[k]['icon']} {MODULES[k]['title']}", key="home_mod")
        note(f"<b>Data shape:</b> {MODULES[mod]['data_shape']}")
        st.download_button("⬇️ This template (CSV)", data=template_frame(mod).to_csv(index=False).encode("utf-8"),
                           file_name=f"template_{mod}.csv", mime="text/csv", key="home_tmpl_csv")
        if st.button("Prepare all templates (Excel)", key="home_all_btn"):
            sheets = {"README": pd.concat([format_table(k).assign(Module=MODULES[k]["title"]) for k in MODULES], ignore_index=True)}
            sheets.update({k: template_frame(k) for k in MODULES})
            st.download_button("⬇️ Download all templates", data=to_excel_bytes(sheets), file_name="camel_risk_templates.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="home_all_dl")
    with c2:
        show_df(format_table(mod))
    st.caption("Sample rows")
    show_df(template_frame(mod))
    section("DPD bucket definitions used")
    show_df(pd.DataFrame({"Bucket": BUCKETS, "DPD range": ["0", "1 - 30", "31 - 60", "61 - 90", "91 - 180", "181 +"]}))


# ---------------------------------------------------------------------
# 16. PAGE SHELL (nav bar + hero + tabs + footer)
# ---------------------------------------------------------------------
STUDIO_TABS = [
    ("🏠 Home & Formats", render_home),
    ("📊 Static Pool", render_static_pool),
    ("🔄 Roll Rate", render_roll_rate),
    ("⏱️ QMA", render_qma),
    ("🚫 Non-Starter", render_non_starter),
    ("🛡️ Fraud EWS", render_fraud_ews),
    ("📈 PAR & Buckets", render_par),
    ("💰 Collection Eff.", render_collection),
]


def render_studio_tabs():
    tabs = st.tabs([t for t, _ in STUDIO_TABS])
    for tab, (_t, fn) in zip(tabs, STUDIO_TABS):
        with tab:
            fn()


def render_header():
    html(f"""
    <div class="cm-nav">
      <div class="cm-brand"><div class="cm-logo">🐪</div>
        <div><div class="cm-name">Camel <span>NBFC Analytics</span></div><div class="cm-tagline">{APP_SUB}</div></div></div>
      <div class="cm-nav-right">
        <span class="cm-chip"><span class="dot"></span>Secure · in-memory only</span>
        <span class="cm-chip">🔌 No DB connection</span>
        <span class="cm-chip">📥 Excel export</span>
      </div>
    </div>
    <div class="cm-hero"><div class="cm-hero-grid">
      <div>
        <span class="cm-eyebrow">Risk Analytics Studio · 7 modules</span>
        <h1>Portfolio risk insights, <span>from your own data.</span></h1>
        <p>Upload a CSV or Excel file and get static pool, roll rate, QMA, non-starter, fraud EWS, PAR and
        collection efficiency analysis - with colour dashboards and a ready Excel report.</p>
      </div>
      <div class="cm-steps-mini">
        <div class="cm-step-mini"><b>1 · Pick a module</b><span>Choose a tab below</span></div>
        <div class="cm-step-mini"><b>2 · Check format</b><span>Download the template</span></div>
        <div class="cm-step-mini"><b>3 · Upload data</b><span>Columns auto-mapped</span></div>
        <div class="cm-step-mini"><b>4 · Export</b><span>One-click Excel report</span></div>
      </div>
    </div></div>""")


def render_footer():
    mods = "".join(f"<li>{m['icon']} {m['title']}</li>" for m in MODULES.values())
    html(f"""
    <div class="cm-foot"><div class="cm-foot-grid">
      <div><h4>🐪 {APP_NAME}</h4><p>{APP_SUB} - upload-only portfolio risk analytics for NBFCs, MFIs and HFCs.
        Files are processed in memory for your session only and are never stored.</p></div>
      <div><h4>Modules</h4><ul>{mods}</ul></div>
      <div><h4>Contact</h4><p>✉️ {CONTACT_EMAIL}</p><p>📍 {CONTACT_ADDRESS}</p></div>
    </div>
    <div class="cm-foot-bottom"><span>© {date.today().year} {APP_NAME} · All rights reserved</span>
      <span>Developed by <b style="color:#fff">{DEVELOPER}</b></span></div>
    </div>""")


def main():
    st.set_page_config(page_title=f"{APP_NAME} · {APP_SUB}", page_icon="🐪", layout="wide",
                       initial_sidebar_state="collapsed")
    inject_css()
    render_header()
    render_studio_tabs()
    render_footer()


if __name__ == "__main__":
    main()

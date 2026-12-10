import streamlit as st
import pandas as pd
import os
import io
import plotly.express as px
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

# Page Config
st.set_page_config(page_title="JTM ERP", layout="wide", page_icon="📊", initial_sidebar_state="expanded")

# Custom CSS for Professional Look
st.markdown("""
<style>
    .stMetric { background-color: #f8f9fa; padding: 15px; border-radius: 10px; box-shadow: 0 2px 4px rgba(0,0,0,0.05); }
    .stMetric label { color: #555 !important; font-weight: 600; }
    .stMetric div[data-testid="stMetricValue"] { color: #1F4E78 !important; }
    h1, h2, h3 { color: #1F4E78; }
</style>
""", unsafe_allow_html=True)

# ==================== USERS ====================
USERS = {
    "admin": {"password": "admin123", "branch": "ALL", "name": "System Admin"},
    "tando": {"password": "tando123", "branch": "JTM-Male (Tando Adam)", "name": "Tando Adam"},
    "moro": {"password": "moro123", "branch": "JTM-Male (Moro)", "name": "Moro"}
}

# ==================== DATA LOADING ====================
def safe_str(v): return str(v).strip() if pd.notna(v) else None
def safe_float(v):
    try: return float(v) if pd.notna(v) and str(v).strip() != '' else 0.0
    except: return 0.0

@st.cache_data
def load_collections():
    csv_files = [f for f in os.listdir('.') if f.endswith('.csv') and 'collection_new' in f]
    if not csv_files: return pd.DataFrame()
    latest_csv = sorted(csv_files)[-1] 
    
    df = pd.read_csv(latest_csv, skiprows=3, low_memory=False)
    df = df.dropna(subset=["S No."])
    df["Amount"] = df["Amount"].apply(safe_float)
    return df

@st.cache_data
def load_mis_data():
    oct_file = next((f for f in os.listdir('.') if 'October' in f and f.endswith('.xlsx')), None)
    nov_file = next((f for f in os.listdir('.') if 'November' in f and f.endswith('.xlsx')), None)
    
    oct_df, nov_df = pd.DataFrame(), pd.DataFrame()
    
    if oct_file:
        try:
            oct_df = pd.read_excel(oct_file, sheet_name='Sheet1', skiprows=3)
            oct_df.columns = ['Branch', 'Expenses', 'Income']
            oct_df = oct_df.dropna(subset=['Branch'])
            oct_df = oct_df[oct_df['Branch'] != 'Grand Total']
            oct_df['Expenses'] = oct_df['Expenses'].apply(safe_float)
            oct_df['Income'] = oct_df['Income'].apply(safe_float)
        except Exception as e:
            pass
    
    if nov_file:
        try:
            nov_raw = pd.read_excel(nov_file, sheet_name=0)
            if 'Amount' in nov_raw.columns:
                nov_income = nov_raw[nov_raw['Amount'] < 0]['Amount'].sum() * -1
                nov_expense = nov_raw[nov_raw['Amount'] > 0]['Amount'].sum()
                nov_df = pd.DataFrame([{'Branch': 'November (Visible Data)', 'Expenses': nov_expense, 'Income': nov_income}])
        except:
            pass
            
    return oct_df, nov_df

# ==================== LOGIN ====================
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False

if not st.session_state.logged_in:
    st.markdown("<h1 style='text-align: center; margin-top: 50px;'>🔐 JTM ERP Login</h1>", unsafe_allow_html=True)
    col1, col2, col3 = st.columns([1,1,1])
    with col2:
        with st.form("login"):
            u = st.text_input("Username")
            p = st.text_input("Password", type="password")
            if st.form_submit_button("Login", use_container_width=True):
                if u in USERS and USERS[u]["password"] == p:
                    st.session_state.logged_in = True
                    st.session_state.role = u
                    st.rerun()
                else:
                    st.error("Ghalat details")
    st.stop()

# ==================== SIDEBAR ====================
with st.sidebar:
    st.title("📊 JTM ERP")
    st.success(f"👤 {USERS[st.session_state.role]['name']}")
    st.markdown("---")
    menu = st.radio("Menu", ["📊 Main Dashboard", "📦 Box Collections", "💰 Financial MIS", "📥 Download Reports"])
    st.markdown("---")
    if st.button("Logout", use_container_width=True):
        st.session_state.logged_in = False
        st.rerun()

# ==================== MAIN APP ====================
df_col = load_collections()
df_oct, df_nov = load_mis_data()

if st.session_state.role != 'admin' and not df_col.empty:
    branch_name = USERS[st.session_state.role]['branch']
    df_col = df_col[df_col['Branch'] == branch_name]

if menu == "📊 Main Dashboard":
    st.title("📊 Overview Dashboard")
    
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("📦 Box Collection", f"PKR {df_col['Amount'].sum() if not df_col.empty else 0:,.0f}")
    c2.metric("📋 Total Records", f"{len(df_col)}")
    
    if not df_oct.empty:
        total_inc = df_oct['Income'].sum()
        total_exp = df_oct['Expenses'].sum()
        c3.metric("📈 Oct Income", f"PKR {total_inc:,.0f}")
        c4.metric("📉 Oct Expenses", f"PKR {total_exp:,.0f}", delta=f"{total_inc - total_exp:,.0f} (Deficit)", delta_color="inverse")
    
    st.markdown("---")
    
    ch1, ch2 = st.columns(2)
    if not df_oct.empty:
        with ch1:
            st.subheader("October Income vs Expenses")
            fig = px.bar(df_oct, x='Branch', y=['Income', 'Expenses'], barmode='group', color_discrete_sequence=['#2ecc71', '#e74c3c'])
            fig.update_layout(xaxis_title="", yaxis_title="Amount (PKR)", legend_title="")
            st.plotly_chart(fig, use_container_width=True)
            
    with ch2:
        st.subheader("Box Collections (City-wise)")
        if not df_col.empty:
            city_df = df_col.groupby('City')['Amount'].sum().reset_index()
            fig2 = px.pie(city_df, names='City', values='Amount', hole=0.4, color_discrete_sequence=px.colors.sequential.Blues_r)
            st.plotly_chart(fig2, use_container_width=True)

elif menu == "📦 Box Collections":
    st.title("📦 Box Collections (ATIYAT)")
    
    st.sidebar.markdown("### Filters")
    city = st.sidebar.multiselect("City", df_col['City'].unique() if not df_col.empty else [])
    status = st.sidebar.multiselect("Status", df_col['Collection Status'].unique() if not df_col.empty else [])
    
    fdf = df_col.copy()
    if city: fdf = fdf[fdf['City'].isin(city)]
    if status: fdf = fdf[fdf['Collection Status'].isin(status)]
    
    if not fdf.empty:
        st.dataframe(fdf[['Collection Date', 'City', 'Area', 'Madani Atyat Box Zimmadar', 'Box Code', 'Amount', 'Collection Status']], use_container_width=True, height=600)

elif menu == "💰 Financial MIS":
    st.title("💰 Financial MIS (Income & Expense)")
    st.info("Ye data October aur November ki Excel Files se read kiya gaya hai.")
    
    if not df_oct.empty:
        st.subheader("October 2026 Branch-wise Summary")
        df_oct_display = df_oct.copy()
        df_oct_display['Net'] = df_oct_display['Income'] - df_oct_display['Expenses']
        st.dataframe(df_oct_display.style.format({'Expenses': '{:,.0f}', 'Income': '{:,.0f}', 'Net': '{:,.0f}'}), use_container_width=True)
    
    if not df_nov.empty:
        st.subheader("November 2026 (Visible Data Summary)")
        st.dataframe(df_nov.style.format({'Expenses': '{:,.0f}', 'Income': '{:,.0f}'}), use_container_width=True)

elif menu == "📥 Download Reports":
    st.title("📥 Download Excel Reports")
    
    def make_excel(df_in):
        wb = Workbook()
        ws = wb.active
        ws.append(list(df_in.columns))
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
        for _, row in df_in.iterrows():
            ws.append(list(row))
        bio = io.BytesIO()
        wb.save(bio)
        bio.seek(0)
        return bio.getvalue()

    if not df_col.empty:
        st.write("**1. Box Collection Report**")
        st.download_button("⬇️ Download Collection Data", data=make_excel(df_col), file_name="collection_report.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    
    if not df_oct.empty and st.session_state.role == 'admin':
        st.write("**2. October Financial MIS**")
        st.download_button("⬇️ Download Oct MIS", data=make_excel(df_oct), file_name="oct_mis.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

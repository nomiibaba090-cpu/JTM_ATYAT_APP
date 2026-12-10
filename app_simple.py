import streamlit as st
import pandas as pd
import sqlite3
import os
import io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

st.set_page_config(page_title="JTM ATIYAT", layout="wide", page_icon="📦")

# ==================== USERS & ROLES ====================
USERS = {
    # Admin (Aap) - Sab branches ka data dikhega
    "admin": {"password": "admin123", "branch": "ALL", "name": "System Admin"},
    
    # Branch Owners (Test ke liye 2 add kiye hain, baad me badal lena)
    "tando": {"password": "tando123", "branch": "JTM-Male (Tando Adam)", "name": "Tando Adam Owner"},
    "moro": {"password": "moro123", "branch": "JTM-Male (Moro)", "name": "Moro Owner"}
}

DB_FILE = "jtm_atyat.db"
CSV_FILE = "collection_new (8).csv"

# ==================== DATABASE SETUP ====================
def init_db():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS collections (
            id INTEGER PRIMARY KEY AUTOINCREMENT, s_no INTEGER, collection_date TEXT,
            entry_datetime TEXT, city TEXT, area TEXT, division TEXT, district TEXT,
            tehsil TEXT, emp_code TEXT, zimmadar TEXT, father_name TEXT, collection_status TEXT,
            donor_type TEXT, box_code TEXT, box_type TEXT, raseed_book TEXT, raseed_number TEXT,
            amount REAL DEFAULT 0, diff_amount REAL, shop_owner TEXT, shop_name TEXT,
            business_nature TEXT, sms_number TEXT, branch TEXT, branch_code TEXT,
            deposit_status TEXT, deposit_date TEXT, supervisor TEXT, actual_amount REAL DEFAULT 0
        )
    """)
    conn.commit()
    return conn

def load_csv_to_db():
    conn = init_db()
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM collections")
    if c.fetchone()[0] > 0:
        return # Pehle se data hai

    if not os.path.exists(CSV_FILE):
        return # CSV file nahi mili

    try:
        df = pd.read_csv(CSV_FILE, skiprows=3, low_memory=False)
        df = df.dropna(subset=["S No."])
        for _, r in df.iterrows():
            c.execute("""
                INSERT INTO collections (
                    s_no, collection_date, entry_datetime, city, area, division, district,
                    tehsil, emp_code, zimmadar, father_name, collection_status, donor_type,
                    box_code, box_type, raseed_book, raseed_number, amount, diff_amount,
                    shop_owner, shop_name, business_nature, sms_number, branch, branch_code,
                    deposit_status, deposit_date, supervisor, actual_amount
                ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """, (
                safe_int(r.get("S No.")), safe_str(r.get("Collection Date")), safe_str(r.get("Entry Date Time")),
                safe_str(r.get("City")), safe_str(r.get("Area")), safe_str(r.get("Division")),
                safe_str(r.get("District / Metropolitan")), safe_str(r.get("Tehsil / Town / Zone")),
                safe_str(r.get("Emp Code")), safe_str(r.get("Madani Atyat Box Zimmadar")), safe_str(r.get("Father Name")),
                safe_str(r.get("Collection Status")), safe_str(r.get("Donor Type")), safe_str(r.get("Box Code")),
                safe_str(r.get("Box Type")), safe_str(r.get("Raseed Book Number")), safe_str(r.get("Raseed Number")),
                safe_float(r.get("Amount")), safe_float(r.get("Diff In Amount")), safe_str(r.get("Shop Owner Name")),
                safe_str(r.get("Shop Name")), safe_str(r.get("Business Nature")), safe_str(r.get("SMS Number")),
                safe_str(r.get("Branch")), safe_str(r.get("Branch Code")), safe_str(r.get("Deposit Status")),
                safe_str(r.get("Deposit Date")), safe_str(r.get("Supervisor")), safe_float(r.get("Actual Amount"))
            ))
        conn.commit()
    except Exception as e:
        st.error(f"CSV load error: {e}")

def safe_str(v):
    if pd.isna(v) or str(v).strip() == '':
        return None
    return str(v).strip()

def safe_int(v):
    try:
        if pd.isna(v) or str(v).strip() == '':
            return None
        return int(float(v))
    except:
        return None

def safe_float(v):
    try:
        if pd.isna(v) or str(v).strip() == '':
            return 0.0
        return float(v)
    except:
        return 0.0

def get_df(query, params=()):
    conn = sqlite3.connect(DB_FILE)
    df = pd.read_sql_query(query, conn, params=params)
    conn.close()
    return df

# ==================== LOGIN SYSTEM ====================
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
    st.session_state.branch = None
    st.session_state.user_name = None

if not st.session_state.logged_in:
    st.title("🔐 JTM ATIYAT — Login")
    with st.form("login_form"):
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        submit = st.form_submit_button("Login", use_container_width=True)
        
    if submit:
        if username in USERS and USERS[username]["password"] == password:
            st.session_state.logged_in = True
            st.session_state.branch = USERS[username]["branch"]
            st.session_state.user_name = USERS[username]["name"]
            st.rerun()
        else:
            st.error("❌ Ghalat username ya password")
    st.stop()

# ==================== MAIN APP ====================
load_csv_to_db() # Pehli baar chalne par data load karega

st.sidebar.success(f"👤 User: {st.session_state.user_name}")
st.sidebar.info(f"🏢 Branch: {st.session_state.branch}")
if st.sidebar.button("Logout"):
    st.session_state.logged_in = False
    st.rerun()

# Data Fetch based on Branch
if st.session_state.branch == "ALL":
    df = get_df("SELECT * FROM collections")
else:
    df = get_df("SELECT * FROM collections WHERE branch = ?", (st.session_state.branch,))

if len(df) == 0:
    st.warning("⚠️ Koi data nahi mila. (Admin se CSV upload karne ko kahein).")
    st.stop()

st.title("📦 JTM ATIYAT Box Collection")

# KPIs
k1, k2, k3, k4 = st.columns(4)
k1.metric("💰 Total Amount", f"PKR {df['amount'].sum():,.0f}")
k2.metric("📋 Records", f"{len(df)}")
k3.metric("✅ Normal", f"{(df['collection_status']=='Normal Collection').sum()}")
k4.metric("🚪 Closed/Empty", f"{((df['collection_status']=='Shop Closed') | (df['collection_status']=='Box Empty')).sum()}")

st.divider()

tab1, tab2, tab3 = st.tabs(["📊 Dashboard", "📋 Collections", "📥 Reports"])

with tab1:
    col1, col2 = st.columns(2)
    with col1:
        st.subheader("City-wise Amount")
        city_df = df.groupby("city")["amount"].sum().reset_index()
        st.bar_chart(city_df.set_index("city"))
    with col2:
        st.subheader("Status Distribution")
        status_df = df.groupby("collection_status").size().reset_index(name="count")
        st.bar_chart(status_df.set_index("collection_status"))

with tab2:
    st.subheader("Recent Collections")
    show = df[["s_no", "collection_date", "city", "zimmadar", "box_code", "collection_status", "amount", "shop_name"]].copy()
    show.columns = ["S No", "Date", "City", "Zimmadar", "Box", "Status", "Amount", "Shop"]
    st.dataframe(show, use_container_width=True)

with tab3:
    st.subheader("Download Reports")
    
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

    city_rep = df.groupby("city").agg(Records=("amount", "count"), Total=("amount", "sum")).reset_index()
    st.download_button("⬇️ Download City-wise Excel", data=make_excel(city_rep), file_name="city_wise.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    
    zim_rep = df.groupby("zimmadar").agg(Records=("amount", "count"), Total=("amount", "sum")).reset_index()
    st.download_button("⬇️ Download Zimmadar-wise Excel", data=make_excel(zim_rep), file_name="zimmadar_wise.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

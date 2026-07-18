from xml.dom.minidom import Document
import streamlit as st
import pandas as pd
import sqlite3
import os
import matplotlib.pyplot as plt
import seaborn as sns
from datetime import datetime

# Page configuration
st.set_page_config(page_title="Dynamic Finance Tracker", layout="wide", page_icon="💰")

DB_NAME = "finance_tracker.db"
EXCEL_NAME = "personal_transactions_dashboard_ready (2).xlsx"

# ==========================================
# 🔄 FIXED STATE NAVIGATION MACHINE (DYNAMIC KEYING)
# ==========================================
menu_options_list = [
    "📊 Live Dashboard View", 
    "✍️ Manage Transactions (CRUD)", 
    "📅 Monthly Financial Reports"
]

if "target_page" not in st.session_state:
    st.session_state["target_page"] = "📊 Live Dashboard View"

# 🛠️ Navigation visual sync tracker version variable
if "radio_version" not in st.session_state:
    st.session_state["radio_version"] = 0

# ==========================================
# DATABASE & EXCEL SYNCHRONIZATION ENGINES
# ==========================================
def sync_db_to_excel():
    """Strictly overwrites the Excel file with current database entries."""
    try:
        conn = sqlite3.connect(DB_NAME)
        df = pd.read_sql_query("SELECT date, description, amount, transaction_type, category, account_name FROM transactions", conn)
        conn.close()
        df_excel = df.copy()
        df_excel.columns = ['Date', 'Description', 'Amount', 'Transaction Type', 'Category', 'Account Name']
        df_excel.to_excel(EXCEL_NAME, index=False)
    except PermissionError:
        st.error(f"⚠️ Cannot save changes to Excel! Please close '{EXCEL_NAME}' if it is open in another program.")
    except Exception as e:
        st.error(f"Error syncing SQLite to Excel: {e}")

def force_sync_excel_to_db():
    """Purges tracking cache database to cleanly mirror current Excel state."""
    try:
        if os.path.exists(DB_NAME):
            try:
                conn = sqlite3.connect(DB_NAME)
                conn.close()
                os.remove(DB_NAME)
            except Exception:
                pass

        if os.path.exists(EXCEL_NAME):
            df = pd.read_excel(EXCEL_NAME)
            required_cols = ['Date', 'Description', 'Amount', 'Transaction Type', 'Category', 'Account Name']
            df.columns = [str(c).strip() for c in df.columns]
            df_clean_data = df[[col for col in required_cols if col in df.columns]].copy()
            
            df_clean_data['Description'] = df_clean_data['Description'].fillna('Unknown Item').astype(str).str.strip()
            df_clean_data['Transaction Type'] = df_clean_data['Transaction Type'].fillna('debit').astype(str).str.strip().str.lower()
            df_clean_data['Category'] = df_clean_data['Category'].fillna('Uncategorized').astype(str).str.strip()
            df_clean_data['Account Name'] = df_clean_data['Account Name'].fillna('Cash').astype(str).str.strip()
            df_clean_data['Amount'] = pd.to_numeric(df_clean_data['Amount'], errors='coerce').fillna(0.0)
            
            df_clean_data['Date'] = pd.to_datetime(df_clean_data['Date'], errors='coerce')
            df_clean_data['Date'] = df_clean_data['Date'].fillna(pd.Timestamp.now())
            df_clean_data['Date'] = df_clean_data['Date'].dt.strftime('%Y-%m-%d')
            
            df_clean_data.columns = ['date', 'description', 'amount', 'transaction_type', 'category', 'account_name']
            
            conn = sqlite3.connect(DB_NAME)
            cursor = conn.cursor()
            cursor.execute('''
            CREATE TABLE transactions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                date TEXT,
                description TEXT,
                amount REAL,
                transaction_type TEXT,
                category TEXT,
                account_name TEXT
            )
            ''')
            df_sql = df_clean_data.copy()
            df_sql.to_sql('transactions', conn, if_exists='append', index=False)
            conn.commit()
            conn.close()
            return True
        else:
            st.error("Target Excel file not found.")
            return False
    except Exception as e:
        st.error(f"Sync error: {e}")
        return False

if not os.path.exists(DB_NAME):
    force_sync_excel_to_db()

def get_data():
    conn = sqlite3.connect(DB_NAME)
    df = pd.read_sql_query("SELECT id, date, description, amount, transaction_type, category, account_name FROM transactions", conn)
    df['date'] = pd.to_datetime(df['date'], errors='coerce')
    df['date'] = df['date'].fillna(pd.Timestamp.now())
    df['amount'] = pd.to_numeric(df['amount'], errors='coerce').fillna(0.0)
    conn.close()
    return df

# ==========================================
# SIDEBAR CONTROLS & ADVANCED FILTER PANEL
# ==========================================
st.sidebar.title("🛠️ Control Panel")

st.sidebar.subheader("🔄 Data Synchronization")
if st.sidebar.button("🔄 Sync/Reload from Excel"):
    if force_sync_excel_to_db():
        # 🛠️ FIXED: Reset target page and bump key version to completely wipe radio cache
        st.session_state["target_page"] = "📊 Live Dashboard View"
        st.session_state["radio_version"] += 1
        st.sidebar.success("Database reloaded! Moving to Dashboard... 🎉")
        st.rerun()

# Safely compute exact active target index map positions
try:
    current_idx = menu_options_list.index(st.session_state["target_page"])
except ValueError:
    current_idx = 0

# 🛠️ FIXED: Key binds seamlessly to dynamic version strings to clear stuck frontend dots
menu_option = st.sidebar.radio(
    "Navigation Menu:", 
    menu_options_list, 
    index=current_idx,
    key=f"nav_radio_dynamic_{st.session_state['radio_version']}"
)

# Commit selection choice directly to processing parameters
st.session_state["target_page"] = menu_option

df_clean = get_data()

if not df_clean.empty:
    st.sidebar.subheader("📅 Live Data Filters")
    min_d = df_clean['date'].min().to_pydatetime()
    max_d = df_clean['date'].max().to_pydatetime()
    start_d, end_d = st.sidebar.date_input("Date Range:", [min_d, max_d], min_value=min_d, max_value=max_d)
    
    accounts = ["All Accounts"] + list(df_clean['account_name'].dropna().unique())
    sel_acc = st.sidebar.selectbox("Select Account:", accounts)
    
    t_type = st.sidebar.selectbox("Transaction Type:", ["All Types", "debit (Expenses)", "credit (Income)"])
    search_keyword = st.sidebar.text_input("Search Description/Vendor:")

    filtered_df = df_clean[(df_clean['date'] >= pd.to_datetime(start_d)) & (df_clean['date'] <= pd.to_datetime(end_d))].copy()
    
    if sel_acc != "All Accounts":
        filtered_df = filtered_df[filtered_df['account_name'] == sel_acc]
        
    if t_type == "debit (Expenses)":
        filtered_df = filtered_df[filtered_df['transaction_type'] == 'debit']
    elif t_type == "credit (Income)":
        filtered_df = filtered_df[filtered_df['transaction_type'] == 'credit']
        
    if search_keyword.strip() != "":
        filtered_df = filtered_df[filtered_df['description'].str.contains(search_keyword, case=False, na=False)]
else:
    filtered_df = df_clean

# ==========================================
# OPTION 1: LIVE DASHBOARD VIEW
# ==========================================
if st.session_state["target_page"] == "📊 Live Dashboard View":
    st.title("💰 Personal Finance Live Dashboard")
    
    if filtered_df.empty:
        st.warning("No records matched your search parameters inside the filter configuration profile.")
    else:
        filtered_df['amount'] = pd.to_numeric(filtered_df['amount'], errors='coerce').fillna(0.0)
        
        total_income = filtered_df[filtered_df['transaction_type'] == 'credit']['amount'].sum()
        total_expense = filtered_df[filtered_df['transaction_type'] == 'debit']['amount'].sum()
        total_savings = total_income - total_expense
        savings_rate = (total_savings / total_income * 100) if total_income > 0 else 0
        
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("🟢 Filtered Income", f"Rs. {total_income:,.2f}")
        c2.metric("🔴 Filtered Expense", f"Rs. {total_expense:,.2f}")
        c3.metric("🔵 Filtered Savings", f"Rs. {total_savings:,.2f}")
        c4.metric("🟣 Savings Rate", f"{savings_rate:.2f}%")
        
        st.markdown("---")
        
        ch1, ch2 = st.columns(2)
        with ch1:
            st.subheader("🛒 Spending Profile vs Distribution")
            df_exp = filtered_df[(filtered_df['transaction_type'] == 'debit') & (filtered_df['category'] != 'Credit Card Payment')]
            if not df_exp.empty:
                top_exp = df_exp.groupby('category')['amount'].sum().reset_index().sort_values(by='amount', ascending=False).head(5)
                
                plt.rcParams.update({
                    'text.color': '#FFFFFF', 'axes.labelcolor': '#888888',
                    'xtick.color': '#888888', 'ytick.color': '#FFFFFF',
                    'figure.facecolor': '#0E1117', 'axes.facecolor': '#0E1117'
                })
                fig, ax = plt.subplots(figsize=(7, 4.5))
                sns.barplot(data=top_exp, x='amount', y='category', color='#00C0F2', edgecolor='#007A9B', ax=ax)
                ax.grid(color='#262730', linestyle='--', linewidth=0.8, axis='x')
                ax.set_axisbelow(True)
                for spine in ['top', 'right', 'bottom', 'left']:
                    ax.spines[spine].set_visible(False)
                st.pyplot(fig)
                plt.close()
            else:
                st.info("No transaction expense logs found in this query parameters loop.")
                
        with ch2:
            st.subheader("📊 Inflow vs Outflow Ratio")
            if total_income > 0 or total_expense > 0:
                fig, ax = plt.subplots(figsize=(6, 4.5))
                fig.patch.set_facecolor('#0E1117')
                ax.set_facecolor('#0E1117')
                ax.pie([total_income, total_expense], labels=['Income', 'Expenses'], autopct='%1.1f%%', startangle=140, colors=['#00C0F2', '#FF5722'], textprops=dict(color="w"))
                st.pyplot(fig)
                plt.close()
            else:
                st.info("Insufficient metrics available to evaluate ratio dimensions.")

        st.markdown("---")
        st.subheader("📋 Filtered Transactions Data Table")
        
        df_display = filtered_df.copy()
        if pd.api.types.is_datetime64_any_dtype(df_display['date']):
            df_display['date'] = df_display['date'].dt.strftime('%Y-%m-%d')
        df_display = df_display.sort_values(by='id', ascending=False).set_index('id')
        st.dataframe(df_display, use_container_width=True)

# ==========================================
# OPTION 2: MANAGE TRANSACTIONS (CRUD)
# ==========================================
elif st.session_state["target_page"] == "✍️ Manage Transactions (CRUD)":
    st.title("⚙️ Data Manipulation Engine (CRUD)")
    
    st.subheader("📥 Insert a New Financial Record")
    with st.form("add_form", clear_on_submit=True):
        col_a, col_b = st.columns(2)
        new_date = col_a.date_input("Transaction Date:", datetime.now())
        new_desc = col_b.text_input("Description / Vendor Name:")
        new_amount = col_a.number_input("Amount (Rs.):", min_value=0.0, step=10.0)
        new_type = col_b.selectbox("Transaction Type:", ["debit", "credit"])
        new_cat = col_a.text_input("Category:")
        new_acc = col_b.text_input("Account Name:")
        
        if st.form_submit_button("Commit to Database"):
            if new_desc and new_cat and new_acc:
                conn = sqlite3.connect(DB_NAME)
                cursor = conn.cursor()
                cursor.execute('''INSERT INTO transactions (date, description, amount, transaction_type, category, account_name) VALUES (?, ?, ?, ?, ?, ?)''', 
                               (new_date.strftime('%Y-%m-%d'), new_desc.strip(), new_amount, new_type, new_cat.strip(), new_acc.strip()))
                conn.commit()
                conn.close()
                sync_db_to_excel()
                
                # 🛠️ FIXED: Stays locked precisely on CRUD page view without forcing redirect jumps
                st.session_state["target_page"] = "✍️ Manage Transactions (CRUD)"
                st.success(f"🎉 Success! '{new_desc}' entry created and added to the ledger grid below.")
                st.rerun()
            else:
                st.error("Fields cannot be empty.")

    st.markdown("---")

    st.subheader("✏️ Edit / Delete Entries Ledger (Interactive Spreadsheet)")
    
    if df_clean.empty:
        st.info("No active logs recorded inside the system ledger layout.")
    else:
        col_search_type, col_search_val = st.columns([1, 2])
        search_col = col_search_type.selectbox("Filter Column:", ['id', 'date', 'description', 'amount'], key="grid_search_col_crud")
        search_val = col_search_val.text_input("Table search parameters (e.g., type 'Amazon'):", key="grid_search_val_crud")
        
        df_filtered_crud = df_clean.copy()
        if search_val.strip() != "":
            df_filtered_crud[search_col] = df_filtered_crud[search_col].astype(str)
            df_filtered_crud = df_filtered_crud[df_filtered_crud[search_col].str.contains(search_val, case=False, na=False)]
        
        if pd.api.types.is_datetime64_any_dtype(df_filtered_crud['date']):
            df_filtered_crud['date'] = df_filtered_crud['date'].dt.strftime('%Y-%m-%d')
        else:
            df_filtered_crud['date'] = pd.to_datetime(df_filtered_crud['date'], errors='coerce').fillna(pd.Timestamp.now()).dt.strftime('%Y-%m-%d')
        
        if not df_filtered_crud.empty:
            df_filtered_crud['amount'] = pd.to_numeric(df_filtered_crud['amount'], errors='coerce').fillna(0.0)
            
            crud_income = df_filtered_crud[df_filtered_crud['transaction_type'] == 'credit']['amount'].sum()
            crud_expense = df_filtered_crud[df_filtered_crud['transaction_type'] == 'debit']['amount'].sum()
            
            st.markdown("#### 📊 Live CRUD Preview Analytics (Filtered Results View)")
            m1, m2, m3 = st.columns(3)
            m1.metric("Total Row Count", f"{len(df_filtered_crud)} rows")
            m2.metric("Total Income (Filtered)", f"Rs. {crud_income:,.2f}")
            m3.metric("Total Expenses (Filtered)", f"Rs. {crud_expense:,.2f}")
            
            df_crud_exp = df_filtered_crud[df_filtered_crud['transaction_type'] == 'debit']
            if not df_crud_exp.empty:
                cat_summary = df_crud_exp.groupby('category')['amount'].sum().reset_index().sort_values(by='amount', ascending=False)
                num_categories = len(cat_summary)
                calculated_height = max(4.0, num_categories * 0.35)
                
                fig, ax = plt.subplots(figsize=(10, calculated_height))
                plt.rcParams.update({
                    'text.color': '#FFFFFF', 'axes.labelcolor': '#888888',
                    'xtick.color': '#888888', 'ytick.color': '#FFFFFF',
                    'figure.facecolor': '#0E1117', 'axes.facecolor': '#0E1117'
                })
                sns.barplot(data=cat_summary, x='amount', y='category', color='#FF5722', edgecolor='#262730', linewidth=0.8, ax=ax)
                ax.set_title("Live Filtered Expense Profile By Category", color='white', fontsize=12, pad=12)
                ax.grid(color='#262730', linestyle='--', linewidth=0.6, axis='x')
                ax.set_axisbelow(True)
                for spine in ['top', 'right', 'left', 'bottom']:
                    ax.spines[spine].set_visible(False)
                plt.tight_layout()
                st.pyplot(fig)
                plt.close()
        
        st.markdown("#### 📋 Editable Data Grid")
        
        # 🛠️ ID INCREASE UPWARD FIX: Ordered IDs sequentially right before editor initiation
        df_filtered_crud = df_filtered_crud.sort_values(by='id', ascending=False).reset_index(drop=True)
        df_filtered_crud.insert(0, "Delete Row?", False)
        
        edited_dataset = st.data_editor(
            df_filtered_crud, use_container_width=True, hide_index=True,
            column_config={
                "id": st.column_config.NumberColumn("ID", disabled=True), 
                "Delete Row?": st.column_config.CheckboxColumn("Delete?"),
                "amount": st.column_config.NumberColumn("Amount (Rs.)", min_value=0.0, format="Rs. %.2f"),
                "transaction_type": st.column_config.SelectboxColumn("Type", options=["debit", "credit"])
            },
            key="db_data_editor"
        )
        
        if st.button("💾 Save Grid Changes & Delete Requests", type="primary"):
            conn = sqlite3.connect(DB_NAME)
            cursor = conn.cursor()
            try:
                for _, row in edited_dataset.iterrows():
                    row_id = int(row['id'])
                    if row['Delete Row?']:
                        cursor.execute("DELETE FROM transactions WHERE id = ?", (row_id,))
                    else:
                        cursor.execute('''UPDATE transactions SET date = ?, description = ?, amount = ?, transaction_type = ?, category = ?, account_name = ? WHERE id = ?''', 
                                       (str(row['date']).strip(), str(row['description']).strip(), float(row['amount']), str(row['transaction_type']).strip().lower(), str(row['category']).strip(), str(row['account_name']).strip(), row_id))
                conn.commit()
                conn.close()
                sync_db_to_excel()
                
                # 🛠️ FIXED: Stays locked exactly inside CRUD parameters on manual cell saving sequences
                st.session_state["target_page"] = "✍️ Manage Transactions (CRUD)"
                st.success("🎉 Modifications saved successfully!")
                st.rerun()
            except Exception as e:
                conn.rollback()
                conn.close()
                st.error(f"Error saving grid changes: {e}")

# ==========================================
# OPTION 3: MONTHLY FINANCIAL REPORTS
# ==========================================
elif st.session_state["target_page"] == "📅 Monthly Financial Reports":
    st.title("📝 Automated Dynamic Monthly Summary Reports")
    if df_clean.empty:
        st.warning("Insufficient data available to generate monthly reports.")
    else:
        st.subheader("⚙️ Select Report Duration")
        report_duration = st.selectbox(
            "Choose Timeline Scope:", options=[3, 6, 9, 12, "Overall Data"], index=1
        )
        
        conn = sqlite3.connect(DB_NAME)
        query_all_months = '''SELECT strftime('%Y-%m', date) as Month,
            SUM(CASE WHEN transaction_type = 'credit' THEN amount ELSE 0 END) as Total_Income,
            SUM(CASE WHEN transaction_type = 'debit' THEN amount ELSE 0 END) as Total_Expense
        FROM transactions GROUP BY Month ORDER BY Month DESC;'''
        df_all_months = pd.read_sql_query(query_all_months, conn)
        conn.close()
        
        if not df_all_months.empty:
            df_monthly = df_all_months.copy() if report_duration == "Overall Data" else df_all_months.head(int(report_duration)).copy()
            df_monthly = df_monthly.sort_values(by='Month')
            df_monthly['Savings'] = df_monthly['Total_Income'] - df_monthly['Total_Expense']
            df_monthly['Savings_Rate_%'] = ((df_monthly['Savings'] / df_monthly['Total_Income']) * 100).round(2).fillna(0)
            
            st.markdown("---")
            title_suffix = "All Available History Ledger" if report_duration == "Overall Data" else f"Latest {len(df_monthly)} Available Months"
            st.subheader(f"📈 Clustered Bar Graph - {title_suffix}")
            
            plt.rcParams.update({
                'text.color': '#FFFFFF', 'axes.labelcolor': '#888888',
                'xtick.color': '#888888', 'ytick.color': '#FFFFFF',
                'figure.facecolor': '#0E1117', 'axes.facecolor': '#0E1117'
            })
            
            df_melted = pd.melt(df_monthly, id_vars=['Month'], value_vars=['Total_Income', 'Total_Expense'], var_name='Type', value_name='Amount')
            df_melted['Type'] = df_melted['Type'].replace({'Total_Income': 'Total Income', 'Total_Expense': 'Total Expense'})
            
            fig, ax = plt.subplots(figsize=(11, 5.0))
            sns.barplot(data=df_melted, x='Month', y='Amount', hue='Type', palette=['#00C0F2', '#FF5722'], edgecolor='#262730', linewidth=1.0, ax=ax)
            ax.set_title(f"Financial Dynamics Profile ({title_suffix})", fontsize=14, pad=15)
            ax.grid(color='#262730', linestyle='--', linewidth=0.8, axis='y')
            ax.set_axisbelow(True)
            for spine in ['top', 'right', 'left', 'bottom']:
                ax.spines[spine].set_visible(False)
            ax.legend(title='Metrics Ledger', facecolor='#0E1117', edgecolor='#262730', loc='upper left')
            plt.xticks(rotation=45)
            plt.tight_layout()
            st.pyplot(fig)
            plt.close()
            
            st.markdown("---")
            st.subheader(f"📅 Breakdown Data Table ({len(df_monthly)} Months Total)")
            st.dataframe(df_monthly, use_container_width=True, hide_index=True)
            
            file_label_name = "overall_history" if report_duration == "Overall Data" else f"recent_{report_duration}_months"
            
            report_str = str(report_duration).upper()
            st.download_button(
                label="📥 Download Official Report File Data",
                data=f"====================================================\nPERSONAL FINANCE AUTOMATED DATABASE REPORT ({report_str} SCOPE)\n====================================================\n\n{df_monthly.to_string(index=False)}",
                file_name=f"{file_label_name}_financial_report.txt", mime="text/plain"
            )
        else:
            st.info("No transaction records found matching the timeline profile layout.")
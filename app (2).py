import os
import shutil
from datetime import datetime, date
from pathlib import Path

import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt

st.set_page_config(page_title="DHARO Finance Dashboard", page_icon="📊", layout="wide")

APP_TITLE = "DHARO Finance Management Dashboard"
DATA_DIR = Path("/content/gdrive/MyDrive/DHARO_Finance")
LOG_FILE = DATA_DIR / "customer_access_log.csv"
BACKUP_DIR = DATA_DIR / "Backups"
REPORT_DIR = DATA_DIR / "UploadedReports"


def money(value):
    try:
        return f"₹{float(value):,.0f}"
    except (TypeError, ValueError):
        return "₹0"


def numeric(series):
    return pd.to_numeric(series, errors="coerce").fillna(0)


def find_column(df, candidates):
    lookup = {str(col).strip().lower(): col for col in df.columns}
    for candidate in candidates:
        if candidate.lower() in lookup:
            return lookup[candidate.lower()]
    return None


def add_access_log(action):
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    entry = pd.DataFrame([{
        "Admin": "Admin",
        "Action": action,
        "Date_Time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }])
    entry.to_csv(LOG_FILE, mode="a", header=not LOG_FILE.exists(), index=False)


def safe_read_excel(uploaded_file):
    try:
        return pd.read_excel(uploaded_file)
    except Exception as exc:
        st.error(f"Could not read the Excel file: {exc}")
        return None


def chart_bar(data, title, xlabel, ylabel, figsize=(9, 4)):
    fig, ax = plt.subplots(figsize=figsize)
    data.plot(kind="bar", ax=ax)
    ax.set_title(title)
    ax.set_xlabel(xlabel)
    ax.set_ylabel(ylabel)
    ax.tick_params(axis="x", rotation=25)
    fig.tight_layout()
    st.pyplot(fig)
    plt.close(fig)


def chart_line(data, title, xlabel, ylabel, figsize=(10, 4)):
    fig, ax = plt.subplots(figsize=figsize)
    data.plot(kind="line", marker="o", ax=ax)
    ax.set_title(title)
    ax.set_xlabel(xlabel)
    ax.set_ylabel(ylabel)
    ax.tick_params(axis="x", rotation=25)
    ax.grid(True, alpha=0.25)
    fig.tight_layout()
    st.pyplot(fig)
    plt.close(fig)


# ---------------- HEADER + ADMIN LOGIN ----------------
st.title(APP_TITLE)
st.caption("Business analytics, collection monitoring and administrative controls")

admin_password = os.environ.get("ADMIN_PASSWORD", "")
if not admin_password:
    st.error("Admin password not configured. Set ADMIN_PASSWORD in the Colab environment before starting Streamlit.")
    st.stop()

if "admin_logged_in" not in st.session_state:
    st.session_state.admin_logged_in = False

if not st.session_state.admin_logged_in:
    st.subheader("Admin Login")
    entered_password = st.text_input("Enter Admin Password", type="password")
    if st.button("Login", type="primary"):
        if entered_password == admin_password:
            st.session_state.admin_logged_in = True
            st.rerun()
        else:
            st.error("Incorrect password")
    st.stop()

with st.sidebar:
    st.header("DHARO Finance")
    st.success("Admin Login Successful")
    st.caption(f"Date: {date.today().strftime('%d %b %Y')}")
    if st.button("Logout", use_container_width=True):
        st.session_state.admin_logged_in = False
        st.rerun()

# ---------------- PRIVACY + ACCESS HISTORY ----------------
st.subheader("Customer Privacy Settings")
show_customer_details = st.checkbox(
    "Show Customer Details",
    value=False,
    help="Keep this off when sharing or presenting the dashboard.",
)
privacy_action = "SHOW" if show_customer_details else "HIDE"

if "last_privacy_action" not in st.session_state:
    st.session_state.last_privacy_action = None

if st.session_state.last_privacy_action != privacy_action:
    try:
        add_access_log(privacy_action)
        st.session_state.last_privacy_action = privacy_action
    except Exception as exc:
        st.warning(f"Could not save access history. Check Google Drive mount and folder permissions. Details: {exc}")

if show_customer_details:
    st.warning("Customer details visibility is enabled. Do not share this screen.")
else:
    st.success("Customer identity details are hidden in tables.")

with st.expander("Customer Access History", expanded=False):
    if LOG_FILE.exists():
        try:
            access_logs = pd.read_csv(LOG_FILE)
            st.dataframe(access_logs.tail(100), use_container_width=True, hide_index=True)
        except Exception as exc:
            st.warning(f"Could not read access history: {exc}")
    else:
        st.info("No access history has been recorded yet.")

# ---------------- MANUAL BACKUP ----------------
st.subheader("DHARO Finance - Manual Backup")
if st.button("Create Backup"):
    try:
        BACKUP_DIR.mkdir(parents=True, exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        if LOG_FILE.exists():
            backup_file = BACKUP_DIR / f"customer_access_log_{timestamp}.csv"
            shutil.copy2(LOG_FILE, backup_file)
            st.success(f"Backup created successfully: {backup_file.name}")
        else:
            st.warning("No access log is available to back up yet.")
    except Exception as exc:
        st.error(f"Backup failed: {exc}")

st.divider()


# ---------------- BACKUP HISTORY ----------------
st.divider()
st.subheader("DHARO Finance - Backup History")

BACKUP_DIR.mkdir(parents=True, exist_ok=True)

backup_files = sorted(
    Path("/content/gdrive/MyDrive/DHARO_Finance/Backups").glob("*.zip"),
    key=lambda f: f.stat().st_mtime,
    reverse=True
)

if backup_files:
    st.write(f"Total Backups: {len(backup_files)}")

    for backup_file in backup_files:
        file_size = backup_file.stat().st_size / (1024 * 1024)
        modified = datetime.fromtimestamp(
            backup_file.stat().st_mtime
        ).strftime("%d-%m-%Y %I:%M %p")

        with st.expander(backup_file.name):
            st.write("Date:", modified)
            st.write(f"Size: {file_size:.2f} MB")

            st.download_button(
                "Download Backup",
                data=backup_file.read_bytes(),
                file_name=backup_file.name,
                mime="application/zip",
                key=f"history_{backup_file.name}"
            )
else:
    st.info("No backup files available.")
# ------------------------------------------------

# ---------------- LOAN REPORT ----------------
st.header("1. Loan Summary")
REPORT_DIR.mkdir(parents=True, exist_ok=True)
loan_path = REPORT_DIR / "LoanWiseReport.xlsx"

loan_file = st.file_uploader("Upload LoanWiseReport Excel File", type=["xlsx"], key="loan_upload")

if loan_file is not None:
    loan_path.write_bytes(loan_file.getvalue())
    loan_df = safe_read_excel(loan_path)
elif loan_path.exists():
    loan_df = safe_read_excel(loan_path)
else:
    loan_df = None

if loan_df is not None:
    lent_col = find_column(loan_df, ["Lent"])
    collected_col = find_column(loan_df, ["Collected"])
    balance_col = find_column(loan_df, ["Balance"])

    if not all([lent_col, collected_col, balance_col]):
        st.error("Loan report must contain Lent, Collected and Balance columns.")
        loan_df = None
    else:
        loan_df[lent_col] = numeric(loan_df[lent_col])
        loan_df[collected_col] = numeric(loan_df[collected_col])
        loan_df[balance_col] = numeric(loan_df[balance_col])
        loan_df["Collection_Percentage"] = (
            loan_df[collected_col].div(loan_df[lent_col].replace(0, pd.NA)).mul(100)
        ).fillna(0).clip(lower=0)

        def classify(percent):
            if percent < 30:
                return "High Attention"
            if percent <= 70:
                return "Medium Attention"
            return "Good Collection"

        loan_df["Risk_Category"] = loan_df["Collection_Percentage"].apply(classify)
        total_lent = loan_df[lent_col].sum()
        total_collected = loan_df[collected_col].sum()
        total_balance = loan_df[balance_col].sum()
        collection_rate = (total_collected / total_lent * 100) if total_lent else 0

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Total Loans", f"{len(loan_df):,}")
        k2.metric("Total Lent", money(total_lent))
        k3.metric("Total Collected", money(total_collected))
        k4.metric("Outstanding Balance", money(total_balance))

        st.progress(min(max(collection_rate / 100, 0.0), 1.0))
        st.caption(f"Overall collection rate: {collection_rate:.2f}%")

        left, right = st.columns(2)
        with left:
            st.subheader("Collection Risk Analysis")
            risk_counts = loan_df["Risk_Category"].value_counts().reindex(
                ["High Attention", "Medium Attention", "Good Collection"], fill_value=0
            )
            chart_bar(risk_counts, "Loans by Collection Risk", "Risk Category", "Number of Loans")
        with right:
            st.subheader("Collection Amount by Risk")
            risk_amount = loan_df.groupby("Risk_Category")[collected_col].sum().reindex(
                ["High Attention", "Medium Attention", "Good Collection"], fill_value=0
            )
            chart_bar(risk_amount, "Collected Amount by Risk", "Risk Category", "Amount (₹)")

        st.subheader("Loan Details")
        identity_columns = [
            c for c in loan_df.columns
            if str(c).strip().lower() in {
                "borrower", "loan id", "phone", "address", "customer name", "mobile", "mobile number"
            }
        ]
        display_loan_df = loan_df.copy() if show_customer_details else loan_df.drop(columns=identity_columns)
        st.dataframe(display_loan_df, use_container_width=True, hide_index=True)
        st.download_button(
            "Download Loan Analysis CSV",
            loan_df.to_csv(index=False).encode("utf-8"),
            "dharofinance_loan_analysis.csv",
            "text/csv",
        )
else:
    st.info("Upload the LoanWiseReport Excel file to view loan-level analytics.")

st.divider()

# ---------------- COLLECTION REPORT ----------------
st.header("2. Collection Report")
REPORT_DIR.mkdir(parents=True, exist_ok=True)
collection_path = REPORT_DIR / "CollectionReport.xlsx"

collection_file = st.file_uploader(
    "Upload CollectionReport Excel File", type=["xlsx"], key="collection_upload"
)

if collection_file is not None:
    collection_path.write_bytes(collection_file.getvalue())
    collection_df = safe_read_excel(collection_path)
elif collection_path.exists():
    collection_df = safe_read_excel(collection_path)
else:
    collection_df = None

if collection_df is not None:
    amount_col = find_column(collection_df, ["Collected"])
    date_col = find_column(collection_df, ["Collected Date"])
    status_col = find_column(collection_df, ["Collection Status"])
    due_col = find_column(collection_df, ["Due Date"])
    penalty_col = find_column(collection_df, ["Penalty"])
    agent_col = find_column(collection_df, ["Collection Agent"])
    loan_id_col = find_column(collection_df, ["Loan ID"])
    customer_col = find_column(collection_df, ["Borrower", "Customer Name"])

    if not all([amount_col, date_col, status_col]):
        st.error("Collection report must contain Collected, Collected Date and Collection Status columns.")
    else:
        collection_df[amount_col] = numeric(collection_df[amount_col])
        collection_df[date_col] = pd.to_datetime(collection_df[date_col], dayfirst=True, errors="coerce")
        if due_col:
            collection_df[due_col] = pd.to_datetime(collection_df[due_col], dayfirst=True, errors="coerce")

        available_years = sorted(collection_df[date_col].dropna().dt.year.unique().tolist())
        if available_years:
            default_year = 2026 if 2026 in available_years else int(available_years[-1])
            selected_year = st.selectbox(
                "Collection Year", available_years, index=available_years.index(default_year)
            )
            report_df = collection_df[collection_df[date_col].dt.year == int(selected_year)].copy()
        else:
            selected_year = date.today().year
            report_df = collection_df.copy()
            st.warning("No valid Collected Date values were found; date-based analysis may be incomplete.")

        status_clean = report_df[status_col].astype(str).str.strip().str.lower()
        paid_mask = status_clean.eq("paid")
        unpaid_mask = status_clean.isin(["not paid", "unpaid", "pending", "due"])
        total_collection = report_df.loc[paid_mask, amount_col].sum()
        total_penalty = numeric(report_df[penalty_col]).sum() if penalty_col else 0

        st.subheader("Collection KPIs")
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Collected Amount (Paid)", money(total_collection))
        c2.metric("Paid Records", f"{int(paid_mask.sum()):,}")
        c3.metric("Not Paid / Pending", f"{int(unpaid_mask.sum()):,}")
        c4.metric("Penalty", money(total_penalty))

        valid_dates = report_df.dropna(subset=[date_col]).copy()
        paid_valid = valid_dates[valid_dates[status_col].astype(str).str.strip().str.lower().eq("paid")]
        month_series = paid_valid.groupby(paid_valid[date_col].dt.month)[amount_col].sum()
        month_names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
                       "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
        month_series = month_series.reindex(range(1, 13), fill_value=0)

        st.subheader("Monthly Collection Trend")
        chart_line(
            pd.Series(month_series.values, index=month_names),
            f"{selected_year} Monthly Collection",
            "Month",
            "Collection Amount (₹)",
        )
        monthly_report = pd.DataFrame({"Month": month_names, "Collection": month_series.values})
        st.dataframe(monthly_report, use_container_width=True, hide_index=True)
        st.download_button(
            "Download Monthly Collection CSV",
            monthly_report.to_csv(index=False).encode("utf-8"),
            f"{selected_year}_monthly_collection.csv",
            "text/csv",
        )

        # ---------------- AGENT PERFORMANCE ----------------
        st.divider()
        st.subheader("3. Collection Agent Performance")
        if agent_col:
            agent_data = report_df.copy()
            agent_data["_is_paid"] = agent_data[status_col].astype(str).str.strip().str.lower().eq("paid")
            agent_data["_paid_amount"] = agent_data[amount_col].where(agent_data["_is_paid"], 0)
            agent_summary = agent_data.groupby(agent_col, dropna=False).agg(
                Total_Records=(amount_col, "size"),
                Paid_Records=("_is_paid", "sum"),
                Collection_Amount=("_paid_amount", "sum"),
            ).reset_index().rename(columns={agent_col: "Collection Agent"})
            agent_summary["Collection Rate (%)"] = (
                agent_summary["Paid_Records"] / agent_summary["Total_Records"].replace(0, pd.NA) * 100
            ).fillna(0).round(2)
            agent_summary = agent_summary.sort_values("Collection_Amount", ascending=False)
            st.dataframe(agent_summary, use_container_width=True, hide_index=True)
            if not agent_summary.empty:
                chart_bar(
                    agent_summary.set_index("Collection Agent")["Collection_Amount"],
                    "Agent-wise Collection Amount", "Collection Agent", "Collection Amount (₹)"
                )
        else:
            st.info("The uploaded collection report does not contain a Collection Agent column.")

        # ---------------- OVERDUE ANALYSIS ----------------
        st.divider()
        st.subheader("4. Pending and Overdue Analysis")
        if due_col:
            today = pd.Timestamp(date.today())
            overdue_mask = (
                report_df[due_col].notna()
                & report_df[due_col].dt.normalize().lt(today)
                & unpaid_mask
            )
            pending_df = report_df.loc[unpaid_mask].copy()
            overdue_df = report_df.loc[overdue_mask].copy()
            p1, p2, p3 = st.columns(3)
            p1.metric("Pending Records", f"{len(pending_df):,}")
            p2.metric("Overdue Records", f"{len(overdue_df):,}")
            p3.metric("Overdue Recorded Collection", money(overdue_df[amount_col].sum()))

            if not overdue_df.empty:
                overdue_view = overdue_df.copy()
                if not show_customer_details:
                    hide_cols = [c for c in [customer_col, loan_id_col] if c]
                    overdue_view = overdue_view.drop(columns=hide_cols, errors="ignore")
                st.dataframe(overdue_view, use_container_width=True, hide_index=True)
            else:
                st.success("No overdue unpaid records were found in this report.")
        else:
            st.info("The uploaded collection report does not contain a Due Date column.")

        # ---------------- LOAN-WISE SUMMARY ----------------
        if loan_id_col:
            st.divider()
            st.subheader("5. Loan-wise Collection Summary")
            loan_summary = report_df.groupby(loan_id_col, dropna=False).agg(
                Collection_Records=(amount_col, "size"),
                Total_Collected=(amount_col, "sum"),
            ).reset_index()
            if not show_customer_details:
                loan_summary = loan_summary.rename(columns={loan_id_col: "Loan Reference"})
            st.dataframe(loan_summary, use_container_width=True, hide_index=True)

        # ---------------- TREND ESTIMATE ----------------
        st.divider()
        st.subheader("6. Collection Trend Estimate")
        current_month = pd.Timestamp.today().month
        observed = month_series.iloc[:current_month]
        nonzero = observed[observed > 0]
        if len(nonzero) >= 3:
            import numpy as np
            x = np.arange(len(nonzero), dtype=float)
            y = nonzero.to_numpy(dtype=float)
            slope, intercept = np.polyfit(x, y, 1)
            next_estimate = max(0.0, slope * len(nonzero) + intercept)
            st.metric("Next Month Trend Estimate", money(next_estimate))
            st.caption(
                "Basic linear trend estimate only — not a trained ML model or a guarantee. "
                "Partial months, seasonality and missing records can affect the estimate."
            )
        else:
            st.info("At least three months with recorded collections are needed for a basic trend estimate.")

        export_df = report_df.copy()
        if not show_customer_details and customer_col:
            export_df = export_df.drop(columns=[customer_col], errors="ignore")
        st.download_button(
            "Download Filtered Collection Report CSV",
            export_df.to_csv(index=False).encode("utf-8"),
            f"{selected_year}_collection_report.csv",
            "text/csv",
        )
else:
    st.info("Upload the CollectionReport Excel file to view collection, agent and overdue analytics.")

st.divider()
st.caption(
    "DHARO Finance | Customer identifiers are hidden by default. "
    "Risk categories are collection-percentage indicators, not confirmed ML default predictions."
)

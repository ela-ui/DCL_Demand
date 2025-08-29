# Libraries
import pandas as pd
import numpy as np
import zipfile
from io import BytesIO
import streamlit as st
import plotly.express as px

# Streamlit Page Setup
st.set_page_config(page_title="DCL Demand Automation", layout="wide")
st.title("📌 DCL Demand Automation Tool")

dcl_file = st.sidebar.file_uploader("📂 Upload DCL Demand Excel File", type=["xlsx"])
lang_file = st.sidebar.file_uploader("📂 Upload State-Language Mapping File", type=["xlsx"])

# Month selection (by name)
months = [
    "January","February","March","April","May","June",
    "July","August","September","October","November","December"
]
month_selected = st.sidebar.selectbox("📅 Select Month", months, index=7)  # Default August
year = st.sidebar.selectbox("📅 Select Year", list(range(2023, 2031)), index=2)  # Default 2025

# Process button
process_btn = st.sidebar.button("🚀 Process Data")

# Only process if button is clicked
if process_btn and dcl_file and lang_file:
    DCL_demand = pd.read_excel(dcl_file)

    # Keep required columns
    DCL_demand = DCL_demand[["State","Branch_ID","Branch_Name","AccountID",
                             "Emi Amount","Customer_Mobile_Number","Demand Date",
                             "Mode of payment"]]

    # Mobile Number Cleaning
    DCL_demand['Customer_Mobile_Number'] = DCL_demand['Customer_Mobile_Number'].astype('Int64')
    DCL_demand['Customer_Mobile_Number'] = np.where(
        DCL_demand['Customer_Mobile_Number'].astype(str).str.len() == 12,
        DCL_demand['Customer_Mobile_Number'].astype(str).str[-10:], 
        DCL_demand['Customer_Mobile_Number']
    )
    DCL_demand['Customer_Mobile_Number'] = DCL_demand['Customer_Mobile_Number'].astype(str).replace(r"\.0$", "", regex=True)
    DCL_demand = DCL_demand[DCL_demand['Customer_Mobile_Number'].astype(str).str.len() == 10]

    # Payment Mode Template
    DCL_demand['Mode of payment'] = DCL_demand['Mode of payment'].astype(str).str.upper()
    DCL_demand['template'] = np.where(
        DCL_demand['Mode of payment'] == 'CASH',
        'Loan Installment-Future Access Generic-short - Allready Paid',
        'Loan Installment-Future Access Cashless-short - Allready Paid'
    )

    DCL_demand['send_on'] = pd.NA

    # Use selected month/year with demand date
    month_num = months.index(month_selected) + 1  # Convert month name → number
    DCL_demand["Demand Date"] = pd.to_datetime(
        DCL_demand["Demand Date"].astype(str) + f"-{month_num}-{year}", 
        format="%d-%m-%Y", errors="coerce"
    )

    # Format Demand Date as dd-mm-yyyy only
    DCL_demand["Demand Date"] = DCL_demand["Demand Date"].dt.strftime("%d-%m-%Y")

    # Branch ID formatting
    DCL_demand['Branch_ID'] = DCL_demand['Branch_ID'].astype(str).str.zfill(4)

    # Merge with Language File
    Language = pd.read_excel(lang_file)
    Language['OurBranchID'] = Language['OurBranchID'].astype(str).str.zfill(4)
    Language.rename({'OurBranchID': 'Branch_ID'}, inplace=True, axis=1)

    DCL_demand = pd.merge(DCL_demand, Language[['Branch_ID','Lang']], on='Branch_ID', how='left')

    # Add Tags
    DCL_demand['Tag2'] = 'DCL'
    DCL_demand['Month'] = month_selected

    # Rename Columns
    DCL_demand.rename(columns={
        'Customer_Mobile_Number':'phone_number',
        'AccountID':'Tag1',
        'State':'Tag3',
        'Branch_Name':'Tag4',
        'Branch_ID':'Tag5',
        'Lang':'Language',
        'Demand Date':'day_of_month',
        'Emi Amount':'installment_amount'
    }, inplace=True)

    # Final Ordered Columns
    DCL_demand = DCL_demand[['phone_number','send_on','Tag1','Tag2','Tag3',
                             'Tag4','Tag5','template','Language','Month',
                             'day_of_month','installment_amount']]

    # Split Nach / Non-Nach
    Non_Nach = DCL_demand[DCL_demand['template'] == 
                          'Loan Installment-Future Access Generic-short - Allready Paid']
    Nach = DCL_demand[DCL_demand['template'] == 
                      'Loan Installment-Future Access Cashless-short - Allready Paid']

    # ---------------- DASHBOARD SECTION ----------------
    st.subheader("📊 Dashboard Overview")

    # Convert day_of_month to datetime for grouping
    DCL_demand['day_of_month_dt'] = pd.to_datetime(DCL_demand['day_of_month'], format="%d-%m-%Y", errors="coerce")

    # Daily total installment amount
    daily_summary = DCL_demand.groupby('day_of_month_dt')['installment_amount'].sum().reset_index()

    # Plot daily trend
    fig1 = px.bar(
        daily_summary, x="day_of_month_dt", y="installment_amount",
        title="💰 Daily Installment Amount",
        labels={"day_of_month_dt":"Date","installment_amount":"Total Amount"}
    )
    st.plotly_chart(fig1, use_container_width=True)

    # Count of Nach vs Non-Nach
    nach_count = len(Nach)
    non_nach_count = len(Non_Nach)

    col1, col2, col3 = st.columns(3)
    col1.metric("📌 Total Accounts", len(DCL_demand))
    col2.metric("🏦 Nach Accounts", nach_count)
    col3.metric("💵 Non-Nach Accounts", non_nach_count)

    # Pie Chart for Nach vs Non-Nach
    mode_counts = pd.DataFrame({
        "Type": ["Nach", "Non-Nach"],
        "Count": [nach_count, non_nach_count]
    })
    fig2 = px.pie(mode_counts, names="Type", values="Count", title="📊 Nach vs Non-Nach Split")
    st.plotly_chart(fig2, use_container_width=True)

    # ---------------- ZIP EXPORT ----------------
    zip_buffer = BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        # Save Nach
        nach_bytes = BytesIO()
        Nach.to_excel(nach_bytes, index=False)
        zf.writestr("Nach_Output.xlsx", nach_bytes.getvalue())

        # Save Non-Nach separate for each date
        for date in Non_Nach["day_of_month"].unique():
            df_subset = Non_Nach[Non_Nach["day_of_month"] == date]

            # Extract formatted date (already dd-mm-yyyy)
            day, month_text, year_text = date.split("-")

            # Create Excel per date
            non_nach_bytes = BytesIO()
            df_subset.to_excel(non_nach_bytes, index=False)

            # Add to zip
            zf.writestr(f"Non_Nach_file_{month_text}_{day}.xlsx", non_nach_bytes.getvalue())

    # Offer Zip download
    st.success("✅ Processing Completed! Download your output below.")
    st.download_button(
        label="📥 Download Output ZIP",
        data=zip_buffer.getvalue(),
        file_name=f"DCL_Demand_Output_{month_selected}_{year}.zip",
        mime="application/zip"
    )

import streamlit as st
import os

st.set_page_config(page_title="Timesheet Automation Dashboard", layout="centered")
st.title("Timesheet Automation Dashboard")

st.header("IMAP Credentials")
with st.form("imap_form"):
    imap_server = st.text_input("IMAP Server", value="imap.gmail.com")
    email_user = st.text_input("Email User")
    email_pass = st.text_input("Email Password", type="password")
    submitted = st.form_submit_button("Connect & Run Pipeline")

if submitted:
    # Save credentials to environment variables (for backend use)
    os.environ["IMAP_SERVER"] = imap_server
    os.environ["EMAIL_USER"] = email_user
    os.environ["TIMESHEET_EMAIL_PASS"] = email_pass
    st.success("Credentials saved. Backend pipeline can now use them.")
    # Here you would call your backend pipeline, e.g. via subprocess or API
    # st.write("Pipeline triggered!")

st.header("Status & Reports")
st.info("After running, results and reports will be shown here.")
# You can expand this section to show processed results, logs, or CSV reports.


import sys
from io import BytesIO
from pathlib import Path
import pandas as pd

status_message = ""
report_df = None

def load_report():
    report_file = Path("logs/timesheet_report.csv")
    if report_file.exists():
        try:
            df = pd.read_csv(report_file)
            return df
        except Exception as e:
            st.error(f"Error loading report: {e}")
    return None

if submitted:
    os.environ["IMAP_SERVER"] = imap_server
    os.environ["EMAIL_USER"] = email_user
    os.environ["TIMESHEET_EMAIL_PASS"] = email_pass
    try:
        sys.path.append(str(Path(__file__).parent))
        import timesheet_automation
        timesheet_automation.run_pipeline_with_env_credentials()
        status_message = "Pipeline run complete. See report below."
    except Exception as e:
        status_message = f"Error running pipeline: {e}"
    report_df = load_report()
else:
    report_df = load_report()

if status_message:
    st.info(status_message)

if report_df is not None and not report_df.empty:
    st.subheader("Processed Timesheets/Status Reports")
    # Advanced filters
    with st.expander("Advanced Filters", expanded=True):
        status_options = ["All"] + sorted(report_df["status"].dropna().unique().tolist())
        selected_status = st.selectbox("Status", status_options)
        emp_options = ["All"] + sorted(report_df["employee_name"].dropna().unique().tolist())
        selected_emp = st.selectbox("Employee Name", emp_options)
        filetype_options = ["All"] + sorted(report_df["file_type"].dropna().unique().tolist())
        selected_filetype = st.selectbox("File Type", filetype_options)
        # Date range filter
        min_date = report_df["timestamp"].min() if "timestamp" in report_df else None
        max_date = report_df["timestamp"].max() if "timestamp" in report_df else None
        date_range = st.date_input("Date Range", value=(pd.to_datetime(min_date), pd.to_datetime(max_date)) if min_date and max_date else None)
        # Reason for rejection filter
        reason_options = ["All"] + sorted(set(report_df["reason_for_rejection"].dropna().unique().tolist()))
        selected_reason = st.selectbox("Reason for Rejection", reason_options)

    filtered_df = report_df.copy()
    if selected_status != "All":
        filtered_df = filtered_df[filtered_df["status"] == selected_status]
    if selected_emp != "All":
        filtered_df = filtered_df[filtered_df["employee_name"] == selected_emp]
    if selected_filetype != "All":
        filtered_df = filtered_df[filtered_df["file_type"] == selected_filetype]
    if "timestamp" in filtered_df and isinstance(date_range, tuple) and len(date_range) == 2:
        filtered_df["timestamp_dt"] = pd.to_datetime(filtered_df["timestamp"], errors="coerce")
        start, end = date_range
        filtered_df = filtered_df[(filtered_df["timestamp_dt"] >= pd.to_datetime(start)) & (filtered_df["timestamp_dt"] <= pd.to_datetime(end))]
        filtered_df = filtered_df.drop(columns=["timestamp_dt"])
    if selected_reason != "All":
        filtered_df = filtered_df[filtered_df["reason_for_rejection"] == selected_reason]

    st.dataframe(filtered_df, width="stretch")

    # Export options
    st.markdown("**Export Filtered Data**")
    csv_data = filtered_df.to_csv(index=False).encode("utf-8")
    st.download_button("Download CSV", data=csv_data, file_name="filtered_report.csv", mime="text/csv")
    excel_buffer = BytesIO()
    filtered_df.to_excel(excel_buffer, index=False, engine="openpyxl")
    excel_buffer.seek(0)
    st.download_button(
        "Download Excel",
        data=excel_buffer.getvalue(),
        file_name="filtered_report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.write("No report data to display yet.")

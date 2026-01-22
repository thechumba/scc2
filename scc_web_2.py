import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import io

# Set page config
st.set_page_config(page_title="Therapy Note Timeline Tracker", layout="wide")

# Define holidays for 2025 and 2026
HOLIDAYS_2025 = [
    '2025-01-01', '2025-01-20', '2025-02-17', '2025-05-26',
    '2025-06-19', '2025-07-04', '2025-09-01', '2025-10-13',
    '2025-11-11', '2025-11-27', '2025-12-25'
]

HOLIDAYS_2026 = [
    '2026-01-01', '2026-01-19', '2026-02-16', '2026-05-25',
    '2026-06-19', '2026-07-03', '2026-09-07', '2026-10-12',
    '2026-11-11', '2026-11-26', '2026-12-25'
]

# Combine all holidays and convert to datetime
ALL_HOLIDAYS = HOLIDAYS_2025 + HOLIDAYS_2026
HOLIDAY_DATES = [pd.to_datetime(date).date() for date in ALL_HOLIDAYS]

# Define excluded charge codes
EXCLUDED_CHARGE_CODES = [
    96116, 96121, 96310, "consult", "dwseval", 96653, 96137, 96136,
    96131, 96132, 96130, 96133, "dsps", "dspdx", 96750, 96101, 96800,
    "laweval", "CONSULT", "court", "HARE", "LAWNEURO", 90791, 90792,
    99404, "9940mha", "N / A", "n / a", "N/A", "n/a", 2002,
    "h2014", "h2017", "na", 9991, "t2002", "t1017"
]

# Convert excluded codes to strings and numbers for comparison
EXCLUDED_CODES_STR = [str(code).lower().strip() for code in EXCLUDED_CHARGE_CODES]
EXCLUDED_CODES_NUM = [code for code in EXCLUDED_CHARGE_CODES if isinstance(code, int)]


def calculate_business_days(start_date, end_date, holidays):
    """
    Calculate business days between two dates, excluding weekends and holidays.
    """
    try:
        # Convert to datetime if not already
        if isinstance(start_date, str):
            start_date = pd.to_datetime(start_date).date()
        elif isinstance(start_date, pd.Timestamp):
            start_date = start_date.date()

        if isinstance(end_date, str):
            end_date = pd.to_datetime(end_date).date()
        elif isinstance(end_date, pd.Timestamp):
            end_date = end_date.date()

        # Use numpy's busday_count for accurate business day calculation
        business_days = np.busday_count(start_date, end_date, holidays=holidays)

        return int(business_days)
    except Exception as e:
        st.error(f"Error calculating business days: {e}")
        return None


def is_excluded_charge_code(code):
    """
    Check if a charge code should be excluded.
    Handles codes with suffixes (e.g., 90837O, 90837GT, H2014, T2002HX)
    """
    if pd.isna(code):
        return False

    # Convert to string and clean
    code_str = str(code).strip()
    code_lower = code_str.lower()

    # Check exact match first
    if code_lower in EXCLUDED_CODES_STR:
        return True

    # Extract base numeric code (remove suffix letters)
    import re
    base_match = re.match(r'^(\d+)', code_str)
    if base_match:
        base_code = int(base_match.group(1))
        if base_code in EXCLUDED_CODES_NUM:
            return True

    # Check if code starts with excluded text codes (like H2014, T2002)
    for excluded in EXCLUDED_CODES_STR:
        if code_lower.startswith(excluded):
            return True

    return False


def process_excel_file(df):
    """
    Process the uploaded Excel file and calculate business days.
    """
    # Try to identify column names (case-insensitive)
    columns_lower = {col.lower(): col for col in df.columns}

    # Map expected columns (adjust these based on your actual file)
    column_mapping = {
        'therapist': None,
        'session_date': None,
        'note_date': None,
        'charge_code': None,
        'provider_first': None,
        'provider_last': None
    }

    # Try to find provider/therapist columns
    for possible_name in ['provider last name', 'therapist last name', 'provider', 'therapist', 'clinician']:
        if possible_name in columns_lower:
            column_mapping['provider_last'] = columns_lower[possible_name]
            break

    for possible_name in ['provider first name', 'therapist first name']:
        if possible_name in columns_lower:
            column_mapping['provider_first'] = columns_lower[possible_name]
            break

    # If we don't have separate first/last, look for combined
    if column_mapping['provider_last'] is None:
        for possible_name in ['therapist', 'therapist name', 'provider', 'clinician', 'counselor']:
            if possible_name in columns_lower:
                column_mapping['therapist'] = columns_lower[possible_name]
                break

    # Try to find session date column
    for possible_name in ['session date', 'appointment date', 'date of service', 'service date', 'session_date']:
        if possible_name in columns_lower:
            column_mapping['session_date'] = columns_lower[possible_name]
            break

    # Try to find note date column
    for possible_name in ['note date', 'note entry date', 'date entered', 'entry date', 'note_date', 'completed date']:
        if possible_name in columns_lower:
            column_mapping['note_date'] = columns_lower[possible_name]
            break

    # Try to find charge code column
    for possible_name in ['charge code', 'cpt code', 'code', 'service code', 'charge_code', 'cpt']:
        if possible_name in columns_lower:
            column_mapping['charge_code'] = columns_lower[possible_name]
            break

    # Check if all required columns were found
    if column_mapping['session_date'] is None or column_mapping['note_date'] is None or column_mapping[
        'charge_code'] is None:
        st.error(f"Could not find required columns")
        st.write("Available columns in your file:", list(df.columns))
        st.info(
            "Please ensure your Excel file has columns for: Therapist/Provider, Session Date, Note Date, and Charge Code")
        return None

    if column_mapping['therapist'] is None and column_mapping['provider_last'] is None:
        st.error(f"Could not find therapist/provider column")
        st.write("Available columns in your file:", list(df.columns))
        return None

    # Create a working copy
    df_work = df.copy()

    # Create therapist name (combine first and last if separate)
    if column_mapping['provider_last'] is not None and column_mapping['provider_first'] is not None:
        df_work['Therapist'] = (df_work[column_mapping['provider_last']] + ', ' +
                                df_work[column_mapping['provider_first']])
    elif column_mapping['therapist'] is not None:
        df_work['Therapist'] = df_work[column_mapping['therapist']]
    else:
        df_work['Therapist'] = df_work[column_mapping['provider_last']]

    # Rename other columns
    df_work = df_work.rename(columns={
        column_mapping['session_date']: 'Session_Date',
        column_mapping['note_date']: 'Note_Date',
        column_mapping['charge_code']: 'Charge_Code'
    })

    # Convert dates to datetime
    df_work['Session_Date'] = pd.to_datetime(df_work['Session_Date'], errors='coerce')
    df_work['Note_Date'] = pd.to_datetime(df_work['Note_Date'], errors='coerce')

    # Remove rows with missing critical data
    initial_rows = len(df_work)
    df_work = df_work.dropna(subset=['Session_Date', 'Note_Date', 'Therapist'])
    rows_after_dropna = len(df_work)

    if initial_rows > rows_after_dropna:
        st.warning(f"Removed {initial_rows - rows_after_dropna} rows with missing date or therapist information")

    # Filter out excluded charge codes
    df_work['Is_Excluded'] = df_work['Charge_Code'].apply(is_excluded_charge_code)
    excluded_count = df_work['Is_Excluded'].sum()
    df_work = df_work[~df_work['Is_Excluded']].copy()

    if excluded_count > 0:
        st.info(f"Excluded {excluded_count} appointments with excluded charge codes")

    # Calculate business days for each appointment
    df_work['Business_Days'] = df_work.apply(
        lambda row: calculate_business_days(
            row['Session_Date'],
            row['Note_Date'],
            HOLIDAY_DATES
        ),
        axis=1
    )

    # Create summary statistics
    results = df_work.groupby('Therapist').agg({
        'Business_Days': ['count', 'mean', 'median', 'min', 'max', 'std']
    }).round(2)

    results.columns = ['Total_Appointments', 'Avg_Days', 'Median_Days', 'Min_Days', 'Max_Days', 'Std_Dev']
    results = results.reset_index()

    # Create detailed report
    detailed_report = df_work[['Therapist', 'Session_Date', 'Note_Date', 'Charge_Code', 'Business_Days']].copy()
    detailed_report = detailed_report.sort_values(['Therapist', 'Session_Date'])

    return results, detailed_report


def main():
    st.title("📊 Therapy Note Timeline Tracker")
    st.markdown("""
    This application calculates the business days between therapy sessions and note completion,
    excluding weekends and federal holidays.
    """)

    # File upload
    st.sidebar.header("Upload Data")
    uploaded_file = st.sidebar.file_uploader(
        "Upload Excel File",
        type=['xlsx', 'xls'],
        help="Upload an Excel file containing therapist, session date, note date, and charge code columns"
    )

    if uploaded_file is not None:
        try:
            # Read the Excel file
            df = pd.read_excel(uploaded_file)

            st.success(f"✅ File uploaded successfully! Found {len(df)} rows.")

            # Show preview of uploaded data
            with st.expander("📋 Preview Uploaded Data"):
                st.dataframe(df.head(10))

            # Process the file
            with st.spinner("Processing data..."):
                result = process_excel_file(df)

            if result is not None:
                summary_stats, detailed_report = result

                # Display summary statistics
                st.header("📈 Summary Statistics by Therapist")
                st.dataframe(summary_stats, use_container_width=True)

                # Create visualizations
                st.header("📊 Visualizations")

                col1, col2 = st.columns(2)

                with col1:
                    st.subheader("Average Days by Therapist")
                    chart_data = summary_stats.set_index('Therapist')['Avg_Days']
                    st.bar_chart(chart_data)

                with col2:
                    st.subheader("Total Appointments by Therapist")
                    chart_data = summary_stats.set_index('Therapist')['Total_Appointments']
                    st.bar_chart(chart_data)

                # Show detailed report
                with st.expander("📝 Detailed Report (All Appointments)"):
                    st.dataframe(detailed_report, use_container_width=True)

                # Identify appointments exceeding threshold
                st.header("⚠️ Compliance Monitoring")
                threshold = st.slider("Set threshold (business days)", 1, 30, 5)

                late_notes = detailed_report[detailed_report['Business_Days'] > threshold]

                if len(late_notes) > 0:
                    st.warning(f"Found {len(late_notes)} appointments exceeding {threshold} business days")
                    st.dataframe(late_notes, use_container_width=True)
                else:
                    st.success(f"✅ All appointments completed within {threshold} business days!")

                # Identify appointments with negative business days
                st.header("📝 Notes Entered Before Session Date")
                negative_days = detailed_report[detailed_report['Business_Days'] < 0].copy()

                if len(negative_days) > 0:
                    st.info(f"Found {len(negative_days)} appointments where notes were entered before the session date")

                    # Show summary by therapist
                    negative_summary = negative_days.groupby('Therapist').agg({
                        'Business_Days': ['count', 'min', 'mean']
                    }).round(2)
                    negative_summary.columns = ['Count', 'Most_Early_Days', 'Avg_Early_Days']
                    negative_summary = negative_summary.reset_index()

                    col1, col2 = st.columns(2)
                    with col1:
                        st.subheader("Summary by Therapist")
                        st.dataframe(negative_summary, use_container_width=True)

                    with col2:
                        st.subheader("Count by Therapist")
                        chart_data = negative_summary.set_index('Therapist')['Count']
                        st.bar_chart(chart_data)

                    with st.expander("📋 View All Early Notes"):
                        # Sort by most negative first
                        negative_days_sorted = negative_days.sort_values('Business_Days')
                        st.dataframe(negative_days_sorted, use_container_width=True)
                else:
                    st.success("✅ No notes were entered before their session date")

                # Download button for results
                st.header("💾 Download Results")

                # Create Excel file with multiple sheets
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    summary_stats.to_excel(writer, sheet_name='Summary', index=False)
                    detailed_report.to_excel(writer, sheet_name='Detailed Report', index=False)
                    if len(late_notes) > 0:
                        late_notes.to_excel(writer, sheet_name='Late Notes', index=False)
                    if len(negative_days) > 0:
                        negative_days_sorted = negative_days.sort_values('Business_Days')
                        negative_days_sorted.to_excel(writer, sheet_name='Early Notes', index=False)

                output.seek(0)

                st.download_button(
                    label="📥 Download Results (Excel)",
                    data=output,
                    file_name=f"therapy_note_timeline_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

        except Exception as e:
            st.error(f"Error processing file: {e}")
            st.info("Please ensure your Excel file is properly formatted with the required columns.")

    else:
        st.info("👈 Please upload an Excel file to begin analysis")

        # Show instructions
        st.markdown("""
        ### Required Excel Columns:
        Your Excel file should contain the following columns (exact names may vary):
        - **Therapist/Provider/Clinician**: Name of the therapist
        - **Session Date/Date of Service**: Date when the therapy session occurred
        - **Note Date/Note Entry Date**: Date when the note was entered
        - **Charge Code/CPT Code**: Service charge code

        ### What This App Does:
        1. Calculates business days between session and note completion
        2. Excludes weekends (Saturday & Sunday)
        3. Excludes federal holidays for 2025 and 2026
        4. Filters out excluded charge codes (assessments, evaluations, etc.)
        5. Provides summary statistics by therapist
        6. Identifies appointments exceeding compliance thresholds
        7. Generates downloadable Excel report
        """)


if __name__ == "__main__":
    main()
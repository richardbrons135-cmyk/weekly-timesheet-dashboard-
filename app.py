import streamlit as st
import pandas as pd
import io

st.set_page_config(page_title="Weekly Timesheet Dashboard", layout="wide")

st.title("📊 Weekly Timesheet Dashboard")
st.markdown("Upload weekly Excel report to filter and export structured data.")

uploaded_file = st.file_uploader("📂 Upload Excel file (.xlsx)", type=["xlsx"])

def process_file(file):
    df_raw = pd.read_excel(file, header=None)
    
    sections = ["PROJEKTY", "DZIAŁANIA POWTARZALNE", "DZIAŁANIA INNE"]
    current_section = None
    records = []

    for _, row in df_raw.iterrows():
        first_cell = str(row[0]).strip()

        if first_cell in sections:
            current_section = first_cell
            continue

        if current_section and isinstance(row[1], str):
            task = row[1]
            hours = row[2:7]

            for i, value in enumerate(hours):
                if pd.notna(value) and isinstance(value, (int, float)) and value > 0:
                    records.append({
                        "Section": current_section,
                        "Task": task,
                        "Day": ["Mon", "Tue", "Wed", "Thu", "Fri"][i],
                        "Hours": value
                    })

    return pd.DataFrame(records)

if uploaded_file:
    try:
        df = process_file(uploaded_file)

        if df.empty:
            st.warning("No hours detected in file.")
        else:
            st.success("✅ File processed successfully")

            col1, col2 = st.columns(2)
            with col1:
                section_filter = st.multiselect(
                    "Filter by Section",
                    options=df["Section"].unique(),
                    default=df["Section"].unique()
                )

            with col2:
                task_filter = st.multiselect(
                    "Filter by Task",
                    options=df["Task"].unique(),
                    default=df["Task"].unique()
                )

            filtered_df = df[
                (df["Section"].isin(section_filter)) &
                (df["Task"].isin(task_filter))
            ]

            st.subheader("📋 Filtered Data")
            st.dataframe(filtered_df)

            st.subheader("📊 Summary")
            summary = filtered_df.groupby("Section")["Hours"].sum().reset_index()
            st.dataframe(summary)

            output = io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                filtered_df.to_excel(writer, sheet_name="Filtered Data", index=False)
                summary.to_excel(writer, sheet_name="Summary", index=False)

            st.download_button(
                label="📥 Export Filtered Report",
                data=output.getvalue(),
                file_name="weekly_timesheet_export.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    except Exception as e:
        st.error(f"Error processing file: {e}")

else:
    st.info("👆 Please upload your weekly Excel report.")

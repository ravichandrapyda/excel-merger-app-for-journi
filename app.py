import io
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Charms → Journi Merger", layout="wide")

st.title("📄 Charms + Journi Date Override (Upload & Merge)")
st.write("Upload **Charms**, **Journi**, and **Map** Excel files, then download the updated Journi output.")

# --- Uploaders ---
col1, col2, col3 = st.columns(3)

with col1:
    charms_file = st.file_uploader("Upload Charms.xlsx", type=["xlsx"])
with col2:
    journi_file = st.file_uploader("Upload Journi.xlsx", type=["xlsx"])
with col3:
    map_file = st.file_uploader("Upload Map.xlsx", type=["xlsx"])

# Your date columns list (same as notebook)
DATE_COLS = [
    "Appendix 4",
    "Care plan received from LA",
    "Care Plan Requested",
    "Parents Evening",
    "Pep meetings",
    "Childrens Guide given to child",
    "Consent to medical treatment",
    "Delegated Authority agreed with LA",
    "Health Plan attached",
    "Immunisations up to date",
    "Individual Risk Safety Plan (IRSP)",
    "Placement Risk Assessment form",
    "Appointment with dentist",
    "Appointment with Optician",
    "Structured Activities",
    "Child-young person has a bank account",
    "Employment",
    "Looked After Care Medical",
    "Placement Planning Meeting",
    "Looked After Care Placement Plan received from LA",
    "Placement Progress Report",
    "Placement Plan Minutes-Agreement",
    "Placement Stability-Disruption meeting",
    "Holiday with Foster Carers",
    "Registered with dentist",
    "Registered with GP",
    "Registered with optician",
    "Looked After Child Review",
    "Looked After Child Review Report Completed by SSW",
    "Wishes and Feelings of the Child-Young Person",
    "Life Story Work- Memorabilia",
    "Pathway plan",
    "School Reports"
]

def validate_columns(df: pd.DataFrame, needed: list[str], df_name: str) -> list[str]:
    missing = [c for c in needed if c not in df.columns]
    if missing:
        st.error(f"❌ Missing columns in {df_name}: {missing}")
    return missing

def run_merge(charms: pd.DataFrame, journi: pd.DataFrame, id_map: pd.DataFrame) -> pd.DataFrame:
    # Validate minimum required columns
    validate_columns(charms, ["ChildrenID"], "Charms")
    validate_columns(journi, ["ChildrenID"], "Journi")
    validate_columns(id_map, ["Charms ID", "Journi ID"], "Map")

    # 2) Merge Charms with ID_map to get Journi IDs
    charms_merged = charms.merge(
        id_map,
        left_on="ChildrenID",
        right_on="Charms ID",
        how="left"
    )

    # 3) Merge Charms with Journi using mapped IDs
    merged = charms_merged.merge(
        journi,
        left_on="Journi ID",
        right_on="ChildrenID",
        suffixes=("_charms", "_journi"),
        how="left"
    )

    # Only update date columns that actually exist in either side
    # (prevents crashes if a column is missing)
    date_cols_existing = []
    for col in DATE_COLS:
        if (f"{col}_charms" in merged.columns) or (f"{col}_journi" in merged.columns) or (col in journi.columns):
            date_cols_existing.append(col)

    # 5) For each date column, get the latest value between Charms and Journi
    for col in date_cols_existing:
        charms_col = f"{col}_charms"
        journi_col = f"{col}_journi"

        if charms_col not in merged.columns:
            merged[charms_col] = pd.NaT
        if journi_col not in merged.columns:
            merged[journi_col] = pd.NaT

        merged[charms_col] = pd.to_datetime(merged[charms_col], errors="coerce", dayfirst=True)
        merged[journi_col] = pd.to_datetime(merged[journi_col], errors="coerce", dayfirst=True)

        merged[col] = merged[[charms_col, journi_col]].max(axis=1)

    # 6) Format as dd/mm/yyyy strings (like your notebook)
    for col in date_cols_existing:
        merged[col] = pd.to_datetime(merged[col], errors="coerce", dayfirst=True)
        merged[col] = merged[col].apply(lambda x: x.strftime("%d/%m/%Y") if pd.notnull(x) else "")

    # 7) Replace updated values back into Journi based on ChildrenID
    journi_updated = journi.copy()

    for _, row in merged.iterrows():
        journi_id = row.get("ChildrenID_journi")
        if pd.notnull(journi_id) and journi_id in journi_updated["ChildrenID"].values:
            for col in date_cols_existing:
                if col in journi_updated.columns:
                    journi_updated.loc[journi_updated["ChildrenID"] == journi_id, col] = row[col]

    return journi_updated

if charms_file and journi_file and map_file:
    try:
        charms_df = pd.read_excel(charms_file)
        journi_df = pd.read_excel(journi_file)
        map_df = pd.read_excel(map_file)

        st.success("✅ Files loaded successfully.")

        with st.expander("Preview uploaded data"):
            st.subheader("Charms (first 10 rows)")
            st.dataframe(charms_df.head(10), use_container_width=True)
            st.subheader("Journi (first 10 rows)")
            st.dataframe(journi_df.head(10), use_container_width=True)
            st.subheader("Map (first 10 rows)")
            st.dataframe(map_df.head(10), use_container_width=True)

        if st.button("🚀 Merge & Create Journi_updated.xlsx", type="primary"):
            output_df = run_merge(charms_df, journi_df, map_df)

            # Write to an in-memory Excel file for download
            buffer = io.BytesIO()
            with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                output_df.to_excel(writer, index=False, sheet_name="Journi_updated")
            buffer.seek(0)

            st.success("✅ Journi_updated.xlsx created!")

            st.download_button(
                label="⬇️ Download Journi_updated.xlsx",
                data=buffer,
                file_name="Journi_updated.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

            with st.expander("Preview output (first 20 rows)"):
                st.dataframe(output_df.head(20), use_container_width=True)

    except Exception as e:
        st.error("Something went wrong while processing the files.")
        st.exception(e)
else:
    st.info("Upload all 3 files to enable merge.")

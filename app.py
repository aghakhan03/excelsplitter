import streamlit as st
import pandas as pd
import io

st.set_page_config(page_title="Excel Column Splitter", layout="wide")
st.title("Excel Column Splitter")

st.markdown("""
Upload an Excel or CSV file, select the delimiter, and get the expanded file where:
- S.No repeats for each expanded row
- Missing values remain blank
- Multiple names per cell are split into rows
""")

uploaded_file = st.file_uploader("Upload Excel/CSV", type=["xlsx","xls","csv"])
delimiter = st.selectbox("Select Delimiter", ["\\", "|", ",", "//", "+"])

def split_cell(value, delimiter):
    if not value or pd.isna(value):
        return []
    if delimiter == "\\":
        return [i.strip() for i in str(value).split("\\") if i.strip()]
    if delimiter == "//":
        return [i.strip() for i in str(value).split("//") if i.strip()]
    return [i.strip() for i in str(value).split(delimiter) if i.strip()]

def expand_dataframe(df, delimiter):
    expanded_rows = []
    for idx, row in df.iterrows():
        split_cols = {}
        max_len = 0
        for col in df.columns:
            if col == "S.No":
                continue
            items = split_cell(row[col], delimiter)
            split_cols[col] = items
            max_len = max(max_len, len(items))
        for i in range(max_len):
            new_row = {"S.No": row["S.No"] if "S.No" in df.columns else idx+1}
            for col in split_cols:
                new_row[col] = split_cols[col][i] if i < len(split_cols[col]) else ""
            expanded_rows.append(new_row)
    return pd.DataFrame(expanded_rows)

if uploaded_file is not None:
    try:
        if uploaded_file.name.endswith(".csv"):
            df = pd.read_csv(uploaded_file)
        else:
            df = pd.read_excel(uploaded_file)
    except Exception as e:
        st.error(f"Error reading file: {e}")
        st.stop()

    # Clean column names
    df.columns = df.columns.str.strip()
    if "S.No" not in df.columns:
        df.insert(0, "S.No", range(1, len(df)+1))

    df_expanded = expand_dataframe(df, delimiter)
    
    st.success("File processed successfully!")
    st.dataframe(df_expanded)

    # Download as Excel
    towrite = io.BytesIO()
    df_expanded.to_excel(towrite, index=False, engine='openpyxl')
    towrite.seek(0)
    
    st.download_button(
        label="Download Expanded Excel",
        data=towrite,
        file_name="expanded_output.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
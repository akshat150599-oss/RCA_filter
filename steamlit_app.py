# app.py
import io
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Carrier × RCA Pivot", layout="wide")
st.title("Carrier × Root Cause Error Pivot")

st.markdown(
    "Upload an Excel file containing at least these columns:\n"
    "- **Business Unit**\n"
    "- **Carrier**\n"
    "- **Root Cause Error**\n"
    "- **Bill Of Lading** (unique shipment id)\n"
)

# ---------- Helpers ----------
@st.cache_data(show_spinner=False)
def load_excel(file, sheet_name=None):
    return pd.read_excel(file, sheet_name=sheet_name or 0, engine="openpyxl")

def build_pivot(df, bu_filter):
    # Filter by Business Unit (if any selected)
    if bu_filter:
        df = df[df["Business Unit"].isin(bu_filter)].copy()

    # Real pivot: counts of BOL (each row = a shipment)
    pivot = pd.pivot_table(
        df,
        index="Carrier",
        columns="Root Cause Error",
        values="Bill Of Lading",
        aggfunc="count",
        fill_value=0,
        observed=False,
    )

    # Sort rows by total desc for convenience
    pivot["__Total__"] = pivot.sum(axis=1)
    pivot = pivot.sort_values("__Total__", ascending=False)
    return pivot

def to_excel_bytes(**dfs):
    """Pack one or more DataFrames into an .xlsx (sheet per key)."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, df in dfs.items():
            df.to_excel(writer, sheet_name=sheet_name, index=True)
    output.seek(0)
    return output

# ---------- UI ----------
uploaded = st.file_uploader("Upload Excel (.xlsx)", type=["xlsx"])
sheet = st.text_input("Sheet name (leave blank for first sheet)", value="")

if uploaded:
    try:
        df = load_excel(uploaded, sheet_name=sheet or None)
    except Exception as e:
        st.error(f"Could not read the file/sheet: {e}")
        st.stop()

    # Column mapping (in case headers differ). Defaults match your file.
    st.subheader("Column Mapping")
    colmap = {}
    for label, default in [
        ("Business Unit", "Business Unit"),
        ("Carrier", "Carrier"),
        ("Root Cause Error", "Root Cause Error"),
        ("Bill Of Lading (shipment id)", "Bill Of Lading"),
    ]:
        colmap[label] = st.selectbox(
            f"{label} column",
            options=df.columns.tolist(),
            index=(df.columns.tolist().index(default) if default in df.columns else 0),
            key=label,
        )

    # Keep only required columns with standard names
    try:
        clean = df[[colmap["Business Unit"], colmap["Carrier"],
                    colmap["Root Cause Error"], colmap["Bill Of Lading (shipment id)"]]].copy()
    except KeyError as e:
        st.error(f"Missing required column: {e}")
        st.stop()

    clean.columns = ["Business Unit", "Carrier", "Root Cause Error", "Bill Of Lading"]

    # Sidebar filters & options
    st.sidebar.header("Filters & Options")
    bu_values = sorted(clean["Business Unit"].dropna().unique().tolist())
    bu_filter = st.sidebar.multiselect("Business Unit", options=bu_values, default=[])

    show_row_pct = st.sidebar.checkbox("Show row % (in addition to counts)", value=False)
    show_totals_col = st.sidebar.checkbox("Keep Total column", value=True)
    top_n = st.sidebar.number_input("Show top N carriers by total", min_value=0, value=0, step=5,
                                    help="0 = show all")

    # Build pivot
    pivot = build_pivot(clean, bu_filter)

    # Optionally limit to top N carriers
    if top_n and top_n > 0:
        pivot = pivot.head(int(top_n))

    # Prepare view
    counts = pivot.copy()
    if not show_totals_col:
        counts = counts.drop(columns="__Total__", errors="ignore")

    st.subheader("Pivot: Carrier × Root Cause Error (Counts)")
    st.dataframe(counts, use_container_width=True)

    if show_row_pct:
        pct = pivot.div(pivot["__Total__"].replace(0, pd.NA), axis=0) * 100
        pct = pct.round(2)
        if not show_totals_col:
            pct = pct.drop(columns="__Total__", errors="ignore")
        st.subheader("Row % by Carrier")
        st.dataframe(pct, use_container_width=True)

    # Downloads
    st.subheader("Downloads")
    dl_counts = counts.copy()
    dl_pct = None
    if show_row_pct:
        dl_pct = pct.copy()

    # Always include a slim, analysis-ready raw sheet
    raw_slim = clean.copy()

    xlsx_bytes = to_excel_bytes(
        RawData=raw_slim.set_index("Bill Of Lading"),
        Pivot_Counts=dl_counts,
        **({"Pivot_RowPct": dl_pct} if dl_pct is not None else {}),
    )

    st.download_button(
        label="⬇️ Download Excel (Raw + Pivot)",
        data=xlsx_bytes,
        file_name="carrier_rca_pivot.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

else:
    st.info("Upload your Excel to begin.")


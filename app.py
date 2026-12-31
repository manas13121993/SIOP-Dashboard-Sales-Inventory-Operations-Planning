"""SIOP Dashboard - Streamlit app (Vertiv CY25-CY27).
Upload the SIOP workbook in the sidebar (or place it in ./data/) and the dashboard is built on the fly.
"""
import glob, json, os, tempfile
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
import siop_dashboard as sd

st.set_page_config(page_title="SIOP Dashboard", page_icon="📊", layout="wide")
st.markdown("<style>#MainMenu{visibility:hidden}footer{visibility:hidden}.block-container{padding-top:1rem}</style>", unsafe_allow_html=True)


@st.cache_data(show_spinner="Reading workbook and building master table ...")
def build(file_bytes: bytes):
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as f:
        f.write(file_bytes)
        path = f.name
    try:
        wb, df, info = sd.build_master(path)
        recon = sd.reconcile(wb, df)
    finally:
        os.unlink(path)
    return df, recon


with st.sidebar:
    st.header("SIOP workbook")
    up = st.file_uploader("Upload .xlsx", type=["xlsx"])
    local = sorted(glob.glob("data/*.xlsx"))
    src = None
    if up is not None:
        src = up.getvalue()
    elif local:
        st.caption(f"Using {os.path.basename(local[0])}")
        src = open(local[0], "rb").read()
    st.caption("Strictly Confidential - For Internal Use Only")

if src is None:
    st.info("Upload the SIOP workbook in the sidebar to build the dashboard.")
    st.stop()

df, recon = build(src)
tab1, tab2, tab3 = st.tabs(["Dashboard", "Master data", "Reconciliation"])
with tab1:
    html = sd.HTML_TEMPLATE.replace("/*__DATA__*/null", json.dumps(sd.build_payload(df), separators=(",", ":")))
    components.html(html, height=1500, scrolling=True)
with tab2:
    l2 = df[df.Include_In_Totals == 1]
    st.caption(f"{len(df):,} rows - {len(l2):,} parent (L2) rows used for totals, {len(df)-len(l2):,} sub-product (L3) rows for drill-down. Values in INR Lakh.")
    st.dataframe(df.drop(columns=["Month_No"]), use_container_width=True, height=600)
    st.download_button("Download master data (CSV)", df.drop(columns=["Month_No"]).to_csv(index=False), "SIOP_master_data.csv", "text/csv")
with tab3:
    st.dataframe(recon, use_container_width=True)

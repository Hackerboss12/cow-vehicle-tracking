import streamlit as st
from engine import make_report, make_workbook

st.set_page_config(page_title="COW Late Camp & Early Left Analyzer", page_icon="🚐", layout="wide")
st.markdown("""<style>
.block-container{padding-top:1.5rem;max-width:1250px}
[data-testid=stMetric]{background:#f4f7fb;padding:12px;border-radius:10px}
.stButton>button{height:3rem;font-weight:650}
</style>""", unsafe_allow_html=True)
st.title("🚐 COW Vehicle Tracking Analyzer")
st.caption("Cloud web app • Separate Late Camp and Early Left reports • Excel download")
st.info("Har report ke liye common Master Excel aur us category ki separate Tracking Report upload karein. Late Camp aur Early Left ek doosre se independent hain.")

master = st.file_uploader("1. Common Punjab Master Excel", type=["xlsx", "xls", "csv"], key="master")
left, right = st.columns(2)
with left:
    st.subheader("🕘 Late Camp")
    late_file = st.file_uploader("2. Late Camp tracking report", type=["xlsx", "xls", "csv"], key="late")
    st.caption("Relaxation: 9:15 AM tak. 9:16 AM onward late; minutes 9:00 AM se.")
    run_late = st.button("Generate Late Camp Excel", type="primary", use_container_width=True, disabled=not (master and late_file))
with right:
    st.subheader("🕒 Early Left")
    early_file = st.file_uploader("3. Early Left tracking report", type=["xlsx", "xls", "csv"], key="early")
    st.caption("Relaxation: 2:45 PM tak. 2:44 PM ya pehle early; minutes 3:00 PM se.")
    run_early = st.button("Generate Early Left Excel", type="primary", use_container_width=True, disabled=not (master and early_file))

if run_late:
    try:
        with st.spinner("Late Camp report ban rahi hai..."):
            df = make_report(master, late_file, "late")
            st.session_state["late_report"] = df
            st.session_state["late_xlsx"] = make_workbook(df, "late")
    except Exception as e: st.error(f"Late Camp report generate nahi hui: {e}")
if run_early:
    try:
        with st.spinner("Early Left report ban rahi hai..."):
            df = make_report(master, early_file, "early")
            st.session_state["early_report"] = df
            st.session_state["early_xlsx"] = make_workbook(df, "early")
    except Exception as e: st.error(f"Early Left report generate nahi hui: {e}")

if "late_report" in st.session_state:
    df = st.session_state["late_report"]
    count = df["Late Camp"].fillna("").astype(str).str.strip().ne("").sum()
    st.divider(); st.subheader("Late Camp Output")
    a,b,c = st.columns(3); a.metric("Total Vehicles", len(df)); b.metric("Late Camp", int(count)); c.metric("Tracker Issues", int(df["Remarks"].fillna("").astype(str).str.contains("Tracker Issue", case=False).sum()))
    st.download_button("⬇ Download Late Camp Excel", st.session_state["late_xlsx"], "COW_Late_Camp_Report.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
    with st.expander("Preview Late Camp report"): st.dataframe(df, use_container_width=True, hide_index=True)
if "early_report" in st.session_state:
    df = st.session_state["early_report"]
    count = df["Early left camp"].fillna("").astype(str).str.strip().ne("").sum()
    st.divider(); st.subheader("Early Left Output")
    a,b,c = st.columns(3); a.metric("Total Vehicles", len(df)); b.metric("Early Left", int(count)); c.metric("Tracker Issues", int(df["Remarks"].fillna("").astype(str).str.contains("Tracker Issue", case=False).sum()))
    st.download_button("⬇ Download Early Left Excel", st.session_state["early_xlsx"], "COW_Early_Left_Report.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
    with st.expander("Preview Early Left report"): st.dataframe(df, use_container_width=True, hide_index=True)

st.divider()
st.caption("Note: Upload the task start/end report containing Task ID and the relevant time column. Ignition On/Off summary without Task ID cannot reliably identify camp start/end. Unmatched or missing times are marked Tracker Issue.")

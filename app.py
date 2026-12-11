import streamlit as st
from engine import make_report, make_workbook

st.set_page_config(page_title="COW Vehicle Tracking Analyzer", page_icon="🚐", layout="wide")
st.markdown("""<style>.block-container{padding-top:1.5rem;max-width:1350px}.stButton>button{height:3rem;font-weight:650}</style>""", unsafe_allow_html=True)
st.title("🚐 COW Vehicle Tracking Analyzer")
st.caption("Online Excel analyzer • GPS-based camp inference • Separate Excel downloads")
st.info("Master Excel aik martaba upload karein. Late Camp aur Early Left ke liye apni relevant GPS Tracking Excel alag upload karein. Dono reports independent hain.")
master=st.file_uploader("1. Master Excel",type=["xlsx","xls","csv"],key="master")
left,right=st.columns(2)
with left:
    st.subheader("🕘 Late Camp")
    late_file=st.file_uploader("2. Late Camp GPS Tracking Excel",type=["xlsx","xls","csv"],key="late")
    st.caption("9:00–9:15 AM grace period. 9:16 AM onward late; delay 9:00 AM se calculate hota hai.")
    run_late=st.button("Generate Late Camp",type="primary",use_container_width=True,disabled=not(master and late_file))
with right:
    st.subheader("🕒 Early Left")
    early_file=st.file_uploader("3. Early Left GPS Tracking Excel",type=["xlsx","xls","csv"],key="early")
    st.caption("2:45–3:00 PM grace period. 2:44 PM ya pehle early; minutes 3:00 PM se calculate hotay hain.")
    run_early=st.button("Generate Early Left",type="primary",use_container_width=True,disabled=not(master and early_file))

for mode,trigger,source in [("late",run_late,late_file),("early",run_early,early_file)]:
    if trigger:
        try:
            with st.spinner("GPS movement analyze ho rahi hai aur Excel report ban rahi hai..."):
                report=make_report(master,source,mode)
                st.session_state[f"{mode}_report"]=report
                st.session_state[f"{mode}_xlsx"]=make_workbook(report,mode)
        except Exception as exc: st.error(f"{mode.title()} report generate nahi hui: {exc}")

for mode,title,result_col,filename in [("late","Late Camp","Late Camp","COW_Late_Camp_Report.xlsx"),("early","Early Left","Early left camp","COW_Early_Left_Report.xlsx")]:
    if f"{mode}_report" in st.session_state:
        df=st.session_state[f"{mode}_report"]
        count=df[result_col].fillna("").astype(str).str.strip().ne("").sum()
        issues=df["Remarks"].fillna("").astype(str).str.contains("Tracker Issue",case=False).sum()
        manual=df["Remarks"].fillna("").astype(str).str.contains("Manual Verification",case=False).sum()
        st.divider(); st.subheader(f"{title} Output")
        a,b,c,d=st.columns(4); a.metric("Master Vehicles",len(df)); b.metric(title,int(count)); c.metric("Tracker Issues",int(issues)); d.metric("Manual Verification",int(manual))
        st.download_button(f"⬇ Download {title} Excel",st.session_state[f"{mode}_xlsx"],filename,"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",use_container_width=True,key=f"download_{mode}")
        with st.expander(f"Preview {title} report"): st.dataframe(df,use_container_width=True,hide_index=True)

with st.expander("GPS matching and verification rules"):
    st.markdown("""- Vehicles are matched using normalized registration numbers; spaces, punctuation and a trailing `USG` suffix are ignored for matching.
- The analyzer uses On/Off timestamps, GPS coordinates and location names to infer stationary camp stops. A movement of up to 1 KM is treated as the same location.
- It retains the first arrival at a location while subsequent movement remains within 1 KM, and evaluates a new arrival after a move beyond 1 KM.
- The strongest stationary stop is used as a probable camp. If GPS evidence is missing or competing stops are too similar, the row is flagged for **Manual Verification** rather than assigning a guessed time.
- Missing vehicle tracking is marked **Tracker Issue**. Existing Remarks in the tracking file are preserved.
- GPS tracking workbook must contain `Vehicle`, `On At`, `On Location` / `On Coords`, `Off At`, and `Off Location` / `Off Coords`. Coordinates materially improve confidence.""")
st.caption("Date/time output format: mm/dd/yyyy h:mm:ss AM/PM. Reports are generated and downloaded separately.")

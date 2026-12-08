import streamlit as st, pandas as pd
from engine import read_master,read_tracking,process,workbook
st.set_page_config(page_title="COW Tracking Analyzer",page_icon="🚐",layout="wide")
st.markdown("<style>.block-container{padding-top:1.4rem}[data-testid=stMetric]{background:#f1f6fb;padding:12px;border-radius:10px}</style>",unsafe_allow_html=True)
st.title("🚐 COW Vehicle Tracking Analyzer – Punjab")
st.caption("Cloud-based analysis | Browser only | No local installation required")
with st.sidebar:
    st.header("Analysis Settings")
    late=st.time_input("Late arrival after",pd.Timestamp("09:15").time()).strftime("%H:%M")
    early=st.time_input("Early departure before",pd.Timestamp("15:00").time()).strftime("%H:%M")
    close=st.time_input("Camp closing time",pd.Timestamp("16:00").time()).strftime("%H:%M")
    radius=st.number_input("Camp geofence radius (metres)",100,3000,300,50)
    st.caption("For verified camp arrival/departure, upload camp coordinates with vehicle registration, latitude and longitude.")
master_file=st.file_uploader("1. Punjab Master Excel",type=["xlsx"])
track_file=st.file_uploader("2. Tracking Export Excel",type=["xlsx"])
camp_file=st.file_uploader("3. Camp coordinates (optional)",type=["xlsx","csv"])
if master_file and track_file:
    try:
        master,mcols=read_master(master_file)
        trips,sheet=read_tracking(track_file)
        st.success(f"Master: {len(master):,} vehicles | Tracking: {len(trips):,} trip records | Sheet: {sheet}")
        with st.expander("Detected source columns"):
            st.write({"Master":mcols,"Tracking":list(trips.columns)})
        campmap=None
        if camp_file:
            campmap=pd.read_csv(camp_file) if camp_file.name.endswith(".csv") else pd.read_excel(camp_file)
            st.info("Camp coordinate file loaded. Required columns: Vehicle Registration, Camp Latitude, Camp Longitude.")
        if st.button("Process Tracking Data",type="primary",use_container_width=True):
            with st.spinner("Matching vehicles and analyzing trip events..."):
                result,events=process(master,mcols,trips,campmap,radius,late,early,close)
                st.session_state["res"]=result; st.session_state["events"]=events
    except Exception as e: st.error(str(e))
if "res" in st.session_state:
    d=st.session_state["res"]; e=st.session_state["events"]
    st.divider(); st.header("Dashboard")
    a,b,c,f=st.columns(4)
    a.metric("Master vehicles",len(d))
    b.metric("Vehicles with trips",int(d["Tracking Trips"].gt(0).sum()))
    c.metric("Late arrivals",int(d["Arrival Status"].eq("Late").sum()))
    f.metric("No tracking",int(d["Final Status"].eq("No Tracking Data").sum()))
    st.warning("The supplied master workbook has no camp GPS coordinates. Therefore first/last trip activity is shown, but verified camp arrival/departure is not claimed unless a camp-coordinate file is provided.")
    st.subheader("District summary")
    st.dataframe(d.groupby("District",dropna=False).agg(Vehicles=("Vehicle Registration","count"),Tracked=("Tracking Trips",lambda x:(x>0).sum()),Late=("Arrival Status",lambda x:(x=="Late").sum())).reset_index(),use_container_width=True,hide_index=True)
    st.subheader("Vehicle details")
    q=st.text_input("Search district or vehicle")
    view=d[d.astype(str).apply(lambda s:s.str.contains(q,case=False,na=False)).any(axis=1)] if q else d
    st.dataframe(view,use_container_width=True,hide_index=True)
    with st.expander("Raw trip events"):
        st.dataframe(e,use_container_width=True,hide_index=True)
    st.download_button("Download Excel report",workbook(d,e),"COW_Tracking_Report.xlsx","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",type="primary",use_container_width=True)
else:
    st.info("Upload the two Excel workbooks and click Process Tracking Data.")

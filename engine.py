import pandas as pd, re, math
from io import BytesIO

def norm(v):
    if pd.isna(v): return ""
    s=str(v).upper().strip()
    s=re.sub(r"\b(USG\+P|USG|COW)\b","",s)
    return re.sub(r"[^A-Z0-9]","",s)

def find_col(cols, terms):
    low=[str(c).strip().lower() for c in cols]
    for term in terms:
        for i,c in enumerate(low):
            if term in c: return cols[i]
    return None

def read_master(file):
    df=pd.read_excel(file)
    required={"district":find_col(df.columns,["districtname","district"]),
              "vehicle":find_col(df.columns,["amb reg no","vehicle registration","registration"]),
              "task":find_col(df.columns,["task id","taskid"])}
    if not required["vehicle"]: raise ValueError("Master file mein Amb Reg No / Vehicle Registration column nahi mila.")
    df=df.copy()
    df["_match_key"]=df[required["vehicle"]].map(norm)
    df=df[df["_match_key"]!=""]
    return df,required

def read_tracking(file, sheet=None):
    xls=pd.ExcelFile(file)
    target=sheet or next((s for s in xls.sheet_names if "ignition" in s.lower()),xls.sheet_names[0])
    # This provider's report has a 10-row title/metadata block; actual headings begin on Excel row 10.
    raw=pd.read_excel(file,sheet_name=target,header=None)
    header_idx=None
    for i in range(min(30,len(raw))):
        vals=[str(x).strip().lower() for x in raw.iloc[i].tolist()]
        if "vehicle" in vals and "on at" in vals and "off at" in vals:
            header_idx=i; break
    if header_idx is None:
        raise ValueError("Tracking sheet mein Group Name / Vehicle / On At / Off At wali header row nahi mili.")
    df=pd.read_excel(file,sheet_name=target,header=header_idx)
    df=df.loc[:,[c for c in df.columns if not str(c).startswith("Unnamed")]]
    return df,target

def parse_coords(x):
    if pd.isna(x): return (None,None)
    m=re.search(r"(-?\d+(?:\.\d+)?)\s*,\s*(-?\d+(?:\.\d+)?)",str(x))
    return (float(m.group(1)),float(m.group(2))) if m else (None,None)

def haversine(a,b,c,d):
    if any(pd.isna(x) or x is None for x in [a,b,c,d]): return float("inf")
    R=6371000
    p1,p2=math.radians(a),math.radians(c)
    dp=math.radians(c-a); dl=math.radians(d-b)
    z=math.sin(dp/2)**2+math.cos(p1)*math.cos(p2)*math.sin(dl/2)**2
    return 2*R*math.asin(math.sqrt(z))

def process(master, mcols, trips, campmap, radius, late_cutoff, early_cutoff, closing):
    # Standardize actual tracking export columns
    cols={
      "vehicle":find_col(trips.columns,["vehicle"]),
      "on":find_col(trips.columns,["on at"]),
      "onloc":find_col(trips.columns,["on location"]),
      "oncoord":find_col(trips.columns,["on coords"]),
      "off":find_col(trips.columns,["off at"]),
      "offloc":find_col(trips.columns,["off location"]),
      "offcoord":find_col(trips.columns,["off coords"]),
      "group":find_col(trips.columns,["group name"]),
      "duration":find_col(trips.columns,["duration"]),
      "mileage":find_col(trips.columns,["mileage"])
    }
    if not all(cols[k] for k in ["vehicle","on","off"]):
        raise ValueError("Tracking report must contain Vehicle, On At and Off At columns.")
    t=trips.copy()
    t["_key"]=t[cols["vehicle"]].map(norm)
    t["_on"]=pd.to_datetime(t[cols["on"]],errors="coerce")
    t["_off"]=pd.to_datetime(t[cols["off"]],errors="coerce")
    t=t[t["_key"].ne("") & t["_on"].notna()].copy()
    t["_date"]=t["_on"].dt.date
    for side in ["on","off"]:
        c=cols[side+"coord"]
        if c:
            xy=t[c].map(parse_coords)
            t[f"_{side}_lat"]=xy.map(lambda z:z[0]); t[f"_{side}_lon"]=xy.map(lambda z:z[1])
        else:
            t[f"_{side}_lat"]=None; t[f"_{side}_lon"]=None
    m=master.copy()
    # Core registration match is allowed only where it is unique on both sides.
    mcounts=m["_match_key"].value_counts()
    tcounts=t["_key"].value_counts()
    mkeys=set(mcounts.index); tkeys=set(tcounts.index)
    exact=mkeys&tkeys
    match_map={k:k for k in exact if mcounts[k]==1}
    # A unique core registration match can reconcile suffix differences (e.g. COW/USG),
    # but only where both sides have one distinct record identity.
    for k in (mkeys&tkeys):
        if k not in match_map and mcounts[k]==1 and tcounts[k]>=1: match_map[k]=k
    t["_master_key"]=t["_key"].map(match_map)
    camp={}
    if campmap is not None and len(campmap):
        for _,r in campmap.iterrows():
            k=norm(r["Vehicle Registration"])
            try: camp[k]=(float(r["Camp Latitude"]),float(r["Camp Longitude"]))
            except: pass
    rows=[]
    for _,v in m.iterrows():
        key=v["_match_key"]
        ev=t[t["_key"]==key].sort_values("_on")
        # If exact normalized registration isn't found, suffix-normalized key already used.
        first=ev.iloc[0] if len(ev) else None
        last=ev.iloc[-1] if len(ev) else None
        onloccol,offloccol=cols["onloc"],cols["offloc"]
        oncoordcol,offcoordcol=cols["oncoord"],cols["offcoord"]
        first_activity=first["_on"] if first is not None else pd.NaT
        last_activity=last["_off"] if last is not None else pd.NaT
        camp_arr=pd.NaT; camp_dep=pd.NaT; evidence="Camp coordinates not supplied"
        if key in camp and len(ev) and oncoordcol and offcoordcol:
            clat,clon=camp[key]
            # Candidate arrival: first trip endpoint (ON or OFF) entering the camp geofence.
            candidates=[]
            for _,e in ev.iterrows():
                for when,lat,lon,kind in [(e["_on"],e["_on_lat"],e["_on_lon"],"ON"),(e["_off"],e["_off_lat"],e["_off_lon"],"OFF")]:
                    if when is not None and pd.notna(when) and haversine(lat,lon,clat,clon)<=radius:
                        candidates.append((when,kind))
            if candidates:
                candidates.sort()
                camp_arr=candidates[0][0]
                # Departure is first subsequent endpoint outside the geofence after arrival.
                for _,e in ev.iterrows():
                    for when,lat,lon in [(e["_on"],e["_on_lat"],e["_on_lon"]),(e["_off"],e["_off_lat"],e["_off_lon"])]:
                        if when is not None and pd.notna(when) and when>camp_arr and haversine(lat,lon,clat,clon)>radius:
                            camp_dep=when; break
                    if pd.notna(camp_dep): break
                evidence=f"GPS geofence {radius}m"
            else: evidence="No tracking coordinate inside camp geofence"
        elif len(ev):
            evidence="Trip data available; camp coordinates required for verified camp times"
        arr_status="Not Verified"
        if pd.notna(camp_arr):
            arr_status="Late" if camp_arr.strftime("%H:%M")>late_cutoff else "Within Deadline"
        dep_status="Not Verified"
        if pd.notna(camp_dep):
            dep_status=("Early Departure" if camp_dep.strftime("%H:%M")<early_cutoff else
                        "Late Departure" if camp_dep.strftime("%H:%M")>closing else "Within Permitted Period")
        final=("No Tracking Data" if not len(ev) else
               "Late Arrival + Early Departure" if arr_status=="Late" and dep_status=="Early Departure" else
               "Late Arrival" if arr_status=="Late" else
               "Early Departure" if dep_status=="Early Departure" else
               "Requires Manual Verification")
        district=v[mcols["district"]] if mcols["district"] else "Not available"
        vehicle=v[mcols["vehicle"]]
        task=v[mcols["task"]] if mcols["task"] else ""
        rows.append({
          "District":district,"Vehicle Registration":vehicle,"Task ID":task,
          "Tracking Vehicle": first[cols["vehicle"]] if first is not None else "",
          "Tracking Trips":len(ev),
          "First Tracking Activity":first_activity.strftime("%H:%M:%S") if pd.notna(first_activity) else "",
          "Last Tracking Activity":last_activity.strftime("%H:%M:%S") if pd.notna(last_activity) else "",
          "First ON Location":first[onloccol] if first is not None and onloccol else "",
          "Last OFF Location":last[offloccol] if last is not None and offloccol else "",
          "Camp Arrival":camp_arr.strftime("%H:%M:%S") if pd.notna(camp_arr) else "",
          "Camp Departure":camp_dep.strftime("%H:%M:%S") if pd.notna(camp_dep) else "",
          "Arrival Status":arr_status,"Departure Status":dep_status,
          "Camp Duration (minutes)":int((camp_dep-camp_arr).total_seconds()/60) if pd.notna(camp_arr) and pd.notna(camp_dep) and camp_dep>=camp_arr else "",
          "Calculation Evidence":evidence,"Final Status":final
        })
    result=pd.DataFrame(rows)
    # Raw trip event export includes master district/task match where possible.
    master_lookup={}
    for _,v in m.iterrows():
        if v["_match_key"] not in master_lookup:
            master_lookup[v["_match_key"]]=(v[mcols["district"]] if mcols["district"] else "",v[mcols["vehicle"]],v[mcols["task"]] if mcols["task"] else "")
    t["District"]=t["_key"].map(lambda k:master_lookup.get(k,("", "", ""))[0])
    t["Master Vehicle"]=t["_key"].map(lambda k:master_lookup.get(k,("", "", ""))[1])
    t["Task ID"]=t["_key"].map(lambda k:master_lookup.get(k,("", "", ""))[2])
    t["Match Status"]=t["_key"].map(lambda k:"Matched" if k in master_lookup else "Unmatched")
    events=t.drop(columns=["_key","_master_key"],errors="ignore")
    return result,events

def workbook(result,events):
    out=BytesIO()
    with pd.ExcelWriter(out,engine="openpyxl") as w:
        result.to_excel(w,index=False,sheet_name="Overall Summary")
        result[result["Arrival Status"]=="Late"].to_excel(w,index=False,sheet_name="Late Arrival")
        result[result["Departure Status"]=="Early Departure"].to_excel(w,index=False,sheet_name="Early Departure")
        result[result["Final Status"]=="No Tracking Data"].to_excel(w,index=False,sheet_name="No Tracking Data")
        result[result["Final Status"].str.contains("Verification",na=False)].to_excel(w,index=False,sheet_name="Verification")
        result.groupby("District",dropna=False).size().reset_index(name="Registered Vehicles").to_excel(w,index=False,sheet_name="District Summary")
        events.to_excel(w,index=False,sheet_name="Trip Events")
        for ws in w.book.worksheets:
            ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width=min(max(max(len(str(c.value or "")) for c in col)+2,12),45)
            for c in ws[1]:
                c.font=__import__("openpyxl").styles.Font(bold=True,color="FFFFFF")
                c.fill=__import__("openpyxl").styles.PatternFill("solid",fgColor="17365D")
    return out.getvalue()

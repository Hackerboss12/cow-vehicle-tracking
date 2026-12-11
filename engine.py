from __future__ import annotations
import re, math
from io import BytesIO
from datetime import datetime, date, time
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment

OUTPUT_COLUMNS = ["Sr.No", "District Name", "Vehicle Registration number", "Tracker Report/Task Generation report Till 08:00 PM", "Time of Task Generated", "Task Start Report 9 AM", "Late Camp", "Remarks"]
EARLY_COLUMNS = ["Sr.No", "District Name", "Vehicle Registration number", "Tracker Report/Task Generation report Till 08:00 PM", "Time of Task Generated", "Task End Report 3 PM", "Early left camp", "Remarks"]


def clean(s):
    return re.sub(r"[^a-z0-9]+", " ", str(s or "").strip().lower()).strip()

def norm(v):
    if pd.isna(v): return ""
    s = re.sub(r"[^A-Z0-9]", "", str(v).upper())
    # Registration suffix is not consistently present in exports (e.g. USG).
    return re.sub(r"USG$", "", s)

def find_col(cols, patterns):
    normalized = [(c, clean(c)) for c in cols]
    for p in patterns:
        p = clean(p)
        for original, candidate in normalized:
            if candidate == p: return original
    for p in patterns:
        p = clean(p)
        for original, candidate in normalized:
            if p and p in candidate: return original
    return None

def read_table(file):
    name = getattr(file, "name", "").lower()
    if hasattr(file, "seek"): file.seek(0)
    if name.endswith(".csv"):
        return pd.read_csv(file)
    xls = pd.ExcelFile(file)
    for sheet in xls.sheet_names:
        raw = pd.read_excel(xls, sheet_name=sheet, header=None)
        for h in range(min(15, len(raw))):
            vals = [clean(x) for x in raw.iloc[h].tolist()]
            joined = " ".join(vals)
            if any(x in joined for x in ["district", "amb reg", "vehicle", "group name"]) and any(x in joined for x in ["task id", "on at", "off at", "created date"]):
                df = pd.read_excel(xls, sheet_name=sheet, header=h)
                return df.loc[:, [c for c in df.columns if not str(c).startswith("Unnamed")]]
    return pd.read_excel(xls, sheet_name=0)

def _read_datetime(value):
    if pd.isna(value) or str(value).strip() == "": return pd.NaT
    if isinstance(value, (datetime, pd.Timestamp)): return pd.Timestamp(value)
    if isinstance(value, time): return pd.Timestamp.combine(date.today(), value)
    try: return pd.to_datetime(value, errors="coerce", dayfirst=True)
    except Exception: return pd.NaT

def _time_on_master_date(value, master_date):
    dt = _read_datetime(value)
    if pd.isna(dt): return pd.NaT
    if pd.notna(master_date): return pd.Timestamp.combine(pd.Timestamp(master_date).date(), dt.time())
    return dt

def read_master(file):
    df = read_table(file).copy()
    cols = {
        "district": find_col(df.columns, ["DistrictName", "District Name", "District"]),
        "vehicle": find_col(df.columns, ["Amb Reg No", "Vehicle Registration number", "Vehicle Registration", "Registration"]),
        "task": find_col(df.columns, ["Task Id", "Task ID", "TaskId"]),
        "created": find_col(df.columns, ["Created Date & Time", "Created Date and Time", "Time of Task Generated", "Task Generated"]),
        "completed": find_col(df.columns, ["Completed Date &Time", "Completed Date & Time", "Completed Date and Time"]),
    }
    if not cols["vehicle"]: raise ValueError("Master Excel mein Amb Reg No column nahi mila.")
    if not cols["task"]: raise ValueError("Master Excel mein Task Id column nahi mila.")
    df["_vehicle_key"] = df[cols["vehicle"]].map(norm)
    df["_task_key"] = df[cols["task"]].map(norm)
    return df[df["_vehicle_key"].ne("")].reset_index(drop=True), cols

def _coords(value):
    if pd.isna(value): return None
    nums = re.findall(r"[-+]?(?:\d+\.\d+|\d+)", str(value))
    if len(nums) < 2: return None
    a, b = float(nums[0]), float(nums[1])
    if abs(a) > 90 or abs(b) > 180: return None
    return (a, b)

def _distance(a, b):
    if a is None or b is None: return None
    lat1, lon1, lat2, lon2 = map(math.radians, [a[0], a[1], b[0], b[1]])
    dlat, dlon = lat2-lat1, lon2-lon1
    h = math.sin(dlat/2)**2 + math.cos(lat1)*math.cos(lat2)*math.sin(dlon/2)**2
    return 6371 * 2 * math.asin(math.sqrt(h))

def _same_place(coord_a, loc_a, coord_b, loc_b):
    dist = _distance(coord_a, coord_b)
    if dist is not None: return dist <= 1.0
    a, b = clean(loc_a), clean(loc_b)
    return bool(a and b and a == b)

def _tracking_rows(file, master_date):
    df = read_table(file).copy()
    vc = find_col(df.columns, ["Vehicle", "Vehicle Registration number", "Amb Reg No", "Vehicle Registration", "Ambulance Reg"])
    on = find_col(df.columns, ["On At"]); off = find_col(df.columns, ["Off At"])
    onloc = find_col(df.columns, ["On Location"]); offloc = find_col(df.columns, ["Off Location"])
    onco = find_col(df.columns, ["On Coords", "On Coordinates"]); offco = find_col(df.columns, ["Off Coords", "Off Coordinates"])
    if not vc: raise ValueError("Tracking Excel mein Vehicle column nahi mila.")
    if not on or not off: raise ValueError("GPS tracking Excel mein On At aur Off At dono columns zaroori hain.")
    df["_vehicle_key"] = df[vc].map(norm)
    df["_on"] = df[on].map(lambda x: _time_on_master_date(x, master_date))
    df["_off"] = df[off].map(lambda x: _time_on_master_date(x, master_date))
    df["_onloc"] = df[onloc].fillna("").astype(str) if onloc else ""
    df["_offloc"] = df[offloc].fillna("").astype(str) if offloc else ""
    df["_oncoord"] = df[onco].map(_coords) if onco else [None]*len(df)
    df["_offcoord"] = df[offco].map(_coords) if offco else [None]*len(df)
    return df[df["_vehicle_key"].ne("")].copy()

def _camp_candidates(rows):
    """Infer stop windows from trip endpoints; never invent a location when GPS evidence is weak."""
    trips = rows.dropna(subset=["_on", "_off"]).sort_values(["_on", "_off"]).to_dict("records")
    stops = []
    i = 0
    while i < len(trips)-1:
        first = trips[i]
        arrival = first["_off"]
        anchor_coord, anchor_loc = first["_offcoord"], first["_offloc"]
        if pd.isna(arrival):
            i += 1; continue
        j = i + 1
        departure = None
        evidence = anchor_coord is not None or bool(clean(anchor_loc))
        while j < len(trips):
            nxt = trips[j]
            same = _same_place(anchor_coord, anchor_loc, nxt["_oncoord"], nxt["_onloc"])
            if same:
                j += 1
                continue
            departure = nxt["_on"]
            break
        if departure is not None and evidence and departure >= arrival:
            minutes = (departure-arrival).total_seconds()/60
            if minutes >= 10:
                stops.append({"arrival":arrival, "departure":departure, "coord":anchor_coord, "location":anchor_loc, "minutes":minutes})
        # A >1km/location change starts the next potential camp-arrival evaluation.
        i = j if departure is not None else len(trips)-1
    return stops

def _choose_camp(rows):
    stops = _camp_candidates(rows)
    # A meaningful first daytime stop is treated as the probable camp. Later stops
    # are not allowed to replace it: they may be medicine trips after camp arrival.
    stops = [s for s in stops if 7 <= s["arrival"].hour <= 14 and s["minutes"] >= 30]
    if not stops: return None, "Manual Verification: probable camp location not established from GPS."
    stops.sort(key=lambda s: s["arrival"])
    return stops[0], ""

def make_report(master_file, tracking_file, mode):
    if mode not in ("late", "early"): raise ValueError("mode must be 'late' or 'early'")
    master, mc = read_master(master_file)
    rows=[]
    for i, m in master.iterrows():
        created = _read_datetime(m[mc["created"]]) if mc["created"] else pd.NaT
        day = created if pd.notna(created) else (_read_datetime(m[mc["completed"]]) if mc["completed"] else pd.NaT)
        tracker = _tracking_rows(tracking_file, day)
        matches = tracker[tracker["_vehicle_key"] == m["_vehicle_key"]]
        remark=""; event=pd.NaT; result=""
        if matches.empty:
            remark="Tracker Issue"
        else:
            camp, issue = _choose_camp(matches)
            if issue:
                remark=issue
            else:
                event = camp["arrival"] if mode == "late" else camp["departure"]
                minute=event.hour*60+event.minute
                if mode == "late" and minute >= 9*60+16:
                    result=f"arrived late {minute-9*60:03d} minutes"
                elif mode == "early" and minute <= 14*60+44:
                    result=f"Early Left {15*60-minute:03d} minutes"
                # If trip records exist but no departure can be established, don't assume on-time.
                if mode == "early" and pd.isna(event): remark="Manual Verification: camp departure not established from GPS."
        # Preserve remarks if the tracking export contains a Remarks column.
        rcol=find_col(matches.columns, ["Remarks"]) if not matches.empty else None
        if rcol:
            extra=[str(x).strip() for x in matches[rcol].dropna() if str(x).strip()]
            if extra: remark="; ".join(dict.fromkeys([remark]+extra)).strip("; ")
        event_out=None if pd.isna(event) else event.to_pydatetime()
        gen_out=None if pd.isna(created) else created.to_pydatetime()
        task=m[mc["task"]]
        rows.append({"Sr.No":i+1,"District Name":m[mc["district"]] if mc["district"] else "","Vehicle Registration number":m[mc["vehicle"]],"Tracker Report/Task Generation report Till 08:00 PM":task,"Time of Task Generated":gen_out,("Task Start Report 9 AM" if mode=="late" else "Task End Report 3 PM"):event_out,("Late Camp" if mode=="late" else "Early left camp"):result,"Remarks":remark})
    return pd.DataFrame(rows, columns=OUTPUT_COLUMNS if mode=="late" else EARLY_COLUMNS)

def make_workbook(report, mode):
    out=BytesIO(); sheet="Late Camp" if mode=="late" else "Early Left"
    with pd.ExcelWriter(out, engine="openpyxl", datetime_format="mm/dd/yyyy h:mm:ss AM/PM") as writer:
        report.to_excel(writer,index=False,sheet_name=sheet); ws=writer.book[sheet]
        ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
        for col in ws.columns:
            letter=col[0].column_letter
            max_len=max((len(str(c.value)) if c.value is not None else 0 for c in col),default=10)
            ws.column_dimensions[letter].width=min(max(max_len+2,12),48)
        for cell in ws[1]:
            cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="17365D"); cell.alignment=Alignment(wrap_text=True,vertical="center")
        ws.row_dimensions[1].height=34
        for row in ws.iter_rows(min_row=2):
            for cell in (row[4],row[5]):
                if cell.value is not None: cell.number_format="mm/dd/yyyy h:mm:ss AM/PM"
            for cell in row: cell.alignment=Alignment(vertical="center",wrap_text=True)
    return out.getvalue()

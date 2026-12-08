from __future__ import annotations
import re
from io import BytesIO
from datetime import datetime, date, time
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

OUTPUT_COLUMNS = [
    "Sr.No", "District Name", "Vehicle Registration number",
    "Tracker Report/Task Generation report Till 08:00 PM",
    "Time of Task Generated", "Task Start Report 9 AM", "Late Camp", "Remarks"
]
EARLY_COLUMNS = [
    "Sr.No", "District Name", "Vehicle Registration number",
    "Tracker Report/Task Generation report Till 08:00 PM",
    "Time of Task Generated", "Task End Report 3 PM", "Early left camp", "Remarks"
]

def clean(s):
    return re.sub(r"[^a-z0-9]+", " ", str(s or "").strip().lower()).strip()

def norm(v):
    if pd.isna(v): return ""
    return re.sub(r"[^A-Z0-9]", "", str(v).upper())

def find_col(cols, patterns):
    normalized = [(c, clean(c)) for c in cols]
    for p in patterns:
        p = clean(p)
        for original, candidate in normalized:
            if candidate == p: return original
        for original, candidate in normalized:
            if p in candidate: return original
    return None

def read_table(file):
    name = getattr(file, "name", "").lower()
    if name.endswith(".csv"):
        # Daily exports sometimes have a title row before the real headings.
        for header in range(4):
            file.seek(0)
            df = pd.read_csv(file, header=header)
            cols = [clean(c) for c in df.columns]
            if (any("district" in c for c in cols) and any(("task id" in c or "taskid" in c or "vehicle registration" in c or "amb reg" in c) for c in cols)) or any("task id" in c or "taskid" in c for c in cols):
                return df.loc[:, [c for c in df.columns if not str(c).startswith("Unnamed")]]
        file.seek(0)
        return pd.read_csv(file)
    xls = pd.ExcelFile(file)
    for sheet in xls.sheet_names:
        raw = pd.read_excel(file, sheet_name=sheet, header=None)
        for h in range(min(12, len(raw))):
            vals = [clean(x) for x in raw.iloc[h].tolist()]
            if (any("district" in x for x in vals) and any(("task id" in x or "taskid" in x or "vehicle registration" in x or "amb reg" in x) for x in vals)) or any("task id" in x or "taskid" in x for x in vals):
                df = pd.read_excel(file, sheet_name=sheet, header=h)
                return df.loc[:, [c for c in df.columns if not str(c).startswith("Unnamed")]]
    return pd.read_excel(file, sheet_name=0)

def read_master(file):
    df = read_table(file).copy()
    cols = {
        "district": find_col(df.columns, ["DistrictName", "District Name", "District"]),
        "vehicle": find_col(df.columns, ["Amb Reg No", "Vehicle Registration number", "Vehicle Registration", "Registration"]),
        "task": find_col(df.columns, ["Task Id", "Task ID", "TaskId"]),
        "created": find_col(df.columns, ["Created Date & Time", "Time of Task Generated", "Task Generated"]),
    }
    if not cols["vehicle"]: raise ValueError("Master file mein Amb Reg No / Vehicle Registration column nahi mila.")
    if not cols["task"]: raise ValueError("Master file mein Task Id / Task ID column zaroori hai.")
    df = df.copy()
    df["_vehicle_key"] = df[cols["vehicle"]].map(norm)
    df["_task_key"] = df[cols["task"]].map(norm)
    df = df[df["_vehicle_key"].ne("")].reset_index(drop=True)
    return df, cols

def _read_datetime(value):
    if pd.isna(value) or str(value).strip() == "": return pd.NaT
    if isinstance(value, (datetime, pd.Timestamp)): return pd.Timestamp(value)
    if isinstance(value, time): return pd.Timestamp.combine(date.today(), value)
    try: return pd.to_datetime(value, errors="coerce", dayfirst=True)
    except Exception: return pd.NaT

def _time_on_master_date(value, master_date):
    dt = _read_datetime(value)
    if pd.isna(dt): return pd.NaT
    # Reports are daily; use the date from the Master file to avoid dd/mm vs mm/dd ambiguity.
    if pd.notna(master_date):
        return pd.Timestamp.combine(pd.Timestamp(master_date).date(), dt.time())
    return dt

def _source_lookup(source, mode):
    df = read_table(source).copy()
    task_col = find_col(df.columns, ["Task Id", "Task ID", "TaskId", "Tracker Report/Task Generation report"])
    vehicle_col = find_col(df.columns, ["Vehicle Registration number", "Amb Reg No", "Vehicle Registration", "Vehicle", "Ambulance Reg"])
    if mode == "late":
        time_col = find_col(df.columns, ["Task Start Report 9 AM", "Task Start Time", "Start Time", "Started At", "On At"])
        # A completed output report may already carry the result in its Late Camp column.
        remarks_col = find_col(df.columns, ["Remarks"])
        result_col = find_col(df.columns, ["Late Camp"])
    else:
        time_col = find_col(df.columns, ["Task End Report 3 PM", "Task End Time", "End Time", "Completed Date &Time", "Completed Date & Time", "Off At"])
        remarks_col = find_col(df.columns, ["Remarks"])
        result_col = find_col(df.columns, ["Early left camp", "Early Left Camp"])
    if not task_col and not vehicle_col:
        raise ValueError("Tracking file mein Task ID ya Vehicle Registration column nahi mila.")
    if not time_col:
        raise ValueError(("Late Camp ke liye Task Start Report / Start Time" if mode == "late" else "Early Left ke liye Task End Report / End Time") + " column nahi mila. Ignition On/Off summary ki bajaye task start/end report upload karein.")
    df["_task_key"] = df[task_col].map(norm) if task_col else ""
    df["_vehicle_key"] = df[vehicle_col].map(norm) if vehicle_col else ""
    df["_event_time"] = df[time_col].map(_read_datetime)
    df["_remarks"] = df[remarks_col].fillna("").astype(str).str.strip() if remarks_col else ""
    df["_existing_result"] = df[result_col].fillna("").astype(str).str.strip() if result_col else ""
    # Keep the first available event for starts and the latest for ends when duplicate rows exist.
    df = df[df["_task_key"].ne("") | df["_vehicle_key"].ne("")]
    return df, task_col, vehicle_col, time_col

def _get_match(src, task_key, vehicle_key):
    if task_key:
        rows = src[src["_task_key"] == task_key]
        if len(rows): return rows
    if vehicle_key:
        rows = src[src["_vehicle_key"] == vehicle_key]
        if len(rows): return rows
    return src.iloc[0:0]

def make_report(master_file, tracking_file, mode):
    master, mc = read_master(master_file)
    src, _, _, time_col = _source_lookup(tracking_file, mode)
    rows = []
    cutoff_minute = 9 * 60 + 16 if mode == "late" else 14 * 60 + 45
    baseline_minute = 9 * 60 if mode == "late" else 15 * 60
    for i, m in master.iterrows():
        task = m[mc["task"]]
        task_key = m["_task_key"]
        vehicle = m[mc["vehicle"]]
        matches = _get_match(src, task_key, m["_vehicle_key"])
        valid = matches[matches["_event_time"].notna()] if len(matches) else matches
        event = pd.NaT
        remark = ""
        if len(valid):
            valid = valid.sort_values("_event_time")
            event = valid.iloc[0]["_event_time"] if mode == "late" else valid.iloc[-1]["_event_time"]
        if len(matches):
            remarks = [x for x in matches["_remarks"].tolist() if x and x.lower() != "nan"]
            remark = "; ".join(dict.fromkeys(remarks))
        if pd.isna(event):
            remark = "; ".join(dict.fromkeys(x for x in [remark, "Tracker Issue"] if x))
            event_out = None
            result = ""
        else:
            created = _read_datetime(m[mc["created"]]) if mc["created"] else pd.NaT
            event = _time_on_master_date(event, created)
            event_out = event.to_pydatetime()
            if mode == "late":
                event_minute = event.hour * 60 + event.minute
                if event_minute >= cutoff_minute:
                    mins = event_minute - baseline_minute
                    result = f"arrived late {mins:03d} minutes"
                else: result = ""
            else:
                event_minute = event.hour * 60 + event.minute
                if event_minute < cutoff_minute:
                    mins = baseline_minute - event_minute
                    result = f"Early Left {mins:03d} minutes"
                else: result = ""
            # Retain any source remark even when a time/result was calculated.
        generated = _read_datetime(m[mc["created"]]) if mc["created"] else pd.NaT
        if pd.isna(generated): generated_out = None
        else: generated_out = generated.to_pydatetime()
        rows.append({
            "Sr.No": i + 1,
            "District Name": m[mc["district"]] if mc["district"] else "",
            "Vehicle Registration number": vehicle,
            "Tracker Report/Task Generation report Till 08:00 PM": task,
            "Time of Task Generated": generated_out,
            ("Task Start Report 9 AM" if mode == "late" else "Task End Report 3 PM"): event_out,
            ("Late Camp" if mode == "late" else "Early left camp"): result,
            "Remarks": remark,
        })
    return pd.DataFrame(rows, columns=OUTPUT_COLUMNS if mode == "late" else EARLY_COLUMNS)

def make_workbook(report, mode):
    out = BytesIO()
    sheet = "Late Camp" if mode == "late" else "Early Left"
    with pd.ExcelWriter(out, engine="openpyxl", datetime_format="mm/dd/yyyy h:mm:ss AM/PM") as writer:
        report.to_excel(writer, index=False, sheet_name=sheet)
        ws = writer.book[sheet]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        widths = {"A":10,"B":20,"C":28,"D":48,"E":30,"F":30,"G":26,"H":32}
        for col, width in widths.items(): ws.column_dimensions[col].width = width
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="17365D")
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[1].height = 34
        for row in ws.iter_rows(min_row=2):
            for cell in (row[4], row[5]):
                if cell.value is not None: cell.number_format = "mm/dd/yyyy h:mm:ss AM/PM"
            for cell in row: cell.alignment = Alignment(vertical="center")
    return out.getvalue()

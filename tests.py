from io import BytesIO
from datetime import datetime
import pandas as pd
from engine import make_report, make_workbook

class NamedBytesIO(BytesIO):
    name = "sample.xlsx"

def workbook_bytes(df):
    b=NamedBytesIO(); df.to_excel(b,index=False); b.seek(0); return b

def run_tests():
    master=pd.DataFrame([{
        "Sr No":1,"DistrictName":"Okara","Amb Reg No":"ABC-123-USG","Task Id":"TASK-001",
        "Created Date & Time":datetime(2026,12,10,8,0),"Completed Date &Time":datetime(2026,12,10,20,0)
    },{
        "Sr No":2,"DistrictName":"Lahore","Amb Reg No":"XYZ-999-USG","Task Id":"TASK-002",
        "Created Date & Time":datetime(2026,12,10,8,5),"Completed Date &Time":datetime(2026,12,10,20,0)
    }])
    # First trip reaches the probable camp at 9:16. The next trip starts within 1 KM,
    # so the first arrival is retained. A later movement beyond 1 KM marks departure.
    tracking=pd.DataFrame([
        {"Group Name":"G1","Vehicle":"ABC123","On At":datetime(2026,12,10,8,30),"On Location":"Road","On Coords":"30.8000, 73.4500","Off At":datetime(2026,12,10,9,16),"Off Location":"Camp","Off Coords":"30.8100, 73.4600","Duration":"00:46","Mileage":12},
        {"Group Name":"G1","Vehicle":"ABC123","On At":datetime(2026,12,10,9,45),"On Location":"Camp Gate","On Coords":"30.8105, 73.4605","Off At":datetime(2026,12,10,10,00),"Off Location":"Camp","Off Coords":"30.8102, 73.4602","Duration":"00:15","Mileage":2},
        {"Group Name":"G1","Vehicle":"ABC123","On At":datetime(2026,12,10,14,30),"On Location":"Medicine Point","On Coords":"30.9000, 73.5500","Off At":datetime(2026,12,10,14,50),"Off Location":"Medicine Point","Off Coords":"30.9002, 73.5502","Duration":"00:20","Mileage":8},
    ])
    late=make_report(workbook_bytes(master),workbook_bytes(tracking),"late")
    assert late.loc[0,"Late Camp"] == "arrived late 016 minutes", late.to_dict("records")
    assert late.loc[1,"Remarks"] == "Tracker Issue", late.to_dict("records")
    early=make_report(workbook_bytes(master),workbook_bytes(tracking),"early")
    assert early.loc[0,"Early left camp"] == "Early Left 030 minutes", early.to_dict("records")
    assert early.loc[1,"Remarks"] == "Tracker Issue", early.to_dict("records")
    assert len(make_workbook(late,"late")) > 1000
    assert len(make_workbook(early,"early")) > 1000
    # Boundary examples requested: 9:30 => 030 and 2:44 => 016.
    late_930=tracking.copy(); late_930.loc[0,"Off At"]=datetime(2026,12,10,9,30)
    late_930.loc[1,"On At"]=datetime(2026,12,10,9,45)
    report_930=make_report(workbook_bytes(master),workbook_bytes(late_930),"late")
    assert report_930.loc[0,"Late Camp"] == "arrived late 030 minutes", report_930.to_dict("records")
    early_244=tracking.copy(); early_244.loc[2,"On At"]=datetime(2026,12,10,14,44)
    report_244=make_report(workbook_bytes(master),workbook_bytes(early_244),"early")
    assert report_244.loc[0,"Early left camp"] == "Early Left 016 minutes", report_244.to_dict("records")
    print("PASS: Late Camp thresholds (9:16 = 016; 9:30 = 030 minutes)")
    print("PASS: Early Left thresholds (14:44 = 016; 14:30 = 030 minutes)")
    print("PASS: USG registration normalization")
    print("PASS: Missing tracker record -> Tracker Issue")
    print("PASS: Separate XLSX workbooks generated")

if __name__ == "__main__": run_tests()

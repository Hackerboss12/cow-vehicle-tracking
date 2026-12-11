# COW Vehicle Tracking Analyzer

Browser-based Streamlit app for separate Late Camp and Early Left Excel reports. After cloud deployment, users need only a browser; Python is not required on their Windows PC.

## Uploads
1. Master Excel: `Sr No`, `DistrictName`, `Amb Reg No`, `Task Id`, `Created Date & Time` (and optionally `Completed Date &Time`).
2. Late Camp GPS Tracking Excel.
3. Early Left GPS Tracking Excel.

Tracking workbook columns: `Group Name`, `Vehicle`, `On At`, `On Location`, `On Coords`, `Off At`, `Off Location`, `Off Coords`, `Duration`, `Mileage`. The analyzer uses vehicle registration and GPS trip endpoints. `Duration` and `Mileage` are retained as source data but are not needed for matching. The two tracking uploads are independent.

## Rules
- Late Camp: 9:00–9:15 AM is grace; 9:16 AM onward is late. Delay is measured from 9:00 AM (9:16 = 016 minutes).
- Early Left: 2:45–3:00 PM is grace; 2:44 PM or earlier is early. Difference is measured from 3:00 PM (2:44 = 016 minutes).
- Registration matching removes punctuation/spacing and a trailing `USG` suffix.
- GPS stop inference uses coordinates (Haversine distance) or matching location names. Consecutive movements within 1 KM remain the same probable location; a move beyond 1 KM starts evaluation of a new arrival.
- The first sufficiently long (30+ minute) daytime stationary stop is treated as the probable camp. Later stops do not replace it, so subsequent medicine trips do not overwrite the first camp arrival/departure. If no defensible stop can be inferred from GPS, the report flags `Manual Verification` instead of guessing. This is a conservative inference, not a substitute for a known official camp geofence.
- Vehicles with no tracking rows are marked `Tracker Issue`; source `Remarks` are retained.
- Output reports are separate, have the requested eight columns, use `mm/dd/yyyy h:mm:ss AM/PM`, freeze the header, enable filters and auto-size columns.

## Deploy online (no Windows installation)
1. Create a **private** GitHub repository and upload `app.py`, `engine.py`, `requirements.txt`, and `.streamlit/config.toml`.
2. Sign in to [Streamlit Community Cloud](https://share.streamlit.io/) and choose **Create app**.
3. Select the repository, branch, and `app.py` as the Main file path, then deploy.
4. Open the generated HTTPS app URL in any browser. Upload the Master and relevant tracking workbooks and download each report separately.
5. Keep the GitHub repository private and do not upload confidential operational data to a public repository. Confirm departmental approval and the hosting provider's data-handling terms before uploading real vehicle/ambulance records.

## Local testing (optional, not needed by end users)
```bash
pip install -r requirements.txt
streamlit run app.py
```

## GPS limitation
The supplied tracking schema does not contain an official camp coordinate/geofence or a camp identifier. GPS-only inference can therefore be ambiguous, especially when a vehicle has multiple long stops. The application deliberately flags uncertain cases for manual verification. For higher confidence, add an official camp location/coordinate for each vehicle or district.

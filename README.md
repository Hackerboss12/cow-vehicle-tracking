# COW Vehicle Tracking Analyzer – Cloud version
A browser-based Streamlit application. End users need only a browser; Python is required only by a developer if running locally.

## Deploy online
1. Put `app.py`, `engine.py`, `requirements.txt` and `.streamlit/config.toml` in a private GitHub repository.
2. Sign in at https://share.streamlit.io/ with GitHub.
3. Create an app and select `app.py`.
4. Deploy and open the HTTPS URL in any browser.

Do not publish official patient/staff data or credentials in a public repository. Review hosting privacy and retention before uploading departmental records.

## Actual supplied workbook formats supported
- Master: `DistrictName`, `Amb Reg No`, `Task Id` and other columns.
- Tracking: report title/metadata rows followed by `Group Name`, `Vehicle`, `On At`, `On Location`, `On Coords`, `Off At`, `Off Location`, `Off Coords`, `Duration`, `Mileage`.
The tracking parser detects the real header row rather than assuming it is row 1.

## Camp arrival/departure accuracy
The supplied master workbook does not include camp coordinates. A tracking trip export alone cannot prove which recorded location is the designated camp. For verified geofence-based camp times, upload an optional third file with columns:
`Vehicle Registration`, `Camp Latitude`, `Camp Longitude`.
Without that file, the app reports first/last tracking activity and marks camp times as not verified. It must not mislabel trip start/end as camp arrival/departure.

## Local developer run (optional)
`pip install -r requirements.txt`
`streamlit run app.py`

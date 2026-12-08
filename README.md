# COW Late Camp & Early Left Analyzer

A browser-based Streamlit app. No local Python installation is required after deployment to Streamlit Community Cloud.

## Inputs
- One common Punjab Master workbook containing District, vehicle registration, Task ID, and preferably Created Date & Time.
- A separate Late Camp tracking report containing Task ID and task-start time.
- A separate Early Left tracking report containing Task ID and task-end time.

The app has two independent workflows. Generate Late Camp using the Master + Late Camp file only, or Early Left using the Master + Early Left file only. Each produces its own Excel file with the requested eight columns.

## Final calculation rules
- Late Camp: 9:15 AM is within the relaxation window. From 9:16 AM onward mark late; minutes are calculated from 9:00 AM (e.g. 9:22 = 022 minutes).
- Early Left: 2:45 PM is within the relaxation window. At 2:44 PM or earlier mark early; minutes are calculated back from 3:00 PM (e.g. 2:44 = 016 minutes).
- Missing/unmatched task times are marked `Tracker Issue` in Remarks.
- Existing remarks from the tracking file are retained.

## Run locally (optional)
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy online
1. Create a GitHub repository and upload all project files (including `.streamlit/config.toml`).
2. In Streamlit Community Cloud, connect the GitHub repository.
3. Set the main file path to `app.py` and deploy.
4. Keep departmental source data private. Do not upload sensitive records to a public app without department approval.

## Input note
Use the task start/end report that contains Task ID plus the appropriate task start or end time. An ignition ON/OFF trip summary without Task ID cannot reliably be joined to a camp task. The app will show an error if the required time column is missing rather than silently generating misleading results.

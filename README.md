# Speed Tracker: GPS Fleet Speed Visualisation

A web app that turns GPS tracker trip reports into an interactive speed map. Upload an Excel report, set a speed limit, and see where and when vehicles went over it.

**Live app:** https://speed-tracker-web-app.vercel.app/

**Tools:** Python, Dash, Plotly, pandas, openpyxl. Deployed on Vercel.

## What it does

1. **Upload** a trip report in Excel format (.xlsx or .xls). The app reads the device name, time stamp, latitude, longitude and moving speed of every record.
2. **Filter** by device, date range and hour of the day.
3. **Set a speed limit** in km/h (default 50 km/h).
4. **Choose a view:**
   - **Speed heatmap:** every record on the map, coloured by speed.
   - **Speed vs limit:** records within the limit in blue, records over it in red.
   - **Violations only:** just the records over the limit.
5. **Read the summary:** number of locations, number of violations, violation rate, peak speed and average speed.

The layout adapts to phones: on a small screen the filter panel slides in from the side, and the map fills the screen.

## Input format

The app expects the "All Reports" Excel export from the Tramigo Cloud (Reports → Trip → All Reports → Download). It needs these columns:

| Column | Example |
|---|---|
| Device Name | Vehicle One |
| Date and Time (UTC) | 2026-04-23 23:46:54 |
| Latitude | 6.09302 |
| Longitude | -0.25690 |
| Moving speed | 4 km/h |

Speeds written with units (for example "4 km/h") are converted to numbers automatically. A demonstration file can be downloaded from the app itself.

## Run it locally

```bash
pip install -r requirements.txt
python app.py
```

Then open http://127.0.0.1:8050 in a browser.

## Files

| File | Contents |
|---|---|
| `app.py` | The whole app: layout, upload handling, filters, map and summary |
| `assets/custom.css` | Styles, including the mobile layout |
| `requirements.txt` | Python packages |
| `vercel.json` | Vercel deployment settings |

## Screenshots

![Desktop view](screenshots/desktop.png)

![Phone view](screenshots/phone.png)


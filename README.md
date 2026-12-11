# KVIM | Career Intelligence Hub (v2)

An interactive Individual Student Dashboard in **HTML, CSS, and JavaScript** ready for GitHub Pages, backed by an **Open-Link Google Sheet**.

## What's New in v2
- **Searchable Student Switcher & Prev/Next Steppers:** Instantly search by student name, register number, or specialisation right in the top bar, or step through all 105 students one by one.
- **Batch Student Directory:** Click **Student Profile** in the left sidebar to browse all 105 students in a searchable table and jump to any student's dashboard.
- **Resilient Google Sheet Connector:** Automatically handles CORS/JSONP fallbacks, normalizes column headers, and displays clear diagnostics if a file hasn't been converted from `.xlsx` to native Google Sheets format yet.

## How to Connect Your Google Sheet (2 Minutes)
1. Upload `KVIM_Career_Intelligence_Hub_GSheet_Data.xlsx` to Google Drive and open it with **Google Sheets**.
2. **Crucial Step:** In Google Sheets, click **File → Save as Google Sheets** so it converts from `.xlsx` into a native Google Sheet.
3. Click **Share** (top right) → General Access → **Anyone with the link → Viewer**.
4. Copy the Google Sheet URL, open your GitHub Pages dashboard, click **CONNECT SHEET**, paste the link, and click **Connect & Sync Sheet**.

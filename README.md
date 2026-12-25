# WCK weekly reports

Extract the whole folder to a writable local directory. On Windows install Python 3.11 or 3.12 and double-click Start_Windows.bat. First launch requires internet for dependencies. Leave the terminal open while using the app. Press Ctrl+C to stop.

Manual start on any platform with Python in a virtual environment

    python -m pip install -r requirements.txt
    python -m streamlit run app.py --server.address=127.0.0.1

Upload the weekly .xlsx file in the sidebar. Choose a week, add Hebrew notes if desired, check both pages and download. Save uploaded weeks to retain their numbers in history.sqlite. Re-saving a start date replaces it. Notes are session-only. Keep this single-user app local. All users of a shared deployment would share history. Back up the database with the app closed.

Enter a week (שבוע 46 or 46) and dates (08-14/11 or 29/11-05/12) manually. These fields control the printed header and chart labels. Year comes from the Excel start date. Manual labels do not change stored data. Prior weeks are positioned relative to the selected workbook by seven-day intervals. Example PDF uses week 45 because the supplied workbook covers 1–7 November 2026.

The workbook uses row 5 for kitchen and truck names, A6:A12 for dates, and Water A2:G2 and A3:G3. Recalculate formulas in Excel before uploading. Cold meals are excluded. The map is static. The 2026 historical curves are approximate, traced from the supplied PDF (weeks 11–46). Disable them in the sidebar to use only workbooks. Uploaded and saved data replace matching historical points. The most recent 36 week slots in the reporting year are shown. Missing weeks remain gaps.

The PDF uses the supplied three-page artwork and embedded Suez One. See fonts/OFL.txt for the font licence. Keep the app files together. To migrate prior saved weeks copy your previous history.sqlite into the new folder before launching.

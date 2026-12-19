# Apps Script Attendance Tracker

Google Sheets attendance tracker with P/A dropdowns and an automatic summary.

## Features
- Custom "Attendance" menu inside the sheet
- Adds a column for today's date with a P/A dropdown for every student
- Builds a Summary sheet with present, absent and attendance percentage per student

## Setup
1. Create a Google Sheet, then Extensions > Apps Script and paste Code.gs.
2. Reload the sheet: an "Attendance" menu appears.
3. The script creates an "Attendance" sheet if it does not exist. Type student names in column A from row 2.
4. Use Attendance > Add today as a new column each class day, then Attendance > Build summary.

## Note
The script was syntax-checked locally. It uses Google Sheets services, so try it in your own sheet before relying on it.

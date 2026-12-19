/**
 * Attendance tracker for Google Sheets.
 *
 * Layout of the "Attendance" sheet: column A = student name, row 1 = headers,
 * columns B.. = one column per class date. Enter P (present) or A (absent) in the cells.
 * The menu "Attendance" adds a new date column and builds a summary sheet.
 */
const SHEET_NAME = 'Attendance';
const SUMMARY_NAME = 'Summary';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Attendance')
    .addItem('Add today as a new column', 'addTodayColumn')
    .addItem('Build summary', 'buildSummary')
    .addToUi();
}

/** Creates the Attendance sheet if needed and returns it. */
function getAttendanceSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.getRange('A1').setValue('Student');
    sheet.setFrozenRows(1);
    sheet.setFrozenColumns(1);
  }
  return sheet;
}

/** Adds a header with today's date and a P/A dropdown for every student row. */
function addTodayColumn() {
  const sheet = getAttendanceSheet();
  const col = sheet.getLastColumn() + 1;
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  sheet.getRange(1, col).setValue(today);
  const students = Math.max(sheet.getLastRow() - 1, 0);
  if (students > 0) {
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(['P', 'A'], true).build();
    sheet.getRange(2, col, students, 1).setDataValidation(rule).setValue('P');
  }
}

/** Counts P/A per student and writes the percentage to the Summary sheet. */
function buildSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = getAttendanceSheet().getDataRange().getValues();
  const rows = [['Student', 'Present', 'Absent', 'Attendance %']];
  for (let r = 1; r < data.length; r++) {
    const marks = data[r].slice(1).map((v) => String(v).toUpperCase());
    const present = marks.filter((m) => m === 'P').length;
    const absent = marks.filter((m) => m === 'A').length;
    const total = present + absent;
    rows.push([data[r][0], present, absent, total ? Math.round((present / total) * 100) + '%' : '-']);
  }
  const summary = ss.getSheetByName(SUMMARY_NAME) || ss.insertSheet(SUMMARY_NAME);
  summary.clear();
  summary.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  summary.getRange(1, 1, 1, rows[0].length).setFontWeight('bold');
}

/** @OnlyCurrentDoc */
/**
 * @fileoverview Recorded macro(s). The "@OnlyCurrentDoc" line above tells Google that this
 * script only needs access to the spreadsheet it is attached to, not all of the user's files.
 */

/**
 * Prepares the Report tab for a new week's data.
 *
 * Steps:
 *  1. Insert two blank columns at F:G (rows 4-23), pushing last week's columns to the right.
 *  2. Copy only the formatting from H4:I23 (last week's columns) onto the new columns,
 *     so the new week looks the same as the old ones.
 *  3. Add the "SUB" and "COM" headings in F5:G5.
 *  4. Copy the total formula from H23 down to F23 so the new column has its own
 *     "Completion Total".
 *  5. Add the "Completion Total =" label in F22.
 *
 * NOTE: The cell addresses here are written directly in A1 notation. If the layout of the
 * Report tab changes (for example more schools), update them to match.
 *
 * @return {void}
 */
function format() {
  // Get the Report tab by name (the name comes from nsSettings so it only lives in one place).
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nsSettings.tabsInfo.main2.name)
  // Select F4:G23 and insert two new columns there, shifting existing columns to the right.
  spreadsheet.getRange('F4:G23').activate();
  spreadsheet.getRange('F4:G23').insertCells(SpreadsheetApp.Dimension.COLUMNS);
  // After the insert, last week's columns are now H:I. Copy their FORMAT ONLY (no values) to the active range (F:G).
  spreadsheet.getRange('H4:I23').copyTo(spreadsheet.getActiveRange(), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  // Column headings for the new pair of columns.
  spreadsheet.getRange('F5:G5').setValues([["SUB","COM"]])
  // Copy the total formula from last week's column (H23) into the new one (F23); Sheets adjusts the references.
  spreadsheet.getRange('H23').copyTo(spreadsheet.getRange('F23'), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
  // Label for the totals row.
  spreadsheet.getRange('F22').setValue("Completion Total =")  
};
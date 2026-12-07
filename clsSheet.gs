/**
 * @fileoverview A small wrapper class around one tab of a Google Spreadsheet.
 *
 * Instead of repeating SpreadsheetApp.openById(...).getSheetByName(...) and the long
 * getRange(...) calls everywhere, other files create a mySheet object and call a
 * descriptive method on it. All row/column numbers come from {@link nsSettings}.
 */

/**
 * Wraps a single tab (sheet) of a spreadsheet and provides the read/write operations
 * the FAFSA Helpers need.
 *
 * @example
 * const report = new mySheet(nsSettings.sheetID(), nsSettings.tabsInfo.main2.name)
 * const values = report.schoolInfo()
 */
class mySheet {
  /**
   * Opens the spreadsheet and finds the requested tab.
   *
   * @param {string} sheetID - The ID of the spreadsheet (see {@link nsSettings.sheetID}).
   * @param {string} tabName - The exact name of the tab to work with (e.g. "Report").
   *   NOTE: if no tab has this name, getSheetByName returns null and later calls will fail.
   */
  constructor (sheetID,tabName){
    /** @private {GoogleAppsScript.Spreadsheet.Spreadsheet} The whole spreadsheet file. */
    this.sheet_  = SpreadsheetApp.openById(sheetID)
    /** @private {GoogleAppsScript.Spreadsheet.Sheet} The single tab we are working with. */
    this.dataTab_= this.sheet_.getSheetByName(tabName)
  }

  /**
   * The whole spreadsheet (all tabs).
   * @type {GoogleAppsScript.Spreadsheet.Spreadsheet}
   */
  get sheet (){
    return this.sheet_
  }

  /**
   * The one tab this object was created for.
   * @type {GoogleAppsScript.Spreadsheet.Sheet}
   */
  get dataTab (){
    return this.dataTab_
  }

  /**
   * The last row on the tab that contains any data.
   * @type {number}
   */
  get lastRow (){
    return this.dataTab_.getLastRow()
  }
/**Methods...... */

  /**
   * Reads the school information block (columns A-D, rows 6-21 on the Report tab):
   * school name, goal, 26-27 count and the current percent.
   *
   * The position and size of the block come from nsSettings.ranges.schoolInfo.
   *
   * @return {Array<Array<*>>} A 2-D array: one inner array per school, one value per column.
   *   For example, schoolInfo()[0][2] is the "26-27" count (column C) of the first school.
   */
  schoolInfo (){
    return this.dataTab_.getRange(
      nsSettings.ranges.schoolInfo.rows.start,       // first row
      nsSettings.ranges.schoolInfo.cols.start,       // first column
      nsSettings.ranges.schoolInfo.rows.numRows(),   // how many rows
      nsSettings.ranges.schoolInfo.cols.numCols()    // how many columns
    ).getValues()
  }

  /**
   * Writes the calculated percentages into the % column (column D) of the Report tab.
   *
   * The destination is a single column that is as tall as the school list, so `arr`
   * must have exactly that many rows and each inner array must hold exactly 1 value,
   * otherwise Google Sheets throws "number of rows in the data does not match...".
   *
   * @param {Array<Array<string>>} arr - 2-D array shaped [[ "80.00%" ], [ "58.33%" ], ...],
   *   one single-item row per school, in the same order as the Report tab.
   * @return {boolean} Always true (lets the caller confirm the write finished).
   */
  updatePercents (arr){
    this.dataTab_.getRange(
      nsSettings.ranges.schoolInfo.rows.start,       // first school row
      nsSettings.ranges.schoolInfo.cols.end,         // the LAST column of the block = the % column
      nsSettings.ranges.schoolInfo.rows.numRows(),   // one row per school
      1                                              // a single column wide
    ).setValues(arr)

    return true
  }

  /**
   * Reads the newly downloaded numbers (Applications Submitted and Applications Complete)
   * from the school_name_lookup tab.
   *
   * @return {Array<Array<*>>} A 2-D array with one row per school and 2 columns:
   *   [submitted, complete]. Values can be numbers or text such as "<5" or "#N/A".
   */
  newDataValues (){
    let v = nsSettings.ranges.newData   // shorthand so the getRange call below is readable
    return this.dataTab_.getRange(
      v.rows.start,v.cols.start,v.rows.numRows(),v.cols.numCols()
    ).getValues()
  }
}
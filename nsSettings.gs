/**
 * @fileoverview Central configuration ("settings namespace") for the FAFSA Helpers project.
 *
 * Every sheet name, row number and column number used by the other script files lives here,
 * so that when the spreadsheet layout changes you only have to edit this one file.
 *
 * IMPORTANT: the row counts used by different parts of the code MUST agree with each other.
 * For the current layout all of these describe the same 16 schools:
 *   - Report tab ............ rows 6-21   (tabsInfo.main2, ranges.schoolInfo.rows)
 *   - school_name_lookup .... rows 2-17   (tabsInfo.newInfo, ranges.newData.rows)
 *   - Report "updated.data" . F6:G21      (16 rows x 2 columns)
 * If you add or remove a school, update ALL of them.
 */

/**
 * A simple 1-based row range with a helper to count its rows.
 * @typedef {Object} RowSpan
 * @property {number} firstRow - First row of the range (1-based, inclusive).
 * @property {number} lastRow - Last row of the range (1-based, inclusive).
 * @property {function(): number} numRows - Returns how many rows the range contains.
 */

/**
 * Start/end positions (1-based, inclusive) for either rows or columns.
 * @typedef {Object} Span
 * @property {number} start - First row/column of the range.
 * @property {number} end - Last row/column of the range.
 * @property {function(): number} [numRows] - (rows only) Number of rows in the span.
 * @property {function(): number} [numCols] - (cols only) Number of columns in the span.
 */

/**
 * Settings namespace. Created with an IIFE (immediately invoked function expression)
 * so that it is built once, when the script loads, and exposes one constant object.
 *
 * @namespace nsSettings
 * @property {function(): string} sheetID - Returns the ID of the spreadsheet the script is running in.
 * @property {Object} tabsInfo - Tab names and row boundaries for each tab the script reads.
 * @property {RowSpan & {name: string}} tabsInfo.newInfo - The "school_name_lookup" tab, which holds the
 *   newly downloaded FAFSA numbers already matched to our school names.
 * @property {RowSpan & {name: string, compCol: number}} tabsInfo.main2 - The "Report" tab that people read.
 *   compCol is the column number of the newest "COM" (completed) column (7 = column G).
 * @property {Object} ranges - Rectangular areas (by row/column numbers) used with Range methods.
 * @property {{cols: Span, rows: Span}} ranges.schoolInfo - Report tab columns A-D, rows 6-21
 *   (school name, goal, 26-27 count, percent).
 * @property {{cols: Span, rows: Span}} ranges.newData - school_name_lookup columns D-E, rows 2-17
 *   (Applications Submitted, Applications Complete).
 * @property {{data: string, date: string}} ranges.updated - A1-notation locations on the Report tab
 *   where the new SUB/COM numbers (F6:G21) and the date stamp (F4) are written.
 */
const nsSettings = (() => {
  return {
    /**
     * Gets the ID of the spreadsheet that is currently open.
     * Using the active spreadsheet means the script works in any copy of the sheet
     * without anyone having to paste in an ID.
     * @return {string} The spreadsheet ID.
     */
    sheetID:function(){
      return SpreadsheetApp.getActiveSpreadsheet().getId()
      },

    // ---- Tab-level information -------------------------------------------------
    tabsInfo: {
      // The tab where the freshly downloaded data has been matched to our school names.
      newInfo: {
        name: "school_name_lookup",
        firstRow: 2,   // row 1 is the header row
        lastRow: 17,   // last school (Youngstown Rayen)
        /** @return {number} Number of rows from firstRow to lastRow, inclusive. */
        numRows:function(){
          return this.lastRow-this.firstRow +1 /** math!! (+1 because both ends are included) */
        },
      },
      // The "Report" tab that is shared with the schools.
      main2: {
        name: "Report",
        firstRow: 6,   // first school row
        lastRow: 21,   // last school row (row 22 holds the "Completion Total =" labels)
        /** @return {number} Number of rows from firstRow to lastRow, inclusive. */
        numRows:function(){
          return this.lastRow-this.firstRow +1 /** math!! (+1 because both ends are included) */
        },
        compCol: 7,    // column G: the newest "COM" (completed applications) column
      },
    },

    // ---- Rectangular ranges, expressed as row/column numbers -------------------
    ranges:{
      // Report tab, columns A-D: School / Goal / 26-27 / %
      schoolInfo:{
        cols:{
          start:1,   // column A
          end:4,     // column D (the % column the script writes into)
          /** @return {number} How many columns are in the span. */
          numCols:function(){
            return nsSettings.ranges.schoolInfo.cols.end-nsSettings.ranges.schoolInfo.cols.start + 1
          }
        },
        rows:{
          start:6,
          end:21,
          /** @return {number} How many rows are in the span. */
          numRows:function(){
            return nsSettings.ranges.schoolInfo.rows.end-nsSettings.ranges.schoolInfo.rows.start + 1
          }
        }
      },
      // school_name_lookup tab, columns D-E: Applications Submitted / Applications Complete
      newData:{
        cols:{
          start:4,   // column D
          end:5,     // column E
          /** @return {number} How many columns are in the span. */
          numCols:function(){
            return nsSettings.ranges.newData.cols.end-nsSettings.ranges.newData.cols.start + 1
          }
        },
        rows:{
          start:2,
          end:17,    // must give the same row COUNT as ranges.updated.data (16 rows)
          /** @return {number} How many rows are in the span. */
          numRows:function(){
            return nsSettings.ranges.newData.rows.end-nsSettings.ranges.newData.rows.start + 1
          }
        }
      },
      // Where the new numbers land on the Report tab after format() inserts two new columns.
      updated:{
        data:"F6:G21",   // the new SUB and COM numbers (16 rows x 2 columns)
        date:"F4"        // the "as of" date for the new columns
      }
    }
  }
}) ()
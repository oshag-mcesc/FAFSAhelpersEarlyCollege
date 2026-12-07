/**
 * @fileoverview Builds the custom "FAFSA Helpers" menu and contains the one-click
 * weekly update routine (doItAll).
 */

/**
 * Runs automatically every time the spreadsheet is opened (a "simple trigger").
 * Adds a "FAFSA Helpers" menu to the spreadsheet's menu bar with two items:
 *  - "Run It!"          -> runs doItAll (the complete weekly update)
 *  - "Update Percents"  -> runs updatePercents2 (only recalculates the % column)
 *
 * @return {void}
 */
function onOpen() {
  let ui = SpreadsheetApp.getUi();

  ui.createMenu('FAFSA Helpers')
    .addItem('Run It!', 'doItAll')                    // second argument = name of the function to run
    .addItem('Update Percents', 'updatePercents2')
    .addToUi();
}

/**
 * The full weekly update, run from the "Run It!" menu item.
 *
 * Steps:
 *  1. format()      - inserts two new columns (SUB / COM) on the Report tab and copies the formatting.
 *  2. Read the newly downloaded numbers from the school_name_lookup tab.
 *  3. Write those numbers into the two new columns (F6:G21) and stamp today's date in F4.
 *  4. updatePercents2() - recalculate the % column from the newest COM column.
 *
 * The number of rows read in step 2 must equal the number of rows written in step 3
 * (16 schools); otherwise Sheets throws "number of rows in the data does not match".
 * See nsSettings.gs.
 *
 * @return {void}
 */
let doItAll = () => {
  //add the 2 columns
  format()
  //get the new data
  // Open the lookup tab and read its Submitted/Complete columns (a 2-D array, one row per school).
  let newStuff = new mySheet(nsSettings.sheetID(), nsSettings.tabsInfo.newInfo.name)
  let d = newStuff.newDataValues()
  //get the main tab
  let theSheet = new mySheet(nsSettings.sheetID(), nsSettings.tabsInfo.main2.name)
  let tab = theSheet.dataTab
  //set the values and add the date
  // Paste the new numbers into the new columns (F6:G21) ...
  tab.getRange(nsSettings.ranges.updated.data).setValues(d)
  // ... and put today's date (as text, e.g. "12/6/2026") above them.
  tab.getRange(nsSettings.ranges.updated.date).setValue((new Date()).toLocaleDateString())
  //update the percents
  updatePercents2()
}
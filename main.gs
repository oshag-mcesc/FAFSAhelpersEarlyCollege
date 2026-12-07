/**
 * @fileoverview Core logic for the FAFSA Helpers: percent-of-goal calculation and a
 * (currently unused) copy-to-history routine.
 *
 * Structure: the logic lives inside the `main1` module (an IIFE that returns an `app`
 * object). Small top-level wrapper functions at the bottom of the file
 * (updatePercents2, copyNewInfo) make those functions callable from menus and triggers,
 * because Apps Script menus can only call top-level functions by name.
 */

/**
 * Module holding the main application functions.
 *
 * @namespace main1
 * @property {Object} app - The collection of public functions.
 * @property {function(): void} app.updatePercents - Recalculates the % column on the Report tab.
 * @property {function(): boolean} app.copyData - Copies a block of data to a history tab (legacy, see note).
 */
const main1 = (() => {
  const app = {}

  /**
   * Calculates each school's percent of its goal and writes it to the % column.
   *
   * Steps:
   *  1. Read the newest "COM" (completed applications) column from the Report tab.
   *  2. Read the school info block (so we can get each school's "26-27" count from column C).
   *  3. For every school, compute completed / 26-27 count, formatted like "58.33%".
   *     If either number is unusable (text like "<5" or "#N/A", or a count of 0 / blank)
   *     an empty string is written instead of NaN% or Infinity%.
   *  4. Write the whole column back in one operation.
   *
   * @return {void}
   * @throws {Error} If the school list and the completed column have different row counts
   *   (see the note at the top of nsSettings.gs), or if the Report tab cannot be found.
   */
  app.updatePercents = () => {
    let theSheet
    let comp = []

    // Open the Report tab through the helper class.
    theSheet = new mySheet(nsSettings.sheetID(), nsSettings.tabsInfo.main2.name)
    const mainTab = theSheet.dataTab
    let t = nsSettings.tabsInfo.main2

    // Read the newest COM column: starts at the first school row, in column compCol,
    // numRows() tall and 1 column wide. Result looks like [[68],[7],[64],...].
    comp = mainTab.getRange(t.firstRow, t.compCol, t.numRows(), 1).getValues()

    // Read columns A-D for every school. Index [2] of each row is column C ("26-27" count).
    let schoolData = theSheet.schoolInfo()

    // Build the new % values. `comp` and `schoolData` are in the same school order,
    // so the row index `i` lines up between them.
    let ans = comp.map((row1, i) => {
      let idx = i
      // row1 is a one-item array like [68]; map over it so the result keeps the
      // [[value],[value]] shape that setValues needs.
      return row1.map((row) => {
        const goal = Number(schoolData[idx][2])   // the school's 26-27 count (the divisor)
        const val = Number(row)                   // the completed count (text like "<5" becomes NaN)
        if (!goal || isNaN(val)) return ''   // blank instead of NaN%/Infinity%
        // e.g. 7 / 12 = 0.5833 -> 58.33 -> "58.33%"
        return `${((val / goal) * 100).toFixed(2)}%`
      })

    })

    // Write the finished column back to the sheet.
    let tmp = theSheet.updatePercents(ans)
  }

  /**
   * LEGACY / NOT CURRENTLY CONFIGURED.
   * Copies a block of data from a tab (nsSettings.tabsInfo.main3), prefixes each row with a date,
   * and appends it to a history tab (nsSettings.tabsInfo.main3_1).
   *
   * NOTE: nsSettings.tabsInfo.main3 and main3_1 do not exist in nsSettings.gs right now,
   * so calling this function will throw an error. It is kept for reference; add those
   * settings before using it.
   *
   * @return {boolean} true when the copy finishes.
   */
  app.copyData = () => {
    let main3 = nsSettings.tabsInfo.main3
    let theTab = new mySheet(nsSettings.sheetID(), main3.name).dataTab
    // The single cell that holds the "as of" date for this data.
    let theDate = theTab.getRange(main3.theDate.row, main3.theDate.col, 1, 1).getValue()
    // The block of data to copy.
    let theInfo = theTab.getRange(main3.firstRow, 1, main3.numRows(), main3.numCols).getValues()

    // Put the date at the front of every row so each history row is date-stamped.
    theInfo.forEach(row => {
      row.unshift(theDate)
    })

    // Open the history tab and paste the rows just below the last used row.
    let main3_1 = nsSettings.tabsInfo.main3_1
    let theSheet = new mySheet(nsSettings.sheetID(), main3_1.name)
    let destTab = theSheet.dataTab

    // NOTE: the column count is hard-coded to 4 (the date + 3 original columns).
    destTab.getRange(theSheet.lastRow + 1, 1, theInfo.length, 4).setValues(theInfo)

    return true
  }
  return {
    app
  }
})()

/**
 * Convenience alias so the module can also be reached as `main`.
 * @type {typeof main1}
 */
var main = main1


/**
 * Top-level wrapper for the menu item "Update Percents" (and for doItAll in menu.gs).
 * Menus and triggers can only call top-level functions, not functions inside main1.
 *
 * @return {void}
 */
const updatePercents2 = () => {
  let rslt = main1.app.updatePercents()
}

/**
 * Top-level wrapper for the legacy copy routine. See the note on main1.app.copyData:
 * it needs nsSettings.tabsInfo.main3 / main3_1 to exist before it will work.
 *
 * @return {void}
 */
const copyNewInfo = () => {
  let rslt = main1.app.copyData()
}
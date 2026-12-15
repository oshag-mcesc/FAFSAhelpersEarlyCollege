/**
 * @fileoverview Reads the school_name_lookup tab.
 */

/**
 * Wraps the "school_name_lookup" tab, which holds every school and its newest FAFSA numbers.
 * This tab is the one source of truth for WHICH schools exist.
 */
class LookupTab {
  /**
   * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet - The spreadsheet to read from.
   * @throws {Error} If the tab doesn't exist.
   */
  constructor(spreadsheet) {
    /** @private {GoogleAppsScript.Spreadsheet.Sheet} */
    this.sheet_ = spreadsheet.getSheetByName(CONFIG.lookup.tabName);
    if (!this.sheet_) {
      throw new Error(`I could not find a tab named "${CONFIG.lookup.tabName}".`);
    }
  }

  /**
   * Reads every school on the tab. A row counts as a school when its name cell is not blank,
   * so the list can grow or shrink without any settings being changed
   * (a "Total" row has no name in this column, so it is skipped automatically).
   *
   * @return {LookupSchool[]} One object per school: {name, submitted, completed}.
   */
  readSchools() {
    const c = CONFIG.lookup.cols;
    const firstRow = CONFIG.lookup.firstRow;
    const lastRow = this.sheet_.getLastRow();
    if (lastRow < firstRow) return [];

    // Read one rectangle that spans the three columns, then pick values out by position.
    const firstCol = Math.min(c.name, c.submitted, c.completed);
    const width = Math.max(c.name, c.submitted, c.completed) - firstCol + 1;
    const rows = this.sheet_.getRange(firstRow, firstCol, lastRow - firstRow + 1, width).getValues();

    return rows
      .map(row => ({
        name: row[c.name - firstCol],
        submitted: row[c.submitted - firstCol],
        completed: row[c.completed - firstCol]
      }))
      .filter(school => normalizeName(school.name) !== '');   // keep only rows that have a name
  }
}
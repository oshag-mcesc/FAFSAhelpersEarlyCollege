/**
 * @fileoverview Reads and writes the Report tab (the tab your end users read).
 */

/**
 * Wraps the "Report" tab. Every row number comes from {@link findReportLayout}, which reads
 * the labels on the sheet, so nothing here depends on how many schools there are.
 */
class ReportTab {
  /**
   * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet - The spreadsheet to work in.
   * @throws {Error} If the tab doesn't exist.
   */
  constructor(spreadsheet) {
    /** @private {GoogleAppsScript.Spreadsheet.Sheet} */
    this.sheet_ = spreadsheet.getSheetByName(CONFIG.report.tabName);
    if (!this.sheet_) {
      throw new Error(`I could not find a tab named "${CONFIG.report.tabName}".`);
    }
    /** @private {?ReportLayout} Remembered after the first look so we only scan the sheet once. */
    this.layout_ = null;
  }

  /**
   * Finds (and remembers) where the school list, headings and totals are.
   *
   * @return {ReportLayout}
   * @throws {Error} If the heading or total labels can't be found (message is user-friendly).
   */
  getLayout() {
    if (!this.layout_) {
      const lastRow = this.sheet_.getLastRow();
      const colA = this.sheet_.getRange(1, CONFIG.report.cols.name, lastRow, 1).getValues().map(r => r[0]);
      this.layout_ = findReportLayout(colA, CONFIG.report.headerLabel, CONFIG.report.totalLabel);
    }
    return this.layout_;
  }

  /**
   * Reads one column of the school rows and returns it as a simple list.
   *
   * @private
   * @param {number} col - 1-based column number.
   * @return {Array<*>} One value per school row, top to bottom.
   */
  readColumn_(col) {
    const L = this.getLayout();
    return this.sheet_.getRange(L.firstSchoolRow, col, L.schoolCount, 1).getValues().map(r => r[0]);
  }

  /**
   * @return {Array<*>} The school names from column A, top to bottom.
   */
  getSchoolNames() {
    return this.readColumn_(CONFIG.report.cols.name);
  }

  /**
   * @return {Array<*>} The "26-27" numbers (the divisor for the percent), top to bottom.
   */
  getCounts() {
    return this.readColumn_(CONFIG.report.cols.count);
  }

  /**
   * @return {Array<*>} The newest "COM" (completed applications) column, top to bottom.
   */
  getCompleted() {
    return this.readColumn_(CONFIG.report.cols.newCom);
  }

  /**
   * Prepares the sheet for a new week (this replaces the old recorded macro "format").
   *
   *  1. Inserts two blank cells columns at F:G, pushing the older weeks to the right.
   *  2. Copies ONLY the formatting from last week's columns so the new ones look the same.
   *  3. Adds the "SUB" and "COM" headings.
   *  4. Copies last week's total formula into the new column (Sheets shifts its references).
   *  5. Adds the "Completion Total =" label.
   *
   * The affected rows run from the date row down to the "Current Average Percent" row,
   * and are looked up from the layout, so a longer or shorter school list just works.
   *
   * @return {void}
   */
  addWeekColumns() {
    const L = this.getLayout();
    const c = CONFIG.report.cols;
    const numRows = L.averageRow - L.dateRow + 1;

    // The new two-column block (F:G) and the block that is about to be pushed to the right (H:I).
    const newBlock = this.sheet_.getRange(L.dateRow, c.newSub, numRows, 2);
    newBlock.insertCells(SpreadsheetApp.Dimension.COLUMNS);          // shifts old columns right
    const lastWeekBlock = this.sheet_.getRange(L.dateRow, c.newSub + 2, numRows, 2);

    // false = don't transpose. PASTE_FORMAT copies looks only, not values.
    lastWeekBlock.copyTo(newBlock, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);

    this.sheet_.getRange(L.headerRow, c.newSub, 1, 2).setValues([CONFIG.report.weekHeadings]);

    // Copy last week's total formula (first column of the old block) into the new first column.
    this.sheet_.getRange(L.averageRow, c.newSub + 2)
      .copyTo(this.sheet_.getRange(L.averageRow, c.newSub), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);

    this.sheet_.getRange(L.totalGoalRow, c.newSub).setValue(CONFIG.report.completionTotalLabel);
  }

  /**
   * Writes the new SUB/COM numbers into the two new columns, and stamps the date.
   *
   * @param {Array<Array<*>>} values - One [submitted, completed] pair per school row, in
   *   Report order. Must have exactly one pair per school (matchSchools guarantees this).
   * @param {Date} date - The "as of" date placed above the new columns.
   * @return {void}
   */
  writeNewData(values, date) {
    const L = this.getLayout();
    this.sheet_.getRange(L.firstSchoolRow, CONFIG.report.cols.newSub, L.schoolCount, 2).setValues(values);
    this.sheet_.getRange(L.dateRow, CONFIG.report.cols.newSub).setValue(date.toLocaleDateString());
  }

  /**
   * Writes the percent column (column D).
   *
   * @param {string[]} percents - One text value per school row, top to bottom
   *   (for example "58.33%", or '' for a blank cell).
   * @return {void}
   */
  writePercents(percents) {
    const L = this.getLayout();
    // setValues needs a 2-D array, so each percent becomes a one-item row: [["58.33%"], [""], ...]
    const grid = percents.map(p => [p]);
    this.sheet_.getRange(L.firstSchoolRow, CONFIG.report.cols.percent, L.schoolCount, 1).setValues(grid);
  }

  /**
   * Checks that the "Total Goal" and "Current Average Percent" formulas cover every school row.
   * Nothing is changed; it only reports problems.
   *
   * @return {string[]} Warning messages (empty if everything looks right).
   */
  checkTotalFormulas() {
    const L = this.getLayout();
    const c = CONFIG.report.cols;
    const warnings = [];
    const checks = [
      { label: 'Total Goal', row: L.totalGoalRow, col: c.count },
      { label: 'Current Average Percent', row: L.averageRow, col: c.percent }
    ];
    checks.forEach(check => {
      const cell = this.sheet_.getRange(check.row, check.col);
      const ok = formulaCoversRows(cell.getFormula(), L.firstSchoolRow, L.lastSchoolRow);
      if (ok === false) {
        warnings.push(`The "${check.label}" formula in ${cell.getA1Notation()} does not cover rows ` +
          `${L.firstSchoolRow} to ${L.lastSchoolRow}, so a school may be left out of the total. Please check it.`);
      }
    });
    return warnings;
  }
}
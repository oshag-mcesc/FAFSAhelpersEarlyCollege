/**
 * @fileoverview The main workflows. These are the functions the menu calls.
 *
 * Pattern used here:
 *   menu item  ->  public entry point  ->  runSafely_()  ->  private worker function
 * runSafely_ is the one place that catches errors and shows messages, so the workers stay
 * focused on the actual job.
 */

/**
 * Menu: "Run It!". Does the complete weekly update:
 *  1. adds the two new columns,
 *  2. fills them with the newest numbers (matched to schools BY NAME),
 *  3. recalculates the percent column.
 *
 * @return {void}
 */
function runWeeklyUpdate() {
  runSafely_(weeklyUpdate_, 'The weekly update is finished.');
}

/**
 * Menu: "Update Percents". Recalculates only the percent column from the newest COM column.
 *
 * @return {void}
 */
function updatePercentsOnly() {
  runSafely_(percentsOnly_, 'The percents are updated.');
}

/**
 * Runs a worker function and tells the user what happened.
 *  - If the worker throws an error, the message is shown in a dialog.
 *  - If the worker returns warnings, they are shown in a dialog.
 *  - Otherwise a small "toast" message appears in the corner.
 *
 * @private
 * @param {function(): string[]} worker - A function that does the job and returns a list of warnings.
 * @param {string} successMessage - Text shown when everything went well.
 * @return {void}
 */
function runSafely_(worker, successMessage) {
  const ui = SpreadsheetApp.getUi();
  try {
    const warnings = worker();
    if (warnings.length > 0) {
      ui.alert('Finished, but please check this',
        warnings.map(w => '• ' + w).join('\n\n'), ui.ButtonSet.OK);
    } else {
      SpreadsheetApp.getActiveSpreadsheet().toast(successMessage, 'FAFSA Helpers', 5);
    }
  } catch (err) {
    Logger.log(err.stack || err);            // full details for the Apps Script execution log
    ui.alert('Something went wrong', err.message, ui.ButtonSet.OK);
  }
}

/**
 * The weekly update itself.
 *
 * Everything that could fail is checked BEFORE the sheet is changed, so a problem with the
 * layout or the names stops the run without leaving half-added columns behind.
 *
 * @private
 * @return {string[]} Warnings to show the user (empty when all is well).
 * @throws {Error} If the Report layout is broken or no school names match.
 */
function weeklyUpdate_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const report = new ReportTab(ss);
  const lookup = new LookupTab(ss);
  const warnings = [];

  // ---- Step 1: read and check (nothing is changed yet) ----
  report.getLayout();                                        // throws a friendly error if labels are missing
  const { map, duplicates } = buildLookupMap(lookup.readSchools());
  const match = matchSchools(report.getSchoolNames(), map);

  if (match.matchedCount === 0) {
    throw new Error('None of the school names on the Report tab match the names on the ' +
      `"${CONFIG.lookup.tabName}" tab, so nothing was changed. Please check the spelling of the names.`);
  }

  // ---- Step 2: change the sheet ----
  report.addWeekColumns();
  report.writeNewData(match.values, new Date());
  writePercents_(report);

  // ---- Step 3: collect anything the user should know about ----
  if (match.notInLookup.length) {
    warnings.push('These Report schools were not found on the lookup tab, so their new numbers are blank: ' +
      match.notInLookup.join('; ') + '.');
  }
  if (match.notOnReport.length) {
    warnings.push('These schools are on the lookup tab but not on the Report tab, so they were skipped: ' +
      match.notOnReport.join('; ') + '.');
  }
  if (duplicates.length) {
    warnings.push('These names appear more than once on the lookup tab (only the first was used): ' +
      duplicates.join('; ') + '.');
  }
  return warnings.concat(report.checkTotalFormulas());
}

/**
 * Updates only the percent column.
 *
 * @private
 * @return {string[]} Warnings to show the user.
 */
function percentsOnly_() {
  const report = new ReportTab(SpreadsheetApp.getActiveSpreadsheet());
  writePercents_(report);
  return report.checkTotalFormulas();
}

/**
 * Calculates the percent for every school (newest COM column divided by the "26-27" number)
 * and writes the results to the percent column.
 *
 * @private
 * @param {ReportTab} report - The Report tab wrapper to read from and write to.
 * @return {void}
 */
function writePercents_(report) {
  const completed = report.getCompleted();
  const counts = report.getCounts();
  // Both lists are in the same school order, so index i lines up between them.
  const percents = completed.map((done, i) => formatPercent(done, counts[i]));
  report.writePercents(percents);
}
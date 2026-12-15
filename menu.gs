/**
 * @fileoverview The custom menu and the help window.
 */

/**
 * Runs automatically whenever the spreadsheet is opened (a "simple trigger").
 * Builds the "FAFSA Helpers" menu. The first two items are unchanged from the original
 * version, so end users see the same menu they are used to.
 *
 * @return {void}
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('FAFSA Helpers')
    .addItem('Run It!', 'runWeeklyUpdate')            // 2nd value = name of the function to run
    .addItem('Update Percents', 'updatePercentsOnly')
    .addSeparator()
    .addItem('Help / User Guide', 'showHelp')
    .addToUi();
}

/**
 * Opens the user guide (help.html) in a window that stays open while people work in the sheet,
 * so they can follow the steps for adding or removing a school.
 *
 * @return {void}
 */
function showHelp() {
  const page = HtmlService.createHtmlOutputFromFile('help')
    .setWidth(850)
    .setHeight(720);
  SpreadsheetApp.getUi().showModelessDialog(page, 'FAFSA Helpers - User Guide');
}
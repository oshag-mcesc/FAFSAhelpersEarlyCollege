/**
 * @fileoverview Project settings for the FAFSA Helpers.
 *
 * WHAT CHANGED IN THE REFACTOR
 * The old nsSettings.gs stored row numbers (6 to 21, 2 to 17) and little functions that
 * counted rows. Every time a school was added or removed, several numbers had to be
 * edited and they had to agree with each other.
 *
 * This file now stores only things that rarely change: tab names, column numbers and the
 * label text the code looks for. The school rows are no longer listed here at all.
 * The code FINDS them every time it runs (see findReportLayout in utils.gs).
 */

/**
 * Settings for the "Report" tab (the tab your end users read).
 *
 * @typedef {Object} ReportSettings
 * @property {string} tabName - Exact name of the tab.
 * @property {string} headerLabel - Text in column A of the heading row (the row above the first school).
 *   The code uses it to find where the school list starts.
 * @property {string} totalLabel - Beginning of the text in column A of the row just BELOW the last
 *   school (for example "Total Goal ="). The code uses it to find where the school list ends.
 * @property {Object<string, number>} cols - 1-based column numbers (A = 1, B = 2, ...).
 * @property {number} cols.name - School name (column A).
 * @property {number} cols.count - The "26-27" number the percent is measured against (column C).
 * @property {number} cols.percent - The "%" column the script writes into (column D).
 * @property {number} cols.newSub - Where the newest week's "SUB" column goes (column F).
 * @property {number} cols.newCom - Where the newest week's "COM" column goes (column G).
 * @property {string[]} weekHeadings - The two headings placed above each new week.
 * @property {string} completionTotalLabel - Label placed above each week's total.
 */

/**
 * Settings for the "school_name_lookup" tab (the matched list of schools and their new numbers).
 *
 * @typedef {Object} LookupSettings
 * @property {string} tabName - Exact name of the tab.
 * @property {number} firstRow - First row that can hold a school (row 1 is headings).
 * @property {Object<string, number>} cols - 1-based column numbers.
 * @property {number} cols.name - The school's display name. Must match the Report tab's column A.
 * @property {number} cols.submitted - Applications Submitted (column D).
 * @property {number} cols.completed - Applications Complete (column E).
 */

/**
 * All settings in one object. Use as CONFIG.report.tabName, CONFIG.lookup.cols.name, etc.
 * `const` means the name CONFIG can't be re-assigned, so no other file can replace it by accident.
 *
 * @type {{report: ReportSettings, lookup: LookupSettings}}
 */
const CONFIG = {
  report: {
    tabName: 'Report',
    headerLabel: 'SCHOOL',
    totalLabel: 'Total Goal',
    cols: {
      name: 1,      // A
      count: 3,     // C
      percent: 4,   // D
      newSub: 6,    // F
      newCom: 7     // G
    },
    weekHeadings: ['SUB', 'COM'],
    completionTotalLabel: 'Completion Total ='
  },

  lookup: {
    tabName: 'school_name_lookup',
    firstRow: 2,
    cols: {
      name: 3,        // C
      submitted: 4,   // D
      completed: 5    // E
    }
  }
};
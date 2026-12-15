/**
 * @fileoverview "Pure" helper functions: they only take values in and give values back.
 *
 * None of these functions touch a spreadsheet. That is on purpose:
 *  - they are easy to understand (input -> output),
 *  - they can be tested outside of Google Sheets,
 *  - the rest of the project (the *Tab classes) handles reading and writing the sheet.
 *
 * Note: Google Apps Script treats a function whose name ends in an underscore as private
 * (it can't be called from a menu). The functions in this file are not private, but the
 * entry points in main.gs follow that convention.
 */

/**
 * Turns a school name into a form that can be compared safely.
 * Lower-cases it, trims the ends and squashes repeated spaces, so that
 * "Akron  Early College High School " and "AKRON EARLY COLLEGE HIGH SCHOOL" match.
 *
 * @param {*} value - A cell value (usually text; blanks and numbers are tolerated).
 * @return {string} The normalized text. Blank cells give an empty string.
 */
function normalizeName(value) {
  if (value === null || value === undefined) return '';
  return String(value).replace(/\s+/g, ' ').trim().toLowerCase();
}

/**
 * Describes where everything is on the Report tab. Created by {@link findReportLayout}.
 *
 * @typedef {Object} ReportLayout
 * @property {number} dateRow - Row holding each week's date (one above the heading row).
 * @property {number} headerRow - Row with the SCHOOL / GOAL / 26-27 / % headings.
 * @property {number} firstSchoolRow - First school row.
 * @property {number} lastSchoolRow - Last school row.
 * @property {number} totalGoalRow - Row below the last school ("Total Goal =").
 * @property {number} averageRow - Row below that ("Current Average Percent =").
 * @property {number} schoolCount - How many rows the school list has.
 */

/**
 * Works out where the school list starts and ends by reading the labels in column A.
 *
 *  - The list STARTS on the row after the one whose column A says the header text ("SCHOOL").
 *  - The list ENDS on the row before the first row whose column A starts with the total
 *    label ("Total Goal").
 *
 * Because it looks for those labels, rows can be inserted or deleted in the school list and
 * nothing in the code needs to change.
 *
 * @param {Array<*>} colA - Every value in column A, from row 1 down (index 0 = row 1).
 * @param {string} headerLabel - Text that marks the heading row (e.g. "SCHOOL").
 * @param {string} totalLabel - Beginning of the text that marks the row after the list.
 * @return {ReportLayout} The row numbers (1-based, as Sheets uses them).
 * @throws {Error} With a plain-English message if a label can't be found or the list is empty.
 */
function findReportLayout(colA, headerLabel, totalLabel) {
  const wantHeader = normalizeName(headerLabel);
  const wantTotal = normalizeName(totalLabel);

  // findIndex returns the position of the first match, or -1 when nothing matches.
  const headerIdx = colA.findIndex(v => normalizeName(v) === wantHeader);
  if (headerIdx === -1) {
    throw new Error(`I could not find the heading "${headerLabel}" in column A of the Report tab. ` +
      'That cell tells the script where the school list starts, so please don\'t rename or delete it.');
  }

  // Only look BELOW the heading row for the total label.
  const totalIdx = colA.findIndex((v, i) => i > headerIdx && normalizeName(v).startsWith(wantTotal));
  if (totalIdx === -1) {
    throw new Error(`I could not find a row starting with "${totalLabel}" in column A below the school list. ` +
      'That row tells the script where the list ends, so please don\'t rename or delete it.');
  }

  const headerRow = headerIdx + 1;          // +1 because arrays start at 0 but rows start at 1
  const totalGoalRow = totalIdx + 1;
  const schoolCount = totalGoalRow - headerRow - 1;
  if (schoolCount < 1) {
    throw new Error('The Report tab has no school rows between the heading and the "' + totalLabel + '" row.');
  }

  return {
    dateRow: headerRow - 1,
    headerRow: headerRow,
    firstSchoolRow: headerRow + 1,
    lastSchoolRow: totalGoalRow - 1,
    totalGoalRow: totalGoalRow,
    averageRow: totalGoalRow + 1,
    schoolCount: schoolCount
  };
}

/**
 * One school's row from the school_name_lookup tab.
 *
 * @typedef {Object} LookupSchool
 * @property {string} name - Display name (must match the Report tab).
 * @property {*} submitted - Applications Submitted (a number, or text like "<5" or "#N/A").
 * @property {*} completed - Applications Complete (a number, or text like "<5" or "#N/A").
 */

/**
 * Builds a dictionary so a school can be found by name instantly.
 *
 * @param {LookupSchool[]} schools - Rows read from the lookup tab.
 * @return {{map: Map<string, LookupSchool>, duplicates: string[]}}
 *   `map` is keyed by the normalized name. `duplicates` lists names that appear more than once
 *   (the first one wins, so the person should clean up the extra row).
 */
function buildLookupMap(schools) {
  const map = new Map();
  const duplicates = [];
  schools.forEach(school => {
    const key = normalizeName(school.name);
    if (!key) return;                         // ignore rows with no name
    if (map.has(key)) {
      duplicates.push(school.name);
    } else {
      map.set(key, school);
    }
  });
  return { map: map, duplicates: duplicates };
}

/**
 * The result of matching the Report tab's schools against the lookup tab.
 *
 * @typedef {Object} MatchResult
 * @property {Array<Array<*>>} values - One [submitted, completed] pair per Report school row,
 *   in the same order as the Report tab. Schools with no match get ['', ''].
 * @property {string[]} notInLookup - Report schools that were NOT found on the lookup tab.
 * @property {string[]} notOnReport - Lookup schools that are NOT on the Report tab.
 * @property {number} matchedCount - How many Report rows found their match.
 */

/**
 * Matches each school on the Report tab to its numbers on the lookup tab BY NAME.
 * Matching by name (instead of by row position) is what makes adding, removing and
 * re-ordering schools safe.
 *
 * @param {Array<*>} reportNames - School names from the Report tab, top to bottom.
 * @param {Map<string, LookupSchool>} lookupMap - From {@link buildLookupMap}.
 * @return {MatchResult}
 */
function matchSchools(reportNames, lookupMap) {
  const values = [];
  const notInLookup = [];
  const used = new Set();                     // keys of lookup schools we matched
  let matchedCount = 0;

  reportNames.forEach(name => {
    const key = normalizeName(name);
    if (!key) {                               // a blank row inside the list: nothing to write
      values.push(['', '']);
      return;
    }
    const found = lookupMap.get(key);
    if (found) {
      values.push([found.submitted, found.completed]);
      used.add(key);
      matchedCount++;
    } else {
      values.push(['', '']);
      notInLookup.push(String(name).trim());
    }
  });

  // Anything in the lookup that we never used is probably a school missing from the Report tab.
  const notOnReport = [];
  lookupMap.forEach((school, key) => {
    if (!used.has(key)) notOnReport.push(school.name);
  });

  return { values: values, notInLookup: notInLookup, notOnReport: notOnReport, matchedCount: matchedCount };
}

/**
 * Calculates "completed / count" as text such as "58.33%".
 *
 * Returns an empty string (a blank cell) when a percent can't be calculated:
 *  - the completed value is blank, or text such as "<5" or "#N/A",
 *  - the count is blank or 0 (can't divide by zero).
 *
 * @param {*} completed - Applications completed.
 * @param {*} count - The "26-27" number the percent is measured against.
 * @return {string} Percent text with two decimals, or '' if it can't be calculated.
 */
function formatPercent(completed, count) {
  if (completed === '' || completed === null || completed === undefined) return '';
  const done = Number(completed);             // text like "<5" becomes NaN
  const total = Number(count);
  if (isNaN(done) || !total) return '';       // !total is true for 0, NaN and blank
  return ((done / total) * 100).toFixed(2) + '%';
}

/**
 * Checks whether a total formula covers exactly the school rows.
 * Example: "=SUM(C6:C21)" covers rows 6 to 21.
 *
 * This catches the classic mistake of inserting a school at the very top or very bottom
 * of the list, which does NOT stretch a SUM() range in Google Sheets.
 *
 * @param {string} formula - The cell's formula text (e.g. from Range.getFormula()).
 * @param {number} firstRow - First school row.
 * @param {number} lastRow - Last school row.
 * @return {?boolean} true if a range in the formula is exactly firstRow:lastRow,
 *   false if it has ranges but none match, null if there is no range to check (blank/plain value).
 */
function formulaCoversRows(formula, firstRow, lastRow) {
  if (!formula) return null;
  // Matches things like C6:C21 or $C$6:$C$21 and captures the two row numbers.
  const rangePattern = /\$?[A-Za-z]{1,3}\$?(\d+):\$?[A-Za-z]{1,3}\$?(\d+)/g;
  let found = false;
  let m;
  while ((m = rangePattern.exec(formula)) !== null) {
    found = true;
    if (Number(m[1]) === firstRow && Number(m[2]) === lastRow) return true;
  }
  return found ? false : null;
}
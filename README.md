# FAFSAhelpersEarlyCollege

Google Apps Script project that updates the **Early College FAFSA report** spreadsheet each week.

## What it does
- **Run It!** adds two new columns (SUB / COM) to the `Report` tab, fills them from the `school_name_lookup` tab, and recalculates the % column.
- **Update Percents** recalculates only the % column.
- **Help / User Guide** opens a help page (`help.html`) explaining how to add or remove a school.

## How schools are found (v2)
Nothing in the code lists row numbers any more.
- The script finds the school list on the `Report` tab by reading column A: it starts after the cell that says `SCHOOL` and ends before the row that starts with `Total Goal`.
- Each Report school is matched to the `school_name_lookup` tab **by name** (column C), not by row position.
- Adding or removing a school is done by hand on the sheet; the code adapts.

## Files
| File | Purpose |
|---|---|
| `config.gs` | Tab names, column numbers, label text (`CONFIG`) |
| `utils.gs` | Pure helper functions (name matching, layout detection, percent math) |
| `lookupTab.gs` | `LookupTab` class - reads `school_name_lookup` |
| `reportTab.gs` | `ReportTab` class - reads/writes the `Report` tab |
| `main.gs` | Menu workflows (`runWeeklyUpdate`, `updatePercentsOnly`) |
| `menu.gs` | `onOpen` menu and `showHelp` |
| `help.html` | End-user guide |
| `appsscript.json` | Project manifest |

## History
- Tag `v1-legacy` - the original (pre-refactor) code, fully commented.
- Branch `refactor` - the v2 rewrite.

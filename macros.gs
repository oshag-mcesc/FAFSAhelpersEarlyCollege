/** @OnlyCurrentDoc */

function format() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nsSettings.tabsInfo.main2.name)
  spreadsheet.getRange('F4:G23').activate();
  spreadsheet.getRange('F4:G23').insertCells(SpreadsheetApp.Dimension.COLUMNS);
  spreadsheet.getRange('H4:I23').copyTo(spreadsheet.getActiveRange(), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  spreadsheet.getRange('F5:G5').setValues([["SUB","COM"]])
  spreadsheet.getRange('H23').copyTo(spreadsheet.getRange('F23'), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
  spreadsheet.getRange('F22').setValue("Completion Total =")  
};

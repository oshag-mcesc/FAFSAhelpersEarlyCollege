function onOpen() {
  let ui = SpreadsheetApp.getUi();

  ui.createMenu('FAFSA Helpers')
    .addItem('Run It!', 'doItAll')
    .addItem('Update Percents', 'updatePercents2')
    .addToUi();
}

let doItAll = () => {
  //add the 2 columns
  format()
  //get the new data
  let newStuff = new mySheet(nsSettings.sheetID(), nsSettings.tabsInfo.newInfo.name)
  let d = newStuff.newDataValues()
  //get the main tab
  let theSheet = new mySheet(nsSettings.sheetID(), nsSettings.tabsInfo.main2.name)
  let tab = theSheet.dataTab
  //set the values and add the date
  tab.getRange(nsSettings.ranges.updated.data).setValues(d)
  tab.getRange(nsSettings.ranges.updated.date).setValue((new Date()).toLocaleDateString())
  //update the percents
  updatePercents2()
}
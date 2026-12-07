class mySheet {
  constructor (sheetID,tabName){
    this.sheet_  = SpreadsheetApp.openById(sheetID)
    this.dataTab_= this.sheet_.getSheetByName(tabName)
  }

  get sheet (){
    return this.sheet_
  }
  
  get dataTab (){
    return this.dataTab_
  }

  get lastRow (){
    return this.dataTab_.getLastRow()
  }
/**Methods...... */
  schoolInfo (){
    return this.dataTab_.getRange(
      nsSettings.ranges.schoolInfo.rows.start,
      nsSettings.ranges.schoolInfo.cols.start,
      nsSettings.ranges.schoolInfo.rows.numRows(),
      nsSettings.ranges.schoolInfo.cols.numCols()
    ).getValues()
  }

  updatePercents (arr){
    this.dataTab_.getRange(
      nsSettings.ranges.schoolInfo.rows.start,
      nsSettings.ranges.schoolInfo.cols.end,
      nsSettings.ranges.schoolInfo.rows.numRows(),
      1
    ).setValues(arr)

    return true
  }

  newDataValues (){
    let v = nsSettings.ranges.newData
    return this.dataTab_.getRange(
      v.rows.start,v.cols.start,v.rows.numRows(),v.cols.numCols()
    ).getValues()
  }
}
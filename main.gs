const main1 = (() => {
  const app = {}

  app.updatePercents = () => {
    let theSheet
    let comp = []

    theSheet = new mySheet(nsSettings.sheetID(), nsSettings.tabsInfo.main2.name)
    const mainTab = theSheet.dataTab
    let t = nsSettings.tabsInfo.main2
    comp = mainTab.getRange(t.firstRow, t.compCol, t.numRows(), 1).getValues()

    let schoolData = theSheet.schoolInfo()

    let ans = comp.map((row1, i) => {
      let idx = i
      return row1.map((row) => {
        const goal = Number(schoolData[idx][2])
        const val = Number(row)
        if (!goal || isNaN(val)) return ''   // blank instead of NaN%/Infinity%
        return `${((val / goal) * 100).toFixed(2)}%`
      })

    })
    let tmp = theSheet.updatePercents(ans)
  }

  app.copyData = () => {
    let main3 = nsSettings.tabsInfo.main3
    let theTab = new mySheet(nsSettings.sheetID(), main3.name).dataTab
    let theDate = theTab.getRange(main3.theDate.row, main3.theDate.col, 1, 1).getValue()
    let theInfo = theTab.getRange(main3.firstRow, 1, main3.numRows(), main3.numCols).getValues()

    theInfo.forEach(row => {
      row.unshift(theDate)
    })

    let main3_1 = nsSettings.tabsInfo.main3_1
    let theSheet = new mySheet(nsSettings.sheetID(), main3_1.name)
    let destTab = theSheet.dataTab

    destTab.getRange(theSheet.lastRow + 1, 1, theInfo.length, 4).setValues(theInfo)

    return true
  }
  return {
    app
  }
})()

var main = main1


const updatePercents2 = () => {
  let rslt = main1.app.updatePercents()
}

const copyNewInfo = () => {
  let rslt = main1.app.copyData()
}
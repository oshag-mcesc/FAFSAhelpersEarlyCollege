const nsSettings = (() => {
  return {
    sheetID:function(){
      return SpreadsheetApp.getActiveSpreadsheet().getId()
      },
    tabsInfo: {
      newInfo: {
        name: "school_name_lookup",
        firstRow: 2,
        lastRow: 17,
        numRows:function(){
          return this.lastRow-this.firstRow +1 /** math!! */
        },
      },
      main2: {
        name: "Report",
        firstRow: 6,
        lastRow: 21,
        numRows:function(){
          return this.lastRow-this.firstRow +1 /** math!! */
        },
        compCol: 7,
      },
    },
    ranges:{
      schoolInfo:{
        cols:{
          start:1,
          end:4,
          numCols:function(){
            return nsSettings.ranges.schoolInfo.cols.end-nsSettings.ranges.schoolInfo.cols.start + 1
          }
        },
        rows:{
          start:6,
          end:21,
          numRows:function(){
            return nsSettings.ranges.schoolInfo.rows.end-nsSettings.ranges.schoolInfo.rows.start + 1
          }
        }
      },
      newData:{  
        cols:{
          start:4,
          end:5,
          numCols:function(){
            return nsSettings.ranges.newData.cols.end-nsSettings.ranges.newData.cols.start + 1
          }
        },
        rows:{
          start:2,
          end:16,
          numRows:function(){
            return nsSettings.ranges.newData.rows.end-nsSettings.ranges.newData.rows.start + 1
          }
        }  
      },
      updated:{
        data:"F6:G21",
        date:"F4"
      }
    }
  }
}) ()



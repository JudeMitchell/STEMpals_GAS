/**
 * Inserts or updates key-value pairs from a dictionary into a specific row of a Google Sheet, 
 * automatically creating new columns at the end of the sheet if a key does not already exist in the header row.
 *
 * @param {Object} dataDict - An object containing key-value pairs to insert into the row.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} dataTab - The target sheet where data will be added.
 * @param {number} dataRow - The row number where the values should be written.
 * @param {number} headerRow - The row number containing the column headers used as keys.
 * @param {number} firstColumnNum - The starting column number of the data range.
 * @return {void}
 */
function addDataToRange(dataDict, dataTab, dataRow, headerRow, firstColumnNum) {
  // need to have at least one column with a header to get this running the first time
  // only works for dict keys being in a header row
  // assumes it can add extra columns at the end of the tab
  var indexList = getListFromRange(dataTab.getRange(headerRow, firstColumnNum, 1, dataTab.getMaxColumns() - firstColumnNum + 1), 'row');
  for ( key of Object.keys(dataDict) ){
    if ( ! indexList.includes(key) ) {
      dataTab.insertColumnAfter(dataTab.getMaxColumns());
      dataTab.getRange(headerRow, dataTab.getMaxColumns(), 1, 1).setValue(key);
      indexList.push(key)
    }
    dataTab.getRange(dataRow, firstColumnNum + indexList.indexOf(key), 1, 1).setValue(dataDict[key]);
  }
}

function updateDataPointsInTable(datapoints, sheet, firstDataRow, idClmnNbr, idKeyName, headerRow=1, firstColumnNum=1){
  if ( sheet.getMaxRows() < firstDataRow ){
    var rowIndexList = [];
  } else {
    var rowIndexList = getListFromRange(sheet.getRange(firstDataRow, idClmnNbr, sheet.getMaxRows() - firstDataRow + 1, 1), 'column');
  }
  for ( dp of datapoints ){
    if ( ! rowIndexList.includes(dp[idKeyName]) ){
      sheet.insertRowAfter(sheet.getMaxRows());
      rowIndexList.push(dp[idKeyName]);
    }
    var rowNbr = rowIndexList.indexOf(dp[idKeyName]) + firstDataRow;
    addDataToRange(dp, sheet, rowNbr, headerRow, firstColumnNum);
  }
}
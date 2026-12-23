/**
 * Adjusts the total number of rows and columns in a Google Sheet to match specified requirements,
 * managing active filters and frozen rows temporarily during the resize.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The target Google Sheet tab to resize.
 * @param {number} rowsRequired - The required total number of rows.
 * @param {number} columnsRequired - The required total number of columns.
 * @return {void}
 */
function resetSheetSize(sheet, rowsRequired, columnsRequired){
  // DOES NOT CLEAR DATA
  if ( sheet.getFilter() != null ){  
    sheet.getFilter().remove();
  }

  var frozenRows = sheet.getFrozenRows();
  if ( frozenRows > 0 ){
    sheet.setFrozenRows(0);
  }

  var currentRows = sheet.getMaxRows();
  var rowsDiff = rowsRequired - currentRows;

  if ( rowsDiff > 0 ){
    sheet.insertRowsAfter(currentRows, rowsDiff);
  } else if ( rowsDiff < 0 ){
    sheet.deleteRows(sheet.getMaxRows() + rowsDiff, currentRows - rowsRequired);
  }

  var currentColumns = sheet.getMaxColumns();
  var clmnsDiff = columnsRequired - currentColumns;
  
  if ( clmnsDiff > 0 ){
    sheet.insertColumnsAfter(currentColumns, clmnsDiff);
  } else if ( clmnsDiff < 0 ){
    sheet.deleteColumns(sheet.getMaxColumns() + clmnsDiff + 1, currentColumns - columnsRequired);
  }

  if ( frozenRows > 0 & rowsRequired > frozenRows ){
    sheet.setFrozenRows(frozenRows);
  }

}

/**
 * Resets a Google Sheet's dimensions and replaces data below and to the right of the specified starting coordinates
 * with a new data set, optionally writing new headers.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The target Google Sheet tab.
 * @param {number} firstDataRow - The starting row number for the data set.
 * @param {number} firstDataCol - The starting column number for the data set.
 * @param {Array<Array<any>>} dataSet - A 2D array representing the new data values.
 * @param {Array<any>|null} [headers=null] - Optional header values to write above the data.
 * @return {void}
 */
function resetSheetData(sheet, firstDataRow, firstDataCol, dataSet, headers=null) {
  // clears everything right and below of firstDataRow, firstDataCol, and replaces with dataSet
  // removes or adds rows and columns as required

  if ( dataSet == null ){
    return;
  }

  var frozenRows = sheet.getFrozenRows();

  var dataRowsRequired = dataSet.length;
  var rowsRequired = dataRowsRequired + firstDataRow - 1;

  var currentColumns = sheet.getMaxColumns();
  if ( dataSet.length > 0 ){
    var dataColumnsRequired = dataSet[0].length;
    var columnsRequired = dataColumnsRequired + firstDataCol - 1;
  } else {
    var columnsRequired = currentColumns;
  }

  resetSheetSize(sheet, rowsRequired, columnsRequired);

  if ( headers != null ){
    addListToRow(headers, sheet, firstDataRow - 1, firstDataCol);
  }

  if ( dataRowsRequired > 0 ){
    sheet.getRange(firstDataRow, firstDataCol, sheet.getMaxRows() - firstDataRow + 1, sheet.getMaxColumns() - firstDataCol + 1).clear();
    sheet.getRange(firstDataRow, firstDataCol, dataSet.length, dataSet[0].length).setValues(dataSet);
  }

  if ( frozenRows > 0 & dataRowsRequired > 0 ){
    sheet.setFrozenRows(frozenRows);
  }
}

/**
 * Updates sheet data in place by matching unique record IDs, inserting new rows for missing items,
 * and deleting rows that are no longer present in the updated data set.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The target Google Sheet tab.
 * @param {number} firstDataRow - The row number where data rows begin.
 * @param {number} firstDataClmnNbr - The starting column number for the data.
 * @param {Array<Array<any>>} dataSet - The updated 2D array of data rows.
 * @param {number} idClmnIndex - The zero-based index of the ID column within the data set.
 * @param {Array<Array<string>>|null} expectedHeaders - Optional expected header values for structure validation.
 * @param {Object} alerts - The master alerts tracking dictionary.
 * @return {Object} The updated `alerts` dictionary.
 */
function updateSheetDataInPlace(sheet, firstDataRow, firstDataClmnNbr, dataSet, idClmnIndex, expectedHeaders, alerts){
  if ( sheet.getFilter() != null ){  
    sheet.getFilter().remove();
  }

  var headerRowNum = firstDataRow - 1;

  if ( expectedHeaders != null ){
    var sheetHeaders = sheet.getRange(headerRowNum, firstDataClmnNbr, 1, expectedHeaders[0].length).getValues();

    if ( expectedHeaders[0].join('|') != sheetHeaders[0].join('|') ){
      alerts = addAlert(alerts, 'sheetHeaderMismatch', sheet.getName(), sheet.getParent().getName());
      return alerts;
    }
  }

  var idClmnNbr = idClmnIndex + 1;
  if ( sheet.getMaxRows() > headerRowNum ){
    var sheetIdClmn = getListFromRange(sheet.getRange(firstDataRow, idClmnNbr, sheet.getMaxRows() - firstDataRow + 1, 1), 'column', true);
  } else {
    sheetIdClmn = [];
  }
  var idsToKeep = [];

  // Logger.log('  -> dataSet rows: ' + dataSet.length);

  for ( ds of dataSet ){
    var dsID = ds[idClmnIndex];
    if ( sheetIdClmn.includes(dsID) ){
      var dsRow = sheetIdClmn.indexOf(dsID) + firstDataRow;
    } else {
      sheet.insertRowAfter(sheet.getMaxRows());
      var dsRow = sheet.getMaxRows();
    }
    sheet.getRange(dsRow, firstDataClmnNbr, 1, ds.length).setValues([ds]);
    idsToKeep.push(dsID);
  // Logger.log('   -> ds row: ' + Number(idsToKeep.length - 1));

  }
  
  var sheetRowsToDelete = [];
  for ( sheetRow = firstDataRow; sheetRow <= sheet.getMaxRows(); sheetRow++ ){
    var sheetRowID = sheet.getRange(sheetRow, idClmnNbr, 1, 1).getValue();
    if ( ! idsToKeep.includes(sheetRowID) ){
      sheetRowsToDelete.push(sheetRow);
    }
  }
  deleteListOfRows(sheet, sheetRowsToDelete);
  
  return alerts;
}

/**
 * Enhanced version of in-place sheet updating that allows the ID column in the source dataset 
 * to differ from the ID column in the destination sheet, with added validation and cleanup.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The target Google Sheet tab.
 * @param {number} firstDataRow - The row number where data rows begin.
 * @param {number} firstDataClmnNbr - The starting column number for the data.
 * @param {Array<Array<any>>} dataSet - The updated 2D array of data rows.
 * @param {number} dsIdClmnIndex - The zero-based index of the ID column in the source dataset.
 * @param {Array<Array<string>>|null} expectedHeaderValues - Optional expected header values for structure validation.
 * @param {Object} alerts - The master alerts tracking dictionary.
 * @param {number|null} [sheetIdClmnNbr=null] - The column number of the ID column in the destination sheet (defaults to source index + 1).
 * @return {Object|void} The updated `alerts` dictionary, or undefined on header mismatch.
 */
function updateSheetDataInPlace_v2(sheet, firstDataRow, firstDataClmnNbr, dataSet, dsIdClmnIndex, expectedHeaderValues, alerts, sheetIdClmnNbr){
  // allows for the sheet ID column number to be a different column number in source data and destination sheet
  if ( sheet.getFilter() != null ){  
    sheet.getFilter().remove();
  }

  var headerRowNum = firstDataRow - 1;

  if ( expectedHeaderValues != null ){
    Logger.log('  =- Updating sheet data in place using data key: ' +  expectedHeaderValues[0][dsIdClmnIndex]);
    var sheetHeaders = sheet.getRange(headerRowNum, firstDataClmnNbr, 1, expectedHeaderValues[0].length).getValues();

    if ( expectedHeaderValues[0].join('|') != sheetHeaders[0].join('|') ){
      Logger.log('Header mismatch')
      alerts = addAlert(alerts, 'sheetHeaderMismatch', sheet.getName(), sheet.getParent().getName());
      return;
    }
  }

  if ( sheetIdClmnNbr == null ){
    var sheetIdClmnNbr = dsIdClmnIndex + 1;
  }
  if ( sheet.getMaxRows() > headerRowNum ){
    var sheetIdClmn = getListFromRange(sheet.getRange(firstDataRow, sheetIdClmnNbr, sheet.getMaxRows() - firstDataRow + 1, 1), 'column');
  } else {
    sheetIdClmn = [];
  }
  var idsToKeep = [];

  Logger.log('  =- Updating sheet data in place using destination table key: ' +  sheet.getRange(firstDataRow - 1, sheetIdClmnNbr, 1, 1).getValue());
  for ( ds of dataSet ){
    var dsID = ds[dsIdClmnIndex];
    // Logger.log(dsID);
    if ( sheetIdClmn.includes(dsID) ){
      var dsRow = sheetIdClmn.indexOf(dsID) + firstDataRow;
    } else {
      sheet.insertRowAfter(sheet.getMaxRows());
      var dsRow = sheet.getMaxRows();
    }
    sheet.getRange(dsRow, firstDataClmnNbr, 1, ds.length).setValues([ds]);
    idsToKeep.push(dsID);
  }
  
  var sheetRowsToDelete = [];
  for ( sheetRow = firstDataRow; sheetRow <= sheet.getMaxRows(); sheetRow++ ){
    var sheetRowID = sheet.getRange(sheetRow, sheetIdClmnNbr, 1, 1).getValue();
    // Logger.log('==' + sheetRowID)
    if ( ! idsToKeep.includes(sheetRowID) ){
      sheetRowsToDelete.push(sheetRow);
    }
  }
  deleteListOfRows(sheet, sheetRowsToDelete);
  
  if ( dataSet.length != sheet.getMaxRows() - headerRowNum ){
    sheet.getRange(firstDataRow, 1, sheet.getMaxRows() - headerRowNum, sheet.getMaxColumns()).removeDuplicates();
    deleteEmptyRowsFromBottomOfSheets([sheet]);
    if ( dataSet.length != sheet.getMaxRows() - headerRowNum ){
      // Logger.log('-> ' + sheet.getName() + '(in ' + sheet.getParent().getName() + ') has ' + Number(sheet.getMaxRows() - headerRowNum) + ' data rows, expecting ' + dataSet.length);
      for ( diffCount = 0; diffCount <= sheet.getMaxRows() - headerRowNum - dataSet.length; diffCount++ ){
        alerts = addAlert(alerts, 'rowCountIssue', 'row', sheet.getParent().getName());
      }
    }
  }
  
  return alerts;
}

/**
 * Finds a specific cell by row and column identifiers within a table and updates its value, 
 * highlighting the modified cell with a teal background.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - The target Google Sheet tab.
 * @param {string} findRowValue - The unique value used to locate the target row.
 * @param {string} findRowClmnLtr - The column letter to search for the row identifier.
 * @param {string} findClmnValue - The header/column value used to locate the target column.
 * @param {number} findClmnRow - The row number where column headers are located.
 * @param {any} newValue - The new value to set in the matched cell.
 * @return {void}
 * @throws {Error} Throws an `InputError` if the row identifier or column identifier is found zero times or multiple times.
 */
function updateTableValue(sheet, findRowValue, findRowClmnLtr, findClmnValue, findClmnRow, newValue){
  // Logger.log(findRowClmnLtr + Number(findClmnRow + 1) + ':' + findRowClmnLtr)
  var rowFinder = sheet.getRange(findRowClmnLtr + Number(findClmnRow + 1) + ':' + findRowClmnLtr).createTextFinder(findRowValue).findAll();

  if ( rowFinder.length != 1 ){
    var helperError = new Error("InputError")
    helperError.isCustom = true
    helperError.message = "updateTableValue: Found row identifier (" + findRowValue + ") " + rowFinder.length + ' times';
    throw helperError
  }

  var clmnFinder = sheet.getRange(findClmnRow, 1, 1, sheet.getMaxColumns()).createTextFinder(findClmnValue).findAll();  
  if ( clmnFinder.length != 1 ){
    var helperError = new Error("InputError")
    helperError.isCustom = true
    helperError.message = "updateTableValue: Found column identifier (" + findClmnValue + ") " + clmnFinder.length + ' times';
    throw helperError
  }

  sheet.getRange(rowFinder[0].getRow(), clmnFinder[0].getColumn(), 1, 1).setValue(newValue).setBackground('teal');
}
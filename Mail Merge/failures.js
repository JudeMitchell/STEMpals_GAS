function failEmail(failureType, failedValue, draftName, recipients, runSheetYear, sendAfter, filterColumn, triggerValue, startTime, mailMergeCPSS, testMode){
  const errorsSheet = mailMergeCPSS.getSheetByName('Errors');

  

  var errorMessages = {templateNotFound: {errorSheetMessage: 'Template email (' + failedValue + ') not found',
                                          errorResolution: 'please run Sync Email Templates to update data validation',
                                          loggerMessage: 'Unknown template name: ' + failedValue},
                      recipientSheetNotFound: { errorSheetMessage: 'Recipient tab (' + failedValue + ') not found in run sheet (' + runSheetYear + ')',
                                                errorResolution: 'please check the tab names in your run sheet, and that correct year is selected',
                                                loggerMessage: 'Recipient tab not found: ' + failedValue},
                      filterColumnNotFound:  { errorSheetMessage: 'Filter column name (' + failedValue + ') not found in recipient sheet (' + recipients + ')',
                                                errorResolution: 'please match the filter column name in the Schedule/Template Tester tab to a column name on this sheet',
                                                loggerMessage: 'Filter column name found in ' + recipients + ' sheet: ' + failedValue},
                      recipientPlaceholderNotFound: { errorSheetMessage: 'Placeholder column name ' + failedValue + ' not found in recipient sheet (' + recipients + ')',
                                             errorResolution: 'please match the placeholder in the template email to a column name on this sheet',
                                             loggerMessage: 'Placeholder column name found in ' + recipients + ' sheet: ' + failedValue},
                      emailPlaceholderNotFound: { errorSheetMessage: 'Placeholder (' + failedValue + ') unknown',
                                             errorResolution: 'please match the placeholder in the template email to a row in column A of the Key Dates tab of the Run Sheet',
                                             loggerMessage: 'Placeholder date not found in ' + runSheetYear + ' Run Sheet: ' + failedValue},
                      // filterColumnNotFound: { errorSheetMessage: 'Filter column (' + failedValue + ') missing from recipient sheet (' + recipients + ')',
                      //                        errorResolution: 'please match the value in the Filter column to a column name on the ' + recipients + ' sheet',
                      //                        loggerMessage: 'Filter column name not found in ' + recipients + ' sheet: ' + failedValue}
                      };

  var errorMessageCellText = errorMessages[failureType]['errorSheetMessage'] + '\n> ' + errorMessages[failureType]['errorResolution'];

  var rowData = [[draftName, recipients, sendAfter, filterColumn, triggerValue, errorMessageCellText, '', startTime]];
  errorsSheet.insertRowAfter(errorsSheet.getMaxRows());
  errorsSheet.getRange(errorsSheet.getMaxRows(), 1, 1, rowData[0].length).setValues(rowData).setFontWeight('normal');
  if ( ! testMode ){
    throw new Error(errorMessages[failureType]['loggerMessage']);
  }
}

// function formatErrorsSheet(mailMergeCPSS){
//   const errorsSheet = mailMergeCPSS.getSheetByName('Errors');
//   var errorsClmnLtrs = HelperFunctions.findAllColumns('letter', errorsSheet, 'School');

//   if ( errorsSheet.getMaxRows() > 1 ){
//     errorsSheet.getRange(2, 1, errorsSheet.getMaxRows() - 1, errorsSheet.getMaxColumns()).setFontWeight('normal');

//     var thisRunCF = SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('')
//   }
// }
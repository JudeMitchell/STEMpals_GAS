function archivePairingSurvey() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if ( ss.getName() != 'Pairing Survey Control Panel' ){
    throw new Error('more logic required');
  } else {
    var year = HelperFunctions.getKeyDate('Pairing Survey Due', '<YYYY>') - 1;
  }

  HelperFunctions.archiveSpreadsheet(ss, year, 'Pairing Survey Control Panel');
}

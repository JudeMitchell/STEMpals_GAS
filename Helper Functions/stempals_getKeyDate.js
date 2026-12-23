function getRunSheet(year){
  const fileManagerSS = getSpreadsheet('File Management');
  const runSheetIDsSheet = fileManagerSS.getSheetByName('Run Sheet IDs');
  
  if ( year == null ){
    var rowNbr = 2;
  } else {
    var rowFinder = runSheetIDsSheet.getRange('A2:A').createTextFinder(year).matchEntireCell(true).findAll();
    if ( rowFinder.length == 0 ){
      throw new Error('File Management > Run Sheet IDs does not contain row for year: ' + year);
    }
    var rowNbr = rowFinder[0].getRow();
  }

  var runSheetID = runSheetIDsSheet.getRange('B' + rowNbr).getValue();
  return SpreadsheetApp.openById(runSheetID);
}

function getKeyDate(dateID, format="<d><ord> <mmm> <YYYY>") {
  // var dateID = 'Student List Due';
  // var format = '<d><ord> <mmm> <YYYY>';
  
  const runSheetSS = getRunSheet();
  const keyDatesSheet = runSheetSS.getSheetByName('Key Dates');
  
  var dateRowFinder = keyDatesSheet.getRange('A1:A').createTextFinder(dateID).matchEntireCell(true).findAll();

  if ( dateRowFinder.length == 0 ){
    throw new Error('*' + dateID + '* not found in Key Dates tab!');
  } else {
    var keyDate = keyDatesSheet.getRange('B' + dateRowFinder[0].getRow()).getValue();
    if ( keyDate == '' ){
      throw new Error('*' + dateID + '* has no date entered in Key Dates tab!');
    }
    if ( format == '' ){
      return keyDate;
    } else {
      var config = {
                    'EEEE': keyDate.toLocaleString(undefined, {'weekday': 'long'}),
                    'd': keyDate.toLocaleString(undefined, {'day': 'numeric'}),
                    'mmm': keyDate.toLocaleString(undefined, {'month': 'short'}),
                    'mmmm': keyDate.toLocaleString(undefined, {'month': 'long'}),
                    'YYYY': keyDate.toLocaleString(undefined, {'year': 'numeric'}),
                    'ord': getOrdinal(keyDate.toLocaleString(undefined, {'day': 'numeric'}))
                    };
      for ( c of Object.keys(config) ){
        format = format.replace('<' + c + '>', config[c]);
      }
      // Logger.log(format);
      return format;
    }
  }
}

function getOrdinal(dayNbr){
  var stNumbers = [1, 21, 31];
  var ndNumbers = [2, 22];
  var rdNumbers = [3, 23];

  if ( stNumbers.includes(dayNbr) ){
    return 'st';
  } else if ( ndNumbers.includes(dayNbr) ){
    return 'nd';
  } else if ( rdNumbers.includes(dayNbr) ){
    return 'rd';
  } else {
    return 'th';
  }
}

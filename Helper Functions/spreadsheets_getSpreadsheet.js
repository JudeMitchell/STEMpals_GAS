function getSpreadsheet(ssType, year, open=true) {
  var fileCPSS = SpreadsheetApp.openById('1zO0JTbchfqLHyYTG6PYleFsGzSrOByOphvwqThV3Fwg');
  var runSheetIDsSheet = fileCPSS.getSheetByName('Run Sheet IDs');
  var spreadsheetIDsSheet = fileCPSS.getSheetByName('Yearly Spreadsheet IDs');

  if ( ssType == 'File manager' ){
    var ssURL = fileCPSS.getUrl();
  } else if ( ssType == 'Run sheet' ){
    throw new Error('Add logic for run sheets');
  } else if ( year == null ){
    const singleVersionFileIDsSheet = fileCPSS.getSheetByName('Single Version File IDs');
    var singleVersionSSIDs = getDictFromRange(singleVersionFileIDsSheet.getRange('A2:C'), 0, 2);

    if ( Object.keys(singleVersionSSIDs).includes(ssType) ){
      if ( open ) {
        return SpreadsheetApp.openById(singleVersionSSIDs[ssType]);
      } else {
        return DriveApp.getFileById(singleVersionSSIDs[ssType]);
      }
    } else {
      throw new Error('File Management: Single Version Files IDs has no row for: ' + ssType);
    }
  } else {
    try {
      var rowNbr = spreadsheetIDsSheet.getRange('A2:A').createTextFinder(year).matchEntireCell(true).findAll()[0].getRow();
    } catch ( error ){
      throw new Error('File Management: Yearly Spreadsheet IDs has no row for year: ' + year);
    }
    try {
      var clmnNbr = spreadsheetIDsSheet.getRange('A1:1').createTextFinder(ssType).matchEntireCell(true).findAll()[0].getColumn();
    } catch ( error ){
      throw new Error('File Management: Yearly Spreadsheet IDs has no column for ss type: ' + ssType);
    }
    var ssURL = spreadsheetIDsSheet.getRange(rowNbr, clmnNbr, 1, 1).getRichTextValue().getLinkUrl();
  }

  if ( open ){
    return SpreadsheetApp.openByUrl(ssURL);
  } else {
    return DriveApp.getFileById(getIdFromUrl(ssURL));
  }
}

/**
 * Extracts and returns the unique resource ID or project ID from a given Google Workspace or Salesforce URL.
 *
 * @param {string} url - The full URL string of a Google Spreadsheet, Drive Folder, or Apps Script project.
 * @return {string} The extracted resource ID string.
 */
function getIdFromUrl(url){
  if ( /spreadsheets/.test(url) ){
    var frontTrimmedUrl = url.replace('https://docs.google.com/spreadsheets/d/','');
    var slashIndex = frontTrimmedUrl.indexOf('/');
    if ( slashIndex != -1 ){
      return frontTrimmedUrl.slice(0,slashIndex);
    } else {
      return frontTrimmedUrl;
    }

  } else if (/folders/.test(url)) {
    return url.replace('https://drive.google.com/drive/folders/', '');
  } else if (/script/.test(url)) {
    var frontTrimmedUrl = url.replace('https://script.google.com/u/0/home/projects/','');
    var slashIndex = frontTrimmedUrl.indexOf('/');
    if ( slashIndex != -1 ){
      return frontTrimmedUrl.slice(0,slashIndex);
    } else {
      return frontTrimmedUrl;
    }
  } else {
    throw new Error('Cannot extract ID from URL: ' + url);
  }
}

function addSpreadsheetToFileManager(ss, ssType, year, overwrite=false){
  var fileCPSS = getSpreadsheet('File manager', null);
  var spreadsheetIDsSheet = fileCPSS.getSheetByName('Yearly Spreadsheet IDs');

  if ( ssType == 'Run sheet' ){
    throw new Error('Add logic for run sheets');
  } else {
    try {
      var rowNbr = spreadsheetIDsSheet.getRange('A2:A').createTextFinder(year).matchEntireCell(true).findAll()[0].getRow();
    } catch ( error ){
      spreadsheetIDsSheet.insertRowAfter(spreadsheetIDsSheet.getMaxRows());
      var rowNbr = spreadsheetIDsSheet.getMaxRows();
      spreadsheetIDsSheet.getRange(rowNbr, 1, 1, 1).setValue(year);
    }
    try {
      var clmnNbr = spreadsheetIDsSheet.getRange('A1:1').createTextFinder(ssType).matchEntireCell(true).findAll()[0].getColumn();
    } catch ( error ){
      spreadsheetIDsSheet.insertColumnsAfter(spreadsheetIDsSheet.getMaxColumns(), 1);
      var clmnNbr = spreadsheetIDsSheet.getMaxColumns();
      spreadsheetIDsSheet.getRange(1, clmnNbr, 1, 1).setValue(ssType);
    }
  
    var urlInSheet = spreadsheetIDsSheet.getRange(rowNbr, clmnNbr, 1, 1).getRichTextValue().getLinkUrl();
    if ( urlInSheet == null | overwrite ){
      setRichTextCell(ss.getUrl(), spreadsheetIDsSheet.getRange(rowNbr, clmnNbr, 1, 1), 'url', ss.getName().replace(' STEMpals', ''));
      return;
    } else if ( urlInSheet != ss.getUrl() & ! overwrite ) {
      throw new Error('File Management: Yearly Spreadsheet IDs has a different spreadsheet tracked for: ' + year + ', ' + ssType);
    }
  }
}











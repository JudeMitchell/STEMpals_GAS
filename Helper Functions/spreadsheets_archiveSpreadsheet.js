function archiveSpreadsheet(ss, year, ssType) {
  var yearFolder = getYearFolder(year);
  var ssFile = DriveApp.getFileById(ss.getId());
  
  var copiedFile = ssFile.makeCopy('ARCHIVE ' + year + ' ' + ssType, yearFolder);
  addSpreadsheetToFileManager(copiedFile, ssType, year, true);
}

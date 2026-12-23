function clearSheet(sheet, firstDataRow=2, firstDataClmn=1) {
  if ( sheet.getMaxRows() > firstDataRow + 1 ){
    sheet.deleteRows(firstDataRow + 1, sheet.getMaxRows() - firstDataRow);
  }
  sheet.getRange(2, firstDataClmn, 1, sheet.getMaxColumns() - firstDataClmn + 1).clearContent();
}

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('STEMpals')
    .addItem('Sync Email Templates', 'loadTemplates')
    .addSeparator()
    .addItem('Run Template Tester', 'testEmailConfig')
    // .addItem('Send Email from Template', 'sendEmailFromTemplate')
    .addToUi();
}




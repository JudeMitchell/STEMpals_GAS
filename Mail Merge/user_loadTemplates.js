function loadTemplates() {
  const mailMergeCPSS = HelperFunctions.getSpreadsheet('Mail Merge');
  const templatesSheet = mailMergeCPSS.getSheetByName('Email Templates');

  const drafts = GmailApp.getDrafts();

  var draftsDicts = [];
  for ( d of drafts ){
    var dDict = { 'Name': d.getMessage().getSubject(),
                  'Content': d.getMessage().getPlainBody()};
    draftsDicts.push(dDict);
  } 
  
  // TODO: get this to remove rows no longer in dict
  HelperFunctions.updateDataPointsInTable(draftsDicts, templatesSheet, 2, 1, 'Name');
}

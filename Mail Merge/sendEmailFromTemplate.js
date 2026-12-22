function sendEmailFromTemplate() {
  const runSheetSS = HelperFunctions.getRunSheet();
  const mailMergeCPSS = HelperFunctions.getSpreadsheet('Mail Merge');
  const templatesSheet = mailMergeCPSS.getSheetByName('Email Templates');

  var templatesClmnNbrs = HelperFunctions.findAllColumns('number', templatesSheet, 'Name');
  
  const drafts = GmailApp.getDrafts();

  for ( tRow = 2; tRow <= templatesSheet.getMaxRows(); tRow++ ){
    if ( templatesSheet.getRange(tRow, templatesClmnNbrs['Send to'], 1, 1).getValue() != '' ){

      var tDraftName = templatesSheet.getRange(tRow, templatesClmnNbrs['Name'], 1, 1).getValue();
      var tRecipients = templatesSheet.getRange(tRow, templatesClmnNbrs['Send to'], 1, 1).getValue();
      var tFilterColumn = templatesSheet.getRange(tRow, templatesClmnNbrs['Filter column'], 1, 1).getValue();
      if ( tFilterColumn != '' ){
        var triggerValue = templatesSheet.getRange(tRow, templatesClmnNbrs['Value to trigger email'], 1, 1).getValue();
      }

      for ( d of drafts ){
        if ( d.getMessage().getSubject() == tDraftName ){
          var draftHTMLBody = d.getMessage().getBody();
          var variablePlaceholders = draftHTMLBody.match(/\{\{\s*([^{}]*?)\s*\}\}/g);
          break;
        }
      }

      var recipientSheet = runSheetSS.getSheetByName(tRecipients);
      var recipientsClmnNbrs = HelperFunctions.findAllColumns('number', recipientSheet, 'School');

      if ( tRecipients == 'Teachers' | tRecipients == 'JM Teachers' ){
        var emailClmnName = 'Editor Email';
        var firstDataRow = 4;
      } else {
        var emailClmnName = 'Email';

      }

      // LOOP OVER EACH EMAIL PARTICIPANT
      for ( recRow = firstDataRow; recRow <= recipientSheet.getMaxRows(); recRow++ ){
        var recEmail = recipientSheet.getRange(recRow, recipientsClmnNbrs[emailClmnName], 1, 1).getValue();
        if ( recEmail == '' ){
          break;
        }

        if ( tFilterColumn == '' ){
          var sendEmail = true;
        } else {
          Logger.log('filtering!!!');
          var tFilterValue = recipientSheet.getRange(recRow, recipientsClmnNbrs[tFilterColumn], 1, 1).getValue();
          if ( tFilterValue == triggerValue ){
            var sendEmail = true;
          } else {
            var sendEmail = false;
          }
        }   
        if ( sendEmail ){
          // REPLACE PLACEHOLDERS
          var recEmailBody = draftHTMLBody;
          for ( vph of variablePlaceholders ){
            var vphValue = recipientSheet.getRange(recRow, recipientsClmnNbrs[vph.replaceAll('{', '').replaceAll('}', '')], 1, 1).getValue();
            recEmailBody = recEmailBody.replace(vph, vphValue);
          }
          
          MailApp.sendEmail({ 'to': recEmail,
                              'subject': tDraftName,
                              'htmlBody': recEmailBody
                              });
        }     
      }
    }

    templatesSheet.getRange(tRow, templatesClmnNbrs['Send to'], 1, 1).setValue(null);
  }
}
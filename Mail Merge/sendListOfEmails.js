function testEmailConfig(){
  const mailMergeCPSS = HelperFunctions.getSpreadsheet('Mail Merge');
  var testerInputSheet = mailMergeCPSS.getSheetByName('Template Tester');

  sendListOfEmails(testerInputSheet, true);
}

function sendListOfEmails(emailConfigSheet, testMode=false) {
  var startTime = new Date();
  const mailMergeCPSS = HelperFunctions.getSpreadsheet('Mail Merge');

  var emailConfigClmnNbrs = HelperFunctions.findAllColumns('number', emailConfigSheet, 'Name');
  
  const drafts = GmailApp.getDrafts();

  for ( sRow = 2; sRow <= emailConfigSheet.getMaxRows(); sRow++ ){
    try {
      var sErrorCount = 0;
      if ( emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Send to'], 1, 1).getValue() != '' ){
        var sReady = emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Ready to go'], 1, 1).getValue();
        var sCompleted = emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Completed'], 1, 1).getValue();
        var sDraftName = emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Name'], 1, 1).getValue();
        var sRecipients = emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Send to'], 1, 1).getValue();
        var sEmailsSent = emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Number sent'], 1, 1).getValue() || 0;
        var sEmailsFailed = emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Number failed'], 1, 1).getValue() || 0;

        if ( !sReady ){
          Logger.log(' - Skipping email: not marked as ready: ' + sDraftName + ' to ' + sRecipients);
          continue;
        }
        if ( sCompleted ){
          Logger.log(' - Skipping email: previously sent: ' + sDraftName + ' to ' + sRecipients);
          continue;
        }
        
        var sSendAfter = emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Send after'], 1, 1).getValue();
        if ( sSendAfter > startTime ){
          Logger.log(' - Skipping email: too early: ' + sDraftName + ' to ' + sRecipients);
          continue;
        }
        
        Logger.log(' - SENDING EMAIL: ' + sDraftName + ' to ' + sRecipients);
        
        var sYear = emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Run sheet year'], 1, 1).getValue();
        var runSheetSS = HelperFunctions.getRunSheet(sYear);

        var sEmailsTotal = emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Number to send'], 1, 1).getValue() || null;
        var sEmailsSent = emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Number sent'], 1, 1).getValue() || 0;
        var sEmailsFailed = emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Number failed'], 1, 1).getValue() || 0;

        var sDraftName = emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Name'], 1, 1).getValue();
        var sFilterColumn = emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Filter column'], 1, 1).getValue();
        
        if ( sFilterColumn != '' ){
          var sTriggerValue = emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Value to trigger email'], 1, 1).getValue();
        }

        var draftEmailFound = false;
        for ( d of drafts ){
          if ( d.getMessage().getSubject() == sDraftName ){
            var draftHTMLBody = d.getMessage().getBody();
            var variablePlaceholders = draftHTMLBody.match(/\{\{\s*([^{}]*?)\s*\}\}/g);
            draftEmailFound = true;
            break;
          }
        }
        if ( ! draftEmailFound ){
          failEmail('templateNotFound', sDraftName, sDraftName, sRecipients, sSendAfter, sFilterColumn, sTriggerValue, startTime, mailMergeCPSS, testMode);
          sErrorCount += 1;
        }

        var recipientSheet = runSheetSS.getSheetByName(sRecipients);
        if ( recipientSheet == null ){
          failEmail('recipientSheetNotFound', sRecipients, sDraftName, sRecipients, sSendAfter, sFilterColumn, sTriggerValue, startTime, mailMergeCPSS, testMode);
          sErrorCount += 1;
        }
        var recipientsClmnNbrs = HelperFunctions.findAllColumns('number', recipientSheet, 'School');

        for ( vph of variablePlaceholders ){
          if ( ! Object.keys(recipientsClmnNbrs).includes(vph.replaceAll('{', '').replaceAll('}', '')) ){
            failEmail('placeholderNotFound', vph, sDraftName, sRecipients, sSendAfter, sFilterColumn, sTriggerValue, startTime, mailMergeCPSS, testMode);
            sErrorCount += 1;
          }
        }


        if ( ! Object.keys(recipientsClmnNbrs).includes(sFilterColumn) ){
          failEmail('filterColumnNotFound', sFilterColumn, sDraftName, sRecipients, sSendAfter, sFilterColumn, sTriggerValue, startTime, mailMergeCPSS, testMode);
          sErrorCount += 1;
        }

        if ( sRecipients == 'Teachers' | sRecipients == 'JM Teachers' ){
          var emailClmnName = 'Editor Email';
          var firstDataRow = 4;
        } else {
          var emailClmnName = 'Email';
          var firstDataRow = 2;
        }

        if ( ! testMode ){
          // LOOP OVER EACH EMAIL PARTICIPANT
          for ( recRow = firstDataRow; recRow <= recipientSheet.getMaxRows(); recRow++ ){
            var recEmail = recipientSheet.getRange(recRow, recipientsClmnNbrs[emailClmnName], 1, 1).getValue();
            if ( recEmail == '' ){
              break;
            }

            if ( sFilterColumn == '' ){
              var sendEmail = true;
            } else {
              if ( sTriggerValue != null ){
                Logger.log('  = Filtering email recipients: ' + sFilterColumn + ' = ' + sTriggerValue);
                var recFilterValue = recipientSheet.getRange(recRow, recipientsClmnNbrs[sFilterColumn], 1, 1).getValue();
                if ( recFilterValue == sTriggerValue ){
                  var sendEmail = true;
                } else {
                  var sendEmail = false;
                }
              } else {
                Logger.log('  = Filtering email recipients: ' + sFilterColumn + ' != ' + sExcludeValue);
                var recFilterValue = recipientSheet.getRange(recRow, recipientsClmnNbrs[sFilterColumn], 1, 1).getValue();
                Logger.log(recFilterValue)
                Logger.log(sExcludeValue)
                if ( recFilterValue != sExcludeValue ){
                  var sendEmail = true;
                } else {
                  var sendEmail = false;
                }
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
                                  'subject': sDraftName,
                                  'htmlBody': recEmailBody
                                  });
            }     
          }
          emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Sent'], 1, 1).setValue(true);
        } else {
          if ( sErrorCount == 0 ){
            emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Test status'], 1, 1).setValue('passed');
          } else if ( sErrorCount == 1 ) {
            emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Test status'], 1, 1).setValue('failed: ' + sErrorCount + ' issue');
          } else {
            emailConfigSheet.getRange(sRow, emailConfigClmnNbrs['Test status'], 1, 1).setValue('failed: ' + sErrorCount + ' issues');
          }
        }
      }
    } catch ( error ){
      Logger.log(error.stack)
      Logger.log(' -=- FAILURE: ' + sDraftName + ': ' + sSendAfter + ': ' + error.message);
    }
  }
}

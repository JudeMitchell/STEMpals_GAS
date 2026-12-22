function sendEmailFromSchedule() {
  var startTime = new Date();
  const runSheetSS = HelperFunctions.getRunSheet();
  const mailMergeCPSS = HelperFunctions.getSpreadsheet('Mail Merge');
  const scheduleSheet = mailMergeCPSS.getSheetByName('Scheduler');

  var schedulerClmnNbrs = HelperFunctions.findAllColumns('number', scheduleSheet, 'Name');
  
  const drafts = GmailApp.getDrafts();

  for ( sRow = 2; sRow <= scheduleSheet.getMaxRows(); sRow++ ){
    if ( scheduleSheet.getRange(sRow, schedulerClmnNbrs['Send to'], 1, 1).getValue() != '' ){
      var sReady = scheduleSheet.getRange(sRow, schedulerClmnNbrs['Ready to go'], 1, 1).getValue();
      var sCompleted = scheduleSheet.getRange(sRow, schedulerClmnNbrs['Completed'], 1, 1).getValue();
      var sDraftName = scheduleSheet.getRange(sRow, schedulerClmnNbrs['Name'], 1, 1).getValue();
      var sRecipients = scheduleSheet.getRange(sRow, schedulerClmnNbrs['Send to'], 1, 1).getValue();

      if ( !sReady ){
        Logger.log(' - Skipping email: not marked as ready: ' + sDraftName + ' to ' + sRecipients);
        continue;
      }
      if ( sCompleted ){
        Logger.log(' - Skipping email: previously sent: ' + sDraftName + ' to ' + sRecipients);
        continue;
      }
      
      var sSendTime = scheduleSheet.getRange(sRow, schedulerClmnNbrs['Send after'], 1, 1).getValue();
      if ( sSendTime > startTime ){
        Logger.log(' - Skipping email: too early: ' + sDraftName + ' to ' + sRecipients);
        continue;
      }
      
      Logger.log(' - SENDING EMAIL: ' + sDraftName + ' to ' + sRecipients);
      var sDraftName = scheduleSheet.getRange(sRow, schedulerClmnNbrs['Name'], 1, 1).getValue();
      var sFilterColumn = scheduleSheet.getRange(sRow, schedulerClmnNbrs['Filter column'], 1, 1).getValue();
      if ( sFilterColumn != '' ){
        var triggerValue = scheduleSheet.getRange(sRow, schedulerClmnNbrs['Value to trigger email'], 1, 1).getValue();
      }

      for ( d of drafts ){
        if ( d.getMessage().getSubject() == sDraftName ){
          var draftHTMLBody = d.getMessage().getBody();
          var variablePlaceholders = draftHTMLBody.match(/\{\{\s*([^{}]*?)\s*\}\}/g);
          break;
        }
      }

      var recipientSheet = runSheetSS.getSheetByName(sRecipients);
      var recipientsClmnNbrs = HelperFunctions.findAllColumns('number', recipientSheet, 'School');

      if ( sRecipients == 'Teachers' | sRecipients == 'JM Teachers' ){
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

        if ( sFilterColumn == '' ){
          var sendEmail = true;
        } else {
          Logger.log('  = Filtering email recipients: ' + sFilterColumn + ' = ' + triggerValue);
          var sFilterValue = recipientSheet.getRange(recRow, recipientsClmnNbrs[sFilterColumn], 1, 1).getValue();
          if ( sFilterValue == triggerValue ){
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
                              'subject': sDraftName,
                              'htmlBody': recEmailBody
                              });
        }     
      }
      scheduleSheet.getRange(sRow, schedulerClmnNbrs['Completed'], 1, 1).setValue(true);
    }
  }
}
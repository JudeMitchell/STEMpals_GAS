function testEmailConfig(){
  const mailMergeCPSS = HelperFunctions.getSpreadsheet('Mail Merge');
  var testerInputSheet = mailMergeCPSS.getSheetByName('Template Tester');

  sendListOfEmails(testerInputSheet, true);
}

function sendEmailsFromScheduler(){
  const mailMergeCPSS = HelperFunctions.getSpreadsheet('Mail Merge');
  const scheduleSheet = mailMergeCPSS.getSheetByName('Scheduler');

  sendListOfEmails(scheduleSheet, false);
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
          var sExcludeValue = null;
          if ( typeof(sTriggerValue) != 'number' ){
            if ( sTriggerValue.slice(0,1) == '!' ){
              var sExcludeValue = sTriggerValue.slice(1);
              sTriggerValue = null;
            }
          }
        }
        
        var draftEmailFound = false;
        for ( d of drafts ){
          if ( d.getMessage().getSubject() == sDraftName ){
            draftEmailFound = true;
            var draftHTMLBody = d.getMessage().getBody();

            var recipientPlaceholders = [...draftHTMLBody.matchAll(/\{\{\s*([^{}]*?)\s*\}\}/g)].map(m => m[1]);
            var emailPlaceholders = [...draftHTMLBody.matchAll(/\[\[\s*([^{}]*?)\s*\]\]/g)].map(m => m[1]);

            // var recipientPlaceholders = draftHTMLBody.match(/\{\{\s*([^{}]*?)\s*\}\}/g);
            // //  Logger.log(recipientPlaceholders);
            // // return;
            // var emailPlaceholders = draftHTMLBody.match(/\[\[\s*([^{}]*?)\s*\]\]/g);

            var inlineBlobs = d.getMessage().getAttachments({ includeInlineImages: true, includeAttachments: false });
            if ( inlineBlobs.length > 0 ){
              var imageCIDs = [...draftHTMLBody.matchAll(/<img data-surl="cid:(.*?)"/g)].map(m => m[1]);
              var inlineImages = {};
              inlineBlobs.forEach((blob, idx) => {
                var key = imageCIDs[Object.keys(inlineImages).length];
                inlineImages[key] = blob;
              })
              // break;
            }
          }
        }

        if ( ! draftEmailFound ){
          failEmail('templateNotFound', sDraftName, sDraftName, sRecipients, sYear, sSendAfter, sFilterColumn, sTriggerValue, startTime, mailMergeCPSS, testMode);
          sErrorCount += 1;
        }

        var recipientSheet = runSheetSS.getSheetByName(sRecipients);
        if ( recipientSheet == null ){
          failEmail('recipientSheetNotFound', sRecipients, sDraftName, sRecipients, sYear, sSendAfter, sFilterColumn, sTriggerValue, startTime, mailMergeCPSS, testMode);
          sErrorCount += 1;
        }
        
        if ( sRecipients == 'Teachers' | sRecipients == 'JM Teachers' ){
          var emailClmnName = 'Editor Email';
          var firstDataRow = 4;
        } else {
          var emailClmnName = 'Email';
          var firstDataRow = 2;
        }
        var recipientsClmnNbrs = HelperFunctions.findAllColumns('number', recipientSheet, emailClmnName);

        if ( sFilterColumn != '' ){
          if ( ! Object.keys(recipientsClmnNbrs).includes(sFilterColumn) ){
            failEmail('filterColumnNotFound', sFilterColumn, sDraftName, sRecipients, sYear, sSendAfter, sFilterColumn, sTriggerValue, startTime, mailMergeCPSS, testMode);
            sErrorCount += 1;
          }
        }

        for ( rph of recipientPlaceholders ){
          Logger.log(rph);
          if ( ! Object.keys(recipientsClmnNbrs).includes(rph) ){
          // if ( ! Object.keys(recipientsClmnNbrs).includes(rph.replaceAll('{', '').replaceAll('}', '')) ){
            failEmail('recipientPlaceholderNotFound', rph, sDraftName, sRecipients, sYear, sSendAfter, sFilterColumn, sTriggerValue, startTime, mailMergeCPSS, testMode);
            sErrorCount += 1;
          }
        }

        if ( emailPlaceholders.length > 0 ){
          var emailPlaceholderDict = {};
          for ( eph of emailPlaceholders ){
            try {
              emailPlaceholderDict[eph] = HelperFunctions.getKeyDate(eph, '<EEEE> <d><ord> <mmm> <YYYY>');
            } catch {
              failEmail('emailPlaceholderNotFound', eph, sDraftName, sRecipients, sYear, sSendAfter, sFilterColumn, sTriggerValue, startTime, mailMergeCPSS, testMode);
              sErrorCount += 1;
            }
          }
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
              // REPLACE RECIPIENT PLACEHOLDERS
              var recEmailBody = draftHTMLBody;
              for ( rph of recipientPlaceholders ){
                var rphValue = recipientSheet.getRange(recRow, recipientsClmnNbrs[rph], 1, 1).getValue();
                recEmailBody = recEmailBody.replace('{{' + rph + '}}', rphValue);
              }

              // REPLACE EMAIL PLACEHOLDERS
              var emailEmailBody = recEmailBody;
              for ( eph of emailPlaceholders ){
                // var rphValue = recipientSheet.getRange(recRow, recipientsClmnNbrs[rph], 1, 1).getValue();
                // var rphValue = recipientSheet.getRange(recRow, recipientsClmnNbrs[rph.replaceAll('{', '').replaceAll('}', '')], 1, 1).getValue();
                emailEmailBody = emailEmailBody.replace('[[' + eph + ']]', emailPlaceholderDict[eph]);
              }
              
              MailApp.sendEmail({ 'to': recEmail,
                                  'subject': sDraftName,
                                  'htmlBody': emailEmailBody, inlineImages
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

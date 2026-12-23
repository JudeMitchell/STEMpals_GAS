function clearPairingSurvey() {
  const pairingCPSS = HelperFunctions.getSpreadsheet('Pairing Survey Control Panel', null);
  // survey issues sheet doesn't need clearing, it's only formulas
  
  const schoolSummarySheet = pairingCPSS.getSheetByName('School Summary');
  HelperFunctions.clearSheet(schoolSummarySheet);

  const expectedResponsesSheet = pairingCPSS.getSheetByName('Expected Responses');
  HelperFunctions.clearSheet(expectedResponsesSheet);

  const surveyResponsesSheet = pairingCPSS.getSheetByName('Survey Responses');
  HelperFunctions.clearSheet(surveyResponsesSheet);

}


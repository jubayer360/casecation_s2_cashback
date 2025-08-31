function doGet() {
  try {
    const teamNames = [
      'Team Alpha',
      'Team Beta', 
      'Team Gamma',
      'Team Delta',
      'Team Echo',
      'Team Foxtrot',
      'Team Golf',
      'Team Hotel',
      'Team Oscar',
      'Team Papa',
      'Team Quebec',
      'Team Romeo',
      'Team Sierra',
      'Team Tango',
      'Team Uniform',
      'Team Victor',
      'Team Whiskey',
      'Team X-Ray',
      'Team Yankee',
      'Team Zulu',
      'Team One',
      'Team Two',
      'Team Three',
      'Team Four',
      'Team Five',
      'Team Six',
      'Team Seven',
      'Team Eight',
      'Team Nine',
      'Team Ten'
    ];
    
    Logger.log(`Team names requested successfully. Total teams: ${teamNames.length}`);
    
    const responseData = {
      success: true,
      teamNames: teamNames,
      count: teamNames.length,
      message: 'Team names loaded successfully'
    };
    
    return ContentService.createTextOutput(JSON.stringify(responseData))
      .setMimeType(ContentService.MimeType.JSON);
      
  } catch (error) {
    Logger.log(`Error in doGet: ${error.toString()}`);
    
    return ContentService.createTextOutput(JSON.stringify({
      error: 'Failed to load team names. Please refresh the page.',
      teamNames: []
    }))
    .setMimeType(ContentService.MimeType.JSON);
  }
}

function doOptions() {
  return ContentService.createTextOutput('')
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  try {
    Logger.log(`Form submission received at ${new Date().toISOString()}`);
    
    const formData = e.parameter;
    
    Logger.log(`Form submission for team: ${formData['Team Name'] || 'Unknown'}`);
    
    const teamName = sanitizeInput(formData['Team Name'] || '');
    const teamLeaderEmail = sanitizeInput(formData['Team Leader\'s Email Address'] || '');
    const teamLeaderPhone = sanitizeInput(formData['Team Leader\'s Phone Number'] || '');
    const paymentMethod = sanitizeInput(formData['Method of Payment'] || '');
    const confirmation = sanitizeInput(formData['Confirmation'] || '');
    
    if (!teamName || !teamLeaderEmail || !teamLeaderPhone || !paymentMethod || !confirmation) {
      Logger.log(`Validation failed: Missing required fields for team ${teamName}`);
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: 'Please fill in all required fields before submitting.'
      }))
      .setMimeType(ContentService.MimeType.JSON);
    }
    
    if (!isValidEmail(teamLeaderEmail)) {
      Logger.log(`Validation failed: Invalid email format for team ${teamName}`);
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: 'Please enter a valid email address.'
      }))
      .setMimeType(ContentService.MimeType.JSON);
    }
    
    if (isDuplicateSubmission(teamName, teamLeaderEmail)) {
      Logger.log(`Duplicate submission detected for team ${teamName} with email ${teamLeaderEmail}`);
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: 'This team has already submitted a cashback request.'
      }))
      .setMimeType(ContentService.MimeType.JSON);
    }
    
    const SPREADSHEET_ID = '14Kmemg3TYJ3_WdMihWVoJ3w9sXKFdE5WJkkFmLq9xGQ';
    const SHEET_NAME = 'Responses';
    
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    
    if (!sheet) {
      Logger.log(`Error: Sheet '${SHEET_NAME}' not found in spreadsheet ${SPREADSHEET_ID}`);
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: 'System configuration error. Please contact support.'
      }))
      .setMimeType(ContentService.MimeType.JSON);
    }
    
    const lastRow = sheet.getLastRow();
    const nextRow = Math.max(2, lastRow + 1);
    
    const rowData = [
      [teamName, teamLeaderEmail, `'${teamLeaderPhone}`, paymentMethod]
    ];
    
    sheet.getRange(nextRow, 1, 1, 4).setValues(rowData);
    
    sheet.getRange(nextRow, 5).setValue(new Date());
    
    Logger.log(`Form submitted successfully for team ${teamName} at row ${nextRow}`);
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: 'Form submitted successfully',
      row: nextRow,
      data: {
        teamName: teamName,
        email: teamLeaderEmail,
        phone: teamLeaderPhone,
        paymentMethod: paymentMethod
      }
    }))
    .setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    Logger.log(`Error in doPost: ${error.toString()}`);
    
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      error: 'An unexpected error occurred. Please try again or contact support.',
      message: 'Failed to submit form'
    }))
    .setMimeType(ContentService.MimeType.JSON);
  }
}

function sanitizeInput(input) {
  if (typeof input !== 'string') return '';
  
  return input
    .replace(/<[^>]*>/g, '')
    .replace(/[<>\"'&]/g, '')
    .trim();
}

function isValidEmail(email) {
  const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return emailRegex.test(email);
}

function isDuplicateSubmission(teamName, email) {
  try {
    const SPREADSHEET_ID = '14Kmemg3TYJ3_WdMihWVoJ3w9sXKFdE5WJkkFmLq9xGQ';
    const SHEET_NAME = 'Responses';
    
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    
    if (!sheet) return false;
    
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === teamName && data[i][1] === email) {
        return true;
      }
    }
    
    return false;
  } catch (error) {
    Logger.log(`Error checking duplicate submission: ${error.toString()}`);
    return false;
  }
}

function getSubmissionStats() {
  try {
    const SPREADSHEET_ID = '14Kmemg3TYJ3_WdMihWVoJ3w9sXKFdE5WJkkFmLq9xGQ';
    const SHEET_NAME = 'Responses';
    
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    
    if (!sheet) {
      Logger.log('Sheet not found for statistics');
      return null;
    }
    
    const lastRow = sheet.getLastRow();
    const totalSubmissions = Math.max(0, lastRow - 1);
    
    Logger.log(`Total submissions: ${totalSubmissions}`);
    
    return {
      totalSubmissions: totalSubmissions,
      lastSubmission: lastRow > 1 ? sheet.getRange(lastRow, 5).getValue() : null
    };
  } catch (error) {
    Logger.log(`Error getting submission stats: ${error.toString()}`);
    return null;
  }
}
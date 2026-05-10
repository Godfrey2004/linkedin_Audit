// Google Apps Script - Handle form submissions and save to Google Sheets
// Deploy as Web App with "Execute as Me" and "Anyone" access

function doGet(e) {
  try {
    // Get parameters from query string
    const name = e.parameter.name || '';
    const email = e.parameter.email || '';
    const phone = e.parameter.phone || '';

    // Validate that we have at least some data
    if (!name || !email || !phone) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        message: 'Missing required fields'
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // Save to sheet
    saveToSheet(name, email, phone);

    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: 'Form submitted successfully'
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    Logger.log('Error in doGet: ' + error.toString());
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  try {
    // Handle POST request (alternative method)
    const postData = JSON.parse(e.postData.contents);
    const name = postData.name || '';
    const email = postData.email || '';
    const phone = postData.phone || '';

    // Validate that we have at least some data
    if (!name || !email || !phone) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        message: 'Missing required fields'
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // Save to sheet
    saveToSheet(name, email, phone);

    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: 'Form submitted successfully'
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    Logger.log('Error in doPost: ' + error.toString());
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function saveToSheet(name, email, phone) {
  // Get the active spreadsheet
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Try to get existing "Responses" sheet
  let sheet = ss.getSheetByName('Responses');
  
  // If sheet doesn't exist, create it with headers
  if (!sheet) {
    sheet = ss.insertSheet('Responses');
    
    // Add headers with bold formatting
    const headerRange = sheet.getRange('A1:D1');
    headerRange.setValues([['Timestamp', 'Name', 'Email', 'Phone']]);
    
    // Make headers bold
    const fontStyles = [];
    for (let i = 0; i < 4; i++) {
      fontStyles[i] = 'bold';
    }
    headerRange.setFontWeights(['bold', 'bold', 'bold', 'bold']);
    
    // Optional: Set background color for headers
    headerRange.setBackground('#005d8f');
    headerRange.setFontColor('#ffffff');
    
    // Set column widths
    sheet.setColumnWidth(1, 150);
    sheet.setColumnWidth(2, 150);
    sheet.setColumnWidth(3, 200);
    sheet.setColumnWidth(4, 150);
  }
  
  // Get the next empty row
  const lastRow = sheet.getLastRow();
  const nextRow = lastRow + 1;
  
  // Create timestamp
  const timestamp = new Date().toLocaleString('en-IN', {
    timeZone: 'Asia/Kolkata',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit'
  });
  
  // Append the new row with data
  const newDataRange = sheet.getRange(`A${nextRow}:D${nextRow}`);
  newDataRange.setValues([[timestamp, name, email, phone]]);
  
  Logger.log(`Data saved: ${timestamp} | ${name} | ${email} | ${phone}`);
}

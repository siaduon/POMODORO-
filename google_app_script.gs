/**
 * Google Apps Script Backend for Focus App
 * 
 * Instructions:
 * 1. Go to script.google.com and create a new project.
 * 2. Paste this code into Code.gs.
 * 3. Deploy > New Deployment > Web App.
 * 4. Execute as: "Me"
 * 5. Who has access: "Anyone"
 * 6. Copy the resulting Web App URL and use it in your React app's API calls.
 */

const SHEET_NAME = 'DeepWork_Tasks';

/**
 * Ensures the target sheet exists and has headers.
 */
function initializeSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['ID', 'Title', 'TotalPomodoros', 'CompletedPomodoros', 'Completed', 'Status', 'Timestamp']);
    // Make headers bold
    sheet.getRange(1, 1, 1, 7).setFontWeight('bold');
  }
  return sheet;
}

/**
 * Handle HTTP GET Requests (Fetch Tasks)
 */
function doGet(e) {
  try {
    const sheet = initializeSheet();
    const dataRange = sheet.getDataRange();
    const values = dataRange.getValues();
    
    // First row is headers
    const tasks = [];
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      tasks.push({
        id: row[0].toString(),
        title: row[1],
        totalPomodoros: parseInt(row[2]) || 0,
        completedPomodoros: parseInt(row[3]) || 0,
        completed: row[4] === true || row[4] === 'true',
        status: row[5],
        timestamp: row[6]
      });
    }
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      data: tasks
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
     return ContentService.createTextOutput(JSON.stringify({
      success: false,
      error: error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Handle HTTP POST Requests (Create/Update tasks)
 */
function doPost(e) {
  try {
    if (!e.postData || !e.postData.contents) {
      throw new Error("No data provided");
    }
    
    const payload = JSON.parse(e.postData.contents);
    const sheet = initializeSheet();
    
    if (payload.action === 'ADD_TASK') {
      sheet.appendRow([
        payload.task.id,
        payload.task.title,
        payload.task.totalPomodoros,
        payload.task.completedPomodoros,
        payload.task.completed,
        payload.task.status,
        new Date().toISOString()
      ]);
    } 
    else if (payload.action === 'UPDATE_TASK') {
      const dataRange = sheet.getDataRange();
      const values = dataRange.getValues();
      let rowIndex = -1;
      
      for (let i = 1; i < values.length; i++) {
        if (values[i][0].toString() === payload.task.id.toString()) {
          rowIndex = i + 1; // +1 because sheets are 1-indexed
          break;
        }
      }
      
      if (rowIndex !== -1) {
        // Update the specific row
        sheet.getRange(rowIndex, 2).setValue(payload.task.title);
        sheet.getRange(rowIndex, 3).setValue(payload.task.totalPomodoros);
        sheet.getRange(rowIndex, 4).setValue(payload.task.completedPomodoros);
        sheet.getRange(rowIndex, 5).setValue(payload.task.completed);
        sheet.getRange(rowIndex, 6).setValue(payload.task.status);
        sheet.getRange(rowIndex, 7).setValue(new Date().toISOString());
      } else {
         throw new Error("Task ID not found");
      }
    }
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: 'Processed successfully'
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      error: error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

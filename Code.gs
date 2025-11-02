const CONFIG = {
  SUPABASE_URL: '', 
  SUPABASE_KEY: '', 
  EMAIL_SUBJECT: '',
  SHEET_NAME: '',
  TABLE_NAME: ''
};

function processWeeklyMembershipReport() {
  try {
    Logger.log('Starting membership report processing...');
    
    // 1. Find the latest email with the report
    const threads = GmailApp.search(`subject:"${CONFIG.EMAIL_SUBJECT}"`, 0, 1);
    if (threads.length === 0) {
      Logger.log('No emails found with subject: ' + CONFIG.EMAIL_SUBJECT);
      return;
    }
    
    const messages = threads[0].getMessages();
    const latestMessage = messages[messages.length - 1];
    
    // 2. Extract Excel attachment
    const attachments = latestMessage.getAttachments();
    const excelFile = attachments.find(att => 
      att.getName().match(/\.xlsx?$/i)
    );
    
    if (!excelFile) {
      Logger.log('No Excel file found in the email');
      return;
    }
    
    // 3. Parse Excel data
    const memberData = parseExcelAttachment(excelFile);
    Logger.log(`Parsed ${memberData.length} members from Excel`);
    
    // 4. Sync to Supabase
    const result = syncToSupabase(memberData);
    Logger.log(`Sync complete: ${result.success} successful, ${result.failed} failed`);
    
  } catch (error) {
    Logger.log('Error: ' + error.toString());
    sendErrorNotification(error);
  }
}

function parseExcelAttachment(attachment) {
  // Save attachment to Drive temporarily
  const blob = attachment.copyBlob();
  const file = DriveApp.createFile(blob);
  const fileId = file.getId();
  
  try {
    // Convert Excel to Google Sheets
    const resource = {
      title: file.getName(),
      mimeType: MimeType.GOOGLE_SHEETS
    };
    
    const sheet = Drive.Files.copy(resource, fileId);
    const spreadsheet = SpreadsheetApp.openById(sheet.id);
    const sheetData = spreadsheet.getSheets()[0];
    
    // Get all data
    const data = sheetData.getDataRange().getValues();
    const headers = data[0];
    
    // Map to objects
    const members = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      
      // Skip empty rows
      if (!row[0] || row[0].toString().trim() === '') continue;
      
      // Parse end date
      const endDate = formatDate(row[6]);
      
      // Calculate membership status based on end date
      let membershipStatus = 'Expired';
      if (endDate) {
        const today = new Date();
        today.setHours(0, 0, 0, 0); // Reset time for accurate date comparison
        const endDateObj = new Date(endDate);
        if (endDateObj >= today) {
          membershipStatus = 'Active';
        }
      }
      
      const member = {
        student_id: row[1]?.toString().trim() || '',
        full_name: row[0]?.toString().trim() || '',
        email: row[2]?.toString().trim().toLowerCase() || '',
        campus: row[3]?.toString().trim() || '',
        membership_status: membershipStatus,
        end_date: endDate,
        last_updated: new Date().toISOString()
      };
      
      // Only add if student_id and email exist (required fields)
      if (member.student_id && member.email) {
        members.push(member);
      }
    }
    
    // Cleanup
    DriveApp.getFileById(sheet.id).setTrashed(true);
    DriveApp.getFileById(fileId).setTrashed(true);
    
    return members;
    
  } catch (error) {
    // Cleanup on error
    try {
      DriveApp.getFileById(fileId).setTrashed(true);
    } catch (e) {}
    throw error;
  }
}

function syncToSupabase(members) {
  const result = { success: 0, failed: 0, errors: [] };
  
  // Process in batches of 50
  const batchSize = 50;
  for (let i = 0; i < members.length; i += batchSize) {
    const batch = members.slice(i, i + batchSize);
    
    try {
      upsertBatchToSupabase(batch);
      result.success += batch.length;
    } catch (error) {
      result.failed += batch.length;
      result.errors.push({
        batch: i / batchSize + 1,
        error: error.toString()
      });
      Logger.log(`Batch ${i / batchSize + 1} failed: ${error}`);
    }
  }
  
  return result;
}

function upsertBatchToSupabase(members) {
  const url = `${CONFIG.SUPABASE_URL}/rest/v1/${CONFIG.TABLE_NAME}`;
  
  const options = {
    method: 'post',
    headers: {
      'apikey': CONFIG.SUPABASE_KEY,
      'Authorization': `Bearer ${CONFIG.SUPABASE_KEY}`,
      'Content-Type': 'application/json',
      'Prefer': 'resolution=merge-duplicates'
    },
    payload: JSON.stringify(members),
    muteHttpExceptions: true
  };
  
  const response = UrlFetchApp.fetch(url, options);
  const statusCode = response.getResponseCode();
  
  if (statusCode !== 201 && statusCode !== 200) {
    throw new Error(`Supabase error: ${statusCode} - ${response.getContentText()}`);
  }
}

function formatDate(dateValue) {
  if (!dateValue) return null;
  
  try {
    let date;
    
    // Handle string format DD-MM-YYYY (e.g., "02-12-2024")
    if (typeof dateValue === 'string') {
      const parts = dateValue.trim().split('-');
      if (parts.length === 3) {
        // parts[0] = day, parts[1] = month, parts[2] = year
        const day = parseInt(parts[0], 10);
        const month = parseInt(parts[1], 10) - 1; // JS months are 0-indexed
        const year = parseInt(parts[2], 10);
        date = new Date(year, month, day);
      } else {
        date = new Date(dateValue);
      }
    } 
    // Handle Date object
    else if (dateValue instanceof Date) {
      date = dateValue;
    } 
    // Handle Excel serial date number
    else if (typeof dateValue === 'number') {
      date = new Date((dateValue - 25569) * 86400 * 1000);
    } 
    else {
      return null;
    }
    
    // Validate date
    if (isNaN(date.getTime())) {
      Logger.log('Invalid date: ' + dateValue);
      return null;
    }
    
    return date.toISOString().split('T')[0]; // YYYY-MM-DD format
  } catch (error) {
    Logger.log('Date parsing error for value "' + dateValue + '": ' + error);
    return null;
  }
}

function sendErrorNotification(error) {
  Logger.log('!!! FAILED SYNC NOTIFICATION !!!');
  Logger.log(`The weekly membership sync encountered an error: ${error.toString()}`);
  Logger.log('Please review the execution logs for full details and stack trace.');
}

// SETUP FUNCTIONS (Run once)
function setupTrigger() {
  // Delete existing triggers
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'processWeeklyMembershipReport') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  
  // Create new weekly trigger (runs every Monday at 9 AM)
  ScriptApp.newTrigger('processWeeklyMembershipReport')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(9)
    .create();
  
  Logger.log('Trigger setup complete');
}

// Test function - run this first to verify everything works
function testRun() {
  processWeeklyMembershipReport();
}

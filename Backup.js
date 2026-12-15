// ============================================================================
// AUTOMATIC SPREADSHEET BACKUP SYSTEM WITH DEDICATED BACKUP FOLDER
// ============================================================================

/**
 * Main function to create daily backup
 * This function is triggered daily at 4:00 AM
 */
function createDailyBackup() {
  try {
    Logger.log('Starting backup process...');
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const originalFileId = ss.getId();
    const originalFileName = ss.getName();
    
    // Create backup
    const backupFile = createBackupCopy(originalFileId, originalFileName);
    
    // Log the backup
    logBackup(backupFile);
    
    // Clean up old backups (keep only 10 most recent)
    cleanupOldBackups(originalFileId);
    
    Logger.log('Backup process completed successfully');
    
  } catch (error) {
    Logger.log('ERROR in createDailyBackup: ' + error.toString());
    throw error;
  }
}

/**
 * Gets or creates the backup folder in the parent directory
 * @param {string} fileId - Original spreadsheet ID
 * @return {Folder} Backup folder object
 */
function getOrCreateBackupFolder(fileId) {
  try {
    const file = DriveApp.getFileById(fileId);
    const parentFolders = file.getParents();
    
    // Get the first parent folder (spreadsheets typically have one parent)
    const parentFolder = parentFolders.hasNext() ? parentFolders.next() : DriveApp.getRootFolder();
    
    const backupFolderName = 'Backup '+ file.getName();
    
    // Check if backup folder already exists
    const existingFolders = parentFolder.getFoldersByName(backupFolderName);
    
    if (existingFolders.hasNext()) {
      const backupFolder = existingFolders.next();
      Logger.log('Using existing backup folder: ' + backupFolder.getName());
      return backupFolder;
    } else {
      // Create new backup folder
      const newBackupFolder = parentFolder.createFolder(backupFolderName);
      Logger.log('Created new backup folder: ' + backupFolderName);
      return newBackupFolder;
    }
    
  } catch (error) {
    Logger.log('ERROR in getOrCreateBackupFolder: ' + error.toString());
    throw error;
  }
}

/**
 * Creates a copy of the spreadsheet with formatted name in backup folder
 * @param {string} fileId - Original spreadsheet ID
 * @param {string} fileName - Original spreadsheet name
 * @return {Object} Backup file object with name and URL
 */
function createBackupCopy(fileId, fileName) {
  try {
    const file = DriveApp.getFileById(fileId);
    const dateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const backupName = `Backup - ${fileName} - ${dateStr}`;
    
    // Get or create the backup folder
    const backupFolder = getOrCreateBackupFolder(fileId);
    
    // Create the backup copy
    const backupFile = file.makeCopy(backupName);
    
    // Move the backup file to the backup folder
    backupFile.moveTo(backupFolder);
    
    Logger.log('Backup created in folder: ' + backupName);
    
    return {
      name: backupName,
      url: backupFile.getUrl(),
      id: backupFile.getId(),
      date: new Date()
    };
    
  } catch (error) {
    Logger.log('ERROR in createBackupCopy: ' + error.toString());
    throw error;
  }
}

/**
 * Logs backup information to the Backups sheet
 * @param {Object} backupFile - Backup file information
 */
function logBackup(backupFile) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let backupSheet = ss.getSheetByName('Backups');
    
    // Create Backups sheet if it doesn't exist
    if (!backupSheet) {
      backupSheet = ss.insertSheet('Backups');
      backupSheet.appendRow(['Date', 'File Name', 'File URL']);
      backupSheet.getRange('A1:C1').setFontWeight('bold');
      Logger.log('Backups sheet created');
    }
    
    // Add new backup entry
    backupSheet.appendRow([
      backupFile.date,
      backupFile.name,
      backupFile.url
    ]);
    
    Logger.log('Backup logged to Backups sheet');
    
  } catch (error) {
    Logger.log('ERROR in logBackup: ' + error.toString());
    throw error;
  }
}

/**
 * Removes backups older than the 10 most recent
 * @param {string} originalFileId - ID of the original spreadsheet (to prevent deletion)
 */
function cleanupOldBackups(originalFileId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const backupSheet = ss.getSheetByName('Backups');
    
    if (!backupSheet) {
      Logger.log('No Backups sheet found, skipping cleanup');
      return;
    }
    
    const lastRow = backupSheet.getLastRow();
    
    // If there are 10 or fewer backups (including header), no cleanup needed
    if (lastRow <= 11) {
      Logger.log('Total backups: ' + (lastRow - 1) + ' (no cleanup needed)');
      return;
    }
    
    // Get all backup data (excluding header)
    const data = backupSheet.getRange(2, 1, lastRow - 1, 3).getValues();
    
    // Sort by date (newest first)
    data.sort((a, b) => b[0] - a[0]);
    
    // Get backups to delete (everything after the 10th)
    const backupsToDelete = data.slice(10);
    
    Logger.log('Deleting ' + backupsToDelete.length + ' old backup(s)...');
    
    // Delete old backup files and their log entries
    backupsToDelete.forEach(backup => {
      const backupUrl = backup[2];
      const backupFileName = backup[1];
      
      try {
        // Extract file ID from URL
        const fileId = extractFileIdFromUrl(backupUrl);
        
        // Safety check: Never delete the original spreadsheet
        if (fileId === originalFileId) {
          Logger.log('SAFETY: Skipping original file - ' + backupFileName);
          return;
        }
        
        // Delete the backup file from Drive
        const file = DriveApp.getFileById(fileId);
        file.setTrashed(true);
        Logger.log('Deleted backup file: ' + backupFileName);
        
      } catch (error) {
        Logger.log('WARNING: Could not delete file ' + backupFileName + ': ' + error.toString());
      }
    });
    
    // Rebuild the Backups sheet with only the 10 most recent
    backupSheet.clear();
    backupSheet.appendRow(['Date', 'File Name', 'File URL']);
    backupSheet.getRange('A1:C1').setFontWeight('bold');
    
    // Add the 10 most recent backups
    const recentBackups = data.slice(0, 10);
    recentBackups.forEach(backup => {
      backupSheet.appendRow(backup);
    });
    
    Logger.log('Cleanup completed. Kept ' + recentBackups.length + ' most recent backups');
    
  } catch (error) {
    Logger.log('ERROR in cleanupOldBackups: ' + error.toString());
    throw error;
  }
}

/**
 * Extracts file ID from Google Drive URL
 * @param {string} url - Google Drive file URL
 * @return {string} File ID
 */
function extractFileIdFromUrl(url) {
  const match = url.match(/[-\w]{25,}/);
  return match ? match[0] : null;
}

/**
 * Sets up daily trigger at 4:00 AM if it doesn't already exist
 * Run this function once manually to initialize the trigger
 */
function setupDailyTrigger() {
  try {
    // Check if trigger already exists
    const triggers = ScriptApp.getProjectTriggers();
    const existingTrigger = triggers.find(trigger => 
      trigger.getHandlerFunction() === 'createDailyBackup'
    );
    
    if (existingTrigger) {
      Logger.log('Daily trigger already exists');
      return;
    }
    
    // Create new daily trigger at 4:00 AM
    ScriptApp.newTrigger('createDailyBackup')
      .timeBased()
      .atHour(4)
      .everyDays(1)
      .create();
    
    Logger.log('Daily trigger created successfully (runs at 4:00 AM)');
    
  } catch (error) {
    Logger.log('ERROR in setupDailyTrigger: ' + error.toString());
    throw error;
  }
}

/**
 * Removes the daily backup trigger
 * Use this to stop automatic backups
 */
function removeDailyTrigger() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    
    triggers.forEach(trigger => {
      if (trigger.getHandlerFunction() === 'createDailyBackup') {
        ScriptApp.deleteTrigger(trigger);
        Logger.log('Daily trigger removed');
      }
    });
    
  } catch (error) {
    Logger.log('ERROR in removeDailyTrigger: ' + error.toString());
    throw error;
  }
}

/**
 * Manual test function - creates a backup immediately
 * Use this to test the backup process
 */
function testBackupNow() {
  createDailyBackup();
}
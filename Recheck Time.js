function getTimes(){
  getCheckInTime();
  getCheckOutTime();
}

function getCheckOutTime(){
  var ss = SpreadsheetApp.getActiveSpreadsheet()
  SpreadsheetApp.flush();
  var sheet = ss.getSheetByName('Attendance');
  var data = sheet.getDataRange().getValues();
  for(i=1;i<data.length;i++){
    if(data[i][5] == "" && data[i][8]!=""){
      var result = getFileCreationDateFromUrl(data[i][8]);
      sheet.getRange(i+1,6).setValue(result.createdDate);
    }
  }
}

function getCheckInTime(){
  var ss = SpreadsheetApp.getActiveSpreadsheet()
  SpreadsheetApp.flush();
  var sheet = ss.getSheetByName('Attendance');
  var data = sheet.getDataRange().getValues();
  for(i=1;i<data.length;i++){
    if(data[i][1] == "" && data[i][4]!=""){
      var result = getFileCreationDateFromUrl(data[i][4]);
      sheet.getRange(i+1,2).setValue(result.createdDate);
    }
  }
}


/**
 * Get file creation date and time from Google Drive file URL
 * Works with various Google Drive URL formats
 */

// Method 1: Extract file ID from URL and get creation date
function getFileCreationDateFromUrl(fileUrl) {
  try {
    // Extract file ID from various Google Drive URL formats
    const fileId = extractFileIdFromUrl(fileUrl);
    
    if (!fileId) {
      throw new Error('Could not extract file ID from URL');
    }
    
    // Get file information using Drive API
    const file = DriveApp.getFileById(fileId);
    
    const fileInfo = {
      id: fileId,
      name: file.getName(),
      url: fileUrl,
      createdDate: file.getDateCreated(),
      lastModified: file.getLastUpdated(),
      owner: file.getOwner().getEmail(),
      size: file.getSize(),
      mimeType: file.getBlob().getContentType()
    };
    
    console.log('File Creation Information:');
    console.log(`Name: ${fileInfo.name}`);
    console.log(`Created: ${fileInfo.createdDate}`);
    console.log(`Last Modified: ${fileInfo.lastModified}`);
    console.log(`Owner: ${fileInfo.owner}`);
    console.log(`Size: ${fileInfo.size} bytes`);
    
    return fileInfo;
    
  } catch (error) {
    console.error('Error getting file information:', error.message);
    return null;
  }
}

// Method 2: Using Advanced Drive API for more detailed information
function getDetailedFileInfoFromUrl(fileUrl) {
  try {
    const fileId = extractFileIdFromUrl(fileUrl);
    
    if (!fileId) {
      throw new Error('Could not extract file ID from URL');
    }
    
    // Use Advanced Drive API for more detailed information
    const file = Drive.Files.get(fileId, {
      fields: 'id,name,createdTime,modifiedTime,owners,size,mimeType,parents,webViewLink,permissions'
    });
    
    const detailedInfo = {
      id: file.id,
      name: file.name,
      url: fileUrl,
      createdTime: new Date(file.createdTime),
      modifiedTime: new Date(file.modifiedTime),
      owners: file.owners ? file.owners.map(owner => owner.emailAddress) : [],
      size: file.size,
      mimeType: file.mimeType,
      parents: file.parents || [],
      webViewLink: file.webViewLink
    };
    
    console.log('Detailed File Information:');
    console.log(`Name: ${detailedInfo.name}`);
    console.log(`Created: ${detailedInfo.createdTime}`);
    console.log(`Modified: ${detailedInfo.modifiedTime}`);
    console.log(`Owners: ${detailedInfo.owners.join(', ')}`);
    console.log(`MIME Type: ${detailedInfo.mimeType}`);
    
    return detailedInfo;
    
  } catch (error) {
    console.error('Error getting detailed file information:', error.message);
    console.log('Make sure Drive API is enabled in your Google Apps Script project');
    return null;
  }
}

// Helper function to extract file ID from various Google Drive URL formats
function extractFileIdFromUrl(url) {
  // Remove any trailing whitespace
  url = url.trim();
  
  // Various Google Drive URL patterns
  const patterns = [
    // Standard sharing URL: https://drive.google.com/file/d/FILE_ID/view
    /\/file\/d\/([a-zA-Z0-9-_]+)/,
    
    // Open URL: https://drive.google.com/open?id=FILE_ID
    /[?&]id=([a-zA-Z0-9-_]+)/,
    
    // Direct link: https://drive.google.com/uc?id=FILE_ID
    /uc\?id=([a-zA-Z0-9-_]+)/,
    
    // Folder view: https://drive.google.com/drive/folders/FOLDER_ID
    /\/folders\/([a-zA-Z0-9-_]+)/,
    
    // Edit URL for Google Docs/Sheets/Slides: https://docs.google.com/document/d/FILE_ID/edit
    /\/document\/d\/([a-zA-Z0-9-_]+)/,
    /\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/,
    /\/presentation\/d\/([a-zA-Z0-9-_]+)/,
    
    // If it's just a file ID
    /^([a-zA-Z0-9-_]+)$/
  ];
  
  for (const pattern of patterns) {
    const match = url.match(pattern);
    if (match) {
      return match[1];
    }
  }
  
  return null;
}

// Method 3: Batch processing multiple URLs
function getMultipleFileCreationDates(urlArray) {
  const results = [];
  
  urlArray.forEach((url, index) => {
    console.log(`Processing file ${index + 1}/${urlArray.length}...`);
    
    try {
      const fileInfo = getFileCreationDateFromUrl(url);
      if (fileInfo) {
        results.push(fileInfo);
      } else {
        results.push({
          url: url,
          error: 'Could not retrieve file information'
        });
      }
    } catch (error) {
      results.push({
        url: url,
        error: error.message
      });
    }
    
    // Add small delay to avoid hitting rate limits
    if (index < urlArray.length - 1) {
      Utilities.sleep(100);
    }
  });
  
  return results;
}

// Method 4: Get creation date and format it nicely
function getFormattedCreationDate(fileUrl, format = 'full') {
  const fileInfo = getFileCreationDateFromUrl(fileUrl);
  
  if (!fileInfo) {
    return 'Unable to retrieve creation date';
  }
  
  const createdDate = fileInfo.createdDate;
  
  switch (format) {
    case 'date':
      return createdDate.toDateString();
    case 'time':
      return createdDate.toTimeString();
    case 'iso':
      return createdDate.toISOString();
    case 'locale':
      return createdDate.toLocaleString();
    case 'custom':
      return `${createdDate.getFullYear()}-${(createdDate.getMonth() + 1).toString().padStart(2, '0')}-${createdDate.getDate().toString().padStart(2, '0')} ${createdDate.getHours().toString().padStart(2, '0')}:${createdDate.getMinutes().toString().padStart(2, '0')}`;
    default:
      return createdDate.toString();
  }
}

// Method 5: Check if user has access to the file
function checkFileAccess(fileUrl) {
  try {
    const fileId = extractFileIdFromUrl(fileUrl);
    
    if (!fileId) {
      return { hasAccess: false, error: 'Invalid file URL' };
    }
    
    const file = DriveApp.getFileById(fileId);
    
    return {
      hasAccess: true,
      fileName: file.getName(),
      createdDate: file.getDateCreated(),
      canEdit: file.isWriterOrEditor(),
      isOwner: file.getOwner().getEmail() === Session.getActiveUser().getEmail()
    };
    
  } catch (error) {
    return {
      hasAccess: false,
      error: error.message
    };
  }
}

// Utility function to validate Google Drive URL
function isValidGoogleDriveUrl(url) {
  const googleDrivePatterns = [
    /^https:\/\/drive\.google\.com/,
    /^https:\/\/docs\.google\.com/,
    /^https:\/\/sheets\.google\.com/,
    /^https:\/\/slides\.google\.com/
  ];
  
  return googleDrivePatterns.some(pattern => pattern.test(url));
}

// Example usage functions
function exampleUsage() {
  // Example file URL (replace with your actual file URL)
  const fileUrl = 'https://drive.google.com/file/d/1ABC123def456GHI789jkl/view?usp=sharing';
  
  // Method 1: Basic file info
  const basicInfo = getFileCreationDateFromUrl(fileUrl);
  
  // Method 2: Detailed info (requires Drive API)
  const detailedInfo = getDetailedFileInfoFromUrl(fileUrl);
  
  // Method 3: Formatted date
  const formattedDate = getFormattedCreationDate(fileUrl, 'custom');
  console.log(`Formatted creation date: ${formattedDate}`);
  
  // Method 4: Check access
  const accessInfo = checkFileAccess(fileUrl);
  console.log('Access info:', accessInfo);
  
  return { basicInfo, detailedInfo, formattedDate, accessInfo };
}

// Quick one-liner function
function quickGetCreationDate(fileUrl) {
  const fileInfo = getFileCreationDateFromUrl(fileUrl);
  return fileInfo ? fileInfo.createdDate : null;
}

// Process multiple URLs at once
function exampleBatchProcessing() {
  const urls = [
    'https://drive.google.com/file/d/1ABC123def456GHI789jkl/view',
    'https://docs.google.com/spreadsheets/d/1XYZ987uvw654RST321nop/edit',
    'https://drive.google.com/open?id=1DEF456ghi789JKL012mno'
  ];
  
  const results = getMultipleFileCreationDates(urls);
  
  results.forEach((result, index) => {
    console.log(`\nFile ${index + 1}:`);
    if (result.error) {
      console.log(`Error: ${result.error}`);
    } else {
      console.log(`Name: ${result.name}`);
      console.log(`Created: ${result.createdDate}`);
    }
  });
  
  return results;
}
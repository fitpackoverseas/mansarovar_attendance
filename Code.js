function onOpen(){
  SpreadsheetApp.getUi().createMenu('4Byte Menu')
  .addItem('Correct Formula','correctFormula')
  .addToUi();
}


function correctFormula(){
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ad = ss.getSheetByName('All Data');
  ad.getRange('A2').setFormula('={QUERY(Archive!$A$2:$N,"Select * where A is not null",0);QUERY(Attendance!$A$2:$N,"Select * where A is not null",0)}')
}

// Google Apps Script Code
function doGet() {
  var userId = ScriptApp.getScriptId();
  var ls = SpreadsheetApp.openById("1Pv9tmSugGwznA_V6WFUNGkgktGdnp3XDe1cYLSb7OUs").getSheetByName("Lifetime");
  var type = ls.getRange(2,1,ls.getLastRow(),4).getValues();
  var users = type.map(function(item){
    return item[0];
  });
  if(users.indexOf(userId)==-1){
    return Logger.log("User not registered with 4 Byte Solutions\nContact: +9194610096522 for support")
  }
  return HtmlService.createHtmlOutputFromFile('Index').setTitle("MS Attendance System");
}

function checkLogin(userId, password) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Users");
  
  // Get specific columns instead of entire data range
  var userIdRange = sheet.getRange(2, 2, sheet.getLastRow() - 1, 1).getValues(); // Column B, starting from row 2
  var userIndex = -1;
  
  // Use faster binary-like search if data is sorted by userId (example assumes it might not be)
  for (var i = 0; i < userIdRange.length; i++) {
    if (userIdRange[i][0] === userId) { // Strict equality for faster comparison
      userIndex = i;
      break;
    }
  }
  
  // Only get password and name if user exists
  if (userIndex !== -1) {
    // Get only the specific cell for password instead of fetching all passwords
    var passwordCell = sheet.getRange(userIndex + 2, 3).getValue(); // Column C, adjusted for row
    
    if (passwordCell === password) { // Strict equality
      var nameCell = sheet.getRange(userIndex + 2, 1).getValue(); // Column A, adjusted for row
      return { status: 'success', userName: nameCell };
    }
  }
  
  return { status: 'fail' };
}

function checkLogin2(userId, password) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Users");
  var data = sheet.getDataRange().getValues();
  
  for (var i = 1; i < data.length; i++) {
    if (data[i][1] == userId && data[i][2] == password) {
      return { status: 'success', userName: data[i][0] };
    }
  }
  return { status: 'fail' };
}

function submitAttendanceAdvanced(userName, checkType, location, imageData) {
  if (!location) return "Error: Please Turn ON your Location";
  
  const cache = CacheService.getScriptCache();
  const isCheckIn = checkType === "Check-In";
  const timestamp = new Date();
  
  // Use cache to store user status
  const cacheKey = `attendance_${userName}`;
  let userStatus = cache.get(cacheKey);
  
  // Check user status from cache
  if (isCheckIn && userStatus === "checked_in") {
    return "Error: Please Check-Out First";
  } else if (!isCheckIn && userStatus !== "checked_in") {
    return "Error: Please Check In first";
  }
  
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settingsSheet = ss.getSheetByName("Settings");
    const attendanceSheet = ss.getSheetByName("Attendance");
    
    // Batch read settings
    const template = Notifications.getColumnNamedValues(settingsSheet.getDataRange().getValues());
    const folder = DriveApp.getFolderById(Notifications.getIdFromUrl(template["folder"]));
    
    // Process location in parallel with image upload
    const address = getAddressFromText(location);
    
    // Prepare image
    const fileName = `${userName} ${checkType} ${Utilities.formatDate(timestamp, "GMT+5:30", "yyyy-MM-dd HH:mm:ss")}.jpg`;
    const blob = Utilities.newBlob(Utilities.base64Decode(imageData), 'image/jpeg', fileName);
    const file = folder.createFile(blob);
    const imageUrl = file.getUrl();
    
    if (isCheckIn) {
      // For check-in: just append and update cache
      attendanceSheet.appendRow([userName, timestamp, location, address, imageUrl]);
      cache.put(cacheKey, "checked_in", 21600); // Cache for 6 hours
    } else {
      // For check-out: find row and update cache
      const data = attendanceSheet.getDataRange().getValues();
      
      for (let i = data.length - 1; i >= 0; i--) {
        if (data[i][0] === userName && data[i][5] === "") {
          attendanceSheet.getRange(i + 1, 6, 1, 4).setValues([[timestamp, location, address, imageUrl]]);
          cache.remove(cacheKey); // Remove from cache after checkout
          break;
        }
      }
    }
    
    return 'Attendance recorded successfully!';
  } catch (error) {
    return 'Error submitting attendance: ' + error.message;
  }
}

/*function submitAttendance(userName, checkType, location, imageData) {
  if (!location) return "Error: Please Turn ON your Location";

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settingsSheet = ss.getSheetByName("Settings");
  var attendanceSheet = ss.getSheetByName("Attendance");
  
  var template = Notifications.getColumnNamedValues(settingsSheet.getDataRange().getValues());
  var folder = DriveApp.getFolderById(Notifications.getIdFromUrl(template["folder"]));

  var timestamp = new Date();
  var address = getAddressFromText(location);

  // Get all attendance data in one go
  var values = attendanceSheet.getDataRange().getValues();
  var names = values.map(row => row[0]); // Extract user names

  var lastIndex = names.lastIndexOf(userName);

  var isCheckIn = (checkType === "Check-In");
  var isNewEntry = (lastIndex === -1 || values[lastIndex][5] !== ""); // Checking if last check-in is completed

  if (isCheckIn && !isNewEntry) return "Error: Please Check-Out First";
  if (!isCheckIn && isNewEntry) return "Error: Please Check In first";

  try {
    var fileName = `${userName} ${checkType} ${Utilities.formatDate(timestamp, "GMT+5:30", "yyyy-MM-dd HH:mm:ss")}.jpg`;
    var blob = Utilities.newBlob(Utilities.base64Decode(imageData), 'image/jpeg', fileName);
    var file = folder.createFile(blob);
    var imageUrl = file.getUrl();
    Logger.log(timestamp)
    if (isCheckIn) {
      if((timestamp.getHours()<=8 && timestamp.getMinutes()<59) || (timestamp.getHours()>=19)){
        var message = 'OT '+`${checkType}: ${Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy HH:mm:ss")}\n${userName}\n${address}`;
        Notifications.sendWhatsAppGroup(template["WA_User_Id"], template["WA_Password"], template["wa_to"], message, imageUrl)
      }
      else if((timestamp.getHours()==9 && timestamp.getMinutes()>45) || (timestamp.getHours()>9 && timestamp.getHours()<19)){
        var message = 'Late '+`${checkType}: ${Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy HH:mm:ss")}\n${userName}\n${address}`;
        Notifications.sendWhatsAppGroup(template["WA_User_Id"], template["WA_Password"], template["wa_to"], message, imageUrl)
        //Logger.log(message)
      }
      attendanceSheet.appendRow([userName, timestamp, location, address, imageUrl]);
    } else {
      if((timestamp.getHours()>=19) || (timestamp.getHours()<=8 && timestamp.getMinutes()<59)){
        var message = 'OT '+`${checkType}: ${Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy HH:mm:ss")}\n${userName}\n${address}`;
        Notifications.sendWhatsAppGroup(template["WA_User_Id"], template["WA_Password"], template["wa_to"], message, imageUrl)
      }
      else if((timestamp.getHours()==18 && timestamp.getMinutes()<15) || timestamp.getHours()<18){
        var message = 'Early '+`${checkType}: ${Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy HH:mm:ss")}\n${userName}\n${address}`;
        Notifications.sendWhatsAppGroup(template["WA_User_Id"], template["WA_Password"], template["wa_to"], message, imageUrl)
      }
      attendanceSheet.getRange(lastIndex + 1, 6, 1, 4).setValues([[timestamp, location, address, imageUrl]]);
    }

    /*if (template["enable_whatsapp"]) {
      var message = `${checkType}: ${Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy HH:mm:ss")}\n${userName}\n${address}`;
      Notifications.sendWhatsAppGroup(template["WA_User_Id"], template["WA_Password"], template["wa_to"], message, imageUrl);
    }

    return 'Attendance recorded successfully!';
  } catch (error) {
    return 'Error submitting attendance: ' + error.message;
  }
}*/

function submitAttendance(userName, checkType, location, imageData) {
  if (!location) return "Error: Please Turn ON your Location";

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settingsSheet = ss.getSheetByName("Settings");
  var attendanceSheet = ss.getSheetByName("Attendance");
  
  var template = Notifications.getColumnNamedValues(settingsSheet.getDataRange().getValues());
  var folder = DriveApp.getFolderById(Notifications.getIdFromUrl(template["folder"]));

  var timestamp = new Date();
  var address = getAddressFromText(location);

  // Get all attendance data in one go
  var values = attendanceSheet.getDataRange().getValues();
  var names = values.map(row => row[0]); // Extract user names

  var lastIndex = names.lastIndexOf(userName);

  var isCheckIn = (checkType === "Check-In");
  var isNewEntry = (lastIndex === -1 || values[lastIndex][5] !== ""); // Checking if last check-in is completed

  if (isCheckIn && !isNewEntry) return "Error: Please Check-Out First";
  if (!isCheckIn && isNewEntry) return "Error: Please Check In first";

  try {
    var fileName = `${userName} ${checkType} ${Utilities.formatDate(timestamp, "GMT+5:30", "yyyy-MM-dd HH:mm:ss")}.jpg`;
    var blob = Utilities.newBlob(Utilities.base64Decode(imageData), 'image/jpeg', fileName);
    var file = folder.createFile(blob);
    var imageUrl = file.getUrl();
    
    var hour = timestamp.getHours();
    var minute = timestamp.getMinutes();
    
    if (isCheckIn) {
      // OT: Before 9:00 AM or After 7:00 PM
      if (hour < 9 || hour >= 19) {
        var message = 'OT ' + `${checkType}: ${Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy HH:mm:ss")}\n${userName}\n${address}`;
        Notifications.sendWhatsAppGroup(template["WA_User_Id"], template["WA_Password"], template["wa_to"], message, imageUrl);
      }
      // Late: After 9:45 AM and Before 6:30 PM
      else if ((hour > 9 || (hour == 9 && minute > 45)) && (hour < 18 || (hour == 18 && minute < 30))) {
        var message = 'Late ' + `${checkType}: ${Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy HH:mm:ss")}\n${userName}\n${address}`;
        Notifications.sendWhatsAppGroup(template["WA_User_Id"], template["WA_Password"], template["wa_to"], message, imageUrl);
      }
      // Normal check-in (9:00 AM - 9:45 AM or 6:30 PM - 7:00 PM): No message sent
      else {
        var message = `${checkType}: ${Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy HH:mm:ss")}\n${userName}\n${address}`;
        Notifications.sendWhatsAppGroup(template["WA_User_Id"], template["WA_Password"], template["wa_to"], message, imageUrl);
      }
      attendanceSheet.appendRow([userName, timestamp, location, address, imageUrl]);
      
    } else {
      // OT: Before 9:00 AM or After 7:00 PM
      if (hour < 9 || hour >= 19) {
        var message = 'OT ' + `${checkType}: ${Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy HH:mm:ss")}\n${userName}\n${address}`;
        Notifications.sendWhatsAppGroup(template["WA_User_Id"], template["WA_Password"], template["wa_to"], message, imageUrl);
      }
      // Early: Before 6:15 PM and After 9:30 AM
      else if ((hour > 9 || (hour == 9 && minute >= 30)) && (hour < 18 || (hour == 18 && minute < 15))) {
        var message = 'Early ' + `${checkType}: ${Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy HH:mm:ss")}\n${userName}\n${address}`;
        Notifications.sendWhatsAppGroup(template["WA_User_Id"], template["WA_Password"], template["wa_to"], message, imageUrl);
      }
      // Normal check-out (9:00 AM - 9:30 AM or 6:15 PM - 7:00 PM): No message sent
      else {
        var message = `${checkType}: ${Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy HH:mm:ss")}\n${userName}\n${address}`;
        Notifications.sendWhatsAppGroup(template["WA_User_Id"], template["WA_Password"], template["wa_to"], message, imageUrl);
      }
      attendanceSheet.getRange(lastIndex + 1, 6, 1, 4).setValues([[timestamp, location, address, imageUrl]]);
    }

    return 'Attendance recorded successfully!';
  } catch (error) {
    return 'Error submitting attendance: ' + error.message;
  }
}

function getAddressFromText(locationText) {
  try {
    var matches = locationText.match(/Lat:\s*([-?\d.]+),\s*Lng:\s*([-?\d.]+)/);
    if (!matches) return "Invalid location format";

    var lat = parseFloat(matches[1]), lng = parseFloat(matches[2]);
    var response = Maps.newGeocoder().reverseGeocode(lat, lng);
    
    return response.results.length ? response.results[0].formatted_address : "Address not found";
  } catch (error) {
    return "Error fetching address: " + error.message;
  }
}

function submitLeaveApplication(userName, fromDate, toDate, reason) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Leave Applications");
  if (!sheet) {
    sheet = SpreadsheetApp.getActiveSpreadsheet().insertSheet("Leave Applications");
    sheet.appendRow(["Application Number", "Timestamp", "User Name", "From Date", "To Date", "Reason", "No. of Days"]);
  }

  //var user = Session.getActiveUser().getEmail(); // Get user email (Modify if needed)
  var timestamp = new Date();

  var lastRow = sheet.getLastRow();
  var lastAppNumber = lastRow > 1 ? sheet.getRange(lastRow, 1).getValue() : 0;
  var appNumber = lastAppNumber + 1;

  var fromDateObj = new Date(fromDate);
  var toDateObj = new Date(toDate);
  var diffTime = Math.abs(toDateObj - fromDateObj);
  var noOfDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24)) + 1; // Including both days

  sheet.appendRow([appNumber, timestamp, userName, fromDate, toDate, reason, noOfDays]);

  return "Leave application submitted successfully!";
}

function archiveOlderData() {
  getTimes();
  Utilities.sleep(5000)
  SpreadsheetApp.flush();
  // Access the spreadsheet and sheets
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var attendanceSheet = ss.getSheetByName("Attendance");
  var archiveSheet = ss.getSheetByName("Archive");
  
  // Get all data from Attendance sheet
  var attendanceData = attendanceSheet.getDataRange().getValues();
  var headers = attendanceData[0];
  
  // Calculate date cutoff (yesterday's start)
  var today = new Date();
  var yesterday = new Date(today);
  yesterday.setDate(today.getDate() - 2);
  yesterday.setHours(0, 0, 0, 0); // Start of yesterday
  
  Logger.log("Archive cutoff date: " + yesterday + " (anything before this date will be archived)");
  
  // Find the last row index that needs to be archived
  var lastArchiveRowIndex = -1;
  
  // Check each row (skip header row) to find last row with old data
  for (var i = 1; i < attendanceData.length; i++) {
    var row = attendanceData[i];
    var dateValue = row[1]; // Column B (index 1)
    
    // Check if it's a valid date and is BEFORE yesterday
    if (dateValue instanceof Date && !isNaN(dateValue) && dateValue < yesterday) {
      lastArchiveRowIndex = i;
    }
  }
  
  // If we found rows to archive
  if (lastArchiveRowIndex >= 1) {
    var numRowsToArchive = lastArchiveRowIndex; // Number of rows from row 2 to lastArchiveRowIndex
    
    // Get the range of data to archive (from row 2 to lastArchiveRowIndex + 1)
    var rangeToArchive = attendanceSheet.getRange(2, 1, numRowsToArchive, headers.length);
    var dataToArchive = rangeToArchive.getValues();
    
    // Append data to Archive sheet
    if (dataToArchive.length > 0) {
      archiveSheet.getRange(archiveSheet.getLastRow() + 1, 1, dataToArchive.length, headers.length)
                 .setValues(dataToArchive);
      
      // Delete the archived rows from Attendance sheet (delete the entire range at once)
      attendanceSheet.deleteRows(2, numRowsToArchive);
      
      Logger.log("Archived " + numRowsToArchive + " rows (from row 2 to row " + (lastArchiveRowIndex + 1) + ") older than yesterday.");
    }
  } else {
    Logger.log("No data older than yesterday found to archive.");
  }
}

// Create a trigger to run this function automatically every day
function createDailyTrigger() {
  // Delete existing triggers to avoid duplicates
  var existingTriggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < existingTriggers.length; i++) {
    if (existingTriggers[i].getHandlerFunction() === "archiveOlderData") {
      ScriptApp.deleteTrigger(existingTriggers[i]);
    }
  }
  
  // Create a new trigger to run every day at 1:00 AM
  ScriptApp.newTrigger("archiveOlderData")
    .timeBased()
    .everyDays(1)
    .atHour(1)
    .create();
    
  Logger.log("Daily archive trigger set for 1:00 AM");
}

function getUserAttendanceData(userName, month, year) {
  try {
    var ss           = SpreadsheetApp.openById(SUMMARY_SS_ID);
    var allDataSheet = ss.getSheetByName("Summary");
    var usersSheet   = ss.getSheetByName("Users");

    if (!allDataSheet) {
      return { status: 'error', message: 'Summary sheet not found.', data: [], summary: {}, holidays: [] };
    }

    // ── Week-off day ──────────────────────────────────────────────────────────
    var weekOffDay = '';
    if (usersSheet) {
      var userData = usersSheet.getDataRange().getValues();
      for (var i = 1; i < userData.length; i++) {
        if (userData[i][0] === userName) {
          weekOffDay = userData[i][9] ? userData[i][9].toString().toLowerCase() : '';
          break;
        }
      }
    }

    // ── Holidays ──────────────────────────────────────────────────────────────
    // Holidays sheet: Col A = Name, Col B = Date
    var holidaysSheet = ss.getSheetByName('Holidays');
    var holidayMap    = {}; // "YYYY-M-D" -> holiday name

    if (holidaysSheet && holidaysSheet.getLastRow() > 1) {
      var holidayData = holidaysSheet.getRange(2, 1, holidaysSheet.getLastRow() - 1, 2).getValues();
      for (var h = 0; h < holidayData.length; h++) {
        var hName = holidayData[h][0];
        var hDate = holidayData[h][1];
        if (hDate instanceof Date && !isNaN(hDate.getTime())) {
          // Filter to requested month/year for efficiency
          if (hDate.getMonth() === parseInt(month) && hDate.getFullYear() === parseInt(year)) {
            var hKey = hDate.getFullYear() + '-' + hDate.getMonth() + '-' + hDate.getDate();
            holidayMap[hKey] = hName || 'Holiday';
          }
        }
      }
    }

    // Build holidays array for the frontend
    var holidaysArray = [];
    Object.keys(holidayMap).forEach(function(key) {
      var parts = key.split('-');
      holidaysArray.push({
        day:  parseInt(parts[2]),  // day of month
        name: holidayMap[key]
      });
    });

    // ── Attendance data ───────────────────────────────────────────────────────
    var data = allDataSheet.getDataRange().getValues();

    if (data.length <= 1) {
      return { status: 'success', message: 'No attendance records found',
               data: [], summary: {}, holidays: holidaysArray };
    }

    var filteredData  = [];
    var totalHours    = 0;
    var totalOTHours  = 0;
    var otDays        = 0;

    var daysInMonth = new Date(parseInt(year), parseInt(month) + 1, 0).getDate();
    var dayNames    = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];

    // ── Week-off count ────────────────────────────────────────────────────────
    var weekOffs = 0;
    if (weekOffDay) {
      for (var day = 1; day <= daysInMonth; day++) {
        var d = new Date(parseInt(year), parseInt(month), day);
        if (dayNames[d.getDay()] === weekOffDay) weekOffs++;
      }
    }

    // Track which days the employee was present (set of day-of-month numbers)
    var presentDays = {};

    for (var i = 1; i < data.length; i++) {
      var row             = data[i];
      var name            = row[0];
      var checkInDateTime = row[3];
      var checkOutDateTime= row[4];
      var duration        = row[2];

      if (name !== userName) continue;
      if (!checkInDateTime || !(checkInDateTime instanceof Date)) continue;

      if (checkInDateTime.getMonth() === parseInt(month) &&
          checkInDateTime.getFullYear() === parseInt(year)) {

        var record = {
          date:         checkInDateTime.toString(),
          checkInTime:  checkInDateTime.toString(),
          checkOutTime: checkOutDateTime ? checkOutDateTime.toString() : '',
          duration:     ((duration ? duration.toString() : '') * 24).toFixed(2)
        };

        filteredData.push(record);
        presentDays[checkInDateTime.getDate()] = true;

        var hours = parseDurationToHours(duration);
        totalHours += hours;

        var otHours = calculateOTHours(checkInDateTime, checkOutDateTime, hours);
        if (otHours > 0) {
          totalOTHours += otHours;
          otDays++;
        }
      }
    }

    // ── Leaves ────────────────────────────────────────────────────────────────
    var leavesSheet = ss.getSheetByName('Leave Data');
    var totalLeaves = 0;

    if (leavesSheet) {
      var leavesData = leavesSheet.getDataRange().getValues();
      for (var j = 1; j < leavesData.length; j++) {
        var leaveDate = leavesData[j][1];
        var leaveName = leavesData[j][2];
        if (leaveName === userName && leaveDate instanceof Date) {
          if (leaveDate.getMonth() === parseInt(month) &&
              leaveDate.getFullYear() === parseInt(year)) {
            totalLeaves++;
          }
        }
      }
    }

    // ── Holiday count on working days ─────────────────────────────────────────
    // A holiday counts as a separate category only if it falls on a working day
    // (i.e., not the employee's week-off day) AND the employee was NOT present.
    var holidaysOnWorkingDays = 0;
    holidaysArray.forEach(function(holiday) {
      var dayOfWeek = new Date(parseInt(year), parseInt(month), holiday.day).getDay();
      var isWeekOff = weekOffDay && dayNames[dayOfWeek] === weekOffDay;
      var wasPresent = presentDays[holiday.day];
      if (!isWeekOff && !wasPresent) {
        holidaysOnWorkingDays++;
      }
    });

    // ── Summary ───────────────────────────────────────────────────────────────
    var totalPresent = filteredData.length;
    var totalAbsent  = daysInMonth - totalPresent - weekOffs - holidaysOnWorkingDays - totalLeaves;
    if (totalAbsent < 0) totalAbsent = 0; // safety clamp

    var summary = {
      totalPresent:  totalPresent,
      totalAbsent:   totalAbsent,
      weekOffs:      weekOffs,
      leaves:        totalLeaves,
      holidays:      holidaysOnWorkingDays,
      totalDays:     daysInMonth,
      totalHours:    formatHoursToString((totalHours * 24).toFixed(2)),
      otHours:       formatHoursToString((totalOTHours * 24).toFixed(2)),
      otDays:        otDays
    };

    Logger.log('getUserAttendanceData: ' + filteredData.length + ' records, summary: ' + JSON.stringify(summary));

    return {
      status:      'success',
      message:     'Data fetched successfully',
      data:        filteredData,
      summary:     summary,
      holidays:    holidaysArray,
      weekOffDay:  weekOffDay
    };

  } catch (error) {
    Logger.log('Error in getUserAttendanceData: ' + error.message);
    return { status: 'error', message: 'Error fetching attendance: ' + error.message,
             data: [], summary: {}, holidays: [] };
  }
}

// Helper function to parse duration to decimal hours
function parseDurationToHours(duration) {
  if (!duration) return 0;
  
  try {
    var durationStr = duration.toString();
    var totalHours = 0;
    
    // Format: "9h 30m" or "9h" or "30m"
    var hourMatch = durationStr.match(/(\d+)h/);
    var minuteMatch = durationStr.match(/(\d+)m/);
    
    if (hourMatch) {
      totalHours += parseInt(hourMatch[1]);
    }
    if (minuteMatch) {
      totalHours += parseInt(minuteMatch[1]) / 60;
    }
    
    // Format: "9.5" (decimal hours)
    if (!hourMatch && !minuteMatch) {
      var decimalMatch = durationStr.match(/(\d+\.?\d*)/);
      if (decimalMatch) {
        totalHours = parseFloat(decimalMatch[1]);
      }
    }
    
    return totalHours;
  } catch (error) {
    return 0;
  }
}

// Helper function to calculate OT hours
function calculateOTHours(checkInTime, checkOutTime, totalHours) {
  if (!checkInTime || !checkOutTime || totalHours*24 <= 9.5) {
    return 0;
  }
  
  try {
    var checkIn = new Date(checkInTime);
    var checkOut = new Date(checkOutTime);
    
    if (isNaN(checkIn.getTime()) || isNaN(checkOut.getTime())) {
      return 0;
    }
    
    var checkInHour = checkIn.getHours();
    var checkInMinute = checkIn.getMinutes();
    var checkOutHour = checkOut.getHours();
    var checkOutMinute = checkOut.getMinutes();
    
    // Check if dates are different (worked across midnight)
    var checkInDate = new Date(checkIn.getFullYear(), checkIn.getMonth(), checkIn.getDate());
    var checkOutDate = new Date(checkOut.getFullYear(), checkOut.getMonth(), checkOut.getDate());
    var workedAcrossMidnight = checkOutDate.getTime() > checkInDate.getTime();
    
    var isEarlyCheckIn = (checkInHour < 9) || (checkInHour === 9 && checkInMinute < 29);
    var isLateCheckOut = (checkOutHour > 19) || (checkOutHour === 19 && checkOutMinute > 30);
    
    // If worked across midnight OR meets time criteria, calculate OT
    if (!isEarlyCheckIn && !isLateCheckOut && !workedAcrossMidnight) {
      return 0;
    }
    return (totalHours - 9.5/24);
  } catch (error) {
    return 0;
  }
}

// Helper function to format hours to string
function formatHoursToString(totalHours) {
  if (totalHours === 0) return "0:00";
  
  var hours = Math.floor(totalHours);
  var minutes = Math.round((totalHours - hours) * 60);
  
  return hours + ":" + (minutes < 10 ? "0" : "") + minutes;
}
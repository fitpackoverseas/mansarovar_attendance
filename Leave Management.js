// ============================================================================
// LEAVE BALANCE MANAGEMENT
// ============================================================================

var SUMMARY_SS_ID = '17xlBVErqtxnZSrC1Mq2U-cFoo1K58TrPhyjGNbMb-4s';

/**
 * Returns the current month's leave balance for a given user.
 * Called from the frontend when the attendance view loads.
 */
function getLeaveBalance(userName) {
  try {
    var ss = SpreadsheetApp.openById(SUMMARY_SS_ID);
    // Eligibility check — Column M (index 12) in Users sheet
    var usersSheetLB = ss.getSheetByName('Users');
    if (usersSheetLB) {
      var usersDataLB = usersSheetLB.getDataRange().getValues();
      for (var u = 1; u < usersDataLB.length; u++) {
        if (usersDataLB[u][0] === userName) {
          if (usersDataLB[u][12] !== 'Yes') {
            return { status: 'not_applicable' };
          }
          break;
        }
      }
    }
    var balanceSheet = ss.getSheetByName('Leave Balance');

    if (!balanceSheet) {
      return { status: 'error', message: 'Leave Balance sheet not found. Run setupLeaveManagementTriggers() first.' };
    }

    var now = new Date();
    var currentMonth = now.getMonth() + 1; // 1-12
    var currentYear  = now.getFullYear();

    var data = balanceSheet.getDataRange().getValues();

    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (row[0] === userName &&
          parseInt(row[1]) === currentYear &&
          parseInt(row[2]) === currentMonth) {
        return {
          status:    'success',
          allocated: row[3],
          used:      row[4],
          lop:       row[5],
          remaining: row[6]
        };
      }
    }

    // Row not yet created for this month — return quota as allocated, 0 used
    var quota = getMonthlyLeaveQuota();
    return {
      status:    'success',
      allocated: quota,
      used:      0,
      lop:       0,
      remaining: quota
    };

  } catch (error) {
    Logger.log('Error in getLeaveBalance: ' + error.message);
    return { status: 'error', message: error.message };
  }
}

/**
 * Reads monthly_leave_quota from the active spreadsheet's Settings sheet.
 * Falls back to 2 if the key is missing.
 */
function getMonthlyLeaveQuota() {
  try {
    var settings = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Settings');
    if (!settings) return 2;
    var data = settings.getDataRange().getValues();
    for (var i = 0; i < data.length; i++) {
      if (data[i][0] === 'monthly_leave_quota') {
        var val = parseFloat(data[i][1]); // was parseInt
        return isNaN(val) ? 2 : val;
      }
    }
    return 2;
  } catch (e) {
    return 2;
  }
}

/**
 * Runs on the 1st of every month.
 * Creates a Leave Balance row for every active employee for the new month.
 * Allocated = monthly quota + previous month's Remaining (carry-forward).
 */
function initializeMonthlyLeaveBalance() {
  try {
    var ss          = SpreadsheetApp.openById(SUMMARY_SS_ID);
    var balanceSheet = ss.getSheetByName('Leave Balance');
    var usersSheet  = ss.getSheetByName('Users');

    // Create the sheet if it doesn't exist yet
    if (!balanceSheet) {
      balanceSheet = ss.insertSheet('Leave Balance');
      balanceSheet.appendRow(['Name', 'Year', 'Month', 'Allocated', 'Used', 'LOP Days', 'Remaining']);
      balanceSheet.getRange('A1:G1').setFontWeight('bold');
      Logger.log('Leave Balance sheet created.');
    }

    if (!usersSheet) {
      Logger.log('Users sheet not found in summary spreadsheet.');
      return;
    }

    var quota    = getMonthlyLeaveQuota();
    var now      = new Date();
    var thisMonth = now.getMonth() + 1; // 1-12
    var thisYear  = now.getFullYear();

    // Previous month for carry-forward lookup
    var prevMonth = thisMonth === 1 ? 12 : thisMonth - 1;
    var prevYear  = thisMonth === 1 ? thisYear - 1 : thisYear;

    // Load existing balance data for quick lookup
    var existingData = balanceSheet.getDataRange().getValues();
    var existingKeys = {};   // "Name_Year_Month" -> row index (1-based)
    var prevBalances = {};   // "Name" -> remaining from previous month

    for (var i = 1; i < existingData.length; i++) {
      var key = existingData[i][0] + '_' + existingData[i][1] + '_' + existingData[i][2];
      existingKeys[key] = i + 1;

      // Collect previous month remaining
      if (parseInt(existingData[i][1]) === prevYear &&
          parseInt(existingData[i][2]) === prevMonth) {
        prevBalances[existingData[i][0]] = parseFloat(existingData[i][6]) || 0;
      }
    }

    // Get all employees from Users sheet (Column A = Name, skip header)
    var userData = usersSheet.getDataRange().getValues();

    for (var j = 1; j < userData.length; j++) {
      var empName = userData[j][0];
      if (!empName) continue;
      var leaveEligible = userData[j][12]; // Column M
      if (leaveEligible !== 'Yes') {
        Logger.log('Skipping ' + empName + ' — not leave eligible.');
        continue;
      }

      var newKey = empName + '_' + thisYear + '_' + thisMonth;

      // Skip if row already exists for this employee/month
      if (existingKeys[newKey]) {
        Logger.log('Balance row already exists for ' + empName + ' ' + thisYear + '/' + thisMonth);
        continue;
      }

      var carryForward = prevBalances[empName] || 0;
      var allocated    = quota + carryForward;

      balanceSheet.appendRow([empName, thisYear, thisMonth, allocated, 0, 0, allocated]);
      Logger.log('Created balance row: ' + empName + ' | ' + thisYear + '/' + thisMonth +
                 ' | Allocated: ' + allocated + ' (quota ' + quota + ' + carry ' + carryForward + ')');
    }

    Logger.log('initializeMonthlyLeaveBalance complete.');

  } catch (error) {
    Logger.log('Error in initializeMonthlyLeaveBalance: ' + error.message);
  }
}

/**
 * Runs on the last day of every month.
 * Counts each employee's actual leave days from "Leave Data" sheet for the month,
 * updates Used, calculates LOP (Used - Allocated when Used > Allocated), 
 * and sets Remaining = max(0, Allocated - Used).
 */
function processMonthEndLOP() {
  // Guard: only run on the last day of the month
  var today = new Date();
  var tomorrow = new Date(today.getFullYear(), today.getMonth(), today.getDate() + 1);
  if (tomorrow.getDate() !== 1) {
    Logger.log('processMonthEndLOP: Not the last day of month, skipping.');
    return;
  }
  try {
    var ss           = SpreadsheetApp.openById(SUMMARY_SS_ID);
    var balanceSheet = ss.getSheetByName('Leave Balance');
    var leavesSheet  = ss.getSheetByName('Leave Data');

    if (!balanceSheet) {
      Logger.log('Leave Balance sheet not found.');
      return;
    }

    var now       = new Date();
    var thisMonth = now.getMonth() + 1;
    var thisYear  = now.getFullYear();

    // Count leave days per employee for this month from Leave Data sheet
    var leaveCounts = {}; // empName -> count of leave days

    if (leavesSheet) {
      var leavesData = leavesSheet.getDataRange().getValues();
      for (var j = 1; j < leavesData.length; j++) {
        var leaveDate = leavesData[j][1]; // Column B = date
        var leaveName = leavesData[j][2]; // Column C = employee name

        if (leaveName && leaveDate instanceof Date) {
          if (leaveDate.getMonth() + 1 === thisMonth &&
              leaveDate.getFullYear() === thisYear) {
            leaveCounts[leaveName] = (leaveCounts[leaveName] || 0) + 1;
          }
        }
      }
    }

    // Update Leave Balance sheet
    var balanceData = balanceSheet.getDataRange().getValues();

    for (var i = 1; i < balanceData.length; i++) {
      var row = balanceData[i];
      if (parseInt(row[1]) !== thisYear || parseInt(row[2]) !== thisMonth) continue;

      var empName   = row[0];
      var allocated = parseFloat(row[3]) || 0;
      var used      = leaveCounts[empName] || 0;
      var lop       = Math.max(0, used - allocated);
      var remaining = Math.max(0, allocated - used);

      // Columns: A=Name B=Year C=Month D=Allocated E=Used F=LOP G=Remaining
      balanceSheet.getRange(i + 1, 5, 1, 3).setValues([[used, lop, remaining]]);
      Logger.log('Updated LOP for ' + empName + ': Used=' + used +
                 ', LOP=' + lop + ', Remaining=' + remaining);
    }

    Logger.log('processMonthEndLOP complete.');

  } catch (error) {
    Logger.log('Error in processMonthEndLOP: ' + error.message);
  }
}

/**
 * Runs on March 31st every year.
 * Sets Remaining = 0 for all rows in the current financial year so unused 
 * leaves don't carry into the new financial year.
 */
function lapseYearEndLeaves() {
  // Guard: only run on March 31
  var now = new Date();
  if (now.getMonth() !== 2 || now.getDate() !== 31) {
    Logger.log('lapseYearEndLeaves: Not March 31, skipping.');
    return;
  }
  try {
    var ss           = SpreadsheetApp.openById(SUMMARY_SS_ID);
    var balanceSheet = ss.getSheetByName('Leave Balance');

    if (!balanceSheet) {
      Logger.log('Leave Balance sheet not found.');
      return;
    }

    var thisYear = new Date().getFullYear();
    var data     = balanceSheet.getDataRange().getValues();
    var lapsed   = 0;

    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      // Lapse leaves for the current financial year (Apr of prev year to Mar of this year)
      if (parseInt(row[1]) === thisYear && parseInt(row[2]) === 3) {
        // Zero out remaining after year-end processing
        balanceSheet.getRange(i + 1, 7).setValue(0);
        lapsed++;
      }
    }

    Logger.log('lapseYearEndLeaves: Zeroed remaining for ' + lapsed + ' rows (FY end).');

  } catch (error) {
    Logger.log('Error in lapseYearEndLeaves: ' + error.message);
  }
}

/**
 * Sets up all three leave management triggers.
 * Run this ONCE manually from the Apps Script editor to activate.
 *
 * Triggers created:
 *   1. initializeMonthlyLeaveBalance — 1st of every month at 1 AM
 *   2. processMonthEndLOP           — daily at 11 PM (fires every day; 
 *                                      function itself checks if it's last day)
 *   3. lapseYearEndLeaves           — daily at 11 PM (function checks for March 31)
 */
function setupLeaveManagementTriggers() {
  var functionsToSetup = [
    'initializeMonthlyLeaveBalance',
    'processMonthEndLOP',
    'lapseYearEndLeaves'
  ];

  // Remove existing triggers for these functions first
  var existing = ScriptApp.getProjectTriggers();
  existing.forEach(function(trigger) {
    if (functionsToSetup.indexOf(trigger.getHandlerFunction()) !== -1) {
      ScriptApp.deleteTrigger(trigger);
      Logger.log('Removed existing trigger: ' + trigger.getHandlerFunction());
    }
  });

  // 1. Monthly initialisation — 1st of month at 1 AM
  ScriptApp.newTrigger('initializeMonthlyLeaveBalance')
    .timeBased()
    .onMonthDay(1)
    .atHour(1)
    .create();

  // 2. Month-end LOP processing — daily at 11 PM
  //    The function itself checks whether today is the last day of the month
  ScriptApp.newTrigger('processMonthEndLOP')
    .timeBased()
    .everyDays(1)
    .atHour(23)
    .create();

  // 3. Year-end leave lapse — daily at 11 PM
  //    The function itself checks whether today is March 31
  ScriptApp.newTrigger('lapseYearEndLeaves')
    .timeBased()
    .everyDays(1)
    .atHour(23)
    .create();

  Logger.log('All leave management triggers set up successfully.');
}
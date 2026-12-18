function sendReminderCheckIn() {
  SpreadsheetApp.flush();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var template = Notifications.getColumnNamedValues(ss.getSheetByName("Settings").getDataRange().getValues());
  if(new Date().getDay()!=0 && template["is_holiday"]=="No"){
    var rs = ss.getSheetByName("Reminders");
    var data = rs.getRange(2,1,rs.getLastRow(),6).getValues();
    if(template["reminder_notification"] == true){
      for(i=0;i<data.length;i++){
      var message = template["check in message"].replace('{Name}',data[i][0]);
        if(data[i][0]!="" && data[i][4]==false ){
          Notifications.sendWhatsApp(template["WA_User_Id"],template["WA_Password"],data[i][1],message,"https://drive.google.com/file/d/1_lZzNb3KTs-YfH397nwB51Ciua0UrZ2o/view");
          Logger.log(data[i][1]+"\n"+message)
        }
      }    
    }
  }
}

function sendReminderCheckOut() {
  SpreadsheetApp.flush();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var template = Notifications.getColumnNamedValues(ss.getSheetByName("Settings").getDataRange().getValues());
  if(new Date().getDay()!=0 && template["is_holiday"]=="No"){
    var rs = ss.getSheetByName("Reminders");
    var data = rs.getRange(2,1,rs.getLastRow(),6).getValues();
    if(template["reminder_notification"] == true){
      for(i=0;i<data.length;i++){
      var message = template["check out message"].replace('{Name}',data[i][0]);
        if(data[i][0]!="" && data[i][4]==true && data[i][5]==false ){
          //Notifications.sendWhatsApp(template["WA_User_Id"],template["WA_Password"],data[i][1],message,"");
          Logger.log(data[i][1]+"\n"+message)
        }
      }    
    }
  }
}

function autoCheckOut(){
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var template = Notifications.getColumnNamedValues(ss.getSheetByName("Settings").getDataRange().getValues());
  var sheet = ss.getSheetByName('Attendance');
  var data = sheet.getDataRange().getValues();
  var usersSheet = ss.getSheetByName('Users');
  var userData = usersSheet.getDataRange().getValues();
  var users = userData.map(function(x){return x[0]});
  for(i=1;i<data.length;i++){
    if(data[i][5]==false){
      var name = data[i][0];
      var phone = userData[users.indexOf(data[i][0])][11];
      var msg = template["auto check out"].replace('{Name}',name);
      sheet.getRange(i+1,6).setValue(convertDateTime(data[i][1]))
      Notifications.sendWhatsApp(template["WA_User_Id"],template["WA_Password"],phone,msg,"https://drive.google.com/file/d/1_lZzNb3KTs-YfH397nwB51Ciua0UrZ2o/view")
    }
  }
}

function convertDateTime(date) {
  // Your original datetime string
  var originalDateStr = date;
  
  // Parse the original datetime
  var originalDate = new Date(originalDateStr);
  
  // Create a new date with the same date but time set to 19:00:00
  var newDate = new Date(
    originalDate.getFullYear(),
    originalDate.getMonth(),
    originalDate.getDate(),
    18, // hour
    29,  // minute
    0   // second
  );
  
  // Format it back to string if needed
  var formattedDate = Utilities.formatDate(newDate, Session.getScriptTimeZone(), "MM/dd/yyyy HH:mm:ss");
  
  Logger.log(formattedDate); // Output: 04/10/2025 19:00:00
  
  return newDate;
}

/**
 * Function called by the daily trigger to start the checking process
 * This runs at 10 AM and sets up the 15-minute checks
 */
function createDailyCheckTrigger() {
  console.log('Daily trigger activated at 10 AM. Setting up 15-minute checks...');
  setupCheckTrigger();
}

/**
 * Sets up a trigger that runs checkNow() every 15 minutes
 * This should be run once daily (can be triggered by a daily trigger at 10 AM)
 */
function setupCheckTrigger() {
  try {
    // Clean up any existing checkNow triggers first
    deleteTriggers('checkNow');
    
    // Create a trigger that runs every 15 minutes
    ScriptApp.newTrigger('checkNow')
      .timeBased()
      .everyMinutes(15)
      .create();
    
    console.log('Check trigger created successfully! checkNow() will run every 15 minutes starting from now.');
    
  } catch (error) {
    console.error('Error creating check trigger:', error);
  }
}

/**
 * Checks if current time is after 11 AM
 * If yes: runs sendAttendanceCard and removes the trigger
 * If no: returns null
 */
function checkNow() {
  const now = new Date();
  const currentHour = now.getHours();
  const currentMin = now.getMinutes();
  console.log(`checkNow() executed at: ${now.toLocaleTimeString()}`);
  
  // Check if time is after 11 AM (>= 11)
  if (currentHour >= 19 && currentMin >= 30) {
    console.log('Time is after 7:30 PM. Running autoCheckOut and cleaning up trigger...');
    
    // Run the main function
    autoCheckOut();
    
    // Remove the checkNow trigger since we're done
    deleteTriggers('checkNow');
    console.log('Check trigger removed successfully.');
    
    return true; // Indicating the function ran
  } else {
    console.log(`Current time is ${currentHour}:${now.getMinutes()}. Still before 7 PM. Waiting...`);
    return null;
  }
}

/**
 * OPTIONAL: Setup a daily trigger that creates the check trigger at 10 AM
 * Run this once to automate the entire process
 */
function setupDailyCheckTriggerCreator() {
  try {
    // Clean up any existing daily triggers
    deleteTriggers('createDailyCheckTrigger');
    
    // Create a daily trigger at 10 AM that will set up the 15-minute checking
    ScriptApp.newTrigger('createDailyCheckTrigger')
      .timeBased()
      .everyDays(1)
      .atHour(18)
      .create();
    
    console.log('Daily trigger creator set up! Will automatically start checking process at 6 PM each day.');
    
  } catch (error) {
    console.error('Error creating daily trigger creator:', error);
  }
}

/**
 * Deletes all triggers for a specific function
 * @param {string} functionName - Name of the function to delete triggers for
 */
function deleteTriggers(functionName) {
  const triggers = ScriptApp.getProjectTriggers();
  let deletedCount = 0;
  
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === functionName) {
      ScriptApp.deleteTrigger(trigger);
      deletedCount++;
    }
  });
  
  if (deletedCount > 0) {
    console.log(`Deleted ${deletedCount} trigger(s) for function: ${functionName}`);
  }
}

/**
 * Lists all current triggers in the project
 * Useful for debugging and monitoring
 */
function listAllTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  
  if (triggers.length === 0) {
    console.log('No triggers found in this project.');
    return;
  }
  
  console.log('Current triggers:');
  triggers.forEach((trigger, index) => {
    const source = trigger.getTriggerSource();
    const eventType = trigger.getEventType();
    
    console.log(`${index + 1}. Function: ${trigger.getHandlerFunction()}`);
    console.log(`   Type: ${source} - ${eventType}`);
    
    if (source === ScriptApp.TriggerSource.CLOCK) {
      // Additional info for time-based triggers
      console.log(`   Details: Time-based trigger`);
    }
    console.log('---');
  });
}
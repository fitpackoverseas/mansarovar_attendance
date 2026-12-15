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
      .everyMinutes(10)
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
  const minutes = now.getMinutes();
  
  console.log(`checkNow() executed at: ${now.toLocaleTimeString()}`);
  
  // Check if time is after 11 AM (>= 11)
  if (currentHour >= 10 && minutes >=15) {
    console.log('Time is after 11 AM. Running sendAttendanceCard and cleaning up trigger...');
    
    // Run the main function
    sendReminderCheckIn();
    
    // Remove the checkNow trigger since we're done
    deleteTriggers('checkNow');
    console.log('Check trigger removed successfully.');
    
    return true; // Indicating the function ran
  } else {
    console.log(`Current time is ${currentHour}:${now.getMinutes()}. Still before 11 AM. Waiting...`);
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
      .atHour(10)
      .create();
    
    console.log('Daily trigger creator set up! Will automatically start checking process at 10 AM each day.');
    
  } catch (error) {
    console.error('Error creating daily trigger creator:', error);
  }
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

/**
 * Manual cleanup function - removes all triggers
 * Use with caution!
 */
function deleteAllTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  
  triggers.forEach(trigger => {
    ScriptApp.deleteTrigger(trigger);
  });
  
  console.log(`Deleted ${triggers.length} trigger(s).`);
}

/**
 * Test function to manually trigger the checking process
 * Useful for testing without waiting for the actual time
 */
function testCheckingProcess() {
  console.log('--- TESTING CHECKING PROCESS ---');
  setupCheckTrigger();
  console.log('Test trigger set up. checkNow() will run every 15 minutes.');
  console.log('Monitor the logs to see the checking process in action.');
}
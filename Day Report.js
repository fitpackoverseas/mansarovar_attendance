function formatDate2(date){
  return (Utilities.formatDate(date, "GMT+5:30", "dd-MM-yyyy"))
}

function sendAttendanceCard(){
  //getTimes();
  if(new Date().getDay()!=0){
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var template = Notifications.getColumnNamedValues(ss.getSheetByName("Settings").getDataRange().getValues());
    var sheet = ss.getSheetByName("Day Wise");
    var gid = sheet.getSheetId().toString();
    var date = formatDate2(new Date());
    SpreadsheetApp.flush();
    var url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/pdf?id=' + ss.getId() + '&esid=515fff9d9dc167ca&a=false&pc=%5Bnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2C0%2C%5B%5B%22'+gid+'%22%5D%5D%2C10000000%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2C46127.16506321759%2Cnull%2Cnull%2C%5B1%2Cnull%2C0%2C0%2C0%2C0%2C0%2C0%2C1%2C1%2C2%2C1%2Cnull%2Cnull%2C2%2C1%5D%2C%5B%22A4%22%2C1%2C2%2C1%2C%5B0.75%2C0.75%2C0.25%2C0.25%5D%5D%2Cnull%2C0%5D&gf=%5B%5D&lds=%5B%5D';
    var response = UrlFetchApp.fetch(url, {
      headers: {
        'Authorization': 'Bearer ' + ScriptApp.getOAuthToken()
      }
    });
    //Logger.log(response.getResponseCode());
    if (response.getResponseCode() == 200) {
      var pdfblob = response.getBlob().setName("Attendance - MS "+date+ ".pdf");
      var file = DriveApp.getFolderById(Notifications.getIdFromUrl(template.report_folder)).createFile(pdfblob);
      /*if(template["daily_report"] == true){
        var resp = Notifications.sendWhatsApp(template["WA_User_Id"],template["WA_Password"],"7597497622",template["message"].replace('{Customer Name}',name),file.getUrl());
        Logger.log(resp);
      }*/
      //Logger.log(file);
      //Logger.log(file.getId())
      Utilities.sleep(2000)
      if(template["daily_report"] == true){
        var resp = Notifications.sendWhatsAppGroup(template["WA_User_Id"],
        template["WA_Password"],
        template["wa_to"],
        template["report_message"],
        anyFileToPng(file.getId(),template.report_folder));
        //Logger.log(resp);
      }
    }
    else {
      showAlert("Failed: " + response.getResponseCode())
      sheet.getRange(i+2,6).setValue("Failed").setBackground("red");
      return;
    }
  }
}

function anyFileToPng(fileId,folder) {
  var thumbnailURL = DriveApp.getFileById(fileId).getThumbnail().copyBlob()
  var fileName = DriveApp.getFileById(fileId).getName();
  const pngBlob = thumbnailURL;
  const destinationFolder = DriveApp.getFolderById(Notifications.getIdFromUrl(folder))
  var file = destinationFolder.createFile(pngBlob).setName(fileName+'.png');
  //Logger.log(file.getUrl())
  return (file.getUrl())
}
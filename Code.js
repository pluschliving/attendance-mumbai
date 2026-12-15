function formatDate2(date){
  return (Utilities.formatDate(date, "GMT+5:30", "dd-MM-yyyy"))
}

// FIX: uses shared getSettings() cache from html.gs instead of inline full-sheet read
// FIX: loop counter declared with var — no implicit global
function sendReminderCheckIn() {
  SpreadsheetApp.flush();
  if(new Date().getDay() != 0){
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var rs = ss.getSheetByName("Reminders");
    var data = rs.getRange(2, 1, rs.getLastRow(), 6).getValues();
    var template = getSettings();
    if(template["reminder_notification"] == true){
      for(var i = 0; i < data.length; i++){
        var message = template["check in message"].replace('{Name}', data[i][0]);
        if(data[i][0] != "" && data[i][4] == false){
          Notifications.sendWhatsApp(template["WA_User_Id"], template["WA_Password"], data[i][1], message, "");
        }
      }
    }
  }
}

// FIX: uses shared getSettings() cache from html.gs instead of inline full-sheet read
// FIX: loop counter declared with var — no implicit global
function sendReminderCheckOut() {
  SpreadsheetApp.flush();
  if(new Date().getDay() != 0){
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var rs = ss.getSheetByName("Reminders");
    var data = rs.getRange(2, 1, rs.getLastRow(), 6).getValues();
    var template = getSettings();
    if(template["reminder_notification"] == true){
      for(var i = 0; i < data.length; i++){
        var message = template["check out message"].replace('{Name}', data[i][0]);
        if(data[i][0] != "" && data[i][4] == true && data[i][5] == false){
          Notifications.sendWhatsApp(template["WA_User_Id"], template["WA_Password"], data[i][1], message, "");
        }
      }
    }
  }
}

// FIX: uses shared getSettings() cache instead of a direct full-sheet read
function sendAttendanceCard(){
  getTimes();
  if(new Date().getDay() != 0){
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var template = getSettings();
    var sheet = ss.getSheetByName("Day Wise");
    var gid = sheet.getSheetId().toString();
    var date = formatDate2(new Date());
    SpreadsheetApp.flush();
    var url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/pdf?id=' + ss.getId() + '&esid=579ed6f3665425f9&a=false&pc=%5Bnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2C0%2C%5B%5B%22'+gid+'%22%5D%5D%2C10000000%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2Cnull%2C45663.43991483796%2Cnull%2Cnull%2C%5B0%2Cnull%2C0%2C0%2C0%2C0%2C0%2C0%2C1%2C1%2C2%2C1%2Cnull%2Cnull%2C2%2C1%5D%2C%5B%22A4%22%2C1%2C1%2C1%2C%5B0.75%2C0.75%2C0.25%2C0.25%5D%5D%2Cnull%2C0%5D&gf=%5B%5D&lds=%5B%5D';
    var response = UrlFetchApp.fetch(url, {
      headers: { 'Authorization': 'Bearer ' + ScriptApp.getOAuthToken() }
    });
    if (response.getResponseCode() == 200) {
      var pdfblob = response.getBlob().setName("Attendance - Mumbai " + date + ".pdf");
      var file = DriveApp.getFolderById(Notifications.getIdFromUrl(template.report_folder)).createFile(pdfblob);
      Utilities.sleep(2000);
      if(template["daily_report"] == true){
        Notifications.sendWhatsAppGroup(
          template["WA_User_Id"],
          template["WA_Password"],
          template["report_to"],
          template["report_message"],
          anyFileToPng(file.getId(), template.report_folder)
        );
      }
    } else {
      showAlert("Failed: " + response.getResponseCode());
      return;
    }
  }
}

// FIX: single DriveApp.getFileById() call instead of two separate calls
function anyFileToPng(fileId, folder) {
  var driveFile = DriveApp.getFileById(fileId);
  var pngBlob = driveFile.getThumbnail().copyBlob();
  var fileName = driveFile.getName();
  var destinationFolder = DriveApp.getFolderById(Notifications.getIdFromUrl(folder));
  return destinationFolder.createFile(pngBlob).setName(fileName + '.png').getUrl();
}

// FIX: reads only column B (date column) to scan for archive candidates
//      fetches full row data only for the rows confirmed to need archiving
//      avoids loading the entire Attendance sheet into memory on every run
function archiveOlderData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var attendanceSheet = ss.getSheetByName("Attendance");
  var archiveSheet = ss.getSheetByName("Archive");

  var lastRow = attendanceSheet.getLastRow();
  if (lastRow < 2) {
    Logger.log("No data to archive.");
    return;
  }

  var headerCount = attendanceSheet.getLastColumn();

  var today = new Date();
  var yesterday = new Date(today);
  yesterday.setDate(today.getDate() - 1);
  yesterday.setHours(0, 0, 0, 0);

  Logger.log("Archive cutoff: " + yesterday);

  // Read only the date column (col B) to find rows to archive
  var dateColValues = attendanceSheet.getRange(2, 2, lastRow - 1, 1).getValues();

  var lastArchiveIdx = -1;
  for (var i = 0; i < dateColValues.length; i++) {
    var d = dateColValues[i][0];
    if (d instanceof Date && !isNaN(d) && d < yesterday) {
      lastArchiveIdx = i;
    }
  }

  if (lastArchiveIdx >= 0) {
    var numRows = lastArchiveIdx + 1;
    var dataToArchive = attendanceSheet.getRange(2, 1, numRows, headerCount).getValues();
    archiveSheet.getRange(archiveSheet.getLastRow() + 1, 1, numRows, headerCount).setValues(dataToArchive);
    attendanceSheet.deleteRows(2, numRows);
    Logger.log("Archived " + numRows + " rows older than yesterday.");
  } else {
    Logger.log("No data older than yesterday found to archive.");
  }
}

function createDailyTrigger() {
  var existingTriggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < existingTriggers.length; i++) {
    if (existingTriggers[i].getHandlerFunction() === "archiveOlderData") {
      ScriptApp.deleteTrigger(existingTriggers[i]);
    }
  }
  ScriptApp.newTrigger("archiveOlderData")
    .timeBased()
    .everyDays(1)
    .atHour(1)
    .create();
  Logger.log("Daily archive trigger set for 1:00 AM");
}
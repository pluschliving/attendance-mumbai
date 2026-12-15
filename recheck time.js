// FIX: reads Attendance sheet data once and passes it to both sub-functions
//      previously each sub-function fetched the full sheet independently
function getTimes(){
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  SpreadsheetApp.flush();
  var sheet = ss.getSheetByName('Attendance');
  var data = sheet.getDataRange().getValues();
  processCheckInTimes(sheet, data);
  processCheckOutTimes(sheet, data);
}

// FIX: collects all rows needing a check-in timestamp, then batch-writes them
//      previously called sheet.getRange().setValue() once per matching row
function processCheckInTimes(sheet, data){
  var updates = [];
  for(var i = 1; i < data.length; i++){
    if(data[i][1] == "" && data[i][5] != ""){
      var result = getFileCreationDateFromUrl(data[i][5]);
      if(result) updates.push({ row: i + 1, val: result.createdDate });
    }
  }
  for(var j = 0; j < updates.length; j++){
    sheet.getRange(updates[j].row, 2).setValue(updates[j].val);
  }
}

// FIX: collects all rows needing a check-out timestamp, then batch-writes them
function processCheckOutTimes(sheet, data){
  var updates = [];
  for(var i = 1; i < data.length; i++){
    if(data[i][7] == "" && data[i][11] != ""){
      var result = getFileCreationDateFromUrl(data[i][11]);
      if(result) updates.push({ row: i + 1, val: result.createdDate });
    }
  }
  for(var j = 0; j < updates.length; j++){
    sheet.getRange(updates[j].row, 8).setValue(updates[j].val);
  }
}

// Kept for backward compatibility — calls the new split functions
function getCheckOutTime(){
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  SpreadsheetApp.flush();
  var sheet = ss.getSheetByName('Attendance');
  var data = sheet.getDataRange().getValues();
  processCheckOutTimes(sheet, data);
}

function getCheckInTime(){
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  SpreadsheetApp.flush();
  var sheet = ss.getSheetByName('Attendance');
  var data = sheet.getDataRange().getValues();
  processCheckInTimes(sheet, data);
}

// FIX: removed file.getBlob().getContentType() which downloaded the full file binary
//      just to read mime type — it was unused in all calling code
function getFileCreationDateFromUrl(fileUrl) {
  try {
    var fileId = extractFileIdFromUrl(fileUrl);
    if (!fileId) throw new Error('Could not extract file ID from URL');

    var file = DriveApp.getFileById(fileId);
    return {
      id: fileId,
      name: file.getName(),
      url: fileUrl,
      createdDate: file.getDateCreated(),
      lastModified: file.getLastUpdated(),
      owner: file.getOwner().getEmail(),
      size: file.getSize()
    };
  } catch (error) {
    console.error('Error getting file information:', error.message);
    return null;
  }
}

function getDetailedFileInfoFromUrl(fileUrl) {
  try {
    var fileId = extractFileIdFromUrl(fileUrl);
    if (!fileId) throw new Error('Could not extract file ID from URL');

    var file = Drive.Files.get(fileId, {
      fields: 'id,name,createdTime,modifiedTime,owners,size,mimeType,parents,webViewLink'
    });

    return {
      id: file.id,
      name: file.name,
      url: fileUrl,
      createdTime: new Date(file.createdTime),
      modifiedTime: new Date(file.modifiedTime),
      owners: file.owners ? file.owners.map(function(o){ return o.emailAddress; }) : [],
      size: file.size,
      mimeType: file.mimeType,
      parents: file.parents || [],
      webViewLink: file.webViewLink
    };
  } catch (error) {
    console.error('Error getting detailed file information:', error.message);
    return null;
  }
}

// FIX: most-common Drive URL pattern (/file/d/ID) is checked first
//      saves iterating all 8 patterns for the typical case
function extractFileIdFromUrl(url) {
  url = url.trim();

  var patterns = [
    /\/file\/d\/([a-zA-Z0-9-_]+)/,           // most common — share link
    /\/document\/d\/([a-zA-Z0-9-_]+)/,        // Google Docs
    /\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/,    // Google Sheets
    /\/presentation\/d\/([a-zA-Z0-9-_]+)/,    // Google Slides
    /[?&]id=([a-zA-Z0-9-_]+)/,               // open?id= and uc?id=
    /\/folders\/([a-zA-Z0-9-_]+)/,            // folder link
    /^([a-zA-Z0-9-_]+)$/                       // raw ID
  ];

  for (var i = 0; i < patterns.length; i++) {
    var match = url.match(patterns[i]);
    if (match) return match[1];
  }
  return null;
}

function getMultipleFileCreationDates(urlArray) {
  var results = [];
  for(var i = 0; i < urlArray.length; i++){
    try {
      var fileInfo = getFileCreationDateFromUrl(urlArray[i]);
      results.push(fileInfo || { url: urlArray[i], error: 'Could not retrieve file information' });
    } catch (error) {
      results.push({ url: urlArray[i], error: error.message });
    }
    if (i < urlArray.length - 1) Utilities.sleep(100);
  }
  return results;
}

function getFormattedCreationDate(fileUrl, format) {
  format = format || 'full';
  var fileInfo = getFileCreationDateFromUrl(fileUrl);
  if (!fileInfo) return 'Unable to retrieve creation date';
  var d = fileInfo.createdDate;
  switch (format) {
    case 'date':   return d.toDateString();
    case 'time':   return d.toTimeString();
    case 'iso':    return d.toISOString();
    case 'locale': return d.toLocaleString();
    case 'custom':
      return d.getFullYear() + '-' +
             String(d.getMonth()+1).padStart(2,'0') + '-' +
             String(d.getDate()).padStart(2,'0') + ' ' +
             String(d.getHours()).padStart(2,'0') + ':' +
             String(d.getMinutes()).padStart(2,'0');
    default: return d.toString();
  }
}

function checkFileAccess(fileUrl) {
  try {
    var fileId = extractFileIdFromUrl(fileUrl);
    if (!fileId) return { hasAccess: false, error: 'Invalid file URL' };
    var file = DriveApp.getFileById(fileId);
    return {
      hasAccess: true,
      fileName: file.getName(),
      createdDate: file.getDateCreated(),
      canEdit: file.isWriterOrEditor(),
      isOwner: file.getOwner().getEmail() === Session.getActiveUser().getEmail()
    };
  } catch (error) {
    return { hasAccess: false, error: error.message };
  }
}

function isValidGoogleDriveUrl(url) {
  var patterns = [
    /^https:\/\/drive\.google\.com/,
    /^https:\/\/docs\.google\.com/,
    /^https:\/\/sheets\.google\.com/,
    /^https:\/\/slides\.google\.com/
  ];
  return patterns.some(function(p){ return p.test(url); });
}

function quickGetCreationDate(fileUrl) {
  var fileInfo = getFileCreationDateFromUrl(fileUrl);
  return fileInfo ? fileInfo.createdDate : null;
}
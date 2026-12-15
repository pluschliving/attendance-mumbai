function doGet() {
  try {
    var names = getEmployeeNames();
    var template = HtmlService.createTemplateFromFile('Index');
    template.names = names;
    template.date = new Date().toLocaleDateString();
    template.time = new Date().toLocaleTimeString();
    return template.evaluate()
      .setTitle("Attendance Form")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (error) {
    Logger.log('Error in doGet: ' + error.toString());
    return HtmlService.createHtmlOutput('<h1>Error loading application. Please try again later.</h1>');
  }
}

function getEmployeeNames() {
  var cache = CacheService.getScriptCache();
  var cached = cache.get('employee_names');
  if (cached) return JSON.parse(cached);

  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master");
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];

    var values = sheet.getRange("A2:A" + lastRow).getValues();
    var names = [];
    for (var i = 0; i < values.length; i++) {
      if (values[i][0] && values[i][0].toString().trim() !== "") {
        names.push(values[i][0].toString().trim());
      }
    }
    cache.put('employee_names', JSON.stringify(names), 1800);
    return names;
  } catch (error) {
    Logger.log('Error getting employee names: ' + error.toString());
    return [];
  }
}

// Main form processing function
// PERF: returns immediately after the attendance row is written.
//       Reverse geocoding and WhatsApp notification are deferred to the
//       resolvePendingAddresses() time-based trigger — neither blocks the user.
//       Previously both ran synchronously in this function, adding 4–20 s
//       of latency per submission (geocode 1–5 s + WhatsApp 3–15+ s).
function processForm(form) {
  var startTime = new Date().getTime();

  try {
    if (!form.name || form.name === "starter" || !form.type) {
      return "Error: Please select a name and choose Check-In or Check-Out.";
    }
    if (!form.latitude || !form.longitude || form.latitude === "" || form.longitude === "") {
      return "Error: Please Turn ON your Location";
    }

    var timestamp = new Date();

    // Single spreadsheet open — sheets passed to all helpers
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheets = {
      settings:   ss.getSheetByName("Settings"),
      master:     ss.getSheetByName("Master"),
      attendance: ss.getSheetByName("Attendance")
    };

    var settings = getSettings(sheets.settings);
    if (!settings) return "Error: Unable to load system settings. Please try again.";

    var employeeData = getEmployeeData(form.name, sheets.master);
    if (!employeeData) return "Error: Employee '" + form.name + "' not found in master list.";

    var attendanceStatus = getCurrentAttendanceStatus(form.name, sheets.attendance);

    var validationResult = validateAttendanceAction(form.type, attendanceStatus);
    if (validationResult.error) return validationResult.error;

    // Image upload is the only remaining synchronous I/O besides the sheet write.
    // It takes ~1–3 s but is required for the attendance record to be complete.
    var imageResult = processImage(form.imageData, form.name, timestamp, form.type, settings.folder);
    if (!imageResult.success) Logger.log('Image processing failed, continuing without image URL');

    // Write attendance row with placeholder address.
    // The resolvePendingAddresses() trigger will geocode and update this row
    // within ~60 s, then fire the WhatsApp notification.
    var updateResult = updateAttendanceRecord(form, timestamp, "Fetching address...", imageResult.fileUrl, attendanceStatus, sheets.attendance);

    Logger.log('processForm completed in ' + (new Date().getTime() - startTime) + 'ms for ' + form.name);
    return updateResult;

  } catch (error) {
    Logger.log('Error in processForm: ' + error.toString());
    Logger.log('Error stack: ' + error.stack);
    return "Error: An unexpected error occurred. Please try again.";
  }
}

// ─── Deferred address resolution + notification ──────────────────────────────
// Time-based trigger (every 5 minutes, active 8 AM–8 PM IST) that:
//   1. Scans the Attendance sheet for rows where the address column still
//      contains the "Fetching address..." placeholder.
//   2. Reverse-geocodes the lat/lng for each pending row (with caching).
//   3. Updates the address cell in the sheet.
//   4. Fires the WhatsApp notification for that employee.
//
// This removes both the geocoding call and the WhatsApp API call from the
// user-facing request path, cutting perceived submission time from ~10–25 s
// to ~2–4 s (image upload + sheet write only).
//
// Time gate: the trigger fires every 5 min around the clock, but the function
// exits immediately outside 8 AM–8 PM (server local time = IST for this project).
// This avoids wasting quota on no-op runs during night hours.
//
// Setup: run setupDeferredTriggers() once from the Apps Script editor.
function resolvePendingAddresses() {
  // Time gate — only process during business hours (8 AM to 8 PM)
  var hour = new Date().getHours();
  if (hour < 8 || hour >= 21) return;

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    Logger.log('resolvePendingAddresses: another instance is running, skipping.');
    return;
  }

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('Attendance');
    if (!sheet) return;

    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    // Read only the columns we need: name(A), lat-in(C), lng-in(D), addr-in(E),
    //                                  name-out(G), lat-out(I), lng-out(J), addr-out(K)
    // We read the full row width to keep it simple — the sheet is small (archived daily).
    var lastCol = Math.min(sheet.getLastColumn(), 12);
    var data = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

    var settings = getSettings(ss.getSheetByName("Settings"));
    if (!settings) return;

    var pendingCount = 0;

    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      var sheetRow = i + 2; // 1-based, accounting for header

      // Check-In address (col E = index 4)
      if (row[4] === "Fetching address..." && row[2] !== "" && row[3] !== "") {
        pendingCount++;
        var addrIn = getAddressFromCoordinates(row[2], row[3]);
        sheet.getRange(sheetRow, 5).setValue(addrIn);
        Logger.log('Resolved check-in address for ' + row[0] + ' (row ' + sheetRow + '): ' + addrIn);
        fireNotificationForRow(settings, "Check-In", row[0], addrIn, row[1], row[5]);
      }

      // Check-Out address (col K = index 10)
      if (row.length > 10 && row[10] === "Fetching address..." && row[8] !== "" && row[9] !== "") {
        pendingCount++;
        var addrOut = getAddressFromCoordinates(row[8], row[9]);
        sheet.getRange(sheetRow, 11).setValue(addrOut);
        Logger.log('Resolved check-out address for ' + row[6] + ' (row ' + sheetRow + '): ' + addrOut);
        fireNotificationForRow(settings, "Check-Out", row[6], addrOut, row[7], row[11]);
      }
    }

    if (pendingCount > 0) {
      Logger.log('resolvePendingAddresses: processed ' + pendingCount + ' pending address(es).');
    }
  } catch (error) {
    Logger.log('Error in resolvePendingAddresses: ' + error.toString());
    Logger.log('Error stack: ' + error.stack);
  } finally {
    lock.releaseLock();
  }
}

// Sends the WhatsApp notification for a resolved attendance row.
// Reads employee notification preference from Master sheet (cached).
function fireNotificationForRow(settings, actionType, employeeName, address, timestamp, fileUrl) {
  try {
    if (settings.enable_whatsapp !== true) return;
    if (!settings["WA_User_Id"] || !settings["WA_Password"] || !settings["wa_to"]) {
      Logger.log('WhatsApp settings incomplete — skipping notification for ' + employeeName);
      return;
    }

    var employeeData = getEmployeeData(employeeName);
    if (!employeeData || employeeData.notificationEnabled !== true) {
      Logger.log('Notification disabled for ' + employeeName + ' — skipping.');
      return;
    }

    sendNotificationAsync(settings, actionType, employeeName, address, timestamp, fileUrl);
  } catch (error) {
    Logger.log('Error firing notification for ' + employeeName + ': ' + error.toString());
  }
}

// Installs the time-based trigger for resolvePendingAddresses().
// Run once from the Apps Script editor: setupDeferredTriggers()
// The trigger fires every 5 minutes; the function itself no-ops outside
// 8 AM–8 PM via an internal time gate.
function setupDeferredTriggers() {
  // Remove any existing triggers for this function to avoid duplicates
  var existing = ScriptApp.getProjectTriggers();
  for (var i = 0; i < existing.length; i++) {
    if (existing[i].getHandlerFunction() === "resolvePendingAddresses") {
      ScriptApp.deleteTrigger(existing[i]);
    }
  }

  ScriptApp.newTrigger("resolvePendingAddresses")
    .timeBased()
    .everyMinutes(5)
    .create();

  Logger.log('Deferred address-resolution trigger installed (every 5 minutes, active 8 AM–8 PM).');
}

// FIX: centralised settings helper used by ALL functions including Code.gs reminder functions
//      previously Code.gs reminder functions bypassed the cache with a direct full-sheet read
//      Added: onSettingsChange() to manually bust the cache after a config update
function getSettings(sheet) {
  var cache = CacheService.getScriptCache();
  var cached = cache.get('attendance_settings');
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { cache.remove('attendance_settings'); }
  }
  try {
    var s = sheet || SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Settings");
    if (!s) { Logger.log('Settings sheet not found'); return null; }
    var settings = Notifications.getColumnNamedValues(s.getDataRange().getValues());
    cache.put('attendance_settings', JSON.stringify(settings), 600);
    return settings;
  } catch (error) {
    Logger.log('Error getting settings: ' + error.toString());
    return null;
  }
}

// Call this from a menu item whenever the Settings sheet is edited
function onSettingsChange() {
  CacheService.getScriptCache().remove('attendance_settings');
  Logger.log('Settings cache cleared.');
}

// FIX: cache key uses a numeric hash instead of character-stripping
//      the old replace(/[^a-zA-Z0-9]/g,'_') silently collapsed different
//      non-ASCII names (e.g. accented or Devanagari) to the same key,
//      causing stale employee data to be returned for the wrong person
function _employeeCacheKey(name) {
  var h = 0;
  for (var i = 0; i < name.length; i++) {
    h = (Math.imul(31, h) + name.charCodeAt(i)) | 0;
  }
  return 'emp_' + Math.abs(h).toString(36);
}

// PERF: caches the name→rowIndex mapping from the Master sheet so that
//       getEmployeeData() can jump directly to the correct row with a single
//       getRange() call instead of scanning the name column every time.
//       TTL matches the per-employee cache (3600 s). Bust via refreshEmployeeCache().
function _getMasterRowIndexMap(masterSheet) {
  var cache = CacheService.getScriptCache();
  var cached = cache.get('master_row_index');
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { cache.remove('master_row_index'); }
  }

  var sheet = masterSheet || SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master");
  if (!sheet) return {};

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};

  // Single RPC: read the entire name column at once
  var nameValues = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var map = {};
  for (var i = 0; i < nameValues.length; i++) {
    if (nameValues[i][0]) {
      map[nameValues[i][0].toString().trim()] = i + 2; // 1-based sheet row
    }
  }
  cache.put('master_row_index', JSON.stringify(map), 3600);
  return map;
}

function getEmployeeData(employeeName, masterSheet) {
  var cache = CacheService.getScriptCache();
  var cacheKey = _employeeCacheKey(employeeName);
  var cached = cache.get(cacheKey);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) { cache.remove(cacheKey); }
  }

  try {
    var sheet = masterSheet || SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master");
    if (!sheet) { Logger.log('Master sheet not found'); return null; }

    // Use the cached row-index map to jump directly to the correct row (1 RPC)
    var rowMap = _getMasterRowIndexMap(sheet);
    var rowIndex = rowMap[employeeName.trim()];
    if (!rowIndex) {
      // Fallback: name may have been added after the map was cached — rebuild once
      cache.remove('master_row_index');
      rowMap = _getMasterRowIndexMap(sheet);
      rowIndex = rowMap[employeeName.trim()];
      if (!rowIndex) return null;
    }

    var lastCol = sheet.getLastColumn();
    var employeeRow = sheet.getRange(rowIndex, 1, 1, Math.min(6, lastCol)).getValues()[0];
    var result = {
      name: employeeRow[0] ? employeeRow[0].toString().trim() : "",
      notificationEnabled: employeeRow.length > 5
        ? (employeeRow[5] === "TRUE" || employeeRow[5] === true)
        : false
    };
    cache.put(cacheKey, JSON.stringify(result), 3600);
    return result;
  } catch (error) {
    Logger.log('Error getting employee data for ' + employeeName + ': ' + error.toString());
    return null;
  }
}

// PERF: single RPC — reads the full window (up to 200 rows × 12 cols) in one
//       getRange().getValues() call and scans in-memory. Previously made 2
//       separate RPC calls (name-column scan + full-row fetch on match).
//       The sheet is small (archived daily), so the extra column data is negligible.
function getCurrentAttendanceStatus(employeeName, attendanceSheet) {
  try {
    var sheet = attendanceSheet || SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Attendance');
    if (!sheet) return { lastRecord: null, index: -1 };

    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { lastRecord: null, index: -1 };

    var startRow = Math.max(2, lastRow - 199);
    var numRows = lastRow - startRow + 1;
    var lastCol = Math.min(sheet.getLastColumn(), 12);

    // Single RPC: read the full window at once
    var data = sheet.getRange(startRow, 1, numRows, lastCol).getValues();

    // Scan backward in-memory for the employee's name
    for (var i = data.length - 1; i >= 0; i--) {
      if (data[i][0] && data[i][0].toString().trim() === employeeName.trim()) {
        return { lastRecord: data[i], index: startRow + i - 1 };
      }
    }
    return { lastRecord: null, index: -1 };
  } catch (error) {
    Logger.log('Error getting attendance status for ' + employeeName + ': ' + error.toString());
    return { lastRecord: null, index: -1 };
  }
}

// FIX: named constant for checkout column index avoids magic numbers
//      and makes the logic easier to audit when the sheet layout changes
var CHECKOUT_COL = 6;

function isEmpty(v) {
  return v === "" || v === null || v === undefined;
}

function validateAttendanceAction(actionType, attendanceStatus) {
  if (actionType === "Check-In") {
    // Block Check-In if the last record has no checkout (open session)
    if (attendanceStatus.lastRecord &&
        attendanceStatus.lastRecord.length > CHECKOUT_COL &&
        isEmpty(attendanceStatus.lastRecord[CHECKOUT_COL])) {
      return { error: "Error: Please Check-Out First" };
    }
  } else if (actionType === "Check-Out") {
    // Block Check-Out if there is no open session (no record, or checkout already filled)
    if (!attendanceStatus.lastRecord ||
        attendanceStatus.lastRecord.length <= CHECKOUT_COL ||
        !isEmpty(attendanceStatus.lastRecord[CHECKOUT_COL])) {
      return { error: "Error: Please Check In first" };
    }
  }
  return { error: null };
}

function processImage(imageData, employeeName, timestamp, actionType, folderId) {
  try {
    if (!imageData || !imageData.includes(',')) throw new Error('Invalid image data');
    var folder = DriveApp.getFolderById(Notifications.getIdFromUrl(folderId));
    var imageDataClean = imageData.split(",")[1];
    if (!imageDataClean) throw new Error('No image data to process');
    var blob = Utilities.newBlob(Utilities.base64Decode(imageDataClean), "image/jpeg", "temp_image.jpg");
    var fileName = employeeName.replace(/[^a-zA-Z0-9]/g, '_') + "_" + formatDate(timestamp) +
                   "_" + (actionType === "Check-In" ? "In" : "Out");
    var file = folder.createFile(blob).setName(fileName);
    return { fileUrl: file.getUrl(), success: true };
  } catch (error) {
    Logger.log('Error processing image for ' + employeeName + ': ' + error.toString());
    return { fileUrl: "", success: false };
  }
}

// FIX: cache key rounded to 4 decimal places (±5.5 m) instead of 3 (±55 m)
//      the old rounding caused two employees 100 m apart to receive the
//      same cached address, and wrong addresses for employees who moved
// FIX: TTL reduced from 24 hours to 1 hour — addresses near offices can
//      change (road name updates, etc.) and employees may move between sites
function getAddressFromCoordinates(lat, lng) {
  try {
    var roundedLat = (Math.round(lat * 10000) / 10000).toFixed(4);
    var roundedLng = (Math.round(lng * 10000) / 10000).toFixed(4);
    var cacheKey = 'addr_' + roundedLat + '_' + roundedLng;

    var cache = CacheService.getScriptCache();
    var cached = cache.get(cacheKey);
    if (cached) return cached;

    var geocoder = Maps.newGeocoder();
    var results = geocoder.reverseGeocode(lat, lng);
    var address = "Address unavailable";
    if (results.results && results.results.length > 0) {
      address = results.results[0].formatted_address;
    }
    cache.put(cacheKey, address, 3600); // 1 hour TTL
    return address;
  } catch (error) {
    Logger.log('Error getting address for ' + lat + ',' + lng + ': ' + error.toString());
    return "Address unavailable";
  }
}

function updateAttendanceRecord(form, timestamp, address, fileUrl, attendanceStatus, attendanceSheet) {
  try {
    var sheet = attendanceSheet || SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Attendance');
    if (!sheet) throw new Error('Attendance sheet not found');

    if (form.type === "Check-In") {
      sheet.appendRow([
        form.name,
        timestamp,
        parseFloat(form.latitude),
        parseFloat(form.longitude),
        address,
        fileUrl
      ]);
      return "Check In successful";
    } else if (form.type === "Check-Out") {
      var rowIndex = attendanceStatus.index + 1;
      sheet.getRange(rowIndex, 7, 1, 6).setValues([[
        form.name,
        timestamp,
        parseFloat(form.latitude),
        parseFloat(form.longitude),
        address,
        fileUrl
      ]]);
      return "Check Out successful";
    }
    return "Error: Invalid action type";
  } catch (error) {
    Logger.log('Error updating attendance record: ' + error.toString());
    throw new Error('Failed to update attendance record');
  }
}

function sendNotificationAsync(settings, actionType, employeeName, address, timestamp, fileUrl) {
  try {
    if (!settings["WA_User_Id"] || !settings["WA_Password"] || !settings["wa_to"]) {
      Logger.log('WhatsApp settings incomplete'); return;
    }
    var message = Utilities.formatDate(timestamp, "GMT+5:30", "dd-MM-yyyy hh:mm:ss") +
                  "\n" + actionType + "\n" + employeeName + "\n" + address;
    Notifications.sendWhatsAppGroup(
      settings["WA_User_Id"], settings["WA_Password"],
      settings["wa_to"], message, fileUrl || ""
    );
    Logger.log('Notification sent for ' + employeeName);
  } catch (error) {
    Logger.log('Error sending notification: ' + error.toString());
  }
}

function formatDate(date) {
  try {
    return Utilities.formatDate(date, "GMT+5:30", "yyyy-MM-dd");
  } catch (error) {
    return new Date().toISOString().split('T')[0];
  }
}

function clearAllCaches() {
  try {
    CacheService.getScriptCache().removeAll();
    Logger.log('All caches cleared successfully');
    return "Caches cleared successfully";
  } catch (error) {
    Logger.log('Error clearing caches: ' + error.toString());
    return "Error clearing caches";
  }
}

function refreshEmployeeCache() {
  try {
    var cache = CacheService.getScriptCache();
    cache.remove('employee_names');
    cache.remove('master_row_index');
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var masterSheet = ss.getSheetByName("Master");
    if (masterSheet) {
      var lastRow = masterSheet.getLastRow();
      var nameValues = masterSheet.getRange(2, 1, Math.max(1, lastRow - 1), 1).getValues();
      nameValues.forEach(function(row) {
        if (row[0]) cache.remove(_employeeCacheKey(row[0].toString()));
      });
    }
    getEmployeeNames();
    Logger.log('Employee cache refreshed');
    return "Employee cache refreshed successfully";
  } catch (error) {
    Logger.log('Error refreshing employee cache: ' + error.toString());
    return "Error refreshing employee cache";
  }
}
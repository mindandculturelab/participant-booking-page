/**
 * Code.gs - server-side Apps Script
 * ENHANCED VERSION with Experimenter Scheduling
 */

/** ============= Configuration helpers ============ **/

function _getSettings() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      throw new Error('Could not access active spreadsheet');
    }
    var settingsSheet = ss.getSheetByName('Settings');
    var cfg = {};
    if (settingsSheet) {
      var data = settingsSheet.getRange(1,1,settingsSheet.getLastRow(),2).getValues();
      data.forEach(function(r){
        if (r[0]) cfg[String(r[0]).trim()] = String(r[1] || '').trim();
      });
    }
    cfg.SHEET_ID = cfg.SHEET_ID || ss.getId();
    cfg.DAYS_AHEAD = Number(cfg.DAYS_AHEAD || 14);
    cfg.SHIFT_START_BUFFER_MIN = Number(cfg.SHIFT_START_BUFFER_MIN || 15);
    return cfg;
  } catch (e) {
    Logger.log('Error in _getSettings: ' + e.message);
    throw new Error('Failed to access settings: ' + e.message);
  }
}

function _shiftStartBufferMin() {
  try {
    return Number(_getSettings().SHIFT_START_BUFFER_MIN || 15);
  } catch (e) {
    return 15;
  }
}

function _adminEmails() {
  var cfg = _getSettings();
  var raw = String(cfg.ADMIN_EMAILS || '').trim();
  var list = [];
  if (raw) {
    raw.split(/[,;]+/).forEach(function(part) {
      var email = String(part || '').trim().toLowerCase();
      if (email) list.push(email);
    });
  }
  var owner = '';
  try { owner = String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (e) {}
  if (owner && list.indexOf(owner) === -1) list.push(owner);
  var lab = String(cfg.LAB_EMAIL || '').trim().toLowerCase();
  if (lab && list.indexOf(lab) === -1) list.push(lab);
  return list;
}

function _isAdmin() {
  var email = '';
  try { email = String(Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) {}
  if (!email) return true; // menu clicks sometimes omit identity; do not lock out the owner
  return _adminEmails().indexOf(email) !== -1;
}

function _requireAdmin(actionName) {
  if (_isAdmin()) return true;
  SpreadsheetApp.getUi().alert(
    'Admins only',
    (actionName || 'This action') + ' is limited to lab admins listed in Settings ADMIN_EMAILS.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
  return false;
}

function calendarIdForStudy(study) {
  if (study && study.calendarId) return study.calendarId;
  var cfg = _getSettings();
  return cfg.CALENDAR_ID || PropertiesService.getScriptProperties().getProperty('CALENDAR_ID') || '';
}

function qualtricsApiToken() {
  return String(PropertiesService.getScriptProperties().getProperty('QUALTRICS_API_TOKEN') || '').trim();
}

function qualtricsDatacenter() {
  var cfg = _getSettings();
  var dc = String(cfg.QUALTRICS_DATACENTER || PropertiesService.getScriptProperties().getProperty('QUALTRICS_DATACENTER') || 'yul1').trim();
  return dc.replace(/\.qualtrics\.com$/i, '') || 'yul1';
}

function qualtricsSurveyIdForStudy(study) {
  if (study && study.qualtricsSurveyId) return study.qualtricsSurveyId;
  return '';
}

function consentUrlForStudy(study, parentEmail, childName) {
  var url = '';
  if (study && study.consentUrl) url = study.consentUrl;
  if (!url) {
    var cfg = _getSettings();
    url = cfg.CONSENT_FORM_URL || '';
  }
  url = String(url || '').trim();
  if (!url) return '';
  var sep = url.indexOf('?') === -1 ? '?' : '&';
  if (parentEmail) {
    url += sep + 'ParentEmail=' + encodeURIComponent(parentEmail);
    sep = '&';
  }
  if (childName) {
    url += sep + 'ChildName=' + encodeURIComponent(childName);
  }
  return url;
}

function _styleHeaderRow(sheet, lastCol) {
  if (!sheet) return;
  var cols = lastCol || Math.max(sheet.getLastColumn(), 1);
  sheet.getRange(1, 1, 1, cols).setFontWeight('bold').setBackground('#1B4F72').setFontColor('#ffffff');
  sheet.setFrozenRows(1);
}

function _grayLockedColumns(sheet, colIndexes) {
  if (!sheet || sheet.getMaxRows() < 2) return;
  colIndexes.forEach(function(col) {
    sheet.getRange(2, col, sheet.getMaxRows() - 1, 1).setBackground('#eeeeee');
  });
}

function loadLabBlackouts() {
  var ss = _getSheets().ss;
  var sheet = ss.getSheetByName('LabBlackouts');
  if (!sheet || sheet.getLastRow() < 2) return [];
  var data = sheet.getDataRange().getValues();
  var ranges = [];
  for (var i = 1; i < data.length; i++) {
    var startDate = data[i][0];
    var endDate = data[i][1];
    if (!(startDate instanceof Date)) startDate = new Date(startDate);
    if (!(endDate instanceof Date)) endDate = new Date(endDate);
    if (isNaN(startDate) || isNaN(endDate)) continue;
    startDate.setHours(0, 0, 0, 0);
    endDate.setHours(23, 59, 59, 999);
    ranges.push({ startDate: startDate, endDate: endDate, note: String(data[i][2] || '').trim() });
  }
  return ranges;
}

function isLabBlackoutDate(date, blackouts) {
  if (!date || !blackouts || !blackouts.length) return false;
  var t = date.getTime();
  for (var i = 0; i < blackouts.length; i++) {
    if (t >= blackouts[i].startDate.getTime() && t <= blackouts[i].endDate.getTime()) return true;
  }
  return false;
}

function allCalendarIds() {
  var ids = [];
  var seen = {};
  function add(id) {
    id = String(id || '').trim();
    if (!id || seen[id]) return;
    seen[id] = true;
    ids.push(id);
  }
  try {
    loadStudies().forEach(function(s) { add(s.calendarId); });
  } catch (e) {}
  add(calendarIdForStudy(null));
  return ids;
}

function studyForSlotId(slotId) {
  try {
    var slotsSheet = _getSheets().slots;
    if (!slotsSheet || !slotId) return null;
    var data = slotsSheet.getDataRange().getValues();
    var headers = data[0];
    var studyCol = headers.indexOf('Study');
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(slotId)) {
        var name = studyCol !== -1 ? String(data[i][studyCol] || '').trim() : '';
        return getStudyByName(name);
      }
    }
  } catch (e) {}
  return null;
}

function studyFromBookingRow(headers, row) {
  var studyCol = headers.indexOf('Study');
  if (studyCol !== -1 && String(row[studyCol] || '').trim()) {
    return getStudyByName(row[studyCol]);
  }
  var slotIdCol = headers.indexOf('SlotID');
  if (slotIdCol !== -1) return studyForSlotId(row[slotIdCol]);
  return null;
}

function calendarIdFromBookingRow(headers, row) {
  return calendarIdForStudy(studyFromBookingRow(headers, row));
}

function deleteCalendarEventById(eventId, preferredCalendarId) {
  var clean = String(eventId || '').split('@')[0];
  if (!clean) return;
  var ids = [];
  if (preferredCalendarId) ids.push(preferredCalendarId);
  allCalendarIds().forEach(function(id) {
    if (ids.indexOf(id) === -1) ids.push(id);
  });
  for (var i = 0; i < ids.length; i++) {
    try {
      var cal = CalendarApp.getCalendarById(ids[i]);
      if (!cal) continue;
      var event = cal.getEventById(eventId) || cal.getEventById(clean);
      if (event) {
        event.deleteEvent();
        return;
      }
    } catch (e) {}
  }
}

function _ensureHeaderColumn(sheet, name) {
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i]).trim() === name) return i;
  }
  var col = lastCol + 1;
  sheet.getRange(1, col).setValue(name).setFontWeight('bold');
  return col - 1;
}

/**
 * Replace placeholders in email template with actual values
 */
function fillEmailTemplate(template, data) {
  if (!template) return '';
  
  var result = template;
  for (var key in data) {
    var placeholder = '{' + key + '}';
    result = result.replace(new RegExp(placeholder.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'g'), data[key] || '');
  }
  return result;
}

/**
 * Extract first name from email address (before @)
 */
function getNameFromEmail(email) {
  if (!email) return '';
  var localPart = email.split('@')[0];
  // Replace dots and underscores with spaces, then title case
  var name = localPart.replace(/[._]/g, ' ');
  return name.split(' ').map(function(word) {
    return word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
  }).join(' ');
}

/**
 * Get experimenter name from Experimenters sheet by email
 */
function getExperimenterName(email) {
  if (!email) return '';
  
  try {
    var sheets = _getSheets();
    var expSheet = sheets.experimenters;
    
    if (!expSheet) return getNameFromEmail(email);
    
    var data = expSheet.getDataRange().getValues();
    if (data.length < 2) return getNameFromEmail(email);
    
    var headers = data[0];
    var nameCol = _experimenterColIndex(headers, 'Name');
    var emailCol = _experimenterColIndex(headers, 'Email');
    if (emailCol === -1) return getNameFromEmail(email);
    
    for (var i = 1; i < data.length; i++) {
      var rowEmail = String(data[i][emailCol] || '').trim().toLowerCase();
      if (rowEmail === email.toLowerCase()) {
        var name = nameCol !== -1 ? String(data[i][nameCol] || '').trim() : '';
        return name || getNameFromEmail(email);
      }
    }
    
    return getNameFromEmail(email);
  } catch (e) {
    Logger.log('Error getting experimenter name: ' + e.message);
    return getNameFromEmail(email);
  }
}

/**
 * Find column index by header name (case-insensitive). Returns -1 if missing.
 */
function _experimenterColIndex(headers, name) {
  var target = String(name || '').trim().toLowerCase();
  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i] || '').trim().toLowerCase() === target) {
      return i;
    }
  }
  return -1;
}

/**
 * Get experimenter's Zoom link from Experimenters sheet by email
 * @param {string} email - experimenter's email address
 * @return {string} Zoom link or empty string if not found
 */
function getExperimenterZoomLink(email) {
  if (!email) return '';
  
  try {
    var sheets = _getSheets();
    var expSheet = sheets.experimenters;
    
    if (!expSheet) {
      Logger.log('Experimenters sheet not found');
      return '';
    }
    
    var data = expSheet.getDataRange().getValues();
    if (data.length < 2) return '';
    
    var headers = data[0];
    var emailCol = _experimenterColIndex(headers, 'Email');
    var zoomCol = _experimenterColIndex(headers, 'ZoomLink');
    if (emailCol === -1 || zoomCol === -1) {
      Logger.log('Email or ZoomLink column not found in Experimenters sheet');
      return '';
    }
    
    for (var i = 1; i < data.length; i++) {
      var rowEmail = String(data[i][emailCol] || '').trim().toLowerCase();
      if (rowEmail === email.toLowerCase()) {
        var zoomLink = String(data[i][zoomCol] || '').trim();
        Logger.log('Found Zoom link for ' + email + ': ' + zoomLink);
        return zoomLink;
      }
    }
    
    Logger.log('No Zoom link found for ' + email);
    return '';
  } catch (e) {
    Logger.log('Error getting experimenter Zoom link: ' + e.message);
    return '';
  }
}

/**
 * Get experimenter's phone number from Experimenters sheet by email
 * @param {string} email - experimenter's email address
 * @return {string} Phone number or empty string if not found
 */
function getExperimenterPhoneNumber(email) {
  if (!email) return '';
  
  try {
    var sheets = _getSheets();
    var expSheet = sheets.experimenters;
    
    if (!expSheet) {
      Logger.log('Experimenters sheet not found');
      return '';
    }
    
    var data = expSheet.getDataRange().getValues();
    if (data.length < 2) return '';
    
    var headers = data[0];
    var emailCol = _experimenterColIndex(headers, 'Email');
    var phoneCol = _experimenterColIndex(headers, 'PhoneNumber');
    if (emailCol === -1 || phoneCol === -1) {
      Logger.log('Email or PhoneNumber column not found in Experimenters sheet');
      return '';
    }
    
    for (var i = 1; i < data.length; i++) {
      var rowEmail = String(data[i][emailCol] || '').trim().toLowerCase();
      if (rowEmail === email.toLowerCase()) {
        var phoneNumber = String(data[i][phoneCol] || '').trim();
        Logger.log('Found phone number for ' + email + ': ' + phoneNumber);
        return phoneNumber;
      }
    }
    
    Logger.log('No phone number found for ' + email);
    return '';
  } catch (e) {
    Logger.log('Error getting experimenter phone number: ' + e.message);
    return '';
  }
}

/** ============= Consent Form Integration ============= **/

/**
 * Check if a consent form has been completed for a specific parent/child/booking combination
 * Consent must be completed between the booking date and the study date
 * @param {string} parentEmail - parent's email address
 * @param {string} childName - child's first name (from booking)
 * @param {Date} studyDate - the appointment date
 * @return {boolean} true if consent form exists and was completed at the right time, false otherwise
 */
function _childNameMatches(consentName, bookingChildName) {
  var rowChildName = String(consentName || '').trim().toLowerCase();
  var booking = String(bookingChildName || '').trim().toLowerCase();
  if (!rowChildName || !booking) return false;
  if (rowChildName === booking) return true;
  if (rowChildName.indexOf(booking) !== -1) return true;
  return rowChildName.split(' ')[0] === booking;
}

function _qualtricsValue(values, names) {
  if (!values) return '';
  var keys = Object.keys(values);
  for (var n = 0; n < names.length; n++) {
    var want = String(names[n]).toLowerCase();
    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i]).toLowerCase() === want) {
        return String(values[keys[i]] == null ? '' : values[keys[i]]).trim();
      }
    }
  }
  return '';
}

function _qualtricsResponseDate(values) {
  var raw = _qualtricsValue(values, ['recordedDate', 'endDate', 'startDate', 'CompletedDate']);
  if (!raw) return null;
  var d = new Date(raw);
  return isNaN(d.getTime()) ? null : d;
}

function fetchQualtricsResponses(surveyId, startDate) {
  var token = qualtricsApiToken();
  if (!token) throw new Error('Qualtrics API token is not set. Run Bookings → Set Qualtrics API token.');
  var dc = qualtricsDatacenter();
  var base = 'https://' + dc + '.qualtrics.com/API/v3/surveys/' + encodeURIComponent(surveyId) + '/export-responses';
  var headers = {
    'X-API-TOKEN': token,
    'Content-Type': 'application/json'
  };

  var bodyObj = { format: 'json', compress: false };
  if (startDate && startDate instanceof Date && !isNaN(startDate.getTime())) {
    bodyObj.startDate = Utilities.formatDate(startDate, 'UTC', "yyyy-MM-dd'T'HH:mm:ss'Z'");
  }

  // Step 1: Start export job
  var startResp = UrlFetchApp.fetch(base, {
    method: 'post',
    muteHttpExceptions: true,
    headers: headers,
    payload: JSON.stringify(bodyObj)
  });
  var startCode = startResp.getResponseCode();
  var startText = startResp.getContentText() || '';
  if (startCode < 200 || startCode >= 300) {
    throw new Error('Qualtrics export start HTTP ' + startCode + ': ' + startText.substring(0, 300));
  }
  var progressId = (JSON.parse(startText).result || {}).progressId;
  if (!progressId) {
    throw new Error('Qualtrics export did not return a progressId');
  }

  // Step 2: Poll until complete
  var fileId = '';
  for (var attempt = 0; attempt < 25; attempt++) {
    var pollResp = UrlFetchApp.fetch(base + '/' + encodeURIComponent(progressId), {
      method: 'get',
      muteHttpExceptions: true,
      headers: headers
    });
    var pollCode = pollResp.getResponseCode();
    var pollText = pollResp.getContentText() || '';
    if (pollCode < 200 || pollCode >= 300) {
      throw new Error('Qualtrics export poll HTTP ' + pollCode + ': ' + pollText.substring(0, 300));
    }
    var pollResult = JSON.parse(pollText).result || {};
    if (pollResult.status === 'complete' && pollResult.fileId) {
      fileId = pollResult.fileId;
      break;
    }
    if (pollResult.status === 'failed') {
      throw new Error('Qualtrics export failed: ' + pollText.substring(0, 300));
    }
    Utilities.sleep(1000);
  }
  if (!fileId) {
    throw new Error('Qualtrics export timed out waiting for completion');
  }

  // Step 3: Download exported JSON responses
  var fileResp = UrlFetchApp.fetch(base + '/' + encodeURIComponent(fileId) + '/file', {
    method: 'get',
    muteHttpExceptions: true,
    headers: { 'X-API-TOKEN': token }
  });
  var fileCode = fileResp.getResponseCode();
  var fileText = fileResp.getContentText() || '';
  if (fileCode < 200 || fileCode >= 300) {
    throw new Error('Qualtrics export download HTTP ' + fileCode + ': ' + fileText.substring(0, 300));
  }
  var json = JSON.parse(fileText);
  return json.responses || json.elements || [];
}

function hasConsentForm(parentEmail, childName, studyDate, study) {
  if (!parentEmail || !childName) {
    Logger.log('Missing parentEmail or childName for consent check');
    return false;
  }
  
  try {
    if (typeof study === 'string') study = getStudyByName(study);
    var surveyId = qualtricsSurveyIdForStudy(study);
    
    if (!surveyId) {
      Logger.log('WARNING: QualtricsSurveyId not set for this study. Assuming no consent required.');
      return true;
    }
    
    Logger.log('Checking Qualtrics consent for: ' + parentEmail + ' / ' + childName + ' (study date: ' + studyDate + ')');
    
    var bookingDate = getBookingDateForAppointment(parentEmail, childName, studyDate);
    if (!bookingDate) {
      Logger.log('Could not find booking date, using current time as lower bound');
      bookingDate = new Date();
    }
    
    var responses = fetchQualtricsResponses(surveyId, bookingDate);
    var wantEmail = String(parentEmail).trim().toLowerCase();
    
    for (var i = 0; i < responses.length; i++) {
      var item = responses[i] || {};
      var values = item.values || item;
      var rowEmail = _qualtricsValue(values, ['ParentEmail', 'parentEmail', 'parent_email', 'email']).toLowerCase();
      var rowChild = _qualtricsValue(values, ['ChildName', 'childName', 'child_name', 'child']);
      if (rowEmail !== wantEmail) continue;
      if (!_childNameMatches(rowChild, childName)) continue;
      
      var consentDate = _qualtricsResponseDate(values);
      if (!consentDate) {
        Logger.log('Matching Qualtrics response missing recordedDate for ' + parentEmail + ' / ' + childName);
        continue;
      }
      if (!studyDate || (consentDate >= bookingDate && consentDate <= studyDate)) {
        Logger.log('Valid Qualtrics consent for ' + parentEmail + ' / ' + childName + ' on ' + consentDate.toISOString());
        return true;
      }
      Logger.log('Qualtrics response matched but outside booking/study window for ' + parentEmail);
    }
    
    Logger.log('No valid Qualtrics consent for ' + parentEmail + ' / ' + childName);
    return false;
    
  } catch (e) {
    Logger.log('ERROR checking consent form: ' + e.message);
    Logger.log('Stack: ' + e.stack);
    return false;
  }
}

/**
 * Get the booking date for a specific appointment
 * Looks up when the booking was created in the Bookings sheet
 * @param {string} parentEmail - parent's email
 * @param {string} childName - child's first name
 * @param {Date} studyDate - the study appointment date
 * @return {Date} booking creation timestamp, or null if not found
 */
function getBookingDateForAppointment(parentEmail, childName, studyDate) {
  try {
    var sheets = _getSheets();
    var bookingsSheet = sheets.bookings;
    
    if (!bookingsSheet) {
      return null;
    }
    
    var data = bookingsSheet.getDataRange().getValues();
    if (data.length < 2) {
      return null;
    }
    
    var headers = data[0];
    var timestampCol = headers.indexOf('BookingDate');
    var emailCol = headers.indexOf('ParentEmail');
    var childNameCol = headers.indexOf('ChildFirstName');
    var startDateCol = headers.indexOf('StartDateTime');
    
    if (timestampCol === -1 || emailCol === -1 || childNameCol === -1 || startDateCol === -1) {
      return null;
    }
    
    // Find the matching booking
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var rowEmail = String(row[emailCol] || '').trim().toLowerCase();
      var rowChildName = String(row[childNameCol] || '').trim().toLowerCase();
      var rowStartDate = row[startDateCol];
      
      if (!(rowStartDate instanceof Date)) {
        rowStartDate = new Date(rowStartDate);
      }
      
      // Match email, child name, and study date
      if (rowEmail === parentEmail.toLowerCase() && 
          rowChildName.indexOf(childName.toLowerCase()) !== -1 &&
          rowStartDate.getTime() === studyDate.getTime()) {
        
        var bookingTimestamp = row[timestampCol];
        if (bookingTimestamp instanceof Date) {
          return bookingTimestamp;
        } else {
          return new Date(bookingTimestamp);
        }
      }
    }
    
    return null;
    
  } catch (e) {
    Logger.log('Error getting booking date: ' + e.message);
    return null;
  }
}

/**
 * Get consent form status details for logging/debugging
 * @param {string} parentEmail - parent's email address
 * @param {string} childName - child's first name
 * @return {Object} {hasConsent: boolean, message: string}
 */
function getConsentStatus(parentEmail, childName, study) {
  try {
    if (typeof study === 'string') study = getStudyByName(study);
    var surveyId = qualtricsSurveyIdForStudy(study);
    if (!surveyId) {
      return { hasConsent: true, message: 'No QualtricsSurveyId on this study — consent checks are skipped' };
    }
    if (!qualtricsApiToken()) {
      return { hasConsent: false, message: 'Qualtrics API token is not set (Bookings → Set Qualtrics API token)' };
    }
    var hasConsent = hasConsentForm(parentEmail, childName, null, study);
    if (hasConsent) {
      return { hasConsent: true, message: 'Matching Qualtrics response found (ParentEmail + ChildName)' };
    }
    return { hasConsent: false, message: 'No matching Qualtrics response for this parent/child' };
  } catch (e) {
    return {
      hasConsent: false,
      message: 'Error checking consent: ' + e.message
    };
  }
}

function _getSheets() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      throw new Error('Could not access active spreadsheet');
    }
    return {
      ss: ss,
      slots: ss.getSheetByName('Slots'),
      bookings: ss.getSheetByName('Bookings'),
      settings: ss.getSheetByName('Settings'),
      experimenters: ss.getSheetByName('Experimenters')
    };
  } catch (e) {
    Logger.log('Error in _getSheets: ' + e.message);
    throw new Error('Failed to access spreadsheet: ' + e.message);
  }
}

/** ============= Experimenter Management ============= **/

/**
 * Parse time string or Date object to minutes since midnight
 * Supports formats: "9:00 AM", "14:30", "9:00", or Date object
 */
function parseTimeToMinutes(timeInput) {
  if (!timeInput && timeInput !== 0) return null;
  
  // If it's already a Date object (from Google Sheets time formatting)
  if (timeInput instanceof Date) {
    var hours = timeInput.getHours();
    var minutes = timeInput.getMinutes();
    return hours * 60 + minutes;
  }
  
  // Otherwise parse as string
  var timeStr = String(timeInput).trim().toUpperCase();
  if (!timeStr) return null;
  
  // Handle AM/PM format
  var isPM = timeStr.indexOf('PM') > -1;
  var isAM = timeStr.indexOf('AM') > -1;
  timeStr = timeStr.replace(/AM|PM/gi, '').trim();
  
  var parts = timeStr.split(':');
  if (parts.length !== 2) return null;
  
  var hours = parseInt(parts[0], 10);
  var minutes = parseInt(parts[1], 10);
  
  if (isNaN(hours) || isNaN(minutes)) return null;
  
  // Convert to 24-hour format
  if (isPM && hours !== 12) hours += 12;
  if (isAM && hours === 12) hours = 0;
  
  return hours * 60 + minutes;
}

/**
 * Parse a day-cell hours range into start/end minutes.
 * Supports: "9:00 AM-5:00 PM", "9:00-17:00", en/em dashes, optional spaces.
 * @return {Object|null} {startMinutes, endMinutes} or null if empty/invalid
 */
function parseHoursRange(rangeInput) {
  if (rangeInput === null || rangeInput === undefined || rangeInput === '') {
    return null;
  }
  
  var rangeStr = String(rangeInput).trim();
  if (!rangeStr) return null;
  
  // Split on hyphen / en-dash / em-dash (not part of the clock time)
  var parts = rangeStr.split(/\s*[-–—]\s*/);
  if (parts.length !== 2) {
    Logger.log('Invalid hours range (need start-end): ' + rangeStr);
    return null;
  }
  
  var startMinutes = parseTimeToMinutes(parts[0]);
  var endMinutes = parseTimeToMinutes(parts[1]);
  
  if (startMinutes === null || endMinutes === null) {
    Logger.log('Could not parse times in range: ' + rangeStr);
    return null;
  }
  
  if (endMinutes <= startMinutes) {
    Logger.log('End time must be after start time: ' + rangeStr);
    return null;
  }
  
  return { startMinutes: startMinutes, endMinutes: endMinutes };
}

/**
 * Load all experimenter schedules once and return as array.
 * Expects day columns Mon–Sun with hour ranges (e.g. "9:00 AM-5:00 PM"); empty = unavailable.
 */
function _parseStudyList(val) {
  return String(val || '').split(/[,;]+/).map(function(s) {
    return String(s || '').trim();
  }).filter(Boolean);
}

function _studyMatchKeys(name) {
  var raw = String(name || '').trim().toLowerCase();
  if (!raw) return [];
  var keys = [raw];
  var slug = _studySlug(name);
  if (slug && keys.indexOf(slug) === -1) keys.push(slug);
  var compact = raw.replace(/&/g, 'and').replace(/[^a-z0-9]+/g, '');
  if (compact && keys.indexOf(compact) === -1) keys.push(compact);
  return keys;
}

function _parsePriority(val) {
  if (val === null || typeof val === 'undefined' || val === '') return 999;
  if (typeof val === 'number') {
    return (!isNaN(val) && val > 0) ? val : 999;
  }
  var text = String(val).trim().toLowerCase();
  if (!text) return 999;
  var numMatch = text.match(/(\d+(?:\.\d+)?)/);
  if (numMatch) {
    var n = Number(numMatch[1]);
    return (!isNaN(n) && n > 0) ? n : 999;
  }
  if (/primary|first|high/.test(text)) return 1;
  if (/secondary|second|backup|med/.test(text)) return 2;
  if (/tertiary|third|low/.test(text)) return 3;
  return 999;
}

function experimenterCoversStudy(studies, studyName) {
  if (!studyName) return true;
  if (!studies || studies.length === 0) return true; // blank Studies = all studies
  var want = [];
  if (typeof studyName === 'object') {
    if (studyName.name) want = want.concat(_studyMatchKeys(studyName.name));
    if (studyName.id) want = want.concat(_studyMatchKeys(studyName.id));
  } else {
    want = _studyMatchKeys(studyName);
    var resolved = getStudyByName(studyName);
    if (resolved && resolved.id) {
      want = want.concat(_studyMatchKeys(resolved.id));
    }
    if (resolved && resolved.name) {
      want = want.concat(_studyMatchKeys(resolved.name));
    }
  }
  for (var i = 0; i < studies.length; i++) {
    var have = _studyMatchKeys(studies[i]);
    for (var a = 0; a < have.length; a++) {
      if (want.indexOf(have[a]) !== -1) return true;
    }
  }
  return false;
}

function ensureExperimentersStudiesColumn(sheet) {
  if (!sheet) return -1;
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var idx = _experimenterColIndex(headers, 'Studies');
  if (idx !== -1) return idx;
  var col = lastCol + 1;
  sheet.getRange(1, col).setValue('Studies').setFontWeight('bold');
  sheet.getRange(1, col).setNote('Comma-separated study names this person runs (e.g. SAS, GPS&PAL). Blank = all studies.');
  return col - 1;
}

function loadExperimenterSchedules() {
  var sheets = _getSheets();
  var expSheet = sheets.experimenters;
  
  if (!expSheet) {
    Logger.log('Experimenters sheet not found - slots will have no experimenters assigned');
    return [];
  }

  ensureExperimentersStudiesColumn(expSheet);
  
  var data = expSheet.getDataRange().getValues();
  Logger.log('Experimenters sheet has ' + data.length + ' rows');
  
  if (data.length < 2) {
    Logger.log('No experimenter data found (need at least 2 rows: header + data)');
    return [];
  }
  
  var headers = data[0];
  var nameCol = _experimenterColIndex(headers, 'Name');
  var emailCol = _experimenterColIndex(headers, 'Email');
  var priorityCol = _experimenterColIndex(headers, 'Priority');
  var studiesCol = _experimenterColIndex(headers, 'Studies');
  
  if (emailCol === -1) {
    Logger.log('Email column not found in Experimenters sheet');
    return [];
  }
  
  var dayNames = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
  var dayCols = {};
  dayNames.forEach(function(day) {
    dayCols[day] = _experimenterColIndex(headers, day);
  });
  
  var hasAnyDayCol = dayNames.some(function(day) { return dayCols[day] !== -1; });
  if (!hasAnyDayCol) {
    Logger.log('No day columns (Mon–Sun) found in Experimenters sheet');
    return [];
  }
  
  var schedules = [];
  var rows = data.slice(1);
  
  Logger.log('Processing ' + rows.length + ' experimenter rows (day-column format)');
  
  rows.forEach(function(r, idx) {
    var name = nameCol !== -1 ? String(r[nameCol] || '').trim() : '';
    var email = String(r[emailCol] || '').trim();
    var priority = priorityCol !== -1 ? _parsePriority(r[priorityCol]) : 999;
    var studies = studiesCol !== -1 ? _parseStudyList(r[studiesCol]) : [];
    
    if (!email) {
      Logger.log('  Skipping row ' + (idx + 2) + ' - no email');
      return;
    }
    
    Logger.log('Row ' + (idx + 2) + ': name=' + name + ', email=' + email + ', priority=' + priority);
    
    dayNames.forEach(function(day) {
      var col = dayCols[day];
      if (col === -1) return;
      
      var cell = r[col];
      if (cell === null || cell === undefined || String(cell).trim() === '') {
        return; // empty = not available that day
      }
      
      var range = parseHoursRange(cell);
      if (!range) {
        Logger.log('  Skipping ' + day + ' for ' + email + ' - invalid hours: ' + cell);
        return;
      }
      
      schedules.push({
        name: name,
        email: email,
        workDays: [day],
        startMinutes: range.startMinutes,
        endMinutes: range.endMinutes,
        priority: priority,
        studies: studies
      });
      Logger.log('  Added ' + email + ' on ' + day + ': ' + range.startMinutes + '-' + range.endMinutes + ' mins (priority ' + priority + ')');
    });
  });
  
  Logger.log('Loaded ' + schedules.length + ' experimenter schedule entries');
  return schedules;
}

/**
 * Get experimenters available for a specific datetime using cached schedule data
 * Returns deduplicated list of emails
 */
function getAvailableExperimentersFromCache(dateTime, schedules, studyName) {
  var dayOfWeek = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][dateTime.getDay()];
  var slotTime = dateTime.getHours() * 60 + dateTime.getMinutes();
  
  var availableEmails = {};  // Use object to deduplicate
  
  schedules.forEach(function(exp) {
    if (exp.workDays.indexOf(dayOfWeek) === -1) return;
    if (!experimenterCoversStudy(exp.studies, studyName)) return;
    if (slotTime >= exp.startMinutes + _shiftStartBufferMin() && slotTime < exp.endMinutes) {
      availableEmails[exp.email.toLowerCase()] = true;  // Store as key to dedupe
    }
  });
  
  // Convert back to array
  var available = [];
  for (var email in availableEmails) {
    available.push(email);
  }
  
  return available;
}

/**
 * Get experimenters available for a specific datetime (legacy function, not used in batch generation)
 * @param {Date} dateTime - the slot datetime
 * @return {Array} array of experimenter email addresses
 */
function getAvailableExperimenters(dateTime) {
  var schedules = loadExperimenterSchedules();
  return getAvailableExperimentersFromCache(dateTime, schedules);
}

/** ============= Round-Robin Assignment ============= **/

/**
 * Get assignment counts for all experimenters from Bookings sheet
 * Returns an object mapping experimenter email to count of assignments
 */
function getExperimenterAssignmentCounts(studyName) {
  var sheets = _getSheets();
  var bookingsSheet = sheets.bookings;
  
  if (!bookingsSheet) {
    return {};
  }
  
  var data = bookingsSheet.getDataRange().getValues();
  if (data.length < 2) {
    return {};
  }
  
  var headers = data[0];
  var expCol = headers.indexOf('AssignedExperimenter');
  
  if (expCol === -1) {
    return {};
  }

  var wantStudy = String(studyName || '').trim().toLowerCase();
  var counts = {};
  
  for (var i = 1; i < data.length; i++) {
    var expEmail = String(data[i][expCol] || '').trim().toLowerCase();
    if (!expEmail) continue;
    if (wantStudy) {
      var rowStudy = studyFromBookingRow(headers, data[i]);
      var rowName = rowStudy && rowStudy.name ? String(rowStudy.name).trim().toLowerCase() : '';
      if (rowName && rowName !== wantStudy) continue;
    }
    counts[expEmail] = (counts[expEmail] || 0) + 1;
  }
  
  Logger.log('Current assignment counts' + (wantStudy ? ' for ' + studyName : '') + ': ' + JSON.stringify(counts));
  return counts;
}

/**
 * Get experimenter priority level
 * If experimenter has multiple rows with different priorities, returns the LOWEST number (highest priority)
 * @param {string} email - experimenter email
 * @return {number} priority level (1 = highest, 2 = backup, etc)
 */
function getExperimenterPriority(email, studyName) {
  try {
    var sheets = _getSheets();
    var expSheet = sheets.experimenters;
    
    if (!expSheet) return 999;
    
    var data = expSheet.getDataRange().getValues();
    if (data.length < 2) return 999;
    
    var headers = data[0];
    var emailCol = _experimenterColIndex(headers, 'Email');
    var priorityCol = _experimenterColIndex(headers, 'Priority');
    var studiesCol = _experimenterColIndex(headers, 'Studies');
    if (emailCol === -1) return 999;
    
    var wantEmail = String(email || '').trim().toLowerCase();
    var studyObj = studyName ? (typeof studyName === 'object' ? studyName : (getStudyByName(studyName) || studyName)) : null;
    var lowestPriority = 999;
    var foundMatch = false;
    
    for (var i = 1; i < data.length; i++) {
      var rowEmail = String(data[i][emailCol] || '').trim().toLowerCase();
      if (rowEmail === wantEmail) {
        if (studyObj && studiesCol !== -1) {
          var rowStudies = _parseStudyList(data[i][studiesCol]);
          if (!experimenterCoversStudy(rowStudies, studyObj)) continue;
        }
        foundMatch = true;
        var priority = priorityCol !== -1 ? _parsePriority(data[i][priorityCol]) : 999;
        if (priority < lowestPriority) {
          lowestPriority = priority;
        }
      }
    }
    
    if (foundMatch) {
      Logger.log('Priority for ' + email + (studyName ? ' (' + (studyObj && studyObj.name ? studyObj.name : studyName) + ')' : '') + ': ' + lowestPriority);
      return lowestPriority;
    }
    
    return 999;
  } catch (e) {
    Logger.log('Error getting experimenter priority: ' + e.message);
    return 999;
  }
}
/**
 * Select experimenter using round-robin with priority levels
 * Priority 1 experimenters are selected first (round-robin among themselves)
 * Priority 2+ only selected if no Priority 1 available
 * @param {Array} availableExperimenters - list of available experimenter emails
 * @param {Object} assignmentCounts - map of experimenter email to assignment count
 * @return {string} selected experimenter email
 */
function selectExperimenterRoundRobin(availableExperimenters, assignmentCounts, studyName) {
  if (!availableExperimenters || availableExperimenters.length === 0) {
    Logger.log('❌ No experimenters available');
    return null;
  }
  
  if (availableExperimenters.length === 1) {
    Logger.log('✓ Only one experimenter available: ' + availableExperimenters[0]);
    return availableExperimenters[0];
  }
  
  Logger.log('--- ROUND-ROBIN SELECTION ---');
  Logger.log('Available experimenters: ' + availableExperimenters.join(', '));
  
  // Group experimenters by priority
  var byPriority = {};
  availableExperimenters.forEach(function(email) {
    var priority = getExperimenterPriority(email, studyName);
    if (!byPriority[priority]) {
      byPriority[priority] = [];
    }
    byPriority[priority].push(email);
  });
  
  // Log the grouping
  for (var p in byPriority) {
    Logger.log('Priority ' + p + ': ' + byPriority[p].join(', '));
  }
  
  // Get the lowest priority number (highest priority) available
  var priorities = Object.keys(byPriority).map(Number).sort(function(a, b) { return a - b; });
  var highestPriority = priorities[0];
  
  Logger.log('Available priorities: ' + priorities.join(', ') + ' → selecting from priority ' + highestPriority);
  
  // Select from the highest priority group using round-robin
  var candidatePool = byPriority[highestPriority];
  
  Logger.log('Candidate pool (' + candidatePool.length + '): ' + candidatePool.join(', '));
  
  // Find experimenter with least assignments in this priority group
  var minCount = Infinity;
  var selectedExp = candidatePool[0];
  
  candidatePool.forEach(function(email) {
    var count = assignmentCounts[String(email || '').toLowerCase()] || 0;
    Logger.log('  ' + email + ': ' + count + ' assignments (this study)');
    if (count < minCount) {
      minCount = count;
      selectedExp = email;
    }
  });
  
  Logger.log('✓ Selected: ' + selectedExp + ' (priority ' + highestPriority + ', current count: ' + (assignmentCounts[selectedExp] || 0) + ')');
  Logger.log('-----------------------------');
  
  return selectedExp;
}

/**
 * Check if parent has a booking immediately before or after the given time
 * @param {string} parentEmail - parent's email
 * @param {Date} slotDateTime - the time slot being booked
 * @param {number} durationMinutes - duration of the appointment
 * @return {Object} {hasPrevious: boolean, previousExperimenter: string, hasNext: boolean, nextExperimenter: string}
 */
function checkAdjacentBookings(parentEmail, slotDateTime, durationMinutes) {
  var sheets = _getSheets();
  var bookingsSheet = sheets.bookings;
  
  var result = {
    hasPrevious: false,
    previousExperimenter: null,
    hasNext: false,
    nextExperimenter: null
  };
  
  if (!bookingsSheet) {
    return result;
  }
  
  var data = bookingsSheet.getDataRange().getValues();
  if (data.length < 2) {
    return result;
  }
  
  var headers = data[0];
  var emailCol = headers.indexOf('ParentEmail');
  var dateCol = headers.indexOf('StartDateTime');
  var expCol = headers.indexOf('AssignedExperimenter');
  var durationCol = headers.indexOf('DurationMins');
  
  if (emailCol === -1 || dateCol === -1 || expCol === -1) {
    return result;
  }
  
  var slotStart = slotDateTime.getTime();
  var slotEnd = slotStart + (durationMinutes * 60000);
  
  // Check all bookings for this parent
  for (var i = 1; i < data.length; i++) {
    var rowEmail = String(data[i][emailCol] || '').trim().toLowerCase();
    
    if (rowEmail === parentEmail.toLowerCase()) {
      var bookingDate = data[i][dateCol];
      if (!(bookingDate instanceof Date)) {
        bookingDate = new Date(bookingDate);
      }
      
      var bookingStart = bookingDate.getTime();
      var bookingDuration = Number(data[i][durationCol]) || 30;
      var bookingEnd = bookingStart + (bookingDuration * 60000);
      var experimenter = String(data[i][expCol] || '').trim();
      
      // Check if this booking is immediately before our slot
      if (bookingEnd === slotStart) {
        result.hasPrevious = true;
        result.previousExperimenter = experimenter;
        Logger.log('Found previous booking: ' + experimenter + ' ends at ' + new Date(bookingEnd));
      }
      
      // Check if this booking is immediately after our slot
      if (bookingStart === slotEnd) {
        result.hasNext = true;
        result.nextExperimenter = experimenter;
        Logger.log('Found next booking: ' + experimenter + ' starts at ' + new Date(bookingStart));
      }
    }
  }
  
  return result;
}

/**
 * Check calendar for conflicts and filter out experimenters who are already booked
 * @param {Array} experimenterEmails - list of potentially available experimenters
 * @param {Date} slotDateTime - the time slot to check
 * @return {Array} filtered list excluding experimenters with calendar conflicts
 */
function filterOutBookedExperimenters(experimenterEmails, slotDateTime, durationMinutes, calendarId) {
  Logger.log('filterOutBookedExperimenters called with ' + experimenterEmails.length + ' experimenters at ' + slotDateTime);
  
  if (!experimenterEmails || experimenterEmails.length === 0) {
    return [];
  }
  
  calendarId = calendarId || calendarIdForStudy(null);
  var duration = Number(durationMinutes) || 30;
  
  try {
    var cal = CalendarApp.getCalendarById(calendarId);
    if (!cal) {
      Logger.log('WARNING: Calendar not found: ' + calendarId + ', skipping conflict check');
      return experimenterEmails;
    }
    
    // Window is the real appointment length so 25- and 45-minute studies overlap correctly
    var slotEnd = new Date(slotDateTime.getTime() + duration * 60000);
    var events = cal.getEvents(slotDateTime, slotEnd);
    
    Logger.log('Found ' + events.length + ' calendar events at ' + slotDateTime);
    
    if (events.length === 0) {
      // No events at this time, all experimenters are available
      Logger.log('No conflicts found, all ' + experimenterEmails.length + ' experimenters available');
      return experimenterEmails;
    }
    
    // Build a set of emails that are busy at this time
    var busyEmails = {};
    events.forEach(function(event) {
      Logger.log('Checking event: ' + event.getTitle());
      var guests = event.getGuestList();
      Logger.log('  Event has ' + guests.length + ' guests');
      guests.forEach(function(guest) {
        if (guest.getGuestStatus && guest.getGuestStatus() === CalendarApp.GuestStatus.NO) {
          return;
        }
        var email = guest.getEmail().toLowerCase();
        Logger.log('  Guest: ' + email);
        busyEmails[email] = true;
      });
    });
    
    Logger.log('Busy emails: ' + JSON.stringify(Object.keys(busyEmails)));
    
    // Filter out busy experimenters
    var availableExperimenters = experimenterEmails.filter(function(email) {
      var isBooked = busyEmails[email.toLowerCase()];
      if (isBooked) {
        Logger.log('CONFLICT: Experimenter ' + email + ' is already booked at ' + slotDateTime);
      }
      return !isBooked;
    });
    
    Logger.log('After filtering: ' + availableExperimenters.length + ' experimenters still available');
    return availableExperimenters;
    
  } catch (e) {
    Logger.log('ERROR in filterOutBookedExperimenters: ' + e.message);
    Logger.log('Stack: ' + e.stack);
    // On error, return all experimenters (fail open rather than blocking everyone)
    return experimenterEmails;
  }
}

/**
 * Check if a specific experimenter is available at a given time (no calendar conflicts)
 * Used during booking to verify experimenter is still available
 * @param {string} experimenterEmail - email to check
 * @param {Date} slotDateTime - appointment start
 * @param {number} durationMinutes - duration of the appointment
 * @param {string} calendarId - study calendar ID
 * @return {boolean} true if experimenter is free, false if they have a conflict
 */
function isExperimenterAvailable(experimenterEmail, slotDateTime, durationMinutes, calendarId) {
  Logger.log('Checking if ' + experimenterEmail + ' is available at ' + slotDateTime);
  
  calendarId = calendarId || calendarIdForStudy(null);
  
  try {
    var cal = CalendarApp.getCalendarById(calendarId);
    if (!cal) {
      Logger.log('WARNING: Calendar not found, assuming experimenter is available');
      return true;
    }
    
    var slotEnd = new Date(slotDateTime.getTime() + durationMinutes * 60000);
    Logger.log('Checking calendar from ' + slotDateTime.toISOString() + ' to ' + slotEnd.toISOString());
    
    var events = cal.getEvents(slotDateTime, slotEnd);
    Logger.log('Found ' + events.length + ' events in this time slot');
    
    // Check if this experimenter is invited to any of these events
    for (var i = 0; i < events.length; i++) {
      var event = events[i];
      var eventTitle = event.getTitle();
      var eventStart = event.getStartTime();
      var eventEnd = event.getEndTime();
      
      Logger.log('Checking event ' + (i + 1) + ': "' + eventTitle + '" from ' + eventStart.toISOString() + ' to ' + eventEnd.toISOString());
      
      var guests = event.getGuestList();
      Logger.log('  Event has ' + guests.length + ' guests');
      
      for (var j = 0; j < guests.length; j++) {
        var guestEmail = guests[j].getEmail().toLowerCase();
        var guestStatus = guests[j].getGuestStatus();
        
        Logger.log('  Guest ' + (j + 1) + ': ' + guestEmail + ' (status: ' + guestStatus + ')');
        
        if (guestEmail === experimenterEmail.toLowerCase()) {
          // Found the experimenter - check their response status
          // Only consider it a conflict if they haven't declined
          if (guestStatus !== CalendarApp.GuestStatus.NO) {
            Logger.log('  ⚠️  CONFLICT FOUND: ' + experimenterEmail + ' is invited to "' + eventTitle + '" (status: ' + guestStatus + ')');
            return false;
          } else {
            Logger.log('  ℹ️  Experimenter declined "' + eventTitle + '" - not a conflict');
          }
        }
      }
    }
    
    Logger.log('✓ No conflicts found - ' + experimenterEmail + ' is available');
    return true;
    
  } catch (e) {
    Logger.log('ERROR checking experimenter availability: ' + e.message);
    Logger.log('Stack: ' + e.stack);
    // Fail safe: if we can't check, assume NOT available to prevent double-booking
    Logger.log('⚠️  Treating as unavailable due to error (fail-safe)');
    return false;
  }
}

/** ============= Slot generation with auto-assignment ============= **/

/**
 * Load experimenter date range overrides from ExperimenterDateRanges sheet
 * Returns array of {email, startDate, endDate, available}
 * @return {Array} Array of date range objects
 */
function loadExperimenterDateRanges() {
  var ss = _getSheets().ss;
  var rangeSheet = ss.getSheetByName('SpecialDates') || ss.getSheetByName('ExperimenterDateRanges');
  
  if (!rangeSheet) {
    Logger.log('SpecialDates sheet not found - no date overrides will be applied');
    return [];
  }
  
  var data = rangeSheet.getDataRange().getValues();
  
  if (data.length < 2) {
    Logger.log('No date range overrides found');
    return [];
  }
  
  var ranges = [];
  
  // Skip header row
  for (var i = 1; i < data.length; i++) {
    var email = String(data[i][0] || '').trim().toLowerCase();
    var startDate = data[i][1];
    var endDate = data[i][2];
    var available = String(data[i][3] || '').trim().toLowerCase();
    
    if (!email || !startDate || !endDate) {
      Logger.log('Skipping row ' + (i + 1) + ' - missing data');
      continue;
    }
    
    // Parse dates
    if (!(startDate instanceof Date)) {
      startDate = new Date(startDate);
    }
    if (!(endDate instanceof Date)) {
      endDate = new Date(endDate);
    }
    
    if (isNaN(startDate) || isNaN(endDate)) {
      Logger.log('Skipping row ' + (i + 1) + ' - invalid dates');
      continue;
    }
    
    // Normalize dates to start/end of day
    startDate.setHours(0, 0, 0, 0);
    endDate.setHours(23, 59, 59, 999);
    
    var isAvailable = (available === 'yes' || available === 'true' || available === '1');
    
    ranges.push({
      email: email,
      startDate: startDate,
      endDate: endDate,
      available: isAvailable
    });
    
    Logger.log('Loaded date range: ' + email + ' from ' + startDate.toISOString().split('T')[0] + ' to ' + endDate.toISOString().split('T')[0] + ' (available: ' + isAvailable + ')');
  }
  
  Logger.log('Loaded ' + ranges.length + ' date range overrides');
  return ranges;
}

/**
 * Check if an experimenter is available on a specific date based on date range overrides
 * @param {string} email - experimenter email
 * @param {Date} date - the date to check
 * @param {Array} dateRanges - array of date range objects
 * @return {boolean} true if available, false if overridden
 */
function isExperimenterAvailableOnDate(email, date, dateRanges) {
  var emailLower = email.toLowerCase();
  var dateTime = date.getTime();
  
  // Check all date ranges for this experimenter
  for (var i = 0; i < dateRanges.length; i++) {
    var range = dateRanges[i];
    
    if (range.email === emailLower) {
      // Check if this date falls within the range
      if (dateTime >= range.startDate.getTime() && dateTime <= range.endDate.getTime()) {
        // Found a matching range - return the availability status
        Logger.log('Date range match for ' + email + ' on ' + date.toISOString().split('T')[0] + ': available=' + range.available);
        return range.available;
      }
    }
  }
  
  // No override found - use default availability from schedule
  return true;
}

/**
 * Create daily slots for a range of days with automatic experimenter assignment
 */
function createDailySlots(startDateISO, numDays, startHour, endHour, intervalMinutes, studyName) {
  var ss = _getSheets();
  var slotsSheet = ss.slots;
  if (!slotsSheet) throw new Error('Slots sheet not found');

  const startDateParts = startDateISO.split("-").map((p) => parseInt(p.trim()))
  if (startDateParts.length !== 3) throw new Error('Invalid start date');

  var startDate = new Date(startDateParts[0], startDateParts[1] - 1, startDateParts[2]);
  if (isNaN(startDate)) throw new Error('Invalid start date');

  // Pre-load all experimenter data once
  var experimenterSchedules = loadExperimenterSchedules();
  
  // Load date range overrides
  var dateRanges = loadExperimenterDateRanges();
  var studyFilter = studyName ? (getStudyByName(studyName) || studyName) : '';
  var blackouts = loadLabBlackouts();
  
  var rows = [];
  var batchSize = 100; // Write in batches to avoid timeouts

  for (var d = 0; d < numDays; d++) {
    var day = new Date(startDate.getTime());
    day.setDate(day.getDate() + d);

    var dayStart = new Date(day.getFullYear(), day.getMonth(), day.getDate(), startHour, 0, 0);
    var dayEnd = new Date(day.getFullYear(), day.getMonth(), day.getDate(), endHour, 0, 0);
    var shiftBufferMin = Math.max(0, _shiftStartBufferMin());
    var firstSlotStart = new Date(dayStart.getTime() + shiftBufferMin * 60000);

    if (isLabBlackoutDate(dayStart, blackouts)) continue;

    for (var t = new Date(firstSlotStart.getTime()); t < dayEnd; t = new Date(t.getTime() + intervalMinutes*60000)) {
      // Get available experimenters for this time slot using pre-loaded data
      var availableExps = getAvailableExperimentersFromCache(t, experimenterSchedules, studyFilter);
      
      // Filter by date range overrides
      var filteredExps = [];
      for (var i = 0; i < availableExps.length; i++) {
        if (isExperimenterAvailableOnDate(availableExps[i], t, dateRanges)) {
          filteredExps.push(availableExps[i]);
        }
      }
      
      // Skip this slot if no experimenters are available after filtering
      if (filteredExps.length === 0) continue;
      
      // CRITICAL: Check if this slot would COMPLETE within experimenter availability
      // A slot should only be created if it can FINISH before experimenters stop working
      var slotStartMinutes = t.getHours() * 60 + t.getMinutes();
      var slotEndMinutes = slotStartMinutes + intervalMinutes;
      
      // Get the EARLIEST end time among available experimenters for this slot
      // We need the earliest because ALL experimenters working this slot must be available for its FULL duration
      var dayOfWeek = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][t.getDay()];
      var earliestEndTime = 24 * 60; // Start with end of day (11:59 PM in minutes)
      
      filteredExps.forEach(function(expEmail) {
        // Find all schedule entries for this experimenter on this day
        experimenterSchedules.forEach(function(exp) {
          if (exp.email.toLowerCase() === expEmail.toLowerCase() && 
              exp.workDays.indexOf(dayOfWeek) !== -1) {
            // This experimenter works this day - check if they're available for the ENTIRE slot
            if (slotStartMinutes >= exp.startMinutes + _shiftStartBufferMin() && slotStartMinutes < exp.endMinutes) {
              // They're available at the START - but will they be available at the END?
              if (exp.endMinutes < earliestEndTime) {
                earliestEndTime = exp.endMinutes;
              }
            }
          }
        });
      });
      
      // Skip this slot if it would end AFTER the earliest experimenter stops working
      // This ensures the ENTIRE appointment can be completed
      if (slotEndMinutes > earliestEndTime) {
        Logger.log('Skipping slot at ' + t.toISOString() + ' - would end at ' + slotEndMinutes + ' mins, but earliest end time is ' + earliestEndTime + ' mins');
        continue;
      }
      
      // Also check against the global day end as a safety backup
      var slotEnd = new Date(t.getTime() + intervalMinutes*60000);
      if (slotEnd > dayEnd) {
        continue;
      }
      
      var stamp = Utilities.formatDate(t, Session.getScriptTimeZone(), "yyyy-MM-dd'T'HHmm");
      var slotId = studyName ? (_studySlug(studyName) + '_' + stamp) : stamp;
      var expEmailsStr = filteredExps.join(',');
      
      // Set capacity equal to number of available experimenters
      var capacity = filteredExps.length;
      
      rows.push([
        slotId,           // [0] SlotID
        new Date(t),      // [1] StartDateTime
        capacity,         // [2] Capacity (matches number of experimenters!)
        0,                // [3] Booked
        expEmailsStr,     // [4] ExperimenterEmails
        intervalMinutes,  // [5] DurationMins
        studyName || ''   // [6] Study
      ]);
    }
    
    // Log progress every 5 days
    if ((d + 1) % 5 === 0) {
      Logger.log('Generated slots for ' + (d + 1) + ' days...');
    }
  }

  // Check if sheet is empty or needs headers
  var existingData = slotsSheet.getDataRange().getValues();
  var hasHeaders = existingData.length > 0 && existingData[0][0] === 'SlotID';
  
  if (!hasHeaders) {
    // Sheet is empty or corrupted - set up headers
    slotsSheet.clearContents();
    slotsSheet.getRange(1,1,1,7).setValues([['SlotID','StartDateTime','Capacity','Booked','ExperimenterEmails','DurationMins','Study']]);
    slotsSheet.getRange(1,1,1,7).setFontWeight('bold').setBackground('#4285f4').setFontColor('#ffffff');
    existingData = [['SlotID','StartDateTime','Capacity','Booked','ExperimenterEmails','DurationMins','Study']];
  } else {
    ensureSlotsStudyColumn(slotsSheet);
  }
  
  // Build a Set of existing SlotIDs to avoid duplicates
  var existingSlotIds = {};
  for (var i = 1; i < existingData.length; i++) {
    existingSlotIds[existingData[i][0]] = true;
  }
  
  // Filter out slots that already exist
  var newRows = rows.filter(function(row) {
    return !existingSlotIds[row[0]];
  });
  
  Logger.log('Generated ' + rows.length + ' total slots, ' + newRows.length + ' are new (not duplicates)');

  if (newRows.length > 0) {
    // Append new slots at the end
    var nextRow = slotsSheet.getLastRow() + 1;
    slotsSheet.getRange(nextRow, 1, newRows.length, 7).setValues(newRows);
    Logger.log('Appended ' + newRows.length + ' new slots starting at row ' + nextRow);
  } else {
    Logger.log('No new slots to add (all slots already exist)');
  }

  return { inserted: newRows.length, skippedDuplicates: rows.length - newRows.length };
}

/**
 * Reconcile Slots sheet with existing Bookings
 * Call this after regenerating slots to restore booked counts
 */
function reconcileBookingsWithSlots() {
  var sheets = _getSheets();
  var slotsSheet = sheets.slots;
  var bookingsSheet = sheets.bookings;
  
  if (!slotsSheet || !bookingsSheet) {
    Logger.log('Required sheets not found');
    return;
  }
  
  // Get all bookings
  var bookingsData = bookingsSheet.getDataRange().getValues();
  if (bookingsData.length < 2) {
    Logger.log('No bookings to reconcile');
    return;
  }
  
  var bookingsHeaders = bookingsData[0];
  var slotIdCol = bookingsHeaders.indexOf('SlotID');
  
  if (slotIdCol === -1) {
    Logger.log('SlotID column not found in Bookings');
    return;
  }
  
  // Count bookings per slot
  var bookingCounts = {};
  for (var i = 1; i < bookingsData.length; i++) {
    var slotId = bookingsData[i][slotIdCol];
    bookingCounts[slotId] = (bookingCounts[slotId] || 0) + 1;
  }
  
  Logger.log('Found bookings for ' + Object.keys(bookingCounts).length + ' slots');
  
  // Update Slots sheet
  var slotsData = slotsSheet.getDataRange().getValues();
  
  for (var i = 1; i < slotsData.length; i++) {
    var slotId = slotsData[i][0]; // SlotID is column A
    var count = bookingCounts[slotId] || 0;
    
    if (count > 0) {
      slotsSheet.getRange(i + 1, 4).setValue(count); // Column D (Booked)
      Logger.log('Updated slot ' + slotId + ': ' + count + ' booking(s)');
    }
  }
  
  Logger.log('Reconciliation complete');
}
/** ============= Web app serving ============= **/

function doGet(e) {
  var html = HtmlService.createHtmlOutputFromFile('Index').setTitle('Mind & Culture Lab Booking');
  html.addMetaTag('viewport','width=device-width, initial-scale=1');
  return html;
}

/** ============= API functions used by client ============= **/

function getAvailableSlots(rangeStartISO, rangeEndISO, studyName) {
  try {
    var cfg = _getSettings();
    var sheets = _getSheets();
    var slotsSheet = sheets.slots;
    
    if (!slotsSheet) {
      Logger.log('Slots sheet not found');
      return [];
    }

    var data = slotsSheet.getDataRange().getValues();
    
    if (data.length < 2) {
      Logger.log('No slots data found - only ' + data.length + ' row(s)');
      return [];
    }

    var headers = data[0];
    var rows = data.slice(1);
    var studyCol = headers.indexOf('Study');
    var wantStudy = studyName ? String(studyName).trim().toLowerCase() : '';

    var start = rangeStartISO ? new Date(rangeStartISO) : new Date();
    start.setHours(0,0,0,0);
    var end = rangeEndISO ? new Date(rangeEndISO) : new Date(start.getTime() + cfg.DAYS_AHEAD*24*60*60*1000);
    end.setHours(23,59,59,999);

    var slotStudy = wantStudy ? getStudyByName(studyName) : null;
    var calendarId = calendarIdForStudy(slotStudy);
    Logger.log('Fetching calendar events from ' + start + ' to ' + end + (wantStudy ? ' for study ' + studyName : ''));
    var cal = calendarId ? CalendarApp.getCalendarById(calendarId) : null;
    var allEvents = cal ? cal.getEvents(start, end) : [];
    Logger.log('Found ' + allEvents.length + ' total calendar events in range');
    
    // Real overlap, not a fixed 30-minute grid, so a 45-minute booking hides a 25-minute slot
    var busyEvents = [];
    allEvents.forEach(function(event) {
      var guests = event.getGuestList();
      var guestEmails = {};
      guests.forEach(function(g) {
        if (g.getGuestStatus && g.getGuestStatus() === CalendarApp.GuestStatus.NO) return;
        guestEmails[g.getEmail().toLowerCase()] = true;
      });
      if (Object.keys(guestEmails).length === 0) return;
      busyEvents.push({
        start: event.getStartTime().getTime(),
        end: event.getEndTime().getTime(),
        emails: guestEmails
      });
    });

    var results = [];
    var blackouts = loadLabBlackouts();
    var dateRanges = loadExperimenterDateRanges();
    var schedules = loadExperimenterSchedules();
    rows.forEach(function(r, i) {
      var slotId = r[0];
      var startDT = r[1];
      var capacity = Number(r[2] ?? 0);
      var booked = Number(r[3] ?? 0);
      var expEmails = (r[4] ?? '').toString();
      var duration = Number(r[5]) ?? 30;
      var rowStudy = studyCol !== -1 ? String(r[studyCol] || '').trim() : '';
      
      if (wantStudy && rowStudy.toLowerCase() !== wantStudy) return;
      
      if (!(startDT instanceof Date)) {
        startDT = new Date(startDT);
      }
      
      if (isNaN(startDT)) {
        Logger.log('Invalid date in row ' + (i+2) + ': ' + r[1]);
        return;
      }
      
      if (startDT < start || startDT > end) return;
      if (isLabBlackoutDate(startDT, blackouts)) return;
      
      var expList = expEmails.split(',').map(function(s){ return s.trim(); }).filter(Boolean);
      var studyForSlot = slotStudy || wantStudy || rowStudy;
      var eligible = getAvailableExperimentersFromCache(startDT, schedules, studyForSlot);
      expList = expList.filter(function(email) {
        if (!isExperimenterAvailableOnDate(email, startDT, dateRanges)) return false;
        return eligible.indexOf(String(email).toLowerCase()) !== -1;
      });
      if (expList.length === 0) return;
      var slotStartMs = startDT.getTime();
      var slotEndMs = slotStartMs + duration * 60000;
      
      var availableExps = expList.filter(function(email) {
        var em = email.toLowerCase();
        for (var e = 0; e < busyEvents.length; e++) {
          var ev = busyEvents[e];
          if (slotStartMs < ev.end && slotEndMs > ev.start && ev.emails[em]) {
            return false;
          }
        }
        return true;
      });
      
      var actualCapacity = Math.min(capacity, availableExps.length);
      var remaining = Math.max(0, actualCapacity - booked);
      
      if (remaining > 0) {
        results.push({
          slotId: slotId,
          startISO: startDT.toISOString(),
          capacity: actualCapacity,
          booked: booked,
          remaining: remaining,
          experimenterEmails: availableExps.join(','),
          availableExperimenterCount: availableExps.length,
          duration: duration,
          study: rowStudy,
          sheetRow: i + 2
        });
      }
    });

    results.sort(function(a,b){ return new Date(a.startISO) - new Date(b.startISO); });
    Logger.log('Returning ' + results.length + ' available slots');
    return results;
  } catch (e) {
    Logger.log('Error in getAvailableSlots: ' + e.message);
    return [];
  }
}
// Modified bookSlot to accept parentName as first parameter
function bookSlot(slotId, parentName, parentEmail, childFirstName, childAge, childGender) {
  var lock = LockService.getScriptLock();
  lock.waitLock(5000);

  try {
    var sheets = _getSheets();
    var slotsSheet = sheets.slots;
    var bookingsSheet = sheets.bookings;
    if (!slotsSheet) throw new Error('Slots sheet missing');
    if (!bookingsSheet) {
      bookingsSheet = sheets.ss.insertSheet('Bookings');
      bookingsSheet.appendRow(['BookingDate','SlotID','StartDateTime','ParentName','ParentEmail','ChildFirstName','ChildAge','ChildGender','AssignedExperimenter','CalendarEventId','DurationMins','ReminderSent']);
    }

    var data = slotsSheet.getDataRange().getValues();
    var headers = data[0];
    var rows = data.slice(1);

    var found = null;
    var rowIndex = -1;
    for (var i=0;i<rows.length;i++){
      if (rows[i][0] == slotId) { found = rows[i]; rowIndex = i+2; break; }
    }
    if (!found) return { success:false, message: 'Slot not found' };

    var startDT = found[1];
    var capacity = Number(found[2]) || 0;
    var booked = Number(found[3]) || 0;
    var expEmails = (found[4] || '').toString();
    var duration = Number(found[5]) || 30;
    var studyCol = headers.indexOf('Study');
    var slotStudyName = studyCol !== -1 ? String(found[studyCol] || '').trim() : '';
    var slotStudy = getStudyByName(slotStudyName);
    var studyCal = calendarIdForStudy(slotStudy);
    
    if (!(startDT instanceof Date)) {
      startDT = new Date(startDT);
    }

    if (booked >= capacity) {
      return { success:false, message: 'Slot is full' };
    }

    var studyFilter = slotStudy || slotStudyName;
    var blackouts = loadLabBlackouts();
    if (isLabBlackoutDate(startDT, blackouts)) {
      return { success: false, message: 'This date is closed for a lab blackout.' };
    }

    // Parse experimenter list and keep only people currently eligible for this date, time, and study
    var expList = expEmails.split(',').map(function(s){ return s.trim(); }).filter(Boolean);
    var bookingSchedules = loadExperimenterSchedules();
    var bookingDateRanges = loadExperimenterDateRanges();
    var eligibleAtSlot = getAvailableExperimentersFromCache(startDT, bookingSchedules, studyFilter);
    expList = expList.filter(function(email) {
      if (!isExperimenterAvailableOnDate(email, startDT, bookingDateRanges)) return false;
      return eligibleAtSlot.indexOf(String(email || '').toLowerCase()) !== -1;
    });
    Logger.log('Original experimenters for slot: ' + expList.join(', '));
    
    var availableExps = filterOutBookedExperimenters(expList, startDT, duration, studyCal);
    Logger.log('Available experimenters after calendar check: ' + availableExps.join(', '));

    function _emailInList(list, email) {
      var want = String(email || '').trim().toLowerCase();
      for (var i = 0; i < list.length; i++) {
        if (String(list[i] || '').trim().toLowerCase() === want) return true;
      }
      return false;
    }
    function _bestPriorityPool(list) {
      var best = Infinity;
      var pri = {};
      list.forEach(function(email) {
        var p = getExperimenterPriority(email, studyFilter);
        pri[String(email).toLowerCase()] = p;
        if (p < best) best = p;
      });
      return list.filter(function(email) {
        return pri[String(email).toLowerCase()] === best;
      });
    }
    
    // Check if there are any available experimenters
    if (availableExps.length === 0) {
      return { 
        success: false, 
        message: 'No experimenters available at this time. All experimenters have conflicting appointments.' 
      };
    }
    
    // Check for adjacent bookings by this parent for continuity
    var adjacentBookings = checkAdjacentBookings(parentEmail, startDT, duration);
    var assigned = null;
    var foundAvailable = false;
    
    // CRITICAL: Re-check calendar conflicts right before assignment to prevent race conditions
    Logger.log('Re-checking calendar conflicts for ' + availableExps.length + ' experimenters at ' + startDT);
    availableExps = filterOutBookedExperimenters(availableExps, startDT, duration, studyCal);
    Logger.log('After final conflict check: ' + availableExps.length + ' experimenters still available');
    
    if (availableExps.length === 0) {
      return { 
        success: false, 
        message: 'No experimenters available at this time (all have calendar conflicts). Please try a different time slot.' 
      };
    }
    
    var priorityPool = _bestPriorityPool(availableExps);
    Logger.log('Highest-priority available pool: ' + priorityPool.join(', '));

    // Same-parent continuity only if that RA is in the highest-priority pool
    if (adjacentBookings.hasPrevious && adjacentBookings.previousExperimenter) {
      Logger.log('Parent has previous booking with: ' + adjacentBookings.previousExperimenter);
      if (_emailInList(priorityPool, adjacentBookings.previousExperimenter) &&
          isExperimenterAvailable(adjacentBookings.previousExperimenter, startDT, duration, studyCal)) {
        assigned = adjacentBookings.previousExperimenter;
        foundAvailable = true;
        Logger.log('Using same experimenter for continuity: ' + assigned);
      } else {
        Logger.log('Previous experimenter is not highest priority or not free; using priority assignment');
      }
    }
    
    if (!foundAvailable && adjacentBookings.hasNext && adjacentBookings.nextExperimenter) {
      Logger.log('Parent has next booking with: ' + adjacentBookings.nextExperimenter);
      if (_emailInList(priorityPool, adjacentBookings.nextExperimenter) &&
          isExperimenterAvailable(adjacentBookings.nextExperimenter, startDT, duration, studyCal)) {
        assigned = adjacentBookings.nextExperimenter;
        foundAvailable = true;
        Logger.log('Using same experimenter for continuity: ' + assigned);
      } else {
        Logger.log('Next experimenter is not highest priority or not free; using priority assignment');
      }
    }
    
    if (!foundAvailable) {
      Logger.log('Assigning from priority pool (lower Priority number wins; round-robin only inside that group)');
      
      var assignmentCounts = getExperimenterAssignmentCounts(slotStudyName);
      
      var verifyList = priorityPool.length ? priorityPool : availableExps;
      var trulyAvailable = [];
      for (var i = 0; i < verifyList.length; i++) {
        var candidate = verifyList[i];
        Logger.log('Final verification for candidate: ' + candidate);
        if (isExperimenterAvailable(candidate, startDT, duration, studyCal)) {
          trulyAvailable.push(candidate);
          Logger.log('  Confirmed available');
        } else {
          Logger.log('  Conflict — skipping');
        }
      }
      if (trulyAvailable.length === 0 && verifyList !== availableExps) {
        Logger.log('Highest-priority pool all busy; not falling through to lower priority');
      }
      
      if (trulyAvailable.length === 0) {
        Logger.log('CRITICAL: All experimenters have calendar conflicts');
        return { 
          success: false, 
          message: 'No experimenters available at this time (all have calendar conflicts). Please try a different time slot.' 
        };
      }
      
      // Select using round-robin
      assigned = selectExperimenterRoundRobin(trulyAvailable, assignmentCounts, studyFilter);
      foundAvailable = true;
      Logger.log('✓ Round-robin assigned experimenter: ' + assigned);
    }

    if (!foundAvailable || !assigned) {
      Logger.log('ERROR: No experimenter could be assigned');
      return { 
        success: false, 
        message: 'Unable to assign an experimenter at this time. Please try a different time slot.' 
      };
    }
    
    // FINAL SAFETY CHECK: One last verification before creating the calendar event
    Logger.log('FINAL SAFETY CHECK for assigned experimenter: ' + assigned);
    if (!isExperimenterAvailable(assigned, startDT, duration, studyCal)) {
      Logger.log('CRITICAL ERROR: Assigned experimenter ' + assigned + ' has a conflict at final check!');
      return { 
        success: false, 
        message: 'Calendar conflict detected. This time slot is no longer available. Please try a different time.' 
      };
    }
    Logger.log('✓ Final safety check passed - proceeding with booking');

    // Increment booked count
    slotsSheet.getRange(rowIndex, 4).setValue(booked + 1);
    
    // CRITICAL: Add a small delay and re-check one more time to catch any race conditions
    // This helps if two people are booking simultaneously
    Utilities.sleep(500); // 500ms delay
    
    Logger.log('Post-delay verification for ' + assigned + ' at ' + startDT);
    if (!isExperimenterAvailable(assigned, startDT, duration, studyCal)) {
      Logger.log('RACE CONDITION DETECTED: Experimenter became unavailable during booking process');
      // Rollback the slot increment
      slotsSheet.getRange(rowIndex, 4).setValue(booked);
      return {
        success: false,
        message: 'This time slot was just booked by another user. Please select a different time.'
      };
    }
    
    var timestamp = new Date();
    bookingsSheet.appendRow([
      timestamp,
      slotId,
      startDT,
      parentName,
      parentEmail,
      childFirstName,
      childAge,
      childGender,
      assigned,
      '',
      duration,
      false  // ReminderSent - initially false
    ]);

    var cfg = _getSettings();
    var cal = studyCal ? CalendarApp.getCalendarById(studyCal) : null;
    if (!cal) throw new Error('No Google Calendar ID on the Studies row for "' + (slotStudyName || 'this study') + '".');
    var endDT = new Date(startDT.getTime() + duration*60000);
    var eventTitle = slotStudyName || 'Mind & Culture Lab Study';
    var description = 'Parent: ' + parentName + '\nChild name: ' + childFirstName + '\nAge: ' + childAge + '\nGender: ' + childGender + '\nParent email: ' + parentEmail + '\nStudy: ' + eventTitle;
    
    Logger.log('Creating calendar event: ' + eventTitle + ' from ' + startDT.toISOString() + ' to ' + endDT.toISOString());
    var event = cal.createEvent(eventTitle, startDT, endDT, {description: description});
    if (slotStudy && slotStudy.color) {
      applyStudyEventColor(event, slotStudy.color);
    }
    Logger.log('Calendar event created successfully with ID: ' + event.getId());
    
    var guests = [];
    if (parentEmail) guests.push(parentEmail);
    if (assigned) guests.push(assigned);
    guests.forEach(function(g){
      try { event.addGuest(g); } catch(e){ 
        Logger.log('Error adding guest ' + g + ': ' + e.message);
      }
    });

    var eventId = event.getId();
    var lastRow = bookingsSheet.getLastRow();
    bookingsSheet.getRange(lastRow, 10).setValue(eventId);

    if (parentEmail) {
          var zoomLink = getExperimenterZoomLink(assigned);
          var phoneNumber = getExperimenterPhoneNumber(assigned);
          
          var emailData = {
            PARENT_NAME: parentName || getNameFromEmail(parentEmail),
            CHILD_NAME: childFirstName,
            CHILD_AGE: childAge || 'Not provided',
            CHILD_GENDER: childGender || 'Not specified',
            PARENT_EMAIL: parentEmail,
            DATE_TIME: Utilities.formatDate(startDT, Session.getScriptTimeZone(), 'EEEE, MMMM d, yyyy \'at\' h:mm a'),
            DATE: Utilities.formatDate(startDT, Session.getScriptTimeZone(), 'EEEE, MMMM d, yyyy \'at\' h:mm a'),
            TIME: Utilities.formatDate(startDT, Session.getScriptTimeZone(), 'h:mm a'),
            DURATION: duration,
            EXPERIMENTER: assigned || 'TBD',
            EXPERIMENTER_NAME: getExperimenterName(assigned),
            EXPERIMENTER_PHONE: phoneNumber || '[Will be provided in reminder email]',
            ZOOM_LINK: zoomLink || '[Will be provided in reminder email]',
            CONSENT_FORM_URL: consentUrlForStudy(slotStudy, parentEmail, childFirstName),
            STUDY_NAME: eventTitle,
            LAB_NAME: cfg.LAB_NAME || 'Mind & Culture Lab',
            LAB_ADDRESS: cfg.LAB_ADDRESS || '',
            LAB_WEBSITE: cfg.LAB_WEBSITE || '',
            LAB_FACEBOOK: cfg.LAB_FACEBOOK || '',
            PRINCIPAL_INVESTIGATOR: cfg.PRINCIPAL_INVESTIGATOR || 'Dorsa Amir',
            PROTOCOL_NUMBER: cfg.PROTOCOL_NUMBER || ''
          };
          
          // ===== EMAIL TO PARENT =====
          var subject = cfg.EMAIL_BOOKING_SUBJECT || 'Booking confirmation: ' + emailData.DATE_TIME;
          var plainBody = cfg.EMAIL_BOOKING_BODY;
          var htmlBody = cfg.EMAIL_BOOKING_BODY_HTML || '';
          
          if (!plainBody) {
            // Fallback to default template if none configured
            plainBody = 'Thank you — your booking with the Mind & Culture Lab is confirmed.\n\n' +
                'Study: {STUDY_NAME}\n' +
                'When: {DATE_TIME}\n' +
                'Duration: {DURATION} minutes\n' +
                'Assigned experimenter: {EXPERIMENTER_NAME}\n\n' +
                'Please complete the consent form before the appointment:\n{CONSENT_FORM_URL}\n\n' +
                'If you need to cancel please contact us at {LAB_EMAIL}.';
          }
          
          // Fill in placeholders
          plainBody = fillEmailTemplate(plainBody, emailData);
          subject = fillEmailTemplate(subject, emailData);
          
          // If no HTML template configured, create a default one
          if (!htmlBody || !htmlBody.trim()) {
            htmlBody = '<div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">' +
                '<div style="background: #EBF5FB; border-left: 4px solid #1B4F72; padding: 15px; margin-bottom: 20px;">' +
                '<h2 style="color: #1B4F72; margin: 0;">Booking Confirmed ✓</h2>' +
                '</div>' +
                '<p>Thank you — your booking with the Mind & Culture Lab is confirmed.</p>' +
                '<table style="width: 100%; border-collapse: collapse; margin: 20px 0;">' +
                '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>When:</strong></td><td style="padding: 8px;">{DATE_TIME}</td></tr>' +
                '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Duration:</strong></td><td style="padding: 8px;">{DURATION} minutes</td></tr>' +
                '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Assigned experimenter:</strong></td><td style="padding: 8px;">{EXPERIMENTER_NAME}</td></tr>' +
                '</table>' +
                '<p>If you need to cancel, please contact us.</p>' +
                '<p>Best regards,<br><strong>{LAB_NAME}</strong></p>' +
                '</div>';
          }
          
          htmlBody = fillEmailTemplate(htmlBody, emailData);
          plainBody = appendConsentIfMissing(plainBody, emailData.CONSENT_FORM_URL, false);
          htmlBody = appendConsentIfMissing(htmlBody, emailData.CONSENT_FORM_URL, true);
          
          // Send to parent
          MailApp.sendEmail({
            to: parentEmail,
            subject: subject,
            body: plainBody,
            htmlBody: htmlBody
          });
          
          Logger.log('Sent HTML booking confirmation email to parent: ' + parentEmail);
          
          // ===== EMAIL TO EXPERIMENTER =====
          if (assigned) {
            try {
              var expSubject = cfg.EMAIL_BOOKING_EXPERIMENTER_SUBJECT || 'New Appointment: ' + emailData.DATE_TIME;
              var expPlainBody = cfg.EMAIL_BOOKING_EXPERIMENTER_BODY;
              var expHtmlBody = cfg.EMAIL_BOOKING_EXPERIMENTER_BODY_HTML || '';
              
              if (!expPlainBody) {
                expPlainBody = 'You have been assigned a new Mind & Culture Lab appointment.\n\n' +
                    'Details:\n' +
                    'Child: {CHILD_NAME} ({CHILD_AGE})\n' +
                    'Parent: {PARENT_NAME} ({PARENT_EMAIL})\n' +
                    'Date/Time: {DATE_TIME}\n' +
                    'Duration: {DURATION} minutes\n\n' +
                    'Please confirm your availability.';
              }
              
              if (!expHtmlBody || !expHtmlBody.trim()) {
                expHtmlBody = '<div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">' +
                    '<div style="background: #EBF5FB; border-left: 4px solid #1B4F72; padding: 15px; margin-bottom: 20px;">' +
                    '<h2 style="color: #1B4F72; margin: 0;">New Appointment Assigned</h2>' +
                    '</div>' +
                    '<p>You have been assigned a new appointment.</p>' +
                    '<table style="width: 100%; border-collapse: collapse; margin: 20px 0;">' +
                    '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Child:</strong></td><td style="padding: 8px;">{CHILD_NAME} ({CHILD_AGE})</td></tr>' +
                    '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Child Gender:</strong></td><td style="padding: 8px;">{CHILD_GENDER}</td></tr>' +
                    '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Parent:</strong></td><td style="padding: 8px;">{PARENT_NAME}</td></tr>' +
                    '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Parent Email:</strong></td><td style="padding: 8px;"><a href="mailto:{PARENT_EMAIL}">{PARENT_EMAIL}</a></td></tr>' +
                    '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Date/Time:</strong></td><td style="padding: 8px;">{DATE_TIME}</td></tr>' +
                    '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Duration:</strong></td><td style="padding: 8px;">{DURATION} minutes</td></tr>' +
                    '</table>' +
                    '<p>This appointment has been added to your calendar.</p>' +
                    '<p>Best regards,<br><strong>{LAB_NAME}</strong></p>' +
                    '</div>';
              }
              
              expPlainBody = fillEmailTemplate(expPlainBody, emailData);
              expSubject = fillEmailTemplate(expSubject, emailData);
              expHtmlBody = fillEmailTemplate(expHtmlBody, emailData);
              
              MailApp.sendEmail({
                to: assigned,
                subject: expSubject,
                body: expPlainBody,
                htmlBody: expHtmlBody
              });
              
              Logger.log('Sent HTML booking confirmation email to experimenter: ' + assigned);
            } catch (e) {
              Logger.log('Error sending email to experimenter: ' + e.message);
            }
          }
          
          // ===== EMAIL TO LAB (same as experimenter) =====
          var labEmail = cfg.LAB_EMAIL;
          Logger.log('Checking lab email - LAB_EMAIL config value: ' + (labEmail || 'NOT SET'));
          
          if (labEmail && labEmail.trim()) {
            try {
              Logger.log('Sending same email to lab as experimenter: ' + labEmail);
              
              // Use the same email content as experimenter
              MailApp.sendEmail({
                to: labEmail,
                subject: expSubject,
                body: expPlainBody,
                htmlBody: expHtmlBody
              });
              
              Logger.log('✓ Successfully sent HTML booking confirmation email to lab: ' + labEmail);
            } catch (e) {
              Logger.log('✗ ERROR sending email to lab: ' + e.message);
              Logger.log('Stack trace: ' + e.stack);
            }
          } else {
            Logger.log('⚠️ LAB_EMAIL not configured in Settings sheet - skipping lab notification email');
          }
          
          notifyExperimenterSlack(cfg, assigned, emailData);
        }

        return { success:true, eventId: eventId, assignedExperimenter: assigned };

      } catch (e) {
        Logger.log('Error in bookSlot: ' + e.message);
        Logger.log('Stack: ' + e.stack);
        return { success: false, message: 'Error processing booking: ' + e.message };
      } finally {
        lock.releaseLock();
      }
    }

/** ============= Automated Reminder Emails ============= **/

/**
 * Send reminder emails for appointments happening in approximately 24 hours
 * This function should be triggered by a time-based trigger (hourly or daily)
 */
/**
 * Send reminder emails for appointments happening in approximately 24 hours
 * This function should be triggered by a time-based trigger (every 4 hours recommended)
 * 
 * Time Window Logic:
 * - Checks for appointments 20-28 hours in the future
 * - This 8-hour window ensures all appointments get caught when running every 4 hours
 * - The ReminderSent flag prevents duplicate emails
 */
function sendReminderEmails() {
  Logger.log('=== STARTING REMINDER EMAIL BATCH PROCESS ===');
  Logger.log('Current time: ' + new Date().toISOString());
  
  var sheets = _getSheets();
  var bookingsSheet = sheets.bookings;
  
  if (!bookingsSheet) {
    Logger.log('ERROR: Bookings sheet not found');
    return;
  }
  
  var data = bookingsSheet.getDataRange().getValues();
  if (data.length < 2) {
    Logger.log('No bookings to process (sheet is empty or only has headers)');
    return;
  }
  
  var headers = data[0];
  var dateCol = headers.indexOf('StartDateTime');
  var parentNameCol = headers.indexOf('ParentName');
  var parentEmailCol = headers.indexOf('ParentEmail');
  var childNameCol = headers.indexOf('ChildFirstName');
  var childAgeCol = headers.indexOf('ChildAge');
  var expCol = headers.indexOf('AssignedExperimenter');
  var durationCol = headers.indexOf('DurationMins');
  var reminderSentCol = headers.indexOf('ReminderSent');
  
  if (dateCol === -1 || parentEmailCol === -1) {
    Logger.log('ERROR: Required columns not found (StartDateTime or ParentEmail missing)');
    return;
  }
  
  if (reminderSentCol === -1) {
    Logger.log('WARNING: ReminderSent column not found - reminders may be sent multiple times!');
  }
  var consentNudgeCol = _ensureHeaderColumn(bookingsSheet, 'ConsentNudgeSent');
  data = bookingsSheet.getDataRange().getValues();
  headers = data[0];
  reminderSentCol = headers.indexOf('ReminderSent');
  consentNudgeCol = headers.indexOf('ConsentNudgeSent');
  dateCol = headers.indexOf('StartDateTime');
  parentNameCol = headers.indexOf('ParentName');
  parentEmailCol = headers.indexOf('ParentEmail');
  childNameCol = headers.indexOf('ChildFirstName');
  childAgeCol = headers.indexOf('ChildAge');
  expCol = headers.indexOf('AssignedExperimenter');
  durationCol = headers.indexOf('DurationMins');
  
  var now = new Date();
  var startWindow = new Date(now.getTime() + 20 * 60 * 60 * 1000);
  var endWindow = new Date(now.getTime() + 28 * 60 * 60 * 1000);
  var nudgeStart = new Date(now.getTime() + 44 * 60 * 60 * 1000);
  var nudgeEnd = new Date(now.getTime() + 52 * 60 * 60 * 1000);
  
  Logger.log('Checking for appointments between:');
  Logger.log('  24h window: ' + startWindow.toISOString() + ' to ' + endWindow.toISOString());
  Logger.log('  48h consent nudge: ' + nudgeStart.toISOString() + ' to ' + nudgeEnd.toISOString());
  
  var sentCount = 0;
  var skippedCount = 0;
  var alreadySentCount = 0;
  var errorCount = 0;
  var totalInWindow = 0;
  var nudgeCount = 0;
  
  // Process each booking
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var startDT = row[dateCol];
    
    if (!(startDT instanceof Date)) {
      startDT = new Date(startDT);
    }
    
    if (isNaN(startDT)) {
      Logger.log('Row ' + (i + 1) + ': Invalid date format, skipping');
      errorCount++;
      continue;
    }

    var parentName = row[parentNameCol] || '';
    var parentEmail = row[parentEmailCol] || '';
    var childName = row[childNameCol] || '';
    var childAge = childAgeCol !== -1 ? row[childAgeCol] : '';
    var experimenter = expCol !== -1 ? row[expCol] : '';
    var duration = durationCol !== -1 ? (Number(row[durationCol]) || 30) : 30;
    var study = studyFromBookingRow(headers, row);

    if (startDT >= nudgeStart && startDT <= nudgeEnd && parentEmail) {
      var nudgeSent = consentNudgeCol !== -1 ? row[consentNudgeCol] : false;
      if (!(nudgeSent === true || nudgeSent === 'TRUE' || nudgeSent === 'true')) {
        if (!hasConsentForm(parentEmail, childName, startDT, study)) {
          Logger.log('Row ' + (i + 1) + ': Sending 48h consent nudge to ' + parentEmail);
          if (sendReminderEmail(parentName, parentEmail, childName, childAge, experimenter, startDT, duration, study, { isTwoDayNudge: true })) {
            if (consentNudgeCol !== -1) bookingsSheet.getRange(i + 1, consentNudgeCol + 1).setValue(true);
            nudgeCount++;
          }
        }
      }
    }
    
    // Check if appointment is in the 20-28 hour window
    if (startDT < startWindow || startDT > endWindow) {
      continue; // Not in window
    }
    
    totalInWindow++;
    
    // Check if reminder already sent
    var reminderSent = reminderSentCol !== -1 ? row[reminderSentCol] : false;
    if (reminderSent === true || reminderSent === 'TRUE' || reminderSent === 'true') {
      Logger.log('Row ' + (i + 1) + ': Reminder already sent for ' + Utilities.formatDate(startDT, Session.getScriptTimeZone(), 'MMM dd hh:mm a') + ', skipping');
      alreadySentCount++;
      continue;
    }
    
    if (!parentEmail) {
      Logger.log('Row ' + (i + 1) + ': No parent email, skipping');
      skippedCount++;
      continue;
    }
    
    // Send reminder email
    Logger.log('Row ' + (i + 1) + ': Sending reminder to ' + parentEmail + ' for ' + Utilities.formatDate(startDT, Session.getScriptTimeZone(), 'MMM dd, yyyy hh:mm a'));
    var success = sendReminderEmail(parentName, parentEmail, childName, childAge, experimenter, startDT, duration, study);
    
    if (success) {
      // Mark as sent
      if (reminderSentCol !== -1) {
        try {
          bookingsSheet.getRange(i + 1, reminderSentCol + 1).setValue(true);
          Logger.log('Row ' + (i + 1) + ': ✓ Reminder sent successfully and marked as sent');
          sentCount++;
        } catch (e) {
          Logger.log('Row ' + (i + 1) + ': ✓ Reminder sent but failed to mark as sent: ' + e.message);
          sentCount++;
        }
      } else {
        Logger.log('Row ' + (i + 1) + ': ✓ Reminder sent successfully (no ReminderSent column to update)');
        sentCount++;
      }
    } else {
      Logger.log('Row ' + (i + 1) + ': ✗ Failed to send reminder');
      errorCount++;
    }
  }
  
  // Summary
  Logger.log('=== REMINDER EMAIL BATCH COMPLETE ===');
  Logger.log('Total bookings in sheet: ' + (data.length - 1));
  Logger.log('Appointments in 20-28 hour window: ' + totalInWindow);
  Logger.log('48h consent nudges sent: ' + nudgeCount);
  Logger.log('Reminders sent: ' + sentCount);
  Logger.log('Already sent (skipped): ' + alreadySentCount);
  Logger.log('Skipped (no email): ' + skippedCount);
  Logger.log('Errors: ' + errorCount);
  Logger.log('======================================');
}

/**
 * Send a reminder email to a parent
 * @return {boolean} true if sent successfully
 */
function sendReminderEmail(parentName, parentEmail, childName, childAge, experimenterEmail, startDT, duration, study, options) {
  try {
    var cfg = _getSettings();
    var isTwoDayNudge = Boolean(options && options.isTwoDayNudge);
    
    // Get experimenter details
    var experimenterName = getExperimenterName(experimenterEmail);
    var zoomLink = getExperimenterZoomLink(experimenterEmail);
    var phoneNumber = getExperimenterPhoneNumber(experimenterEmail);
    
    if (!zoomLink) {
      Logger.log('WARNING: No Zoom link found for experimenter ' + experimenterEmail);
      zoomLink = cfg.DEFAULT_ZOOM_LINK || '[Zoom link not configured - please check with lab]';
    }
    
    if (!phoneNumber) {
      Logger.log('WARNING: No phone number found for experimenter ' + experimenterEmail);
      phoneNumber = cfg.LAB_PHONE || '[Contact lab for phone number]';
    }
    
    // Check if consent form has been completed
    var hasConsent = hasConsentForm(parentEmail, childName, startDT, study);
    var consentUrl = consentUrlForStudy(study, parentEmail, childName);
    
    Logger.log('Consent status for ' + parentEmail + '/' + childName + ': ' + (hasConsent ? 'COMPLETED' : 'NEEDED'));
    
    var emailData = {
      PARENT_NAME: parentName || getNameFromEmail(parentEmail),
      CHILD_NAME: childName,
      CHILD_AGE: childAge || 'Not provided',
      PARENT_EMAIL: parentEmail,
      DATE_TIME: Utilities.formatDate(startDT, Session.getScriptTimeZone(), 'EEEE, MMMM d, yyyy \'at\' h:mm a'),
      DATE: Utilities.formatDate(startDT, Session.getScriptTimeZone(), 'EEEE, MMMM d, yyyy'),
      TIME: Utilities.formatDate(startDT, Session.getScriptTimeZone(), 'h:mm a'),
      DURATION: duration,
      EXPERIMENTER: experimenterEmail || 'TBD',
      EXPERIMENTER_NAME: experimenterName,
      EXPERIMENTER_PHONE: phoneNumber,
      ZOOM_LINK: zoomLink,
      CONSENT_FORM_URL: consentUrl,
      CONSENT_STATUS: hasConsent ? 'completed' : 'needed',
      STUDY_NAME: study && study.name ? study.name : '',
      LAB_NAME: cfg.LAB_NAME || 'Mind & Culture Lab',
      LAB_ADDRESS: cfg.LAB_ADDRESS || '',
      LAB_WEBSITE: cfg.LAB_WEBSITE || '',
      LAB_FACEBOOK: cfg.LAB_FACEBOOK || '',
      PRINCIPAL_INVESTIGATOR: cfg.PRINCIPAL_INVESTIGATOR || 'Dorsa Amir',
      PROTOCOL_NUMBER: cfg.PROTOCOL_NUMBER || '',
      LAB_EMAIL: cfg.LAB_EMAIL || 'dukemaclab@gmail.com'
    };
    
    var subject = isTwoDayNudge
      ? 'Action required: Consent form for your upcoming appointment on {DATE}'
      : (cfg.EMAIL_REMINDER_SUBJECT || 'Reminder: Your appointment tomorrow at {TIME}');
    var whenPhrase = isTwoDayNudge ? 'on {DATE} at {TIME}' : 'tomorrow at {TIME}';
    var htmlBody = '';
    var plainBody = '';
    
    // Use different templates based on consent status
    if (hasConsent) {
      // Consent completed - READ FROM SETTINGS SHEET
      htmlBody = cfg.EMAIL_REMINDER_BODY_HTML || '';
      plainBody = cfg.EMAIL_REMINDER_BODY || '';
      
      // Default plain text only if nothing in Settings
      if (!plainBody) {
        plainBody = 'Dear {PARENT_NAME},\n\n' +
            'This is a reminder of your Mind & Culture Lab appointment with {CHILD_NAME} tomorrow at {DATE_TIME}.\n\n' +
            'Zoom: {ZOOM_LINK}\n\n' +
            'If you have any technical issues, feel free to call or text at {EXPERIMENTER_PHONE}.\n\n' +
            'We ask that you be there at the beginning of the session to make sure everything is set up properly, ' +
            'but you do not have to stay for the entire time if you do not want to.\n\n' +
            'Please have your child join from a quiet space with minimal distractions. ' +
            'If possible, use a desktop computer or tablet instead of a cell phone.\n\n' +
            'Customize this study description in Settings (EMAIL_REMINDER_BODY). ' +
            'The session should take about {DURATION} minutes.\n\n' +
            'We look forward to meeting you and {CHILD_NAME}!\n\n' +
            'Best,\n{EXPERIMENTER_NAME}\n\n' +
            'Principal Investigator: {PRINCIPAL_INVESTIGATOR}\nProtocol #: {PROTOCOL_NUMBER}\n\n' +
            '--\n{LAB_NAME}\n{LAB_ADDRESS}\n{LAB_WEBSITE}';
      }
      
    } else {
      // Consent needed - READ FROM SETTINGS SHEET
      htmlBody = cfg.EMAIL_REMINDER_CONSENT_NEEDED_HTML || '';
      plainBody = cfg.EMAIL_REMINDER_CONSENT_NEEDED || '';
      
      // Default plain text only if nothing in Settings
      if (!plainBody) {
        plainBody = '⚠️ IMPORTANT: CONSENT FORM REQUIRED ⚠️\n\n' +
            'Hi {PARENT_NAME},\n\n' +
            'This is a friendly reminder about your appointment ' + whenPhrase + '.\n\n' +
            '🔴 ACTION REQUIRED: We need you to complete a consent form for {CHILD_NAME} before the appointment.\n\n' +
            '👉 Please complete the consent form here:\n{CONSENT_FORM_URL}\n\n' +
            'Appointment Details:\n' +
            '📅 When: {DATE_TIME}\n⏱️ Duration: {DURATION} minutes\n' +
            '👩‍🔬 Experimenter: {EXPERIMENTER_NAME}\n📞 Phone: {EXPERIMENTER_PHONE}\n🔗 Zoom Link: {ZOOM_LINK}\n\n' +
            '⚠️ Please note: We cannot proceed with the study session without a completed consent form.\n\n' +
            'If you have any questions, please contact us at {LAB_EMAIL}.\n\n' +
            'Thank you!\n\nBest regards,\n{LAB_NAME}';
      }
    }
    
    // Fill in placeholders
    subject = fillEmailTemplate(subject, emailData);
    plainBody = fillEmailTemplate(plainBody, emailData);
    if (isTwoDayNudge) {
      plainBody = plainBody.replace(/\btomorrow\b/gi, 'on ' + emailData.DATE);
    }
    
    // If no HTML template configured, create a default one based on consent status
    if (!htmlBody || !htmlBody.trim()) {
      if (hasConsent) {
        // Default HTML for consent completed
        htmlBody = '<div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">' +
            '<div style="background: #EBF5FB; border-left: 4px solid #1B4F72; padding: 15px; margin-bottom: 20px;">' +
            '<h2 style="color: #1B4F72; margin: 0;">Reminder: Your Appointment Tomorrow</h2>' +
            '</div>' +
            '<p>Dear {PARENT_NAME},</p>' +
            '<p>This is an email to remind you of your appointment with {CHILD_NAME} tomorrow at {DATE_TIME} ET.</p>' +
            '<table style="width: 100%; border-collapse: collapse; margin: 20px 0;">' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Zoom Link:</strong></td><td style="padding: 8px;"><a href="{ZOOM_LINK}">{ZOOM_LINK}</a></td></tr>' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Phone:</strong></td><td style="padding: 8px;">{EXPERIMENTER_PHONE}</td></tr>' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Duration:</strong></td><td style="padding: 8px;">{DURATION} minutes</td></tr>' +
            '</table>' +
            '<p>We look forward to seeing you tomorrow!</p>' +
            '<p>Best regards,<br><strong>{EXPERIMENTER_NAME}</strong><br>{LAB_NAME}</p>' +
            '</div>';
      } else {
        // Default HTML for consent needed
        htmlBody = '<div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">' +
            '<div style="background: #fff3cd; border-left: 4px solid #ffc107; padding: 15px; margin-bottom: 20px;">' +
            '<h2 style="color: #856404; margin: 0;">⚠️ IMPORTANT: CONSENT FORM REQUIRED ⚠️</h2>' +
            '</div>' +
            '<p>Hi {PARENT_NAME},</p>' +
            '<p>This is a friendly reminder about your appointment ' + whenPhrase + '.</p>' +
            '<div style="background: #f8d7da; border: 2px solid #dc3545; padding: 15px; margin: 20px 0; border-radius: 8px;">' +
            '<p style="margin: 0; font-weight: bold; color: #721c24;">🔴 ACTION REQUIRED: We need you to complete a consent form for {CHILD_NAME} before the appointment.</p>' +
            '</div>' +
            '<p style="text-align: center; margin: 20px 0;"><a href="{CONSENT_FORM_URL}" style="background: #dc3545; color: white; padding: 12px 24px; text-decoration: none; border-radius: 6px; font-weight: bold;">Complete Consent Form</a></p>' +
            '<table style="width: 100%; border-collapse: collapse; margin: 20px 0;">' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>📅 When:</strong></td><td style="padding: 8px;">{DATE_TIME}</td></tr>' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>⏱️ Duration:</strong></td><td style="padding: 8px;">{DURATION} minutes</td></tr>' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>👩‍🔬 Experimenter:</strong></td><td style="padding: 8px;">{EXPERIMENTER_NAME}</td></tr>' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>📞 Phone:</strong></td><td style="padding: 8px;">{EXPERIMENTER_PHONE}</td></tr>' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>🔗 Zoom Link:</strong></td><td style="padding: 8px;"><a href="{ZOOM_LINK}">{ZOOM_LINK}</a></td></tr>' +
            '</table>' +
            '<p style="color: #721c24; font-weight: bold;">⚠️ Please note: We cannot proceed with the study session without a completed consent form.</p>' +
            '<p>If you have any questions, please contact us at <a href="mailto:{LAB_EMAIL}">{LAB_EMAIL}</a>.</p>' +
            '<p>Best regards,<br><strong>{LAB_NAME}</strong></p>' +
            '</div>';
      }
    }
    
    htmlBody = fillEmailTemplate(htmlBody, emailData);
    if (isTwoDayNudge) {
      htmlBody = htmlBody.replace(/\btomorrow\b/gi, 'on ' + emailData.DATE);
    }
    
    // Always send HTML email
    MailApp.sendEmail({
      to: parentEmail,
      subject: subject,
      body: plainBody,
      htmlBody: htmlBody
    });
    
    Logger.log('✓ Sent HTML reminder email to: ' + parentEmail + ' (consent: ' + (hasConsent ? 'completed' : 'NEEDED') + ')');
    
    Logger.log('✓ Sent reminder email to: ' + parentEmail + ' (consent: ' + (hasConsent ? 'completed' : 'NEEDED') + ')');
    return true;
    
  } catch (e) {
    Logger.log('✗ Error sending reminder email to ' + parentEmail + ': ' + e.message);
    Logger.log('Stack: ' + e.stack);
    return false;
  }
}

/**
 * Setup time-based trigger to run sendReminderEmails daily
 * Run this once to set up automatic reminders
 */
/**
 * Setup time-based trigger to run sendReminderEmails every 4 hours
 * Run this once to set up automatic reminders
 * This ensures reminders are sent for appointments at all times of day
 */
function setupReminderTrigger() {
  if (!_requireAdmin('Setup automatic reminders')) return;
  var ui = SpreadsheetApp.getUi();
  
  // Ask user for frequency
  var response = ui.alert(
    'Reminder Email Frequency',
    'How often should the system check for appointments needing reminders?\n\n' +
    '• Every 4 hours = Recommended (catches all appointment times)\n' +
    '• Once daily at 9 AM = Less frequent (may miss some appointments)\n\n' +
    'Choose "Yes" for every 4 hours, or "No" for daily at 9 AM.',
    ui.ButtonSet.YES_NO
  );
  
  // Delete existing triggers for sendReminderEmails to avoid duplicates
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'sendReminderEmails') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  
  var message;
  if (response === ui.Button.YES) {
    // Create new trigger to run every 4 hours
    ScriptApp.newTrigger('sendReminderEmails')
      .timeBased()
      .everyHours(4)
      .create();
    
    message = 'Reminder emails will be sent automatically every 4 hours for appointments in the next 24 hours.\n\n' +
              'This ensures all appointment times are covered throughout the day.';
    Logger.log('Reminder trigger set up - will run every 4 hours');
  } else {
    // Create new trigger to run daily at 9 AM
    ScriptApp.newTrigger('sendReminderEmails')
      .timeBased()
      .atHour(9)
      .everyDays(1)
      .create();
    
    message = 'Reminder emails will be sent automatically every day at 9 AM for appointments in the next 24 hours.\n\n' +
              'Note: This may miss appointments scheduled at certain times. For full coverage, use the "every 4 hours" option.';
    Logger.log('Reminder trigger set up - will run daily at 9 AM');
  }
  
  ui.alert('Success!', message, ui.ButtonSet.OK);
}

/**
 * Remove the time-based trigger for reminder emails
 */
function removeReminderTrigger() {
  if (!_requireAdmin('Remove automatic reminders')) return;
  var triggers = ScriptApp.getProjectTriggers();
  var removedCount = 0;
  
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'sendReminderEmails') {
      ScriptApp.deleteTrigger(trigger);
      removedCount++;
    }
  });
  
  Logger.log('Removed ' + removedCount + ' reminder trigger(s)');
  SpreadsheetApp.getUi().alert('Triggers Removed', 'Removed ' + removedCount + ' reminder email trigger(s).', SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * Test reminder email function with a sample appointment
 * Useful for testing email templates and Zoom link integration
 */
function testReminderEmail() {
  var ui = SpreadsheetApp.getUi();
  var response = ui.prompt(
    'Test Reminder Email',
    'Enter your email address to receive a test reminder:',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  var testEmail = response.getResponseText().trim();
  if (!testEmail) {
    ui.alert('Please enter a valid email address');
    return;
  }
  
  // Create a test appointment for tomorrow
  var tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);
  tomorrow.setHours(14, 0, 0, 0); // 2 PM tomorrow
  
  // Get first experimenter from sheet for testing
  var sheets = _getSheets();
  var expSheet = sheets.experimenters;
  var testExperimenter = '';
  
  if (expSheet && expSheet.getLastRow() > 1) {
    var expData = expSheet.getRange(2, 2).getValue(); // Get first experimenter email
    testExperimenter = expData;
  }
  
  if (!testExperimenter) {
    ui.alert('Error', 'No experimenters found in Experimenters sheet. Please add at least one experimenter first.', ui.ButtonSet.OK);
    return;
  }
  
  var success = sendReminderEmail(
    'Test Parent',
    testEmail,
    'Test Child',
    '5',
    testExperimenter,
    tomorrow,
    30
  );
  
  if (success) {
    ui.alert('Success!', 'Test reminder email sent to ' + testEmail + '\n\nCheck your inbox!', ui.ButtonSet.OK);
  } else {
    ui.alert('Error', 'Failed to send test email. Check the logs (View > Executions) for details.', ui.ButtonSet.OK);
  }
}
/**
 * Test the consent form checking functionality
 * Allows you to verify the consent sheet integration is working
 */
function testConsentCheck() {
  var ui = SpreadsheetApp.getUi();
  
  // Prompt for parent email and child name
  var response = ui.prompt(
    'Test Consent Form Check',
    'Enter parent email and child name (comma-separated)\nExample: parent@email.com, Emma',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  var input = response.getResponseText().trim();
  var parts = input.split(',');
  
  if (parts.length < 2) {
    ui.alert('Invalid Input', 'Please enter both email and child name, separated by a comma.\nExample: parent@email.com, Emma', ui.ButtonSet.OK);
    return;
  }
  
  var parentEmail = parts[0].trim();
  var childName = parts[1].trim();
  
  if (!parentEmail || !childName) {
    ui.alert('Invalid Input', 'Both email and child name are required.', ui.ButtonSet.OK);
    return;
  }
  
  // Check consent status
  var studyNameResp = ui.prompt(
    'Which study?',
    'Enter the study name (used to pick QualtricsSurveyId).',
    ui.ButtonSet.OK_CANCEL
  );
  if (studyNameResp.getSelectedButton() !== ui.Button.OK) return;
  var study = getStudyByName(studyNameResp.getResponseText());
  var status = getConsentStatus(parentEmail, childName, study);
  
  var message = 'Consent Form Check Results:\n\n';
  message += 'Parent Email: ' + parentEmail + '\n';
  message += 'Child Name: ' + childName + '\n';
  message += 'Status: ' + status.message + '\n\n';
  
  if (status.hasConsent) {
    message += '✅ Consent form found!\n';
    message += 'This parent will receive a STANDARD reminder email (without consent form link).';
  } else {
    message += '❌ No consent form found.\n';
    message += 'This parent will receive a reminder email WITH CONSENT FORM LINK prominently displayed.';
  }
  
  ui.alert('Consent Check Results', message, ui.ButtonSet.OK);
}
/**
 * Test function to show which appointments will receive reminders in the next run
 * This helps verify your reminder system is configured correctly
 */
function testReminderCoverage() {
  var ui = SpreadsheetApp.getUi();
  var sheets = _getSheets();
  var bookingsSheet = sheets.bookings;
  
  if (!bookingsSheet) {
    ui.alert('Error', 'Bookings sheet not found', ui.ButtonSet.OK);
    return;
  }
  
  var data = bookingsSheet.getDataRange().getValues();
  if (data.length < 2) {
    ui.alert('No Bookings', 'No bookings found in the sheet', ui.ButtonSet.OK);
    return;
  }
  
  var headers = data[0];
  var dateCol = headers.indexOf('StartDateTime');
  var parentEmailCol = headers.indexOf('ParentEmail');
  var childNameCol = headers.indexOf('ChildFirstName');
  var reminderSentCol = headers.indexOf('ReminderSent');
  
  if (dateCol === -1 || parentEmailCol === -1) {
    ui.alert('Error', 'Required columns not found', ui.ButtonSet.OK);
    return;
  }
  
  // Check current 20-28 hour window
  var now = new Date();
  var startWindow = new Date(now.getTime() + 20 * 60 * 60 * 1000);
  var endWindow = new Date(now.getTime() + 28 * 60 * 60 * 1000);
  
  var upcoming = [];
  var alreadySent = [];
  var futureAppointments = [];
  
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var startDT = row[dateCol];
    
    if (!(startDT instanceof Date)) {
      startDT = new Date(startDT);
    }
    
    if (isNaN(startDT)) continue;
    
    var parentEmail = row[parentEmailCol] || '';
    var childName = row[childNameCol] || '';
    var reminderSent = reminderSentCol !== -1 ? row[reminderSentCol] : false;
    
    var hoursAhead = (startDT.getTime() - now.getTime()) / (1000 * 60 * 60);
    
    if (startDT >= startWindow && startDT <= endWindow) {
      if (reminderSent === true || reminderSent === 'TRUE' || reminderSent === 'true') {
        alreadySent.push({
          dateTime: Utilities.formatDate(startDT, Session.getScriptTimeZone(), 'MMM dd, yyyy hh:mm a'),
          childName: childName,
          email: parentEmail,
          hoursAhead: hoursAhead.toFixed(1)
        });
      } else {
        upcoming.push({
          dateTime: Utilities.formatDate(startDT, Session.getScriptTimeZone(), 'MMM dd, yyyy hh:mm a'),
          childName: childName,
          email: parentEmail,
          hoursAhead: hoursAhead.toFixed(1)
        });
      }
    } else if (startDT > endWindow && hoursAhead < 72) {
      futureAppointments.push({
        dateTime: Utilities.formatDate(startDT, Session.getScriptTimeZone(), 'MMM dd, yyyy hh:mm a'),
        childName: childName,
        hoursAhead: hoursAhead.toFixed(1)
      });
    }
  }
  
  var message = 'REMINDER EMAIL COVERAGE TEST\n';
  message += '============================\n\n';
  message += 'Current time: ' + Utilities.formatDate(now, Session.getScriptTimeZone(), 'MMM dd, yyyy hh:mm a') + '\n';
  message += 'Checking window: 20-28 hours ahead\n\n';
  
  if (upcoming.length > 0) {
    message += '✉️  WILL RECEIVE REMINDERS (' + upcoming.length + '):\n';
    upcoming.forEach(function(apt) {
      message += '  • ' + apt.dateTime + ' (' + apt.hoursAhead + 'h ahead)\n';
      message += '    ' + apt.childName + ' - ' + apt.email + '\n';
    });
    message += '\n';
  } else {
    message += '✓ No appointments need reminders right now\n\n';
  }
  
  if (alreadySent.length > 0) {
    message += '✓ ALREADY SENT (' + alreadySent.length + '):\n';
    alreadySent.forEach(function(apt) {
      message += '  • ' + apt.dateTime + ' - ' + apt.childName + '\n';
    });
    message += '\n';
  }
  
  if (futureAppointments.length > 0) {
    message += '📅 FUTURE APPOINTMENTS (within 72h, not in current window):\n';
    futureAppointments.slice(0, 5).forEach(function(apt) {
      message += '  • ' + apt.dateTime + ' (' + apt.hoursAhead + 'h ahead)\n';
    });
    if (futureAppointments.length > 5) {
      message += '  ... and ' + (futureAppointments.length - 5) + ' more\n';
    }
  }
  
  ui.alert('Reminder Coverage Test', message, ui.ButtonSet.OK);
  Logger.log(message);
}
/** ============= Fiabot - Slack Notifications ============= **/

/**
 * Fiabot - Send Slack notifications for today's appointments
 * This function should be triggered by a time-based trigger (e.g., every morning at 8 AM)
 */
function slackWebhookFromSettings(cfg) {
  cfg = cfg || _getSettings();
  return String(cfg.SLACK_WEBHOOK_URL || cfg.SLACK_WEBHOOK || '').trim();
}

function sendSlackReminders(options) {
  options = options || {};
  var recordHistory = options.recordHistory !== false;
  var result = { sent: 0, skipped: 0, failed: 0, missingId: 0, errors: [], message: '' };

  Logger.log('🤖 Fiabot starting... Checking for today\'s appointments');
  
  try {
    var cfg = _getSettings();
    var slackWebhook = slackWebhookFromSettings(cfg);
    
    if (!slackWebhook) {
      result.message = 'SLACK_WEBHOOK_URL is missing from Settings.';
      Logger.log('ERROR: ' + result.message);
      return result;
    }
    if (slackWebhook.indexOf('https://hooks.slack.com/') !== 0) {
      result.message = 'SLACK_WEBHOOK_URL does not look like a Slack incoming webhook (should start with https://hooks.slack.com/).';
      Logger.log('ERROR: ' + result.message);
      return result;
    }
    
    var todayAppointments = getTodaysAppointments();
    
    if (todayAppointments.length === 0) {
      result.message = 'No appointments found for today (script timezone: ' + Session.getScriptTimeZone() + ').';
      Logger.log(result.message);
      return result;
    }
    
    Logger.log('Found ' + todayAppointments.length + ' appointment(s) for today');
    
    var experimenterToSlackID = getExperimenterSlackMapping();
    var pastNotifs = JSON.parse(PropertiesService.getScriptProperties().getProperty('fiabotPastNotifs') || '[]');
    
    todayAppointments.forEach(function(appointment) {
      var experimenterEmail = String(appointment.experimenter || '').trim();
      var slackUserID = experimenterToSlackID[experimenterEmail.toLowerCase()];
      var experimenterName = getExperimenterName(experimenterEmail);
      
      var notifID = [
        experimenterEmail.toLowerCase(),
        appointment.startTime,
        appointment.childName,
        appointment.dateISO
      ].join('---');
      
      if (recordHistory && pastNotifs.indexOf(notifID) > -1) {
        Logger.log('⏭️  Skipping duplicate notification for ' + experimenterName + ' at ' + appointment.startTime);
        result.skipped++;
        return;
      }
      
      if (!slackUserID) {
        result.missingId++;
        result.errors.push('No SlackUserID for ' + experimenterName + ' (' + experimenterEmail + ')');
        Logger.log('⚠️  No Slack User ID found for experimenter: ' + experimenterName + ' (' + experimenterEmail + ')');
        return;
      }

      var sendResult = sendSlackNotification(
        slackWebhook,
        slackUserID,
        experimenterName,
        appointment.dateFormatted,
        appointment.startTime,
        appointment.childName,
        appointment.parentName
      );
      
      if (sendResult.ok) {
        if (recordHistory) pastNotifs.push(notifID);
        result.sent++;
        Logger.log('✅ Sent notification to ' + experimenterName + ' (' + experimenterEmail + ')');
      } else {
        result.failed++;
        result.errors.push(sendResult.error || 'Slack webhook request failed');
      }
    });
    
    if (recordHistory) {
      PropertiesService.getScriptProperties().setProperty('fiabotPastNotifs', JSON.stringify(pastNotifs));
    }
    
    result.message = 'Sent ' + result.sent + ', skipped duplicates ' + result.skipped +
      ', missing SlackUserID ' + result.missingId + ', failed ' + result.failed + '.';
    Logger.log('🤖 Fiabot finished! ' + result.message);
    return result;
    
  } catch (e) {
    Logger.log('ERROR in Fiabot: ' + e.message);
    Logger.log('Stack: ' + e.stack);
    result.message = e.message;
    result.errors.push(e.message);
    return result;
  }
}

/**
 * Get all appointments for today from Bookings sheet
 * @return {Array} Array of appointment objects
 */
function getTodaysAppointments() {
  var sheets = _getSheets();
  var bookingsSheet = sheets.bookings;
  
  if (!bookingsSheet) {
    Logger.log('Bookings sheet not found');
    return [];
  }
  
  var data = bookingsSheet.getDataRange().getValues();
  
  if (data.length < 2) {
    return [];
  }
  
  var headers = data[0];
  var dateCol = headers.indexOf('StartDateTime');
  var parentNameCol = headers.indexOf('ParentName');
  var childNameCol = headers.indexOf('ChildFirstName');
  var experimenterCol = headers.indexOf('AssignedExperimenter');
  
  if (dateCol === -1 || experimenterCol === -1) {
    Logger.log('Required columns not found in Bookings sheet');
    return [];
  }
  
  var tz = Session.getScriptTimeZone();
  var todayISO = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  
  var appointments = [];
  
  // Check each booking
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var appointmentDate = row[dateCol];
    
    if (!(appointmentDate instanceof Date)) {
      appointmentDate = new Date(appointmentDate);
    }
    
    if (isNaN(appointmentDate)) {
      continue;
    }
    
    var appointmentDay = Utilities.formatDate(appointmentDate, tz, 'yyyy-MM-dd');
    if (appointmentDay === todayISO) {
      var experimenterEmail = row[experimenterCol] ? String(row[experimenterCol]).trim() : '';
      var childName = childNameCol !== -1 ? String(row[childNameCol] || '').trim() : 'Unknown';
      var parentName = parentNameCol !== -1 ? String(row[parentNameCol] || '').trim() : '';
      
      if (experimenterEmail) {
        appointments.push({
          experimenter: experimenterEmail,
          childName: childName,
          parentName: parentName,
          startTime: Utilities.formatDate(appointmentDate, Session.getScriptTimeZone(), 'h:mm a'),
          dateFormatted: Utilities.formatDate(appointmentDate, Session.getScriptTimeZone(), 'EEEE, MMMM d, yyyy'),
          dateISO: todayISO
        });
      }
    }
  }
  
  return appointments;
}

/**
 * Get mapping of experimenter emails to Slack User IDs
 * Reads from Experimenters sheet (column H: SlackUserID)
 * @return {Object} Map of email to Slack User ID
 */
function getExperimenterSlackMapping() {
  var sheets = _getSheets();
  var expSheet = sheets.experimenters;
  
  if (!expSheet) {
    Logger.log('Experimenters sheet not found');
    return {};
  }
  
  var data = expSheet.getDataRange().getValues();
  
  if (data.length < 2) {
    return {};
  }
  
  var headers = data[0];
  var emailCol = _experimenterColIndex(headers, 'Email');
  var slackIDCol = _experimenterColIndex(headers, 'SlackUserID');
  if (slackIDCol === -1) slackIDCol = _experimenterColIndex(headers, 'Slack User ID');
  if (slackIDCol === -1) slackIDCol = _experimenterColIndex(headers, 'SlackID');
  
  // If SlackUserID column doesn't exist yet, return empty map
  if (emailCol === -1 || slackIDCol === -1) {
    Logger.log('Email or SlackUserID column not found in Experimenters sheet');
    return {};
  }
  
  var mapping = {};
  
  // Build mapping (skip header row)
  for (var i = 1; i < data.length; i++) {
    var email = String(data[i][emailCol] || '').trim().toLowerCase();
    var slackID = String(data[i][slackIDCol] || '').trim();
    
    if (email && slackID) {
      mapping[email] = normalizeSlackMention(slackID);
    }
  }
  
  return mapping;
}

/**
 * Send a Slack notification using webhook
 * @return {boolean} true if sent successfully
 */
function sendSlackNotification(webhookUrl, slackUserID, experimenterName, date, time, childName, parentName, title) {
  try {
    var mention = normalizeSlackMention(slackUserID);
    var heading = title || 'Appointment Today!';
    var fallback = heading + ' ' + (experimenterName || '') + ' / ' + (childName || '') + ' at ' + (time || '');
    var payload = {
      username: 'Fiabot',
      icon_emoji: ':bell:',
      text: fallback,
      blocks: [
        {
          type: 'header',
          text: {
            type: 'plain_text',
            text: heading,
            emoji: true
          }
        },
        { type: 'divider' },
        {
          type: 'section',
          fields: [
            { type: 'mrkdwn', text: '*Experimenter:* ' + mention },
            { type: 'mrkdwn', text: '*Date:* ' + date },
            { type: 'mrkdwn', text: '*Time:* ' + time },
            { type: 'mrkdwn', text: '*Child:* ' + childName }
          ]
        }
      ]
    };
    
    if (parentName) {
      payload.blocks[2].fields.push({
        type: 'mrkdwn',
        text: '*Parent:* ' + parentName
      });
    }
    
    var options = {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      payload: JSON.stringify(payload)
    };
    
    var response = UrlFetchApp.fetch(webhookUrl, options);
    var code = response.getResponseCode();
    var body = String(response.getContentText() || '');
    
    if (code === 200) {
      return { ok: true };
    }
    var error = 'Slack webhook HTTP ' + code + (body ? ': ' + body : '');
    Logger.log(error);
    return { ok: false, error: error };
    
  } catch (e) {
    Logger.log('Error sending Slack notification: ' + e.message);
    return { ok: false, error: e.message };
  }
}

/**
 * Setup time-based trigger to run Fiabot daily
 * Run this once to set up automatic Slack notifications
 */
function setupFiabotTrigger() {
  if (!_requireAdmin('Setup Fiabot')) return;
  // Delete existing Fiabot triggers to avoid duplicates
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'sendSlackReminders') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  
  // Create new trigger to run daily at 8 AM
  ScriptApp.newTrigger('sendSlackReminders')
    .timeBased()
    .atHour(8)
    .everyDays(1)
    .create();
  
  Logger.log('Fiabot trigger set up - will run daily at 8 AM');
  SpreadsheetApp.getUi().alert('Success!', '🤖 Fiabot is now active!\n\nSlack notifications will be sent automatically every day at 8 AM for today\'s appointments.', SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * Remove the time-based trigger for Fiabot
 */
function removeFiabotTrigger() {
  if (!_requireAdmin('Disable Fiabot')) return;
  var triggers = ScriptApp.getProjectTriggers();
  var removedCount = 0;
  
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'sendSlackReminders') {
      ScriptApp.deleteTrigger(trigger);
      removedCount++;
    }
  });
  
  Logger.log('Removed ' + removedCount + ' Fiabot trigger(s)');
  SpreadsheetApp.getUi().alert('Fiabot Disabled', '🤖 Removed ' + removedCount + ' Fiabot trigger(s).\n\nSlack notifications are now disabled.', SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * Test Fiabot by sending a test Slack notification
 */
function testFiabot() {
  var ui = SpreadsheetApp.getUi();
  var cfg = _getSettings();
  var slackWebhook = slackWebhookFromSettings(cfg);
  
  if (!slackWebhook) {
    ui.alert('Fiabot cannot send', 'SLACK_WEBHOOK_URL is missing from Settings.\n\nCreate an Incoming Webhook in Slack (the channel Fiabot should post to) and paste the URL in Settings, Key SLACK_WEBHOOK_URL.', ui.ButtonSet.OK);
    return;
  }
  if (slackWebhook.indexOf('https://hooks.slack.com/') !== 0) {
    ui.alert('Fiabot cannot send', 'SLACK_WEBHOOK_URL should look like:\nhttps://hooks.slack.com/services/…\n\nA bot token (xoxb-…) will not work here.', ui.ButtonSet.OK);
    return;
  }
  
  var appointments = getTodaysAppointments();
  var mapping = getExperimenterSlackMapping();
  var mappingCount = Object.keys(mapping).length;

  if (appointments.length === 0) {
    var ping = ui.alert(
      'No appointments today',
      'There are no Bookings rows whose StartDateTime is today (' +
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd') +
      ', timezone ' + Session.getScriptTimeZone() + ').\n\n' +
      'SlackUserID rows found: ' + mappingCount + '.\n\n' +
      'Send a test ping to the webhook channel anyway?',
      ui.ButtonSet.YES_NO
    );
    if (ping !== ui.Button.YES) return;
    var pingResult = sendSlackNotification(
      slackWebhook,
      '',
      'Fiabot test',
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'EEEE, MMMM d, yyyy'),
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'h:mm a'),
      '(test ping — no live appointment)',
      '',
      'Fiabot test ping'
    );
    if (pingResult.ok) {
      ui.alert('Webhook works', 'A test message was posted to the Slack channel tied to this webhook.\n\nDaily Fiabot still only lists appointments for today. Add SlackUserID (member ID like U01234ABCD) on each Experimenters row for mentions.', ui.ButtonSet.OK);
    } else {
      ui.alert('Webhook failed', pingResult.error || 'Unknown Slack error', ui.ButtonSet.OK);
    }
    return;
  }

  var missing = [];
  appointments.forEach(function(apt) {
    if (!mapping[String(apt.experimenter || '').toLowerCase()]) {
      missing.push(getExperimenterName(apt.experimenter) + ' (' + apt.experimenter + ')');
    }
  });

  var extra = missing.length ? '\n\nThese people will be skipped (no SlackUserID):\n• ' + missing.join('\n• ') : '';
  var response = ui.alert(
    'Test Fiabot',
    'Found ' + appointments.length + ' appointment(s) for today.' + extra +
      '\n\nSend to Slack now? (This test does not mark them as already sent.)',
    ui.ButtonSet.YES_NO
  );
  
  if (response !== ui.Button.YES) {
    return;
  }
  
  var result = sendSlackReminders({ recordHistory: false });
  var detail = result.message || '';
  if (result.errors && result.errors.length) {
    detail += '\n\n' + result.errors.slice(0, 8).join('\n');
  }
  if (result.sent > 0) {
    ui.alert('Fiabot sent ' + result.sent + ' message(s)', detail + '\n\nCheck the Slack channel for this webhook.', ui.ButtonSet.OK);
  } else {
    ui.alert('Fiabot did not send', detail || 'Nothing was posted. Check Settings SLACK_WEBHOOK_URL and Experimenters SlackUserID.', ui.ButtonSet.OK);
  }
}

/**
 * Clear Fiabot's notification history
 * Useful for testing or if you want to resend notifications
 */
function clearFiabotHistory() {
  PropertiesService.getScriptProperties().deleteProperty('fiabotPastNotifs');
  Logger.log('Fiabot notification history cleared');
  SpreadsheetApp.getUi().alert('History Cleared', '🤖 Fiabot\'s notification history has been cleared.\n\nAll notifications can now be sent again.', SpreadsheetApp.getUi().ButtonSet.OK);
}

/** ============= Cancellation Management ============= **/

/**
 * Handle calendar event changes (deletions)
 * This function is triggered when calendar events are modified or deleted
 */
function onCalendarUpdate(e) {
  try {
    checkForDeletedEvents();
    
  } catch (error) {
    Logger.log('Error in onCalendarUpdate: ' + error.message);
  }
}

/**
 * Check for events that were deleted from calendar but still exist in bookings
 * Uses Advanced Calendar API to properly detect deleted/cancelled events
 * Also detects when parent declines the invitation
 */
function checkForDeletedEvents() {
  var sheets = _getSheets();
  var bookingsSheet = sheets.bookings;
  
  if (!bookingsSheet) {
    Logger.log('Bookings sheet not found');
    return;
  }
  
  var calendarIds = allCalendarIds();
  if (calendarIds.length === 0) {
    Logger.log('No study CalendarId values found');
    return;
  }
  
  var data = bookingsSheet.getDataRange().getValues();
  if (data.length < 2) {
    Logger.log('No bookings to check');
    return;
  }
  
  var headers = data[0];
  Logger.log('Headers: ' + JSON.stringify(headers));
  
  var eventIdCol = headers.indexOf('CalendarEventId');
  var parentEmailCol = headers.indexOf('ParentEmail');
  
  if (eventIdCol === -1) {
    Logger.log('CalendarEventId column not found in headers');
    Logger.log('Available columns: ' + headers.join(', '));
    return;
  }
  
  if (parentEmailCol === -1) {
    Logger.log('ParentEmail column not found in headers');
    return;
  }
  
  Logger.log('Checking ' + (data.length - 1) + ' bookings for deleted events...');
  
  // Track rows to delete (process in reverse to avoid index issues)
  var rowsToDelete = [];
  
  // Check each booking to see if its calendar event still exists and is not cancelled
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var eventId = String(row[eventIdCol] || '').trim();
    var parentEmail = String(row[parentEmailCol] || '').trim().toLowerCase();
    
    if (!eventId) {
      Logger.log('Row ' + (i + 1) + ' has no event ID, skipping');
      continue;
    }
    
    // Remove the @google.com part if present for the API call
    var cleanEventId = eventId.split('@')[0];
    
    Logger.log('Checking event ID: ' + eventId + ' for parent: ' + parentEmail);
    
    try {
      var rowCalId = calendarIdFromBookingRow(headers, row) || calendarIds[0];
      var event = null;
      var tryIds = [rowCalId].concat(calendarIds.filter(function(id) { return id !== rowCalId; }));
      var lastErr = null;
      for (var c = 0; c < tryIds.length; c++) {
        try {
          event = Calendar.Events.get(tryIds[c], cleanEventId);
          if (event) break;
        } catch (inner) {
          lastErr = inner;
        }
      }
      if (!event) throw lastErr || new Error('not found');
      
      // Check if event is cancelled
      if (event.status === 'cancelled') {
        Logger.log('Event ' + eventId + ' is cancelled, marking row ' + (i + 1) + ' for cancellation');
        rowsToDelete.push({rowIndex: i + 1, rowData: row});
        continue;
      }
      
      // Check if parent declined the invitation
      if (event.attendees && event.attendees.length > 0) {
        for (var j = 0; j < event.attendees.length; j++) {
          var attendee = event.attendees[j];
          var attendeeEmail = String(attendee.email || '').toLowerCase();
          
          // Check if this is the parent and they declined
          if (attendeeEmail === parentEmail && attendee.responseStatus === 'declined') {
            Logger.log('Parent ' + parentEmail + ' declined event ' + eventId + ', marking row ' + (i + 1) + ' for cancellation');
            rowsToDelete.push({rowIndex: i + 1, rowData: row});
            break;
          }
        }
      } else {
        Logger.log('Event ' + eventId + ' still exists with status: ' + event.status);
      }
    } catch (e) {
      // Event not found - either deleted or we don't have access
      if (e.message.indexOf('404') > -1 || e.message.indexOf('not found') > -1) {
        Logger.log('Event ' + eventId + ' not found (deleted), marking row ' + (i + 1) + ' for cancellation');
        rowsToDelete.push({rowIndex: i + 1, rowData: row});
      } else {
        Logger.log('Error checking event ' + eventId + ': ' + e.message);
      }
    }
  }
  
  Logger.log('Found ' + rowsToDelete.length + ' cancelled events to process');
  
  // Process cancellations in reverse order to avoid row index shifting
  for (var j = rowsToDelete.length - 1; j >= 0; j--) {
    var item = rowsToDelete[j];
    Logger.log('Processing cancellation for row ' + item.rowIndex);
    processCancellation(item.rowIndex, item.rowData, headers);
  }
  
  if (rowsToDelete.length === 0) {
    Logger.log('No cancelled events found');
  } else {
    Logger.log('Successfully processed ' + rowsToDelete.length + ' cancellations');
  }
}

/**
 * Process a cancellation - update slots, send notifications, remove booking
 * @param {number} bookingRow - row number in bookings sheet (1-indexed)
 * @param {Array} bookingData - the row data from bookings sheet
 * @param {Array} headers - the header row from bookings sheet
 */
function processCancellation(bookingRow, bookingData, headers) {
  Logger.log('processCancellation called for row ' + bookingRow);
  Logger.log('bookingData: ' + JSON.stringify(bookingData));
  Logger.log('headers: ' + JSON.stringify(headers));
  
  var lock = LockService.getScriptLock();
  
  try {
    lock.waitLock(10000);
    
    var sheets = _getSheets();
    var cfg = _getSettings();
    
    // Validate headers
    if (!headers || !Array.isArray(headers)) {
      throw new Error('Headers is not a valid array');
    }
    
    // Extract booking information
    var slotIdCol = headers.indexOf('SlotID');
    var dateCol = headers.indexOf('StartDateTime');
    var parentNameCol = headers.indexOf('ParentName');
    var parentEmailCol = headers.indexOf('ParentEmail');
    var childNameCol = headers.indexOf('ChildFirstName');
    var childAgeCol = headers.indexOf('ChildAge');
    var expCol = headers.indexOf('AssignedExperimenter');
    var calendarEventIdCol = headers.indexOf('CalendarEventId');
    var durationCol = headers.indexOf('DurationMins');
    
    Logger.log('Column indices - SlotID: ' + slotIdCol + ', Date: ' + dateCol + ', ParentName: ' + parentNameCol + ', ParentEmail: ' + parentEmailCol + ', ChildName: ' + childNameCol + ', Exp: ' + expCol);
    
    if (slotIdCol === -1 || dateCol === -1) {
      throw new Error('Required columns not found. SlotID col: ' + slotIdCol + ', Date col: ' + dateCol);
    }
    
    var slotId = bookingData[slotIdCol];
    var startDT = bookingData[dateCol];
    var parentName = bookingData[parentNameCol] || getNameFromEmail(bookingData[parentEmailCol]);
    var parentEmail = bookingData[parentEmailCol] || '';
    var childName = bookingData[childNameCol] || 'Unknown';
    var childAge = bookingData[childAgeCol] || '';
    var experimenter = bookingData[expCol] || '';
    var calendarEventId = calendarEventIdCol !== -1 ? bookingData[calendarEventIdCol] : '';
    var duration = durationCol !== -1 ? (Number(bookingData[durationCol]) || 30) : 30;
    
    Logger.log('Extracted data - SlotID: ' + slotId + ', DateTime: ' + startDT + ', ParentName: ' + parentName + ', Parent: ' + parentEmail + ', Child: ' + childName + ', Exp: ' + experimenter + ', EventID: ' + calendarEventId + ', Duration: ' + duration);
    
    if (!(startDT instanceof Date)) {
      startDT = new Date(startDT);
    }
    
    if (isNaN(startDT)) {
      throw new Error('Invalid date: ' + bookingData[dateCol]);
    }
    
    // 1. Delete the calendar event
    if (calendarEventId) {
      try {
        Logger.log('Deleting calendar event: ' + calendarEventId);
        deleteCalendarEventById(calendarEventId, calendarIdFromBookingRow(headers, bookingData));
        Logger.log('Calendar event delete attempted');
      } catch (e) {
        Logger.log('Error deleting calendar event: ' + e.message);
      }
    } else {
      Logger.log('No calendar event ID found for this booking');
    }
    
    // 2. Update the slot to decrease booked count
    Logger.log('Updating slot...');
    updateSlotAfterCancellation(slotId);
    
    // 3. Send notification emails
    Logger.log('Sending notifications...');
    sendCancellationNotifications(parentName, parentEmail, experimenter, startDT, childName, childAge, cfg);
    
    // 4. Delete the booking row
    Logger.log('Deleting booking row ' + bookingRow);
    sheets.bookings.deleteRow(bookingRow);
    
    Logger.log('Successfully processed cancellation for ' + childName + ' at ' + startDT);
    
  } catch (error) {
    Logger.log('Error processing cancellation: ' + error.message);
    Logger.log('Stack trace: ' + error.stack);
    throw error;
  } finally {
    lock.releaseLock();
  }
}


/**
 * Update slot to decrease booked count after cancellation
 */
function updateSlotAfterCancellation(slotId) {
  var sheets = _getSheets();
  var slotsSheet = sheets.slots;
  
  if (!slotsSheet) {
    throw new Error('Slots sheet not found');
  }
  
  var data = slotsSheet.getDataRange().getValues();
  var headers = data[0];
  var rows = data.slice(1);
  
  // Find the slot
  for (var i = 0; i < rows.length; i++) {
    if (rows[i][0] == slotId) {
      var rowIndex = i + 2; // +2 because: skip header, and 1-indexed
      var currentBooked = Number(rows[i][3]) || 0;
      var newBooked = Math.max(0, currentBooked - 1);
      
      slotsSheet.getRange(rowIndex, 4).setValue(newBooked);
      Logger.log('Updated slot ' + slotId + ': booked count ' + currentBooked + ' -> ' + newBooked);
      return;
    }
  }
  
  Logger.log('Warning: Slot ' + slotId + ' not found when processing cancellation');
}

/**
 * Send cancellation notification emails
 */
function sendCancellationNotifications(parentName, parentEmail, experimenter, startDT, childName, childAge, cfg) {
  var dateStr = Utilities.formatDate(startDT, Session.getScriptTimeZone(), 'EEE MMM d, yyyy - h:mm a');
  
  // Get experimenter details
  var experimenterName = getExperimenterName(experimenter);
  
  var emailData = {
    PARENT_NAME: parentName || getNameFromEmail(parentEmail),
    CHILD_NAME: childName,
    CHILD_AGE: childAge || 'Not provided',
    PARENT_EMAIL: parentEmail,
    DATE_TIME: dateStr,
    EXPERIMENTER: experimenter || 'None',
    EXPERIMENTER_NAME: experimenterName,
    LAB_NAME: cfg.LAB_NAME || 'Mind & Culture Lab',
    LAB_ADDRESS: cfg.LAB_ADDRESS || '',
    LAB_WEBSITE: cfg.LAB_WEBSITE || '',
    LAB_FACEBOOK: cfg.LAB_FACEBOOK || '',
    PRINCIPAL_INVESTIGATOR: cfg.PRINCIPAL_INVESTIGATOR || 'Dorsa Amir',
    PROTOCOL_NUMBER: cfg.PROTOCOL_NUMBER || '',
    LAB_EMAIL: cfg.LAB_EMAIL || 'dukemaclab@gmail.com'
  };
  
  // Email to parent
  if (parentEmail) {
    try {
      var subject = cfg.EMAIL_CANCEL_PARENT_SUBJECT || 'Appointment Cancelled: ' + dateStr;
      var plainBody = cfg.EMAIL_CANCEL_PARENT_BODY;
      var htmlBody = cfg.EMAIL_CANCEL_PARENT_BODY_HTML;
      
      if (!plainBody) {
        plainBody = 'This is a confirmation that your appointment has been cancelled.\n\n' +
            'Cancelled appointment:\n' +
            'Child: {CHILD_NAME}' + (childAge ? ' ({CHILD_AGE})' : '') + '\n' +
            'Date/Time: {DATE_TIME}\n\n' +
            'If you did not cancel this appointment or have questions, please contact us immediately.';
      }
      
      if (!htmlBody) {
        htmlBody = '<div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">' +
            '<div style="background: #f8d7da; border-left: 4px solid #dc3545; padding: 15px; margin-bottom: 20px;">' +
            '<h2 style="color: #721c24; margin: 0;">Appointment Cancelled</h2>' +
            '</div>' +
            '<p>This is a confirmation that your appointment has been cancelled.</p>' +
            '<table style="width: 100%; border-collapse: collapse; margin: 20px 0;">' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Child:</strong></td><td style="padding: 8px;">{CHILD_NAME}' + (childAge ? ' ({CHILD_AGE})' : '') + '</td></tr>' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Date/Time:</strong></td><td style="padding: 8px;">{DATE_TIME}</td></tr>' +
            '</table>' +
            '<p>If you did not cancel this appointment or have questions, please contact us immediately at <a href="mailto:{LAB_EMAIL}">{LAB_EMAIL}</a>.</p>' +
            '<p>Best regards,<br><strong>{LAB_NAME}</strong></p>' +
            '</div>';
      }
      
      // Fill in placeholders
      subject = fillEmailTemplate(subject, emailData);
      plainBody = fillEmailTemplate(plainBody, emailData);
      htmlBody = fillEmailTemplate(htmlBody, emailData);
      
      MailApp.sendEmail({
        to: parentEmail,
        subject: subject,
        body: plainBody,
        htmlBody: htmlBody
      });
      
      Logger.log('Sent cancellation email to parent: ' + parentEmail);
    } catch (e) {
      Logger.log('Error sending email to parent: ' + e.message);
    }
  }
  
  // Email to experimenter
  if (experimenter) {
    try {
      var subject = cfg.EMAIL_CANCEL_EXPERIMENTER_SUBJECT || 'Appointment Cancelled: ' + dateStr;
      var plainBody = cfg.EMAIL_CANCEL_EXPERIMENTER_BODY;
      var htmlBody = cfg.EMAIL_CANCEL_EXPERIMENTER_BODY_HTML;
      
      if (!plainBody) {
        plainBody = 'An appointment has been cancelled.\n\n' +
            'Details:\n' +
            'Child: {CHILD_NAME}' + (childAge ? ' ({CHILD_AGE})' : '') + '\n' +
            'Parent: {PARENT_EMAIL}\n' +
            'Date/Time: {DATE_TIME}\n\n' +
            'The time slot is now available for new bookings.';
      }
      
      if (!htmlBody) {
        htmlBody = '<div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">' +
            '<h2 style="color: #333;">Appointment Cancelled</h2>' +
            '<p>An appointment has been cancelled.</p>' +
            '<table style="width: 100%; border-collapse: collapse; margin: 20px 0;">' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Child:</strong></td><td style="padding: 8px;">{CHILD_NAME}' + (childAge ? ' ({CHILD_AGE})' : '') + '</td></tr>' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Parent:</strong></td><td style="padding: 8px;">{PARENT_EMAIL}</td></tr>' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Date/Time:</strong></td><td style="padding: 8px;">{DATE_TIME}</td></tr>' +
            '</table>' +
            '<p>The time slot is now available for new bookings.</p>' +
            '</div>';
      }
      
      // Fill in placeholders
      subject = fillEmailTemplate(subject, emailData);
      plainBody = fillEmailTemplate(plainBody, emailData);
      htmlBody = fillEmailTemplate(htmlBody, emailData);
      
      MailApp.sendEmail({
        to: experimenter,
        subject: subject,
        body: plainBody,
        htmlBody: htmlBody
      });
      
      Logger.log('Sent cancellation email to experimenter: ' + experimenter);
    } catch (e) {
      Logger.log('Error sending email to experimenter: ' + e.message);
    }
  }
  
  // Email to lab
  var labEmail = cfg.LAB_EMAIL;
  if (labEmail) {
    try {
      var subject = cfg.EMAIL_CANCEL_LAB_SUBJECT || 'Lab Appointment Cancelled: ' + dateStr;
      var plainBody = cfg.EMAIL_CANCEL_LAB_BODY;
      var htmlBody = cfg.EMAIL_CANCEL_LAB_BODY_HTML;
      
      if (!plainBody) {
        plainBody = 'An appointment has been cancelled.\n\n' +
            'Details:\n' +
            'Child: {CHILD_NAME}' + (childAge ? ' ({CHILD_AGE})' : '') + '\n' +
            'Parent: {PARENT_EMAIL}\n' +
            'Experimenter: {EXPERIMENTER}\n' +
            'Date/Time: {DATE_TIME}\n\n' +
            'The time slot is now available for new bookings.';
      }
      
      if (!htmlBody) {
        htmlBody = '<div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto;">' +
            '<h2 style="color: #333;">Lab Appointment Cancelled</h2>' +
            '<p>An appointment has been cancelled.</p>' +
            '<table style="width: 100%; border-collapse: collapse; margin: 20px 0;">' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Child:</strong></td><td style="padding: 8px;">{CHILD_NAME}' + (childAge ? ' ({CHILD_AGE})' : '') + '</td></tr>' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Parent:</strong></td><td style="padding: 8px;">{PARENT_EMAIL}</td></tr>' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Experimenter:</strong></td><td style="padding: 8px;">{EXPERIMENTER}</td></tr>' +
            '<tr><td style="padding: 8px; background: #f0f0f0;"><strong>Date/Time:</strong></td><td style="padding: 8px;">{DATE_TIME}</td></tr>' +
            '</table>' +
            '<p>The time slot is now available for new bookings.</p>' +
            '</div>';
      }
      
      // Fill in placeholders
      subject = fillEmailTemplate(subject, emailData);
      plainBody = fillEmailTemplate(plainBody, emailData);
      htmlBody = fillEmailTemplate(htmlBody, emailData);
      
      MailApp.sendEmail({
        to: labEmail,
        subject: subject,
        body: plainBody,
        htmlBody: htmlBody
      });
      
      Logger.log('Sent cancellation email to lab: ' + labEmail);
    } catch (e) {
      Logger.log('Error sending email to lab: ' + e.message);
    }
  }
}

/**
 * Manually process cancellations for a specific event ID
 * Useful for testing or manual cancellation processing
 */
function manualCancelByEventId(eventId) {
  var sheets = _getSheets();
  var bookingsSheet = sheets.bookings;
  
  if (!bookingsSheet) {
    Logger.log('Bookings sheet not found');
    return { success: false, message: 'Bookings sheet not found' };
  }
  
  var data = bookingsSheet.getDataRange().getValues();
  if (data.length < 2) {
    return { success: false, message: 'No bookings found' };
  }
  
  var headers = data[0];
  var eventIdCol = headers.indexOf('CalendarEventId');
  
  if (eventIdCol === -1) {
    return { success: false, message: 'CalendarEventId column not found' };
  }
  
  // Find the booking with this event ID
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var rowEventId = String(row[eventIdCol] || '').trim();
    
    if (rowEventId === eventId) {
      processCancellation(i + 1, row, headers);
      return { success: true, message: 'Cancellation processed' };
    }
  }
  
  return { success: false, message: 'Event ID not found in bookings' };
}

/**
 * Cancel a booking by slotId and parentEmail
 * Returns { success: true/false, message: '...' }
 */
function cancelBooking(slotId, parentEmail) {
  var lock = LockService.getScriptLock();
  lock.waitLock(5000);

  try {
    var sheets = _getSheets();
    var slotsSheet = sheets.slots;
    var bookingsSheet = sheets.bookings;
    
    if (!slotsSheet || !bookingsSheet) {
      return { success: false, message: 'Required sheets not found' };
    }

    // Find the booking
    var bookingsData = bookingsSheet.getDataRange().getValues();
    var headers = bookingsData[0];
    var bookingRow = -1;
    var booking = null;
    
    var slotIdCol = headers.indexOf('SlotID');
    var parentEmailCol = headers.indexOf('ParentEmail');
    var startDTCol = headers.indexOf('StartDateTime');
    var parentNameCol = headers.indexOf('ParentName');
    var childFirstNameCol = headers.indexOf('ChildFirstName');
    var assignedExpCol = headers.indexOf('AssignedExperimenter');
    var calEventIdCol = headers.indexOf('CalendarEventId');
    
    for (var i = 1; i < bookingsData.length; i++) {
      if (bookingsData[i][slotIdCol] == slotId && bookingsData[i][parentEmailCol] == parentEmail) {
        booking = bookingsData[i];
        bookingRow = i + 1;
        break;
      }
    }
    
    if (!booking) {
      return { success: false, message: 'Booking not found' };
    }
    
    var startDT = booking[startDTCol];
    var parentName = booking[parentNameCol] || getNameFromEmail(parentEmail);
    var childFirstName = booking[childFirstNameCol];
    var assignedExperimenter = booking[assignedExpCol];
    var calendarEventId = booking[calEventIdCol];
    
    // Update the slot to decrease booked count
    var slotsData = slotsSheet.getDataRange().getValues();
    var slotRow = -1;
    
    for (var i = 1; i < slotsData.length; i++) {
      if (slotsData[i][0] == slotId) {
        slotRow = i + 1;
        var currentBooked = Number(slotsData[i][3]) || 0;
        slotsSheet.getRange(slotRow, 4).setValue(Math.max(0, currentBooked - 1));
        break;
      }
    }
    
    // Delete the calendar event
    if (calendarEventId) {
      try {
        deleteCalendarEventById(calendarEventId, calendarIdFromBookingRow(headers, booking));
      } catch (e) {
        Logger.log('Error deleting calendar event: ' + e.message);
      }
    }
    
    // Delete the booking row
    bookingsSheet.deleteRow(bookingRow);
    
    // Send cancellation emails using the same function as automatic cancellations
    var cfg = _getSettings();
    var childAgeCol = headers.indexOf('ChildAge');
    var childAge = childAgeCol !== -1 ? booking[childAgeCol] : '';
    
    sendCancellationNotifications(parentName, parentEmail, assignedExperimenter, startDT, childFirstName, childAge, cfg);
    
    return { success: true, message: 'Booking cancelled successfully' };
    
  } catch (e) {
    Logger.log('Error in cancelBooking: ' + e.message);
    return { success: false, message: 'Error cancelling booking: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

/** ============= Admin helpers ============= **/

function adminSummary() {
  var slots = getAvailableSlots();
  var total = slots.length;
  var avail = slots.filter(function(s){ return s.remaining > 0; }).length;
  return { totalSlots: total, availableSlots: avail };
}

function _studySlug(name) {
  var slug = String(name || '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '');
  return slug || 'study';
}

function _normalizeHeaderKey(header) {
  return String(header || '').trim().toLowerCase().replace(/[^a-z0-9]+/g, '');
}

function _findStudyCol(headers, aliases) {
  var normalized = headers.map(_normalizeHeaderKey);
  for (var a = 0; a < aliases.length; a++) {
    var idx = normalized.indexOf(_normalizeHeaderKey(aliases[a]));
    if (idx !== -1) return idx;
  }
  return -1;
}

function _parseStudyDuration(val) {
  if (typeof val === 'number') {
    return (!isNaN(val) && val > 0) ? val : NaN;
  }
  var match = String(val === null || typeof val === 'undefined' ? '' : val)
    .trim()
    .match(/^(\d+(?:\.\d+)?)\s*(?:m|min|mins|minute|minutes)?$/i);
  if (!match) return NaN;
  var num = Number(match[1]);
  return (!isNaN(num) && num > 0) ? num : NaN;
}

function _isStudyActive(val) {
  if (val === false) return false;
  var text = String(val === null || typeof val === 'undefined' ? '' : val).trim().toLowerCase();
  if (!text) return true;
  return text !== 'no' && text !== 'false' && text !== '0' && text !== 'inactive' && text !== 'off';
}

function _studyColumns(headers) {
  return {
    name: _findStudyCol(headers, ['StudyName', 'Name', 'Study', 'Title']),
    duration: _findStudyCol(headers, [
      'DurationMins', 'DurationMin', 'DurationMinutes', 'Duration',
      'SlotDurationMins', 'SlotDurationMin', 'SlotDurationMinutes', 'SlotDuration',
      'DefaultDurationMins', 'DefaultDuration', 'LengthMins', 'Length', 'Minutes'
    ]),
    color: _findStudyCol(headers, ['CalendarColor', 'EventColor', 'GCalColor', 'Color']),
    calendarId: _findStudyCol(headers, ['CalendarId', 'CalendarID', 'GCalId', 'GoogleCalendarId']),
    consent: _findStudyCol(headers, ['ConsentFormUrl', 'ConsentUrl', 'ConsentLink', 'ConsentForm', 'ConsentFormLink']),
    qualtricsSurvey: _findStudyCol(headers, ['QualtricsSurveyId', 'QualtricsSurveyID', 'SurveyId', 'SurveyID']),
    id: _findStudyCol(headers, ['StudyID', 'ID', 'Code']),
    active: _findStudyCol(headers, ['Active', 'IsActive', 'Enabled', 'Status']),
    modality: _findStudyCol(headers, ['Modality', 'Format', 'Type', 'LocationType'])
  };
}

function _studyNotFoundMessage(input) {
  var ss = SpreadsheetApp.getActive();
  var sheet = ss.getSheetByName('Studies');
  if (!sheet || sheet.getLastRow() < 2) {
    return 'The Studies sheet is missing or has no study rows. Run Bookings → Setup Studies sheet, add each study, and try again.';
  }
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var cols = _studyColumns(headers);
  var missing = [];
  if (cols.name === -1) missing.push('StudyName');
  if (cols.duration === -1) missing.push('DurationMins');
  if (missing.length > 0) {
    return 'The Studies sheet is missing required column(s): ' + missing.join(', ') + '.\n\n' +
      'Run Bookings → Setup Studies sheet to append the missing column(s) without erasing your data, ' +
      'enter a number like 25 or 45 in DurationMins, and try again.';
  }
  var studies = loadStudies();
  if (studies.length === 0) {
    return 'No active studies with a valid DurationMins were found on the Studies sheet.\n\n' +
      'Check that each study has a number like 25 or 45 in DurationMins (and Active is Yes, if you have an Active column).';
  }
  var lines = studies.map(function(s) {
    return '• ' + s.name + (s.id ? '  (ID: ' + s.id + ')' : '') + ' — ' + s.duration + ' min';
  });
  var entered = String(input || '').trim();
  return '“' + entered + '” was not found on the Studies sheet.\n\n' +
    'Available studies (enter either the name or StudyID):\n' + lines.join('\n');
}

function loadStudies(includeInactive) {
  var ss = SpreadsheetApp.getActive();
  var sheet = ss.getSheetByName('Studies');
  if (!sheet || sheet.getLastRow() < 2) return [];
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var cols = _studyColumns(headers);
  if (cols.name === -1 || cols.duration === -1) {
    Logger.log('Studies sheet missing required column(s): nameCol=' + cols.name + ', durCol=' + cols.duration);
    return [];
  }
  var studies = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var active = cols.active === -1 ? true : _isStudyActive(row[cols.active]);
    if (!includeInactive && !active) continue;
    var name = String(row[cols.name] || '').trim();
    var duration = _parseStudyDuration(row[cols.duration]);
    if (!name || isNaN(duration)) continue;
    studies.push({
      id: cols.id !== -1 ? String(row[cols.id] || '').trim() : '',
      name: name,
      duration: duration,
      color: cols.color !== -1 ? String(row[cols.color] || '').trim().toUpperCase().replace(/\s+/g, '_') : '',
      calendarId: cols.calendarId !== -1 ? String(row[cols.calendarId] || '').trim() : '',
      consentUrl: cols.consent !== -1 ? String(row[cols.consent] || '').trim() : '',
      qualtricsSurveyId: cols.qualtricsSurvey !== -1 ? String(row[cols.qualtricsSurvey] || '').trim() : '',
      modality: cols.modality !== -1 ? String(row[cols.modality] || '').trim() : '',
      active: active
    });
  }
  return studies;
}

function getStudyByName(studyName) {
  var target = String(studyName || '').trim().toLowerCase();
  if (!target) return null;
  var studies = loadStudies(true);
  for (var i = 0; i < studies.length; i++) {
    if (studies[i].name.toLowerCase() === target) return studies[i];
    if (studies[i].id && studies[i].id.toLowerCase() === target) return studies[i];
  }
  return null;
}

function studyStatusSummary() {
  var all = loadStudies(true);
  var active = [];
  var paused = [];
  all.forEach(function(s) {
    if (s.active) active.push(s);
    else paused.push(s);
  });
  var lines = [];
  if (active.length) {
    lines.push('ACTIVE (ok to generate slots):');
    active.forEach(function(s) {
      lines.push('• ' + s.name + ' — ' + s.duration + ' min');
    });
  } else {
    lines.push('No studies are Active. Set Active = Yes on the Studies tab for anything you want families to book.');
  }
  if (paused.length) {
    lines.push('');
    lines.push('PAUSED (coming back from a break: set Active = Yes, then generate):');
    paused.forEach(function(s) {
      lines.push('• ' + s.name);
    });
  }
  return { all: all, active: active, paused: paused, message: lines.join('\n') };
}

function getStudiesForClient() {
  var baseUrl = '';
  try {
    baseUrl = ScriptApp.getService().getUrl() || '';
  } catch (e) {
    baseUrl = '';
  }
  return loadStudies().map(function(study) {
    return {
      id: study.id,
      name: study.name,
      duration: study.duration,
      color: study.color,
      url: baseUrl ? (baseUrl + '?study=' + encodeURIComponent(study.name)) : ''
    };
  });
}

function setupStudiesSheet() {
  if (!_requireAdmin('Setup Studies sheet')) return;
  var ss = SpreadsheetApp.getActive();
  var sheet = ss.getSheetByName('Studies');
  if (!sheet) sheet = ss.insertSheet('Studies');
  var desired = ['DurationMins', 'CalendarColor', 'StudyName', 'CalendarId', 'ConsentFormUrl', 'QualtricsSurveyId', 'Active'];

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, desired.length).setValues([desired]);
    _styleHeaderRow(sheet, desired.length);
    sheet.getRange(2, 1, 2, desired.length).setValues([
      [25, 'PALE_BLUE', 'Example 25-minute study', '', '', '', 'Yes'],
      [45, 'PALE_GREEN', 'Example 45-minute study', '', '', '', 'Yes']
    ]);
    sheet.autoResizeColumns(1, desired.length);
    orderLabSheets();
    SpreadsheetApp.getUi().alert(
      'Studies sheet',
      'Add one row per study.\n\n' +
      'DurationMins: 25 or 45\n' +
      'CalendarColor: PALE_BLUE, PALE_GREEN, MAUVE, PALE_RED, YELLOW, ORANGE, CYAN, GRAY, BLUE, GREEN, or RED\n' +
      'StudyName: the name families will see\n' +
      'CalendarId: that study’s Google Calendar ID\n' +
      'ConsentFormUrl: Qualtrics survey link for families\n' +
      'QualtricsSurveyId: SV_… survey ID (consent answers stay in Qualtrics; leave blank to skip checks).\n' +
      'Active: Yes to offer bookings / generate slots; No to pause over a break.\n\n' +
      'Delete the example rows before generating slots.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    return;
  }

  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var data = sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), lastCol).getValues();
  var headers = data[0];
  var cols = _studyColumns(headers);
  var extraHeaders = [];
  for (var h = 0; h < headers.length; h++) {
    var name = String(headers[h] || '').trim();
    if (!name) continue;
    var key = _normalizeHeaderKey(name);
    var isDesired = desired.some(function(d) { return _normalizeHeaderKey(d) === key; });
    if (!isDesired) extraHeaders.push(name);
  }
  var newHeaders = desired.concat(extraHeaders);
  var newRows = [newHeaders];
  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    var mapped = [
      cols.duration !== -1 ? row[cols.duration] : '',
      cols.color !== -1 ? row[cols.color] : '',
      cols.name !== -1 ? row[cols.name] : '',
      cols.calendarId !== -1 ? row[cols.calendarId] : '',
      cols.consent !== -1 ? row[cols.consent] : '',
      cols.qualtricsSurvey !== -1 ? row[cols.qualtricsSurvey] : '',
      cols.active !== -1 ? row[cols.active] : 'Yes'
    ];
    extraHeaders.forEach(function(eh) {
      var idx = -1;
      for (var i = 0; i < headers.length; i++) {
        if (String(headers[i] || '').trim() === eh) { idx = i; break; }
      }
      mapped.push(idx !== -1 ? row[idx] : '');
    });
    newRows.push(mapped);
  }
  if (sheet.getMaxColumns() < newHeaders.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), newHeaders.length - sheet.getMaxColumns());
  }
  sheet.getRange(1, 1, newRows.length, newHeaders.length).setValues(newRows);
  _styleHeaderRow(sheet, newHeaders.length);
  sheet.autoResizeColumns(1, newHeaders.length);
  orderLabSheets();
  SpreadsheetApp.getUi().alert(
    'Studies sheet ready',
    'Columns are DurationMins, CalendarColor, StudyName, CalendarId, ConsentFormUrl, QualtricsSurveyId, Active.\n\n' +
    'Set QualtricsSurveyId (SV_…) per study and Bookings → Set Qualtrics API token. Consent answers stay in Qualtrics. Active = No pauses a study over a break.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function updateStudyDuration(studyName, minutes) {
  var ss = SpreadsheetApp.getActive();
  var sheet = ss.getSheetByName('Studies');
  if (!sheet || sheet.getLastRow() < 2) return;
  var data = sheet.getDataRange().getValues();
  var cols = _studyColumns(data[0]);
  if (cols.duration === -1 || (cols.name === -1 && cols.id === -1)) return;
  var target = String(studyName || '').trim().toLowerCase();
  for (var i = 1; i < data.length; i++) {
    var rowName = cols.name !== -1 ? String(data[i][cols.name] || '').trim().toLowerCase() : '';
    var rowId = cols.id !== -1 ? String(data[i][cols.id] || '').trim().toLowerCase() : '';
    if (rowName === target || (rowId && rowId === target)) {
      sheet.getRange(i + 1, cols.duration + 1).setValue(minutes);
      return;
    }
  }
}

function ensureSlotsStudyColumn(sheet) {
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i]).trim() === 'Study') return i;
  }
  var col = sheet.getLastColumn() + 1;
  sheet.getRange(1, col).setValue('Study').setFontWeight('bold').setBackground('#4285f4').setFontColor('#ffffff');
  return col - 1;
}

function applyStudyEventColor(event, colorName) {
  var key = String(colorName || '').trim().toUpperCase().replace(/\s+/g, '_');
  if (!key) return;
  try {
    var color = CalendarApp.EventColor[key];
    if (!color) {
      Logger.log('Unknown calendar color: ' + colorName);
      return;
    }
    event.setColor(color);
  } catch (e) {
    Logger.log('Could not set calendar color ' + colorName + ': ' + e.message);
  }
}

function appendConsentIfMissing(body, url, isHtml) {
  url = String(url || '').trim();
  if (!url) return body;
  body = String(body || '');
  if (body.indexOf(url) !== -1) return body;
  if (isHtml) {
    var safe = url.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    return body + '<p>Please complete the consent form before the appointment:<br><a href="' + safe + '">' + safe + '</a></p>';
  }
  return body + '\n\nPlease complete the consent form before the appointment:\n' + url;
}

function normalizeSlackMention(raw) {
  var text = String(raw || '').trim();
  var match = text.match(/U[A-Z0-9]+/i);
  if (!match) return text;
  return '<@' + match[0] + '>';
}

function notifyExperimenterSlack(cfg, experimenterEmail, emailData) {
  try {
    var webhook = slackWebhookFromSettings(cfg);
    if (!webhook) {
      Logger.log('Slack skipped: SLACK_WEBHOOK_URL is not set');
      return;
    }
    var mapping = getExperimenterSlackMapping();
    var slackId = mapping[String(experimenterEmail || '').toLowerCase()];
    if (!slackId) {
      Logger.log('Slack skipped: no SlackUserID for ' + experimenterEmail);
      return;
    }
    sendSlackNotification(
      webhook,
      slackId,
      emailData.EXPERIMENTER_NAME || experimenterEmail,
      emailData.DATE || '',
      emailData.TIME || '',
      emailData.CHILD_NAME || '',
      emailData.PARENT_NAME || '',
      'New appointment booked'
    );
  } catch (e) {
    Logger.log('Slack notification failed (booking still saved): ' + e.message);
  }
}

function labSheetTabOrder() {
  return ['Settings', 'Studies', 'Experimenters', 'SpecialDates', 'LabBlackouts', 'Bookings'];
}

function orderLabSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return;
  var special = ss.getSheetByName('SpecialDates') || ss.getSheetByName('ExperimenterDateRanges');
  if (special && special.getName() !== 'SpecialDates') {
    try { special.setName('SpecialDates'); } catch (e) {}
  }
  var activeSheet = null;
  try { activeSheet = ss.getActiveSheet(); } catch (e) {}
  var names = labSheetTabOrder();
  var targetPos = 1;
  for (var i = 0; i < names.length; i++) {
    var sheet = ss.getSheetByName(names[i]);
    if (!sheet) continue;
    try {
      if (sheet.getIndex() !== targetPos) {
        ss.setActiveSheet(sheet);
        ss.moveActiveSheet(targetPos);
      }
      targetPos++;
    } catch (e) {}
  }
  if (activeSheet) {
    try { ss.setActiveSheet(activeSheet); } catch (e) {}
  }
}

function setQualtricsApiToken() {
  if (!_requireAdmin('Set Qualtrics API token')) return;
  var ui = SpreadsheetApp.getUi();
  var existing = qualtricsApiToken();
  var resp = ui.prompt(
    'Qualtrics API token',
    (existing ? 'A token is already saved (not shown). Paste a new token to replace it, or Cancel to keep the current one.\n\n' : '') +
    'Create a token in Qualtrics: Account Settings → Qualtrics IDs / API. It is stored in Apps Script properties, not on the Settings sheet.\n\n' +
    'Also set QUALTRICS_DATACENTER in Settings if Duke is not yul1 (e.g. iad1).',
    ui.ButtonSet.OK_CANCEL
  );
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  var token = String(resp.getResponseText() || '').trim();
  if (!token) {
    ui.alert('No token entered', 'The saved token was not changed.', ui.ButtonSet.OK);
    return;
  }
  PropertiesService.getScriptProperties().setProperty('QUALTRICS_API_TOKEN', token);
  ui.alert('Saved', 'Qualtrics API token stored. Add QualtricsSurveyId (SV_…) on each Studies row, plus embedded data ParentEmail and ChildName on the survey.', ui.ButtonSet.OK);
}

function uiOrderLabSheets() {
  if (!_requireAdmin('Reorder tabs')) return;
  orderLabSheets();
  SpreadsheetApp.getUi().alert(
    'Tabs reordered',
    'Bottom tabs are now: Settings, Studies, Experimenters, SpecialDates, LabBlackouts, Bookings.\n\nOther sheets (Slots, etc.) stay to the right.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function onOpen() {
  try { orderLabSheets(); } catch (e) {}
  var ui = SpreadsheetApp.getUi();
  var menu = ui.createMenu('Bookings');
  var admin = _isAdmin();
  if (admin) {
    menu.addItem('Settings', 'setupSettingsSheet')
      .addItem('Set Qualtrics API token', 'setQualtricsApiToken')
      .addItem('Studies', 'setupStudiesSheet')
      .addItem('Experimenters', 'setupExperimentersSheet')
      .addItem('SpecialDates', 'setupSpecialDatesSheet')
      .addItem('LabBlackouts', 'setupLabBlackoutsSheet')
      .addItem('Apply lab blackouts', 'applyLabBlackouts')
      .addSeparator()
      .addItem('Bookings: generate slots', 'uiGenerateSlots')
      .addItem('Bookings: transition slot duration', 'uiTransitionSlotDuration')
      .addItem('Reorder tabs', 'uiOrderLabSheets')
      .addSeparator();
  }
  var reminderMenu = ui.createMenu('Reminder Emails');
  if (admin) {
    reminderMenu.addItem('Setup automatic reminders', 'setupReminderTrigger')
      .addItem('Send reminders now (manual)', 'sendReminderEmails');
  }
  reminderMenu.addItem('Test reminder email', 'testReminderEmail')
    .addItem('Test reminder coverage', 'testReminderCoverage')
    .addItem('Test consent form check', 'testConsentCheck');
  if (admin) reminderMenu.addItem('Remove automatic reminders', 'removeReminderTrigger');
  menu.addSubMenu(reminderMenu);

  var fiabotMenu = ui.createMenu('Fiabot (Slack)');
  if (admin) fiabotMenu.addItem('Setup Fiabot', 'setupFiabotTrigger');
  fiabotMenu.addItem('Test Fiabot', 'testFiabot')
    .addItem('Send notifications now', 'sendSlackReminders')
    .addItem('Clear notification history', 'clearFiabotHistory');
  if (admin) fiabotMenu.addItem('Disable Fiabot', 'removeFiabotTrigger');
  menu.addSubMenu(fiabotMenu);

  var cancelMenu = ui.createMenu('Cancellation Detection');
  if (admin) cancelMenu.addItem('Setup auto-cancellation detection', 'setupCancellationTrigger');
  cancelMenu.addItem('Check for cancellations now (manual)', 'manualCheckForCancellations');
  if (admin) cancelMenu.addItem('Remove auto-detection', 'removeCancellationTrigger');
  menu.addSubMenu(cancelMenu)
    .addSeparator()
    .addItem('View assignment stats', 'uiShowAssignmentStats');
  if (admin) menu.addItem('Cancel booking', 'uiCancelBooking');
  menu.addSeparator()
    .addItem('Test: Show settings', 'testSettings')
    .addItem('Test: Count slots', 'testCountSlots')
    .addToUi();
}


/**
 * Merge Mind & Culture Lab Settings defaults without wiping existing values.
 */
function setupSettingsSheet() {
  if (!_requireAdmin('Setup Settings sheet')) return;
  var ss = SpreadsheetApp.getActive();
  var sheet = ss.getSheetByName('Settings');
  if (!sheet) sheet = ss.insertSheet('Settings');

  var existing = {};
  var lastRow = sheet.getLastRow();
  if (lastRow >= 1) {
    var lastCol = Math.max(sheet.getLastColumn(), 2);
    var data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    var start = String(data[0][0] || '').trim().toLowerCase() === 'key' ? 1 : 0;
    for (var i = start; i < data.length; i++) {
      var k = String(data[i][0] || '').trim();
      if (k) existing[k] = { value: data[i][1], notes: data[i].length > 2 ? data[i][2] : '' };
    }
  }

  var defaults = [
    ['LAB_NAME', 'Mind & Culture Lab', 'Shown in emails and signatures'],
    ['LAB_EMAIL', 'dukemaclab@gmail.com', 'Lab inbox for parents + booking/cancel CCs'],
    ['LAB_PHONE', '', 'Fallback if experimenter has no phone'],
    ['LAB_ADDRESS', '', 'Lab mailing / visit address'],
    ['LAB_WEBSITE', '', 'Lab website URL'],
    ['LAB_FACEBOOK', '', 'Optional; leave blank if unused'],
    ['PRINCIPAL_INVESTIGATOR', 'Dorsa Amir', 'PI name for consent/reminder footers'],
    ['PROTOCOL_NUMBER', '', 'REPLACE: IRB/protocol number'],
    ['ADMIN_EMAILS', '', 'Comma-separated lab admins who can run setup/generate/cancel'],
    ['SHIFT_START_BUFFER_MIN', '15', 'Minutes after an RA shift start before they can take a slot'],
    ['DEFAULT_ZOOM_LINK', '', 'Optional fallback Zoom'],
    ['SLACK_WEBHOOK_URL', '', 'Optional incoming webhook for booking pings and Fiabot'],
    ['QUALTRICS_DATACENTER', 'yul1', 'Qualtrics API host prefix (Duke is often yul1 or iad1); token is set via the Bookings menu'],
    ['DAYS_AHEAD', '14', 'Default booking horizon (days)'],
    ['EMAIL_BOOKING_SUBJECT', 'Booking confirmation: {DATE_TIME}', 'Parent booking subject'],
    ['EMAIL_BOOKING_BODY', 'Thank you — your booking with the Mind & Culture Lab is confirmed.\n\nStudy: {STUDY_NAME}\nWhen: {DATE_TIME}\nDuration: {DURATION} minutes\nAssigned experimenter: {EXPERIMENTER_NAME}\n\nPlease complete the consent form before the appointment:\n{CONSENT_FORM_URL}\n\nIf you need to cancel please contact us at {LAB_EMAIL}.', 'Parent booking plain text'],
    ['EMAIL_BOOKING_BODY_HTML', '', 'Optional HTML'],
    ['EMAIL_BOOKING_EXPERIMENTER_SUBJECT', 'New Appointment: {DATE_TIME}', ''],
    ['EMAIL_BOOKING_EXPERIMENTER_BODY', 'You have been assigned a new Mind & Culture Lab appointment.\n\nChild: {CHILD_NAME} ({CHILD_AGE})\nParent: {PARENT_NAME} ({PARENT_EMAIL})\nDate/Time: {DATE_TIME}\nDuration: {DURATION} minutes\n\nThis appointment has been added to your calendar.', ''],
    ['EMAIL_BOOKING_EXPERIMENTER_BODY_HTML', '', ''],
    ['EMAIL_REMINDER_SUBJECT', 'Reminder: Your Mind & Culture Lab appointment tomorrow at {TIME}', ''],
    ['EMAIL_REMINDER_BODY', 'Dear {PARENT_NAME},\n\nThis is a reminder of your Mind & Culture Lab appointment with {CHILD_NAME} tomorrow at {DATE_TIME}.\n\nZoom: {ZOOM_LINK}\nPhone: {EXPERIMENTER_PHONE}\nDuration: {DURATION} minutes\n\nPlease join from a quiet space. Customize the study description in this Settings row.\n\nBest,\n{EXPERIMENTER_NAME}\n\nPrincipal Investigator: {PRINCIPAL_INVESTIGATOR}\nProtocol #: {PROTOCOL_NUMBER}\n\n--\n{LAB_NAME}\n{LAB_ADDRESS}\n{LAB_WEBSITE}', 'Customize study wording here'],
    ['EMAIL_REMINDER_BODY_HTML', '', ''],
    ['EMAIL_REMINDER_CONSENT_NEEDED', 'IMPORTANT: CONSENT FORM REQUIRED\n\nHi {PARENT_NAME},\n\nReminder: your appointment is tomorrow at {TIME}.\n\nPlease complete the consent form for {CHILD_NAME}:\n{CONSENT_FORM_URL}\n\nWhen: {DATE_TIME}\nDuration: {DURATION} minutes\nExperimenter: {EXPERIMENTER_NAME}\nPhone: {EXPERIMENTER_PHONE}\nZoom: {ZOOM_LINK}\n\nQuestions? {LAB_EMAIL}\n\nBest regards,\n{LAB_NAME}', ''],
    ['EMAIL_REMINDER_CONSENT_NEEDED_HTML', '', ''],
    ['EMAIL_CANCEL_PARENT_SUBJECT', 'Appointment Cancelled: {DATE_TIME}', ''],
    ['EMAIL_CANCEL_PARENT_BODY', 'This confirms that your Mind & Culture Lab appointment has been cancelled.\n\nChild: {CHILD_NAME}\nDate/Time: {DATE_TIME}\n\nIf you did not cancel or have questions, contact {LAB_EMAIL}.', ''],
    ['EMAIL_CANCEL_PARENT_BODY_HTML', '', ''],
    ['EMAIL_CANCEL_EXPERIMENTER_SUBJECT', 'Appointment Cancelled: {DATE_TIME}', ''],
    ['EMAIL_CANCEL_EXPERIMENTER_BODY', 'A Mind & Culture Lab appointment has been cancelled.\n\nChild: {CHILD_NAME}\nParent: {PARENT_EMAIL}\nDate/Time: {DATE_TIME}\n\nThe time slot is now available for new bookings.', ''],
    ['EMAIL_CANCEL_EXPERIMENTER_BODY_HTML', '', ''],
    ['EMAIL_CANCEL_LAB_SUBJECT', 'Lab Appointment Cancelled: {DATE_TIME}', ''],
    ['EMAIL_CANCEL_LAB_BODY', 'An appointment has been cancelled.\n\nChild: {CHILD_NAME}\nParent: {PARENT_EMAIL}\nExperimenter: {EXPERIMENTER}\nDate/Time: {DATE_TIME}\n\nThe time slot is now available.', ''],
    ['EMAIL_CANCEL_LAB_BODY_HTML', '', '']
  ];

  var defaultKeys = {};
  var rows = defaults.map(function(r) {
    defaultKeys[r[0]] = true;
    if (existing[r[0]] && String(existing[r[0]].value) !== '') {
      return [r[0], existing[r[0]].value, existing[r[0]].notes || r[2]];
    }
    if (existing[r[0]]) {
      return [r[0], existing[r[0]].value, existing[r[0]].notes || r[2]];
    }
    return r;
  });
  Object.keys(existing).forEach(function(k) {
    if (!defaultKeys[k]) rows.push([k, existing[k].value, existing[k].notes || '']);
  });

  sheet.clear();
  sheet.getRange(1, 1, 1, 3).setValues([['Key', 'Value', 'Notes']]);
  _styleHeaderRow(sheet, 3);
  sheet.getRange(2, 1, rows.length, 3).setValues(rows);
  sheet.getRange(2, 1, rows.length, 1).setBackground('#eeeeee');
  sheet.getRange(2, 2, rows.length, 1).setBackground('#ffffff');
  sheet.getRange(2, 3, rows.length, 1).setBackground('#eeeeee');
  sheet.setColumnWidth(1, 280);
  sheet.setColumnWidth(2, 480);
  sheet.setColumnWidth(3, 280);
  orderLabSheets();

  SpreadsheetApp.getUi().alert(
    'Settings sheet ready',
    'Existing values were kept. Calendar ID and Qualtrics live on the Studies sheet (CalendarId, ConsentFormUrl, QualtricsSurveyId). Set the API token from the Bookings menu, not this sheet.\n\n' +
    'Fill ADMIN_EMAILS (comma-separated) and SHIFT_START_BUFFER_MIN (default 15). Email templates stay here.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function setupExperimenterDateRangesSheet() {
  setupSpecialDatesSheet();
}

/**
 * Setup SpecialDates (RA out / extra availability). Reads this tab first, with ExperimenterDateRanges as fallback.
 */
function setupSpecialDatesSheet() {
  if (!_requireAdmin('Setup SpecialDates sheet')) return;
  var ss = SpreadsheetApp.getActive();
  var rangeSheet = ss.getSheetByName('SpecialDates') || ss.getSheetByName('ExperimenterDateRanges');
  
  if (!rangeSheet) {
    rangeSheet = ss.insertSheet('SpecialDates');
  } else if (rangeSheet.getName() === 'ExperimenterDateRanges') {
    try { rangeSheet.setName('SpecialDates'); } catch (e) {}
  }

  if (rangeSheet.getLastRow() >= 1) {
    _styleHeaderRow(rangeSheet, Math.max(rangeSheet.getLastColumn(), 4));
    rangeSheet.getRange('B:C').setNumberFormat('yyyy-mm-dd');
    orderLabSheets();
    SpreadsheetApp.getUi().alert(
      'SpecialDates ready',
      'Existing rows were kept. Email / StartDate / EndDate / Available still apply at slot generation AND when families book.\n\nAvailable = No blocks that RA; Available = Yes is a special-in window.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    return;
  }
  
  // Headers
  rangeSheet.getRange(1,1,1,4).setValues([['Email','StartDate','EndDate','Available']]);
  rangeSheet.getRange(1,1,1,4).setFontWeight('bold').setBackground('#4285f4').setFontColor('#ffffff');
  
  // Example data showing different use cases
  var today = new Date();
  var nextWeek = new Date(today.getTime() + 7 * 24 * 60 * 60 * 1000);
  var nextMonth = new Date(today.getTime() + 30 * 24 * 60 * 60 * 1000);
  var inTwoWeeks = new Date(today.getTime() + 14 * 24 * 60 * 60 * 1000);
  
  // PLACEHOLDER rows — replace emails with Mind & Culture Lab experimenter addresses
  rangeSheet.getRange(2,1,4,4).setValues([
    ['researcher1@yourinstitution.edu', nextWeek, nextMonth, 'No'],  // vacation / unavailable
    ['researcher2@yourinstitution.edu', today, inTwoWeeks, 'Yes'],   // special availability window
    ['backup@yourinstitution.edu', nextWeek, nextMonth, 'No'],
    ['researcher1@yourinstitution.edu', today, nextWeek, 'Yes']
  ]);
  
  // Format date columns
  rangeSheet.getRange('B:C').setNumberFormat('yyyy-mm-dd');
  
  // Add data validation for Available column
  var rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Yes', 'No'], true)
    .build();
  rangeSheet.getRange('D2:D1000').setDataValidation(rule);
  
  // Add notes
  rangeSheet.getRange('A2').setNote('Enter experimenter email (must match Experimenters sheet)');
  rangeSheet.getRange('B2').setNote('Start date of the date range (inclusive)');
  rangeSheet.getRange('C2').setNote('End date of the date range (inclusive)');
  rangeSheet.getRange('D2').setNote('Yes = Available during this period (override to make available)\nNo = Unavailable during this period (like vacation)');
  
  // Auto-resize columns
  rangeSheet.autoResizeColumns(1, 4);
  
  // Add explanation text
  var explanation = 'HOW TO USE THIS SHEET (Mind & Culture Lab):\n\n' +
      '1. VACATIONS/UNAVAILABLE: Set Available = "No" to block an experimenter during a date range\n' +
      '   Example: researcher1@yourinstitution.edu is on vacation from Dec 15 to Dec 25\n\n' +
      '2. SPECIAL AVAILABILITY: Set Available = "Yes" to ONLY make them available during specific dates\n' +
      '   Example: researcher2@yourinstitution.edu is only available for a special project Jan 1-15\n\n' +
      '3. MULTIPLE RANGES: You can have multiple rows for the same person\n' +
      '   Example: Researcher One unavailable Dec 15-25, but available Jan 1-5\n\n' +
      '4. PRIORITY: Date ranges override the regular schedule in Experimenters sheet\n\n' +
      'NOTE: This only affects NEW slot generation. Existing slots are not changed.';
  
  _styleHeaderRow(rangeSheet, 4);
  orderLabSheets();
  SpreadsheetApp.getUi().alert(
    'SpecialDates sheet created',
    explanation.replace('NOTE: This only affects NEW slot generation. Existing slots are not changed.',
      'These ranges apply when generating slots and when families book, so leftover slots hide if an RA is out.'),
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function setupLabBlackoutsSheet() {
  if (!_requireAdmin('Setup LabBlackouts sheet')) return;
  var ss = SpreadsheetApp.getActive();
  var sheet = ss.getSheetByName('LabBlackouts');
  if (!sheet) sheet = ss.insertSheet('LabBlackouts');
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 3).setValues([['StartDate', 'EndDate', 'Note']]);
    sheet.getRange(2, 1, 1, 3).setValues([[new Date(), new Date(), 'Winter break example — replace dates']]);
  }
  _styleHeaderRow(sheet, 3);
  sheet.getRange('A:B').setNumberFormat('yyyy-mm-dd');
  sheet.autoResizeColumns(1, 3);
  orderLabSheets();
  SpreadsheetApp.getUi().alert(
    'LabBlackouts',
    'Add inclusive date ranges when the whole lab is closed (winter break, holidays).\n\n' +
    'Then run Bookings → Apply lab blackouts to delete unbooked slots in those ranges. Existing bookings stay.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function applyLabBlackouts() {
  if (!_requireAdmin('Apply lab blackouts')) return;
  var ui = SpreadsheetApp.getUi();
  var blackouts = loadLabBlackouts();
  if (!blackouts.length) {
    ui.alert('No blackouts', 'Add rows on LabBlackouts (StartDate, EndDate, Note), then run this again.', ui.ButtonSet.OK);
    return;
  }
  var slotsSheet = _getSheets().slots;
  if (!slotsSheet || slotsSheet.getLastRow() < 2) {
    ui.alert('No slots', 'There are no slots to clean up.', ui.ButtonSet.OK);
    return;
  }
  var data = slotsSheet.getDataRange().getValues();
  var deleted = 0;
  for (var i = data.length - 1; i >= 1; i--) {
    var startDT = data[i][1];
    if (!(startDT instanceof Date)) startDT = new Date(startDT);
    if (isNaN(startDT)) continue;
    var booked = Number(data[i][3]) || 0;
    if (booked > 0) continue;
    if (isLabBlackoutDate(startDT, blackouts)) {
      slotsSheet.deleteRow(i + 1);
      deleted++;
    }
  }
  ui.alert('Lab blackouts applied', 'Removed ' + deleted + ' unbooked slot(s). Booked appointments were left in place.', ui.ButtonSet.OK);
}

/**
 * Manually check for cancelled events and process them
 * Shows a summary of results in a dialog
 */
function manualCheckForCancellations() {
  var ui = SpreadsheetApp.getUi();
  
  ui.alert('Checking for Cancellations', 'Scanning all bookings for cancelled calendar events...\n\nThis may take a moment.', ui.ButtonSet.OK);
  
  try {
    // Get count before
    var sheets = _getSheets();
    var bookingsSheet = sheets.bookings;
    var beforeCount = bookingsSheet ? (bookingsSheet.getLastRow() - 1) : 0;
    
    // Run the check
    checkForDeletedEvents();
    
    // Get count after
    var afterCount = bookingsSheet ? (bookingsSheet.getLastRow() - 1) : 0;
    var cancelled = beforeCount - afterCount;
    
    var message = 'Cancellation Check Complete!\n\n';
    
    if (cancelled > 0) {
      message += '✅ Found and processed ' + cancelled + ' cancelled event(s)\n\n';
      message += 'Actions taken:\n';
      message += '• Updated slot availability\n';
      message += '• Sent notification emails to:\n';
      message += '  - Parents\n';
      message += '  - Experimenters\n';
      message += '  - Lab (if configured)\n';
      message += '• Removed cancelled bookings\n\n';
      message += 'Check the Executions log (Apps Script) for details.';
    } else {
      message += '✓ No cancelled events found.\n\n';
      message += 'All ' + beforeCount + ' bookings are still valid.';
    }
    
    ui.alert('Results', message, ui.ButtonSet.OK);
    
  } catch (e) {
    ui.alert('Error', 'An error occurred while checking for cancellations:\n\n' + e.message + '\n\nCheck the Executions log for details.', ui.ButtonSet.OK);
    Logger.log('Error in manualCheckForCancellations: ' + e.message);
    Logger.log('Stack: ' + e.stack);
  }
}

/**
 * Setup time-based trigger to check for calendar cancellations
 * Run this once to enable automatic cancellation detection
 */
function setupCancellationTrigger() {
  if (!_requireAdmin('Setup auto-cancellation detection')) return;
  var ui = SpreadsheetApp.getUi();
  
  // Ask user for frequency
  var response = ui.alert(
    'Cancellation Detection Frequency',
    'How often should the system check for cancelled appointments?\n\n' +
    '• Every 10 minutes = Near-instant detection (recommended)\n' +
    '• Every hour = Less frequent checks\n\n' +
    'Choose "Yes" for every 10 minutes, or "No" for hourly.',
    ui.ButtonSet.YES_NO
  );
  
  // Delete existing triggers for checkForDeletedEvents to avoid duplicates
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'checkForDeletedEvents') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  
  var frequency;
  if (response === ui.Button.YES) {
    // Create new trigger to run every 10 minutes
    ScriptApp.newTrigger('checkForDeletedEvents')
      .timeBased()
      .everyMinutes(10)
      .create();
    frequency = 'every 10 minutes';
  } else {
    // Create new trigger to run every hour
    ScriptApp.newTrigger('checkForDeletedEvents')
      .timeBased()
      .everyHours(1)
      .create();
    frequency = 'every hour';
  }
  
  Logger.log('Cancellation detection trigger set up - will run ' + frequency);
  ui.alert('Success!', 'Automatic cancellation detection is now enabled!\n\nThe system will check for cancelled calendar events ' + frequency + ' and send notifications automatically.', ui.ButtonSet.OK);
}

/**
 * Remove the time-based trigger for cancellation detection
 */
function removeCancellationTrigger() {
  if (!_requireAdmin('Remove auto-detection')) return;
  var triggers = ScriptApp.getProjectTriggers();
  var removedCount = 0;
  
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'checkForDeletedEvents') {
      ScriptApp.deleteTrigger(trigger);
      removedCount++;
    }
  });
  
  Logger.log('Removed ' + removedCount + ' cancellation detection trigger(s)');
  SpreadsheetApp.getUi().alert('Triggers Removed', 'Removed ' + removedCount + ' cancellation detection trigger(s).\n\nAutomatic cancellation detection is now disabled.', SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * Handle calendar event changes (deletions)
 * Note: This function exists for compatibility but cannot be automatically triggered
 * by Google Calendar. Use setupCancellationTrigger() to enable automatic detection.
 */
function onCalendarUpdate(e) {
  try {
    Logger.log('onCalendarUpdate called - checking for deleted events');
    checkForDeletedEvents();
  } catch (error) {
    Logger.log('Error in onCalendarUpdate: ' + error.message);
  }
}

/**
 * Show assignment statistics for all experimenters
 */
function uiShowAssignmentStats() {
  var ui = SpreadsheetApp.getUi();
  var counts = getExperimenterAssignmentCounts();
  
  if (Object.keys(counts).length === 0) {
    ui.alert('Assignment Statistics', 'No bookings found yet.', ui.ButtonSet.OK);
    return;
  }
  
  // Sort by count descending
  var entries = [];
  for (var email in counts) {
    entries.push({ email: email, count: counts[email] });
  }
  entries.sort(function(a, b) { return b.count - a.count; });
  
  var message = 'Current Assignment Distribution:\n\n';
  entries.forEach(function(entry) {
    var name = getExperimenterName(entry.email);
    message += name + ' (' + entry.email + '): ' + entry.count + ' assignments\n';
  });
  
  var total = entries.reduce(function(sum, e) { return sum + e.count; }, 0);
  var avg = (total / entries.length).toFixed(1);
  message += '\nTotal: ' + total + ' assignments';
  message += '\nAverage: ' + avg + ' per experimenter';
  
  ui.alert('Assignment Statistics', message, ui.ButtonSet.OK);
}

function uiGenerateSlots() {
  if (!_requireAdmin('Generate slots')) return;
  var ui = SpreadsheetApp.getUi();
  var status = studyStatusSummary();

  if (!status.active.length) {
    ui.alert(
      'No active studies',
      status.message + '\n\nOn the Studies tab, set Active = Yes for studies that are back from break, then run this again.',
      ui.ButtonSet.OK
    );
    return;
  }

  var studyResp = ui.prompt(
    'Generate slots — which active study?',
    status.message + '\n\nType an ACTIVE study name exactly. Paused studies will not get new slots.\n\nDuration comes from that Studies row.',
    ui.ButtonSet.OK_CANCEL
  );
  if (studyResp.getSelectedButton() != ui.Button.OK) return;
  var study = getStudyByName(studyResp.getResponseText());
  if (!study) {
    ui.alert(_studyNotFoundMessage(studyResp.getResponseText()));
    return;
  }
  if (!study.active) {
    ui.alert(
      study.name + ' is paused',
      'Active is not Yes on the Studies tab, so slots were not generated.\n\nComing back from a break: set Active = Yes for this study, check LabBlackouts, then generate slots.',
      ui.ButtonSet.OK
    );
    return;
  }
  var duration = study.duration;
  
  // Step 1: Get date range
  var resp = ui.prompt('Generate slots', 'Enter start date YYYY-MM-DD and days (comma) e.g. 2025-12-05,30', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() != ui.Button.OK) return;
  var parts = resp.getResponseText().split(',');
  if (parts.length < 2) { ui.alert('Invalid input'); return; }
  var start = parts[0].trim();
  var days = Number(parts[1].trim());
  
  // Step 3: Get daily hours
  var hoursResp = ui.prompt(
    'Daily Hours',
    'Enter start and end hours (24-hour format, comma-separated)\n\n' +
    'Example: 9,19 means 9 AM to 7 PM\n' +
    'Example: 8,17 means 8 AM to 5 PM',
    ui.ButtonSet.OK_CANCEL
  );
  if (hoursResp.getSelectedButton() != ui.Button.OK) return;
  
  var hoursParts = hoursResp.getResponseText().split(',');
  if (hoursParts.length < 2) {
    ui.alert('Invalid input. Please enter two numbers separated by a comma.');
    return;
  }
  
  var startHour = Number(hoursParts[0].trim());
  var endHour = Number(hoursParts[1].trim());
  
  if (isNaN(startHour) || isNaN(endHour) || startHour < 0 || startHour > 23 || endHour < 0 || endHour > 23 || startHour >= endHour) {
    ui.alert('Invalid hours. Please enter valid 24-hour times with start before end.');
    return;
  }
  
  // Convert to 12-hour format for display
  var startDisplay = (startHour === 0 ? 12 : startHour > 12 ? startHour - 12 : startHour) + (startHour >= 12 ? ' PM' : ' AM');
  var endDisplay = (endHour === 0 ? 12 : endHour > 12 ? endHour - 12 : endHour) + (endHour >= 12 ? ' PM' : ' AM');
  
  // Step 4: Confirm before generating
  var confirmResp = ui.alert(
    'Confirm Slot Generation',
    'This will generate slots with these settings:\n\n' +
    '• Study: ' + study.name + '\n' +
    '• Start date: ' + start + '\n' +
    '• Number of days: ' + days + '\n' +
    '• Slot duration: ' + duration + ' minutes (from the Studies sheet)\n' +
    '• Hours: ' + startDisplay + ' - ' + endDisplay + '\n\n' +
    'This adds slots for this study only. Other studies and existing bookings stay.\n\n' +
    'Continue?',
    ui.ButtonSet.YES_NO
  );
  
  if (confirmResp != ui.Button.YES) return;
  
  // Generate slots
  var result = createDailySlots(start, days, startHour, endHour, duration, study.name);
  
  // Reconcile with existing bookings
  reconcileBookingsWithSlots();
  
  ui.alert('Success!', 'Generated ' + result.inserted + ' new ' + duration + '-minute slots for ' + study.name + '.\n\nOther studies and existing bookings were left in place.', ui.ButtonSet.OK);
}

/**
 * Transition from old slot duration to new slot duration
 * This removes all UNBOOKED slots from a certain date forward and regenerates with new duration
 * Keeps all existing bookings intact
 */
function uiTransitionSlotDuration() {
  if (!_requireAdmin('Transition to new slot duration')) return;
  var ui = SpreadsheetApp.getUi();

  var studyResp = ui.prompt(
    'Which study?',
    'Enter the study name exactly as it appears on the Studies sheet.\n\nOnly unbooked slots for that study are replaced. Other studies stay.',
    ui.ButtonSet.OK_CANCEL
  );
  if (studyResp.getSelectedButton() != ui.Button.OK) return;
  var study = getStudyByName(studyResp.getResponseText());
  if (!study) {
    ui.alert(_studyNotFoundMessage(studyResp.getResponseText()));
    return;
  }
  if (!study.active) {
    ui.alert(
      study.name + ' is paused',
      'Set Active = Yes on the Studies tab before regenerating slots for this study.',
      ui.ButtonSet.OK
    );
    return;
  }
  
  // Step 1: Get cutoff date
  var dateResp = ui.prompt(
    'Transition to New Slot Duration',
    'Study: ' + study.name + '\n\n' +
    'Enter the date to START using the new duration (YYYY-MM-DD).\n\n' +
    'Example: 2025-02-01\n\n' +
    'Unbooked slots for this study from this date forward will be deleted and regenerated.\n' +
    'Other studies and existing bookings stay.',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (dateResp.getSelectedButton() != ui.Button.OK) return;
  var cutoffDate = dateResp.getResponseText().trim();
  
  // Validate date format
  var cutoffParts = cutoffDate.split('-');
  if (cutoffParts.length !== 3) {
    ui.alert('Invalid date format. Use YYYY-MM-DD');
    return;
  }
  
  var cutoff = new Date(cutoffParts[0], cutoffParts[1] - 1, cutoffParts[2]);
  if (isNaN(cutoff)) {
    ui.alert('Invalid date');
    return;
  }
  
  // Step 2: Get number of days to generate
  var daysResp = ui.prompt(
    'How Many Days?',
    'How many days forward from ' + cutoffDate + ' should we generate slots?\n\n' +
    'Example: 60 (for 2 months)',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (daysResp.getSelectedButton() != ui.Button.OK) return;
  var days = Number(daysResp.getResponseText().trim());
  
  if (isNaN(days) || days <= 0) {
    ui.alert('Please enter a positive number of days');
    return;
  }
  
  // Step 3: Get new slot duration
  var durationResp = ui.prompt(
    'New Slot Duration',
    'Enter the NEW slot duration in minutes:\n\n' +
    'Example: 40',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (durationResp.getSelectedButton() != ui.Button.OK) return;
  var newDuration = Number(durationResp.getResponseText().trim());
  
  if (isNaN(newDuration) || newDuration <= 0) {
    ui.alert('Please enter a valid duration');
    return;
  }
  
  // Step 4: Get daily hours
  var hoursResp = ui.prompt(
    'Daily Hours',
    'Enter start and end hours (24-hour format, comma-separated)\n\n' +
    'Example: 9,19 means 9 AM to 7 PM\n' +
    'Example: 8,17 means 8 AM to 5 PM',
    ui.ButtonSet.OK_CANCEL
  );
  if (hoursResp.getSelectedButton() != ui.Button.OK) return;
  
  var hoursParts = hoursResp.getResponseText().split(',');
  if (hoursParts.length < 2) {
    ui.alert('Invalid input. Please enter two numbers separated by a comma.');
    return;
  }
  
  var startHour = Number(hoursParts[0].trim());
  var endHour = Number(hoursParts[1].trim());
  
  if (isNaN(startHour) || isNaN(endHour) || startHour < 0 || startHour > 23 || endHour < 0 || endHour > 23 || startHour >= endHour) {
    ui.alert('Invalid hours. Please enter valid 24-hour times with start before end.');
    return;
  }
  
  // Convert to 12-hour format for display
  var startDisplay = (startHour === 0 ? 12 : startHour > 12 ? startHour - 12 : startHour) + (startHour >= 12 ? ' PM' : ' AM');
  var endDisplay = (endHour === 0 ? 12 : endHour > 12 ? endHour - 12 : endHour) + (endHour >= 12 ? ' PM' : ' AM');
  
  // Step 5: Confirm
  var confirmResp = ui.alert(
    'Confirm Transition',
    '⚠️ This will:\n\n' +
    '1. DELETE unbooked ' + study.name + ' slots from ' + cutoffDate + ' forward\n' +
    '2. KEEP every other study, and keep bookings for ' + study.name + '\n' +
    '3. Generate new ' + newDuration + '-minute slots for ' + days + ' days\n' +
    '4. Hours: ' + startDisplay + ' - ' + endDisplay + '\n' +
    '5. Update this study\'s duration on the Studies sheet to ' + newDuration + ' minutes\n\n' +
    'Continue?',
    ui.ButtonSet.YES_NO
  );
  
  if (confirmResp != ui.Button.YES) return;
  
  try {
    // Execute transition
    var result = transitionSlotDuration(cutoffDate, days, newDuration, startHour, endHour, study.name);
    
    ui.alert(
      'Transition Complete!',
      '✅ ' + study.name + ' now uses ' + newDuration + '-minute slots\n\n' +
      'Summary:\n' +
      '• Removed ' + result.deletedSlots + ' unbooked slots for this study\n' +
      '• Preserved ' + result.preservedBookings + ' existing bookings\n' +
      '• Created ' + result.newSlots + ' new ' + newDuration + '-minute slots\n' +
      '• Hours: ' + startDisplay + ' - ' + endDisplay + '\n\n' +
      'Other studies were not changed.',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('Error', 'An error occurred during transition:\n\n' + e.message, ui.ButtonSet.OK);
    Logger.log('Error in uiTransitionSlotDuration: ' + e.message);
    Logger.log('Stack: ' + e.stack);
  }
}

/**
 * Internal function to handle slot duration transition
 * @param {string} cutoffDateStr - Date string in YYYY-MM-DD format
 * @param {number} numDays - Number of days to generate
 * @param {number} newDuration - New slot duration in minutes
 * @param {number} startHour - Start hour (24-hour format, default 9)
 * @param {number} endHour - End hour (24-hour format, default 17)
 * @return {Object} Stats about the transition
 */
function transitionSlotDuration(cutoffDateStr, numDays, newDuration, startHour, endHour, studyName) {
  // Set defaults if not provided
  if (typeof startHour === 'undefined') startHour = 9;
  if (typeof endHour === 'undefined') endHour = 17;
  studyName = String(studyName || '').trim();
  if (!studyName) throw new Error('A study name is required');
  
  var sheets = _getSheets();
  var slotsSheet = sheets.slots;
  var bookingsSheet = sheets.bookings;
  
  if (!slotsSheet) {
    throw new Error('Slots sheet not found');
  }
  
  // Parse cutoff date
  var cutoffParts = cutoffDateStr.split('-');
  var cutoffDate = new Date(cutoffParts[0], cutoffParts[1] - 1, cutoffParts[2]);
  cutoffDate.setHours(0, 0, 0, 0);
  
  Logger.log('Starting transition for ' + studyName + ': cutoff=' + cutoffDate.toISOString() + ', days=' + numDays + ', duration=' + newDuration + ', hours=' + startHour + '-' + endHour);
  
  // Step 1: Get all existing bookings to preserve
  var bookedSlotIds = {};
  if (bookingsSheet) {
    var bookingsData = bookingsSheet.getDataRange().getValues();
    var headers = bookingsData[0];
    var slotIdCol = headers.indexOf('SlotID');
    
    if (slotIdCol !== -1) {
      for (var i = 1; i < bookingsData.length; i++) {
        var slotId = bookingsData[i][slotIdCol];
        if (slotId) {
          bookedSlotIds[slotId] = true;
        }
      }
    }
  }
  
  Logger.log('Found ' + Object.keys(bookedSlotIds).length + ' booked slots to preserve');
  
  // Step 2: Delete all UNBOOKED slots from cutoff date forward
  var slotsData = slotsSheet.getDataRange().getValues();
  var headers = slotsData[0];
  
  var studyCol = headers.indexOf('Study');
  var targetStudy = studyName.toLowerCase();
  var width = headers.length;
  function padRow(row) {
    var copy = [];
    for (var c = 0; c < width; c++) {
      copy.push(c < row.length ? row[c] : '');
    }
    return copy;
  }

  var rowsToKeep = [padRow(headers)];
  var deletedCount = 0;
  var preservedCount = 0;
  
  for (var i = 1; i < slotsData.length; i++) {
    var row = slotsData[i];
    var slotId = row[0];
    var startDT = row[1];
    var rowStudy = studyCol !== -1 ? String(row[studyCol] || '').trim().toLowerCase() : '';
    
    if (!(startDT instanceof Date)) {
      startDT = new Date(startDT);
    }
    
    // Other studies, and older rows with no study name, stay
    if (rowStudy !== targetStudy) {
      rowsToKeep.push(padRow(row));
      continue;
    }
    
    // If slot is before cutoff date, keep it
    if (startDT < cutoffDate) {
      rowsToKeep.push(padRow(row));
      continue;
    }
    
    // If slot is booked, keep it
    if (bookedSlotIds[slotId]) {
      rowsToKeep.push(padRow(row));
      preservedCount++;
      Logger.log('Preserving booked slot: ' + slotId);
    } else {
      // Unbooked slot for this study after cutoff - delete it
      deletedCount++;
    }
  }
  
  Logger.log('Keeping ' + (rowsToKeep.length - 1) + ' slots, deleting ' + deletedCount + ' unbooked slots for ' + studyName);
  
  // Step 3: Clear sheet and write kept rows
  slotsSheet.clear();
  if (rowsToKeep.length > 0) {
    slotsSheet.getRange(1, 1, rowsToKeep.length, width).setValues(rowsToKeep);
  }
  
  // Format header
  slotsSheet.getRange(1, 1, 1, width).setFontWeight('bold').setBackground('#4285f4').setFontColor('#ffffff');
  
  updateStudyDuration(studyName, newDuration);
  
  // Step 4: Generate new slots with new duration and hours
  Logger.log('Generating new ' + studyName + ' slots from ' + cutoffDateStr + ' for ' + numDays + ' days with ' + newDuration + ' min duration, hours ' + startHour + '-' + endHour);
  var result = createDailySlots(cutoffDateStr, numDays, startHour, endHour, newDuration, studyName);
  
  return {
    deletedSlots: deletedCount,
    preservedBookings: preservedCount,
    newSlots: result.inserted
  };
}

function uiCancelBooking() {
  if (!_requireAdmin('Cancel booking')) return;
  var ui = SpreadsheetApp.getUi();
  var resp = ui.prompt('Cancel booking', 'Enter SlotID and Parent Email (comma-separated)\ne.g. 2025-12-10T1000,parent@email.com', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() != ui.Button.OK) return;
  
  var parts = resp.getResponseText().split(',');
  if (parts.length < 2) { 
    ui.alert('Invalid input. Format: SlotID,email@example.com'); 
    return; 
  }
  
  var slotId = parts[0].trim();
  var email = parts[1].trim();
  
  var result = cancelBooking(slotId, email);
  
  if (result.success) {
    ui.alert('Success: ' + result.message);
  } else {
    ui.alert('Error: ' + result.message);
  }
}

/**
 * Create the Experimenters sheet with day-column availability
 * One row per person; Mon–Sun cells hold hour ranges (e.g. 9:00 AM-5:00 PM)
 */
function setupExperimentersSheet() {
  if (!_requireAdmin('Setup Experimenters sheet')) return;
  var ss = SpreadsheetApp.getActive();
  var expSheet = ss.getSheetByName('Experimenters');
  
  if (!expSheet) {
    expSheet = ss.insertSheet('Experimenters');
  }
  
  expSheet.clear();
  
  var headers = ['Name','Email','Mon','Tue','Wed','Thu','Fri','Sat','Sun','ZoomLink','PhoneNumber','SlackUserID','Priority','Studies'];
  expSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  _styleHeaderRow(expSheet, headers.length);
  
  // PLACEHOLDER rows — one row per person; empty day = unavailable
  expSheet.getRange(2, 1, 3, headers.length).setValues([
    ['Researcher One', 'researcher1@yourinstitution.edu', '9:00 AM-5:00 PM', '10:00 AM-3:00 PM', '9:00 AM-5:00 PM', '10:00 AM-3:00 PM', '9:00 AM-5:00 PM', '', '', 'https://zoom.us/j/REPLACE', '(555) 555-0100', '<@SLACK_ID_1>', 1, 'SAS'],
    ['Researcher Two', 'researcher2@yourinstitution.edu', '9:00 AM-4:00 PM', '9:00 AM-4:00 PM', '9:00 AM-4:00 PM', '1:00 PM-6:00 PM', '1:00 PM-6:00 PM', '', '', 'https://zoom.us/j/REPLACE', '(555) 555-0101', '<@SLACK_ID_2>', 1, 'GPS&PAL'],
    ['Backup Researcher', 'backup@yourinstitution.edu', '1:00 PM-6:00 PM', '1:00 PM-6:00 PM', '1:00 PM-6:00 PM', '1:00 PM-6:00 PM', '1:00 PM-6:00 PM', '', '', 'https://zoom.us/j/REPLACE', '(555) 555-0102', '<@SLACK_ID_3>', 2, 'CREATE']
  ]);
  
  expSheet.getRange('A2').setNote('One row per experimenter');
  expSheet.getRange('B2').setNote('Unique email used for calendar invites and assignment');
  expSheet.getRange('C2').setNote('Hours for that day, e.g. 9:00 AM-5:00 PM or 9:00-17:00. Leave blank if unavailable.');
  expSheet.getRange('J2').setNote('Personal Zoom link');
  expSheet.getRange('K2').setNote('Phone number, e.g. (555) 555-0100');
  expSheet.getRange('L2').setNote('Slack User ID, e.g. <@U01234ABC>');
  expSheet.getRange('M2').setNote('Priority: 1 = primary, 2 = backup, etc. Lower = higher priority.');
  expSheet.getRange('N2').setNote('Comma-separated study names from the Studies sheet. Blank = this person can run every study.');
  
  expSheet.autoResizeColumns(1, headers.length);
  orderLabSheets();
  
  SpreadsheetApp.getUi().alert(
    'Experimenters sheet created for Mind & Culture Lab!',
    'Replace the example rows with your real staff.\n\n' +
    'Availability format:\n' +
    '• One column per day (Mon–Sun)\n' +
    '• Put hours like: 9:00 AM-5:00 PM\n' +
    '• Leave a day blank if they are not available\n' +
    '• One row per person\n\n' +
    'Also fill Zoom, Phone, Slack ID, Priority, and Studies (which studies this person runs).',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function testSettings() {
  var cfg = _getSettings();
  Logger.log('Settings: ' + JSON.stringify(cfg));
  SpreadsheetApp.getUi().alert('Check logs (View > Executions)');
}

function testCountSlots() {
  var sheets = _getSheets();
  var data = sheets.slots.getDataRange().getValues();
  Logger.log('Total rows in Slots: ' + data.length);
  Logger.log('First data row: ' + JSON.stringify(data[1]));
  SpreadsheetApp.getUi().alert('Rows: ' + data.length + ' - Check logs for details');
}

function testExperimenters() {
  var schedules = loadExperimenterSchedules();
  Logger.log('Found ' + schedules.length + ' experimenter schedule entries');
  
  // Group by email to show unique experimenters
  var byEmail = {};
  schedules.forEach(function(exp) {
    if (!byEmail[exp.email]) {
      byEmail[exp.email] = [];
    }
    byEmail[exp.email].push(exp);
  });
  
  Logger.log('Unique experimenters: ' + Object.keys(byEmail).length);
  
  for (var email in byEmail) {
    var entries = byEmail[email];
    Logger.log('\n' + entries[0].name + ' (' + email + '):');
    entries.forEach(function(e) {
      Logger.log('  - ' + e.workDays.join(',') + ' from ' + e.startMinutes + ' to ' + e.endMinutes + ' mins');
    });
  }
}
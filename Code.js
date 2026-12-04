/**
 * Configuration
 */
const DRIVE_FOLDER_ID = "1Q8bWbUFUm03oondKiXTU0WTuZyEM0Xg_";   
const GEOFENCE_RADIUS_METERS = 300; 

/**
 * Overtime boundaries (minutes from midnight)
 * Early OT  = any punch-in time BEFORE 10:00 AM
 * Late OT   = any punch-out time AFTER 6:30 PM
 * The 6:00-6:30 PM window is ignored (neither shift nor OT).
 */
const SHIFT_START_MIN = 10 * 60;       // 10:00 AM = 600
const OT_EVENING_MIN  = 18 * 60 + 30;  // Mon-Fri: 6:30 PM = 1110
const OT_EVENING_MIN_SAT = 16 * 60 + 30; // Saturday: 4:30 PM = 990

/** Evening OT start (minutes) for a given date: Saturday 4:30 PM, otherwise 6:30 PM. */
function getOtEveningMin(dateVal) {
  if (dateVal) {
    const d = dateVal instanceof Date ? dateVal : new Date(dateVal);
    if (!isNaN(d.getTime()) && d.getDay() === 6) return OT_EVENING_MIN_SAT;
  }
  return OT_EVENING_MIN;
}

/**
 * Convert a time value (Date object or "HH:mm" string) to minutes from midnight.
 * Returns null if it can't be parsed.
 */
function toMinutes(timeVal) {
  if (timeVal === undefined || timeVal === null || timeVal === "") return null;
  if (timeVal instanceof Date) return timeVal.getHours() * 60 + timeVal.getMinutes();
  const parts = String(timeVal).split(':');
  const h = parseInt(parts[0], 10);
  const m = parseInt(parts[1], 10) || 0;
  return isNaN(h) ? null : h * 60 + m;
}

/**
 * Calculate OT from the actual punch in/out times.
 * Early portion (before 10:00) + Late portion (after 18:30) — both stack.
 * Returns { earlyMins, lateMins, totalMins, formatted } e.g. "2:15".
 */
function calculateOTHours(inTimeVal, outTimeVal, dateVal) {
  const inMin  = toMinutes(inTimeVal);
  const outMin = toMinutes(outTimeVal);
  const eveningMin = getOtEveningMin(dateVal);
  let earlyMins = 0, lateMins = 0;

  if (inMin  !== null && inMin  < SHIFT_START_MIN) earlyMins = SHIFT_START_MIN - inMin;
  if (outMin !== null && outMin > eveningMin)      lateMins  = outMin - eveningMin;

  const totalMins = earlyMins + lateMins;
  const h = Math.floor(totalMins / 60);
  const m = totalMins % 60;
  return {
    earlyMins: earlyMins,
    lateMins: lateMins,
    totalMins: totalMins,
    formatted: `${h}:${m.toString().padStart(2, '0')}`
  };
}


/**
 * Grace rule for what the UI shows: punch-in between 10:01 and 10:30 still shows the real time, but
 * the work hours are counted from 10:00. From 10:31 on (or before 10:00) the real time is used.
 * Returns { inTime, totalHours } (totalHours is left untouched unless the rule applies and an Out time exists).
 */
function applyInGrace(inVal, outVal, totalVal) {
  const inM = toMinutes(inVal);
  if (inM === null || inM <= SHIFT_START_MIN || inM > SHIFT_START_MIN + 30) return { inTime: inVal, totalHours: totalVal };
  const outM = toMinutes(outVal);
  let total = totalVal;
  if (outM !== null) {
    let diff = outM - SHIFT_START_MIN;
    if (diff < 0) diff += 1440;
    total = (Math.round(diff / 60 * 100) / 100).toFixed(2);
  }
  return { inTime: inVal, totalHours: total }; // In time stays real; only the hours count from 10:00
}

/**
 * Admin: every attendance row that has overtime (before 10:00 / after 6:30 PM, Sat 4:30 PM),
 * with approval status, for the Overtime tab.
 */
function getOvertimeRecords(filters) {
  filters = filters || {};
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog");
  const range = sheet.getDataRange();
  const disp = range.getDisplayValues();
  const raw = range.getValues();
  const startDate = filters.startDate ? new Date(filters.startDate) : null;
  const endDate = filters.endDate ? new Date(filters.endDate) : null;
  const emp = String(filters.employeeId || '').trim().toUpperCase();
  const morningIdx = otCol(disp[0], "MorningOverTimePermit");
  const eveningIdx = otCol(disp[0], "EveningOverTimePermit");
  const otHoursIdx = otCol(disp[0], "OvertimeHours");
  const out = [];
  for (let i = 1; i < disp.length; i++) {
    const row = disp[i];
    const d = parseSingleDate(raw[i][0]);
    if (!d) continue;
    if (startDate && d < startDate) continue;
    if (endDate && d > endDate) continue;
    if (emp && String(row[1]).trim().toUpperCase() !== emp) continue;
    const ot = calculateOTHours(row[3], row[4], raw[i][0]);
    if (ot.totalMins <= 0) continue;
    const mStat = permitStatus(morningIdx >= 0 ? row[morningIdx] : '');
    const eStat = permitStatus(eveningIdx >= 0 ? row[eveningIdx] : '');
    const parts = [];
    if (ot.earlyMins > 0) parts.push(mStat);
    if (ot.lateMins > 0) parts.push(eStat);
    const approved = parts.filter(function (p) { return p === 'Approved'; }).length;
    let status;
    if (approved === parts.length) status = 'Approved';
    else if (approved > 0) status = 'Partly approved';
    else status = parts.indexOf('Pending') >= 0 ? 'Pending' : 'Not requested';
    const mm = d.getUTCMonth() + 1, dd = d.getUTCDate(), yy = d.getUTCFullYear();
    const p2 = function (n) { return (n < 10 ? '0' : '') + n; };
    out.push({
      employeeId: row[1],
      name: row[2],
      date: mm + '/' + dd + '/' + yy,
      ymd: yy + '-' + p2(mm) + '-' + p2(dd),
      inTime: row[3] || 'N/A',
      outTime: row[4] || 'N/A',
      earlyMins: ot.earlyMins,
      lateMins: ot.lateMins,
      totalMins: ot.totalMins,
      morningOT: formatMins(ot.earlyMins),
      eveningOT: formatMins(ot.lateMins),
      totalOT: ot.formatted,
      paidOT: (otHoursIdx >= 0 && row[otHoursIdx]) || '0:00',
      status: status
    });
  }
  return out.reverse();
}

/**
 * Overtime permits live in two separate columns of AttendanceLog:
 *   "Morning OverTime permit" and "Evening OverTime permit"
 * Each holds "Approved", "Pending", or "N/A" (no OT in that window; blank is read as N/A).
 */
function permitStatus(v) {
  const t = String(v === undefined || v === null ? '' : v).trim();
  return t || 'N/A';
}

/** Human-readable label for tables, e.g. "Morning: Approved | Evening: Pending". */
function permitLabel(morning, evening) {
  return `Morning: ${permitStatus(morning)} | Evening: ${permitStatus(evening)}`;
}

/**
 * True if the sheet's timestamp/date value falls on the calendar day `ymd` ("yyyy-MM-dd"
 * from the date picker), compared in the spreadsheet's timezone. Ignores time of day.
 */
function isSameDay(cellValue, ymd) {
  let d = (cellValue instanceof Date) ? cellValue : new Date(cellValue);
  if (isNaN(d.getTime()) && typeof cellValue === 'string') {
    // Text like "11/3/2026 9:45:05" (M/d/yyyy) -- parse manually
    const m = cellValue.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    if (m) d = new Date(parseInt(m[3], 10), parseInt(m[1], 10) - 1, parseInt(m[2], 10), 12, 0, 0);
  }
  if (isNaN(d.getTime())) return false;
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  return Utilities.formatDate(d, tz, 'yyyy-MM-dd') === String(ymd).substring(0, 10);
}

/**
 * Find the 0-based column index for a header, ignoring case, spaces and underscores.
 * e.g. otCol(headers, "OvertimePermit") matches "OverTime permit".
 */
function otCol(headers, name) {
  const norm = function (x) { return String(x).toLowerCase().replace(/[\s_]+/g, ''); };
  const target = norm(name);
  for (let i = 0; i < headers.length; i++) {
    if (norm(headers[i]) === target) return i;
  }
  return -1;
}

/** Minutes -> "H:MM" */
function formatMins(totalMins) {
  const h = Math.floor(totalMins / 60);
  const m = totalMins % 60;
  return `${h}:${m.toString().padStart(2, '0')}`;
}

function doGet(e) {
  return HtmlService.createTemplateFromFile("Index")
    .evaluate()
    .setTitle("Attendance System")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/**
 * Include Other HTML Files
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Get Last Punch Status
 */
function getTodaysLastAction(employeeId) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog");
    const data = sheet.getDataRange().getValues();
    const todayStr = new Date().toDateString();

    // Loop backwards to find the very last entry for the employee for today
    for (let i = data.length - 1; i >= 1; i--) {
      const recordDate = new Date(data[i][0]);
      if (data[i][1] == employeeId && recordDate.toDateString() === todayStr) {
        const inTime = data[i][3];  // Column D
        const outTime = data[i][4]; // Column E

        // If there's an in-time but no out-time, the session is open.
        if (inTime && !outTime) {
          return "In"; // Currently punched in -> only Punch Out allowed
        }
        // In and Out both present -> day is finished, no further punches
        if (inTime && outTime) {
          return "Completed";
        }
        return "Out";
      }
    }
    // If no record is found for today, the state is "Out" (ready to punch in).
    return "Out";
  } catch (e) {
    Logger.log(`getTodaysLastAction error: ${e.message}`);
    return null; // Let the client handle the error
  }
}
/**
 * Authentication
 */
function login(employeeId, password) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Employees");
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == employeeId && data[i][2] == password) {
        logActivity_(String(data[i][0]), "Account", "Login", "Logged in");
        return {
          status: "success",
          employeeId: data[i][0],
          name: data[i][1],
          role: data[i][3]
        };
      }
    }
    logActivity_("", "Account", "Login failed", "Wrong ID or password for ID '" + String(employeeId).substring(0, 40) + "'", { result: "Failed", actorName: String(employeeId).substring(0, 40) });
    return { status: "error", message: "Invalid Employee ID or Password." };
  } catch (e) {
    Logger.log(`login error: ${e.message}`);
    return { status: "error", message: `Server error: ${e.message}` };
  }
}

function punchInOut(data) {
  try {
    const { employeeId, name, action, latitude, longitude, imageBase64 } = data;
    
    // Geofence check and image upload remain the same
    const geofenceCheck = checkGeofence(employeeId, latitude, longitude);
    const imageData = Utilities.base64Decode(imageBase64.split(',')[1]);
    const blob = Utilities.newBlob(imageData, 'image/jpeg', `${employeeId}_${new Date().getTime()}.jpg`);
    const imageFile = DriveApp.getFolderById(DRIVE_FOLDER_ID).createFile(blob);
    const imageUrl = imageFile.getUrl();
    
    const logSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog");
    const timezone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    const currentTime = Utilities.formatDate(new Date(), timezone, "HH:mm");
    const todayStr = new Date().toDateString();

    if (action === "In") {
      // Enforce one punch-in per day
      const existing = logSheet.getDataRange().getValues();
      for (let i = existing.length - 1; i >= 1; i--) {
        const recDate = new Date(existing[i][0]);
        if (String(existing[i][1]).trim() === String(employeeId).trim() && recDate.toDateString() === todayStr && existing[i][3] !== "") {
          logActivity_(employeeId, "Attendance", "Punch In", "Rejected: already punched in today", { result: "Failed" });
          return JSON.stringify({ status: "error", message: "You have already punched in today." });
        }
      }

      const newRowData = [
        new Date(), employeeId, name,
        currentTime, "", // In_Time, blank Out_Time
        latitude, longitude, // In coords
        "", "",             // Blank Out coords
        imageUrl, "",       // In image, blank Out image
        geofenceCheck.locationName, "", // In location, blank Out location
        geofenceCheck.status, "",       // In geofence, blank Out geofence
        "", "", "", "", "", "", ""      // Other columns are blank initially
      ];
      logSheet.appendRow(newRowData);
      logSheet.getRange(logSheet.getLastRow(), 1).setNumberFormat("mm/dd/yyyy hh:mm:ss"); // e.g. 11/21/2026 10:04:25

    } else { // action === "Out"
      const sheetData = logSheet.getDataRange().getValues();
      let targetRow = -1;

      // Find the last open session for this employee today by looping backwards
      for (let i = sheetData.length - 1; i >= 1; i--) {
        const recordDate = new Date(sheetData[i][0]);
        // Check for matching employee, today's date, and a blank Out_Time
        if (sheetData[i][1] == employeeId && recordDate.toDateString() === todayStr && sheetData[i][4] === '') {
          targetRow = i + 1;
          break;
        }
      }

      if (targetRow === -1) {
        let alreadyOut = false;
        for (let i = sheetData.length - 1; i >= 1; i--) {
          const recDate = new Date(sheetData[i][0]);
          if (sheetData[i][1] == employeeId && recDate.toDateString() === todayStr && sheetData[i][4] !== '') {
            alreadyOut = true;
            break;
          }
        }
        logActivity_(employeeId, "Attendance", "Punch Out", alreadyOut ? "Rejected: already punched out today" : "Rejected: not punched in today", { result: "Failed" });
        return JSON.stringify({
          status: "error",
          message: alreadyOut ? "You have already punched out today." : "Punch Out failed. You have not punched in today."
        });
      }

      // Update the found row with "Out" information using column indices
      logSheet.getRange(targetRow, 5).setValue(currentTime);                 // E: Out_Time
      logSheet.getRange(targetRow, 8).setValue(latitude);                    // H: Out_Latitude
      logSheet.getRange(targetRow, 9).setValue(longitude);                   // I: Out_Longitude
      logSheet.getRange(targetRow, 11).setValue(imageUrl);                   // K: Out_image_url
      logSheet.getRange(targetRow, 13).setValue(geofenceCheck.locationName); // M: Out_Location
      logSheet.getRange(targetRow, 15).setValue(geofenceCheck.status);       // O: Out_GeofenceStatus
    }
    
    // Call the new status calculation function after every successful punch
    updateDayStatusAndTotalHours(employeeId, new Date());
    
    logActivity_(employeeId, "Attendance", "Punch " + action, "Time " + currentTime + " | Geofence: " + geofenceCheck.status + " | Location: " + geofenceCheck.locationName + " | GPS " + latitude + ", " + longitude);
    return JSON.stringify({ status: "success", message: `Punch ${action} successful! (${geofenceCheck.status})` });
  } catch (e) {
    Logger.log(`punchInOut error: ${e.message}`);
    return JSON.stringify({ status: "error", message: `Server error: ${e.message}` });
  }
}

function getEmployeesOnLeave(startDate, endDate) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog");
    const data = sheet.getDataRange().getValues();
    const toLocal = function (s, fallback) { // "yyyy-MM-dd" -> local midnight
      const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
      if (m) return new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10));
      const f = fallback || new Date();
      return new Date(f.getFullYear(), f.getMonth(), f.getDate());
    };
    const from = toLocal(startDate);
    const to = endDate ? toLocal(endDate) : toLocal(startDate);
    const fromT = Math.min(from.getTime(), to.getTime());
    const toT = Math.max(from.getTime(), to.getTime());

    const leaveIdx = otCol(data[0], "LeaveApproved");
    const leaveRecords = [];
    const p2 = function (n) { return (n < 10 ? '0' : '') + n; };

    for (let i = 1; i < data.length; i++) {
      const rd = new Date(data[i][0]);
      if (isNaN(rd.getTime())) continue;
      const dayT = new Date(rd.getFullYear(), rd.getMonth(), rd.getDate()).getTime();
      if (dayT < fromT || dayT > toT) continue;
      const leaveStatus = leaveIdx >= 0 ? data[i][leaveIdx] : '';
      if (leaveStatus && leaveStatus !== "N/A" && String(leaveStatus).toLowerCase().includes("approved")) {
        leaveRecords.push({
          employeeId: data[i][1],
          employeeName: data[i][2],
          leaveStatus: leaveStatus,
          date: (rd.getMonth() + 1) + '/' + rd.getDate() + '/' + rd.getFullYear(),
          ymd: rd.getFullYear() + '-' + p2(rd.getMonth() + 1) + '-' + p2(rd.getDate())
        });
      }
    }
    return leaveRecords;
  } catch (e) {
    Logger.log(`getEmployeesOnLeave error: ${e.message}`);
    throw new Error("getEmployeesOnLeave failed: " + e.message);
  }
}

// Helper function to find the last row with actual content
function findLastContentRow(sheet) {
  const data = sheet.getDataRange().getValues();
  let lastContentRow = 1; // Start after header row
  for (let i = 1; i < data.length; i++) {
    const hasContent = data[i].some((cell, index) => {
      if (index < 3 && cell !== "" && !sheet.getRange(i + 1, index + 1).getFormula()) {
        return true;
      }
      return false;
    });
    if (hasContent) {
      lastContentRow = i + 1;
    }
  }
  return lastContentRow;
}

/**
 * Geolocation Helper
 */
function checkGeofence(employeeId, userLat, userLon) {
  try {
    const locationsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Employee_Locations");
    const data = locationsSheet.getDataRange().getValues();
    const employeeLocations = [];
    
    const trimmedEmployeeId = String(employeeId).trim();

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === trimmedEmployeeId) {
        const lat = parseFloat(data[i][2]);
        const lon = parseFloat(data[i][3]);
        if (!isNaN(lat) && !isNaN(lon)) {
          employeeLocations.push({ name: data[i][1], lat: lat, lon: lon });
        }
      }
    }

    if (employeeLocations.length === 0) {
      return { status: "No Location Assigned", locationName: "N/A" };
    }

    for (const loc of employeeLocations) {
      const distance = calculateDistance(userLat, userLon, loc.lat, loc.lon);
      if (distance <= GEOFENCE_RADIUS_METERS) {
        return { status: "In Range", locationName: loc.name };
      }
    }

    return { status: "Out of Range", locationName: "N/A" };
  } catch (e) {
    Logger.log(`checkGeofence error: ${e.message}`);
    return { status: "error", message: `Geofence check failed: ${e.message}` };
  }
}

function calculateDistance(lat1, lon1, lat2, lon2) {
  const R = 6371e3;
  const φ1 = lat1 * Math.PI / 180;
  const φ2 = lat2 * Math.PI / 180;
  const Δφ = (lat2 - lat1) * Math.PI / 180;
  const Δλ = (lon2 - lon1) * Math.PI / 180;
  const a = Math.sin(Δφ / 2) * Math.sin(Δφ / 2) + Math.cos(φ1) * Math.cos(φ2) * Math.sin(Δλ / 2) * Math.sin(Δλ / 2);
  const c = 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
  return R * c;
}

function getPersonalRecords(employeeId) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog");
    // Using getDisplayValues is much safer for IDs like LOG005
    const data = sheet.getDataRange().getDisplayValues(); 
    const timezone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    const records = [];
    
    // Clean and force to Uppercase
    const inputId = String(employeeId).trim().toUpperCase();
    Logger.log("Searching for Cleaned ID: '" + inputId + "'");

    const headers = data[0];
    const empIdIdx = headers.indexOf("Employee ID");
    const dateIdx = headers.indexOf("Date");
    const morningIdx = otCol(headers, "MorningOverTimePermit");
    const eveningIdx = otCol(headers, "EveningOverTimePermit");
    const otHoursIdx = otCol(headers, "OvertimeHours");
    const leaveIdx = otCol(headers, "LeaveApproved");
    const totalHoursIdx = otCol(headers, "Total_hours");

    for (let i = data.length - 1; i >= 1; i--) {
      // Force sheet ID to Uppercase for comparison
      const sheetId = String(data[i][empIdIdx]).trim().toUpperCase();
      
      if (sheetId === inputId) {
        let parsedDate = parseSingleDate(data[i][dateIdx]);
        let timestampISO = parsedDate ? parsedDate.toISOString() : new Date().toISOString();

        const gr = applyInGrace(data[i][3], data[i][4], totalHoursIdx >= 0 ? data[i][totalHoursIdx] : '');
        records.push({
          timestamp: timestampISO,
          inTime: gr.inTime || 'N/A',
          outTime: data[i][4] || 'N/A',
          inImageUrl: data[i][9] || 'N/A',
          outImageUrl: data[i][10] || 'N/A',
          inLocation: data[i][11] || 'N/A',
          outLocation: data[i][12] || 'N/A',
          inGeofenceStatus: data[i][13] || 'N/A',
          outGeofenceStatus: data[i][14] || 'N/A',
          dayStatus: data[i][15] || 'N/A',
          overtimePermit: permitLabel(morningIdx >= 0 ? data[i][morningIdx] : '', eveningIdx >= 0 ? data[i][eveningIdx] : ''),
          leaveApproved: (leaveIdx >= 0 && data[i][leaveIdx]) || 'N/A',
          totalHours: gr.totalHours,
          overtimeHours: otHoursIdx >= 0 ? data[i][otHoursIdx] : ''
        });
      }
    }
    Logger.log("Final records found for " + inputId + ": " + records.length);
    return records;
  } catch (e) {
    Logger.log("Critical Error in getPersonalRecords: " + e.message);
    return [];
  }
}
function getPendingLeaveRequests() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog");
    const data = sheet.getDataRange().getValues();
    const pendingRequests = [];
    const timezone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();

    const headers = data[0].map(h => h.trim());
    const empIdIndex = headers.indexOf("Employee ID");
    const empNameIndex = headers.indexOf("Employee_Name");
    const fromDateIndex = headers.indexOf("FromDate");
    const toDateIndex = headers.indexOf("ToDate");
    const leaveTypeIndex = headers.indexOf("LeaveType");
    const leaveTimeIndex = headers.indexOf("LeaveTime");
    const leaveReasonIndex = headers.indexOf("LeaveReason");
    const leaveStatusIndex = headers.indexOf("LeaveApproved");

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const status = row[leaveStatusIndex];
      const fromDateRaw = row[fromDateIndex];

      // A leave request is identified by having a "Pending" status and a valid FromDate
      if (status === "Pending" && fromDateRaw) {
        
        // --- FIX: Format Dates and Times here on the server ---
        let formattedFromDate = fromDateRaw;
        if (fromDateRaw instanceof Date) {
          formattedFromDate = Utilities.formatDate(fromDateRaw, timezone, "MM/dd/yyyy");
        }

        let formattedToDate = row[toDateIndex];
        if (formattedToDate instanceof Date) {
          formattedToDate = Utilities.formatDate(formattedToDate, timezone, "MM/dd/yyyy");
        }

        let formattedLeaveTime = row[leaveTimeIndex];
        if (formattedLeaveTime instanceof Date) {
          // Format as 12-hour time with AM/PM (e.g., 04:00 PM)
          formattedLeaveTime = Utilities.formatDate(formattedLeaveTime, timezone, "hh:mm a");
        } else if (!formattedLeaveTime) {
          formattedLeaveTime = "N/A";
        }
        // -------------------------------------------------------

        pendingRequests.push({
          rowNum: i + 1,
          employeeId: row[empIdIndex],
          employeeName: row[empNameIndex],
          fromDate: formattedFromDate,
          toDate: formattedToDate,
          leaveType: row[leaveTypeIndex],
          leaveTime: formattedLeaveTime, // Now a clean string
          reason: row[leaveReasonIndex]
        });
      }
    }
    
    Logger.log(JSON.stringify(pendingRequests)); // Log to verify
    return pendingRequests;
  } catch (e) {
    Logger.log(`getPendingLeaveRequests error: ${e.message}`);
    return [];
  }
}

function getAllEmployeeRecords(filters) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog");
    const data = sheet.getDataRange().getValues();
    const timezone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    
    const startDate = filters.startDate ? new Date(filters.startDate) : null;
    const endDate = filters.endDate ? new Date(filters.endDate) : null;
    const employeeFilter = String(filters.employeeId || '').trim();
    
    const morningIdx = otCol(data[0], "MorningOverTimePermit");
    const eveningIdx = otCol(data[0], "EveningOverTimePermit");
    const otHoursIdx = otCol(data[0], "OvertimeHours");
    const leaveIdx = otCol(data[0], "LeaveApproved");
    const totalHoursIdx = otCol(data[0], "Total_hours");

    const records = [];
    data.slice(1).forEach((row, index) => {
      const rawDate = row[0];
      const parsedDate = parseSingleDate(rawDate);
      if (!parsedDate) {
        return;
      }
      
      if (startDate && parsedDate < startDate) return;
      if (endDate && parsedDate > endDate) return;
      
      if (employeeFilter && !String(row[1]).includes(employeeFilter) && !String(row[2]).toLowerCase().includes(employeeFilter.toLowerCase())) return;
      
      const leaveStatus = leaveIdx >= 0 ? row[leaveIdx] : '';
      if (leaveStatus && leaveStatus !== "N/A" && leaveStatus !== "" && String(leaveStatus).toLowerCase().includes("approved")) {
        return;
      }
      
      let action = "N/A";
      if (row[4]) {
        action = "Out";
      } else if (row[3]) {
        action = "In";
      }
      
      let inTime = row[3] || 'N/A';
      let outTime = row[4] || 'N/A';
      if (inTime && inTime instanceof Date) {
        inTime = Utilities.formatDate(inTime, timezone, "HH:mm");
      } else if (inTime && typeof inTime === 'string' && inTime.includes('T')) {
        inTime = Utilities.formatDate(new Date(inTime), timezone, "HH:mm");
      }
      if (outTime && outTime instanceof Date) {
        outTime = Utilities.formatDate(outTime, timezone, "HH:mm:ss");
      } else if (outTime && typeof outTime === 'string' && outTime.includes('T')) {
        outTime = Utilities.formatDate(new Date(outTime), timezone, "HH:mm");
      }
      
      // Fast manual timestamp (Utilities.formatDate per row was very slow)
      const tsTime = (action === "Out") ? outTime : (action === "In" ? inTime : 'N/A');
      let formattedTimestamp = (parsedDate.getUTCMonth() + 1) + "/" + parsedDate.getUTCDate() + "/" + parsedDate.getUTCFullYear();
      if (tsTime !== 'N/A') {
        const tp = String(tsTime).split(':');
        const hh = parseInt(tp[0], 10) || 0;
        const h12 = hh % 12 === 0 ? 12 : hh % 12;
        const pad = function (n) { return (n < 10 ? '0' : '') + n; };
        formattedTimestamp += ", " + h12 + ":" + pad(parseInt(tp[1], 10) || 0) + ":" + pad(parseInt(tp[2], 10) || 0) + " " + (hh >= 12 ? "PM" : "AM");
      }

      const record = {
        timestamp: formattedTimestamp,
        employeeId: row[1] || 'N/A',
        name: row[2] || 'N/A',
        inTime: inTime,
        outTime: outTime,
        inLatitude: row[5] || 'N/A',
        inLongitude: row[6] || 'N/A',
        outLatitude: row[7] || 'N/A',
        outLongitude: row[8] || 'N/A',
        inImageUrl: row[9] || 'N/A',
        outImageUrl: row[10] || 'N/A',
        inLocation: row[11] || 'N/A',
        outLocation: row[12] || 'N/A',
        inGeofenceStatus: row[13] || 'N/A',
        outGeofenceStatus: row[14] || 'N/A',
        dayStatus: row[15] || 'N/A',
        overtimePermit: permitLabel(morningIdx >= 0 ? row[morningIdx] : '', eveningIdx >= 0 ? row[eveningIdx] : ''),
        leaveApproved: (leaveIdx >= 0 && row[leaveIdx]) || 'N/A',
        totalHours: (totalHoursIdx >= 0 && row[totalHoursIdx]) || 'N/A',
        overtimeHours: (otHoursIdx >= 0 && row[otHoursIdx]) || 'N/A'
      };
      // Grace rule (10:01-10:30 counts as 10:00)
      const gr = applyInGrace(record.inTime, record.outTime, record.totalHours);
      record.inTime = gr.inTime;
      record.totalHours = gr.totalHours;
      // google.script.run returns NULL for the whole call if any value is a Date object
      // (e.g. Total_hours formatted as a duration), so convert every Date to text.
      Object.keys(record).forEach(function (k) {
        const v = record[k];
        if (v instanceof Date) {
          record[k] = v.getFullYear() < 1950
            ? Utilities.formatDate(v, timezone, "HH:mm:ss")
            : Utilities.formatDate(v, timezone, "M/d/yyyy");
        }
      });
      records.push(record);
    });
    
    return records.reverse();
  } catch (e) {
    Logger.log(`getAllEmployeeRecords error: ${e.message}`);
    throw new Error("getAllEmployeeRecords failed: " + e.message); // shown in the UI instead of a silent empty list
  }
}
function handleMergedRange(sheet, cell, dateValue) {
  try {
    const range = sheet.getRange(cell);
    if (range.isPartOfMerge()) {
      range.getMergedRanges()[0].breakApart();
      Logger.log(`Broke merge for cell ${cell}`);
    }
    const month = String(dateValue.getUTCMonth() + 1).padStart(2, '0');
    const day = String(dateValue.getUTCDate()).padStart(2, '0');
    const year = dateValue.getUTCFullYear();
    const dateString = `${month}/${day}/${year}`;
    range.setValue(dateString);
    SpreadsheetApp.flush();
    const finalValue = range.getDisplayValue();
    Logger.log(`Successfully set ${cell} to STRING value: ${finalValue}`);
    return finalValue;
  } catch (e) {
    Logger.log(`Error in handleMergedRange for cell ${cell}: ${e.message}`);
    throw new Error(`Failed to update cell ${cell}. Please check for protections or formulas. Original error: ${e.message}`);
  }
}

function parseSingleDate(dateString) {
  if (!dateString) {
    return null;
  }
  try {
    const dateStr = String(dateString).trim();

    const parts = dateStr.split(/[\/\-]/);
    if (parts.length === 3) {
      let year, month, day;
      if (parts[0].length === 4) { // YYYY-MM-DD
        year = parseInt(parts[0], 10);
        month = parseInt(parts[1], 10);
        day = parseInt(parts[2], 10);
      } else { // MM/DD/YYYY
        month = parseInt(parts[0], 10);
        day = parseInt(parts[1], 10);
        year = parseInt(parts[2], 10);
      }
      if (!isNaN(year) && !isNaN(month) && !isNaN(day)) {
        const utcDate = new Date(Date.UTC(year, month - 1, day));
        if (!isNaN(utcDate.getTime())) {
          return utcDate;
        }
      }
    }

    const parsedDate = new Date(dateStr);
    if (!isNaN(parsedDate.getTime())) {
      const utcDate = new Date(Date.UTC(parsedDate.getFullYear(), parsedDate.getMonth(), parsedDate.getDate()));
      return utcDate;
    }
    return null;
  } catch (e) {
    return null;
  }
}

function getSalaryDetails(employeeId, startDate, endDate) {
  try {
    const employeeSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Employees");
    const employeeData = employeeSheet.getDataRange().getValues();
    let employeeName = "";
    for (let i = 1; i < employeeData.length; i++) {
      if (String(employeeData[i][0]).trim() == String(employeeId).trim()) {
        employeeName = employeeData[i][1];
        break;
      }
    }
    if (!employeeName) {
      Logger.log(`Error: Employee ID ${employeeId} not found in Employees sheet.`);
      return JSON.stringify({ message: `Employee ID ${employeeId} not found.` });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("salary_sheet");
    if (!sheet) {
      Logger.log("Error: Salary sheet 'salary_sheet' not found in the active spreadsheet.");
      return JSON.stringify({ message: "Salary sheet 'salary_sheet' not found." });
    }

    if (startDate) {
      const date = parseSingleDate(startDate);
      if (!date) {
        Logger.log(`Error: Invalid start date provided: ${startDate}`);
        return JSON.stringify({ message: `Invalid start date provided: ${startDate}` });
      }
      try {
        Logger.log(`Attempting to update D1 with start date: ${date.toISOString()}`);
        handleMergedRange(sheet, "D1", date);
      } catch (e) {
        Logger.log(`Error updating D1: ${e.message}`);
        return JSON.stringify({ message: e.message });
      }
    }
    if (endDate) {
      const date = parseSingleDate(endDate);
      if (!date) {
        Logger.log(`Error: Invalid end date provided: ${endDate}`);
        return JSON.stringify({ message: `Invalid end date provided: ${endDate}` });
      }
      try {
        Logger.log(`Attempting to update F1 with end date: ${date.toISOString()}`);
        handleMergedRange(sheet, "F1", date);
      } catch (e) {
        Logger.log(`Error updating F1: ${e.message}`);
        return JSON.stringify({ message: e.message });
      }
    }

    const rawStartDate = sheet.getRange("D1").getDisplayValue();
    const rawEndDate = sheet.getRange("F1").getDisplayValue();
    Logger.log(`Raw D1 value (start date): ${rawStartDate}`);
    Logger.log(`Raw F1 value (end date): ${rawEndDate}`);
    const startSheetDate = parseSingleDate(rawStartDate);
    const endSheetDate = parseSingleDate(rawEndDate);
    if (!startSheetDate) {
      Logger.log(`Error: Invalid start date in salary sheet cell D1: '${rawStartDate || 'empty'}'`);
      return JSON.stringify({
        message: `Invalid start date in salary sheet cell D1: '${rawStartDate || 'empty'}'. Please ensure a valid date.`
      });
    }
    if (!endSheetDate) {
      Logger.log(`Error: Invalid end date in salary sheet cell F1: '${rawEndDate || 'empty'}'`);
      return JSON.stringify({
        message: `Invalid end date in salary sheet cell F1: '${rawEndDate || 'empty'}'. Please ensure a valid date.`
      });
    }
    if (startSheetDate > endSheetDate) {
      Logger.log(`Error: Start date (${rawStartDate}) is after end date (${rawEndDate})`);
      return JSON.stringify({
        message: `Invalid date range: Start date (${rawStartDate}) is after end date (${rawEndDate}).`
      });
    }

    const lastColumn = sheet.getLastColumn();
    if (lastColumn < 1) {
      Logger.log("Error: No columns found in salary sheet.");
      return JSON.stringify({ message: "No columns found in salary sheet." });
    }
    const headers = sheet.getRange(2, 1, 1, lastColumn).getDisplayValues()[0];
    Logger.log(`Found headers in salary_sheet (row 2): ${JSON.stringify(headers)}`);

    const emptyHeaders = headers
      .map((header, index) => header.trim() === "" ? `Column ${index + 1}` : null)
      .filter(Boolean);
    if (emptyHeaders.length > 0) {
      Logger.log(`Warning: Empty headers found at: ${emptyHeaders.join(", ")}`);
    }

    const columnMap = {};
    const requiredColumns = [
      "Employee Name", "Total No. of Days", "No. of Sunday", "Present Days", "Absent Days",
      "Holidays", "Planned Working Hours", "Actual Working Hours",
      "Overtime", "OT Amount", "Monthly Salary", "Penalty", "Advance", "Payable"
    ];

    // Tolerant header match: ignores case, spaces, dots and underscores ("Advance " / "advance" / "Advance_Amount" etc.)
    const normHdr = x => String(x).toLowerCase().replace(/[\s._]+/g, "");
    headers.forEach((header, index) => {
      const n = normHdr(header);
      if (!n) return;
      requiredColumns.forEach(col => {
        if (!(col in columnMap) && normHdr(col) === n) columnMap[col] = index;
      });
    });
    // "Advance" is optional: if the sheet has no such column it is treated as ₹0
    const OPTIONAL_COLUMNS = ["Advance"];

    const missingColumns = requiredColumns.filter(col => !(col in columnMap) && OPTIONAL_COLUMNS.indexOf(col) === -1);
    if (missingColumns.length > 0) {
      const suggestions = missingColumns.map(col => {
        const closeMatches = headers
          .map((h, i) => ({ header: h.trim(), index: i }))
          .filter(h => h.header && h.header.toLowerCase().includes(col.toLowerCase().replace(/\./g, "").split(" ").join("")))
          .map(h => `${h.header} (column ${h.index + 1})`);
        return `${col}: ${closeMatches.length > 0 ? `Possible matches: ${closeMatches.join(", ")}` : "No close matches"}`;
      });
      Logger.log(`Missing required columns: ${missingColumns.join(", ")}`);
      Logger.log(`Suggestions for missing columns:\n${suggestions.join("\n")}`);
      return JSON.stringify({
        message: `Missing required columns in salary sheet: ${missingColumns.join(", ")}. Suggestions:\n${suggestions.join("\n")}`
      });
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 3) {
      Logger.log("Error: No data rows found in salary sheet (expecting data from row 3).");
      return JSON.stringify({ message: "No salary records found in salary sheet." });
    }
    const data = sheet.getRange(3, 1, lastRow - 2, lastColumn).getDisplayValues();

    for (let i = 0; i < data.length; i++) {
      if (!data[i][columnMap["Employee Name"]]) continue;
      if (String(data[i][columnMap["Employee Name"]]).trim().toLowerCase() === String(employeeName).trim().toLowerCase()) {
        const result = {
          status: "success",
          employeeName: data[i][columnMap["Employee Name"]] || "N/A",
          totalNoOfDays: data[i][columnMap["Total No. of Days"]] || 0,
          noOfSunday: data[i][columnMap["No. of Sunday"]] || 0,
          presentDays: data[i][columnMap["Present Days"]] || 0,
          absentDays: data[i][columnMap["Absent Days"]] || 0,
          holidays: data[i][columnMap["Holidays"]] || 0,
          plannedWorkingHours: data[i][columnMap["Planned Working Hours"]] || "0:00:00",
          actualWorkingHours: data[i][columnMap["Actual Working Hours"]] || "0:00:00",
          overtime: data[i][columnMap["Overtime"]] || "0:00:00",
          otAmount: data[i][columnMap["OT Amount"]] || "₹0",
          monthlySalary: data[i][columnMap["Monthly Salary"]] || "₹0",
          penalty: data[i][columnMap["Penalty"]] || "₹0",
          advance: data[i][columnMap["Advance"]] || "₹0",
          payable: data[i][columnMap["Payable"]] || "₹0",
          startDate: rawStartDate,
          endDate: rawEndDate
        };
        Logger.log(`Found salary record for ${employeeName} for date range: ${rawStartDate} to ${rawEndDate}`);
        return JSON.stringify(result);
      }
    }

    Logger.log(`No salary record found for: ${employeeName}`);
    return JSON.stringify({ message: `No salary record found for: ${employeeName}.` });
  } catch (e) {
    Logger.log(`getSalaryDetails error: ${e.message}`);
    return JSON.stringify({ message: `Server error: ${e.message}` });
  }
}

function getAllSalaryDetails(startDate, endDate) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("salary_sheet");
    if (!sheet) {
      Logger.log("Error: Salary sheet 'salary_sheet' not found in the active spreadsheet.");
      return JSON.stringify({ message: "Salary sheet 'salary_sheet' not found." });
    }

    if (startDate) {
      const date = parseSingleDate(startDate);
      if (!date) {
        Logger.log(`Error: Invalid start date provided: ${startDate}`);
        return JSON.stringify({ message: `Invalid start date provided: ${startDate}` });
      }
      try {
        Logger.log(`Attempting to update D1 with start date: ${date.toISOString()}`);
        handleMergedRange(sheet, "D1", date);
      } catch (e) {
        Logger.log(`Error updating D1: ${e.message}`);
        return JSON.stringify({ message: e.message });
      }
    }
    if (endDate) {
      const date = parseSingleDate(endDate);
      if (!date) {
        Logger.log(`Error: Invalid end date provided: ${endDate}`);
        return JSON.stringify({ message: `Invalid end date provided: ${endDate}` });
      }
      try {
        Logger.log(`Attempting to update F1 with end date: ${date.toISOString()}`);
        handleMergedRange(sheet, "F1", date);
      } catch (e) {
        Logger.log(`Error updating F1: ${e.message}`);
        return JSON.stringify({ message: e.message });
      }
    }

    const rawStartDate = sheet.getRange("D1").getDisplayValue();
    const rawEndDate = sheet.getRange("F1").getDisplayValue();
    Logger.log(`Raw D1 value (start date): ${rawStartDate}`);
    Logger.log(`Raw F1 value (end date): ${rawEndDate}`);
    const startSheetDate = parseSingleDate(rawStartDate);
    const endSheetDate = parseSingleDate(rawEndDate);
    if (!startSheetDate) {
      Logger.log(`Error: Invalid start date in salary sheet cell D1: '${rawStartDate || 'empty'}'`);
      return JSON.stringify({
        message: `Invalid start date in salary sheet cell D1: '${rawStartDate || 'empty'}'. Please ensure a valid date.`
      });
    }
    if (!endSheetDate) {
      Logger.log(`Error: Invalid end date in salary sheet cell F1: '${rawEndDate || 'empty'}'`);
      return JSON.stringify({
        message: `Invalid end date in salary sheet cell F1: '${rawEndDate || 'empty'}'. Please ensure a valid date.`
      });
    }
    if (startSheetDate > endSheetDate) {
      Logger.log(`Error: Start date (${rawStartDate}) is after end date (${rawEndDate})`);
      return JSON.stringify({
        message: `Invalid date range: Start date (${rawStartDate}) is after end date (${rawEndDate}).`
      });
    }

    const lastColumn = sheet.getLastColumn();
    if (lastColumn < 1) {
      Logger.log("Error: No columns found in salary sheet.");
      return JSON.stringify({ message: "No columns found in salary sheet." });
    }
    const headers = sheet.getRange(2, 1, 1, lastColumn).getDisplayValues()[0];
    Logger.log(`Found headers in salary_sheet (row 2): ${JSON.stringify(headers)}`);

    const emptyHeaders = headers
      .map((header, index) => header.trim() === "" ? `Column ${index + 1}` : null)
      .filter(Boolean);
    if (emptyHeaders.length > 0) {
      Logger.log(`Warning: Empty headers found at: ${emptyHeaders.join(", ")}`);
    }

    const columnMap = {};
    const requiredColumns = [
      "Employee Name", "Total No. of Days", "No. of Sunday", "Present Days", "Absent Days",
      "Holidays", "Planned Working Hours", "Actual Working Hours",
      "Overtime", "OT Amount", "Monthly Salary", "Penalty", "Advance", "Payable"
    ];

    // Tolerant header match: ignores case, spaces, dots and underscores ("Advance " / "advance" / "Advance_Amount" etc.)
    const normHdr = x => String(x).toLowerCase().replace(/[\s._]+/g, "");
    headers.forEach((header, index) => {
      const n = normHdr(header);
      if (!n) return;
      requiredColumns.forEach(col => {
        if (!(col in columnMap) && normHdr(col) === n) columnMap[col] = index;
      });
    });
    // "Advance" is optional: if the sheet has no such column it is treated as ₹0
    const OPTIONAL_COLUMNS = ["Advance"];

    const missingColumns = requiredColumns.filter(col => !(col in columnMap) && OPTIONAL_COLUMNS.indexOf(col) === -1);
    if (missingColumns.length > 0) {
      const suggestions = missingColumns.map(col => {
        const closeMatches = headers
          .map((h, i) => ({ header: h.trim(), index: i }))
          .filter(h => h.header && h.header.toLowerCase().includes(col.toLowerCase().replace(/\./g, "").split(" ").join("")))
          .map(h => `${h.header} (column ${h.index + 1})`);
        return `${col}: ${closeMatches.length > 0 ? `Possible matches: ${closeMatches.join(", ")}` : "No close matches"}`;
      });
      Logger.log(`Missing required columns: ${missingColumns.join(", ")}`);
      Logger.log(`Suggestions for missing columns:\n${suggestions.join("\n")}`);
      return JSON.stringify({
        message: `Missing required columns in salary sheet: ${missingColumns.join(", ")}. Suggestions:\n${suggestions.join("\n")}`
      });
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 3) {
      Logger.log("Error: No data rows found in salary sheet (expecting data from row 3).");
      return JSON.stringify({ message: "No salary records found in salary sheet." });
    }
    const data = sheet.getRange(3, 1, lastRow - 2, lastColumn).getDisplayValues();
    const records = [];

    for (let i = 0; i < data.length; i++) {
      if (!data[i][columnMap["Employee Name"]]) continue;
      const record = {
        employeeName: data[i][columnMap["Employee Name"]] || "N/A",
        totalNoOfDays: data[i][columnMap["Total No. of Days"]] || 0,
        noOfSunday: data[i][columnMap["No. of Sunday"]] || 0,
        presentDays: data[i][columnMap["Present Days"]] || 0,
        absentDays: data[i][columnMap["Absent Days"]] || 0,
        holidays: data[i][columnMap["Holidays"]] || 0,
        plannedWorkingHours: data[i][columnMap["Planned Working Hours"]] || "0:00:00",
        actualWorkingHours: data[i][columnMap["Actual Working Hours"]] || "0:00:00",
        overtime: data[i][columnMap["Overtime"]] || "0:00:00",
        otAmount: data[i][columnMap["OT Amount"]] || "₹0",
        monthlySalary: data[i][columnMap["Monthly Salary"]] || "₹0",
        penalty: data[i][columnMap["Penalty"]] || "₹0",
        advance: data[i][columnMap["Advance"]] || "₹0",
        payable: data[i][columnMap["Payable"]] || "₹0",
        startDate: rawStartDate,
        endDate: rawEndDate
      };
      records.push(record);
    }

    Logger.log(`Fetched ${records.length} salary records for date range: ${rawStartDate} to ${rawEndDate}`);
    return JSON.stringify({ status: "success", records });
  } catch (e) {
    Logger.log(`getAllSalaryDetails error: ${e.message}`);
    return JSON.stringify({ message: `Server error: ${e.message}` });
  }
}
function updateDayStatusAndTotalHours(employeeId, date) {
  try {
    const logSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog");
    const data = logSheet.getDataRange().getValues();
    const headers = data[0];
    const todayStr = date.toDateString();
    
    let totalMilliseconds = 0;
    const dailySessions = []; // To store data about each session today

    // Step 1: Find all of the employee's sessions for the given day
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const recordDate = new Date(row[0]);
      if (String(row[1]).trim() === String(employeeId).trim() && recordDate.toDateString() === todayStr) {
        dailySessions.push({
          rowNum: i + 1,
          inTimeStr: row[3],
          outTimeStr: row[4],
          date: recordDate
        });
      }
    }
    
    // Step 2: If sessions exist, calculate the total working time
    if (dailySessions.length > 0) {
      dailySessions.forEach((session) => {
        // Only calculate time for completed sessions
        if (session.inTimeStr && session.outTimeStr) {
          let inTime, outTime;
          const sessionDate = new Date(session.date.getTime());

          // Safely parse In Time
          if (session.inTimeStr instanceof Date) {
            inTime = new Date(sessionDate.getTime());
            inTime.setHours(session.inTimeStr.getHours(), session.inTimeStr.getMinutes(), session.inTimeStr.getSeconds());
          } else {
            const inTimeParts = String(session.inTimeStr).split(':');
            inTime = new Date(sessionDate.getTime());
            inTime.setHours(parseInt(inTimeParts[0],10)||0, parseInt(inTimeParts[1],10)||0, 0);
          }

          // Safely parse Out Time
          if (session.outTimeStr instanceof Date) {
            outTime = new Date(sessionDate.getTime());
            outTime.setHours(session.outTimeStr.getHours(), session.outTimeStr.getMinutes(), session.outTimeStr.getSeconds());
          } else {
            const outTimeParts = String(session.outTimeStr).split(':');
            outTime = new Date(sessionDate.getTime());
            outTime.setHours(parseInt(outTimeParts[0],10)||0, parseInt(outTimeParts[1],10)||0, 0);
          }
          
          if (outTime > inTime) {
            totalMilliseconds += (outTime.getTime() - inTime.getTime());
          }
        }
      });

      // Step 3: Determine final status and hours
      const totalHours = totalMilliseconds / (1000 * 60 * 60);
      const roundedHours = Math.round(totalHours * 100) / 100;
      
      const dayStatus = roundedHours >= 8 ? "Full Day" : roundedHours >= 4 ? "Half Day" : "Present";
      
      const dayStatusCol = headers.indexOf("DayStatus") + 1;
      const totalHoursCol = headers.indexOf("Total_hours") + 1;
      
      // Step 4: Clear status from all of today's previous rows to avoid confusion
      for (let i = 0; i < dailySessions.length - 1; i++) {
        const rowNum = dailySessions[i].rowNum;
        if (dayStatusCol > 0) logSheet.getRange(rowNum, dayStatusCol).setValue("");
        if (totalHoursCol > 0) logSheet.getRange(rowNum, totalHoursCol).setValue("");
      }
      
      // Step 5: Update the total hours and day status on the VERY LAST session row for the day
      const lastSessionRow = dailySessions[dailySessions.length - 1].rowNum;
      if (dayStatusCol > 0) logSheet.getRange(lastSessionRow, dayStatusCol).setValue(dayStatus);
      if (totalHoursCol > 0) logSheet.getRange(lastSessionRow, totalHoursCol).setValue(roundedHours.toFixed(2));
      
      Logger.log(`Updated daily total for ${employeeId}: ${roundedHours.toFixed(2)} hours, Status: ${dayStatus} on row ${lastSessionRow}`);
    }
  } catch (e) {
    Logger.log(`updateDayStatusAndTotalHours error for ${employeeId}: ${e.message}`);
  }
}
// Replace the entire old updateDayStatus function with this new one.
// Replace the entire old updateDayStatus function with this new one.
function updateDayStatus(employeeId, date) {
  try {
    const logSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog");
    const data = logSheet.getDataRange().getValues();
    const todayStr = date.toDateString();
    let targetRow = -1;
    let inTimeStr = null, outTimeStr = null, recordDate = null;

    // Loop through the sheet to find the correct record for the employee and date
    for (let i = data.length - 1; i >= 1; i--) {
      // CORRECTED: Read Date from Column A (index 0)
      const rawDate = data[i][0]; 
      const parsedDate = parseSingleDate(rawDate);
      if (!parsedDate) {
        continue;
      }
      
      // CORRECTED: Compare Employee ID from Column B (index 1)
      if (String(data[i][1]).trim() === String(employeeId).trim() && parsedDate.toDateString() === todayStr) {
        targetRow = i + 1;
        recordDate = parsedDate;
        // CORRECTED: Read In_Time from Column D (index 3)
        inTimeStr = data[i][3];  
        // CORRECTED: Read Out_Time from Column E (index 4)
        outTimeStr = data[i][4]; 
        break;
      }
    }

    if (targetRow !== -1 && inTimeStr && outTimeStr && recordDate) {
      Logger.log(`Processing hours for ${employeeId}: inTime=${inTimeStr}, outTime=${outTimeStr}`);
      let inTime, outTime;
      
      try {
        // --- Parse In and Out Times ---
        if (inTimeStr instanceof Date) {
          inTime = new Date(recordDate.getTime());
          inTime.setHours(inTimeStr.getHours(), inTimeStr.getMinutes(), inTimeStr.getSeconds());
        } else {
          const inTimeParts = String(inTimeStr).split(':');
          inTime = new Date(recordDate.getTime());
          inTime.setHours(parseInt(inTimeParts[0],10)||0, parseInt(inTimeParts[1],10)||0, 0);
        }

        if (outTimeStr instanceof Date) {
          outTime = new Date(recordDate.getTime());
          outTime.setHours(outTimeStr.getHours(), outTimeStr.getMinutes(), outTimeStr.getSeconds());
        } else {
          const outTimeParts = String(outTimeStr).split(':');
          outTime = new Date(recordDate.getTime());
          outTime.setHours(parseInt(outTimeParts[0],10)||0, parseInt(outTimeParts[1],10)||0, 0);
        }

        if (outTime < inTime) {
          outTime.setDate(outTime.getDate() + 1);
        }

        // --- Business Logic for Day Status ---
        const gracePeriodStart = new Date(recordDate.getTime());
        gracePeriodStart.setHours(10, 0, 0, 0); // 10:00:00 AM

        const gracePeriodEnd = new Date(recordDate.getTime());
        gracePeriodEnd.setHours(10, 30, 0, 0); // 10:30:00 AM

        const shiftEndTime = new Date(recordDate.getTime());
        const isSaturday = recordDate.getDay() === 6;
        shiftEndTime.setHours(isSaturday ? 16 : 18, isSaturday ? 30 : 0, 0, 0); // Sat 4:30 PM, else 6:00 PM
        const fullDayHours = isSaturday ? 6.5 : 8; // Saturday shift is 10:00-4:30

        // Rule: Treat login between 10:00 AM and 10:30 AM as 10:00 AM for calculation
        let effectiveInTime = new Date(inTime.getTime());
        if (inTime > gracePeriodStart && inTime <= gracePeriodEnd) {
          effectiveInTime = gracePeriodStart; 
        }

        // Calculate total hours based on the effective start time
        const timeDiffMs = outTime.getTime() - effectiveInTime.getTime();
        const hours = timeDiffMs / (1000 * 60 * 60);
        const roundedHours = Math.round(hours * 100) / 100;

        let dayStatus;
        // Specific rule for grace period: If they punch in during grace and leave after 6 PM, it's a Full Day.
        if (inTime >= gracePeriodStart && inTime <= gracePeriodEnd && outTime >= shiftEndTime) {
            dayStatus = "Full Day";
        }
        // Late entry rule: Punching in after 10:30 AM is always a Half Day.
        else if (inTime > gracePeriodEnd) {
            dayStatus = "Half Day";
        } 
        // Standard rule for all other cases
        else {
            dayStatus = roundedHours >= fullDayHours ? "Full Day" : roundedHours >= 4 ? "Half Day" : "Present";
        }
        
        // --- Update Sheet ---
        const headers = logSheet.getRange(1, 1, 1, logSheet.getLastColumn()).getValues()[0];
        const dayStatusCol = headers.indexOf("DayStatus") + 1;
        const totalHoursCol = headers.indexOf("Total_hours") + 1;

        if (dayStatusCol > 0) logSheet.getRange(targetRow, dayStatusCol).setValue(dayStatus);
        if (totalHoursCol > 0) logSheet.getRange(targetRow, totalHoursCol).setValue(roundedHours.toFixed(2));
        
        Logger.log(`Successfully updated ${employeeId}: ${roundedHours.toFixed(2)} hours, Status: ${dayStatus}`);
        
      } catch (timeError) {
        Logger.log(`Time calculation error for ${employeeId}: ${timeError.message}`);
      }
    } else if (targetRow !== -1) {
        // Mark as incomplete if either In or Out time is missing
        const headers = logSheet.getRange(1, 1, 1, logSheet.getLastColumn()).getValues()[0];
        const dayStatusCol = headers.indexOf("DayStatus") + 1;
        if (dayStatusCol > 0) logSheet.getRange(targetRow, dayStatusCol).setValue("Incomplete");
    }
  } catch (e) {
    Logger.log(`updateDayStatus error: ${e.message}`);
  }
}

/**
 * Leave and Overtime Management
 *
 * OT is now AUTO-CALCULATED from the day's actual punch in/out times:
 *   Early OT  = time before 10:00 AM
 *   Late OT   = time after 6:30 PM
 *   6:00-6:30 PM window is ignored.
 * OvertimeHours is only credited when the request is Approved.
 * The employee no longer types From/To times — they simply apply for OT on a date.
 */
function submitLeaveOvertime(data) {
  try {
    const { employeeId, type, otDate } = data;
    const morningApproved = !!data.morningApproved;
    const eveningApproved = !!data.eveningApproved;
    const logSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog");
    const dataRows = logSheet.getDataRange().getValues();
    
    if (type === "Overtime" && otDate) {
      const morningIdx = otCol(dataRows[0], "MorningOverTimePermit");
      const eveningIdx = otCol(dataRows[0], "EveningOverTimePermit");
      const otHoursIdx = otCol(dataRows[0], "OvertimeHours");
      if (morningIdx < 0 || eveningIdx < 0 || otHoursIdx < 0) {
        return JSON.stringify({ status: "error", message: "AttendanceLog needs 'Morning OverTime permit', 'Evening OverTime permit' and 'OvertimeHours' column headers." });
      }
      let targetRow = -1;
      let inTimeStr = null, outTimeStr = null, existingMorning = '', existingEvening = '';

      // Find the employee's record for the specified date
      for (let i = 1; i < dataRows.length; i++) {
        if (String(dataRows[i][1]).trim().toUpperCase() === String(employeeId).trim().toUpperCase() && isSameDay(dataRows[i][0], otDate)) {
          targetRow  = i + 1;
          inTimeStr  = dataRows[i][3]; // D: In_Time
          outTimeStr = dataRows[i][4]; // E: Out_Time
          existingMorning = dataRows[i][morningIdx];
          existingEvening = dataRows[i][eveningIdx];
          break;
        }
      }

      if (targetRow === -1) {
        return JSON.stringify({ status: "error", message: "Cannot submit overtime for a day with no attendance record." });
      }

      // Determine the approval status
      // Morning and Evening OT are approved independently.
      const ot = calculateOTHours(inTimeStr, outTimeStr, dataRows[targetRow - 1][0]);
      const prev = { morning: permitStatus(existingMorning), evening: permitStatus(existingEvening) };

      const decide = function (mins, adminTick, prevStatus) {
        if (mins <= 0) return 'N/A';                          // no OT in this window
        if (data.byAdmin) return adminTick ? 'Approved' : 'Pending';
        return prevStatus === 'Approved' ? 'Approved' : 'Pending'; // employee can't downgrade
      };
      const morningStatus = decide(ot.earlyMins, morningApproved, prev.morning);
      const eveningStatus = decide(ot.lateMins,  eveningApproved, prev.evening);

      // Only approved parts are credited (and therefore paid).
      const creditedMins = (morningStatus === 'Approved' ? ot.earlyMins : 0) +
                           (eveningStatus === 'Approved' ? ot.lateMins : 0);
      const overtimeHours = formatMins(creditedMins);

      // Update the sheet
      logSheet.getRange(targetRow, morningIdx + 1).setValue(morningStatus);   // Morning OverTime permit
      logSheet.getRange(targetRow, eveningIdx + 1).setValue(eveningStatus);   // Evening OverTime permit
      logSheet.getRange(targetRow, otHoursIdx + 1).setValue(overtimeHours);  // OvertimeHours: sum of approved parts

      const msg = `Overtime for ${otDate}: Morning ${morningStatus} (${ot.earlyMins} min), ` +
                  `Evening ${eveningStatus} (${ot.lateMins} min). OT credited = ${overtimeHours}.`;
      logActivity_(data.actorId || (data.byAdmin ? '' : employeeId), "Overtime", data.byAdmin ? "Overtime reviewed" : "Overtime requested", msg, { target: employeeId });
      return JSON.stringify({ status: "success", message: msg });
    }
    
    // ... (Your leave logic remains here) ...
    
    return JSON.stringify({ status: "error", message: "Missing or invalid data" });
  } catch (e) {
    Logger.log(`submitLeaveOvertime error: ${e.message}`);
    return JSON.stringify({ status: "error", message: `Server error: ${e.message}` });
  }
}



/**
 * Get Employee List for Dropdown
 */
function getEmployeeList() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Employees");
    const data = sheet.getDataRange().getValues();
    const employees = [];
    for (let i = 1; i < data.length; i++) {
      employees.push({ employeeId: data[i][0], name: data[i][1] });
    }
    return employees;
  } catch (e) {
    Logger.log(`getEmployeeList error: ${e.message}`);
    return [];
  }
}

// --- NEW FUNCTIONS FOR LEAVE APPLICATION ---

/**
 * Submits a leave application and sends an email to the admin.
 */
/**
 * Submits a SINGLE ROW for a leave application, regardless of duration.
 */
// in your code.gs file

/**
 * Submits a SINGLE ROW for a leave application, regardless of duration.
 */
function submitLeaveApplication(data) {
  try {
    const { employeeId, employeeName, startDate, endDate, leaveType, leaveTime, reason } = data;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = ss.getSheetByName("AttendanceLog");
    const spreadsheetTimezone = ss.getSpreadsheetTimeZone();

    // Get all headers from the sheet to find the correct column index dynamically
    const headers = logSheet.getRange(1, 1, 1, logSheet.getLastColumn()).getValues()[0];
    
    // Find the exact column number for each field. This prevents errors if columns are moved.
    const dateIndex = headers.indexOf("Date");
    const empIdIndex = headers.indexOf("Employee ID");
    const empNameIndex = headers.indexOf("Employee_Name");
    const fromDateIndex = headers.indexOf("FromDate");
    const toDateIndex = headers.indexOf("ToDate");
    const leaveTypeIndex = headers.indexOf("LeaveType");
    const leaveTimeIndex = headers.indexOf("LeaveTime");
    const leaveReasonIndex = headers.indexOf("LeaveReason"); // This is the crucial line
    const leaveStatusIndex = headers.indexOf("LeaveApproved");

    // Check if the LeaveReason column was found
    if (leaveReasonIndex === -1) {
      throw new Error("The 'LeaveReason' column was not found in your AttendanceLog sheet. Please check for spelling or extra spaces.");
    }

    // Create a new row array with the correct number of columns
    const newLeaveRow = Array(headers.length).fill("");

    const formattedStartDate = Utilities.formatDate(new Date(startDate), spreadsheetTimezone, "MM/dd/yyyy");
    const formattedEndDate = Utilities.formatDate(new Date(endDate), spreadsheetTimezone, "MM/dd/yyyy");

    // Populate the single row using the indexes we found
    newLeaveRow[dateIndex] = formattedStartDate;
    newLeaveRow[empIdIndex] = employeeId;
    newLeaveRow[empNameIndex] = employeeName;
    newLeaveRow[fromDateIndex] = formattedStartDate;
    newLeaveRow[toDateIndex] = formattedEndDate;
    newLeaveRow[leaveTypeIndex] = leaveType;
    newLeaveRow[leaveTimeIndex] = leaveTime;
    newLeaveRow[leaveReasonIndex] = reason; // <-- Places the reason in the correct column
    newLeaveRow[leaveStatusIndex] = "Pending";

    logSheet.appendRow(newLeaveRow);
    
    sendLeaveRequestEmail(data);
    
    logActivity_(employeeId, "Leave", "Leave applied", formattedStartDate + " to " + formattedEndDate + " | " + leaveType + (leaveTime && leaveTime !== 'N/A' ? " at " + leaveTime : "") + " | Reason: " + reason);
    return JSON.stringify({ status: "success", message: "Leave application submitted successfully." });
  } catch (e) {
    Logger.log(`submitLeaveApplication error: ${e.message}`);
    // Return a more user-friendly error message to the front-end
    return JSON.stringify({ status: "error", message: `Server error: ${e.message}` });
  }
}

/**
 * Sends an email notification to the admin for a new leave request.
 */
function sendLeaveRequestEmail(data) {
  try {
    const empSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Employees");
    const empData = empSheet.getDataRange().getValues();
    let adminEmail = null;

    for (let i = 1; i < empData.length; i++) {
      if (empData[i][3] === "Admin" && empData[i][5]) {
        adminEmail = empData[i][5];
        break;
      }
    }

    if (!adminEmail) {
      Logger.log("Admin email not found. Cannot send notification.");
      return;
    }
    
    const subject = `New Leave Application from ${data.employeeName}`;
    const isSingleDay = (data.startDate === data.endDate);
    
    let body = `A new leave application has been submitted.\n\n` +
               `Employee: ${data.employeeName} (ID: ${data.employeeId})\n`;
               
    if (isSingleDay) {
      body += `Date: ${new Date(data.startDate).toLocaleDateString()}\n` +
              `Type: ${data.leaveType}\n`;
      if (data.leaveType === "Early Leave") {
        body += `Requested Departure Time: ${data.leaveTime}\n`;
      }
    } else {
      body += `From Date: ${new Date(data.startDate).toLocaleDateString()}\n` +
              `To Date: ${new Date(data.endDate).toLocaleDateString()}\n` +
              `Type: Full Day\n`;
    }

    body += `Reason: ${data.reason}\n\n` +
            `Please visit the attendance portal to approve or reject this request.`;
            
    MailApp.sendEmail(adminEmail, subject, body);
    Logger.log(`Leave application email sent to ${adminEmail}.`);

  } catch (e) {
    Logger.log(`sendLeaveRequestEmail error: ${e.message}`);
  }
}

/**
 * Gets and groups all leave requests with a "Pending" status.
 */
function getGroupedPendingLeaveRequests() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog");
    const data = sheet.getDataRange().getValues();
    const groupedRequests = {};

    const headers = data[0].map(h => h.trim());
    const employeeIdIndex = headers.indexOf("Employee ID");
    const employeeNameIndex = headers.indexOf("Employee_Name");
    const leaveStatusIndex = headers.indexOf("LeaveApproved");
    const leaveTypeIndex = headers.indexOf("LeaveType");
    const leaveTimeIndex = headers.indexOf("LeaveTime");
    const leaveReasonIndex = headers.indexOf("LeaveReason");
    const fromDateIndex = headers.indexOf("FromDate");
    const toDateIndex = headers.indexOf("ToDate");

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (row[leaveStatusIndex] === "Pending") {
        const fromDate = new Date(row[fromDateIndex]).toDateString();
        const toDate = new Date(row[toDateIndex]).toDateString();
        const reason = row[leaveReasonIndex];
        const employeeId = row[employeeIdIndex];

        // Create a unique key for the entire leave application
        const key = `${employeeId}-${fromDate}-${toDate}-${reason}`;

        if (!groupedRequests[key]) {
          groupedRequests[key] = {
            employeeId: employeeId,
            employeeName: row[employeeNameIndex],
            fromDate: fromDate,
            toDate: toDate,
            leaveType: row[leaveTypeIndex],
            leaveTime: row[leaveTimeIndex],
            reason: reason,
            rowNums: [] // Store row numbers to update later
          };
        }
        groupedRequests[key].rowNums.push(i + 1);
      }
    }
    // Convert the object of grouped requests back to an array
    return Object.values(groupedRequests);
  } catch (e) {
    Logger.log(`getGroupedPendingLeaveRequests error: ${e.message}`);
    return [];
  }
}
function updateLeaveStatus(rowNum, newStatus, actorId) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog");
    
    // Find the 'LeaveApproved' column index
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const leaveStatusCol = headers.indexOf("LeaveApproved") + 1;

    if (leaveStatusCol > 0) {
      sheet.getRange(rowNum, leaveStatusCol).setValue(newStatus);
      try {
        const rv = sheet.getRange(rowNum, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
        const g = function (n) { const k = otCol(headers, n); return k >= 0 ? rv[k] : ''; };
        logActivity_(actorId, "Leave", "Leave " + newStatus, rv[2] + " | " + g("FromDate") + " to " + g("ToDate") + " | " + g("LeaveType") + " | Reason: " + g("LeaveReason"), { target: rv[1] });
      } catch (x) {}
      return JSON.stringify({ status: "success", message: `Leave request updated to ${newStatus}.` });
    } else {
      throw new Error("'LeaveApproved' column not found.");
    }
  } catch (e) {
    Logger.log(`updateLeaveStatus error: ${e.message}`);
    return JSON.stringify({ status: "error", message: `Failed to update status: ${e.message}` });
  }
}
/**
 * Updates the status of a grouped leave request.
 */
function updateGroupedLeaveStatus(requestIdentifier, newStatus, actorId) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog");
    const data = sheet.getDataRange().getValues();

    const { employeeId, fromDate, toDate, reason } = requestIdentifier;

    const fromIdx = otCol(data[0], "FromDate");
    const toIdx = otCol(data[0], "ToDate");
    const reasonIdx = otCol(data[0], "LeaveReason");
    const statusIdx = otCol(data[0], "LeaveApproved");
    if (fromIdx < 0 || toIdx < 0 || reasonIdx < 0 || statusIdx < 0) {
      throw new Error("Leave columns (FromDate, ToDate, LeaveReason, LeaveApproved) not found.");
    }

    for(let i = 1; i < data.length; i++) {
      const row = data[i];
      const rowFromDate = new Date(row[fromIdx]).toDateString();
      const rowToDate = new Date(row[toIdx]).toDateString();

      // Check if the row belongs to the leave application to be updated
      if (
        row[1] == employeeId &&
        rowFromDate === fromDate &&
        rowToDate === toDate &&
        row[reasonIdx] === reason &&
        row[statusIdx] === "Pending"
      ) {
        sheet.getRange(i + 1, statusIdx + 1).setValue(newStatus); // Update LeaveApproved column
      }
    }
    logActivity_(actorId, "Leave", "Leave " + newStatus, fromDate + " to " + toDate + " | Reason: " + reason, { target: employeeId });
    return JSON.stringify({ status: "success", message: `Leave request updated to ${newStatus}.` });
  } catch (e) {
    Logger.log(`updateGroupedLeaveStatus error: ${e.message}`);
    return JSON.stringify({ status: "error", message: `Failed to update status: ${e.message}` });
  }
}

/**
 * Gets overtime details for a specific employee and date.
 *
 * Now returns the ACTUAL punch in/out times plus the AUTO-CALCULATED OT
 * (early before 10:00 + late after 18:30) so the admin can review before approving.
 * Uses getDisplayValues() so times come back as clean "HH:mm" strings.
 */
function getOvertimeDetails(employeeId, otDate) {
  Logger.log(`getOvertimeDetails called with: employeeId='${employeeId}', otDate='${otDate}'`);

  try {
    const logSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog");
    const range = logSheet.getDataRange();
    const data = range.getDisplayValues();
    const rawDates = range.getValues(); // real Date objects for column A
    const morningIdx = otCol(data[0], "MorningOverTimePermit");
    const eveningIdx = otCol(data[0], "EveningOverTimePermit");
    const otHoursIdx = otCol(data[0], "OvertimeHours");

    for (let i = 1; i < data.length; i++) {
      const row = data[i];

      if (String(row[1]).trim().toUpperCase() === String(employeeId).trim().toUpperCase() &&
          (isSameDay(rawDates[i][0], otDate) || isSameDay(row[0], otDate))) {

        const inTime  = row[3];  // D: In_Time
        const outTime = row[4];  // E: Out_Time

        // Auto-calculate OT from the actual punch times
        const ot = calculateOTHours(inTime, outTime, rawDates[i][0]);

        const permit = {
          morning: permitStatus(morningIdx >= 0 ? row[morningIdx] : ''),
          evening: permitStatus(eveningIdx >= 0 ? row[eveningIdx] : '')
        };
        const result = {
          status: 'success',
          morningStatus: permit.morning,  // Approved / Pending / N/A
          eveningStatus: permit.evening,
          morningOT: formatMins(ot.earlyMins),
          eveningOT: formatMins(ot.lateMins),
          inTime: inTime || '',           // actual punch-in
          outTime: outTime || '',         // actual punch-out
          earlyMins: ot.earlyMins,        // minutes before 10:00
          lateMins: ot.lateMins,          // minutes after 18:30
          calculatedOT: ot.formatted,     // total eligible OT "H:MM"
          storedOT: (otHoursIdx >= 0 && row[otHoursIdx]) || '0:00'  // OvertimeHours currently saved
        };

        Logger.log(`Match found on row ${i + 1}. Returning data: ${JSON.stringify(result)}`);
        return result;
      }
    }

    Logger.log(`No match found for employeeId='${employeeId}' on date='${otDate}'.`);
    return { status: "not_found" };

  } catch (e) {
    Logger.log(`Error in getOvertimeDetails: ${e.message}`);
    return { status: "error", message: e.message };
  }
}
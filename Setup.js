/**
 * ONE-TIME SHEET SETUP
 * Run  setupSheets()  from the Apps Script editor (or from the "Attendance Setup" menu in the sheet).
 * - Creates any sheet that is missing, with the right header row.
 * - For a sheet that already exists it NEVER clears or reorders anything; it only appends header
 *   names that are missing at the end (so the code can find them).
 * - Safe to run again.
 */

function sheetSpecs_() { return {
  "AttendanceLog": [
    "Date", "Employee ID", "Employee_Name", "In_Time", "Out_Time",
    "In_Latitude", "In_Longitude", "Out_Latitude", "Out_Longitude",
    "In_image_url", "Out_image_url", "In_Location", "Out_Location",
    "In_GeofenceStatus", "Out_GeofenceStatus",
    "DayStatus", "Total_hours", "LeaveApproved", "FromDate", "ToDate",
    "LeaveType", "LeaveTime", "LeaveReason",
    "Morning OverTime permit", "Evening OverTime permit", "OvertimeHours"
  ],
  // Column A id, B name, C password, D role (Admin / Employee), E free (e.g. department), F email (admin gets notifications)
  "Employees": ["Employee ID", "Name", "Password", "Role", "Department", "Email"],
  // One row per allowed punch location per employee
  "Employee_Locations": ["Employee ID", "Location Name", "Latitude", "Longitude"],
  "Regularisation": REG_HEADERS,
  "ActivityLog": ACT_HEADERS
}; }

function onOpen() {
  SpreadsheetApp.getUi().createMenu("Attendance Setup")
    .addItem("Create / repair sheets", "setupSheets")
    .addToUi();
}

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const report = [];
  const SHEET_SPECS = sheetSpecs_();

  Object.keys(SHEET_SPECS).forEach(function (name) {
    const headers = SHEET_SPECS[name];
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      report.push("Created '" + name + "'");
    } else {
      const have = sh.getLastColumn() > 0 ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
      const norm = function (x) { return String(x).toLowerCase().replace(/[\s_.]+/g, ''); };
      const haveN = have.map(norm);
      const missing = headers.filter(function (h) { return haveN.indexOf(norm(h)) < 0; });
      if (missing.length) {
        sh.getRange(1, have.length + 1, 1, missing.length).setValues([missing]);
        report.push("'" + name + "': added missing headers -> " + missing.join(", "));
      } else {
        report.push("'" + name + "': OK");
      }
    }
    styleHeader_(sh);
  });

  // Regularisation: keep dates/times as text and add dropdowns
  const reg = ss.getSheetByName(REG_SHEET);
  const nr = reg.getMaxRows() - 1;
  const colFmt = [REG_FMT.text, REG_FMT.dt, REG_FMT.text, REG_FMT.text, REG_FMT.date, REG_FMT.text, REG_FMT.time, REG_FMT.time, REG_FMT.text, REG_FMT.text, REG_FMT.text, REG_FMT.dt, REG_FMT.text];
  colFmt.forEach(function (f, i) { reg.getRange(2, i + 1, nr, 1).setNumberFormat(f); });
  const act = ss.getSheetByName(ACT_SHEET);
  act.getRange(2, 1, act.getMaxRows() - 1, 1).setNumberFormat("mm/dd/yyyy hh:mm:ss");
  act.setColumnWidth(1, 150);
  reg.getRange(2, 6, reg.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(REG_TYPES, true).setAllowInvalid(false).build());
  reg.getRange(2, 10, reg.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(["Pending", "Approved", "Rejected", "Cancelled"], true).setAllowInvalid(false).build());
  reg.setColumnWidths(1, REG_HEADERS.length, 120);
  reg.setColumnWidth(9, 280);

  // Salary sheet: the app writes the date range to D1 / F1 and reads headers from row 2.
  // The formulas under the headers are yours; only the labels are created here.
  let sal = ss.getSheetByName("salary_sheet");
  if (!sal) {
    sal = ss.insertSheet("salary_sheet");
    sal.getRange("C1").setValue("From");
    sal.getRange("E1").setValue("To");
    sal.getRange(2, 1, 1, 14).setValues([[
      "Employee Name", "Total No. of Days", "No. of Sunday", "Present Days", "Absent Days",
      "Holidays", "Planned Working Hours", "Actual Working Hours",
      "Overtime", "OT Amount", "Monthly Salary", "Penalty", "Advance", "Payable"
    ]]);
    sal.getRange(2, 1, 1, 14).setFontWeight("bold").setBackground("#1e3a8a").setFontColor("#ffffff");
    report.push("Created 'salary_sheet' (headers only - add your formulas below row 2)");
  } else {
    report.push("'salary_sheet': left untouched");
  }

  const msg = report.join("\n");
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert("Setup finished", msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) { /* run from editor */ }
  return msg;
}

function styleHeader_(sh) {
  const n = sh.getLastColumn();
  if (n < 1) return;
  sh.getRange(1, 1, 1, n).setFontWeight("bold").setBackground("#1e3a8a").setFontColor("#ffffff");
  sh.setFrozenRows(1);
}

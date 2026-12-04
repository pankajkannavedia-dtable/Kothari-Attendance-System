/**
 * ATTENDANCE REGULARISATION
 * An employee who forgot to punch (or punched at the wrong time) raises a request for:
 *   - "Full Day"             -> In and Out time
 *   - "Morning (Punch In)"   -> only the In time
 *   - "Evening (Punch Out)"  -> only the Out time
 * An admin approves/rejects it. On approval the AttendanceLog row is created/updated and the
 * day's total hours + status are recalculated. An admin can also record one directly
 * ("approve now") when the employee asks in person.
 *
 * Sheet: "Regularisation" (create it with setupSheets(), see Setup.js).
 */

const REG_SHEET = "Regularisation";
const REG_HEADERS = [
  "Request ID", "Requested On", "Employee ID", "Employee Name", "Date", "Type",
  "In Time", "Out Time", "Reason", "Status", "Action By", "Action On", "Admin Remark"
];
const REG_TYPES = ["Full Day", "Morning (Punch In)", "Evening (Punch Out)"];

/* ---- real date/time values (sheet serial numbers), so Sheets treats them as dates/times ---- */
const REG_FMT = {
  dt: "mm/dd/yyyy hh:mm:ss", date: "mm/dd/yyyy", time: "hh:mm:ss AM/PM", text: "@"
};
function serialFromParts_(y, mo, d, h, mi, s) { return Date.UTC(y, mo - 1, d, h || 0, mi || 0, s || 0) / 86400000 + 25569; }
/** "yyyy-MM-dd" -> serial ('' if invalid) */
function serialDate_(ymd) { const m = String(ymd || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? serialFromParts_(+m[1], +m[2], +m[3]) : ''; }
/** "HH:mm" -> fraction of a day ('' if blank) */
function serialTime_(hhmm) { const m = String(hhmm || '').match(/^(\d{1,2}):(\d{2})/); return m ? (+m[1] * 60 + +m[2]) / 1440 : ''; }
/** "yyyy-MM-dd HH:mm[:ss]" (in sheet time zone) -> serial ('' if invalid) */
function serialDateTime_(str) { const m = String(str || '').match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?/); return m ? serialFromParts_(+m[1], +m[2], +m[3], +m[4], +m[5], +(m[6] || 0)) : ''; }
function nowStr_(withSeconds) { return Utilities.formatDate(new Date(), SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), withSeconds ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd HH:mm'); }

/** Write one Regularisation row with proper formats (A..M). */
function regWriteRow_(sh, rowNum, v) {
  const f = [REG_FMT.text, REG_FMT.dt, REG_FMT.text, REG_FMT.text, REG_FMT.date, REG_FMT.text, REG_FMT.time, REG_FMT.time, REG_FMT.text, REG_FMT.text, REG_FMT.text, REG_FMT.dt, REG_FMT.text];
  const vals = [v[0], serialDateTime_(v[1]), v[2], v[3], serialDate_(v[4]), v[5], serialTime_(v[6]), serialTime_(v[7]), v[8], v[9], v[10], serialDateTime_(v[11]), v[12]];
  const rg = sh.getRange(rowNum, 1, 1, vals.length);
  rg.setNumberFormats([f]);
  rg.setValues([vals]);
}

/* ---- read back: the sheet shows MM/dd/yyyy and hh:mm:ss AM/PM; convert to the internal yyyy-MM-dd and HH:mm ---- */
function dispDate_(s) {
  s = String(s || '').trim();
  let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? m[0] : s;
}
function dispTime_(s) {
  const m = String(s || '').trim().match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*([AaPp][Mm])?/);
  if (!m) return '';
  let h = parseInt(m[1], 10);
  if (m[3]) { const pm = m[3].toLowerCase() === 'pm'; if (pm && h < 12) h += 12; if (!pm && h === 12) h = 0; }
  return (h < 10 ? '0' : '') + h + ':' + m[2];
}
/** Regularisation rows as strings with Date -> yyyy-MM-dd and times -> HH:mm */
function regReadAll_(sh) {
  const d = sh.getDataRange().getDisplayValues();
  for (let i = 1; i < d.length; i++) { d[i][4] = dispDate_(d[i][4]); d[i][6] = dispTime_(d[i][6]); d[i][7] = dispTime_(d[i][7]); }
  return d;
}

function regTz_() { return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(); }

function regSheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(REG_SHEET);
  if (!sh) throw new Error("Sheet 'Regularisation' not found. Run setupSheets() once from the script editor.");
  return sh;
}

function regLookupEmployee_(employeeId) {
  const data = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Employees").getDataRange().getValues();
  const id = String(employeeId).trim().toUpperCase();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toUpperCase() === id) {
      return { id: String(data[i][0]).trim(), name: data[i][1], role: data[i][3], email: data[i][5] || '' };
    }
  }
  return null;
}

function regIsAdmin_(employeeId) {
  const e = regLookupEmployee_(employeeId);
  return !!e && e.role === "Admin";
}

function regNormTime_(t) {
  const m = String(t || '').trim().match(/^(\d{1,2}):(\d{2})/);
  if (!m) return '';
  const h = parseInt(m[1], 10), mi = parseInt(m[2], 10);
  if (h > 23 || mi > 59) return '';
  return (h < 10 ? '0' : '') + h + ':' + m[2];
}

function regMin_(t) { const m = String(t).match(/^(\d{1,2}):(\d{2})/); return m ? parseInt(m[1], 10) * 60 + parseInt(m[2], 10) : null; }

/** Existing attendance rows (1-based sheet row numbers) of one employee on one day. */
function regLogRows_(logData, employeeId, ymd) {
  const out = [];
  for (let i = 1; i < logData.length; i++) {
    if (String(logData[i][1]).trim().toUpperCase() === String(employeeId).trim().toUpperCase() && isSameDay(logData[i][0], ymd)) out.push(i + 1);
  }
  return out;
}

function regTimeCell_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, regTz_(), 'HH:mm');
  return regNormTime_(v);
}

/** Returns an error message if the request contradicts what is already in AttendanceLog, else null. */
function regCheck_(employeeId, ymd, type, inT, outT) {
  const logData = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AttendanceLog").getDataRange().getValues();
  const rows = regLogRows_(logData, employeeId, ymd);
  if (type === REG_TYPES[0]) {
    if (regMin_(outT) <= regMin_(inT)) return "Out time must be after In time.";
  } else if (rows.length) {
    const first = logData[rows[0] - 1], last = logData[rows[rows.length - 1] - 1];
    if (type === REG_TYPES[1]) {
      const o = regTimeCell_(last[4]);
      if (o && regMin_(inT) >= regMin_(o)) return "In time must be before the existing Out time (" + o + ").";
    } else {
      const i = regTimeCell_(first[3]);
      if (i && regMin_(outT) <= regMin_(i)) return "Out time must be after the existing In time (" + i + ").";
    }
  }
  return null;
}

/** Write the approved times into AttendanceLog and recalculate that day's hours/status. */
function regApply_(req) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const log = ss.getSheetByName("AttendanceLog");
  const logData = log.getDataRange().getValues();
  const rows = regLogRows_(logData, req.employeeId, req.date);
  const ymdP = req.date.split('-').map(Number);
  const dateObj = new Date(ymdP[0], ymdP[1] - 1, ymdP[2], 12, 0, 0);
  const cols = Math.max(log.getLastColumn(), 22);
  const IN_T = 4, OUT_T = 5, IN_G = 14, OUT_G = 15;
  const hasIn = req.type !== REG_TYPES[2], hasOut = req.type !== REG_TYPES[1];

  if (!rows.length) {
    const row = Array(cols).fill("");
    row[0] = dateObj; row[1] = req.employeeId; row[2] = req.employeeName;
    if (hasIn) { row[IN_T - 1] = req.inTime; row[IN_G - 1] = "Regularised"; }
    if (hasOut) { row[OUT_T - 1] = req.outTime; row[OUT_G - 1] = "Regularised"; }
    log.appendRow(row);
    const r = log.getLastRow();
    const stamp = regMin_(hasIn ? req.inTime : req.outTime);
    log.getRange(r, 1).setNumberFormat("mm/dd/yyyy hh:mm:ss").setValue(serialFromParts_(ymdP[0], ymdP[1], ymdP[2], Math.floor(stamp / 60), stamp % 60, 0));
    log.getRange(r, IN_T, 1, 2).setNumberFormat("@").setValues([[row[IN_T - 1], row[OUT_T - 1]]]);
  } else {
    // Morning / Full Day -> first session of the day; Evening -> last session
    const target = (req.type === REG_TYPES[2]) ? rows[rows.length - 1] : rows[0];
    if (hasIn) { log.getRange(target, IN_T).setNumberFormat("@").setValue(req.inTime); log.getRange(target, IN_G).setValue("Regularised"); }
    if (hasOut) { log.getRange(target, OUT_T).setNumberFormat("@").setValue(req.outTime); log.getRange(target, OUT_G).setValue("Regularised"); }
  }
  updateDayStatusAndTotalHours(req.employeeId, dateObj);
}

function regRowToObj_(row, rowNum) {
  return {
    rowNum: rowNum, requestId: row[0], requestedOn: row[1], employeeId: row[2], employeeName: row[3],
    date: row[4], type: row[5], inTime: row[6], outTime: row[7], reason: row[8],
    status: row[9], actionBy: row[10], actionOn: row[11], remark: row[12]
  };
}

/** Employee (for self) or admin (for anyone, optionally approved straight away). */
function submitRegularisation(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const requester = regLookupEmployee_(data.requesterId);
    if (!requester) return JSON.stringify({ status: "error", message: "Unknown user." });
    const isAdmin = requester.role === "Admin";
    const target = regLookupEmployee_(data.employeeId || data.requesterId);
    if (!target) return JSON.stringify({ status: "error", message: "Employee not found." });
    if (!isAdmin && target.id.toUpperCase() !== requester.id.toUpperCase()) {
      return JSON.stringify({ status: "error", message: "You can only raise a request for yourself." });
    }

    const ymd = String(data.date || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(ymd)) return JSON.stringify({ status: "error", message: "Please choose a valid date." });
    if (ymd > Utilities.formatDate(new Date(), regTz_(), 'yyyy-MM-dd')) return JSON.stringify({ status: "error", message: "You cannot regularise a future date." });
    const type = String(data.type || '');
    if (REG_TYPES.indexOf(type) < 0) return JSON.stringify({ status: "error", message: "Please choose a request type." });
    const needIn = type !== REG_TYPES[2], needOut = type !== REG_TYPES[1];
    const inTime = needIn ? regNormTime_(data.inTime) : '';
    const outTime = needOut ? regNormTime_(data.outTime) : '';
    if (needIn && !inTime) return JSON.stringify({ status: "error", message: "Please enter the In time." });
    if (needOut && !outTime) return JSON.stringify({ status: "error", message: "Please enter the Out time." });
    const reason = String(data.reason || '').trim();
    if (!reason) return JSON.stringify({ status: "error", message: "Please give a reason." });

    const bad = regCheck_(target.id, ymd, type, inTime, outTime);
    if (bad) return JSON.stringify({ status: "error", message: bad });

    const sh = regSheet_();
    const existing = regReadAll_(sh);
    for (let i = 1; i < existing.length; i++) {
      const r = existing[i];
      if (String(r[2]).toUpperCase() === target.id.toUpperCase() && r[4] === ymd && r[9] === "Pending" &&
          (r[5] === type || r[5] === REG_TYPES[0] || type === REG_TYPES[0])) {
        return JSON.stringify({ status: "error", message: "A pending request already exists for this date." });
      }
    }

    const now = Utilities.formatDate(new Date(), regTz_(), 'yyyy-MM-dd HH:mm');
    const approveNow = isAdmin && !!data.approveNow;
    const req = {
      requestId: 'REG-' + Utilities.formatDate(new Date(), regTz_(), 'yyMMddHHmmss') + '-' + Math.floor(Math.random() * 90 + 10),
      employeeId: target.id, employeeName: target.name, date: ymd, type: type, inTime: inTime, outTime: outTime
    };
    if (approveNow) regApply_(req);

    const row = [req.requestId, now, target.id, target.name, ymd, type, inTime, outTime, reason,
      approveNow ? "Approved" : "Pending", approveNow ? requester.name : "", approveNow ? now : "",
      approveNow ? "Recorded by admin" : ""];
    const next = sh.getLastRow() + 1;
    regWriteRow_(sh, next, row);

    logActivity_(requester.id, "Regularisation", approveNow ? "Regularisation recorded by admin" : "Regularisation requested",
      ymd + " | " + type + " | In " + (inTime || '-') + " Out " + (outTime || '-') + " | Reason: " + reason, { target: target.id });
    if (!approveNow) regNotifyAdmin_(target, req, reason);
    return JSON.stringify({ status: "success", message: approveNow ? "Attendance regularised." : "Request sent to admin for approval." });
  } catch (e) {
    Logger.log('submitRegularisation error: ' + e.message);
    return JSON.stringify({ status: "error", message: "Server error: " + e.message });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function regNotifyAdmin_(target, req, reason) {
  try {
    const data = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Employees").getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][3] === "Admin" && data[i][5]) {
        MailApp.sendEmail(data[i][5], "Regularisation request from " + target.name,
          target.name + " (" + target.id + ") requested regularisation.\n\nDate: " + req.date + "\nType: " + req.type +
          "\nIn: " + (req.inTime || '-') + "   Out: " + (req.outTime || '-') + "\nReason: " + reason +
          "\n\nPlease open the attendance portal > Regularisation to approve or reject.");
        return;
      }
    }
  } catch (e) { Logger.log('regNotifyAdmin_ error: ' + e.message); }
}

/** Admin sees every request; an employee sees only their own. */
function getRegularisations(requesterId) {
  try {
    const me = regLookupEmployee_(requesterId);
    if (!me) throw new Error("Unknown user.");
    const isAdmin = me.role === "Admin";
    const data = regReadAll_(regSheet_());
    const out = [];
    for (let i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      if (!isAdmin && String(data[i][2]).toUpperCase() !== me.id.toUpperCase()) continue;
      out.push(regRowToObj_(data[i], i + 1));
    }
    return out.reverse(); // newest first
  } catch (e) {
    throw new Error("getRegularisations failed: " + e.message);
  }
}

/** Admin: Approved / Rejected. Approving applies the times to AttendanceLog. */
function decideRegularisation(requestId, status, remark, adminId) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (!regIsAdmin_(adminId)) return JSON.stringify({ status: "error", message: "Only an admin can do this." });
    if (status !== "Approved" && status !== "Rejected") return JSON.stringify({ status: "error", message: "Invalid status." });
    const admin = regLookupEmployee_(adminId);
    const sh = regSheet_();
    const data = regReadAll_(sh);
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] !== requestId) continue;
      if (data[i][9] !== "Pending") return JSON.stringify({ status: "error", message: "This request is already " + data[i][9] + "." });
      if (status === "Approved") {
        const req = { employeeId: data[i][2], employeeName: data[i][3], date: data[i][4], type: data[i][5], inTime: data[i][6], outTime: data[i][7] };
        const bad = regCheck_(req.employeeId, req.date, req.type, req.inTime, req.outTime);
        if (bad) return JSON.stringify({ status: "error", message: bad });
        regApply_(req);
      }
      const now = Utilities.formatDate(new Date(), regTz_(), 'yyyy-MM-dd HH:mm');
      sh.getRange(i + 1, 10, 1, 2).setNumberFormat("@").setValues([[status, admin.name]]);
      sh.getRange(i + 1, 12).setNumberFormat(REG_FMT.dt).setValue(serialDateTime_(now));
      sh.getRange(i + 1, 13).setNumberFormat("@").setValue(String(remark || ''));
      logActivity_(admin.id, "Regularisation", "Regularisation " + status, data[i][4] + " | " + data[i][5] + " | In " + (data[i][6] || '-') + " Out " + (data[i][7] || '-') + (remark ? " | Remark: " + remark : ""), { target: data[i][2] });
      return JSON.stringify({ status: "success", message: "Request " + status.toLowerCase() + "." });
    }
    return JSON.stringify({ status: "error", message: "Request not found." });
  } catch (e) {
    Logger.log('decideRegularisation error: ' + e.message);
    return JSON.stringify({ status: "error", message: "Server error: " + e.message });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/** Employee withdraws their own pending request. */
function cancelRegularisation(requestId, requesterId) {
  try {
    const sh = regSheet_();
    const data = regReadAll_(sh);
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] !== requestId) continue;
      if (String(data[i][2]).toUpperCase() !== String(requesterId).trim().toUpperCase()) return JSON.stringify({ status: "error", message: "Not your request." });
      if (data[i][9] !== "Pending") return JSON.stringify({ status: "error", message: "Only pending requests can be cancelled." });
      sh.getRange(i + 1, 10).setNumberFormat("@").setValue("Cancelled");
      logActivity_(requesterId, "Regularisation", "Regularisation cancelled", data[i][4] + " | " + data[i][5], { target: data[i][2] });
      return JSON.stringify({ status: "success", message: "Request cancelled." });
    }
    return JSON.stringify({ status: "error", message: "Request not found." });
  } catch (e) {
    return JSON.stringify({ status: "error", message: "Server error: " + e.message });
  }
}

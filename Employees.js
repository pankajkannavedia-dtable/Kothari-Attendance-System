/**
 * EMPLOYEE MANAGEMENT (admin only): list, add, edit, remove.
 * Employees sheet: columns are found by their header name (ID, Name, Password, Role, Email); if a header
 * isn't recognised the original positions are used (A id, B name, C password, D role, F email).
 * Employee_Locations: A Employee ID, B Location Name, C Latitude, D Longitude.
 * Removing an employee deletes the login and their punch locations. Their attendance history stays
 * (it is needed for payroll and audit).
 */

function empIsEmail_(s) { return !s || /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s); }

/** Column positions (0-based) of the Employees sheet, by header name with the old positions as fallback. */
function empCols_(header) {
  const norm = function (x) { return String(x).toLowerCase().replace(/[\s_.]+/g, ''); };
  const find = function (re, dflt) {
    for (let i = 0; i < header.length; i++) { if (re.test(norm(header[i]))) return i; }
    return dflt;
  };
  return { id: 0, name: find(/name/, 1), pass: find(/pass|pwd/, 2), role: find(/^role$|^usertype$/, 3), email: find(/mail/, 5) };
}

function empLocsRead_(ss) {
  const locs = {};
  const ls = ss.getSheetByName("Employee_Locations");
  if (ls && ls.getLastRow() > 1) {
    const ld = ls.getDataRange().getValues();
    for (let i = 1; i < ld.length; i++) {
      const k = String(ld[i][0]).trim().toUpperCase();
      if (!k) continue;
      (locs[k] = locs[k] || []).push({ name: String(ld[i][1]), lat: String(ld[i][2]), lon: String(ld[i][3]) });
    }
  }
  return locs;
}

function adminGetEmployees(requesterId) {
  try {
    if (!regIsAdmin_(requesterId)) throw new Error("Only an admin can manage employees.");
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rows = ss.getSheetByName("Employees").getDataRange().getValues();
    const c = empCols_(rows[0]);
    const locs = empLocsRead_(ss);
    const out = [];
    for (let i = 1; i < rows.length; i++) {
      const id = String(rows[i][0]).trim();
      if (!id) continue;
      out.push({
        employeeId: id, name: String(rows[i][c.name]), role: String(rows[i][c.role] || ''), email: String(rows[i][c.email] || ''),
        password: String(rows[i][c.pass] === undefined ? '' : rows[i][c.pass]), locations: locs[id.toUpperCase()] || []
      });
    }
    return out;
  } catch (e) {
    throw new Error("adminGetEmployees failed: " + e.message);
  }
}

/**
 * data: { mode:'add'|'edit', employeeId, name, password, role, email, locations:[{name,lat,lon}] }
 * `locations` is the full list for this employee: it replaces what is in Employee_Locations.
 */
function adminSaveEmployee(requesterId, data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (!regIsAdmin_(requesterId)) return JSON.stringify({ status: "error", message: "Only an admin can do this." });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName("Employees");
    const rows = sh.getDataRange().getValues();
    const c = empCols_(rows[0]);

    const id = String(data.employeeId || '').trim();
    const name = String(data.name || '').trim();
    const role = data.role === 'Admin' ? 'Admin' : 'Employee';
    const email = String(data.email || '').trim();
    const password = String(data.password || '');
    if (!/^[A-Za-z0-9_.-]{2,20}$/.test(id)) return JSON.stringify({ status: "error", message: "Employee ID must be 2-20 letters, numbers, dot, dash or underscore." });
    if (!name) return JSON.stringify({ status: "error", message: "Name is required." });
    if (!empIsEmail_(email)) return JSON.stringify({ status: "error", message: "That email address looks invalid." });
    if (password.length < 4) return JSON.stringify({ status: "error", message: "Password must be at least 4 characters." });

    // locations: skip fully blank rows, validate the rest
    const locs = [];
    const inLocs = data.locations || [];
    for (let i = 0; i < inLocs.length; i++) {
      const n = String(inLocs[i].name || '').trim(), la = String(inLocs[i].lat || '').trim(), lo = String(inLocs[i].lon || '').trim();
      if (!n && !la && !lo) continue;
      const lat = parseFloat(la), lon = parseFloat(lo);
      if (!n || isNaN(lat) || isNaN(lon) || Math.abs(lat) > 90 || Math.abs(lon) > 180) {
        return JSON.stringify({ status: "error", message: "Location " + (i + 1) + ": give a name and a valid latitude (-90..90) and longitude (-180..180)." });
      }
      locs.push({ name: n, lat: lat, lon: lon });
    }

    let rowIdx = -1;
    for (let i = 1; i < rows.length; i++) { if (String(rows[i][0]).trim().toUpperCase() === id.toUpperCase()) { rowIdx = i; break; } }
    const admin = regLookupEmployee_(requesterId);
    const cols = Math.max(sh.getLastColumn(), c.name + 1, c.pass + 1, c.role + 1, c.email + 1);
    let msg;

    if (data.mode === 'add') {
      if (rowIdx >= 0) return JSON.stringify({ status: "error", message: "Employee ID '" + id + "' already exists." });
      const row = Array(cols).fill('');
      row[0] = id; row[c.name] = name; row[c.pass] = password; row[c.role] = role; row[c.email] = email;
      sh.getRange(sh.getLastRow() + 1, 1, 1, cols).setNumberFormat("@").setValues([row]);
      msg = "Employee added.";
      logActivity_(admin.id, "Employees", "Employee added", name + " (" + id + ") | Role: " + role + (email ? " | " + email : "") + " | " + locs.length + " punch location(s)", { target: id });
    } else {
      if (rowIdx < 0) return JSON.stringify({ status: "error", message: "Employee not found." });
      const old = rows[rowIdx];
      if (role !== 'Admin' && String(old[c.role]) === 'Admin') {
        const admins = rows.filter(function (r, i) { return i > 0 && String(r[c.role]) === 'Admin'; }).length;
        if (admins <= 1) return JSON.stringify({ status: "error", message: "You can't remove the last admin's admin role." });
      }
      const changes = [];
      if (String(old[c.name]) !== name) changes.push("name '" + old[c.name] + "' -> '" + name + "'");
      if (String(old[c.role]) !== role) changes.push("role " + old[c.role] + " -> " + role);
      if (String(old[c.email] || '') !== email) changes.push("email '" + (old[c.email] || '') + "' -> '" + email + "'");
      if (String(old[c.pass]) !== password) changes.push("password changed");
      const oldLocs = (empLocsRead_(ss)[id.toUpperCase()] || []).map(function (l) { return l.name + '@' + parseFloat(l.lat) + ',' + parseFloat(l.lon); }).join('|');
      const newLocs = locs.map(function (l) { return l.name + '@' + l.lat + ',' + l.lon; }).join('|');
      if (oldLocs !== newLocs) changes.push("punch locations: " + (locs.length ? locs.map(function (l) { return l.name; }).join(', ') : 'none'));
      const r = rowIdx + 1;
      sh.getRange(r, c.name + 1).setNumberFormat("@").setValue(name);
      sh.getRange(r, c.role + 1).setNumberFormat("@").setValue(role);
      sh.getRange(r, c.email + 1).setNumberFormat("@").setValue(email);
      sh.getRange(r, c.pass + 1).setNumberFormat("@").setValue(password);
      msg = "Employee updated.";
      logActivity_(admin.id, "Employees", "Employee edited", name + " (" + id + ") | " + (changes.length ? changes.join("; ") : "no changes"), { target: id });
    }

    // replace this employee's rows in Employee_Locations
    let ls = ss.getSheetByName("Employee_Locations");
    if (!ls) { ls = ss.insertSheet("Employee_Locations"); ls.getRange(1, 1, 1, 4).setValues([["Employee ID", "Location Name", "Latitude", "Longitude"]]); }
    const ld = ls.getDataRange().getValues();
    for (let i = ld.length - 1; i >= 1; i--) {
      if (String(ld[i][0]).trim().toUpperCase() === id.toUpperCase()) ls.deleteRow(i + 1);
    }
    locs.forEach(function (l) { ls.appendRow([id, l.name, l.lat, l.lon]); });

    return JSON.stringify({ status: "success", message: msg });
  } catch (e) {
    Logger.log('adminSaveEmployee error: ' + e.message);
    return JSON.stringify({ status: "error", message: "Server error: " + e.message });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/** Remove an employee. Requires confirmed === true (the admin ticked the confirmation box). */
function adminDeleteEmployee(requesterId, employeeId, confirmed) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (!regIsAdmin_(requesterId)) return JSON.stringify({ status: "error", message: "Only an admin can do this." });
    if (confirmed !== true) return JSON.stringify({ status: "error", message: "Please tick the confirmation box first." });
    const id = String(employeeId || '').trim();
    if (id.toUpperCase() === String(requesterId).trim().toUpperCase()) return JSON.stringify({ status: "error", message: "You can't remove your own account." });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName("Employees");
    const rows = sh.getDataRange().getValues();
    const c = empCols_(rows[0]);
    let rowIdx = -1;
    for (let i = 1; i < rows.length; i++) { if (String(rows[i][0]).trim().toUpperCase() === id.toUpperCase()) { rowIdx = i; break; } }
    if (rowIdx < 0) return JSON.stringify({ status: "error", message: "Employee not found." });
    if (String(rows[rowIdx][c.role]) === 'Admin') {
      const admins = rows.filter(function (r, i) { return i > 0 && String(r[c.role]) === 'Admin'; }).length;
      if (admins <= 1) return JSON.stringify({ status: "error", message: "You can't remove the last admin." });
    }
    const name = rows[rowIdx][c.name], role = rows[rowIdx][c.role];
    sh.deleteRow(rowIdx + 1);

    let locCount = 0;
    const ls = ss.getSheetByName("Employee_Locations");
    if (ls && ls.getLastRow() > 1) {
      const ld = ls.getDataRange().getValues();
      for (let i = ld.length - 1; i >= 1; i--) {
        if (String(ld[i][0]).trim().toUpperCase() === id.toUpperCase()) { ls.deleteRow(i + 1); locCount++; }
      }
    }
    logActivity_(requesterId, "Employees", "Employee removed", name + " (" + id + ") | Role: " + role + " | " + locCount + " punch location(s) removed | attendance history kept", { target: id });
    return JSON.stringify({ status: "success", message: name + " was removed. Their attendance history is kept." });
  } catch (e) {
    Logger.log('adminDeleteEmployee error: ' + e.message);
    return JSON.stringify({ status: "error", message: "Server error: " + e.message });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

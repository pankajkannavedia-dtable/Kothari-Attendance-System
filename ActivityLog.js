/**
 * ACTIVITY LOG - an audit trail of what happens in the app (who did what, when, and the details).
 * Sheet: "ActivityLog" (created automatically on first write, or by setupSheets()).
 * Admins read it from the "Activity Log" tab.
 * Note: edits typed directly into the Google Sheet are NOT captured - only actions done through the app.
 */

const ACT_SHEET = "ActivityLog";
const ACT_HEADERS = ["Timestamp", "Employee ID", "Name", "Role", "Category", "Action", "Details", "Target Employee", "Result"];

function actSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ACT_SHEET);
  if (!sh) {
    sh = ss.insertSheet(ACT_SHEET);
    sh.getRange(1, 1, 1, ACT_HEADERS.length).setValues([ACT_HEADERS]).setFontWeight("bold").setBackground("#1e3a8a").setFontColor("#ffffff");
    sh.setFrozenRows(1);
    sh.getRange(2, 1, sh.getMaxRows() - 1, 1).setNumberFormat("mm/dd/yyyy hh:mm:ss");
    sh.getRange(2, 2, sh.getMaxRows() - 1, ACT_HEADERS.length - 1).setNumberFormat("@");
    sh.setColumnWidth(1, 150);
    sh.setColumnWidth(7, 420);
  }
  return sh;
}

/**
 * Append one entry. Never throws (logging must not break the real action).
 * actor: employee id (looked up for name/role) - pass "" for unknown, e.g. a failed login.
 * opts: { target: 'EMP001', result: 'Success'|'Failed', actorName: '...' }
 */
function logActivity_(actor, category, action, details, opts) {
  try {
    opts = opts || {};
    let name = opts.actorName || '', role = '';
    if (actor) {
      const e = regLookupEmployee_(actor);
      if (e) { name = e.name; role = e.role; }
    }
    const sh = actSheet_();
    const row = [serialDateTime_(nowStr_(true)), String(actor || ''), name, role, category, action, String(details || '').substring(0, 1500), String(opts.target || ''), opts.result || 'Success'];
    const rn = sh.getLastRow() + 1;
    sh.getRange(rn, 1).setNumberFormat("mm/dd/yyyy hh:mm:ss");
    sh.getRange(rn, 2, 1, row.length - 1).setNumberFormat("@");
    sh.getRange(rn, 1, 1, row.length).setValues([row]);
  } catch (e) {
    Logger.log('logActivity_ failed: ' + e.message);
  }
}

/** Client-side events (logout, opening sensitive screens). */
function logClientEvent(actorId, category, action, details) {
  if (!actorId || !regLookupEmployee_(actorId)) return;
  logActivity_(actorId, category, action, details);
}

/** Admin only. filters: { startDate, endDate } as yyyy-MM-dd. Newest first, capped at 5000 rows. */
function getActivityLog(requesterId, filters) {
  try {
    if (!regIsAdmin_(requesterId)) throw new Error("Only an admin can view the activity log.");
    filters = filters || {};
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACT_SHEET);
    if (!sh || sh.getLastRow() < 2) return [];
    const data = sh.getRange(2, 1, sh.getLastRow() - 1, ACT_HEADERS.length).getDisplayValues();
    const out = [];
    for (let i = data.length - 1; i >= 0 && out.length < 5000; i--) {
      const ts = dispDate_(data[i][0]) + data[i][0].substring(data[i][0].indexOf(' ')).replace(/^\s*/, ' ');
      const d = dispDate_(data[i][0]);
      if (filters.startDate && d < filters.startDate) continue;
      if (filters.endDate && d > filters.endDate) continue;
      const r = data[i];
      out.push({ time: r[0], ts: ts, employeeId: r[1], name: r[2], role: r[3], category: r[4], action: r[5], details: r[6], target: r[7], result: r[8] });
    }
    return out;
  } catch (e) {
    throw new Error("getActivityLog failed: " + e.message);
  }
}

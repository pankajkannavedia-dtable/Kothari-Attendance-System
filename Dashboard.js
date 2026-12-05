/**
 * ANALYTICS DASHBOARD (admin only)
 * One pass over AttendanceLog (+ Regularisation, Employees) for a date range.
 * Definitions used:
 *   present day  = the employee punched in that day (first punch-in of the day counts)
 *   on time      = first punch-in at or before 10:30 (10:01-10:30 is the grace window; hours count from 10:00)
 *   late         = first punch-in after 10:30
 *   working days = days in the range up to today, Sundays excluded
 *   OT           = early (before 10:00) + late (after 18:30, Sat 16:30); "approved" only where the permit is Approved
 */
function getDashboardData(requesterId, filters) {
  try {
    if (!regIsAdmin_(requesterId)) throw new Error("Only an admin can view the dashboard.");
    filters = filters || {};
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone();
    const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const startStr = /^\d{4}-\d{2}-\d{2}$/.test(filters.startDate || '') ? filters.startDate : todayStr.substring(0, 8) + '01';
    let endStr = /^\d{4}-\d{2}-\d{2}$/.test(filters.endDate || '') ? filters.endDate : todayStr;
    if (endStr < startStr) endStr = startStr;
    // optional employee filter (one or many); empty = everyone
    const selSet = {};
    let selCount = 0;
    (Array.isArray(filters.employeeIds) ? filters.employeeIds : []).forEach(function (x) { const k = String(x).trim().toUpperCase(); if (k && !selSet[k]) { selSet[k] = 1; selCount++; } });
    const want = function (id) { return !selCount || !!selSet[String(id).trim().toUpperCase()]; };
    const p2 = function (n) { return (n < 10 ? '0' : '') + n; };
    const ymdUtc = function (d) { return d.getUTCFullYear() + '-' + p2(d.getUTCMonth() + 1) + '-' + p2(d.getUTCDate()); };
    const ymdToUtc = function (s) { const m = s.split('-').map(Number); return new Date(Date.UTC(m[0], m[1] - 1, m[2])); };
    const mdyToYmd = function (s) { const m = String(s || '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/); return m ? m[3] + '-' + p2(+m[1]) + '-' + p2(+m[2]) : ''; };

    // ---- working days in range (up to today, no Sundays)
    const lastDay = endStr < todayStr ? endStr : todayStr;
    let workDays = 0;
    for (let d = ymdToUtc(startStr); ymdUtc(d) <= lastDay; d = new Date(d.getTime() + 86400000)) {
      if (d.getUTCDay() !== 0) workDays++;
    }

    // ---- employees
    const emps = {};
    const empRows = ss.getSheetByName("Employees").getDataRange().getValues();
    for (let i = 1; i < empRows.length; i++) {
      const id = String(empRows[i][0]).trim();
      if (!id) continue;
      emps[id.toUpperCase()] = {
        employeeId: id, name: String(empRows[i][1]), role: String(empRows[i][3] || ''),
        presentDays: 0, onTimeDays: 0, lateDays: 0, sumIn: 0, hoursSum: 0, hoursDays: 0,
        otMins: 0, otApprovedMins: 0, regTotal: 0, regApproved: 0, regPending: 0, regRejected: 0,
        leaveDays: 0, outOfRange: 0
      };
    }
    const emp = function (id) {
      const k = String(id).trim().toUpperCase();
      if (!emps[k]) emps[k] = { employeeId: String(id).trim(), name: String(id).trim(), role: '', presentDays: 0, onTimeDays: 0, lateDays: 0, sumIn: 0, hoursSum: 0, hoursDays: 0, otMins: 0, otApprovedMins: 0, regTotal: 0, regApproved: 0, regPending: 0, regRejected: 0, leaveDays: 0, outOfRange: 0 };
      return emps[k];
    };

    // ---- attendance log
    const log = ss.getSheetByName("AttendanceLog");
    const range = log.getDataRange();
    const raw = range.getValues();
    const disp = range.getDisplayValues();
    const H = disp[0];
    const cDay = otCol(H, "DayStatus"), cTot = otCol(H, "Total_hours"), cLeave = otCol(H, "LeaveApproved"),
          cFrom = otCol(H, "FromDate"), cTo = otCol(H, "ToDate"), cLType = otCol(H, "LeaveType"),
          cMorn = otCol(H, "MorningOverTimePermit"), cEve = otCol(H, "EveningOverTimePermit"), cReason = otCol(H, "LeaveReason");

    const days = {};
    const leaveByType = {};
    const leaveList = [], pendingLeaves = [], dayList = [];
    let pendingLeave = 0;
    for (let i = 1; i < disp.length; i++) {
      const id = String(disp[i][1]).trim();
      if (!id || !want(id)) continue;

      if (cLeave >= 0) {
        const ls = String(disp[i][cLeave]);
        if (ls === 'Pending') {
          pendingLeave++;
          const pf = cFrom >= 0 ? mdyToYmd(disp[i][cFrom]) : '';
          pendingLeaves.push({ id: id, name: emp(id).name, from: pf || mdyToYmd(disp[i][0]), to: (cTo >= 0 ? mdyToYmd(disp[i][cTo]) : '') || pf, type: (cLType >= 0 && disp[i][cLType]) || 'Full Day', reason: cReason >= 0 ? disp[i][cReason] : '' });
        }
        if (/approved/i.test(ls) && ls !== 'N/A' && cFrom >= 0) {
          let f = mdyToYmd(disp[i][cFrom]) || mdyToYmd(disp[i][0]);
          let t = mdyToYmd(disp[i][cTo]) || f;
          if (f) {
            if (t < f) t = f;
            const a = f < startStr ? startStr : f, b = t > endStr ? endStr : t;
            let n = 0;
            for (let d = ymdToUtc(a); ymdUtc(d) <= b && n < 400; d = new Date(d.getTime() + 86400000)) { if (d.getUTCDay() !== 0) n++; }
            if (n > 0) {
              emp(id).leaveDays += n;
              const ty = (cLType >= 0 && disp[i][cLType]) || 'Full Day';
              leaveByType[ty] = (leaveByType[ty] || 0) + n;
              leaveList.push({ id: id, name: emp(id).name, from: f, to: t, type: ty, days: n, reason: cReason >= 0 ? disp[i][cReason] : '' });
            }
          }
        }
      }

      if (!disp[i][3] && !disp[i][4]) continue;
      const d = parseSingleDate(raw[i][0]);
      if (!d) continue;
      const ymd = ymdUtc(d);
      if (ymd < startStr || ymd > endStr) continue;

      const key = id.toUpperCase() + '|' + ymd;
      let o = days[key];
      if (!o) o = days[key] = { id: id, ymd: ymd, dow: d.getUTCDay(), firstIn: '', lastOut: '', hours: null, status: '', rawDate: raw[i][0], mStat: '', eStat: '', outRange: false };
      if (disp[i][3] && !o.firstIn) o.firstIn = disp[i][3];
      if (disp[i][4]) o.lastOut = disp[i][4];
      if (cTot >= 0 && disp[i][cTot] !== '' && !isNaN(parseFloat(disp[i][cTot]))) o.hours = parseFloat(disp[i][cTot]);
      if (cDay >= 0 && disp[i][cDay]) o.status = disp[i][cDay];
      if (cMorn >= 0 && disp[i][cMorn]) o.mStat = permitStatus(disp[i][cMorn]);
      if (cEve >= 0 && disp[i][cEve]) o.eStat = permitStatus(disp[i][cEve]);
      if (String(disp[i][13]) === 'Out of Range') o.outRange = true;
    }

    const trend = {};          // ymd -> {present, late}
    const statusMix = {};      // Full Day / Half Day / Present / Incomplete
    const arrival = [0, 0, 0, 0, 0, 0, 0]; // <9:00, 9-9:30, 9:30-10, 10-10:30, 10:30-11, 11-11:30, 11:30+
    const lateByDow = [0, 0, 0, 0, 0, 0, 0]; // Sun..Sat
    let totPresent = 0, totOnTime = 0, totLate = 0, sumHours = 0, nHours = 0, totOT = 0, totOTApproved = 0, totOut = 0;

    Object.keys(days).forEach(function (k) {
      const o = days[k];
      if (!o.firstIn) return;
      const e = emp(o.id);
      const inMin = toMinutes(o.firstIn);
      if (inMin === null) return;
      e.presentDays++; totPresent++;
      e.sumIn += inMin;
      const late = inMin > SHIFT_START_MIN + 30;
      if (late) { e.lateDays++; totLate++; lateByDow[o.dow]++; } else { e.onTimeDays++; totOnTime++; }
      if (o.outRange) { e.outOfRange++; totOut++; }

      const t = trend[o.ymd] || (trend[o.ymd] = { present: 0, late: 0 });
      t.present++; if (late) t.late++;

      const bi = inMin < 540 ? 0 : inMin < 570 ? 1 : inMin < 600 ? 2 : inMin < 630 ? 3 : inMin < 660 ? 4 : inMin < 690 ? 5 : 6;
      arrival[bi]++;

      const gr = applyInGrace(o.firstIn, o.lastOut, o.hours === null ? '' : o.hours);
      const hrs = parseFloat(gr.totalHours);
      if (!isNaN(hrs) && hrs > 0) { e.hoursSum += hrs; e.hoursDays++; sumHours += hrs; nHours++; }

      const st = o.lastOut ? (o.status || 'Present') : 'Incomplete';
      statusMix[st] = (statusMix[st] || 0) + 1;

      let otM = 0, otA = 0;
      if (o.lastOut) {
        const ot = calculateOTHours(o.firstIn, o.lastOut, o.rawDate);
        if (ot.totalMins > 0) {
          const ap = (o.mStat === 'Approved' ? ot.earlyMins : 0) + (o.eStat === 'Approved' ? ot.lateMins : 0);
          e.otMins += ot.totalMins; e.otApprovedMins += ap;
          totOT += ot.totalMins; totOTApproved += ap;
          otM = ot.totalMins; otA = ap;
        }
      }
      dayList.push({
        id: o.id, name: e.name, ymd: o.ymd, dow: o.dow, inTime: o.firstIn, outTime: o.lastOut,
        hours: (!isNaN(hrs) && hrs > 0) ? Math.round(hrs * 100) / 100 : null,
        status: st, late: late, bucket: bi, otMins: otM, otApprovedMins: otA, ot: formatMins(otM), otApproved: formatMins(otA), outRange: o.outRange
      });
    });

    // ---- regularisation
    const regByType = {}, regByStatus = {};
    const regList = [], regPendingList = [];
    let pendingReg = 0;
    const regSh = ss.getSheetByName(REG_SHEET);
    if (regSh && regSh.getLastRow() > 1) {
      const rd = regReadAll_(regSh);
      for (let i = 1; i < rd.length; i++) {
        const r = rd[i];
        if (!r[0] || !want(r[2])) continue;
        if (r[9] === 'Pending') {
          pendingReg++;
          regPendingList.push({ id: r[2], name: r[3], date: r[4], type: r[5], inTime: r[6], outTime: r[7], reason: r[8], status: r[9], actionBy: r[10] });
        }
        if (r[4] < startStr || r[4] > endStr) continue;
        if (r[9] === 'Cancelled') continue;
        const e = emp(r[2]);
        regList.push({ id: r[2], name: r[3], date: r[4], type: r[5], inTime: r[6], outTime: r[7], reason: r[8], status: r[9], actionBy: r[10] });
        e.regTotal++;
        if (r[9] === 'Approved') e.regApproved++; else if (r[9] === 'Pending') e.regPending++; else if (r[9] === 'Rejected') e.regRejected++;
        regByType[r[5]] = (regByType[r[5]] || 0) + 1;
        regByStatus[r[9]] = (regByStatus[r[9]] || 0) + 1;
      }
    }

    // ---- shape output
    const r1 = function (n) { return Math.round(n * 10) / 10; };
    const people = Object.keys(emps).map(function (k) {
      const e = emps[k];
      const avgInMin = e.presentDays ? Math.round(e.sumIn / e.presentDays) : null;
      return {
        employeeId: e.employeeId, name: e.name, role: e.role,
        presentDays: e.presentDays,
        attendancePct: workDays ? Math.min(100, Math.round(e.presentDays * 100 / workDays)) : 0,
        onTimeDays: e.onTimeDays, lateDays: e.lateDays,
        onTimePct: e.presentDays ? Math.round(e.onTimeDays * 100 / e.presentDays) : 0,
        avgIn: avgInMin === null ? '' : p2(Math.floor(avgInMin / 60)) + ':' + p2(avgInMin % 60),
        avgInMin: avgInMin === null ? 0 : avgInMin,
        avgHours: e.hoursDays ? r1(e.hoursSum / e.hoursDays) : 0,
        otMins: e.otMins, otApprovedMins: e.otApprovedMins,
        ot: formatMins(e.otMins), otApproved: formatMins(e.otApprovedMins),
        regTotal: e.regTotal, regApproved: e.regApproved, regPending: e.regPending, regRejected: e.regRejected,
        leaveDays: e.leaveDays, outOfRange: e.outOfRange
      };
    }).filter(function (p) { return want(p.employeeId) && (selCount || p.presentDays || p.leaveDays || p.regTotal || p.role !== 'Admin'); });

    const trendArr = Object.keys(trend).sort().map(function (k) { return { ymd: k, present: trend[k].present, late: trend[k].late }; });
    const headcount = people.filter(function (p) { return p.role !== 'Admin'; }).length || people.length;

    return {
      range: { start: startStr, end: endStr, workDays: workDays, selected: selCount },
      kpis: {
        headcount: headcount,
        presentDays: totPresent,
        attendancePct: workDays && headcount ? Math.min(100, Math.round(totPresent * 100 / (workDays * headcount))) : 0,
        onTimePct: totPresent ? Math.round(totOnTime * 100 / totPresent) : 0,
        lateCount: totLate,
        avgHours: nHours ? r1(sumHours / nHours) : 0,
        otTotal: formatMins(totOT), otApproved: formatMins(totOTApproved),
        pendingLeave: pendingLeave, pendingReg: pendingReg,
        regTotal: Object.keys(regByStatus).reduce(function (a, k) { return a + regByStatus[k]; }, 0),
        outOfRange: totOut
      },
      trend: trendArr, statusMix: statusMix, arrival: arrival, lateByDow: lateByDow,
      regByType: regByType, regByStatus: regByStatus, leaveByType: leaveByType,
      people: people,
      details: { days: dayList, regs: regList, regsPending: regPendingList, leaves: leaveList, leavesPending: pendingLeaves }
    };
  } catch (e) {
    Logger.log('getDashboardData error: ' + e.message);
    throw new Error("getDashboardData failed: " + e.message);
  }
}

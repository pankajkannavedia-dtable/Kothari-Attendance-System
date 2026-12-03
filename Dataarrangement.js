function generatePunchInOutData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName("AttendanceLog");
  const dataSheet = ss.getSheetByName("Attendance Data");

  if (!logSheet || !dataSheet) {
    Logger.log("❌ One or both sheets not found.");
    return;
  }

  const logData = logSheet.getDataRange().getValues();
  const header = logData[0];
  const data = logData.slice(1);

  const TIMESTAMP = header.indexOf("Timestamp");
  const EMPLOYEE_ID = header.indexOf("Employee ID");
  const NAME = header.indexOf("Name");
  const ACTION = header.indexOf("Action");
  const DATE_ONLY = header.indexOf("Date");

  if ([TIMESTAMP, EMPLOYEE_ID, NAME, ACTION, DATE_ONLY].includes(-1)) {
    Logger.log("❌ One or more required columns are missing.");
    return;
  }

  const filteredData = data.filter(row =>
    row[EMPLOYEE_ID] && row[NAME] && row[ACTION] && row[DATE_ONLY] && row[TIMESTAMP]
  );

  Logger.log(`✅ Filtered Rows Count: ${filteredData.length}`);

  filteredData.sort((a, b) => {
    const empCompare = a[EMPLOYEE_ID].toString().localeCompare(b[EMPLOYEE_ID].toString());
    const dateCompare = new Date(a[DATE_ONLY]) - new Date(b[DATE_ONLY]);
    const timeCompare = new Date(a[TIMESTAMP]) - new Date(b[TIMESTAMP]);
    return empCompare || dateCompare || timeCompare;
  });

  const output = [];

  for (let i = 0; i < filteredData.length; i++) {
    const row = filteredData[i];
    if (row[ACTION] === "In") {
      const empId = row[EMPLOYEE_ID];
      const name = row[NAME];
      const date = row[DATE_ONLY];
      const punchInTime = row[TIMESTAMP];

      let punchOutTime = "";
      for (let j = i + 1; j < filteredData.length; j++) {
        const nextRow = filteredData[j];
        if (
          nextRow[EMPLOYEE_ID] === empId &&
          nextRow[DATE_ONLY].toString() === date.toString() &&
          nextRow[ACTION] === "Out"
        ) {
          punchOutTime = nextRow[TIMESTAMP];
          break;
        }
      }

      output.push([empId, name, date, punchInTime, punchOutTime]);
    }
  }

  // 🔽 Sort by Date (Column C = index 2)
  output.sort((a, b) => new Date(a[2]) - new Date(b[2]));

  // 🧹 Only clear A1:E to preserve formulas in F+
  dataSheet.getRange("A1:E").clearContent();

  // 📝 Write headers and data
  dataSheet.getRange("A1:E1").setValues([["Employee ID", "Name", "Date", "Punch In", "Punch Out"]]);
  if (output.length > 0) {
    dataSheet.getRange(2, 1, output.length, 5).setValues(output);
    Logger.log(`✅ ${output.length} rows written to A:E`);
  } else {
    Logger.log("⚠️ No data to write.");
  }
}

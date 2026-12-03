function downloadAndPostSalarySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const salarySheet = ss.getSheetByName("salary_sheet");
  const dataSheet = ss.getSheetByName("Salary Data");

  // Month details
  const month = salarySheet.getRange("N1").getValue();
  const fileName = `Salary Sheet - ${month}.xlsx`;

  // Create temporary copy (keeps formatting)
  const tempSheet = salarySheet.copyTo(ss);
  tempSheet.setName(`TEMP_SALARY_EXPORT_${month}`);

  // Remove the button/drawings
  const drawings = tempSheet.getDrawings();
  drawings.forEach(d => d.remove());

  // Convert formulas to values (preserve formatting)
  const lastRow = tempSheet.getLastRow();
  const lastCol = tempSheet.getLastColumn();
  const range = tempSheet.getRange(1, 1, lastRow, lastCol);
  range.setValues(range.getValues());

  // Remove first row (start & end date)
  tempSheet.deleteRow(1);

  // Delete columns H (8), J (10), L (12)
  const colsToDelete = [12, 10, 8]; // Delete in reverse order so indexes stay valid
  colsToDelete.forEach(col => tempSheet.deleteColumn(col));

  // Export the formatted temp sheet as XLSX
  const url = `https://docs.google.com/spreadsheets/d/${ss.getId()}/export?format=xlsx&gid=${tempSheet.getSheetId()}`;
  const token = ScriptApp.getOAuthToken();
  const response = UrlFetchApp.fetch(url, {
    headers: { Authorization: `Bearer ${token}` }
  });

  // Create Excel file in Drive
  const blob = response.getBlob().setName(fileName);
  const file = DriveApp.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const fileLink = file.getUrl();

  // Log in 'Salary Data' sheet
  dataSheet.appendRow([month, fileLink]);

  // Delete temp sheet
  ss.deleteSheet(tempSheet);

  // Show success message
  const html = `
    <html><body>
      <p><b>Salary Sheet generated successfully!</b></p>
      <p><a href="${fileLink}" target="_blank">Click here to open/download Excel file</a></p>
    </body></html>`;

  const ui = HtmlService.createHtmlOutput(html)
    .setWidth(400)
    .setHeight(200);
  SpreadsheetApp.getUi().showModalDialog(ui, "Download Salary Sheet");
}

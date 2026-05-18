/**
 * @file updateWeekSheets.js
 * @description One-time admin/migration utility. Not pushed to Apps Script.
 *
 * This function was used to backfill specific cell values across all existing
 * Week sheets during a mid-project update. It is retained here for reference
 * but is not part of the production script.
 */

/**
 * Updates all sheets whose name starts with "Week" as follows:
 * - Sets X2 to "9th"
 * - Sets Y2 to "Check Out" with a light yellow background (#FFF2CC)
 * - Sets A76 to reference X2
 * - Sets A84 to "Check Out"
 */
function updateWeekSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  sheets.forEach(function(sheet) {
    const name = sheet.getName();
    if (name.startsWith("Week")) {
      sheet.getRange("X2").setValue("9th");
      sheet.getRange("Y2").setValue("Check Out");
      sheet.getRange("Y2").setBackground("#FFF2CC"); // Light yellow 3
      sheet.getRange("A76").setFormula("=X2");
      sheet.getRange("A84").setValue("Check Out");
    }
  });
}

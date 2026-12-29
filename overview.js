function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("OVERVIEW");

  if (!sheet) {
    return ContentService.createTextOutput(JSON.stringify({ error: "OVERVIEW sheet not found" }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  var tz = Session.getScriptTimeZone() || "Asia/Kolkata";

  function formatRange(rangeA1) {
    var values = sheet.getRange(rangeA1).getDisplayValues();
    return values.map(function (row) {
      return row.map(function (cell) {
        if (Object.prototype.toString.call(cell) === "[object Date]") {
          return Utilities.formatDate(cell, tz, "dd-MM-yyyy");
        }
        return cell;
      });
    });
  }

  var combinedData = {
    overview: formatRange("A2:D9"),
    occupancy: formatRange("A12:D15"),
    monthly: formatRange("A18:D20"),
    inspection: formatRange("A23:D33"),
    rightTable: formatRange("A36:D59"),
    rightTable2: formatRange("A62:D64")
  };

  return ContentService.createTextOutput(JSON.stringify(combinedData))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const ss = SpreadsheetApp.openById("13fj6n-EhRgTdQrP7HNGRq9Lm_oXEH8ANjXcsRHeob9g");
    const sheet = ss.getSheetByName("Sheet1");

    // Parse the incoming JSON
    const payload = JSON.parse(e.postData.contents);
    const rows = payload.rows; // This is your [[4, "2026...", 71, 85, 170, 0.5]] array

    const results = [];

    // Loop through each row sent from IndexedDB
    rows.forEach(function (rowData) {
      const key = rowData[0];
      const dateObj = new Date(rowData[1]); // Parse the ISO string
      const weight = rowData[2];
      const waist = rowData[3];
      const height = rowData[4];

      // Format here to ensure 2 decimal places (e.g., 0.50)
      const ratio = Number(rowData[5]).toFixed(2);

      // Format the date to "dd/MMM/yyyy" (e.g., 07/Jan/2026)
      // Note: Use your spreadsheet's timezone (e.g., "GMT", "EST", etc.)
      const formattedDate = Utilities.formatDate(dateObj, ss.getSpreadsheetTimeZone(), "dd/MMM/yyyy");

      // Format the data for the sheet row
      // Order: Keys, Date, Weight, Waist, Height, Ratio
      const formattedRow = [
        key,
        formattedDate, // Now sends as a formatted string
        weight,
        waist,
        height,
        ratio
      ];

      sheet.appendRow(formattedRow);
      results.push(key);
    });

    // This selects Column F (the 6th column) and forces 2 decimal places
    sheet.getRange("F2:F").setNumberFormat("0.00");

    return ContentService.createTextOutput(JSON.stringify({
      "status": "success",
      "processedKeys": results
    })).setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({
      "status": "error",
      "message": error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  // This serves the Index.html file as a web page
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('V-Shape Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getDashboardData() {
  try {
    console.log("Diagnostic: Starting data fetch...");

    // Checkpoint 1: Spreadsheet Access
    const ss = SpreadsheetApp.openById("13fj6n-EhRgTdQrP7HNGRq9Lm_oXEH8ANjXcsRHeob9g");
    console.log("Diagnostic: Found Spreadsheet - " + ss.getName());

    // Checkpoint 2: Sheet Tab Access
    const sheet = ss.getSheetByName("Sheet1");
    if (!sheet) {
      console.error("Diagnostic ERROR: Could not find a tab named 'Sheet1'. Check your tab name!");
      return "Error: Tab not found";
    }
    console.log("Diagnostic: Found Sheet tab - " + sheet.getName());

    // Checkpoint 3: Data Range
    const range = sheet.getDataRange();
    const data = range.getValues();
    console.log("Diagnostic: Total rows found (including headers): " + data.length);

    if (data.length <= 1) {
      console.warn("Diagnostic: Sheet only contains headers or is empty.");
      return [];
    }

    data.shift(); // Remove headers
    console.log("Diagnostic: Returning " + data.length + " rows to Dashboard.");
    return data;

  } catch (err) {
    console.error("Diagnostic CRITICAL ERROR: " + err.toString());
    return "Error: " + err.toString();
  }
}
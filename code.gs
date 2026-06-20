/*
  DEPLOYMENT STEPS — run once before the event
  ─────────────────────────────────────────────
  1. Open your Google Sheet
  2. Extensions → Apps Script
  3. Paste the contents of this file (code.gs)
  4. Run setupHeaders() once manually to add column headers
  5. Deploy → New deployment
     - Type: Web app
     - Execute as: Me
     - Who has access: Anyone
  6. Authorise when prompted
  7. Copy the Web App URL
  8. In index.html, replace YOUR_APPS_SCRIPT_URL_HERE with that URL
  9. Save and redeploy index.html to Netlify

  SHEET COLUMNS:
  A: Timestamp | B: Full Name | C: School | D: Role | E: Phone Number
*/

function doPost(e) {
  try {
    const sheet = SpreadsheetApp
      .openById("1hcuZpx5pYuWHYyvz9yzmSXGGv-blJiPMCH8zHgDBtBI")
      .getActiveSheet();

    const data = JSON.parse(e.postData.contents);

    sheet.appendRow([
      data.timestamp,
      data.fullName,
      data.school,
      data.role,
      data.phone
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ result: "success" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ result: "error", message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function setupHeaders() {
  // Run this once manually to add column headers to your sheet
    const sheet = SpreadsheetApp
      .openById("1hcuZpx5pYuWHYyvz9yzmSXGGv-blJiPMCH8zHgDBtBI")
      .getActiveSheet();
  sheet.getRange(1, 1, 1, 5).setValues([[
    "Timestamp", "Full Name", "School", "Role", "Phone Number"
  ]]);
}

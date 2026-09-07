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
    const data = JSON.parse(e.postData.contents);
    const formType = data.formType; // "registration", "tch-pre", "tch-post"

    if (formType === "registration") return handleRegistration(data);
    if (formType === "tch-pre") return handleTchPre(data);
    if (formType === "tch-post") return handleTchPost(data);
    if (formType === "stu-pre") return handleStuPre(data);
    if (formType === "stu-post") return handleStuPost(data);

    return respond("error", "Unknown form type");
  } catch (err) {
    return respond("error", err.message);
  }
}

function respond(result, message) {
  return ContentService
    .createTextOutput(JSON.stringify({ result, message }))
    .setMimeType(ContentService.MimeType.JSON);
}

const SPREADSHEET_ID = "1hcuZpx5pYuWHYyvz9yzmSXGGv-blJiPMCH8zHgDBtBI";

const SHEETS = {
  "Registrations": [
    "Timestamp","Full Name","School","Role","Phone Number"
  ],
  "TCH-PRE": [
    "Timestamp","Respondent ID","Full Name","School",
    "Subjects Taught","Years Teaching",
    "A1","A2","A3","A4","A5",
    "Challenges","Support Needed","Hope/Takeaway"
  ],
  "TCH-POST": [
    "Timestamp","Respondent ID",
    "A1","A2","A3","A4","A5",
    "Expectations Met","Most Valuable",
    "Next Actions","Recommend","Improvement Suggestions",
    "Network Name","Network Phone","Network School"
  ],
  "STU-PRE": [
    "Timestamp","Respondent ID","First Name","School",
    "Class/Year","Gender","Attended Before",
    "A1","A2","A3","A4","A5",
    "Tech Interest","Barriers","Hope/Expectation"
  ],
  "STU-POST": [
    "Timestamp","Respondent ID",
    "A1","A2","A3","A4","A5",
    "Best Session","Breakout Track","Overall Rating",
    "Next Actions","Do Differently","Skill To Learn"
  ]
};

function getSheet(name) {
  const wb = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = wb.getSheetByName(name);
  if (!sheet) {
    sheet = wb.insertSheet(name);
    const headers = SHEETS[name] || [];
    if (headers.length) sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sheet;
}

function handleRegistration(data) {
  getSheet("Registrations").appendRow([
    data.timestamp, data.fullName, data.school,
    data.role, data.phone
  ]);
  return respond("success", "Registration saved");
}

function handleTchPre(data) {
  getSheet("TCH-PRE").appendRow([
    data.timestamp,
    data.respondentId,
    data.fullName,
    data.school,
    data.subjects,
    data.yearsTeaching,
    data.a1, data.a2, data.a3, data.a4, data.a5,
    data.challenges,
    data.support,
    data.hope
  ]);
  return respond("success", "TCH-PRE saved");
}

function handleTchPost(data) {
  getSheet("TCH-POST").appendRow([
    data.timestamp,
    data.respondentId,
    data.a1, data.a2, data.a3, data.a4, data.a5,
    data.expectations,
    data.mostValuable,
    data.nextActions,
    data.recommend,
    data.improvement,
    data.networkName,
    data.networkPhone,
    data.networkSchool
  ]);
  return respond("success", "TCH-POST saved");
}

function handleStuPre(data) {
  getSheet("STU-PRE").appendRow([
    data.timestamp,
    data.respondentId,
    data.firstName,
    data.school,
    data.classYear,
    data.gender,
    data.attendedBefore,
    data.a1, data.a2, data.a3, data.a4, data.a5,
    data.techInterest,
    data.barriers,
    data.hope
  ]);
  return respond("success", "STU-PRE saved");
}

function handleStuPost(data) {
  getSheet("STU-POST").appendRow([
    data.timestamp,
    data.respondentId,
    data.a1, data.a2, data.a3, data.a4, data.a5,
    data.bestSession,
    data.breakoutTrack,
    data.overallRating,
    data.nextActions,
    data.doDifferently,
    data.skillToLearn
  ]);
  return respond("success", "STU-POST saved");
}

function setupHeaders() {
  // Run this once manually to add column headers to your sheet
  getSheet("Registrations");
}

function setupAllSheets() {
  // Run once manually to create all tabs with headers
  Object.keys(SHEETS).forEach(name => getSheet(name));
}

/*
  After updating code.gs:
  1. Run setupAllSheets() once to create tabs + headers
  2. Deploy → Manage deployments → create new version
  3. Same Web App URL works — no need to update index.html
*/

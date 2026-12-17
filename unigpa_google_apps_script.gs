/**
 * UniGPA Google Sheets receiver
 * 1) Create a Google Sheet.
 * 2) Extensions > Apps Script; replace the editor contents with this file.
 * 3) Deploy > New deployment > Web app.
 *    Execute as: Me
 *    Who has access: Anyone
 * 4) Copy the Web app URL and paste it into GOOGLE_SHEETS_WEB_APP_URL
 *    in the website HTML, then upload the updated HTML to your hosting.
 *
 * The web app only records data when a visitor explicitly submits the form.
 * It does not track page visits or collect location in the background.
 */
const SHEET_NAME = 'UniGPA Submissions';

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (payload.consent !== true && payload.dataConsent !== true) {
      // The website's consent checkbox is the user's explicit submission action.
      // Reject payloads that do not carry the consent flag.
      throw new Error('Consent is required.');
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) sheet = ss.insertSheet(SHEET_NAME);

    const headers = [
      'Submitted At (UTC)', 'Name', 'Phone', 'Email',
      'Location Shared', 'Latitude', 'Longitude', 'Location Accuracy (m)',
      'CGPA', 'Total Credits', 'Quality Points', 'Course Count',
      'Semester Count', 'Semester Details (JSON)'
    ];
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(headers);
      sheet.setFrozenRows(1);
    }

    const location = payload.locationConsent === true && payload.location
      ? payload.location : null;

    sheet.appendRow([
      payload.submittedAt || new Date().toISOString(),
      safeCell(payload.name),
      safeCell(payload.phone),
      safeCell(payload.email),
      location ? 'Yes' : 'No',
      location ? location.latitude : '',
      location ? location.longitude : '',
      location ? location.accuracyMeters : '',
      payload.cgpa ?? '',
      payload.totalCredits ?? '',
      payload.qualityPoints ?? '',
      payload.totalCourses ?? '',
      payload.semesterCount ?? '',
      JSON.stringify(Array.isArray(payload.semesters) ? payload.semesters : [])
    ]);

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// Prevent spreadsheet formula injection from user-entered text.
function safeCell(value) {
  const text = String(value == null ? '' : value).slice(0, 500);
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

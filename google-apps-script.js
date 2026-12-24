/**
 * ============================================================
 * APEX MARKET ADVISORY — GOOGLE SHEETS LEAD CAPTURE SCRIPT
 * ============================================================
 * SETUP INSTRUCTIONS (takes ~2 minutes):
 *
 * 1. Create a new Google Sheet (e.g., "Apex Market Advisory Leads").
 * 2. Rename Sheet1 to "Leads" (or update SHEET_NAME below).
 * 3. Add these exact header columns in Row 1 (A1:G1):
 *    Timestamp (IST) | Full Name | Mobile Number | Trading Experience | Service Interest | Message / Query | Source Page
 * 4. Go to Extensions -> Apps Script.
 * 5. Delete any default code and paste this entire file.
 * 6. Click Deploy -> New deployment.
 * 7. Select type: "Web app".
 *    - Execute as: "Me"
 *    - Who has access: "Anyone"
 * 8. Click Deploy, authorize when prompted, and copy the Web App URL
 *    (it ends with /exec).
 * 9. Paste that URL into SITE_CONFIG.googleSheetWebhookUrl in index.html.
 *
 * SECURITY NOTE:
 * No private API keys or service-account credentials are exposed on the
 * frontend. The Apps Script runs under your Google account permissions.
 */

const SHEET_NAME = 'Leads';
const HEADERS = [
  'Timestamp (IST)',
  'Full Name',
  'Mobile Number',
  'Trading Experience',
  'Service Interest',
  'Message / Query',
  'Source Page'
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
    }

    // Ensure headers exist in row 1
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    }

    // Support both JSON body and application/x-www-form-urlencoded payloads
    let data = {};
    if (e && e.postData && e.postData.contents) {
      const contentType = e.postData.type || '';
      if (contentType.indexOf('application/json') !== -1) {
        data = JSON.parse(e.postData.contents);
      } else {
        data = e.parameter || {};
      }
    } else if (e && e.parameter) {
      data = e.parameter;
    }

    const fullName = String(data.fullName || '').trim();
    const mobileNumber = String(data.mobileNumber || '').trim();
    const experience = String(data.experience || '').trim();
    const service = String(data.service || '').trim();
    const message = String(data.message || '').trim();
    const submittedAt = String(data.submittedAt || new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' })).trim();
    const source = String(data.source || 'Website Consultation Form').trim();

    // Server-side validation
    if (fullName.length < 2 || !/^\+?91[\s-]?[6-9]\d{9}$/.test(mobileNumber.replace(/[^\d+]/g, '')) && !/^[6-9]\d{9}$/.test(mobileNumber.replace(/\D/g, ''))) {
      return jsonResponse({ ok: false, error: 'Invalid name or Indian mobile number.' });
    }

    if (!experience || !service) {
      return jsonResponse({ ok: false, error: 'Missing required experience or service selection.' });
    }

    sheet.appendRow([
      submittedAt,
      fullName,
      "'" + mobileNumber, // Prefix apostrophe so Sheets keeps leading +91 as text
      experience,
      service,
      message,
      source
    ]);

    return jsonResponse({
      ok: true,
      message: 'Lead recorded successfully.',
      row: sheet.getLastRow()
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: err && err.message ? err.message : 'Unexpected server error.' });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function doGet() {
  return jsonResponse({ ok: true, status: 'Apex Market Advisory Lead Endpoint Active' });
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

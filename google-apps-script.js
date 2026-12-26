const SHEET_NAME = 'Website Enquiries';
const HEADERS = [
  'Timestamp',
  'Full Name',
  'Country Code',
  'Mobile Number',
  'Full Phone',
  'Trading Experience',
  'Interested Service',
  'Message / Query',
  'Consent',
  'Source',
  'Status'
];

function cleanText(value) {
  const s = String(value == null ? '' : value).replace(/\r\n?/g, '\n').trim();
  if (!s) return '';
  return /^[=+\-@\t]/.test(s) ? "'" + s : s;
}

function asText(value) {
  const s = String(value == null ? '' : value).trim();
  return s ? "'" + s : '';
}

function parsePayload(e) {
  if (e && e.postData && e.postData.contents) {
    const raw = String(e.postData.contents).trim();
    if (raw.charAt(0) === '{') return JSON.parse(raw);
  }
  return (e && e.parameter) ? e.parameter : {};
}

function getTargetSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const byName = ss.getSheetByName(SHEET_NAME);
  if (byName) return byName;

  // Match an existing tab (e.g. "Sheet1") whose Row 1 starts with Timestamp | Full Name
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    const sh = sheets[i];
    if (sh.getLastRow() >= 1 && sh.getLastColumn() >= 2) {
      const row1 = sh.getRange(1, 1, 1, 2).getValues()[0]
        .map(v => String(v || '').trim().toLowerCase());
      if (row1[0] === 'timestamp' && row1[1] === 'full name') return sh;
    }
  }

  const created = ss.insertSheet(SHEET_NAME);
  created.appendRow(HEADERS);
  created.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  created.setFrozenRows(1);
  return created;
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return jsonOut({
    ok: true,
    success: true,
    status: 'Apex Market Advisory Enquiry Endpoint Active'
  });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const d = parsePayload(e);

    const fullName = String(d.full_name || d.fullName || '').trim();
    const rawCode = String(d.country_code || d.countryCode || '+91').trim();
    const countryCode = rawCode.charAt(0) === '+' ? rawCode : '+' + rawCode.replace(/\D/g, '');
    const mobile = String(d.mobile_number || d.mobileNumber || '').replace(/\D/g, '');
    const fullPhone = String(d.full_phone || d.fullPhone || (countryCode + ' ' + mobile)).trim();
    const experience = String(d.trading_experience || d.experience || '').trim();
    const service = String(d.interested_service || d.service || '').trim();
    const message = String(d.message || d.query || '').trim();
    const consentRaw = String(d.consent == null ? '' : d.consent).trim().toLowerCase();
    const consent = (d.consent === true || consentRaw === 'true' || consentRaw === 'yes' || consentRaw === '1' || consentRaw === 'on') ? 'Yes' : 'No';
    const source = String(d.source || 'trading-agency-website').trim() || 'trading-agency-website';

    if (fullName.length < 2) {
      return jsonOut({ ok: false, success: false, error: 'Full Name is required.' });
    }
    if (!mobile || mobile.length < 6 || mobile.length > 15) {
      return jsonOut({ ok: false, success: false, error: 'Valid Mobile Number is required.' });
    }
    if (!experience || !service) {
      return jsonOut({ ok: false, success: false, error: 'Trading Experience and Interested Service are required.' });
    }
    if (consent !== 'Yes') {
      return jsonOut({ ok: false, success: false, error: 'Consent is required.' });
    }

    const timestamp = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss') + ' IST';
    const sheet = getTargetSheet();

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    }

    sheet.appendRow([
      timestamp,
      cleanText(fullName),
      asText(countryCode),
      asText(mobile),
      asText(fullPhone),
      cleanText(experience),
      cleanText(service),
      cleanText(message),
      consent,
      cleanText(source),
      'New Lead'
    ]);

    return jsonOut({
      ok: true,
      success: true,
      message: 'Enquiry recorded successfully.',
      sheet: sheet.getName(),
      row: sheet.getLastRow(),
      timestamp: timestamp
    });
  } catch (err) {
    return jsonOut({
      ok: false,
      success: false,
      error: err && err.message ? err.message : 'Unexpected server error.'
    });
  } finally {
    try { lock.releaseLock(); } catch (_) { }
  }
}

/**
 * Guest to Member State Machine — Citizens for Better Communicators (#654714)
 *
 * Bound to the "Guest Member Application" spreadsheet, owned by
 * cbc.toastmasters@gmail.com, so all mail sends from the club account.
 * Front end: member-app.html on GitHub Pages (dho-tm/cbc).
 *
 * Flow: email code -> application -> applicant/treasurer/VPM emails ->
 * officer confirmation links -> daily reminder/follow-up state machine.
 * All email is plain text with at most one main link (deliverability).
 *
 * One-time setup in the Apps Script editor (as the club account):
 *   1. Run setup() once — creates the Applications sheet + headers.
 *   2. Run setupDailyTrigger() once — daily 9 AM state-machine run.
 *   3. Deploy as Web app: execute as Me, access Anyone. Put the deployment
 *      URL into API_URL in member-app.html before publishing the page.
 */

// ============================== CONFIG ==============================
// Decisions Derrick can flip here; defaults are the Dec 27, 2026 proposals.
const CONFIG = {
  CLUB_NAME: 'Citizens for Better Communicators',
  CLUB_SHORT: 'CBC',
  PAGE_URL: 'https://dho-tm.github.io/cbc/member-app.html',
  CLUB_WEBSITE: 'https://654714.toastmastersclubs.org/',
  ZELLE_EMAIL: 'cbc.toastmasters@gmail.com',
  WHATSAPP_LINK: 'https://chat.whatsapp.com/E9SR3h6PYun2cnS06aA6tI',
  TREASURER_EMAIL: 'treasurer-654714@toastmastersclubs.org',
  VPM_EMAIL: 'vpm-654714@toastmastersclubs.org',
  PRESIDENT_EMAIL: 'president-654714@toastmastersclubs.org',
  SENDER_NAME: 'CBC Toastmasters',

  // TI new-member fee is $25 since Oct 1, 2025; legacy form's $20 is outdated.
  NEW_MEMBER_FEE: 25,

  // Starting-month choices (Derrick, Dec 27): this month or next month
  // only. Default is current month, or next month after day 20.
  START_MONTHS_AHEAD: 1,

  // Payment: treasurer reminded every 7 days and asked to ask the
  // applicant to pay (Derrick, Dec 27 — no automated applicant payment
  // reminders); unconfirmed at day 30 the application times out.
  PAYMENT_QUIT_DAYS: 30,
  APPLICANT_PAYMENT_REMINDERS: false,

  // VPM steps (TM Int / FTH Entered): reminder every 7 days until done
  // or quit, no more than 30 days (Derrick, Dec 27). The 30-day clock
  // starts at the later of submission and the starting month, because
  // Toastmasters International will not accept a next-month start until
  // that month arrives.
  VPM_REMINDER_EVERY_DAYS: 7,
  VPM_QUIT_DAYS: 30,

  // Repeat applications (Derrick, Dec 27): after email verification,
  // prefill from the person's previous application; submitting edits
  // the same row instead of creating a new one.

  CODE_TTL_SECONDS: 15 * 60,
  CODE_MAX_ATTEMPTS: 5,
  CODE_RESEND_SECONDS: 60,
  VERIFY_TOKEN_TTL_SECONDS: 60 * 60,
  CONFIRM_TOKEN_TTL_DAYS: 90,
  MIN_EMAIL_QUOTA: 10
};

// Prorated fees by starting month: [membership fee, club fee].
// Semiannual periods Oct-Mar and Apr-Sep (club fees page).
const FEE_TABLE = {
  1: [36, 10], 2: [24, 7], 3: [12, 3],
  4: [72, 20], 5: [60, 17], 6: [48, 13],
  7: [36, 10], 8: [24, 7], 9: [12, 3],
  10: [72, 20], 11: [60, 17], 12: [48, 13]
};

const MEMBERSHIP_TYPES = ['New', 'Dual', 'Reinstated', 'Renewing', 'Transfer'];
const GENDERS = ['Male', 'Female', 'Prefer not to say', 'Non-binary'];
const CONTACT_METHODS = ['Email', 'Phone', 'Mail'];
const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December'];

const SHEET_NAME = 'Applications';
const HEADERS = [
  'Applicant ID', 'Submitted At', 'First Name', 'Middle Name', 'Last Name',
  'Gender', 'Address', 'City', 'State', 'Country', 'Postal Code', 'Phone',
  'Email', 'Starting Month', 'Membership Type', 'Transfer Details',
  'Contact Methods', 'Amount Due',
  'submitted membership app', 'received payment', 'TM Int', 'FTH Entered',
  'first role', 'pathways primer', 'TT Ask', 'icebreaker q',
  'Overall Status', 'Payment Confirmed At', 'TM Int Confirmed At',
  'FTH Confirmed At', 'All Complete At',
  'Last Treasurer Reminder At', 'Last VPM Reminder At',
  'Quit At', 'Quit Step', 'Last Updated At'
];
const COL = {};
HEADERS.forEach(function (h, i) { COL[h] = i; });

// ============================== SETUP ==============================

function setup() {
  const sheet = getSheet_();
  Logger.log('Applications sheet ready: ' + sheet.getName());
}

function setupDailyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'runDailyStateMachine') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('runDailyStateMachine')
    .timeBased().everyDays(1).atHour(9)
    .inTimezone('America/Los_Angeles').create();
  Logger.log('Daily 9 AM America/Los_Angeles trigger installed.');
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setFontWeight('bold').setBackground('#EFEFEF');
    sheet.setFrozenRows(1);
  }
  // Keep "January 2027", postal codes, and phone numbers as text.
  ['Starting Month', 'Postal Code', 'Phone'].forEach(function (header) {
    sheet.getRange(2, COL[header] + 1, sheet.getMaxRows() - 1, 1)
      .setNumberFormat('@');
  });
  return sheet;
}

// ============================== WEB API ==============================

function doGet() {
  return json_({ ok: true, app: 'CBC Guest to Member', version: 1 });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    switch (body.action) {
      case 'requestCode': return json_(requestCode_(body));
      case 'verifyCode': return json_(verifyCode_(body));
      case 'submitApplication': return json_(submitApplication_(body));
      case 'getStatus': return json_(getStatus_(body));
      case 'confirmStep': return json_(confirmStep_(body));
      default: return json_({ success: false, error: 'Unknown action.' });
    }
  } catch (err) {
    Logger.log('doPost error: ' + err + '\n' + (err.stack || ''));
    return json_({ success: false, error: 'Something went wrong. Please try again.' });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ====================== EMAIL VERIFICATION ======================

function requestCode_(body) {
  const email = normalizeEmail_(body.email);
  if (!isValidEmail_(email)) {
    return { success: false, error: 'Please enter a valid email address.' };
  }
  if (quotaRemaining_() < CONFIG.MIN_EMAIL_QUOTA) {
    return { success: false, error: 'Email capacity for today is nearly used up. Please try again later.' };
  }
  const cache = CacheService.getScriptCache();
  const key = 'code_' + hashKey_(email);
  const lastKey = 'code_sent_' + hashKey_(email);
  if (cache.get(lastKey)) {
    return { success: false, error: 'A code was just sent. Please wait a minute before asking for another.' };
  }
  const code = String(Math.floor(100000 + Math.random() * 900000));
  cache.put(key, JSON.stringify({
    codeHash: hashKey_(email + '|' + code), attempts: 0
  }), CONFIG.CODE_TTL_SECONDS);
  cache.put(lastKey, '1', CONFIG.CODE_RESEND_SECONDS);
  sendPlainEmail_(email, 'Your CBC membership application code',
    'Hello,\n\n' +
    'Your confirmation code for the ' + CONFIG.CLUB_NAME +
    ' membership application is:\n\n' + code + '\n\n' +
    'Enter it on the application page within 15 minutes. ' +
    'If you did not ask for this code, you can ignore this email.\n\n' +
    CONFIG.CLUB_SHORT + ' Toastmasters');
  return { success: true };
}

function verifyCode_(body) {
  const email = normalizeEmail_(body.email);
  const code = String(body.code || '').trim();
  const cache = CacheService.getScriptCache();
  const key = 'code_' + hashKey_(email);
  const raw = cache.get(key);
  if (!raw) {
    return { success: false, error: 'That code has expired. Please ask for a new one.' };
  }
  const record = JSON.parse(raw);
  if (record.attempts >= CONFIG.CODE_MAX_ATTEMPTS) {
    cache.remove(key);
    return { success: false, error: 'Too many tries. Please ask for a new code.' };
  }
  if (hashKey_(email + '|' + code) !== record.codeHash) {
    record.attempts += 1;
    cache.put(key, JSON.stringify(record), CONFIG.CODE_TTL_SECONDS);
    return { success: false, error: 'That code does not match. Please check and try again.' };
  }
  cache.remove(key);
  const expiry = Math.floor(Date.now() / 1000) + CONFIG.VERIFY_TOKEN_TTL_SECONDS;
  return {
    success: true,
    verificationToken: signPayload_('verify|' + email + '|' + expiry),
    existingApplication: existingApplicationFor_(email)
  };
}

function checkVerificationToken_(token) {
  const payload = verifySignedPayload_(token);
  if (!payload) return null;
  const parts = payload.split('|');
  if (parts.length !== 3 || parts[0] !== 'verify') return null;
  if (Math.floor(Date.now() / 1000) > parseInt(parts[2], 10)) return null;
  return parts[1];
}

/**
 * Previous application for this email, for prefill after the code proves
 * ownership. Null when they have never applied.
 */
function existingApplicationFor_(email) {
  const rows = readRows_(getSheet_());
  for (let i = 0; i < rows.length; i++) {
    if (normalizeEmail_(rows[i][COL['Email']]) === email) {
      const a = rowToApplicant_(rows[i]);
      a.submittedAt = rows[i][COL['Submitted At']];
      a.overallStatus = rows[i][COL['Overall Status']];
      return a;
    }
  }
  return null;
}

// ====================== FEE CALCULATION ======================

/** startingMonth is 'YYYY-MM'. Returns breakdown or null if invalid. */
function calculateFee_(startingMonth, membershipType) {
  const m = /^(\d{4})-(\d{2})$/.exec(String(startingMonth || ''));
  if (!m) return null;
  const month = parseInt(m[2], 10);
  const fees = FEE_TABLE[month];
  if (!fees || MEMBERSHIP_TYPES.indexOf(membershipType) === -1) return null;
  const membershipFee = fees[0];
  const clubFee = fees[1];
  let newMemberFee = 0;
  let total;
  if (membershipType === 'Transfer') {
    total = clubFee;
  } else if (membershipType === 'New') {
    newMemberFee = CONFIG.NEW_MEMBER_FEE;
    total = membershipFee + clubFee + newMemberFee;
  } else {
    total = membershipFee + clubFee;
  }
  return {
    membershipFee: membershipFee, clubFee: clubFee,
    newMemberFee: newMemberFee, total: total,
    startingMonthLabel: MONTH_NAMES[month - 1] + ' ' + m[1]
  };
}

/** Current year-month in Pacific time, as [year, month1to12]. */
function pacificYearMonth_(date) {
  const s = Utilities.formatDate(date || new Date(),
    'America/Los_Angeles', 'yyyy-MM');
  const parts = s.split('-');
  return [parseInt(parts[0], 10), parseInt(parts[1], 10)];
}

function isAllowedStartingMonth_(startingMonth) {
  const m = /^(\d{4})-(\d{2})$/.exec(String(startingMonth || ''));
  if (!m) return false;
  const target = parseInt(m[1], 10) * 12 + parseInt(m[2], 10);
  const now = pacificYearMonth_();
  const current = now[0] * 12 + now[1];
  return target >= current && target <= current + CONFIG.START_MONTHS_AHEAD;
}

// ==================== MANUAL ENTRY (SHEET MENU) ====================

/** Adds the CBC Membership menu when the spreadsheet opens. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('CBC Membership')
    .addItem('Manual entry…', 'showManualEntry')
    .addToUi();
}

function showManualEntry() {
  const html = HtmlService.createHtmlOutputFromFile('ManualEntry')
    .setWidth(560).setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, 'Manual member entry');
}

/**
 * Called only from the manual-entry dialog by someone with access to
 * the spreadsheet (google.script.run). Not routed in doPost, so the
 * public web API cannot reach it. Skips email verification.
 */
function manualSubmitApplication(body) {
  return submitApplication_(body || {}, body && body.email);
}

// ====================== SUBMISSION ======================

function submitApplication_(body, manualEmail) {
  const email = manualEmail
    ? normalizeEmail_(manualEmail)
    : checkVerificationToken_(body.verificationToken);
  if (!email || !isValidEmail_(email)) {
    return { success: false, error: manualEmail
      ? 'Please enter a valid email address.'
      : 'Your email confirmation has expired. Please confirm your email again.' };
  }
  const f = {
    firstName: clean_(body.firstName, 60),
    middleName: clean_(body.middleName, 60),
    lastName: clean_(body.lastName, 60),
    gender: clean_(body.gender, 30),
    address: clean_(body.address, 160),
    city: clean_(body.city, 80),
    state: clean_(body.state, 80),
    country: clean_(body.country, 80),
    postalCode: clean_(body.postalCode, 20),
    phone: clean_(body.phone, 30),
    startingMonth: clean_(body.startingMonth, 7),
    membershipType: clean_(body.membershipType, 20),
    transferDetails: clean_(body.transferDetails, 500)
  };
  const contactMethods = (Array.isArray(body.contactMethods)
    ? body.contactMethods : [])
    .filter(function (c) { return CONTACT_METHODS.indexOf(c) !== -1; });

  const required = ['firstName', 'lastName', 'address', 'city', 'state',
    'country', 'postalCode', 'phone'];
  for (let i = 0; i < required.length; i++) {
    if (!f[required[i]]) {
      return { success: false, error: 'Please fill in every required field.' };
    }
  }
  if (f.gender && GENDERS.indexOf(f.gender) === -1) f.gender = '';
  if (body.agree !== true) {
    return { success: false, error: 'Please confirm you have read the Toastmaster\'s Promise and Member\'s Agreement.' };
  }
  if (f.membershipType === 'Transfer' && !f.transferDetails) {
    return { success: false, error: 'For a transfer, please list your previous club name, club number, and member number.' };
  }
  if (!isAllowedStartingMonth_(f.startingMonth)) {
    return { success: false, error: 'Please pick a starting month from the choices shown.' };
  }
  const fee = calculateFee_(f.startingMonth, f.membershipType);
  if (!fee) {
    return { success: false, error: 'Please pick a membership type.' };
  }
  if (quotaRemaining_() < CONFIG.MIN_EMAIL_QUOTA) {
    return { success: false, error: 'Email capacity for today is nearly used up. Please try again later.' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getSheet_();
    const rows = readRows_(sheet);
    let existingIndex = -1;
    for (let i = 0; i < rows.length; i++) {
      if (normalizeEmail_(rows[i][COL['Email']]) === email) {
        existingIndex = i;
        break;
      }
    }
    const now = new Date();
    const isUpdate = existingIndex !== -1;
    const row = isUpdate ? rows[existingIndex].slice()
      : new Array(HEADERS.length).fill('');
    const applicantId = isUpdate ? row[COL['Applicant ID']]
      : 'APP_' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    const previousStatus = isUpdate ? row[COL['Overall Status']] : '';
    if (!isUpdate) {
      row[COL['Applicant ID']] = applicantId;
      row[COL['Submitted At']] = now.toISOString();
    }
    row[COL['First Name']] = f.firstName;
    row[COL['Middle Name']] = f.middleName;
    row[COL['Last Name']] = f.lastName;
    row[COL['Gender']] = f.gender;
    row[COL['Address']] = f.address;
    row[COL['City']] = f.city;
    row[COL['State']] = f.state;
    row[COL['Country']] = f.country;
    row[COL['Postal Code']] = f.postalCode;
    row[COL['Phone']] = f.phone;
    row[COL['Email']] = email;
    row[COL['Starting Month']] = fee.startingMonthLabel;
    row[COL['Membership Type']] = f.membershipType;
    row[COL['Transfer Details']] = f.transferDetails;
    row[COL['Contact Methods']] = contactMethods.join(', ');
    row[COL['Amount Due']] = fee.total;
    row[COL['submitted membership app']] = true;
    row[COL['Last Updated At']] = now.toISOString();
    if (!isUpdate) {
      row[COL['Overall Status']] = 'In progress';
      sheet.appendRow(row);
    } else {
      // Same row, edited. A quit application reactivates (quit steps go
      // back to pending); a completed one starts a fresh cycle (all
      // steps reset); an in-progress one keeps its confirmed steps.
      if (previousStatus === 'Quit' || previousStatus === 'Timeout') {
        ['received payment', 'TM Int', 'FTH Entered'].forEach(function (col) {
          if (row[COL[col]] === 'quit' ||
              row[COL[col]] === 'timeout') row[COL[col]] = '';
        });
        row[COL['Quit At']] = '';
        row[COL['Quit Step']] = '';
        row[COL['Last Treasurer Reminder At']] = '';
        row[COL['Last VPM Reminder At']] = '';
        row[COL['Submitted At']] = now.toISOString();
        row[COL['Overall Status']] = 'In progress';
      } else if (previousStatus === 'Complete') {
        ['received payment', 'TM Int', 'FTH Entered', 'first role',
         'pathways primer', 'TT Ask', 'icebreaker q',
         'Payment Confirmed At', 'TM Int Confirmed At',
         'FTH Confirmed At', 'All Complete At',
         'Last Treasurer Reminder At', 'Last VPM Reminder At'
        ].forEach(function (col) { row[COL[col]] = ''; });
        row[COL['Submitted At']] = now.toISOString();
        row[COL['Overall Status']] = 'In progress';
      }
      sheet.getRange(existingIndex + 2, 1, 1, HEADERS.length)
        .setValues([row]);
    }

    // Emails go out after the row is saved; a mail failure must not lose
    // the application. Daily reminders re-drive officer steps regardless.
    const applicant = rowToApplicant_(row);
    applicant.isUpdate = isUpdate;
    safeSend_(function () { sendApplicantEmail_(applicant, fee); });
    safeSend_(function () { sendTreasurerEmail_(applicant, false); });
    safeSend_(function () { sendVpmEmail_(applicant, false); });

    return {
      success: true, applicantId: applicantId, isUpdate: isUpdate,
      amountDue: fee.total, breakdown: fee,
      startingMonthLabel: fee.startingMonthLabel,
      zelleEmail: CONFIG.ZELLE_EMAIL, whatsappLink: CONFIG.WHATSAPP_LINK
    };
  } finally {
    lock.releaseLock();
  }
}

// ====================== OFFICER CONFIRMATION ======================

function makeConfirmToken_(applicantId, scope) {
  const expiry = Math.floor(Date.now() / 1000) +
    CONFIG.CONFIRM_TOKEN_TTL_DAYS * 24 * 60 * 60;
  return signPayload_('confirm|' + applicantId + '|' + scope + '|' + expiry);
}

function checkConfirmToken_(token) {
  const payload = verifySignedPayload_(token);
  if (!payload) return null;
  const parts = payload.split('|');
  if (parts.length !== 4 || parts[0] !== 'confirm') return null;
  if (Math.floor(Date.now() / 1000) > parseInt(parts[3], 10)) return null;
  if (parts[2] !== 'payment' && parts[2] !== 'vpm') return null;
  return { applicantId: parts[1], scope: parts[2] };
}

function confirmLink_(applicantId, scope) {
  return CONFIG.PAGE_URL + '?confirm=' +
    encodeURIComponent(makeConfirmToken_(applicantId, scope));
}

function findRow_(sheet, applicantId) {
  const rows = readRows_(sheet);
  for (let i = 0; i < rows.length; i++) {
    if (rows[i][COL['Applicant ID']] === applicantId) {
      return { rowNumber: i + 2, row: rows[i] };
    }
  }
  return null;
}

function statusFor_(row, scope) {
  return {
    success: true, scope: scope,
    firstName: row[COL['First Name']],
    lastName: row[COL['Last Name']],
    startingMonth: normalizeStartingMonth_(row[COL['Starting Month']]),
    membershipType: row[COL['Membership Type']],
    amountDue: row[COL['Amount Due']],
    submittedAt: row[COL['Submitted At']],
    overallStatus: row[COL['Overall Status']],
    steps: {
      submitted: stepState_(row[COL['submitted membership app']]),
      payment: stepState_(row[COL['received payment']]),
      tmInt: stepState_(row[COL['TM Int']]),
      fth: stepState_(row[COL['FTH Entered']]),
      firstRole: stepState_(row[COL['first role']]),
      pathwaysPrimer: stepState_(row[COL['pathways primer']]),
      ttAsk: stepState_(row[COL['TT Ask']]),
      icebreaker: stepState_(row[COL['icebreaker q']])
    }
  };
}

function stepState_(value) {
  if (value === true || value === 'TRUE') return 'done';
  if (value === 'quit') return 'quit';
  if (value === 'timeout') return 'timeout';
  return 'pending';
}

function getStatus_(body) {
  const auth = checkConfirmToken_(body.token);
  if (!auth) return { success: false, error: 'This link is not valid or has expired.' };
  const found = findRow_(getSheet_(), auth.applicantId);
  if (!found) return { success: false, error: 'Application not found.' };
  return statusFor_(found.row, auth.scope);
}

function confirmStep_(body) {
  const auth = checkConfirmToken_(body.token);
  if (!auth) return { success: false, error: 'This link is not valid or has expired.' };
  const step = String(body.step || '');
  const outcome = String(body.outcome || '');
  const allowed = auth.scope === 'payment' ? ['payment'] : ['tmInt', 'fth'];
  if (allowed.indexOf(step) === -1) {
    return { success: false, error: 'This link cannot change that step.' };
  }
  if (outcome !== 'complete' && outcome !== 'quit') {
    return { success: false, error: 'Unknown outcome.' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getSheet_();
    const found = findRow_(sheet, auth.applicantId);
    if (!found) return { success: false, error: 'Application not found.' };
    const row = found.row;
    // Quit is final (reapply to restart). Timeout only stops the
    // reminders: an officer can still confirm a late step, which
    // revives the application with a fresh 30-day clock.
    if (row[COL['Overall Status']] === 'Quit') {
      return statusFor_(row, auth.scope);
    }
    const now = new Date().toISOString();
    const stepColumn = { payment: 'received payment', tmInt: 'TM Int', fth: 'FTH Entered' }[step];
    const timeColumn = { payment: 'Payment Confirmed At', tmInt: 'TM Int Confirmed At', fth: 'FTH Confirmed At' }[step];

    if (outcome === 'quit') {
      // Mark this step quit; from the VPM page also quit the other
      // still-pending VPM step so the record reads clearly.
      setCell_(sheet, found.rowNumber, stepColumn, 'quit');
      row[COL[stepColumn]] = 'quit';
      if (auth.scope === 'vpm') {
        ['TM Int', 'FTH Entered'].forEach(function (col) {
          if (stepState_(row[COL[col]]) === 'pending') {
            setCell_(sheet, found.rowNumber, col, 'quit');
            row[COL[col]] = 'quit';
          }
        });
      }
      setCell_(sheet, found.rowNumber, 'Overall Status', 'Quit');
      setCell_(sheet, found.rowNumber, 'Quit At', now);
      setCell_(sheet, found.rowNumber, 'Quit Step', step);
      row[COL['Overall Status']] = 'Quit';
      return statusFor_(row, auth.scope);
    }

    if (row[COL['Overall Status']] === 'Timeout') {
      ['received payment', 'TM Int', 'FTH Entered'].forEach(function (col) {
        if (row[COL[col]] === 'timeout') {
          setCell_(sheet, found.rowNumber, col, '');
          row[COL[col]] = '';
        }
      });
      setCell_(sheet, found.rowNumber, 'Overall Status', 'In progress');
      setCell_(sheet, found.rowNumber, 'Quit At', '');
      setCell_(sheet, found.rowNumber, 'Quit Step', '');
      setCell_(sheet, found.rowNumber, 'Submitted At', now);
      setCell_(sheet, found.rowNumber, 'Last Treasurer Reminder At', '');
      setCell_(sheet, found.rowNumber, 'Last VPM Reminder At', '');
      row[COL['Overall Status']] = 'In progress';
    }
    if (stepState_(row[COL[stepColumn]]) !== 'done') {
      setCell_(sheet, found.rowNumber, stepColumn, true);
      setCell_(sheet, found.rowNumber, timeColumn, now);
      row[COL[stepColumn]] = true;
    }
    if (stepState_(row[COL['received payment']]) === 'done' &&
        stepState_(row[COL['TM Int']]) === 'done' &&
        stepState_(row[COL['FTH Entered']]) === 'done' &&
        row[COL['Overall Status']] !== 'Complete') {
      setCell_(sheet, found.rowNumber, 'Overall Status', 'Complete');
      if (!row[COL['All Complete At']]) {
        setCell_(sheet, found.rowNumber, 'All Complete At', now);
      }
      row[COL['Overall Status']] = 'Complete';
    }
    return statusFor_(row, auth.scope);
  } finally {
    lock.releaseLock();
  }
}



/**
 * Sheets parses "January 2027" into a Date cell, so normalize any
 * Date / ISO string back to the "Month YYYY" label.
 */
function normalizeStartingMonth_(value) {
  if (Object.prototype.toString.call(value) === '[object Date]') {
    return MONTH_NAMES[value.getMonth()] + ' ' + value.getFullYear();
  }
  const iso = /^(\d{4})-(\d{2})/.exec(String(value || ''));
  if (iso) return MONTH_NAMES[parseInt(iso[2], 10) - 1] + ' ' + iso[1];
  return String(value || '');
}

/** First day of the applicant's starting month (label like 'January 2027'). */
function startingMonthStart_(startingMonthLabel) {
  const m = /^([A-Za-z]+) (\d{4})$/
    .exec(normalizeStartingMonth_(startingMonthLabel));
  if (!m) return null;
  const month = MONTH_NAMES.indexOf(m[1]);
  if (month === -1) return null;
  return new Date(parseInt(m[2], 10), month, 1);
}

/** True when the starting month is the current Pacific month or earlier. */
function startingMonthArrived_(startingMonthLabel) {
  const start = startingMonthStart_(startingMonthLabel);
  if (!start) return true;
  const now = pacificYearMonth_();
  const current = now[0] * 12 + (now[1] - 1);
  const target = start.getFullYear() * 12 + start.getMonth();
  return target <= current;
}

/** Membership-type-specific Toastmasters International instructions. */
function tmInstructions_(a) {
  const lookUp = 'Before submitting, please look them up in the ' +
    'Toastmasters International system by name and email. Applicants ' +
    'sometimes forget they were a Toastmaster years ago and may still ' +
    'be in the system; if you find an existing record, use it instead ' +
    'of creating a duplicate. You enter the membership type in ' +
    'Toastmasters International, so if the correct type differs from ' +
    'what they applied as, the amount due may change; let the Treasurer ' +
    'know so they can refund or collect the difference.\n';
  switch (a.membershipType) {
    case 'New':
      return lookUp + 'If there is no existing record, submit a new ' +
        'member application for them.\n';
    case 'Dual':
      return lookUp + 'Add CBC as their second (dual) club on their ' +
        'existing record.\n';
    case 'Reinstated':
      return lookUp + 'Reinstate their existing membership with CBC.\n';
    case 'Renewing':
      return lookUp + 'Renew their existing membership with CBC.\n';
    case 'Transfer':
      return lookUp + 'Transfer their membership to CBC from their ' +
        'previous club (details below).\n';
    default:
      return lookUp;
  }
}

// ====================== DAILY STATE MACHINE ======================

function runDailyStateMachine() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    const sheet = getSheet_();
    const rows = readRows_(sheet);
    const now = new Date();
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      const rowNumber = i + 2;
      const status = row[COL['Overall Status']];
      if (status === 'Quit' || status === 'Timeout') continue;
      const applicant = rowToApplicant_(row);
      const submittedAt = parseDate_(row[COL['Submitted At']]);
      if (!submittedAt) continue;
      const ageDays = Math.floor((now - submittedAt) / 86400000);

      if (status === 'In progress') {
        const paymentPending =
          stepState_(row[COL['received payment']]) === 'pending';
        const vpmPending =
          stepState_(row[COL['TM Int']]) === 'pending' ||
          stepState_(row[COL['FTH Entered']]) === 'pending';

        if (paymentPending && ageDays >= CONFIG.PAYMENT_QUIT_DAYS) {
          setCell_(sheet, rowNumber, 'received payment', 'timeout');
          setCell_(sheet, rowNumber, 'Overall Status', 'Timeout');
          setCell_(sheet, rowNumber, 'Quit At', now.toISOString());
          setCell_(sheet, rowNumber, 'Quit Step', 'payment-timeout');
          safeSend_(function () { sendPaymentTimeoutEmail_(applicant); });
          continue;
        }
        const vpmStart = startingMonthStart_(row[COL['Starting Month']]);
        const vpmClockStart = vpmStart && vpmStart > submittedAt
          ? vpmStart : submittedAt;
        const vpmAgeDays = Math.floor((now - vpmClockStart) / 86400000);
        if (CONFIG.VPM_QUIT_DAYS > 0 && vpmPending &&
            vpmAgeDays >= CONFIG.VPM_QUIT_DAYS) {
          ['TM Int', 'FTH Entered'].forEach(function (col) {
            if (stepState_(row[COL[col]]) === 'pending') {
              setCell_(sheet, rowNumber, col, 'timeout');
            }
          });
          setCell_(sheet, rowNumber, 'Overall Status', 'Timeout');
          setCell_(sheet, rowNumber, 'Quit At', now.toISOString());
          setCell_(sheet, rowNumber, 'Quit Step', 'vpm-timeout');
          continue;
        }
        if (paymentPending && ageDays >= 7 &&
            daysSince_(row[COL['Last Treasurer Reminder At']], now) >= 7) {
          if (safeSend_(function () { sendTreasurerEmail_(applicant, true); })) {
            setCell_(sheet, rowNumber, 'Last Treasurer Reminder At',
              now.toISOString());
          }
          if (CONFIG.APPLICANT_PAYMENT_REMINDERS) {
            safeSend_(function () { sendApplicantPaymentReminder_(applicant); });
          }
        }
        if (vpmPending && vpmAgeDays >= CONFIG.VPM_REMINDER_EVERY_DAYS &&
            daysSince_(row[COL['Last VPM Reminder At']], now) >=
              CONFIG.VPM_REMINDER_EVERY_DAYS) {
          if (safeSend_(function () { sendVpmEmail_(applicant, true); })) {
            setCell_(sheet, rowNumber, 'Last VPM Reminder At',
              now.toISOString());
          }
        }
      }

      if (status === 'Complete') {
        sendDueFollowUp_(sheet, rowNumber, row, applicant, now);
      }
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * Weekly member follow-ups anchored to All Complete At:
 * +7 first role, +14 pathways primer, +21 TT Ask, +28 icebreaker q.
 * Sends at most one per applicant per day (earliest unsent due), and
 * marks its column TRUE only after the email actually sends.
 */
function sendDueFollowUp_(sheet, rowNumber, row, applicant, now) {
  const anchor = parseDate_(row[COL['All Complete At']]);
  if (!anchor) return;
  const ageDays = Math.floor((now - anchor) / 86400000);
  const plan = [
    { due: 7, column: 'first role', send: sendFirstRoleEmail_ },
    { due: 14, column: 'pathways primer', send: sendPathwaysEmail_ },
    { due: 21, column: 'TT Ask', send: sendTableTopicsEmail_ },
    { due: 28, column: 'icebreaker q', send: sendIcebreakerEmail_ }
  ];
  for (let i = 0; i < plan.length; i++) {
    if (stepState_(row[COL[plan[i].column]]) === 'pending' &&
        ageDays >= plan[i].due) {
      const sendFn = plan[i].send;
      if (safeSend_(function () { sendFn(applicant); })) {
        setCell_(sheet, rowNumber, plan[i].column, true);
      }
      return;
    }
  }
}


/**
 * Officer email, with a mock-test override. Script Properties
 * MOCK_TREASURER_EMAIL / MOCK_VPM_EMAIL / MOCK_PRESIDENT_EMAIL redirect
 * officer mail during testing, but ONLY to addresses containing
 * "+mock" (Derrick, Dec 27: test with cbc.toastmasters+mock...@gmail.com
 * so real officers never get test mail). Any other override value is
 * ignored, so a stale property can never silently redirect real mail.
 */
function officerEmail_(role) {
  const override = PropertiesService.getScriptProperties()
    .getProperty('MOCK_' + role + '_EMAIL');
  if (override && override.indexOf('+mock') !== -1) return override;
  return CONFIG[role + '_EMAIL'];
}

/** Run once in the editor before mock testing. */
function setupMockOfficers() {
  PropertiesService.getScriptProperties().setProperties({
    MOCK_TREASURER_EMAIL: 'cbc.toastmasters+mocktreasurer@gmail.com',
    MOCK_VPM_EMAIL: 'cbc.toastmasters+mockvpm@gmail.com',
    MOCK_PRESIDENT_EMAIL: 'cbc.toastmasters+mockpres@gmail.com'
  });
  Logger.log('Mock officer override ON: ' + officerEmail_('TREASURER') +
    ', ' + officerEmail_('VPM') + ', cc ' + officerEmail_('PRESIDENT'));
}

/** Run once in the editor after mock testing, before real applicants. */
function clearMockOfficers() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('MOCK_TREASURER_EMAIL');
  props.deleteProperty('MOCK_VPM_EMAIL');
  props.deleteProperty('MOCK_PRESIDENT_EMAIL');
  Logger.log('Mock officer override OFF: ' + officerEmail_('TREASURER') +
    ', ' + officerEmail_('VPM') + ', cc ' + officerEmail_('PRESIDENT'));
}

// ====================== EMAILS (PLAIN TEXT) ======================

function sendApplicantEmail_(a, fee) {
  const breakdown = feeLines_(fee);
  sendPlainEmail_(a.email,
    'CBC Member Application for: ' + a.firstName +
      (a.isUpdate ? ' — updated, next steps' : ' — next steps'),
    'Hello ' + a.firstName + ',\n\n' +
    'Thank you for applying to join ' + CONFIG.CLUB_NAME + ' Toastmasters. ' +
    'We have received your application to start in ' +
    a.startingMonth + ' as a ' + a.membershipType + ' member.\n\n' +
    'Your total is $' + a.amountDue + ':\n' + breakdown + '\n' +
    'Please send payment by Zelle to ' + CONFIG.ZELLE_EMAIL +
    ' and put your full name and "CBC membership" in the memo, especially ' +
    'if the payment comes from a differently named account. Cash or check ' +
    'to the Treasurer also works.\n\n' +
    'Join our WhatsApp group so you can ask us anything between meetings:\n' +
    CONFIG.WHATSAPP_LINK + '\n\n' +
    'What happens next: our VP Membership will submit your application to ' +
    'Toastmasters International and add you to the club website.' +
    (startingMonthArrived_(a.startingMonth) ? ' ' :
      ' Because you chose to start next month, the Toastmasters ' +
      'International submission will happen when ' + a.startingMonth +
      ' arrives. ') + 'Watch ' +
    'your email (including junk) for account setup messages, and click ' +
    'the accept link in the club website email as soon as it arrives.\n\n' +
    'Questions? Just reply to this email.\n\n' +
    CONFIG.CLUB_SHORT + ' Toastmasters',
    // Replies go to the President (Derrick, Dec 27), not the club inbox.
    { replyTo: officerEmail_('PRESIDENT') });
}

function feeLines_(fee) {
  if (!fee) return '';
  let lines = '';
  if (fee.membershipFee) lines += '- Prorated membership fee: $' + fee.membershipFee + '\n';
  lines += '- Prorated club fee: $' + fee.clubFee + '\n';
  if (fee.newMemberFee) lines += '- New member fee: $' + fee.newMemberFee + '\n';
  return lines;
}

function sendTreasurerEmail_(a, isReminder) {
  const subject = (isReminder ? 'Reminder: payment check for '
    : a.isUpdate ? 'Updated CBC application — payment check for '
    : 'Payment check for new CBC applicant ') +
    a.firstName + ' ' + a.lastName;
  sendPlainEmail_(officerEmail_('TREASURER'), subject,
    'Hello Treasurer,\n\n' +
    a.firstName + ' ' + a.lastName + ' submitted a CBC membership ' +
    'application (starting ' + a.startingMonth + ', ' + a.membershipType +
    ' member). The amount due is $' + a.amountDue + '.\n\n' +
    'Please check whether their payment has arrived.\n\n' +
    'If payment has arrived, please confirm it here:\n' +
    confirmLink_(a.applicantId, 'payment') + '\n\n' +
    'If it has not arrived, please request payment from the applicant:\n' +
    '( ' + a.email + (a.phone ? ' / ' + a.phone : '') + ' )\n\n' +
    'An example note:\n' +
    '"Hello ' + a.firstName + ', this is the CBC Treasurer.\n' +
    'We received your membership application; your total is $' +
    a.amountDue + ' by Zelle to ' + CONFIG.ZELLE_EMAIL +
    '. Please let us know once you have sent it."\n\n' +
    'If the member has decided not to go forward, the same link lets ' +
    'you mark that instead. Unconfirmed applications are closed after ' +
    CONFIG.PAYMENT_QUIT_DAYS + ' days.\n\n' +
    CONFIG.CLUB_SHORT + ' Toastmasters',
    { cc: officerEmail_('PRESIDENT') });
}

function sendVpmEmail_(a, isReminder) {
  const subject = (isReminder ? 'Reminder: new CBC member setup for '
    : a.isUpdate ? 'Updated CBC application — member setup for '
    : 'New CBC member setup: ') +
    a.firstName + ' ' + a.lastName;
  sendPlainEmail_(officerEmail_('VPM'), subject,
    'Hello VP Membership,\n\n' +
    a.firstName + ' ' + a.lastName + ' submitted a CBC membership ' +
    'application (starting ' + a.startingMonth + ', ' + a.membershipType +
    ' member, amount due $' + a.amountDue + ').\n\n' +
    'Please complete these two steps:\n\n' +
    '1. Submit the application to Toastmasters International at ' +
    'toastmasters.org (Club Central).\n' + tmInstructions_(a) +
    '\n2. Enter them into the CBC club website: ' + CONFIG.CLUB_WEBSITE + '\n\n' +
    'Application details:\n' + applicationDetails_(a) + '\n' +
    'When each step is done, confirm it here (the page shows the ' +
    'applicant\'s full status):\n' +
    confirmLink_(a.applicantId, 'vpm') + '\n\n' +
    'If the member has decided not to go forward, the same link lets ' +
    'you mark that instead. You will get a reminder every ' +
    CONFIG.VPM_REMINDER_EVERY_DAYS + ' days until both steps are confirmed.\n\n' +
    CONFIG.CLUB_SHORT + ' Toastmasters',
    { cc: officerEmail_('PRESIDENT') });
}

function applicationDetails_(a) {
  const lines = [
    'Name: ' + [a.firstName, a.middleName, a.lastName].filter(Boolean).join(' '),
    'Email: ' + a.email,
    'Phone: ' + a.phone,
    'Address: ' + a.address + ', ' + a.city + ', ' + a.state + ' ' +
      a.postalCode + ', ' + a.country,
    'Gender: ' + (a.gender || '(not given)'),
    'Starting month: ' + a.startingMonth,
    'Membership type: ' + a.membershipType
  ];
  if (a.transferDetails) lines.push('Transfer details: ' + a.transferDetails);
  if (a.contactMethods) lines.push('Contact methods OK: ' + a.contactMethods);
  return lines.join('\n') + '\n';
}

function sendPaymentTimeoutEmail_(a) {
  sendPlainEmail_(officerEmail_('TREASURER'),
    'CBC application closed: ' + a.firstName + ' ' + a.lastName,
    'Hello Treasurer,\n\n' +
    'Payment for ' + a.firstName + ' ' + a.lastName + ' was not confirmed ' +
    'within ' + CONFIG.PAYMENT_QUIT_DAYS + ' days, so the application ' +
    'has been marked as timed out and reminders have stopped. ' +
    'That may mean they lost interest, or that payment was simply ' +
    'never confirmed. If they did pay, ' +
    'please let the VP Membership and President know so it can be reopened.\n\n' +
    CONFIG.CLUB_SHORT + ' Toastmasters',
    { cc: officerEmail_('PRESIDENT') });
}

function sendApplicantPaymentReminder_(a) {
  sendPlainEmail_(a.email,
    'A quick check on your CBC membership, ' + a.firstName,
    'Hello ' + a.firstName + ',\n\n' +
    'We are still waiting on your CBC membership payment of $' +
    a.amountDue + ' by Zelle to ' + CONFIG.ZELLE_EMAIL + ' (cash or ' +
    'check to the Treasurer also works). Please put your full name and ' +
    '"CBC membership" in the memo, and reply here once you have sent it.\n\n' +
    'Changed your mind? Just reply and let us know.\n\n' +
    CONFIG.CLUB_SHORT + ' Toastmasters');
}

function sendFirstRoleEmail_(a) {
  sendPlainEmail_(a.email,
    'Ready for your first meeting role, ' + a.firstName + '?',
    'Hello ' + a.firstName + ',\n\n' +
    'Your CBC membership is all set. A great next step is an easy meeting ' +
    'role — you can sign up on the club website agenda:\n' +
    CONFIG.CLUB_WEBSITE + '\n\n' +
    'Three friendly first roles:\n' +
    '- Timer: you keep track of how long each speaker talks and signal ' +
    'green, yellow, and red. Simple, and everyone appreciates it.\n' +
    '- Ah-Counter: you listen for filler words like "um" and "ah" and ' +
    'report what you heard at the end.\n' +
    '- Grammarian: you pick a word of the day, listen for good and ' +
    'not-so-good grammar, and share a short report.\n\n' +
    'Pick whichever sounds fun — the Toastmaster of the Day will walk ' +
    'you through it at the meeting.\n\n' +
    CONFIG.CLUB_SHORT + ' Toastmasters',
    { replyTo: officerEmail_('PRESIDENT') });
}

function sendPathwaysEmail_(a) {
  sendPlainEmail_(a.email,
    'Choosing your Pathways path, ' + a.firstName,
    'Hello ' + a.firstName + ',\n\n' +
    'Pathways is Toastmasters\' education program: a series of projects ' +
    'that build your speaking and leadership skills step by step. Your ' +
    'first project on every path is the Ice Breaker, a short speech ' +
    'about yourself.\n\n' +
    'To choose your first path, log in at toastmasters.org, open ' +
    'Pathways, and take the assessment or browse the paths. Pick the ' +
    'one that matches what you want to work on — presentation skills, ' +
    'leadership, humor, and more. There is no wrong choice; you can ' +
    'take another path later.\n\n' +
    'Start here:\nhttps://www.toastmasters.org/education/pathways\n\n' +
    'Not sure? Ask us at the next meeting and we will help you pick.\n\n' +
    CONFIG.CLUB_SHORT + ' Toastmasters',
    { replyTo: officerEmail_('PRESIDENT') });
}

function sendTableTopicsEmail_(a) {
  sendPlainEmail_(a.email,
    'Want to run Table Topics, ' + a.firstName + '?',
    'Hello ' + a.firstName + ',\n\n' +
    'Table Topics is the impromptu speaking part of our meeting, and the ' +
    'Table Topics Master runs it: you bring a handful of fun questions, ' +
    'call on members and guests to answer for 1-2 minutes each, and keep ' +
    'the energy up. It is one of the most enjoyable roles in the club, ' +
    'and a great way to get comfortable in front of the room.\n\n' +
    'Sign up for Table Topics Master on an upcoming agenda:\n' +
    CONFIG.CLUB_WEBSITE + '\n\n' +
    'Happy to help you brainstorm questions — just reply.\n\n' +
    CONFIG.CLUB_SHORT + ' Toastmasters',
    { replyTo: officerEmail_('PRESIDENT') });
}

function sendIcebreakerEmail_(a) {
  sendPlainEmail_(a.email,
    'Your Ice Breaker speech, ' + a.firstName,
    'Hello ' + a.firstName + ',\n\n' +
    'Have you given your Ice Breaker yet? It is the first speech in ' +
    'Pathways: 4-6 minutes introducing yourself to the club — where you ' +
    'are from, what you do, and what brought you to Toastmasters. It ' +
    'does not need to be perfect; it just needs to be you.\n\n' +
    'If you have not scheduled it yet, pick a date on the club website ' +
    'agenda and start sketching your story:\n' + CONFIG.CLUB_WEBSITE + '\n\n' +
    'Bring your ideas to the next meeting and chat with us about it — ' +
    'we would love to hear your story.\n\n' +
    CONFIG.CLUB_SHORT + ' Toastmasters',
    { replyTo: officerEmail_('PRESIDENT') });
}

// ====================== HELPERS ======================

function readRows_(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
}

function setCell_(sheet, rowNumber, header, value) {
  sheet.getRange(rowNumber, COL[header] + 1).setValue(value);
}

function rowToApplicant_(row) {
  return {
    applicantId: row[COL['Applicant ID']],
    firstName: row[COL['First Name']],
    middleName: row[COL['Middle Name']],
    lastName: row[COL['Last Name']],
    gender: row[COL['Gender']],
    address: row[COL['Address']],
    city: row[COL['City']],
    state: row[COL['State']],
    country: row[COL['Country']],
    postalCode: row[COL['Postal Code']],
    phone: row[COL['Phone']],
    email: row[COL['Email']],
    startingMonth: normalizeStartingMonth_(row[COL['Starting Month']]),
    membershipType: row[COL['Membership Type']],
    transferDetails: row[COL['Transfer Details']],
    contactMethods: row[COL['Contact Methods']],
    amountDue: row[COL['Amount Due']]
  };
}

function parseDate_(value) {
  if (!value) return null;
  const d = value instanceof Date ? value : new Date(value);
  return isNaN(d.getTime()) ? null : d;
}

function daysSince_(value, now) {
  const d = parseDate_(value);
  if (!d) return Infinity;
  return Math.floor((now - d) / 86400000);
}

function clean_(value, maxLen) {
  return String(value == null ? '' : value)
    .replace(/\s+/g, ' ').trim().slice(0, maxLen);
}

function normalizeEmail_(email) {
  return String(email || '').trim().toLowerCase();
}

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) && email.length <= 120;
}

function quotaRemaining_() {
  try { return MailApp.getRemainingDailyQuota(); } catch (err) { return 0; }
}

function sendPlainEmail_(to, subject, body, options) {
  const mail = {
    to: to,
    name: CONFIG.SENDER_NAME,
    subject: String(subject).replace(/[\r\n]+/g, ' ').trim(),
    body: body
  };
  if (options && options.cc) mail.cc = options.cc;
  if (options && options.replyTo) mail.replyTo = options.replyTo;
  MailApp.sendEmail(mail);
}

/** Runs a send; logs and returns false instead of throwing. */
function safeSend_(fn) {
  try {
    if (quotaRemaining_() < 1) {
      Logger.log('Mail quota exhausted; skipping send.');
      return false;
    }
    fn();
    return true;
  } catch (err) {
    Logger.log('Email send failed: ' + err);
    return false;
  }
}

// Signed tokens: base64url(payload) + '.' + base64url(HMAC-SHA256),
// keyed by a secret generated once into Script Properties.
function getOrCreateSecret_() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('SECRET_TOKEN');
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('SECRET_TOKEN', secret);
  }
  return secret;
}

function signPayload_(payload) {
  const signature = Utilities.computeHmacSha256Signature(
    payload, getOrCreateSecret_());
  return Utilities.base64EncodeWebSafe(payload) + '.' +
    Utilities.base64EncodeWebSafe(signature);
}

function verifySignedPayload_(token) {
  try {
    const parts = String(token || '').split('.');
    if (parts.length !== 2) return null;
    const payload = Utilities.newBlob(
      Utilities.base64DecodeWebSafe(parts[0])).getDataAsString();
    const expected = Utilities.base64EncodeWebSafe(
      Utilities.computeHmacSha256Signature(payload, getOrCreateSecret_()));
    return expected === parts[1] ? payload : null;
  } catch (err) {
    return null;
  }
}

function hashKey_(text) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, text)).slice(0, 40);
}

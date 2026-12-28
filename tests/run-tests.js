// Local mock test for apps-script/Code.gs — no Google services touched.
// Run: node tests/run-tests.js
'use strict';
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const vm = require('vm');

const sentMail = [];
let sheetRows = [];
const cacheStore = {};
const props = {};

const sheet = {
  getName: () => 'Applications',
  getLastRow: () => sheetRows.length,
  getMaxRows: () => 1000,
  appendRow: row => sheetRows.push(row.slice()),
  getRange: (r, c, numRows, numCols) => ({
    setFontWeight: function () { return this; },
    setNumberFormat: function () { return this; },
    setBackground: function () { return this; },
    getValues: () => sheetRows.slice(r - 1, r - 1 + numRows)
      .map(row => row.slice(c - 1, c - 1 + numCols)),
    setValue: v => { sheetRows[r - 1][c - 1] = v; },
    setValues: values => {
      values.forEach((rowVals, i) => {
        rowVals.forEach((v, j) => { sheetRows[r - 1 + i][c - 1 + j] = v; });
      });
    }
  }),
  setFrozenRows: () => {}
};

const sandbox = {
  console, Logger: { log: () => {} },
  SpreadsheetApp: {
    getActiveSpreadsheet: () => ({
      getSheetByName: () => sheet,
      insertSheet: () => sheet
    })
  },
  CacheService: {
    getScriptCache: () => ({
      get: k => (k in cacheStore ? cacheStore[k] : null),
      put: (k, v) => { cacheStore[k] = v; },
      remove: k => { delete cacheStore[k]; }
    })
  },
  PropertiesService: {
    getScriptProperties: () => ({
      getProperty: k => props[k] || null,
      setProperty: (k, v) => { props[k] = v; },
      setProperties: obj => { Object.assign(props, obj); },
      deleteProperty: k => { delete props[k]; }
    })
  },
  MailApp: {
    getRemainingDailyQuota: () => 100,
    sendEmail: mail => sentMail.push(mail)
  },
  LockService: {
    getScriptLock: () => ({
      waitLock: () => {}, tryLock: () => true, releaseLock: () => {}
    })
  },
  ScriptApp: {
    getProjectTriggers: () => [],
    deleteTrigger: () => {},
    newTrigger: () => ({
      timeBased: function () { return this; },
      everyDays: function () { return this; },
      atHour: function () { return this; },
      inTimezone: function () { return this; },
      create: () => {}
    })
  },
  ContentService: {
    MimeType: { JSON: 'json' },
    createTextOutput: text => ({
      text, setMimeType: function () { return this; }
    })
  },
  Utilities: {
    getUuid: () => crypto.randomUUID(),
    computeHmacSha256Signature: (payload, secret) =>
      crypto.createHmac('sha256', secret).update(payload).digest(),
    computeDigest: (algo, text) =>
      crypto.createHash('sha256').update(text).digest(),
    DigestAlgorithm: { SHA_256: 'sha256' },
    base64EncodeWebSafe: data =>
      Buffer.from(data).toString('base64url'),
    base64DecodeWebSafe: text => Buffer.from(text, 'base64url'),
    newBlob: bytes => ({
      getDataAsString: () => Buffer.from(bytes).toString('utf8')
    }),
    formatDate: (date, tz, fmt) => {
      const parts = new Intl.DateTimeFormat('en-CA', {
        timeZone: tz, year: 'numeric', month: '2-digit'
      }).formatToParts(date);
      const y = parts.find(p => p.type === 'year').value;
      const m = parts.find(p => p.type === 'month').value;
      return y + '-' + m;
    }
  }
};
vm.createContext(sandbox);
const code = fs.readFileSync(
  path.join(__dirname, '..', 'apps-script', 'Code.gs'), 'utf8');
// const declarations don't attach to the sandbox; export what tests need.
vm.runInContext(code + '\nthis.COL = COL; this.CONFIG = CONFIG;', sandbox);

let passed = 0, failed = 0;
function check(name, actual, expected) {
  const ok = JSON.stringify(actual) === JSON.stringify(expected);
  if (ok) { passed++; console.log('ok   ' + name); }
  else {
    failed++;
    console.log('FAIL ' + name + ': got ' + JSON.stringify(actual) +
      ', want ' + JSON.stringify(expected));
  }
}

// Fee table (fees page): Jan new = 36+10+25, Oct dual = 92,
// Mar transfer = club only 3, Sep reinstated = 15.
check('Jan New total', sandbox.calculateFee_('2027-01', 'New').total, 71);
check('Oct Dual total', sandbox.calculateFee_('2026-10', 'Dual').total, 92);
check('Mar Transfer total',
  sandbox.calculateFee_('2027-03', 'Transfer').total, 3);
check('Sep Reinstated total',
  sandbox.calculateFee_('2027-09', 'Reinstated').total, 15);
check('bad type', sandbox.calculateFee_('2027-01', 'Bogus'), null);

// Starting-month window relative to today (Pacific).
const now = new Date();
const ym = d => d.getFullYear() + '-' +
  String(d.getMonth() + 1).padStart(2, '0');
check('current month allowed', sandbox.isAllowedStartingMonth_(ym(now)), true);
check('last month refused',
  sandbox.isAllowedStartingMonth_(
    ym(new Date(now.getFullYear(), now.getMonth() - 1, 1))), false);
check('next month allowed',
  sandbox.isAllowedStartingMonth_(
    ym(new Date(now.getFullYear(), now.getMonth() + 1, 1))), true);
check('+2 months refused (this/next month only)',
  sandbox.isAllowedStartingMonth_(
    ym(new Date(now.getFullYear(), now.getMonth() + 2, 1))), false);

// Email code flow: request -> wrong code -> right code -> token.
const req = sandbox.requestCode_({ email: 'Test@Example.com' });
check('requestCode', req.success, true);
check('code email sent', sentMail.length, 1);
const codeMatch = /(\d{6})/.exec(sentMail[0].body);
const goodCode = codeMatch[1];
check('wrong code refused',
  sandbox.verifyCode_({ email: 'test@example.com', code: '000000' })
    .success, goodCode === '000000');
const verified = sandbox.verifyCode_(
  { email: 'test@example.com', code: goodCode });
check('right code accepted', verified.success, true);
check('token carries email',
  sandbox.checkVerificationToken_(verified.verificationToken),
  'test@example.com');

// Submission: row saved, 3 emails, duplicate blocked.
sandbox.setup();
const startMonth = ym(new Date(now.getFullYear(), now.getMonth() + 1, 1));
const submit = sandbox.submitApplication_({
  verificationToken: verified.verificationToken,
  firstName: 'Test', lastName: 'Applicant', gender: 'Female',
  address: '1 Main St', city: 'Fremont', state: 'CA',
  country: 'United States', postalCode: '94538', phone: '510-555-0100',
  startingMonth: startMonth, membershipType: 'New',
  transferDetails: '', contactMethods: ['Email'], agree: true
});
check('submit success', submit.success, true);
check('sheet has header + 1 row', sheetRows.length, 2);
check('submitted flag', sheetRows[1][sandbox.COL['submitted membership app']], true);
check('overall status', sheetRows[1][sandbox.COL['Overall Status']], 'In progress');
const recipients = sentMail.slice(1).map(m => m.to);
check('applicant+treasurer+vpm emailed', recipients,
  ['test@example.com',
   'treasurer-654714@toastmastersclubs.org',
   'vpm-654714@toastmastersclubs.org']);
check('applicant reply-to president',
  sentMail.find(m => m.subject.includes('next steps')).replyTo,
  'president-654714@toastmastersclubs.org');
check('officer mail CCs president',
  sentMail.slice(2).every(m => m.cc ===
    'president-654714@toastmastersclubs.org'), true);
check('treasurer told to ask applicant to pay',
  sentMail[2].body.includes('please ask the applicant to pay'), true);
check('vpm told to look up existing record first',
  sentMail[3].body.includes('look them up'), true);
check('officer mail has one confirm link each',
  sentMail.slice(2).every(m =>
    (m.body.match(/confirm=/g) || []).length === 1), true);

const dup = sandbox.submitApplication_({
  verificationToken: verified.verificationToken,
  firstName: 'Test', lastName: 'Applicant', address: '1 Main St',
  city: 'Fremont', state: 'CA', country: 'United States',
  postalCode: '94538', phone: '510-555-0100',
  startingMonth: startMonth, membershipType: 'New', agree: true
});
check('repeat application updates same row', dup.success, true);
check('repeat is flagged update', dup.isUpdate, true);
check('still header + 1 row after repeat', sheetRows.length, 2);
check('prefill data available after verification',
  sandbox.existingApplicationFor_('test@example.com').firstName, 'Test');
check('no prefill for unknown email',
  sandbox.existingApplicationFor_('nobody@example.com'), null);

// Officer confirmations: treasurer token cannot confirm VPM step.
const payToken = sandbox.makeConfirmToken_(submit.applicantId, 'payment');
const vpmToken = sandbox.makeConfirmToken_(submit.applicantId, 'vpm');
check('treasurer token scope enforced',
  sandbox.confirmStep_({ token: payToken, step: 'tmInt', outcome: 'complete' })
    .success, false);
check('payment confirm',
  sandbox.confirmStep_({ token: payToken, step: 'payment', outcome: 'complete' })
    .steps.payment, 'done');
sandbox.confirmStep_({ token: vpmToken, step: 'tmInt', outcome: 'complete' });
const doneStatus = sandbox.confirmStep_(
  { token: vpmToken, step: 'fth', outcome: 'complete' });
check('all complete status', doneStatus.overallStatus, 'Complete');
check('all complete anchor set',
  Boolean(sheetRows[1][sandbox.COL['All Complete At']]), true);

// Follow-up: backdate anchor 8 days -> first role email + column TRUE.
sheetRows[1][sandbox.COL['All Complete At']] =
  new Date(Date.now() - 8 * 86400000).toISOString();
const mailBefore = sentMail.length;
sandbox.runDailyStateMachine();
check('first role email sent', sentMail.length, mailBefore + 1);
check('first role column', sheetRows[1][sandbox.COL['first role']], true);
check('pathways not yet', sheetRows[1][sandbox.COL['pathways primer']], '');

// Payment timeout: second applicant, submitted 31 days ago, unpaid.
const req2 = sandbox.requestCode_({ email: 'slow@example.com' });
const code2 = /(\d{6})/.exec(sentMail[sentMail.length - 1].body)[1];
const verified2 = sandbox.verifyCode_(
  { email: 'slow@example.com', code: code2 });
const submit2 = sandbox.submitApplication_({
  verificationToken: verified2.verificationToken,
  firstName: 'Slow', lastName: 'Payer', address: '2 Main St',
  city: 'Fremont', state: 'CA', country: 'United States',
  postalCode: '94538', phone: '510-555-0101',
  startingMonth: startMonth, membershipType: 'Dual', agree: true
});
check('second submit', submit2.success, true);
sheetRows[2][sandbox.COL['Submitted At']] =
  new Date(Date.now() - 31 * 86400000).toISOString();
sandbox.runDailyStateMachine();
check('payment timeout quit',
  sheetRows[2][sandbox.COL['received payment']], 'quit');
check('timeout overall quit',
  sheetRows[2][sandbox.COL['Overall Status']], 'Quit');

// Quit from VPM page marks pending VPM steps quit.
const req3 = sandbox.requestCode_({ email: 'quit@example.com' });
const code3 = /(\d{6})/.exec(sentMail[sentMail.length - 1].body)[1];
const verified3 = sandbox.verifyCode_(
  { email: 'quit@example.com', code: code3 });
const submit3 = sandbox.submitApplication_({
  verificationToken: verified3.verificationToken,
  firstName: 'Quinn', lastName: 'Quitter', address: '3 Main St',
  city: 'Fremont', state: 'CA', country: 'United States',
  postalCode: '94538', phone: '510-555-0102',
  startingMonth: startMonth, membershipType: 'Renewing', agree: true
});
const vpmToken3 = sandbox.makeConfirmToken_(submit3.applicantId, 'vpm');
const quitStatus = sandbox.confirmStep_(
  { token: vpmToken3, step: 'tmInt', outcome: 'quit' });
check('vpm quit overall', quitStatus.overallStatus, 'Quit');
check('vpm quit both steps',
  [quitStatus.steps.tmInt, quitStatus.steps.fth], ['quit', 'quit']);
check('payment untouched by vpm quit', quitStatus.steps.payment, 'pending');
const rowsBeforeReactivate = sheetRows.length;
const reactivate = sandbox.submitApplication_({
  verificationToken: verified3.verificationToken,
  firstName: 'Quinn', lastName: 'Quitter', address: '3 Main St',
  city: 'Fremont', state: 'CA', country: 'United States',
  postalCode: '94538', phone: '510-555-9999',
  startingMonth: startMonth, membershipType: 'Renewing', agree: true
});
check('quit application reactivates on resubmit', reactivate.success, true);
check('reactivation keeps same row', sheetRows.length, rowsBeforeReactivate);
check('reactivated status in progress',
  sheetRows[3][sandbox.COL['Overall Status']], 'In progress');
check('reactivated vpm steps pending again',
  [sheetRows[3][sandbox.COL['TM Int']],
   sheetRows[3][sandbox.COL['FTH Entered']]], ['', '']);
check('edited phone saved on same row',
  sheetRows[3][sandbox.COL['Phone']], '510-555-9999');

// VPM cap: submitted 31 days ago, starting month already arrived,
// payment done but VPM steps pending -> marked quit, reminders stop.
sheetRows[1][sandbox.COL['Overall Status']] = 'In progress';
sheetRows[1][sandbox.COL['TM Int']] = '';
sheetRows[1][sandbox.COL['FTH Entered']] = '';
sheetRows[1][sandbox.COL['Submitted At']] =
  new Date(Date.now() - 31 * 86400000).toISOString();
const monthNames = ['January','February','March','April','May','June',
  'July','August','September','October','November','December'];
const submittedMonth = new Date(Date.now() - 31 * 86400000);
sheetRows[1][sandbox.COL['Starting Month']] =
  monthNames[submittedMonth.getMonth()] + ' ' +
  submittedMonth.getFullYear();
sandbox.runDailyStateMachine();
check('vpm 30-day cap quits pending steps',
  [sheetRows[1][sandbox.COL['TM Int']],
   sheetRows[1][sandbox.COL['Overall Status']]], ['quit', 'Quit']);

// Next-month start: VPM clock does not run before the month arrives,
// so a 31-day-old application starting next month is NOT quit.
sheetRows[1][sandbox.COL['Overall Status']] = 'In progress';
sheetRows[1][sandbox.COL['TM Int']] = '';
sheetRows[1][sandbox.COL['FTH Entered']] = '';
const nextMonth = new Date(now.getFullYear(), now.getMonth() + 1, 1);
sheetRows[1][sandbox.COL['Starting Month']] =
  monthNames[nextMonth.getMonth()] + ' ' + nextMonth.getFullYear();
sandbox.runDailyStateMachine();
check('next-month vpm clock paused',
  sheetRows[1][sandbox.COL['Overall Status']], 'In progress');
check('next-month timing note wording',
  sandbox.startingMonthTimingNote_(
    { startingMonth: sheetRows[1][sandbox.COL['Starting Month']] })
    .includes('will not let us pick next month'), true);

// Mock officer override: +mock addresses redirect, others ignored.
sandbox.setupMockOfficers();
check('mock treasurer override',
  sandbox.officerEmail_('TREASURER'),
  'cbc.toastmasters+mocktreasurer@gmail.com');
props['MOCK_VPM_EMAIL'] = 'someone@example.com';
check('non-mock override ignored',
  sandbox.officerEmail_('VPM'), 'vpm-654714@toastmastersclubs.org');
sandbox.clearMockOfficers();
check('mock override cleared',
  sandbox.officerEmail_('TREASURER'),
  'treasurer-654714@toastmastersclubs.org');

check('starting month Date normalized',
  sandbox.normalizeStartingMonth_(new Date(2027, 0, 1)), 'January 2027');
check('starting month ISO normalized',
  sandbox.normalizeStartingMonth_('2027-01-01T08:00:00.000Z'),
  'January 2027');

console.log('\n' + passed + ' passed, ' + failed + ' failed');
process.exit(failed ? 1 : 0);

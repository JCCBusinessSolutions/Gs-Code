/**
 * ============================================================
 * GGE / JCC DUES TRACKER - Apps Script Backend (ENHANCED)
 * With per-advisor client preference toggles
 * ============================================================
 */

// The Sheet ID is stored in Script Properties so this same script
// works for any buyer \u2014 each one runs setSpreadsheetId() once with
// their own Sheet ID, and the script remembers it from then on.
// To set it: open Apps Script editor, run setSpreadsheetId('YOUR_SHEET_ID')
// or call it from the browser: ?action=setSpreadsheetId&id=YOUR_SHEET_ID
function getSpreadsheet(){
  // Works in both contexts:
  // 1. Bound to a sheet (Extensions \u2192 Apps Script) \u2192 getActiveSpreadsheet() works
  // 2. Standalone script with Sheet ID set \u2192 openById() works
  try{
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  }catch(e){}
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Sheet ID not set. Run ?action=setSpreadsheetId&id=YOUR_SHEET_ID first.');
  return SpreadsheetApp.openById(id);
}

function setSpreadsheetId(id){
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', id);
  return 'Connected to sheet: ' + id;
}

const SHEET_NAME = 'Dues Tracker';
const HEADERS = ['Policy Number','Client Name','Email','Product','Premium Mode','Premium Amount','Fund Value','Due Date','Policy Status','Last Reminder Sent','Send Dues?','Lapse Date','Issued Date','Last Anniversary Sent (Year)','Send Anniversary?','Advance Reminder Sent'];

// ============================================================
// TRIGGER VERSION MARKER
// ------------------------------------------------------------
// Bump this string every time you push an update that touches
// sendDailyReminders, sendDailyAnniversaryGreetings,
// dailyInactivityCheck, or watchdogEnsureTriggers \u2014 anything that
// changes what the automatic triggers actually DO. A time-driven
// trigger stays permanently bound to whatever deployment version was
// active the moment it was created; simply deploying a new version
// does NOT make existing triggers pick up the new code, only a fresh
// trigger does. Without this marker, every buyer would need the
// exact same manual "delete every trigger, reopen the app" cleanup
// after every single future update, forever.
//
// With it: the self-heal functions below compare this value against
// what's stored in each buyer's own Script Properties. A mismatch
// means their triggers were built under older code, so they get
// automatically deleted and recreated \u2014 picking up whatever's
// current \u2014 the next time anything touches the app (or within an
// hour via the watchdog). No manual steps needed for buyers ever
// again after this point; you only ever touch this one line, here,
// in the one master copy you distribute.
// ============================================================
const TRIGGER_CODE_VERSION = '2026-08-18-v2';

// Deliberately separate from TRIGGER_CODE_VERSION above \u2014 that one
// only governs trigger self-healing and gets bumped independently of
// this. CODE_GS_VERSION is what the frontend compares against a
// hosted "latest version" file to tell a buyer their Code.gs is
// behind. Bump this string any time a real, user-facing Code.gs
// change ships \u2014 and update the matching value in the hosted
// update-status JSON at the same time, or this check does nothing.
const CODE_GS_VERSION = '2026-11-29-v17'; // v17: email alert to you when a scheduled broadcast finishes with failures; broadcast picker also greys out people already queued in a pending scheduled broadcast with the same subject. v16: optional "Review My Coverage" email button (off unless turned on in Branding). v15: v15: company Google accounts (e.g. Sun Life) \u2014 open Client Pulse through your own Web App link (bridge); photos kept in the sheet when Drive is off; no CC to yourself. v14: license check (sending only runs for registered buyers; run authorizeLicense() once after pasting). v13: Paid Up/Matured now excluded from Premium Due only, not Anniversary greetings \u2014 Lapsed/Surrendered/Death still excluded from both

// Shared by every trigger self-heal below. Deletes any existing
// trigger(s) for the given handler function if the stored version
// marker doesn't match TRIGGER_CODE_VERSION (stale \u2014 rebuild), or if
// no trigger exists at all yet (first-time install). Returns true if
// a (re)create actually happened, false if the existing trigger was
// already current and nothing needed to change.
function _rebuildTriggerIfStale(handlerFunctionName, createFn){
  const props = PropertiesService.getScriptProperties();
  const versionKey = 'TRIGGER_VERSION_' + handlerFunctionName;
  const storedVersion = props.getProperty(versionKey);
  const existing = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === handlerFunctionName);

  if (existing.length > 0 && storedVersion === TRIGGER_CODE_VERSION){
    return false; // already current, nothing to do
  }

  // Either stale (version mismatch) or missing entirely \u2014 clear out
  // any existing trigger(s) for this handler and build fresh.
  existing.forEach(t => ScriptApp.deleteTrigger(t));
  createFn();
  props.setProperty(versionKey, TRIGGER_CODE_VERSION);
  return true;
}

const BIRTHDAY_SHEET_NAME = 'Birthday Tracker';
const BIRTHDAY_HEADERS = ['Full Name','Email','Contact Number','Location','Date of Birth','Last Greeting Sent (Year)','Send Birthday?'];

// Scheduled broadcasts: each row is one queued send. The full payload
// (subject, body, recipients, attachments, template flag) is stored as
// a JSON string in PayloadJSON, since PropertiesService's 9KB-per-value
// limit is too small once inline images/attachments are included \u2014
// Sheet cells comfortably hold much larger text. TriggerId lets a
// scheduled send be cancelled later by deleting its specific trigger.
const SCHEDULE_SHEET_NAME = 'Scheduled Broadcasts';
const SCHEDULE_HEADERS = ['Schedule ID','Scheduled For','Subject','PayloadJSON','TriggerId','Status','Created At','Sent At','Error','SentCount','FailedCount'];

// Broadcast Drafts: saved (not sent, not scheduled) messages an advisor
// can come back to and finish later, or reuse as a starting point for
// a future broadcast. Same PayloadJSON-in-a-sheet-cell pattern as
// Scheduled Broadcasts, since the same size constraints apply.
const DRAFT_SHEET_NAME = 'Broadcast Drafts';
const DRAFT_HEADERS = ['Draft ID','Subject','PayloadJSON','Created At','Updated At'];

// Recurring Broadcasts: one row per campaign, checked by a single
// shared hourly trigger (runRecurringBroadcastsCheck) rather than a
// trigger per campaign \u2014 Apps Script hard-caps every project at 20
// total triggers, and a recurring send can never self-delete the way
// a one-time scheduled send does, so giving each campaign its own
// trigger would permanently burn a slot per campaign. Anchor Date
// never changes after creation; Next Send Date is recalculated
// forward from it every time this fires, so the schedule never drifts
// even after months/years of running (see computeNextSendDate_).
const RECURRING_SHEET_NAME = 'Recurring Broadcasts';
const RECURRING_HEADERS = ['Recurring ID','Status','Subject','PayloadJSON','Frequency','Anchor Date','Next Send Date','Last Sent Date','HistoryJSON','Created At','Last Error'];
const RECURRING_HISTORY_CAP = 20; // keep each row's send-history JSON bounded
// Same budget pattern as SCHEDULED_BROADCAST_MAX_RUNTIME_MS \u2014 leaves a
// safety margin under Apps Script's 6-minute execution cap for a
// consumer Gmail account (Workspace gets 30 min, but this stays
// conservative for both) so the hourly run can gracefully stop and let
// the NEXT hourly tick finish anything left over, rather than risk an
// abrupt mid-batch timeout that could leave a row in an inconsistent
// state. A row left unprocessed this way simply stays "due" and gets
// picked up automatically on the very next run \u2014 nothing is dropped,
// worst case a send lands up to ~1 hour later than its exact slot.
const RECURRING_CHECK_MAX_RUNTIME_MS = 4.5 * 60 * 1000;

const CONFIG_DEFAULTS = {
  senderName: '',
  contactEmail: '',
  headerImageFileId: '',
  footerImageFileId: '',
  connectLink: '',
  payLink: '',
  reviewLink: '',
  // "Review My Coverage" button (client page link). Both stay blank for
  // everyone who never turns it on, and nothing is added to their emails.
  coverageEnabled: '',
  coverageLink: '',
  // Custom greeting message bodies. Empty string means "use the
  // built-in default wording" \u2014 so an advisor who never touches
  // these keeps exactly the original messages, and clearing the field
  // in Settings reverts cleanly to the default rather than sending a
  // blank email.
  birthdayMessage: '',
  anniversaryMessage: ''
};
const CONFIG_KEYS = Object.keys(CONFIG_DEFAULTS);

/* ============================================================
   ADVISOR ACTIVITY / HARD-STOP CHECK
   ------------------------------------------------------------
   Every real upload (pushDuesRows or pushBirthdayRows) stamps
   LAST_UPLOAD_TIMESTAMP. The deadline is calendar-anchored rather
   than a flat rolling count: it's the 1st day of the month AFTER
   the last upload, plus INACTIVITY_GRACE_DAYS. E.g. an upload any
   time in June anchors to July 1, giving a deadline of ~July 31 \u2014
   a predictable "you have through the end of next month" cadence
   tied to calendar months, instead of an arbitrary window measured
   from the exact upload timestamp. Once that deadline passes, the
   advisor is considered inactive and the script hard-stops:
   doGet/doPost refuse every action except the ones needed to let
   them reactivate (uploading new data, or checking their own
   status), and the time-triggered senders (daily dues reminders,
   birthday greetings, scheduled broadcasts) skip themselves
   entirely so nothing sends on a stale account.
   ============================================================ */
const INACTIVITY_GRACE_DAYS = 30;

// Actions allowed to run even while hard-stopped. Uploading is
// deliberately included \u2014 it's the only way to self-reactivate \u2014 and
// the status/branding reads are included so the app can render a clear
// "you're locked out, upload to continue" screen instead of a raw error.
const ACTIONS_EXEMPT_FROM_HARD_STOP = [
  'pushDues', 'pushBirthdays', 'getAdvisorActiveStatus', 'getConfig', 'getAdvisorProfile', 'getProfileImagePreview', 'setSpreadsheetId', 'getCodeVersion'
];

/* ============================================================
   LICENSE CHECK (v14)
   ------------------------------------------------------------
   Sending only works for registered Client Pulse buyers. The
   Google account that runs this script is checked against the
   BUYERS list (via the Client Pulse access script). The answer
   is cached in Script Properties, so day-to-day requests only do
   a local read \u2014 the one outside call happens in the hourly
   watchdog, at most once a day. If the access script can't be
   reached, the last "yes" stays valid for LICENSE_GRACE_DAYS;
   an explicit "no" takes effect immediately.
   ============================================================ */
const LICENSE_API_URL = 'https://script.google.com/macros/s/AKfycbxTGKBksRBKOpmoLVZ6EcMwL-eM8q5PuE4KcMHq0on-TbFWKalbdiAJjzhhRteGswtrwg/exec';
const LICENSE_RECHECK_MS = 24 * 60 * 60 * 1000;
const LICENSE_GRACE_DAYS = 7;
const LICENSE_EXEMPT_ACTIONS = [
  'getCodeVersion', 'getLicenseStatus', 'setSpreadsheetId', 'getAdvisorActiveStatus',
  'getConfig', 'getAdvisorProfile', 'getProfileImagePreview'
];

function getLicenseAccountEmail_(){
  try{ return String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase(); }
  catch(e){ return ''; }
}

// Asks the access script. Returns true / false for a real answer,
// null when it could not get one (network, bad response, no email).
function refreshLicense_(){
  const props = PropertiesService.getScriptProperties();
  const now = Date.now();
  const email = getLicenseAccountEmail_();
  if (!email){
    props.setProperty('LICENSE_LAST_ERROR', 'NO_ACCOUNT_EMAIL');
    return null;
  }
  try{
    const url = LICENSE_API_URL + '?action=verifyLicense&email=' + encodeURIComponent(email) + '&_=' + now;
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
    if (res.getResponseCode() !== 200) throw new Error('HTTP ' + res.getResponseCode());
    const data = JSON.parse(res.getContentText());
    if (!data || typeof data.active !== 'boolean') throw new Error('BAD_RESPONSE');
    props.setProperty('LICENSE_LAST_CHECK_AT', String(now));
    props.setProperty('LICENSE_ACTIVE', data.active ? '1' : '0');
    if (data.active) props.setProperty('LICENSE_LAST_OK_AT', String(now));
    props.deleteProperty('LICENSE_LAST_ERROR');
    return data.active;
  }catch(err){
    const msg = String(err && err.message || err);
    // A missing one-time permission looks like "You do not have permission to
    // call UrlFetchApp.fetch ..." \u2014 flag it so the app can say what to do.
    props.setProperty('LICENSE_LAST_ERROR', (/permission|authoriz|scope/i.test(msg) ? 'NEEDS_AUTHORIZATION: ' : '') + msg.slice(0, 160));
    return null;
  }
}

// Fast check used everywhere. Reads cached values only \u2014 except the
// very first call on a fresh install, which verifies once inline.
function isLicensed_(){
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('LICENSE_ACTIVE')) refreshLicense_();
  const verdict = props.getProperty('LICENSE_ACTIVE');
  if (verdict !== '1') return false;
  const lastOk = Number(props.getProperty('LICENSE_LAST_OK_AT') || 0);
  return (Date.now() - lastOk) <= LICENSE_GRACE_DAYS * 24 * 60 * 60 * 1000;
}

// Called from the hourly watchdog. Re-asks when the cached answer is
// older than a day, or when the last answer was not a clear "yes"
// (so a newly registered buyer is picked up within the hour).
function licenseRefreshIfDue_(){
  try{
    const props = PropertiesService.getScriptProperties();
    const lastCheck = Number(props.getProperty('LICENSE_LAST_CHECK_AT') || 0);
    const stale = (Date.now() - lastCheck) >= LICENSE_RECHECK_MS;
    if (stale || props.getProperty('LICENSE_ACTIVE') !== '1') refreshLicense_();
  }catch(e){}
}

function licenseNeedsAuthorization_(){
  return String(PropertiesService.getScriptProperties().getProperty('LICENSE_LAST_ERROR') || '').indexOf('NEEDS_AUTHORIZATION') === 0;
}

function getLicenseStatus(){
  const props = PropertiesService.getScriptProperties();
  return {
    licensed: isLicensed_(),
    lastCheckAt: props.getProperty('LICENSE_LAST_CHECK_AT') ? new Date(Number(props.getProperty('LICENSE_LAST_CHECK_AT'))).toISOString() : null,
    lastOkAt: props.getProperty('LICENSE_LAST_OK_AT') ? new Date(Number(props.getProperty('LICENSE_LAST_OK_AT'))).toISOString() : null,
    needsAuthorization: licenseNeedsAuthorization_(),
    graceDays: LICENSE_GRACE_DAYS,
    error: props.getProperty('LICENSE_LAST_ERROR') || null
  };
}

function licenseInactiveResponse_(){
  const needsAuth = licenseNeedsAuthorization_();
  return jsonResponse({
    error: 'LICENSE_INACTIVE',
    needsAuthorization: needsAuth,
    account: getLicenseAccountEmail_(),
    message: needsAuth
      ? 'Client Pulse needs a one-time permission after this update. Open your Apps Script project, select authorizeLicense, click Run, then Allow, and deploy a New version.'
      : 'This Client Pulse script is not registered to an active buyer account. Make sure you are using the same Google account you registered with, or contact JCC Business Solutions.'
  });
}

// Run this ONCE from the Apps Script editor after pasting the update:
// it triggers Google's one-time permission prompt for the license check.
function authorizeLicense(){
  const r = refreshLicense_();
  const out = { account: getLicenseAccountEmail_(), licensed: r, status: getLicenseStatus() };
  Logger.log(JSON.stringify(out, null, 2));
  return out;
}

function recordUploadActivity(){
  PropertiesService.getScriptProperties().setProperty('LAST_UPLOAD_TIMESTAMP', new Date().toISOString());
}

// Separate from LAST_UPLOAD_TIMESTAMP above (which drives the 30-day
// inactivity hard-stop and must stay untouched) \u2014 these track each
// list's own upload time individually, purely so the app can show the
// advisor "last updated" dates for their Dues Tracker and Birthday
// Tracker independently, e.g. if they update one list far more
// recently than the other.
function recordDuesUploadTimestamp(){
  PropertiesService.getScriptProperties().setProperty('LAST_DUES_UPLOAD_TIMESTAMP', new Date().toISOString());
}
function recordBirthdayUploadTimestamp(){
  PropertiesService.getScriptProperties().setProperty('LAST_BIRTHDAY_UPLOAD_TIMESTAMP', new Date().toISOString());
}

// Returns both list's last-upload dates, pre-formatted as MMM/dd/yyyy
// (e.g. "Sep/07/2026") in the advisor's own script timezone. Null
// when a list has never been uploaded at all yet, so the frontend can
// show "Never uploaded" instead of a misleading blank or fake date.
function getLastUploadDates(){
  const props = PropertiesService.getScriptProperties();
  const tz = Session.getScriptTimeZone();
  const duesIso = props.getProperty('LAST_DUES_UPLOAD_TIMESTAMP');
  const birthdayIso = props.getProperty('LAST_BIRTHDAY_UPLOAD_TIMESTAMP');
  return {
    duesLastUpload: duesIso ? Utilities.formatDate(new Date(duesIso), tz, 'MMM/dd/yyyy') : null,
    birthdayLastUpload: birthdayIso ? Utilities.formatDate(new Date(birthdayIso), tz, 'MMM/dd/yyyy') : null
  };
}

// 1st day of the month following the given timestamp, plus the grace
// window \u2014 e.g. an upload on June 25 anchors to July 1, deadline
// July 31. Computed in UTC purely for clean month-boundary math; a
// few hours of timezone drift doesn't matter for a 30-day business
// rule like this one.
function computeInactivityDeadline(lastUploadIso){
  const lastUpload = new Date(lastUploadIso);
  const anchor = new Date(Date.UTC(lastUpload.getUTCFullYear(), lastUpload.getUTCMonth() + 1, 1));
  return new Date(anchor.getTime() + INACTIVITY_GRACE_DAYS * 24 * 60 * 60 * 1000);
}

// Returns the activity status. If no upload has ever been recorded,
// falls back to a stamped first-run install date (set on first call)
// so a brand-new deployment gets a full grace period rather than
// looking instantly stale.
function getAdvisorActiveStatus(){
  const props = PropertiesService.getScriptProperties();
  let lastUpload = props.getProperty('LAST_UPLOAD_TIMESTAMP');
  if (!lastUpload){
    let installedAt = props.getProperty('FIRST_INSTALL_TIMESTAMP');
    if (!installedAt){
      installedAt = new Date().toISOString();
      props.setProperty('FIRST_INSTALL_TIMESTAMP', installedAt);
    }
    lastUpload = installedAt;
  }
  const deadline = computeInactivityDeadline(lastUpload);
  const msRemaining = deadline.getTime() - Date.now();
  const daysSince = (Date.now() - new Date(lastUpload).getTime()) / (24 * 60 * 60 * 1000);
  return {
    active: msRemaining > 0,
    lastUploadTimestamp: lastUpload,
    daysSinceLastUpload: Math.floor(daysSince),
    daysUntilLock: Math.max(0, Math.ceil(msRemaining / (24 * 60 * 60 * 1000))),
    cycleDeadline: deadline.toISOString()
  };
}

function isAdvisorActive(){
  return getAdvisorActiveStatus().active && isLicensed_();
}

/* ============================================================
   AUTO-CLEAR CLIENT DATA \u2014 30 DAYS FROM THE 1ST OF THE MONTH
   ------------------------------------------------------------
   Runs once a day (installed alongside the other daily triggers \u2014
   see createInactivityPurgeTrigger). Once the calendar-anchored
   deadline computed in getAdvisorActiveStatus() has passed, every
   stored client record (Dues Tracker, Birthday Tracker, Scheduled
   Broadcasts, Broadcast Drafts) is wiped \u2014 but a CSV snapshot is
   saved to Drive first, and the advisor is emailed a notice, so
   this is never a silent, unrecoverable surprise. Guarded so it
   only fires once per inactivity stretch: a fresh upload resets
   LAST_UPLOAD_TIMESTAMP, which automatically re-arms it for the
   next cycle.
   ============================================================ */
function purgeInactiveClientData(){
  const status = getAdvisorActiveStatus();
  if (status.active) return; // deadline hasn't passed yet \u2014 not due

  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('LAST_PURGE_BASELINE') === status.lastUploadTimestamp){
    return; // already purged for this inactivity stretch
  }

  const ss = getSpreadsheet();
  const summary = { duesCleared: 0, birthdaysCleared: 0, scheduledCleared: 0, draftsCleared: 0, backupFileUrl: null };

  try{
    summary.backupFileUrl = backupClientDataToDrive(ss);
  }catch(e){
    // Backup failing should never block the purge itself \u2014 being past
    // the inactivity deadline means data minimization takes priority.
  }

  summary.duesCleared      = clearSheetDataRows(ss, SHEET_NAME, HEADERS.length);
  summary.birthdaysCleared = clearSheetDataRows(ss, BIRTHDAY_SHEET_NAME, BIRTHDAY_HEADERS.length);
  summary.scheduledCleared = clearScheduledBroadcastsAndTriggers(ss);
  summary.draftsCleared    = clearSheetDataRows(ss, DRAFT_SHEET_NAME, DRAFT_HEADERS.length);

  props.setProperty('LAST_PURGE_BASELINE', status.lastUploadTimestamp);
  props.setProperty('LAST_PURGE_TIMESTAMP', new Date().toISOString());

  notifyAdvisorOfPurge(summary);
  return summary;
}

// Clears every data row below the header in a sheet (leaves the header
// and the sheet itself intact). Returns how many rows were cleared.
function clearSheetDataRows(ss, sheetName, numCols){
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return 0;
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return 0; // header only (or empty) \u2014 nothing to clear
  const clearedCount = lastRow - 1;
  sheet.getRange(2, 1, clearedCount, numCols).clearContent();
  return clearedCount;
}

// Scheduled Broadcasts rows can carry a live one-time trigger \u2014 delete
// those before clearing the row so nothing fires against data that's
// about to disappear.
function clearScheduledBroadcastsAndTriggers(ss){
  const sheet = ss.getSheetByName(SCHEDULE_SHEET_NAME);
  if (!sheet) return 0;
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return 0;
  const triggerIdCol = data[0].indexOf('TriggerId');
  const projectTriggers = ScriptApp.getProjectTriggers();
  for (let i = 1; i < data.length; i++){
    const triggerId = triggerIdCol !== -1 ? data[i][triggerIdCol] : null;
    if (triggerId){
      projectTriggers.forEach(t => {
        if (t.getUniqueId() === String(triggerId)) ScriptApp.deleteTrigger(t);
      });
    }
  }
  const clearedCount = data.length - 1;
  sheet.getRange(2, 1, clearedCount, data[0].length).clearContent();
  return clearedCount;
}

// Snapshots the Dues Tracker and Birthday Tracker sheets to a single
// timestamped CSV in a "Client Pulse Purge Backups" Drive folder,
// right before they get wiped. Returns the backup file's URL, or null
// if there was nothing worth backing up.
function backupClientDataToDrive(ss){
  const folderName = 'Client Pulse Purge Backups';
  const existingFolders = DriveApp.getFoldersByName(folderName);
  const folder = existingFolders.hasNext() ? existingFolders.next() : DriveApp.createFolder(folderName);
  const tz = Session.getScriptTimeZone();
  const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd_HHmm');

  const duesSheet = ss.getSheetByName(SHEET_NAME);
  const bdaySheet = ss.getSheetByName(BIRTHDAY_SHEET_NAME);
  let csv = '';
  if (duesSheet && duesSheet.getLastRow() > 1){
    csv += 'DUES TRACKER\n' + sheetToCsv(duesSheet) + '\n\n';
  }
  if (bdaySheet && bdaySheet.getLastRow() > 1){
    csv += 'BIRTHDAY TRACKER\n' + sheetToCsv(bdaySheet) + '\n';
  }
  if (!csv) return null;
  const file = folder.createFile('client_pulse_backup_' + stamp + '.csv', csv, MimeType.CSV);
  return file.getUrl();
}

function sheetToCsv(sheet){
  const data = sheet.getDataRange().getValues();
  const tz = Session.getScriptTimeZone();
  return data.map(row => row.map(cell => {
    if (cell instanceof Date) return Utilities.formatDate(cell, tz, 'yyyy-MM-dd');
    const s = String(cell == null ? '' : cell);
    return '"' + s.replace(/"/g, '""') + '"';
  }).join(',')).join('\n');
}

// contactEmail (not getActiveUser/getEffectiveUser) is used deliberately
// here \u2014 this runs from a time-driven trigger, and some Workspace
// policies (e.g. Sun Life's) block the scope those need. contactEmail
// sidesteps that entirely, same as the rest of this file.
function notifyAdvisorOfPurge(summary){
  try{
    const config = getBrandConfig();
    const recipient = config.contactEmail;
    if (!recipient) return; // nowhere configured to send it
    const body =
      'This is an automated notice from Client Pulse.\n\n' +
      'No client data has been uploaded in time, so all stored client information has been automatically cleared:\n\n' +
      '- Dues Tracker: ' + summary.duesCleared + ' row(s) cleared\n' +
      '- Birthday Tracker: ' + summary.birthdaysCleared + ' row(s) cleared\n' +
      '- Scheduled Broadcasts: ' + summary.scheduledCleared + ' row(s) cleared\n' +
      '- Broadcast Drafts: ' + summary.draftsCleared + ' row(s) cleared\n\n' +
      (summary.backupFileUrl ? ('A backup was saved before deletion, in case you need it back:\n' + summary.backupFileUrl + '\n\n') : '') +
      'Upload a new client list anytime to reactivate the app and start fresh.';
    GmailApp.sendEmail(recipient, 'Client Pulse: client data auto-cleared (inactive too long)', body);
  }catch(e){
    // A failed notification should never surface as a broken purge \u2014
    // the data clearing above has already completed successfully.
  }
}

/* ============================================================
   5-DAY ADVANCE REMINDER
   ------------------------------------------------------------
   Runs daily alongside the purge check (see dailyInactivityCheck).
   Once the advisor is within REMINDER_DAYS_BEFORE_LOCK days of the
   hard-stop/purge deadline, sends one heads-up email so they get a
   chance to re-upload before everything gets wiped \u2014 not just find
   out after the fact. Fires once per inactivity cycle, same
   once-only guard pattern as the purge itself; a fresh upload
   automatically re-arms it for the next cycle.
   ============================================================ */
const REMINDER_DAYS_BEFORE_LOCK = 5;

// Styled to match the app's other branded emails (navy/gold, rounded
// card), but the header/footer photos are OPTIONAL here, unlike every
// other email in this file. This reminder's entire purpose is to warn
// an advisor before their data gets wiped \u2014 an advisor who hasn't
// finished Branding Studio yet still deserves that warning, so this
// degrades gracefully to a plain styled card (no photos) rather than
// silently failing to send the way assertConfigured() would force it to.
function buildInactivityReminderEmailHtml(days, config){
  const daysLabel = days + ' day' + (days === 1 ? '' : 's');
  const hasImages = !!(config.headerImageFileId && config.footerImageFileId);
  const headerBlock = hasImages ? '<img src="cid:headerImg" alt="Header" style="width:100%;display:block;">' : '';
  const footerBlock = hasImages ? '<img src="cid:footerImg" alt="Footer" style="width:100%;display:block;">' : '';

  return wrapEmailHtmlDocument(''
    + '<div style="font-family:Arial,sans-serif;max-width:480px;margin:0 auto;border:1px solid #E7DFCF;border-radius:10px;overflow:hidden;">'
    + headerBlock
    + '  <div style="padding:24px;background:#FDF8F0;color:#1C2A38;">'
    + '    <p style="font-size:16px;font-weight:700;color:#0C447C;margin:0 0 14px;">Action needed: ' + daysLabel + ' left</p>'
    + '    <p>You have <strong>' + daysLabel + ' remaining</strong> to upload your latest Premium Due list and Client Birthday list.</p>'
    + '    <p>If no new list is uploaded before then, Client Pulse will automatically clear your stored client data and pause all automatic reminders until you upload again. A backup is always saved first, so nothing is lost permanently \u2014 but reminders and greetings will stop going out to your clients in the meantime.</p>'
    + '    <p style="margin-top:20px;">Simply upload your latest Dues or Birthday list anytime before the deadline to keep everything running without interruption.</p>'
    + '  </div>'
    + footerBlock
    + '</div>');
}

function sendInactivityReminderIfNeeded(){
  const status = getAdvisorActiveStatus();
  if (!status.active) return; // already past the deadline \u2014 the purge handles this case
  if (status.daysUntilLock > REMINDER_DAYS_BEFORE_LOCK) return; // not close enough yet

  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('LAST_REMINDER_BASELINE') === status.lastUploadTimestamp){
    return; // already reminded for this cycle
  }

  try{
    const config = getBrandConfig();
    const recipient = config.contactEmail;
    if (recipient){
      const days = status.daysUntilLock;
      const daysLabel = days + ' day' + (days === 1 ? '' : 's');
      const htmlBody = buildInactivityReminderEmailHtml(days, config);
      const hasImages = !!(config.headerImageFileId && config.footerImageFileId);
      const options = { htmlBody: htmlBody };
      if (config.senderName) options.name = config.senderName;
      if (hasImages) options.inlineImages = getEmailImages(config);
      GmailApp.sendEmail(recipient, 'Client Pulse: ' + daysLabel + ' left before your data is cleared', '', options);
    }
  }catch(e){
    // A failed reminder should never block the purge check from running.
  }

  props.setProperty('LAST_REMINDER_BASELINE', status.lastUploadTimestamp);
}

// Installed on the daily 3AM trigger \u2014 sends the 5-day advance
// reminder first, then runs the purge check. Order matters only in
// that both should run every day; the reminder's own "already past
// deadline" guard means it naturally stops firing once the purge has
// taken over for that cycle.
function dailyInactivityCheck(){
  sendInactivityReminderIfNeeded();
  purgeInactiveClientData();
}

function getBrandConfig(){
  const props = PropertiesService.getScriptProperties();
  const config = {};
  CONFIG_KEYS.forEach(key => {
    config[key] = props.getProperty('CFG_' + key) || CONFIG_DEFAULTS[key];
  });
  return config;
}

// DIAGNOSTIC ONLY \u2014 checks the real, current size of the saved header
// and footer images in Drive, plus what the broadcast template size
// guard would calculate. Run this directly from the Apps Script editor
// (select this function in the dropdown, click Run) to see the actual
// numbers, or call it via ?action=diagnoseTemplateSize in a browser.
function diagnoseTemplateSize(){
  const config = getBrandConfig();
  const result = { headerImageFileId: config.headerImageFileId, footerImageFileId: config.footerImageFileId };

  if (!config.headerImageFileId){
    result.error = 'No headerImageFileId saved in config \u2014 header photo was never uploaded, or config is empty.';
    return result;
  }
  if (!config.footerImageFileId){
    result.error = 'No footerImageFileId saved in config \u2014 footer photo was never uploaded, or config is empty.';
    return result;
  }

  try{
    const headerBlob = cpGetImageBlob_(config.headerImageFileId);
    result.headerBytes = headerBlob.getBytes().length;
    result.headerMB = (result.headerBytes / (1024 * 1024)).toFixed(2);
    result.headerMimeType = headerBlob.getContentType();
  }catch(e){
    result.headerError = 'Could not read header file: ' + e.message;
  }

  try{
    const footerBlob = cpGetImageBlob_(config.footerImageFileId);
    result.footerBytes = footerBlob.getBytes().length;
    result.footerMB = (result.footerBytes / (1024 * 1024)).toFixed(2);
    result.footerMimeType = footerBlob.getContentType();
  }catch(e){
    result.footerError = 'Could not read footer file: ' + e.message;
  }

  if (result.headerBytes !== undefined && result.footerBytes !== undefined){
    const combinedMB = (result.headerBytes + result.footerBytes) / (1024 * 1024);
    result.combinedMB = combinedMB.toFixed(2);
    result.wouldBeBlockedByOurCheck = combinedMB > 2;
  }

  return result;
}

function saveBrandConfig(partialConfig){
  const props = PropertiesService.getScriptProperties();
  CONFIG_KEYS.forEach(key => {
    if (partialConfig[key] !== undefined){
      props.setProperty('CFG_' + key, String(partialConfig[key]));
    }
  });
}

// Only the truly essential fields are required to send emails.
// contactEmail is optional \u2014 used as cc/replyTo if present, skipped if blank.
function assertConfigured(config){
  const required = ['senderName','headerImageFileId','footerImageFileId'];
  const missing = required.filter(key => !config[key]);
  if (missing.length > 0){
    throw new Error(
      'Branding not set up yet. Open the app, tap "Setup", fill in ' +
      '"Your branding" (missing: ' + missing.join(', ') + '), and tap ' +
      'SAVE BRANDING before reminders can be sent.'
    );
  }
}

// Birthday uses the same required fields (contactEmail is optional here too).
function assertConfiguredForBirthday(config){
  const required = ['senderName','headerImageFileId','footerImageFileId'];
  const missing = required.filter(key => !config[key]);
  if (missing.length > 0){
    throw new Error(
      'Branding not set up yet. Open the app, tap "Setup", fill in ' +
      '"Your branding" (missing: ' + missing.join(', ') + '), and tap ' +
      'SAVE BRANDING before birthday greetings can be sent.'
    );
  }
}

function uploadBrandImage(target, base64, mimeType){
  if (target !== 'header' && target !== 'footer'){
    throw new Error('Invalid image target: ' + target);
  }
  const configKey = target === 'header' ? 'headerImageFileId' : 'footerImageFileId';
  const propKey = 'CFG_' + configKey;
  const props = PropertiesService.getScriptProperties();

  const oldFileId = props.getProperty(propKey);
  const newId = cpSaveImage_(target, base64, mimeType || 'image/png', target + '.png');
  if (oldFileId && oldFileId !== newId) cpTrashImage_(oldFileId);

  props.setProperty(propKey, newId);
  return newId;
}

function getAdvisorProfile(){
  const props = PropertiesService.getScriptProperties();
  return {
    advisorName: props.getProperty('ADVISOR_NAME') || '',
    profileImageFileId: props.getProperty('ADVISOR_PROFILE_IMAGE_FILE_ID') || ''
  };
}

function saveAdvisorName(name){
  PropertiesService.getScriptProperties().setProperty('ADVISOR_NAME', name || '');
}

function uploadProfileImage(base64, mimeType){
  const props = PropertiesService.getScriptProperties();
  const propKey = 'ADVISOR_PROFILE_IMAGE_FILE_ID';

  const oldFileId = props.getProperty(propKey);
  const newId = cpSaveImage_('profile', base64, mimeType || 'image/png', 'profile.png');
  if (oldFileId && oldFileId !== newId) cpTrashImage_(oldFileId);
  const file = { getId: function(){ return newId; } };

  props.setProperty(propKey, file.getId());
  return file.getId();
}

function getProfileImagePreviewData(){
  const fileId = getAdvisorProfile().profileImageFileId;
  if (!fileId) return { base64: null };
  try{
    const blob = cpGetImageBlob_(fileId);
    return { base64: Utilities.base64Encode(blob.getBytes()), mimeType: blob.getContentType() };
  }catch(e){
    return { base64: null };
  }
}

function setupSheet(){
  createInactivityPurgeTrigger(); // self-installs once; cheap no-op after that
  ensureAnniversaryDailyTriggerExists(); // same reasoning \u2014 advisors from before this feature existed need this too
  ensureDailyReminderTriggerExists(); // same fix, now for dues (due-today + advance reminders)
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet){
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0){
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() > 0){
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    // Fund Value sits between Premium Amount and Due Date in HEADERS, so
    // for sheets created before this field existed, it needs to be
    // inserted at that exact position (not appended at the end) or every
    // column after it would end up misaligned with its header.
    if (!headers.includes('Fund Value')){
      const premiumAmtCol = headers.indexOf('Premium Amount');
      const insertAfterCol = premiumAmtCol !== -1 ? premiumAmtCol + 2 : headers.length + 1;
      sheet.insertColumnAfter(insertAfterCol - 1);
      sheet.getRange(1, insertAfterCol).setValue('Fund Value');
    }
    const refreshedHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (!refreshedHeaders.includes('Send Dues?')){
      // Uses this sheet's own current column count (not HEADERS.length,
      // which no longer reflects "Send Dues?" being the last column now
      // that Lapse Date was added after it) \u2014 appending after whatever
      // this specific sheet currently has is always correct regardless
      // of how HEADERS itself has grown since.
      const lastCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, lastCol).setValue('Send Dues?');
      for (let i = 2; i <= sheet.getLastRow(); i++){
        sheet.getRange(i, lastCol).setValue(true);
      }
    }
    const headersAfterSendDues = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (!headersAfterSendDues.includes('Lapse Date')){
      const lastCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, lastCol).setValue('Lapse Date');
    }
    const headersAfterLapseDate = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (!headersAfterLapseDate.includes('Issued Date')){
      const lastCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, lastCol).setValue('Issued Date');
    }
    const headersAfterIssuedDate = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (!headersAfterIssuedDate.includes('Last Anniversary Sent (Year)')){
      const lastCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, lastCol).setValue('Last Anniversary Sent (Year)');
    }
    const headersAfterAnniversarySent = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (!headersAfterAnniversarySent.includes('Send Anniversary?')){
      const lastCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, lastCol).setValue('Send Anniversary?');
      // Default existing rows to included, same convention as Send Dues?
      for (let i = 2; i <= sheet.getLastRow(); i++){
        sheet.getRange(i, lastCol).setValue(true);
      }
    }
    const headersAfterSendAnniversary = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (!headersAfterSendAnniversary.includes('Advance Reminder Sent')){
      const lastCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, lastCol).setValue('Advance Reminder Sent');
      // Left blank for existing rows \u2014 blank means "never sent", same
      // convention as Last Reminder Sent. Tracks the advance touchpoint
      // completely separately from the due-today touchpoint, so neither
      // can ever affect the other's "already sent today" check.
    }
  }
  const policyColIndex = HEADERS.indexOf('Policy Number') + 1;
  sheet.getRange(1, policyColIndex, sheet.getMaxRows(), 1).setNumberFormat('@');
}

function setupBirthdaySheet(){
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(BIRTHDAY_SHEET_NAME);
  if (!sheet){
    sheet = ss.insertSheet(BIRTHDAY_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0){
    sheet.appendRow(BIRTHDAY_HEADERS);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() > 0){
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (!headers.includes('Send Birthday?')){
      const lastCol = BIRTHDAY_HEADERS.length;
      sheet.getRange(1, lastCol).setValue('Send Birthday?');
      for (let i = 2; i <= sheet.getLastRow(); i++){
        sheet.getRange(i, lastCol).setValue(true);
      }
    }
  }
}

function setupScheduleSheet(){
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(SCHEDULE_SHEET_NAME);
  if (!sheet){
    sheet = ss.insertSheet(SCHEDULE_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0){
    sheet.appendRow(SCHEDULE_HEADERS);
    sheet.setFrozenRows(1);
  } else {
    // Existing sheets created before SentCount/FailedCount existed \u2014
    // append any missing columns at the end rather than inserting them
    // mid-row, so nothing already in the sheet shifts position.
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    SCHEDULE_HEADERS.forEach(h => {
      if (!headers.includes(h)){
        sheet.getRange(1, sheet.getLastColumn() + 1).setValue(h);
      }
    });
  }
  return sheet;
}

function setupDraftSheet(){
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(DRAFT_SHEET_NAME);
  if (!sheet){
    sheet = ss.insertSheet(DRAFT_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0){
    sheet.appendRow(DRAFT_HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getAutoSendStatus(){
  const val = PropertiesService.getScriptProperties().getProperty('AUTO_SEND_ENABLED');
  return { enabled: val === null ? true : val === '1' };
}

function setAutoSendStatus(enabled){
  PropertiesService.getScriptProperties().setProperty('AUTO_SEND_ENABLED', enabled ? '1' : '0');
}

function getBirthdayAutoSendStatus(){
  const val = PropertiesService.getScriptProperties().getProperty('BDAY_AUTO_SEND_ENABLED');
  return { enabled: val === null ? true : val === '1' };
}

function setBirthdayAutoSendStatus(enabled){
  PropertiesService.getScriptProperties().setProperty('BDAY_AUTO_SEND_ENABLED', enabled ? '1' : '0');
}

function getSendHour(){
  const val = PropertiesService.getScriptProperties().getProperty('SEND_HOUR');
  return { hour: val === null ? 6 : Number(val) };
}

// How many days before the actual due date to start sending advance
// reminders (1 = only the day before, up to 7 = a full week of daily
// nudges leading up to the due date). Default 1 preserves the original
// "day-before" behavior for advisors who never touch this setting.
function getAdvanceDays(){
  const val = PropertiesService.getScriptProperties().getProperty('ADVANCE_DAYS');
  return { advanceDays: val === null ? 1 : Number(val) };
}

function setAdvanceDays(n){
  n = Number(n);
  if (!(n >= 1 && n <= 7)){
    throw new Error('Advance days must be between 1 and 7.');
  }
  PropertiesService.getScriptProperties().setProperty('ADVANCE_DAYS', String(n));
  return { advanceDays: n };
}

function setSendHour(hour){
  hour = Number(hour);
  if (!(hour >= 6 && hour <= 16)){
    throw new Error('Send hour must be between 6 (6-7AM) and 16 (4-5PM).');
  }
  PropertiesService.getScriptProperties().setProperty('SEND_HOUR', String(hour));
  createDailyTrigger(hour);
  createBirthdayDailyTrigger(hour);
  createAnniversaryDailyTrigger(hour);
  createInactivityPurgeTrigger();
  return { hour: hour };
}

function createDailyTrigger(hour){
  hour = hour !== undefined ? hour : getSendHour().hour;
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'sendDailyReminders') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendDailyReminders')
    .timeBased()
    .everyDays(1)
    .atHour(hour)
    .create();
}

// Cheap, idempotent self-install for advisors whose dues trigger never
// got created \u2014 createDailyTrigger() was previously only ever called
// from setSendHour(), meaning any advisor who never explicitly touched
// the Send Hour dropdown had NO daily trigger at all, and
// sendDailyReminders() simply never ran \u2014 including both the due-today
// AND advance-reminder emails, since both fire from that same function.
// This only ensures the TRIGGER exists (same idempotent pattern as
// ensureAnniversaryDailyTriggerExists) \u2014 it does NOT enable auto-send
// for anyone who hasn't already turned it on; getAutoSendStatus().enabled
// still gates whether anything actually sends.
//
// LockService-protected: this runs on EVERY request now (see doGet/
// doPost), and a single app page load fires several requests nearly
// simultaneously. Without a lock, multiple concurrent calls could each
// see "not installed yet" before any of them finished creating one,
// and each go on to create their own \u2014 which is exactly what produced
// a pile of duplicate triggers in practice. The lock fully serializes
// the check-then-create sequence so only one can ever win.
//
// Also now version-aware via _rebuildTriggerIfStale \u2014 createDailyTrigger()
// is passed in as the builder, so a version mismatch (or a missing
// trigger) both result in a correct, fresh trigger bound to whatever
// is currently deployed, with no manual cleanup ever needed again.
function ensureDailyReminderTriggerExists(){
  const lock = LockService.getScriptLock();
  try{
    lock.waitLock(3000);
  }catch(e){
    return; // couldn't get the lock in time \u2014 safe to skip this cycle, the next request (or the hourly watchdog) will try again
  }
  try{
    _rebuildTriggerIfStale('sendDailyReminders', createDailyTrigger);
  }finally{
    lock.releaseLock();
  }
}

function createBirthdayDailyTrigger(hour){
  hour = hour !== undefined ? hour : getSendHour().hour;
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'sendDailyBirthdayGreetings') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendDailyBirthdayGreetings')
    .timeBased()
    .everyDays(1)
    .atHour(hour)
    .create();
}

// This was the real gap: createBirthdayDailyTrigger() above was
// previously only ever called from setSendHour(), meaning an advisor
// who never touched that dropdown had no self-heal at all for their
// birthday trigger \u2014 unlike sendDailyReminders and
// sendDailyAnniversaryGreetings, which both got this exact protection
// already. If the birthday trigger ever silently disappeared (the
// same unexplained pattern chased all week for dues), nothing would
// ever have caught or repaired it. Same lock protection and
// version-awareness as every other trigger installer in this file.
function ensureBirthdayDailyTriggerExists(){
  const lock = LockService.getScriptLock();
  try{
    lock.waitLock(3000);
  }catch(e){
    return;
  }
  try{
    _rebuildTriggerIfStale('sendDailyBirthdayGreetings', () => createBirthdayDailyTrigger());
  }finally{
    lock.releaseLock();
  }
}

// Runs independently of the advisor's chosen send hour \u2014 fixed at 3AM
// so it never competes with, or gets skipped alongside, the reminder/
// birthday sends if the advisor later disables those. Checks for an
// existing trigger first rather than delete-then-recreate every time,
// since this is also called from setupSheet() on every upload \u2014 that
// keeps it cheap and lets it self-install for advisors who were
// already using the app before this feature existed, without needing
// them to touch Send Hour settings.
// Same lock protection as ensureDailyReminderTriggerExists and the
// other self-heal functions \u2014 this one runs from setupSheet() (called
// during uploads) and was missed in the first pass, which is exactly
// why dailyInactivityCheck showed up duplicated when the others didn't.
// Also now version-aware via _rebuildTriggerIfStale, same as the others.
function createInactivityPurgeTrigger(){
  const lock = LockService.getScriptLock();
  try{
    lock.waitLock(3000);
  }catch(e){
    return;
  }
  try{
    // Clean up the old direct-purge trigger from before the 5-day
    // reminder existed, so it isn't left running alongside the new
    // combined check.
    ScriptApp.getProjectTriggers().forEach(t => {
      if (t.getHandlerFunction() === 'purgeInactiveClientData') ScriptApp.deleteTrigger(t);
    });
    _rebuildTriggerIfStale('dailyInactivityCheck', () => {
      ScriptApp.newTrigger('dailyInactivityCheck')
        .timeBased()
        .everyDays(1)
        .atHour(3)
        .create();
    });
  }finally{
    lock.releaseLock();
  }
}

/* ============================================================
   TRIGGER WATCHDOG
   ------------------------------------------------------------
   The self-heal in doGet/doPost (ensureDailyReminderTriggerExists,
   ensureAnniversaryDailyTriggerExists) only ever runs when someone
   actually interacts with the app. Real evidence (Aug 16) showed a
   trigger genuinely missing at its scheduled morning fire time, then
   getting self-healed later that same day once the app was opened \u2014
   correctly fixed for the NEXT day, but too late to catch that day's
   window. This hourly watchdog is a second, independent layer that
   doesn't depend on anyone opening anything: even on a day nobody
   touches the app at all, a missing trigger gets caught and repaired
   within an hour instead of silently persisting indefinitely.
   ============================================================ */
function watchdogEnsureTriggers(){
  licenseRefreshIfDue_();
  ensureDailyReminderTriggerExists();
  ensureAnniversaryDailyTriggerExists();
  ensureBirthdayDailyTriggerExists();
  ensureRecurringBroadcastHourlyTriggerExists();
}

// Self-installs once, same idempotent pattern as every other trigger
// installer in this file \u2014 safe to call repeatedly, cheap no-op once
// the watchdog itself already exists and is current. Same lock
// protection and version-awareness as the others.
function ensureWatchdogTriggerExists(){
  const lock = LockService.getScriptLock();
  try{
    lock.waitLock(3000);
  }catch(e){
    return;
  }
  try{
    _rebuildTriggerIfStale('watchdogEnsureTriggers', () => {
      ScriptApp.newTrigger('watchdogEnsureTriggers')
        .timeBased()
        .everyHours(1)
        .create();
    });
  }finally{
    lock.releaseLock();
  }
}

// The ONE new standing trigger the Recurring Broadcast feature ever
// needs \u2014 hourly, checking "is any recurring campaign due this hour?"
// against the Recurring Broadcasts sheet. Whether an advisor has 1
// recurring campaign or 20, this stays a single trigger, so standing
// trigger count goes from 5 \u2192 6 permanently and never grows with
// campaign count. Same idempotent lock + version-aware pattern as
// every other trigger installer above.
function ensureRecurringBroadcastHourlyTriggerExists(){
  const lock = LockService.getScriptLock();
  try{
    lock.waitLock(3000);
  }catch(e){
    return;
  }
  try{
    _rebuildTriggerIfStale('runRecurringBroadcastsCheck', () => {
      ScriptApp.newTrigger('runRecurringBroadcastsCheck')
        .timeBased()
        .everyHours(1)
        .create();
    });
  }finally{
    lock.releaseLock();
  }
}

/* ============================================================
   CLIENT PREFERENCE MANAGEMENT
   ============================================================ */

function getDuesClientList(){
  setupSheet();
  const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const result = [];
  for (let i = 1; i < data.length; i++){
    const row = data[i];
    const policyNum = row[col('Policy Number')];
    if (!policyNum) continue;
    let parsedAmount = 0;
    const premiumAmount = row[col('Premium Amount')];
    if (premiumAmount){
      if (typeof premiumAmount === 'number'){
        parsedAmount = premiumAmount;
      } else {
        parsedAmount = parseFloat(String(premiumAmount).replace(/[^\d.-]/g, '').trim()) || 0;
      }
    }
    let parsedFundValue = 0;
    const fundValueCol = col('Fund Value');
    if (fundValueCol !== -1){
      const fundValueRaw = row[fundValueCol];
      if (fundValueRaw){
        parsedFundValue = typeof fundValueRaw === 'number'
          ? fundValueRaw
          : parseFloat(String(fundValueRaw).replace(/[^\d.-]/g, '').trim()) || 0;
      }
    }
    const dueDate = row[col('Due Date')];
    const lapseDateCol = col('Lapse Date');
    const lapseDateRaw = lapseDateCol !== -1 ? row[lapseDateCol] : null;
    const issuedDateCol = col('Issued Date');
    const issuedDateRaw = issuedDateCol !== -1 ? row[issuedDateCol] : null;
    const advanceReminderCol = col('Advance Reminder Sent');
    result.push({
      policyNumber: policyNum,
      clientName: row[col('Client Name')],
      email: row[col('Email')],
      product: row[col('Product')],
      premiumMode: row[col('Premium Mode')],
      premiumAmount: parsedAmount,
      fundValue: parsedFundValue,
      dueDate: dueDate instanceof Date ? Utilities.formatDate(dueDate, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
      lapseDate: lapseDateRaw instanceof Date ? Utilities.formatDate(lapseDateRaw, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
      issuedDate: issuedDateRaw instanceof Date ? Utilities.formatDate(issuedDateRaw, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
      policyStatus: row[col('Policy Status')],
      sendDues: row[col('Send Dues?')] === true || row[col('Send Dues?')] === 'TRUE' || row[col('Send Dues?')] === 1 || row[col('Send Dues?')] === '1',
      lastReminderSent: normalizeDateCellToYmd(row[col('Last Reminder Sent')], Session.getScriptTimeZone()),
      advanceReminderSent: advanceReminderCol !== -1 ? normalizeDateCellToYmd(row[advanceReminderCol], Session.getScriptTimeZone()) : ''
    });
  }
  return result;
}

function getBirthdayClientList(){
  setupBirthdaySheet();
  const sheet = getSpreadsheet().getSheetByName(BIRTHDAY_SHEET_NAME);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const result = [];
  for (let i = 1; i < data.length; i++){
    const row = data[i];
    const fullName = row[col('Full Name')];
    const email = row[col('Email')];
    if (!fullName || !email) continue;
    const dob = row[col('Date of Birth')];
    result.push({
      fullName: fullName,
      email: email,
      contactNumber: row[col('Contact Number')],
      location: row[col('Location')],
      dateOfBirth: dob instanceof Date ? Utilities.formatDate(dob, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
      sendBirthday: row[col('Send Birthday?')] === true || row[col('Send Birthday?')] === 'TRUE' || row[col('Send Birthday?')] === 1 || row[col('Send Birthday?')] === '1'
    });
  }
  return result;
}

function setDuesPreference(policyNumber, enabled){
  setupSheet();
  const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const policyCol = headers.indexOf('Policy Number');
  const sendCol = headers.indexOf('Send Dues?');
  for (let i = 1; i < data.length; i++){
    if (String(data[i][policyCol]) === String(policyNumber)){
      sheet.getRange(i + 1, sendCol + 1).setValue(enabled);
      return { success: true };
    }
  }
  return { success: false, error: 'Policy not found' };
}

function setBirthdayPreference(email, enabled){
  setupBirthdaySheet();
  const sheet = getSpreadsheet().getSheetByName(BIRTHDAY_SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const emailCol = headers.indexOf('Email');
  const sendCol = headers.indexOf('Send Birthday?');
  for (let i = 1; i < data.length; i++){
    if (String(data[i][emailCol]).toLowerCase() === String(email).toLowerCase()){
      sheet.getRange(i + 1, sendCol + 1).setValue(enabled);
      return { success: true };
    }
  }
  return { success: false, error: 'Email not found' };
}

/* ============================================================
   WEB APP ENTRY POINTS
   ============================================================ */
const TRIGGER_SELF_HEAL_THROTTLE_MS = 10 * 60 * 1000; // 10 minutes

// Runs the 5 trigger self-heal checks below, but at most once every
// TRIGGER_SELF_HEAL_THROTTLE_MS -- not on literally every single
// request. Each check does very little real work when nothing needs
// fixing, but it still costs a LockService.waitLock() round trip
// every time, five separate times per request -- multiplied across
// every list refresh, click, and poll, that adds up to real, avoidable
// latency on every single response. Throttling this doesn't weaken
// the self-heal guarantee: the independent hourly watchdog trigger
// (ensureWatchdogTriggerExists) already catches anything missed within
// an hour regardless of whether anyone opens the app at all, so
// running this check every 10 minutes instead of on every request
// loses nothing in practice -- it only cuts redundant lock overhead.
function runTriggerSelfHealIfDue_(){
  const props = PropertiesService.getScriptProperties();
  const lastRun = Number(props.getProperty('LAST_TRIGGER_SELF_HEAL') || 0);
  if (Date.now() - lastRun < TRIGGER_SELF_HEAL_THROTTLE_MS) return;

  ensureDailyReminderTriggerExists();
  ensureAnniversaryDailyTriggerExists();
  ensureBirthdayDailyTriggerExists();
  ensureWatchdogTriggerExists();
  ensureRecurringBroadcastHourlyTriggerExists();

  props.setProperty('LAST_TRIGGER_SELF_HEAL', String(Date.now()));
}

function doGet(e){
  // Bridge (Sun Life / company accounts): opening the Web App link itself,
  // with no ?action=, shows the Client Pulse app through the bridge page.
  if (!e || !e.parameter || !e.parameter.action) return cpBridgePage_(e);
  const action = e.parameter.action;
  if (action === 'getAdvisorActiveStatus')    return jsonResponse(getAdvisorActiveStatus());
  if (action === 'getCodeVersion')             return jsonResponse({ version: CODE_GS_VERSION });
  if (action === 'getLicenseStatus')           return jsonResponse(getLicenseStatus());
  if (action === 'setSpreadsheetId')          { const id = e.parameter.id || ''; if (!id) return jsonResponse({ error: 'Missing id parameter' }); PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', id); return jsonResponse({ success: true, message: 'Connected to sheet: ' + id }); }
  // All other actions need the sheet to be configured first
  if (!PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID')){
    return jsonResponse({ error: 'SHEET_NOT_CONFIGURED', message: 'Run ?action=setSpreadsheetId&id=YOUR_SHEET_ID first.' });
  }
  // Self-heals the dues + anniversary triggers, throttled to run at
  // most once every 10 minutes rather than on literally every request
  // (see runTriggerSelfHealIfDue_ above for why that's safe) \u2014 this has
  // been the recurring root cause behind several days of "advance
  // reminders didn't fire" investigations in the past, none of which
  // ever found a logic bug, because the trigger simply wasn't there
  // to run.
  runTriggerSelfHealIfDue_();
  if (!LICENSE_EXEMPT_ACTIONS.includes(action) && !isLicensed_()) return licenseInactiveResponse_();
  if (!ACTIONS_EXEMPT_FROM_HARD_STOP.includes(action) && !isAdvisorActive()){
    return jsonResponse(Object.assign({ error: 'ADVISOR_INACTIVE' }, getAdvisorActiveStatus()));
  }
  if (action === 'getDuesClientList')         return jsonResponse({ clients: getDuesClientList() });
  if (action === 'getBirthdayClientList')     return jsonResponse({ clients: getBirthdayClientList() });
  if (action === 'getRemainingEmailQuota')    return jsonResponse(getRemainingEmailQuota());
  if (action === 'getDueToday')               return jsonResponse({ rows: getDueTodayRows() });
  if (action === 'getConfig')                 return jsonResponse({ config: getBrandConfig() });
  if (action === 'getImagePreview')           return jsonResponse(getImagePreviewData(e.parameter.target));
  // GET-based push handlers \u2014 POST from custom domains is blocked by
  // Google's CORS redirect flow. Sending data as base64-encoded JSON
  // in a GET parameter bypasses this entirely since GET requests are
  // never redirected by Apps Script's authorization layer.
  if (action === 'pushDuesGet'){
    try{
      const arrays = JSON.parse(decodeURIComponent(e.parameter.data || '[]'));
      // Expand positional arrays back to named objects that pushDuesRows expects.
      // Field order matches what callBackendGet sends:
      // [policyNumber, clientName, email, product, premiumMode, premiumAmount,
      //  fundValue, dueDate, policyStatus, lapseDate, issuedDate]
      const rows = arrays.map(function(a){
        if (Array.isArray(a)) {
          return { policyNumber:a[0], clientName:a[1], email:a[2], product:a[3],
            premiumMode:a[4], premiumAmount:a[5], fundValue:a[6],
            dueDate:a[7], policyStatus:a[8], lapseDate:a[9], issuedDate:a[10] };
        }
        // Fallback: handle both slim {pn,cn...} and full {policyNumber,...} objects
        return { policyNumber:a.pn||a.policyNumber, clientName:a.cn||a.clientName,
          email:a.em||a.email, product:a.pr||a.product, premiumMode:a.pm||a.premiumMode,
          premiumAmount:a.pa||a.premiumAmount, fundValue:a.fv||a.fundValue,
          dueDate:a.dd||a.dueDate, policyStatus:a.ps||a.policyStatus,
          lapseDate:a.ld||a.lapseDate, issuedDate:a.id||a.issuedDate };
      });
      return jsonResponse(Object.assign({ success: true }, pushDuesRows(rows)));
    }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); }
  }
  if (action === 'pushBirthdaysGet'){
    try{
      const arrays = JSON.parse(decodeURIComponent(e.parameter.data || '[]'));
      // Field order: [fullName, email, dateOfBirth, contactNumber, location]
      const rows = arrays.map(function(a){
        if (Array.isArray(a)) {
          return { fullName:a[0], email:a[1], dateOfBirth:a[2], contactNumber:a[3], location:a[4] };
        }
        return { fullName:a.fn||a.fullName, email:a.em||a.email,
          dateOfBirth:a.dob||a.dateOfBirth, contactNumber:a.ct||a.contactNumber,
          location:a.lo||a.location };
      });
      return jsonResponse(Object.assign({ success: true }, pushBirthdayRows(rows)));
    }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); }
  }
  if (action === 'getDailyStats')             return jsonResponse(getDailyStats());
  if (action === 'getLastReminderRunLog')     return jsonResponse(getLastReminderRunLog());
  if (action === 'getLastAnniversaryRunLog')  return jsonResponse(getLastAnniversaryRunLog());
  if (action === 'getLastBirthdayRunLog')     return jsonResponse(getLastBirthdayRunLog());
  if (action === 'getAdvisorProfile')         return jsonResponse(getAdvisorProfile());
  if (action === 'getProfileImagePreview')    return jsonResponse(getProfileImagePreviewData());
  if (action === 'getAutoSendStatus')         return jsonResponse(getAutoSendStatus());
  if (action === 'getBirthdaysToday')         return jsonResponse({ rows: getBirthdaysTodayRows() });
  if (action === 'getBirthdayDailyStats')     return jsonResponse(getBirthdayDailyStats());
  if (action === 'getBirthdayAutoSendStatus') return jsonResponse(getBirthdayAutoSendStatus());
  if (action === 'getAnniversariesToday')     return jsonResponse({ rows: getPolicyAnniversariesTodayRows() });
  if (action === 'getAnniversaryDailyStats')  return jsonResponse(getAnniversaryDailyStats());
  if (action === 'getAnniversaryAutoSendStatus') return jsonResponse(getAnniversaryAutoSendStatus());
  if (action === 'getSendHour')               return jsonResponse(getSendHour());
  if (action === 'getAdvanceDays')            return jsonResponse(getAdvanceDays());
  if (action === 'diagnoseTemplateSize')      return jsonResponse(diagnoseTemplateSize());
  if (action === 'getScheduledBroadcasts')    return jsonResponse({ schedules: getScheduledBroadcasts() });
  if (action === 'getRecurringBroadcasts')    return jsonResponse({ campaigns: getRecurringBroadcasts() });
  if (action === 'getSentEmailsForSubject')   return getSentEmailsForSubject(e.parameter.subject || '');
  if (action === 'getDrafts')                 return jsonResponse({ drafts: getDrafts() });
  if (action === 'getLastUploadDates')        return jsonResponse(getLastUploadDates());
  return jsonResponse({ error: 'Unknown action' });
}

function getImagePreviewData(target){
  const config = getBrandConfig();
  const fileId = target === 'header' ? config.headerImageFileId : config.footerImageFileId;
  if (!fileId) return { base64: null };
  try{
    const blob = cpGetImageBlob_(fileId);
    return { base64: Utilities.base64Encode(blob.getBytes()), mimeType: blob.getContentType() };
  }catch(e){
    return { base64: null };
  }
}

// Google Sheets often silently auto-converts a date-like string (e.g.
// "2026-07-13") into a real Date value once it's written to a cell \u2014
// even though the cell still visibly displays "the date is there".
// Comparing that against a plain string with === then fails, since
// String(dateObject) produces something like "Mon Jul 13 2026
// 00:00:00 GMT+0800..." rather than "2026-07-13". This normalizes
// either shape (Date object or string) back to a clean yyyy-MM-dd, so
// "was this already sent today" comparisons work regardless of which
// form Sheets actually stored.
// Extracts a Date's calendar year/month/day using the Sheet's actual
// configured timezone, via Utilities.formatDate() \u2014 never raw
// .getMonth()/.getDate()/.getFullYear(), which always read UTC
// regardless of tz. For a positive UTC offset like Manila (UTC+8),
// those raw methods disagree with the real local calendar date for
// roughly the first 8 hours of every day (until UTC's clock catches
// up to the new day), which could cause a birthday or policy
// anniversary to match a day early depending on what hour the daily
// send happens to run. month is 0-indexed to match the native
// Date.getMonth() convention, so this drops in as a direct replacement
// wherever .getMonth()/.getDate() were used before. Both sides of
// every "is this date today" comparison below now go through this
// same conversion, so there's no chance of "today" and a stored date
// disagreeing due to one being read as UTC and the other as local.
function getLocalDateParts(date, tz){
  const parts = Utilities.formatDate(date, tz, 'yyyy-MM-dd').split('-');
  return { year: Number(parts[0]), month: Number(parts[1]) - 1, day: Number(parts[2]) };
}

function normalizeDateCellToYmd(value, tz){
  if (!value) return '';
  if (value instanceof Date) return Utilities.formatDate(value, tz, 'yyyy-MM-dd');
  const str = String(value).trim();
  // A stray value that looks like a full date-and-time string (Sheets
  // occasionally hands back a string in this shape too) still needs
  // parsing down to just the date part, not a raw string compare.
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime()) && /\d{4}/.test(str)) {
    return Utilities.formatDate(parsed, tz, 'yyyy-MM-dd');
  }
  return str;
}

function getDueTodayRows(){
  const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const tz = Session.getScriptTimeZone();
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const todayFormatted = Utilities.formatDate(new Date(), tz, 'MMMM d, yyyy');

  // Combines BOTH reminder touchpoints into one list \u2014 due today, AND
  // the single advance-notice day (today + Advance Days) \u2014 matching
  // exactly what sendDailyReminders() itself checks. Previously this
  // only ever showed the due-today half, so the dashboard never
  // reflected the advance reminders that were actually about to go out.
  // advanceDays is always >=1 (clamped in setAdvanceDays), so the two
  // target dates can never land on the same day.
  const advanceDays = getAdvanceDays().advanceDays;
  const advanceTargetDate = new Date();
  advanceTargetDate.setDate(advanceTargetDate.getDate() + advanceDays);
  const advanceTargetStr = Utilities.formatDate(advanceTargetDate, tz, 'yyyy-MM-dd');
  const advanceTargetFormatted = Utilities.formatDate(advanceTargetDate, tz, 'MMMM d, yyyy');

  const result = [];
  for (let i = 1; i < data.length; i++){
    const row = data[i];
    if (isLapsedStatus(row[col('Policy Status')])) continue; // keep this preview consistent with what sendDailyReminders() will actually skip
    if (isPremiumNotDueStatus(row[col('Policy Status')])) continue; // Paid Up / Matured \u2014 no premium owed again
    if (isSinglePayMode(row[col('Premium Mode')])) continue; // no premium is ever due again after the initial payment
    const dueDate = row[col('Due Date')];
    const dueDateStr = (dueDate instanceof Date) ? Utilities.formatDate(dueDate, tz, 'yyyy-MM-dd') : '';
    const isDueToday = dueDateStr === todayStr;
    const isAdvanceDay = dueDateStr === advanceTargetStr;

    // Bug fix: this used to check ONLY "Last Reminder Sent" regardless of
    // which touchpoint applied \u2014 but sendDailyReminders() now writes
    // advance sends to a completely separate "Advance Reminder Sent"
    // column. Checking the wrong column here meant an advance-day row
    // could show a stale/misleading "sent" badge from leftover due-today
    // data, or fail to show a real advance send that actually happened \u2014
    // this now checks whichever column actually matches the touchpoint.
    const advanceReminderColIdx = col('Advance Reminder Sent');
    const relevantSentStr = isAdvanceDay && advanceReminderColIdx !== -1
      ? normalizeDateCellToYmd(row[advanceReminderColIdx], tz)
      : normalizeDateCellToYmd(row[col('Last Reminder Sent')], tz);
    const wasSentToday = relevantSentStr === todayStr;

    if (!isDueToday && !isAdvanceDay && !wasSentToday) continue;

    let daysAhead, dueDateFormatted;
    if (isDueToday){
      daysAhead = 0;
      dueDateFormatted = Utilities.formatDate(dueDate, tz, 'MMMM d, yyyy');
    } else if (isAdvanceDay){
      daysAhead = advanceDays;
      dueDateFormatted = advanceTargetFormatted;
    } else {
      // Neither touchpoint matches anymore (e.g. already sent today and
      // the due date has since advanced) \u2014 kept in the list so a just-sent
      // reminder doesn't vanish mid-session, shown against today's date.
      daysAhead = 0;
      dueDateFormatted = todayFormatted;
    }

    result.push({
      policyNumber: row[col('Policy Number')],
      clientName: row[col('Client Name')],
      product: row[col('Product')],
      premiumAmount: row[col('Premium Amount')],
      premiumMode: row[col('Premium Mode')],
      dueDateFormatted: dueDateFormatted,
      daysAhead: daysAhead,
      lastReminderSent: relevantSentStr
    });
  }
  result.sort((a, b) => a.daysAhead - b.daysAhead); // due-today first, then the advance-day items
  return result;
}

function doPost(e){
  let body;
  try{ body = JSON.parse(e.postData.contents); }
  catch(err){ return jsonResponse({ error: 'Invalid request body' }); }

  if (!ACTIONS_EXEMPT_FROM_HARD_STOP.includes(body.action) && !PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID')){
    return jsonResponse({ error: 'SHEET_NOT_CONFIGURED', message: 'Run ?action=setSpreadsheetId&id=YOUR_SHEET_ID first.' });
  }

  // Same self-heal as doGet, same throttling (see runTriggerSelfHealIfDue_).
  runTriggerSelfHealIfDue_();

  if (!LICENSE_EXEMPT_ACTIONS.includes(body.action) && !isLicensed_()) return licenseInactiveResponse_();

  if (!ACTIONS_EXEMPT_FROM_HARD_STOP.includes(body.action) && !isAdvisorActive()){
    return jsonResponse(Object.assign({ error: 'ADVISOR_INACTIVE' }, getAdvisorActiveStatus()));
  }

  if (body.action === 'setDuesPreference')      return jsonResponse(setDuesPreference(body.policyNumber, body.enabled));
  if (body.action === 'setBirthdayPreference')  return jsonResponse(setBirthdayPreference(body.email, body.enabled));
  if (body.action === 'setAnniversaryPreference') return jsonResponse(setAnniversaryPreference(body.policyNumber, body.enabled));
  if (body.action === 'saveConfig')             { saveBrandConfig(body.config || {}); return jsonResponse({ success: true }); }
  if (body.action === 'uploadImage')            { const fileId = uploadBrandImage(body.target, body.base64, body.mimeType); return jsonResponse({ success: true, fileId: fileId }); }
  if (body.action === 'saveAdvisorName')        { saveAdvisorName(body.name || ''); return jsonResponse({ success: true }); }
  if (body.action === 'uploadProfileImage')     { const fileId = uploadProfileImage(body.base64, body.mimeType); return jsonResponse({ success: true, fileId: fileId }); }
  if (body.action === 'setAutoSendStatus')      { setAutoSendStatus(!!body.enabled); return jsonResponse({ success: true }); }
  if (body.action === 'pushDues')               { const result = pushDuesRows(body.rows || []); return jsonResponse(Object.assign({ success: true }, result)); }
  if (body.action === 'pushBirthdays')          { const result = pushBirthdayRows(body.rows || []); return jsonResponse(Object.assign({ success: true }, result)); }
  if (body.action === 'setBirthdayAutoSendStatus') { setBirthdayAutoSendStatus(!!body.enabled); return jsonResponse({ success: true }); }
  if (body.action === 'setAnniversaryAutoSendStatus') { setAnniversaryAutoSendStatus(!!body.enabled); return jsonResponse({ success: true }); }
  if (body.action === 'setSendHour')            { const result = setSendHour(body.hour); return jsonResponse(Object.assign({ success: true }, result)); }
  if (body.action === 'setAdvanceDays')         { try{ const result = setAdvanceDays(body.days); return jsonResponse(Object.assign({ success: true }, result)); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'sendDuesTestEmail')      { try{ return jsonResponse(sendDuesTestEmailToSelf()); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'sendBirthdayTestEmail')  { try{ return jsonResponse(sendBirthdayTestEmailToSelf()); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'sendAnniversaryTestEmail') { try{ return jsonResponse(sendAnniversaryTestEmailToSelf()); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'sendBroadcastBatch')     { try{ return jsonResponse(Object.assign({ success: true }, sendBroadcastEmailBatch(body.rows || [], body.subject || '', body.htmlBody || '', body.attachments || [], body.useTemplate))); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'scheduleBroadcast')      { try{ return jsonResponse(scheduleBroadcast(body.scheduledFor, body.payload)); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'cancelScheduledBroadcast') { try{ return jsonResponse(cancelScheduledBroadcast(body.scheduleId)); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'deleteCompletedBroadcast') { try{ return jsonResponse(deleteCompletedBroadcast(body.scheduleId)); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'annotateResendOnSchedule') { try{ return jsonResponse(annotateResendOnSchedule(body.scheduleId, body.sentCount, body.failedCount)); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'getScheduledBroadcasts') { try{ return jsonResponse({ schedules: getScheduledBroadcasts() }); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'getSchedulePayload')     { try{ return jsonResponse(getSchedulePayload(body.scheduleId)); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'createRecurringBroadcast') { try{ return jsonResponse(createRecurringBroadcast(body.frequency, body.anchorDate, body.payload)); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'getRecurringBroadcasts')   { try{ return jsonResponse({ campaigns: getRecurringBroadcasts() }); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'pauseRecurringBroadcast')  { try{ return jsonResponse(setRecurringBroadcastStatus(body.recurringId, 'paused')); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'resumeRecurringBroadcast') { try{ return jsonResponse(setRecurringBroadcastStatus(body.recurringId, 'active')); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'deleteRecurringBroadcast') { try{ return jsonResponse(deleteRecurringBroadcast(body.recurringId)); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'testSendRecurringBroadcast') { try{ return jsonResponse(testSendRecurringBroadcast(body.recurringId)); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'saveDraft')              { try{ return jsonResponse(saveDraft(body.draftId, body.payload)); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'getDrafts')              { try{ return jsonResponse({ drafts: getDrafts() }); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'getDraftPayload')        { try{ return jsonResponse(getDraftPayload(body.draftId)); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'deleteDraft')            { try{ return jsonResponse(deleteDraft(body.draftId)); }catch(err){ return jsonResponse({ success: false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'manualSendDuesNow')          { try{ return jsonResponse(manualSendDuesNow()); }catch(err){ return jsonResponse({ success:false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'manualSendBirthdaysNow')     { try{ return jsonResponse(manualSendBirthdaysNow()); }catch(err){ return jsonResponse({ success:false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'manualSendAnniversariesNow') { try{ return jsonResponse(manualSendAnniversariesNow()); }catch(err){ return jsonResponse({ success:false, error: toEnglishErrorMessage(err.message) }); } }
  if (body.action === 'getLastUploadDates')         { try{ return jsonResponse(getLastUploadDates()); }catch(err){ return jsonResponse({ success:false, error: toEnglishErrorMessage(err.message) }); } }

  return jsonResponse({ error: 'Unknown action' });
}

function jsonResponse(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ============================================================
// MANUAL "SEND AGAIN" \u2014 fail-safe manual trigger
// ------------------------------------------------------------
// Schedules a one-time trigger instead of running the send inline \u2014
// that gives it the same 6-minute execution budget the real daily
// trigger gets, instead of being squeezed into the Web App's much
// tighter 30-second response window. Nothing here duplicates the
// "already sent" check \u2014 sendDailyReminders/sendDailyBirthdayGreetings/
// sendDailyAnniversaryGreetings already skip any row whose tracking
// column shows today's date (or this year), so clicking twice \u2014 or
// clicking after some rows already sent automatically today \u2014 can
// never double-send to the same client.
// ============================================================
function manualSendDuesNow(){
  ScriptApp.newTrigger('sendDailyReminders').timeBased().after(1000).create();
  return { success: true, triggered: true };
}
function manualSendBirthdaysNow(){
  ScriptApp.newTrigger('sendDailyBirthdayGreetings').timeBased().after(1000).create();
  return { success: true, triggered: true };
}
function manualSendAnniversariesNow(){
  ScriptApp.newTrigger('sendDailyAnniversaryGreetings').timeBased().after(1000).create();
  return { success: true, triggered: true };
}

/* ============================================================
   PUSH PARSED ROWS FROM THE PARSER TOOL
   ------------------------------------------------------------
   OPTIMIZED: previously this rewrote the ENTIRE sheet (every
   existing row + new rows) on every single batch call, via
   data.concat(newRows) + one big setValues() over the whole
   table. That write cost scaled with TOTAL sheet size, so as
   the client list grew, every batch got slower \u2014 even though
   each batch only actually changes a small number of rows.
   Now: existing data is still read once (needed to detect
   duplicates and preserve Last Reminder Sent / Send Dues?),
   but only the rows that actually changed get written \u2014
   matched rows are updated in place one small range at a time,
   and brand-new rows are appended in a single bulk write right
   after the last existing row. Write cost now scales with
   batch size, not total sheet size.
   ============================================================ */
function pushDuesRows(rows){
  setupSheet();
  // Never save a source file's column-title row as a client, and clear
  // any that an older upload already saved (e.g. "Policy number").
  rows = (rows || []).filter(r => !cpIsDuesHeaderLike_(r && r.policyNumber, r && r.clientName, r && r.email));
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
  .getSheetByName("Dues Tracker");
  cpRemoveHeaderLikeRows_(sheet, row => cpIsDuesHeaderLike_(row[HEADERS.indexOf('Policy Number')], row[HEADERS.indexOf('Client Name')], row[HEADERS.indexOf('Email')]));

if (!sheet) {
  throw new Error("Sheet 'Dues Tracker' not found.");
}
  const data = sheet.getDataRange().getValues();
  const policyCol = HEADERS.indexOf('Policy Number');
  const lastReminderCol = HEADERS.indexOf('Last Reminder Sent');
  const sendDuesCol = HEADERS.indexOf('Send Dues?');
  const advanceReminderCol = HEADERS.indexOf('Advance Reminder Sent');
  const existingRowByPolicy = {};
  for (let i = 1; i < data.length; i++){
    existingRowByPolicy[String(data[i][policyCol])] = i;
  }
  // Use the sheet's actual current column count (its header row), same
  // fallback the original full-rewrite logic relied on \u2014 keeps this
  // working the same way on older sheets with fewer columns than
  // HEADERS, since setupSheet() above has already backfilled any
  // missing ones by this point.
  const numCols = data[0] ? data[0].length : HEADERS.length;

  let added = 0, updated = 0;
  const newRows = [];
  const updatedRowWrites = []; // { rowNumber, values } \u2014 only rows that actually changed

  rows.forEach(r => {
    const dueDateValue = r.dueDate ? new Date(r.dueDate) : '';
    const lapseDateValue = r.lapseDate ? new Date(r.lapseDate) : '';
    const issuedDateValue = r.issuedDate ? new Date(r.issuedDate) : '';
    // Row order must exactly match HEADERS: Policy Number, Client Name,
    // Email, Product, Premium Mode, Premium Amount, Fund Value, Due Date,
    // Policy Status, Last Reminder Sent, Send Dues?, Lapse Date, Issued Date,
    // Last Anniversary Sent (Year), Send Anniversary?, Advance Reminder Sent
    const rowValues = [r.policyNumber, r.clientName, r.email, r.product, r.premiumMode, r.premiumAmount, (r.fundValue || 0), dueDateValue, r.policyStatus, '', true, lapseDateValue, issuedDateValue, '', true, ''];
    const idx = existingRowByPolicy[String(r.policyNumber)];
    if (idx !== undefined){
      const lastReminderSent = data[idx][lastReminderCol];
      const sendDues = data[idx][sendDuesCol];
      const advanceReminderSent = advanceReminderCol !== -1 ? data[idx][advanceReminderCol] : '';
      rowValues[lastReminderCol] = lastReminderSent;
      rowValues[sendDuesCol] = sendDues;
      rowValues[advanceReminderCol] = advanceReminderSent;
      updatedRowWrites.push({ rowNumber: idx + 1, values: rowValues });
      updated++;
    } else {
      newRows.push(rowValues);
      added++;
    }
  });

  // Matched rows are scattered across the sheet, so each still needs
  // its own range write \u2014 but each one is now 1 row x numCols cells,
  // not the whole table.
  updatedRowWrites.forEach(w => {
    sheet.getRange(w.rowNumber, 1, 1, numCols).setValues([w.values]);
  });

  // Brand-new rows go in one bulk write right after the last existing row.
  if (newRows.length > 0){
    const startRow = data.length + 1;
    sheet.getRange(startRow, 1, newRows.length, numCols).setValues(newRows);
  }

  if (rows.length > 0){ recordUploadActivity(); recordDuesUploadTimestamp(); }
  return { added: added, updated: updated, total: rows.length };
}

function pushBirthdayRows(rows){
  setupBirthdaySheet();
  rows = (rows || []).filter(r => !cpIsBirthdayHeaderLike_(r && r.fullName, r && r.email));
  const sheet = getSpreadsheet().getSheetByName(BIRTHDAY_SHEET_NAME);
  cpRemoveHeaderLikeRows_(sheet, row => cpIsBirthdayHeaderLike_(row[BIRTHDAY_HEADERS.indexOf('Full Name')], row[BIRTHDAY_HEADERS.indexOf('Email')]));
  const data = sheet.getDataRange().getValues();
  const emailCol = BIRTHDAY_HEADERS.indexOf('Email');
  const lastSentCol = BIRTHDAY_HEADERS.indexOf('Last Greeting Sent (Year)');
  const sendBdayCol = BIRTHDAY_HEADERS.indexOf('Send Birthday?');
  const existingRowByEmail = {};
  for (let i = 1; i < data.length; i++){
    existingRowByEmail[String(data[i][emailCol]).toLowerCase()] = i;
  }
  const numCols = BIRTHDAY_HEADERS.length;

  let added = 0, updated = 0;
  const newRows = [];
  const updatedRowWrites = [];

  rows.forEach(r => {
    const dobValue = r.dateOfBirth ? new Date(r.dateOfBirth) : '';
    const rowValues = [r.fullName, r.email, r.contactNumber, r.location, dobValue, '', true];
    const idx = existingRowByEmail[String(r.email).toLowerCase()];
    if (idx !== undefined){
      const lastSent = data[idx][lastSentCol];
      const sendBday = data[idx][sendBdayCol];
      rowValues[lastSentCol] = lastSent;
      rowValues[sendBdayCol] = sendBday;
      updatedRowWrites.push({ rowNumber: idx + 1, values: rowValues });
      updated++;
    } else {
      newRows.push(rowValues);
      added++;
    }
  });

  updatedRowWrites.forEach(w => {
    sheet.getRange(w.rowNumber, 1, 1, numCols).setValues([w.values]);
  });

  if (newRows.length > 0){
    const startRow = data.length + 1;
    sheet.getRange(startRow, 1, newRows.length, numCols).setValues(newRows);
  }

  if (rows.length > 0){ recordUploadActivity(); recordBirthdayUploadTimestamp(); }
  return { added: added, updated: updated, total: rows.length };
}

/* ============================================================
   DAILY REMINDER CHECK
   ============================================================ */
function getTodayDateStr(){
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function bumpDailyStat(statKey){
  const props = PropertiesService.getScriptProperties();
  const todayStr = getTodayDateStr();
  const storedDate = props.getProperty(statKey + '_DATE');
  let count = (storedDate === todayStr) ? (Number(props.getProperty(statKey + '_COUNT')) || 0) : 0;
  count++;
  props.setProperty(statKey + '_DATE', todayStr);
  props.setProperty(statKey + '_COUNT', String(count));
}

function getDailyStat(statKey){
  const props = PropertiesService.getScriptProperties();
  const todayStr = getTodayDateStr();
  const storedDate = props.getProperty(statKey + '_DATE');
  if (storedDate !== todayStr) return 0;
  return Number(props.getProperty(statKey + '_COUNT')) || 0;
}

function countDueOnOffset(offsetDays){
  const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) return 0;
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const tz = Session.getScriptTimeZone();
  const targetDate = new Date();
  targetDate.setDate(targetDate.getDate() + offsetDays);
  const targetStr = Utilities.formatDate(targetDate, tz, 'yyyy-MM-dd');
  let count = 0;
  for (let i = 1; i < data.length; i++){
    const dueDate = data[i][col('Due Date')];
    if (!(dueDate instanceof Date)) continue;
    if (Utilities.formatDate(dueDate, tz, 'yyyy-MM-dd') === targetStr) count++;
  }
  return count;
}

function getDailyStats(){
  return {
    sent: getDailyStat('STAT_SENT'),
    failed: getDailyStat('STAT_FAILED'),
    dueToday: countDueOnOffset(0),
    dueTomorrow: countDueOnOffset(1)
  };
}

function sendDailyReminders(){
  const runLog = [];
  let matchedCount = 0, skippedAlreadySent = 0, sentCount = 0, failedCount = 0;

  try{
    if (!getAutoSendStatus().enabled){ runLog.push('EXIT: auto-send is OFF'); return; }
    if (!isAdvisorActive()){ runLog.push('EXIT: advisor inactive (hard-stop)'); return; }
    setupSheet(); // ensures the Advance Reminder Sent column exists before the loop below reads/writes it, same convention sendDailyAnniversaryGreetings already uses
    const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet){ runLog.push('EXIT: Dues Tracker sheet not found'); return; }
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const col = name => headers.indexOf(name);
    const tz = Session.getScriptTimeZone();
    const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

    const advanceDays = getAdvanceDays().advanceDays;
    const advanceTargetDate = new Date();
    advanceTargetDate.setDate(advanceTargetDate.getDate() + advanceDays);
    const advanceTargetStr = Utilities.formatDate(advanceTargetDate, tz, 'yyyy-MM-dd');

    const startMsg = 'START \u2014 today=' + todayStr + ' advanceDays=' + advanceDays + ' advanceTarget=' + advanceTargetStr + ' totalRows=' + (data.length - 1);
    Logger.log('[sendDailyReminders] ' + startMsg);
    runLog.push(startMsg);
    saveReminderRunLog(runLog);

    for (let i = 1; i < data.length; i++){
      const row = data[i];
      const sendDues = row[col('Send Dues?')];
      if (sendDues === false || sendDues === 'FALSE' || sendDues === 0 || sendDues === '0') continue;
      if (isLapsedStatus(row[col('Policy Status')])) continue;
      if (isPremiumNotDueStatus(row[col('Policy Status')])) continue; // Paid Up / Matured \u2014 no premium owed again
      if (isSinglePayMode(row[col('Premium Mode')])) continue; // no premium is ever due again after the initial payment
      const dueDate = row[col('Due Date')];
      if (!(dueDate instanceof Date)) continue;
      const dueDateStr = Utilities.formatDate(dueDate, tz, 'yyyy-MM-dd');

      let daysAhead;
      if (dueDateStr === advanceTargetStr) daysAhead = advanceDays;
      else if (dueDateStr === todayStr) daysAhead = 0;
      else continue;

      matchedCount++;
      const policyNumber = row[col('Policy Number')];

      const trackingColName = daysAhead === 0 ? 'Last Reminder Sent' : 'Advance Reminder Sent';
      const trackingCol = col(trackingColName);
      const lastSentStr = normalizeDateCellToYmd(row[trackingCol], tz);
      if (lastSentStr === todayStr){
        skippedAlreadySent++;
        const msg = 'SKIP (already sent today, ' + trackingColName + ') \u2014 policy=' + policyNumber + ' daysAhead=' + daysAhead + ' lastSent=' + lastSentStr;
        Logger.log('[sendDailyReminders] ' + msg);
        runLog.push(msg);
        continue;
      }

      try{
        const sent = sendReminderEmail(row, col, daysAhead);
        if (sent){
          sentCount++;
          bumpDailyStat('STAT_SENT');
          sheet.getRange(i + 1, trackingCol + 1).setValue(todayStr);
          const msg = 'SENT (' + trackingColName + ') \u2014 policy=' + policyNumber + ' daysAhead=' + daysAhead;
          Logger.log('[sendDailyReminders] ' + msg);
          runLog.push(msg);
          if (daysAhead === 0){
            advanceDueDate(sheet, i + 1, col, dueDate, row[col('Premium Mode')]);
          }
        } else {
          const msg = 'NOT SENT (sendReminderEmail returned false, no email on file?) \u2014 policy=' + policyNumber + ' daysAhead=' + daysAhead;
          Logger.log('[sendDailyReminders] ' + msg);
          runLog.push(msg);
        }
      }catch(err){
        failedCount++;
        const msg = 'ERROR \u2014 policy=' + policyNumber + ' daysAhead=' + daysAhead + ' error=' + (err && err.message ? err.message : String(err));
        Logger.log('[sendDailyReminders] ' + msg);
        runLog.push(msg);
        bumpDailyStat('STAT_FAILED');
      }
      saveReminderRunLog(runLog);
    }

    const endMsg = 'END \u2014 matched=' + matchedCount + ' sent=' + sentCount + ' failed=' + failedCount + ' skippedAlreadySent=' + skippedAlreadySent;
    Logger.log('[sendDailyReminders] ' + endMsg);
    runLog.push(endMsg);

  }catch(err){
    const msg = 'FATAL ERROR \u2014 run did not complete: ' + (err && err.message ? err.message : String(err));
    Logger.log('[sendDailyReminders] ' + msg);
    runLog.push(msg);
  }finally{
    saveReminderRunLog(runLog);
  }
}

function saveReminderRunLog(runLog){
  try{
    const tz = Session.getScriptTimeZone();
    const timestamp = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd'T'HH:mm:ss");
    let entries = runLog;
    if (entries.length > 40){
      entries = [entries[0]].concat(entries.slice(-39));
    }
    PropertiesService.getScriptProperties().setProperty('LAST_REMINDER_RUN_LOG', JSON.stringify({ timestamp: timestamp, entries: entries }));
  }catch(e){
  }
}

function getLastReminderRunLog(){
  const raw = PropertiesService.getScriptProperties().getProperty('LAST_REMINDER_RUN_LOG');
  if (!raw) return { timestamp: null, entries: [] };
  try{
    return JSON.parse(raw);
  }catch(e){
    return { timestamp: null, entries: [] };
  }
}

function sendReminderEmail(row, col, daysAhead){
  const email = row[col('Email')];
  if (!email) return false;
  const config = getBrandConfig();
  assertConfigured(config);

  const clientName = row[col('Client Name')];
  const product = row[col('Product')];
  const amount = row[col('Premium Amount')];
  const dueDate = row[col('Due Date')];
  const policyNumber = row[col('Policy Number')];
  const tz = Session.getScriptTimeZone();
  const subjectDate = Utilities.formatDate(dueDate, tz, 'MMMM d');
  let subject;
  if (daysAhead === 0){
    subject = 'PREMIUM DUE REMINDER - ' + subjectDate.toUpperCase();
  } else if (daysAhead === 1){
    subject = 'PREMIUM DUE REMINDER IN 1 DAY - ' + subjectDate.toUpperCase();
  } else {
    subject = 'PREMIUM DUE REMINDER IN ' + daysAhead + ' DAYS - ' + subjectDate.toUpperCase();
  }
  const htmlBody = buildReminderEmailHtml(clientName, policyNumber, product, amount, dueDate, config, daysAhead);

  const options = {
    htmlBody: htmlBody,
    name: config.senderName,
    inlineImages: getEmailImages(config)
  };
  if (config.contactEmail){
    if (!cpIsOwnAddress_(config.contactEmail)) options.cc = config.contactEmail;
    options.replyTo = config.contactEmail;
  }
  sendWithOptionalFromAlias(email, subject, options, config.contactEmail);
  return true;
}

function sendWithOptionalFromAlias(to, subject, options, fromAlias){
  if (fromAlias){
    try{
      const aliasOptions = Object.assign({}, options, { from: fromAlias });
      GmailApp.sendEmail(to, subject, '', aliasOptions);
      return;
    }catch(err){
    }
  }
  GmailApp.sendEmail(to, subject, '', options);
}

function getEmailImages(config){
  return {
    headerImg: cpGetImageBlob_(config.headerImageFileId).setName('header.png'),
    footerImg: cpGetImageBlob_(config.footerImageFileId).setName('footer.png')
  };
}

const MARIA_STYLE_PREFIXES = ['ma', 'maria'];

function firstNameOnly(rawName){
  const name = String(rawName || '').trim();
  if (!name) return '';
  const commaIdx = name.indexOf(',');
  const rest = commaIdx !== -1 ? name.slice(commaIdx + 1).trim() : name;
  const words = rest.split(/\s+/).filter(Boolean);
  if (words.length === 0) return '';
  const firstWordNormalized = words[0].toLowerCase().replace(/\.$/, '');
  if (MARIA_STYLE_PREFIXES.includes(firstWordNormalized) && words.length > 1){
    return words[1];
  }
  return words[0];
}

function buildReminderEmailHtml(clientName, policyNumber, product, amount, dueDate, config, daysAhead){
  const tz = Session.getScriptTimeZone();
  const formattedAmount = 'PHP ' + Number(amount).toLocaleString('en-PH', { minimumFractionDigits: 2 });
  const formattedDate = Utilities.formatDate(dueDate, tz, 'MMMM d, yyyy');
  const greetingName = firstNameOnly(clientName);

  let openingLine;
  if (daysAhead === 0){
    openingLine = 'This is a friendly reminder that your premium payment is due <strong>today</strong>.';
  } else if (daysAhead === 1){
    openingLine = 'This is a friendly reminder that your premium payment is due <strong>tomorrow, ' + formattedDate + '</strong>.';
  } else {
    openingLine = 'This is a friendly reminder that your premium payment is due in <strong>' + daysAhead + ' days, on ' + formattedDate + '</strong>.';
  }
  const closingLine = daysAhead === 0
    ? 'Please settle this at your earliest convenience to keep your policy in force. If you have already made this payment, kindly disregard this reminder.'
    : 'Please prepare your payment in advance to keep your policy in force. If you have already made this payment, kindly disregard this reminder.';

  return wrapEmailHtmlDocument(''
    + '<div style="font-family:Arial,sans-serif;max-width:480px;margin:0 auto;border:1px solid #E7DFCF;border-radius:10px;overflow:hidden;">'
    + '  <img src="cid:headerImg" alt="Header" style="width:100%;display:block;">'
    + '  <div style="padding:24px;background:#FDF8F0;color:#1C2A38;">'
    + '    <p>Hi ' + greetingName + ',</p>'
    + '    <p>' + openingLine + '</p>'
    + '    <table style="width:100%;margin:16px 0;border-collapse:collapse;font-size:14px;">'
    + '      <tr><td style="padding:8px 0;color:#6B7280;">Policy Number</td><td style="text-align:right;font-weight:700;">' + policyNumber + '</td></tr>'
    + '      <tr><td style="padding:8px 0;color:#6B7280;">Product</td><td style="text-align:right;font-weight:700;">' + product + '</td></tr>'
    + '      <tr><td style="padding:8px 0;color:#6B7280;">Amount Due</td><td style="text-align:right;font-weight:700;color:#0C447C;">' + formattedAmount + '</td></tr>'
    + '      <tr><td style="padding:8px 0;color:#6B7280;">Due Date</td><td style="text-align:right;font-weight:700;">' + formattedDate + '</td></tr>'
    + '    </table>'
    + '    <p>' + closingLine + '</p>'
    + '    <div style="text-align:center;margin:22px 0;">'
    + '      <a href="' + config.payLink + '" style="display:inline-block;background:#0C447C;color:#FFFFFF;text-decoration:none;padding:14px 30px;border-radius:8px;font-weight:700;font-size:14px;letter-spacing:.5px;">PAY ONLINE NOW</a>'
    + '    </div>'
    + '    <p style="text-align:center;font-size:14px;margin:20px 0 0;">Would you like to have a 15-Minute policy review with me online?</p>'
    + '    <div style="text-align:center;margin:14px 0 6px;">'
    + '      <a href="' + config.connectLink + '" style="display:inline-block;background:#C99A3B;color:#FFFFFF;text-decoration:none;padding:14px 30px;border-radius:8px;font-weight:700;font-size:14px;letter-spacing:.5px;">CONNECT WITH ME</a>'
    + '    </div>'
    + cpCoverageBlock_(config)
    + '    <p style="margin-top:20px;">Thank you,</p>'
    + '  </div>'
    + '  <img src="cid:footerImg" alt="Footer" style="width:100%;display:block;">'
    + '</div>');
}

function advanceDueDate(sheet, rowNum, col, currentDueDate, premiumMode){
  const newDate = new Date(currentDueDate.getTime());
  const mode = (premiumMode || '').trim();
  if (mode === 'Monthly')      newDate.setMonth(newDate.getMonth() + 1);
  else if (mode === 'Quarterly')   newDate.setMonth(newDate.getMonth() + 3);
  else if (mode === 'Half-Yearly') newDate.setMonth(newDate.getMonth() + 6);
  else if (mode === 'Yearly')      newDate.setFullYear(newDate.getFullYear() + 1);
  else return;
  sheet.getRange(rowNum, col('Due Date') + 1).setValue(newDate);
}

function previewReminderEmail(){
  const myEmail = Session.getActiveUser().getEmail();
  const config = getBrandConfig();
  assertConfigured(config);
  const daysAhead = getAdvanceDays().advanceDays;
  const tz = Session.getScriptTimeZone();
  const sampleDueDate = new Date();
  sampleDueDate.setDate(sampleDueDate.getDate() + daysAhead);
  const htmlBody = buildReminderEmailHtml('Dela Cruz, Juan Miguel', '0123456789', 'Sample Insurance Plan', 50000, sampleDueDate, config, daysAhead);
  const subjectDate = Utilities.formatDate(sampleDueDate, tz, 'MMMM d');
  const daysLabel = daysAhead === 0 ? '' : (daysAhead === 1 ? ' IN 1 DAY' : ' IN ' + daysAhead + ' DAYS');
  GmailApp.sendEmail(myEmail, 'PREVIEW, PREMIUM DUE REMINDER' + daysLabel + ' - ' + subjectDate.toUpperCase(), '', {
    htmlBody: htmlBody,
    name: config.senderName,
    inlineImages: getEmailImages(config)
  });
}

function sendDuesTestEmailToSelf(){
  const config = getBrandConfig();
  assertConfigured(config);
  const recipient = config.contactEmail;
  if (!recipient) throw new Error('Please set a Contact Email in Your Branding first, then try the test email again.');
  const daysAhead = getAdvanceDays().advanceDays;
  const tz = Session.getScriptTimeZone();
  const sampleDueDate = new Date();
  sampleDueDate.setDate(sampleDueDate.getDate() + daysAhead);
  const htmlBody = buildReminderEmailHtml('Dela Cruz, Juan Miguel', '0123456789', 'Sample Insurance Plan', 50000, sampleDueDate, config, daysAhead);
  const subjectDate = Utilities.formatDate(sampleDueDate, tz, 'MMMM d');
  const daysLabel = daysAhead === 0 ? '' : (daysAhead === 1 ? ' IN 1 DAY' : ' IN ' + daysAhead + ' DAYS');
  sendWithOptionalFromAlias(recipient, 'TEST, PREMIUM DUE REMINDER' + daysLabel + ' - ' + subjectDate.toUpperCase(), {
    htmlBody: htmlBody,
    name: config.senderName,
    inlineImages: getEmailImages(config)
  }, config.contactEmail);
  return { success: true, sentTo: recipient };
}

/* ============================================================
   BIRTHDAY GREETINGS
   ============================================================ */

function getBirthdaysTodayRows(){
  const sheet = getSpreadsheet().getSheetByName(BIRTHDAY_SHEET_NAME);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const tz = Session.getScriptTimeZone();
  const today = new Date();
  const todayParts = getLocalDateParts(today, tz);
  const currentYearStr = String(todayParts.year);
  const result = [];
  for (let i = 1; i < data.length; i++){
    const row = data[i];
    const dob = row[col('Date of Birth')];
    if (!(dob instanceof Date)) continue;
    const dobParts = getLocalDateParts(dob, tz);
    if (dobParts.month === todayParts.month && dobParts.day === todayParts.day){
      const lastGreetingYear = String(row[col('Last Greeting Sent (Year)')] || '');
      const wasSentThisYear = lastGreetingYear === currentYearStr;
      result.push({
        fullName: row[col('Full Name')],
        email: row[col('Email')],
        location: row[col('Location')],
        dobFormatted: Utilities.formatDate(dob, tz, 'MMMM d'),
        lastGreetingSent: wasSentThisYear ? lastGreetingYear : ''
      });
    }
  }
  return result;
}

function countBirthdaysOnOffset(offsetDays){
  const sheet = getSpreadsheet().getSheetByName(BIRTHDAY_SHEET_NAME);
  if (!sheet) return 0;
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const tz = Session.getScriptTimeZone();
  const target = new Date();
  target.setDate(target.getDate() + offsetDays);
  const targetParts = getLocalDateParts(target, tz);
  let count = 0;
  for (let i = 1; i < data.length; i++){
    const dob = data[i][col('Date of Birth')];
    if (!(dob instanceof Date)) continue;
    const dobParts = getLocalDateParts(dob, tz);
    if (dobParts.month === targetParts.month && dobParts.day === targetParts.day) count++;
  }
  return count;
}

function getBirthdayDailyStats(){
  return {
    sent: getDailyStat('BDAY_STAT_SENT'),
    failed: getDailyStat('BDAY_STAT_FAILED'),
    birthdaysToday: countBirthdaysOnOffset(0),
    birthdaysTomorrow: countBirthdaysOnOffset(1)
  };
}

function sendDailyBirthdayGreetings(){
  const runLog = [];
  let sentCount = 0, failedCount = 0, matchedCount = 0;

  try{
    if (!getBirthdayAutoSendStatus().enabled){ runLog.push('EXIT: auto-send is OFF'); return; }
    if (!isAdvisorActive()){ runLog.push('EXIT: advisor inactive (hard-stop)'); return; }
    const sheet = getSpreadsheet().getSheetByName(BIRTHDAY_SHEET_NAME);
    if (!sheet){ runLog.push('EXIT: Birthday Tracker sheet not found'); return; }
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const col = name => headers.indexOf(name);
    const tz = Session.getScriptTimeZone();
    const today = new Date();
    const todayParts = getLocalDateParts(today, tz);
    const currentYearStr = String(todayParts.year);

    const startMsg = 'START \u2014 today=' + Utilities.formatDate(today, tz, 'yyyy-MM-dd') + ' totalRows=' + (data.length - 1);
    Logger.log('[sendDailyBirthdayGreetings] ' + startMsg);
    runLog.push(startMsg);
    saveBirthdayRunLog(runLog);

    for (let i = 1; i < data.length; i++){
      const row = data[i];
      const sendBday = row[col('Send Birthday?')];
      if (sendBday === false || sendBday === 'FALSE' || sendBday === 0 || sendBday === '0') continue;
      const dob = row[col('Date of Birth')];
      if (!(dob instanceof Date)) continue;
      const dobParts = getLocalDateParts(dob, tz);
      if (dobParts.month !== todayParts.month || dobParts.day !== todayParts.day) continue;
      const lastSentYear = String(row[col('Last Greeting Sent (Year)')] || '');
      if (lastSentYear === currentYearStr) continue;

      matchedCount++;
      const fullName = row[col('Full Name')];

      try{
        const sent = sendBirthdayEmail(row, col);
        if (sent){
          sentCount++;
          bumpDailyStat('BDAY_STAT_SENT');
          sheet.getRange(i + 1, col('Last Greeting Sent (Year)') + 1).setValue(currentYearStr);
          const msg = 'SENT \u2014 name=' + fullName;
          Logger.log('[sendDailyBirthdayGreetings] ' + msg);
          runLog.push(msg);
        } else {
          const msg = 'NOT SENT (no email on file?) \u2014 name=' + fullName;
          Logger.log('[sendDailyBirthdayGreetings] ' + msg);
          runLog.push(msg);
        }
      }catch(err){
        failedCount++;
        bumpDailyStat('BDAY_STAT_FAILED');
        const msg = 'ERROR \u2014 name=' + fullName + ' error=' + (err && err.message ? err.message : String(err));
        Logger.log('[sendDailyBirthdayGreetings] ' + msg);
        runLog.push(msg);
      }
      saveBirthdayRunLog(runLog);
    }

    const endMsg = 'END \u2014 matched=' + matchedCount + ' sent=' + sentCount + ' failed=' + failedCount;
    Logger.log('[sendDailyBirthdayGreetings] ' + endMsg);
    runLog.push(endMsg);

  }catch(err){
    const msg = 'FATAL ERROR \u2014 run did not complete: ' + (err && err.message ? err.message : String(err));
    Logger.log('[sendDailyBirthdayGreetings] ' + msg);
    runLog.push(msg);
  }finally{
    saveBirthdayRunLog(runLog);
  }
}

function saveBirthdayRunLog(runLog){
  try{
    const tz = Session.getScriptTimeZone();
    const timestamp = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd'T'HH:mm:ss");
    let entries = runLog;
    if (entries.length > 40){
      entries = [entries[0]].concat(entries.slice(-39));
    }
    PropertiesService.getScriptProperties().setProperty('LAST_BIRTHDAY_RUN_LOG', JSON.stringify({ timestamp: timestamp, entries: entries }));
  }catch(e){
  }
}

function getLastBirthdayRunLog(){
  const raw = PropertiesService.getScriptProperties().getProperty('LAST_BIRTHDAY_RUN_LOG');
  if (!raw) return { timestamp: null, entries: [] };
  try{
    return JSON.parse(raw);
  }catch(e){
    return { timestamp: null, entries: [] };
  }
}

function sendBirthdayEmail(row, col){
  const email = row[col('Email')];
  if (!email) return false;
  const config = getBrandConfig();
  assertConfiguredForBirthday(config);
  const fullName = row[col('Full Name')];
  const subject = 'HAPPY BIRTHDAY FROM ' + (config.senderName || 'YOUR ADVISOR').toUpperCase() + '!';
  const htmlBody = buildBirthdayEmailHtml(fullName, config);

  const options = {
    htmlBody: htmlBody,
    name: config.senderName,
    inlineImages: getEmailImages(config)
  };
  if (config.contactEmail){
    if (!cpIsOwnAddress_(config.contactEmail)) options.cc = config.contactEmail;
    options.replyTo = config.contactEmail;
  }
  sendWithOptionalFromAlias(email, subject, options, config.contactEmail);
  return true;
}

/* ============================================================
   POLICY ANNIVERSARY GREETER
   ============================================================ */

// Excludes a policy from BOTH Premium Due reminders and Anniversary
// greetings \u2014 reserved for statuses meaning the policy is truly
// closed or the client is unreachable: Lapsed, Surrendered, and Dead/
// Deceased. Matched as substrings, so "Surrendered - Cash Value",
// "Death Claim 2025", etc. all still match regardless of exact
// phrasing. Note 'death' and 'dead' are both listed explicitly on
// purpose \u2014 "death" does NOT contain "dead" as a substring (the 4th
// letter differs, t vs d), so checking only 'dead' would silently
// miss a status that literally reads "Death".
//
// Paid Up and Matured are deliberately NOT included here \u2014 see
// isPremiumNotDueStatus below. Both mean no premium payment is owed
// again, but the policy itself is still valid, so the client's policy
// anniversary is still genuinely worth celebrating; only the "your
// premium is due" reminder is wrong for them, not every automated
// email.
function isLapsedStatus(policyStatus){
  const s = String(policyStatus || '').toLowerCase();
  return s.includes('lapsed') || s.includes('lapse')
      || s.includes('surrender')
      || s.includes('dead') || s.includes('deceased') || s.includes('death');
}

// Paid Up / Matured: no premium is ever due again, but the policy is
// still active \u2014 checked only for Premium Due reminders (both the
// dashboard preview and the actual sender), never for Anniversary
// greetings, unlike isLapsedStatus above which correctly excludes
// from both.
function isPremiumNotDueStatus(policyStatus){
  const s = String(policyStatus || '').toLowerCase();
  return s.includes('paid up') || s.includes('paid-up') || s.includes('paidup')
      || s.includes('matured') || s.includes('maturity');
}

// Single Pay is a Premium Mode value (same column as Monthly/
// Quarterly/Yearly), not a Policy Status \u2014 a Single Pay policy is
// still fully active, just paid in full upfront, so it's excluded
// from Premium Due reminders only, never from Anniversary greetings
// (that policy's anniversary is still worth celebrating). Real
// reason this matters: advanceDueDate() elsewhere in this file has no
// case for "Single Pay" \u2014 it only advances Monthly/Quarterly/Half-
// Yearly/Yearly \u2014 so a Single Pay row's Due Date never moves forward on its
// own, but it can still land on "due today" once and trigger a
// reminder for a payment that was never actually owed again.
function isSinglePayMode(premiumMode){
  return String(premiumMode || '').toLowerCase().includes('single pay');
}

function assertConfiguredForAnniversary(config){
  const required = ['senderName','headerImageFileId','footerImageFileId'];
  const missing = required.filter(key => !config[key]);
  if (missing.length > 0){
    throw new Error(
      'Branding not set up yet. Open the app, tap "Setup", fill in ' +
      '"Your branding" (missing: ' + missing.join(', ') + '), and tap ' +
      'SAVE BRANDING before anniversary greetings can be sent.'
    );
  }
}

function ordinalSuffix(n){
  const rem100 = n % 100;
  if (rem100 >= 11 && rem100 <= 13) return 'th';
  switch (n % 10){
    case 1: return 'st';
    case 2: return 'nd';
    case 3: return 'rd';
    default: return 'th';
  }
}

function getPolicyAnniversariesTodayRows(){
  setupSheet();
  const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const tz = Session.getScriptTimeZone();
  const today = new Date();
  const todayParts = getLocalDateParts(today, tz);
  const currentYear = todayParts.year;
  const currentYearStr = String(currentYear);
  const result = [];
  for (let i = 1; i < data.length; i++){
    const row = data[i];
    const issuedDate = row[col('Issued Date')];
    if (!(issuedDate instanceof Date)) continue;
    const issuedParts = getLocalDateParts(issuedDate, tz);
    if (issuedParts.month !== todayParts.month || issuedParts.day !== todayParts.day) continue;
    if (isLapsedStatus(row[col('Policy Status')])) continue;
    const yearsCount = currentYear - issuedParts.year;
    if (yearsCount <= 0) continue;
    const lastSentYear = String(row[col('Last Anniversary Sent (Year)')] || '');
    const wasSentThisYear = lastSentYear === currentYearStr;
    result.push({
      policyNumber: row[col('Policy Number')],
      clientName: row[col('Client Name')],
      email: row[col('Email')],
      product: row[col('Product')],
      issuedDateFormatted: Utilities.formatDate(issuedDate, tz, 'MMMM d, yyyy'),
      years: yearsCount,
      yearsLabel: yearsCount + ordinalSuffix(yearsCount) + ' Anniversary',
      lastAnniversarySent: wasSentThisYear ? lastSentYear : ''
    });
  }
  return result;
}

function countAnniversariesOnOffset(offsetDays){
  const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) return 0;
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const tz = Session.getScriptTimeZone();
  const target = new Date();
  target.setDate(target.getDate() + offsetDays);
  const targetParts = getLocalDateParts(target, tz);
  let count = 0;
  const statusCol = col('Policy Status');
  for (let i = 1; i < data.length; i++){
    const issuedDate = data[i][col('Issued Date')];
    if (!(issuedDate instanceof Date)) continue;
    if (isLapsedStatus(data[i][statusCol])) continue;
    const issuedParts = getLocalDateParts(issuedDate, tz);
    if (issuedParts.month === targetParts.month && issuedParts.day === targetParts.day && issuedParts.year < targetParts.year) count++;
  }
  return count;
}

function getAnniversaryDailyStats(){
  return {
    sent: getDailyStat('ANNIV_STAT_SENT'),
    failed: getDailyStat('ANNIV_STAT_FAILED'),
    anniversariesToday: countAnniversariesOnOffset(0),
    anniversariesTomorrow: countAnniversariesOnOffset(1)
  };
}

function sendDailyAnniversaryGreetings(){
  const runLog = [];
  let sentCount = 0, failedCount = 0, matchedCount = 0;

  try{
    if (!getAnniversaryAutoSendStatus().enabled){ runLog.push('EXIT: auto-send is OFF'); return; }
    if (!isAdvisorActive()){ runLog.push('EXIT: advisor inactive (hard-stop)'); return; }
    setupSheet();
    const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet){ runLog.push('EXIT: Dues Tracker sheet not found'); return; }
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const col = name => headers.indexOf(name);
    const tz = Session.getScriptTimeZone();
    const today = new Date();
    const todayParts = getLocalDateParts(today, tz);
    const currentYear = todayParts.year;
    const currentYearStr = String(currentYear);

    const startMsg = 'START \u2014 today=' + Utilities.formatDate(today, tz, 'yyyy-MM-dd') + ' totalRows=' + (data.length - 1);
    Logger.log('[sendDailyAnniversaryGreetings] ' + startMsg);
    runLog.push(startMsg);
    saveAnniversaryRunLog(runLog);

    for (let i = 1; i < data.length; i++){
      const row = data[i];
      const sendAnniv = row[col('Send Anniversary?')];
      if (sendAnniv === false || sendAnniv === 'FALSE' || sendAnniv === 0 || sendAnniv === '0') continue;
      const issuedDate = row[col('Issued Date')];
      if (!(issuedDate instanceof Date)) continue;
      const issuedParts = getLocalDateParts(issuedDate, tz);
      if (issuedParts.month !== todayParts.month || issuedParts.day !== todayParts.day) continue;
      if (isLapsedStatus(row[col('Policy Status')])) continue;
      const yearsCount = currentYear - issuedParts.year;
      if (yearsCount <= 0) continue;
      const lastSentYear = String(row[col('Last Anniversary Sent (Year)')] || '');
      if (lastSentYear === currentYearStr) continue;

      matchedCount++;
      const policyNumber = row[col('Policy Number')];

      try{
        const sent = sendAnniversaryEmail(row, col, yearsCount);
        if (sent){
          sentCount++;
          bumpDailyStat('ANNIV_STAT_SENT');
          sheet.getRange(i + 1, col('Last Anniversary Sent (Year)') + 1).setValue(currentYearStr);
          const msg = 'SENT \u2014 policy=' + policyNumber + ' years=' + yearsCount;
          Logger.log('[sendDailyAnniversaryGreetings] ' + msg);
          runLog.push(msg);
        } else {
          const msg = 'NOT SENT (no email on file?) \u2014 policy=' + policyNumber;
          Logger.log('[sendDailyAnniversaryGreetings] ' + msg);
          runLog.push(msg);
        }
      }catch(err){
        failedCount++;
        bumpDailyStat('ANNIV_STAT_FAILED');
        const msg = 'ERROR \u2014 policy=' + policyNumber + ' error=' + (err && err.message ? err.message : String(err));
        Logger.log('[sendDailyAnniversaryGreetings] ' + msg);
        runLog.push(msg);
      }
      saveAnniversaryRunLog(runLog);
    }

    const endMsg = 'END \u2014 matched=' + matchedCount + ' sent=' + sentCount + ' failed=' + failedCount;
    Logger.log('[sendDailyAnniversaryGreetings] ' + endMsg);
    runLog.push(endMsg);

  }catch(err){
    const msg = 'FATAL ERROR \u2014 run did not complete: ' + (err && err.message ? err.message : String(err));
    Logger.log('[sendDailyAnniversaryGreetings] ' + msg);
    runLog.push(msg);
  }finally{
    saveAnniversaryRunLog(runLog);
  }
}

function saveAnniversaryRunLog(runLog){
  try{
    const tz = Session.getScriptTimeZone();
    const timestamp = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd'T'HH:mm:ss");
    let entries = runLog;
    if (entries.length > 40){
      entries = [entries[0]].concat(entries.slice(-39));
    }
    PropertiesService.getScriptProperties().setProperty('LAST_ANNIVERSARY_RUN_LOG', JSON.stringify({ timestamp: timestamp, entries: entries }));
  }catch(e){
  }
}

function getLastAnniversaryRunLog(){
  const raw = PropertiesService.getScriptProperties().getProperty('LAST_ANNIVERSARY_RUN_LOG');
  if (!raw) return { timestamp: null, entries: [] };
  try{
    return JSON.parse(raw);
  }catch(e){
    return { timestamp: null, entries: [] };
  }
}

function sendAnniversaryEmail(row, col, years){
  const email = row[col('Email')];
  if (!email) return false;
  const config = getBrandConfig();
  assertConfiguredForAnniversary(config);
  const clientName = row[col('Client Name')];
  const subject = 'HAPPY POLICY ANNIVERSARY!';
  const htmlBody = buildAnniversaryEmailHtml(clientName, years, config);

  const options = {
    htmlBody: htmlBody,
    name: config.senderName,
    inlineImages: getEmailImages(config)
  };
  if (config.contactEmail){
    if (!cpIsOwnAddress_(config.contactEmail)) options.cc = config.contactEmail;
    options.replyTo = config.contactEmail;
  }
  sendWithOptionalFromAlias(email, subject, options, config.contactEmail);
  return true;
}

function buildAnniversaryEmailHtml(clientName, years, config){
  const greetingName = firstNameOnly(clientName);
  const yearsLabel = years + ordinalSuffix(years);

  const reviewBlock = config.reviewLink
    ? ('    <div style="text-align:center;margin:18px 0 6px;">'
      + '      <a href="' + config.reviewLink + '" style="display:inline-block;background:#0C447C;color:#FFFFFF;text-decoration:none;padding:14px 30px;border-radius:8px;font-weight:700;font-size:14px;letter-spacing:.5px;">SCHEDULE A 15-MIN POLICY REVIEW</a>'
      + '    </div>')
    : '';
  const connectBlock = config.connectLink
    ? ('    <div style="text-align:center;margin:10px 0 6px;">'
      + '      <a href="' + config.connectLink + '" style="display:inline-block;background:#C99A3B;color:#FFFFFF;text-decoration:none;padding:14px 30px;border-radius:8px;font-weight:700;font-size:14px;letter-spacing:.5px;">CONNECT WITH ME</a>'
      + '    </div>')
    : '';

  // {years} renders already-pluralized ("5 years" / "1 year") so an
  // advisor can write "{years} ago..." without handling plurals
  // themselves. {yearslabel} gives the ordinal form ("5th").
  const yearsText = years + ' year' + (years === 1 ? '' : 's');
  const defaultAnniversaryBodyHtml =
    '<p style="font-size:14px;">' + yearsText + ' ago, you took a step toward protecting what matters most. I\u2019ve been honored to walk that journey with you since, and I\u2019m grateful for your continued trust.</p>'
    + '<p style="font-size:14px;">A policy anniversary is also a great moment to check that your coverage still fits your life today. If you\u2019d like, let\u2019s take 15 minutes to go over it together.</p>';
  const anniversaryBodyHtml = (config.anniversaryMessage && String(config.anniversaryMessage).trim())
    ? renderCustomMessageParagraphs(config.anniversaryMessage, { firstname: greetingName, years: yearsText, yearslabel: yearsLabel })
    : defaultAnniversaryBodyHtml;

  return wrapEmailHtmlDocument(''
    + '<div style="font-family:Arial,sans-serif;max-width:480px;margin:0 auto;border:1px solid #E7DFCF;border-radius:10px;overflow:hidden;">'
    + '  <img src="cid:headerImg" alt="Header" style="width:100%;display:block;">'
    + '  <div style="padding:24px;background:#FDF8F0;color:#1C2A38;text-align:center;">'
    + '    <p style="font-size:18px;font-weight:700;color:#0C447C;margin:0 0 10px;">Happy ' + yearsLabel + ' Policy Anniversary, ' + greetingName + '! &#127881;</p>'
    + anniversaryBodyHtml
    + reviewBlock
    + connectBlock
    + cpCoverageBlock_(config)
    + '    <p style="margin-top:20px;text-align:left;">Warm regards,</p>'
    + '  </div>'
    + '  <img src="cid:footerImg" alt="Footer" style="width:100%;display:block;">'
    + '</div>');
}

function previewAnniversaryEmail(){
  const myEmail = Session.getActiveUser().getEmail();
  const config = getBrandConfig();
  assertConfiguredForAnniversary(config);
  const htmlBody = buildAnniversaryEmailHtml('Dela Cruz, Juan Miguel', 5, config);
  GmailApp.sendEmail(myEmail, 'PREVIEW \u2013 HAPPY POLICY ANNIVERSARY', '', {
    htmlBody: htmlBody,
    name: config.senderName,
    inlineImages: getEmailImages(config)
  });
}

function sendAnniversaryTestEmailToSelf(){
  const config = getBrandConfig();
  assertConfiguredForAnniversary(config);
  const recipient = config.contactEmail;
  if (!recipient) throw new Error('Please set a Contact Email in Your Branding first, then try the test email again.');
  const htmlBody = buildAnniversaryEmailHtml('Dela Cruz, Juan Miguel', 5, config);
  sendWithOptionalFromAlias(recipient, 'TEST \u2013 HAPPY POLICY ANNIVERSARY', {
    htmlBody: htmlBody,
    name: config.senderName,
    inlineImages: getEmailImages(config)
  }, config.contactEmail);
  return { success: true, sentTo: recipient };
}

function getAnniversaryAutoSendStatus(){
  const val = PropertiesService.getScriptProperties().getProperty('ANNIV_AUTO_SEND_ENABLED');
  return { enabled: val === null ? true : val === '1' };
}

function setAnniversaryAutoSendStatus(enabled){
  PropertiesService.getScriptProperties().setProperty('ANNIV_AUTO_SEND_ENABLED', enabled ? '1' : '0');
}

function createAnniversaryDailyTrigger(hour){
  hour = hour !== undefined ? hour : getSendHour().hour;
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'sendDailyAnniversaryGreetings') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendDailyAnniversaryGreetings')
    .timeBased()
    .everyDays(1)
    .atHour(hour)
    .create();
}

function ensureAnniversaryDailyTriggerExists(){
  const lock = LockService.getScriptLock();
  try{
    lock.waitLock(3000);
  }catch(e){
    return;
  }
  try{
    _rebuildTriggerIfStale('sendDailyAnniversaryGreetings', createAnniversaryDailyTrigger);
  }finally{
    lock.releaseLock();
  }
}

function setAnniversaryPreference(policyNumber, enabled){
  setupSheet();
  const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const policyCol = headers.indexOf('Policy Number');
  const sendCol = headers.indexOf('Send Anniversary?');
  for (let i = 1; i < data.length; i++){
    if (String(data[i][policyCol]) === String(policyNumber)){
      sheet.getRange(i + 1, sendCol + 1).setValue(enabled);
      return { success: true };
    }
  }
  return { success: false, error: 'Policy not found' };
}

/* ============================================================
   BROADCAST EMAIL
   ============================================================ */

function getRemainingEmailQuota(){
  return { remaining: MailApp.getRemainingDailyQuota() };
}

function sendBroadcastEmailBatch(rows, subject, htmlBody, attachments, useTemplate){
  const config = getBrandConfig();
  if (!config.senderName){
    throw new Error(
      'Branding not set up yet. Open the app, tap "Setup", fill in ' +
      '"Your branding" (missing: senderName), and tap SAVE BRANDING before broadcasts can be sent.'
    );
  }
  if (useTemplate && (!config.headerImageFileId || !config.footerImageFileId)){
    throw new Error(
      'You turned on "Use header & footer template" but haven\u2019t saved both a header and footer photo yet. ' +
      'Go to Settings \u2192 Branding Studio to add them, or turn the template toggle off to send without it.'
    );
  }

  let templateMB = 0;
  if (useTemplate){
    const headerBytes = cpGetImageBlob_(config.headerImageFileId).getBytes().length;
    const footerBytes = cpGetImageBlob_(config.footerImageFileId).getBytes().length;
    templateMB = (headerBytes + footerBytes) / (1024 * 1024);
  }

  const attachmentBytesTotal = (attachments || []).reduce((sum, a) => sum + Math.ceil((a.base64 || '').length * 0.75), 0);

  const dataUrlImagePattern = /<img[^>]+src="data:([^;]+);base64,([^"]+)"[^>]*>/g;
  const bodyInlineImages = {};
  let bodyImageCounter = 0;
  let processedHtmlBody = String(htmlBody || '').replace(dataUrlImagePattern, (fullMatch, mimeType, base64Data) => {
    const cid = 'bcBodyImg' + (bodyImageCounter++);
    try{
      const bytes = Utilities.base64Decode(base64Data);
      bodyInlineImages[cid] = Utilities.newBlob(bytes, mimeType, cid);
    }catch(e){
      return fullMatch;
    }
    return fullMatch.replace(/src="data:[^"]+"/, 'src="cid:' + cid + '"');
  });
  const processedHtmlBodyBytes = Utilities.newBlob(processedHtmlBody).getBytes().length;
  const bodyImageBytesTotal = Object.values(bodyInlineImages).reduce((sum, blob) => sum + blob.getBytes().length, 0);
  const MIME_ENCODING_OVERHEAD = 1.37;
  const totalMB = ((processedHtmlBodyBytes / (1024 * 1024)) + (bodyImageBytesTotal / (1024 * 1024)) + templateMB + (attachmentBytesTotal / (1024 * 1024))) * MIME_ENCODING_OVERHEAD;
  if (totalMB > 2){
    throw new Error(
      'This message is too large (~' + totalMB.toFixed(2) + 'MB total once encoded for sending, including any inserted photos, the header/footer template, and attachments) to send reliably. ' +
      'Remove an inline image or attachment, or turn off "Use header & footer template", then try again.'
    );
  }
  if (useTemplate && (templateMB * MIME_ENCODING_OVERHEAD) > 1){
    throw new Error(
      'Your saved header/footer photos are too large (~' + (templateMB * MIME_ENCODING_OVERHEAD).toFixed(2) + 'MB combined once encoded for sending) to embed in every email of this broadcast. ' +
      'Go to Settings \u2192 Branding Studio and re-upload your header and footer photos \u2014 they\u2019ll now be compressed automatically to a safe size. ' +
      'Or turn off "Use header & footer template" for this broadcast and send without it.'
    );
  }

  const blobs = (attachments || []).map(a => {
    const bytes = Utilities.base64Decode(a.base64);
    return Utilities.newBlob(bytes, a.mimeType || 'application/octet-stream', a.filename || 'attachment');
  });

  const wrappedBody = useTemplate
    ? '<div style="font-family:Arial,sans-serif;max-width:480px;margin:0 auto;border:1px solid #E7DFCF;border-radius:10px;overflow:hidden;">'
      + '<img src="cid:headerImg" alt="Header" style="width:100%;display:block;">'
      + '<div style="padding:24px;background:#FDF8F0;color:#1C2A38;">' + processedHtmlBody + '</div>'
      + '<img src="cid:footerImg" alt="Footer" style="width:100%;display:block;">'
      + '</div>'
    : processedHtmlBody;

  let sent = 0, failed = 0;
  const failedEmails = [];
  const sentEmails = [];
  const failureReasons = [];
  let quotaExhausted = false;

  rows.forEach(r => {
    if (!r.email) {
      failed++;
      failureReasons.push({ email: '(blank)', reason: 'No email address on file for this client.' });
      return;
    }
    if (quotaExhausted){
      failed++;
      failedEmails.push(r.email);
      failureReasons.push({ email: r.email, reason: 'Not attempted \u2014 daily sending quota was already exhausted earlier in this send.' });
      return;
    }
    try{
      const firstName = firstNameOnly(r.clientName) || 'there';
      const styledFirstName = '<span style="font-weight:700;color:#000000;">' + firstName + '</span>';
      const personalizedBody = wrappedBody.replace(/\{firstname\}/gi, styledFirstName);

      const options = {
        htmlBody: personalizedBody,
        name: config.senderName,
      };
      const combinedInlineImages = Object.assign({}, useTemplate ? getEmailImages(config) : {}, bodyInlineImages);
      if (Object.keys(combinedInlineImages).length > 0) options.inlineImages = combinedInlineImages;
      if (blobs.length > 0) options.attachments = blobs;
      if (config.contactEmail){
        if (!cpIsOwnAddress_(config.contactEmail)) options.cc = config.contactEmail;
        options.replyTo = config.contactEmail;
      }
      sendWithOptionalFromAlias(r.email, subject, options, config.contactEmail);
      sent++;
      sentEmails.push(r.email);
    }catch(err){
      failed++;
      failedEmails.push(r.email);
      const translatedReason = toEnglishErrorMessage(err.message || String(err));
      const isSizeRelated = /too large|limit exceeded|laki ng body/i.test(translatedReason);
      const diagnosticSuffix = isSizeRelated
        ? ' [diagnostic: htmlBody=' + (processedHtmlBodyBytes/1024).toFixed(0) + 'KB, bodyImages=' + (bodyImageBytesTotal/1024/1024).toFixed(2) + 'MB, template=' + templateMB.toFixed(2) + 'MB, attachments=' + (attachmentBytesTotal/1024/1024).toFixed(2) + 'MB, precheck total=' + totalMB.toFixed(2) + 'MB]'
        : '';
      failureReasons.push({ email: r.email, reason: translatedReason + diagnosticSuffix });
      if (/quota|invoked too many times|masyadong madaming beses.*araw|\u8abf\u7528\u6b21\u6578\u904e\u591a|\u8c03\u7528\u6b21\u6570\u8fc7\u591a/i.test(err.message || '')){
        quotaExhausted = true;
      }
    }
  });

  if (sentEmails.length > 0){
    try{ recordBroadcastSentTo(subject, sentEmails); }
    catch(e){ }
  }

  return { sent: sent, failed: failed, failedEmails: failedEmails, failureReasons: failureReasons, total: rows.length, quotaExhausted: quotaExhausted };
}

/* ============================================================
   BROADCAST LOG \u2014 "already sent this subject" exclusion
   ============================================================ */
const BROADCAST_LOG_TAB_NAME = 'Broadcast Log';
const BROADCAST_LOG_HEADERS = ['Timestamp', 'Subject', 'Email'];

function getBroadcastLogTab(){
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(BROADCAST_LOG_TAB_NAME);
  if (!sheet){
    sheet = ss.insertSheet(BROADCAST_LOG_TAB_NAME);
    sheet.appendRow(BROADCAST_LOG_HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function normalizeSubjectForMatch(subject){
  return String(subject || '').trim().toLowerCase();
}

function recordBroadcastSentTo(subject, emails){
  if (!emails || emails.length === 0) return;
  // v17: two scheduled broadcasts can fire in the same minute. Without a lock
  // both read the same "last row" and the second write overwrites the first
  // one's log lines, so those people would not be greyed out as already sent.
  const lock = LockService.getScriptLock();
  let locked = false;
  try{ lock.waitLock(30000); locked = true; }catch(e){ /* write anyway, as before */ }
  try{
    const sheet = getBroadcastLogTab();
    const now = new Date();
    const startRow = sheet.getLastRow() + 1;
    const rows = emails.map(email => [now, subject, email]);
    sheet.getRange(startRow, 1, rows.length, 3).setValues(rows);
    SpreadsheetApp.flush();
  } finally {
    if (locked){ try{ lock.releaseLock(); }catch(e){} }
  }
}

function getSentEmailsForSubject(subject){
  const target = normalizeSubjectForMatch(subject);
  if (!target) return jsonResponse({ emails: [], queued: [] });

  const matched = new Set();
  const sheet = getBroadcastLogTab();
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2){
    const data = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
    for (let i = 0; i < data.length; i++){
      if (normalizeSubjectForMatch(data[i][1]) === target){
        matched.add(String(data[i][2]).trim().toLowerCase());
      }
    }
  }
  // v17: also report people sitting in a PENDING scheduled broadcast with
  // this same subject, so a second batch can't pick them again.
  let queued = [];
  try{ queued = getQueuedForSubject_(target, matched); }catch(err){ queued = []; }
  return jsonResponse({ emails: Array.from(matched), queued: queued });
}

// Recipients still waiting in scheduled broadcasts (status scheduled or
// sending) whose subject matches. For a broadcast part-way through, only the
// rows not yet processed are queued. Anyone already in the Broadcast Log is
// skipped (they show as already sent instead).
function getQueuedForSubject_(target, alreadySentSet){
  const sheet = setupScheduleSheet();
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0];
  const col = n => headers.indexOf(n);
  const cStatus = col('Status'), cSubject = col('Subject'), cPayload = col('PayloadJSON'),
        cWhen = col('Scheduled For'), cSent = col('SentCount'), cFail = col('FailedCount');
  const seen = {};
  const out = [];
  for (let i = 1; i < data.length; i++){
    const status = String(data[i][cStatus] || '').toLowerCase();
    if (status !== 'scheduled' && status !== 'sending') continue;
    if (normalizeSubjectForMatch(data[i][cSubject]) !== target) continue;
    let rows = [];
    try{ rows = (JSON.parse(data[i][cPayload] || '{}').rows) || []; }catch(e){ continue; }
    const done = (Number(data[i][cSent]) || 0) + (Number(data[i][cFail]) || 0);
    const when = data[i][cWhen] instanceof Date ? data[i][cWhen].toISOString() : String(data[i][cWhen] || '');
    rows.slice(done).forEach(r => {
      const em = String((r && r.email) || '').trim().toLowerCase();
      if (!em || seen[em] || (alreadySentSet && alreadySentSet.has(em))) return;
      seen[em] = true;
      out.push({ email: em, scheduledFor: when });
    });
  }
  return out;
}

/* ============================================================
   SCHEDULED BROADCASTS
   ============================================================ */

function scheduleBroadcast(scheduledFor, payload){
  const scheduledDate = new Date(scheduledFor);
  if (isNaN(scheduledDate.getTime())){
    throw new Error('Invalid scheduled date/time.');
  }
  if (scheduledDate.getTime() <= Date.now()){
    throw new Error('Scheduled time must be in the future.');
  }

  const sheet = setupScheduleSheet();
  const scheduleId = Utilities.getUuid();
  const payloadJson = JSON.stringify(payload || {});

  const trigger = ScriptApp.newTrigger('runScheduledBroadcastTrigger')
    .timeBased()
    .at(scheduledDate)
    .create();
  const triggerId = trigger.getUniqueId();

  sheet.appendRow([
    scheduleId,
    scheduledDate,
    payload && payload.subject || '',
    payloadJson,
    triggerId,
    'scheduled',
    new Date(),
    '',
    ''
  ]);

  return { success: true, scheduleId: scheduleId, scheduledFor: scheduledDate.toISOString() };
}

const SCHEDULED_BROADCAST_MAX_RUNTIME_MS = 4.5 * 60 * 1000;

function runScheduledBroadcastTrigger(e){
  const triggerId = e && e.triggerUid ? e.triggerUid : null;
  const sheet = setupScheduleSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);

  let rowIndex = -1;
  for (let i = 1; i < data.length; i++){
    if (triggerId && String(data[i][col('TriggerId')]) === String(triggerId)){
      rowIndex = i;
      break;
    }
  }

  if (triggerId){
    ScriptApp.getProjectTriggers().forEach(t => {
      if (t.getUniqueId() === triggerId) ScriptApp.deleteTrigger(t);
    });
  }

  if (rowIndex === -1) return;

  const rowNum = rowIndex + 1;
  const status = data[rowIndex][col('Status')];
  if (status === 'cancelled'){
    return;
  }

  if (!isAdvisorActive()){
    sheet.getRange(rowNum, col('Status') + 1).setValue('skipped');
    sheet.getRange(rowNum, col('Error') + 1).setValue('Advisor inactive (no recent upload) \u2014 broadcast skipped');
    return;
  }

  const startTime = Date.now();
  const sentCountCol = col('SentCount');
  const failedCountCol = col('FailedCount');
  const alreadySent = Number(data[rowIndex][sentCountCol]) || 0;
  const alreadyFailed = Number(data[rowIndex][failedCountCol]) || 0;

  try{
    const payload = JSON.parse(data[rowIndex][col('PayloadJSON')] || '{}');
    const allRows = payload.rows || [];
    const remainingRows = allRows.slice(alreadySent + alreadyFailed);

    if (remainingRows.length === 0){
      sheet.getRange(rowNum, col('Status') + 1).setValue('sent');
      sheet.getRange(rowNum, col('Sent At') + 1).setValue(new Date());
      return;
    }

    const CHUNK_SIZE = 10;
    let chunkSent = 0, chunkFailed = 0;
    const chunkFailureReasons = [];

    for (let i = 0; i < remainingRows.length; i += CHUNK_SIZE){
      if (Date.now() - startTime > SCHEDULED_BROADCAST_MAX_RUNTIME_MS){
        break;
      }
      const batchSlice = remainingRows.slice(i, i + CHUNK_SIZE);
      const batchResult = sendBroadcastEmailBatch(
        batchSlice,
        payload.subject || '',
        payload.htmlBody || '',
        payload.attachments || [],
        payload.useTemplate
      );
      chunkSent += batchResult.sent;
      chunkFailed += batchResult.failed;
      if (batchResult.failureReasons) chunkFailureReasons.push(...batchResult.failureReasons);
    }

    const newSentCount = alreadySent + chunkSent;
    const newFailedCount = alreadyFailed + chunkFailed;
    const totalProcessed = newSentCount + newFailedCount;
    const stillRemaining = allRows.length - totalProcessed;

    sheet.getRange(rowNum, sentCountCol + 1).setValue(newSentCount);
    sheet.getRange(rowNum, failedCountCol + 1).setValue(newFailedCount);

    if (chunkFailureReasons.length > 0){
      const existingError = String(data[rowIndex][col('Error')] || '');
      const newErrorText = chunkFailureReasons.map(fr => fr.email + ': ' + fr.reason).join(' | ');
      sheet.getRange(rowNum, col('Error') + 1).setValue(
        existingError ? existingError + ' | ' + newErrorText : newErrorText
      );
    }

    if (stillRemaining > 0){
      const continuationTrigger = ScriptApp.newTrigger('runScheduledBroadcastTrigger')
        .timeBased()
        .after(5000)
        .create();
      sheet.getRange(rowNum, col('TriggerId') + 1).setValue(continuationTrigger.getUniqueId());
      sheet.getRange(rowNum, col('Status') + 1).setValue('sending');
    } else {
      const allFailed = newSentCount === 0 && newFailedCount > 0;
      sheet.getRange(rowNum, col('Status') + 1).setValue(allFailed ? 'failed' : 'sent');
      sheet.getRange(rowNum, col('Sent At') + 1).setValue(new Date());
      if (newFailedCount > 0){
        // v17: tell the advisor, once, that this broadcast finished with failures.
        const errNow = String(sheet.getRange(rowNum, col('Error') + 1).getValue() || '');
        sendBroadcastAlertEmail_({
          subject: payload.subject || '', scheduledFor: data[rowIndex][col('Scheduled For')],
          finishedAt: new Date(), sent: newSentCount, failed: newFailedCount, errorText: errNow
        });
      }
    }
  }catch(err){
    const failMsg = toEnglishErrorMessage(err.message || String(err));
    sheet.getRange(rowNum, col('Status') + 1).setValue('failed');
    sheet.getRange(rowNum, col('Error') + 1).setValue(failMsg);
    try{
      sendBroadcastAlertEmail_({
        subject: String(data[rowIndex][col('Subject')] || ''), scheduledFor: data[rowIndex][col('Scheduled For')],
        finishedAt: new Date(), sent: Number(data[rowIndex][sentCountCol]) || 0,
        failed: Math.max(1, Number(data[rowIndex][failedCountCol]) || 0), errorText: failMsg, wholeRunFailed: true
      });
    }catch(e2){}
  }
}

/* ============================================================
   BROADCAST FAILURE ALERT (v17)
   ------------------------------------------------------------
   One email to the advisor's Contact Email when a scheduled broadcast
   finishes with failures. Never sent for fully successful broadcasts,
   and a problem sending the alert must never break the broadcast run.
   ============================================================ */
function sendBroadcastAlertEmail_(info){
  try{
    const config = getBrandConfig();
    const to = config.contactEmail;
    if (!to) return;
    const tz = Session.getScriptTimeZone();
    const fmt = d => { try{ return Utilities.formatDate(new Date(d), tz, "EEE, MMM d '\u00b7' h:mm a"); }catch(e){ return String(d || ''); } };
    // Error column looks like "email: reason | email: reason" (plus a plain
    // message when the whole run failed).
    const failures = [];
    const reasonCount = {};
    String(info.errorText || '').split(' | ').forEach(part => {
      const m = part.match(/^\s*([^\s:@]+@[^\s:]+)\s*:\s*(.+)$/);
      if (m){
        failures.push(m[1]);
        const r = m[2].replace(/\s*\[diagnostic:.*$/, '').trim();
        reasonCount[r] = (reasonCount[r] || 0) + 1;
      }
    });
    let reason = 'See the Completed list in Client Pulse';
    const reasons = Object.keys(reasonCount).sort((a, b) => reasonCount[b] - reasonCount[a]);
    if (reasons.length) reason = reasons[0] + (reasons.length > 1 ? ' (and ' + (reasons.length - 1) + ' other reason' + (reasons.length > 2 ? 's' : '') + ')' : '');
    else if (info.wholeRunFailed && info.errorText) reason = String(info.errorText).slice(0, 200);
    const e = escapeHtmlForEmail;
    const shown = failures.slice(0, 10);
    const more = Math.max(0, info.failed - shown.length);
    const subj = String(info.subject || '(no subject)');
    const mailSubject = '\u26a0\ufe0f Scheduled broadcast needs attention: ' + info.failed + ' of ' + (info.sent + info.failed) + ' failed';

    const cell = 'padding:11px 0;border-bottom:1px solid #E6EAF1;';
    const row = (k, v, extra) => '<tr><td style="' + cell + 'color:#6B7691;width:38%;">' + k + '</td><td style="' + cell + 'font-weight:600;' + (extra || '') + '">' + v + '</td></tr>';
    const nameRows = shown.length
      ? shown.map(x => '<tr><td style="padding:10px 16px;border-bottom:1px solid #E6EAF1;color:#1F2A44;">' + e(x) + '</td></tr>').join('')
        + (more > 0 ? '<tr><td style="padding:10px 16px;color:#6B7691;">and ' + more + ' more \u2014 see Client Pulse</td></tr>' : '')
      : '<tr><td style="padding:10px 16px;color:#6B7691;">See the Completed list in Client Pulse for details.</td></tr>';
    const step = (n, t) => '<tr><td valign="top" style="padding:0 12px 8px 0;"><span style="display:inline-block;width:22px;height:22px;line-height:22px;text-align:center;background:#D9B25C;color:#0C2D5A;border-radius:50%;font-weight:700;font-size:12px;">' + n + '</span></td><td style="padding-bottom:8px;">' + t + '</td></tr>';

    const html =
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#EEF1F6;padding:28px 12px;"><tr><td align="center">' +
      '<table role="presentation" width="600" cellpadding="0" cellspacing="0" style="width:100%;max-width:600px;background:#FFFFFF;border-radius:14px;overflow:hidden;font-family:Segoe UI,Helvetica,Arial,sans-serif;color:#1F2A44;">' +
      '<tr><td style="background:#0C2D5A;padding:26px 32px 22px;"><div style="font-size:11px;letter-spacing:2px;color:#D9B25C;font-weight:700;">CLIENT PULSE &nbsp;&middot;&nbsp; BROADCAST ALERT</div>' +
      '<div style="font-size:22px;line-height:1.3;color:#FFFFFF;font-weight:700;margin-top:8px;">Your scheduled broadcast needs attention</div></td></tr>' +
      '<tr><td style="height:4px;background:#D9B25C;font-size:0;line-height:0;">&nbsp;</td></tr>' +
      '<tr><td style="padding:28px 32px 6px;"><p style="margin:0 0 16px;font-size:15px;line-height:1.6;">Hi,</p>' +
      '<p style="margin:0 0 20px;font-size:15px;line-height:1.6;">Your scheduled broadcast has finished, but some emails did not go out. Here is the summary.</p>' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:0 0 22px;"><tr>' +
      '<td width="50%" style="padding-right:6px;"><div style="background:#EAF7EF;border:1px solid #BFE5CC;border-radius:10px;padding:14px 16px;text-align:center;"><div style="font-size:28px;font-weight:700;color:#1E8E4E;line-height:1;">' + info.sent + '</div><div style="font-size:11px;letter-spacing:1px;color:#2F6B4B;margin-top:6px;font-weight:700;">SENT</div></div></td>' +
      '<td width="50%" style="padding-left:6px;"><div style="background:#FDEDEC;border:1px solid #F3C2BE;border-radius:10px;padding:14px 16px;text-align:center;"><div style="font-size:28px;font-weight:700;color:#C0392B;line-height:1;">' + info.failed + '</div><div style="font-size:11px;letter-spacing:1px;color:#8E3B33;margin-top:6px;font-weight:700;">FAILED</div></div></td></tr></table>' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="font-size:14px;line-height:1.5;border-top:1px solid #E6EAF1;">' +
      row('Subject line', e(subj)) + row('Scheduled for', e(fmt(info.scheduledFor))) + row('Finished at', e(fmt(info.finishedAt))) + row('Reason', e(reason), 'color:#C0392B;') +
      '</table></td></tr>' +
      '<tr><td style="padding:22px 32px 6px;"><div style="font-size:12px;letter-spacing:1.5px;color:#0C2D5A;font-weight:700;margin-bottom:10px;">NOT DELIVERED (' + info.failed + ')</div>' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#F7F8FB;border-radius:10px;font-size:14px;">' + nameRows + '</table></td></tr>' +
      '<tr><td style="padding:22px 32px 4px;"><div style="font-size:12px;letter-spacing:1.5px;color:#0C2D5A;font-weight:700;margin-bottom:10px;">WHAT TO DO NEXT</div>' +
      '<table role="presentation" cellpadding="0" cellspacing="0" style="font-size:14px;line-height:1.55;">' +
      step(1, 'Open Client Pulse, then go to <b>Broadcast &rsaquo; Completed</b>.') +
      step(2, 'Tap <b>Edit &amp; Resend</b> on this broadcast. Only the ' + info.failed + ' who did not receive it are selected, so nobody gets it twice.') +
      '</table></td></tr>' +
      '<tr><td align="center" style="padding:22px 32px 30px;"><a href="https://clientpulse.jccbusinesssolutions.com" style="display:inline-block;background:#0C2D5A;color:#FFFFFF;text-decoration:none;font-weight:700;font-size:14px;letter-spacing:1px;padding:14px 34px;border-radius:8px;border-bottom:3px solid #D9B25C;">OPEN CLIENT PULSE</a></td></tr>' +
      '<tr><td style="background:#F7F8FB;padding:18px 32px;border-top:1px solid #E6EAF1;font-size:12px;line-height:1.6;color:#7A849C;text-align:center;">You receive this alert only when a scheduled broadcast has failures.<br>Fully successful broadcasts send no alert.</td></tr>' +
      '</table></td></tr></table>';

    const text = 'Client Pulse broadcast alert\n\n' +
      'Subject: ' + subj + '\nScheduled for: ' + fmt(info.scheduledFor) + '\nFinished at: ' + fmt(info.finishedAt) + '\n' +
      'Sent: ' + info.sent + '   Failed: ' + info.failed + '\nReason: ' + reason + '\n\n' +
      (shown.length ? 'Not delivered:\n' + shown.join('\n') + (more > 0 ? '\nand ' + more + ' more' : '') + '\n\n' : '') +
      'Next: open Client Pulse > Broadcast > Completed and tap Edit & Resend.';
    GmailApp.sendEmail(to, mailSubject, text, { htmlBody: html, name: 'Client Pulse' });
  }catch(err){
    // never let an alert problem affect the broadcast itself
  }
}

// Lightweight list only \u2014 same fix as getDrafts above, and for the
// same reason: this feeds BOTH the Scheduled and Completed sections at
// once, and Completed accumulates indefinitely unless deleted, so this
// was the single largest source of wasted payload transfer on the
// whole Broadcast page. getSchedulePayload (below) fetches the real
// content for exactly one schedule, only when Resend/Edit & Resend is
// actually clicked.
function getScheduledBroadcasts(){
  const sheet = setupScheduleSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const result = [];
  for (let i = 1; i < data.length; i++){
    const row = data[i];
    result.push({
      scheduleId: row[col('Schedule ID')],
      scheduledFor: row[col('Scheduled For')] instanceof Date ? row[col('Scheduled For')].toISOString() : String(row[col('Scheduled For')]),
      subject: row[col('Subject')],
      status: row[col('Status')],
      createdAt: row[col('Created At')] instanceof Date ? row[col('Created At')].toISOString() : String(row[col('Created At')]),
      sentAt: row[col('Sent At')] instanceof Date ? row[col('Sent At')].toISOString() : String(row[col('Sent At')] || ''),
      error: row[col('Error')] || '',
      sentCount: Number(row[col('SentCount')]) || 0,
      failedCount: Number(row[col('FailedCount')]) || 0
    });
  }
  result.sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));
  return result;
}

// Full payload for exactly ONE schedule \u2014 called only when Resend or
// Edit & Resend is actually clicked, not as part of the list.
function getSchedulePayload(scheduleId){
  const sheet = setupScheduleSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  for (let i = 1; i < data.length; i++){
    if (String(data[i][col('Schedule ID')]) === String(scheduleId)){
      return { success: true, scheduleId: scheduleId, payload: JSON.parse(data[i][col('PayloadJSON')] || '{}') };
    }
  }
  return { success: false, error: 'Schedule not found.' };
}

function cancelScheduledBroadcast(scheduleId){
  const sheet = setupScheduleSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);

  for (let i = 1; i < data.length; i++){
    if (String(data[i][col('Schedule ID')]) === String(scheduleId)){
      const triggerId = data[i][col('TriggerId')];
      if (triggerId){
        ScriptApp.getProjectTriggers().forEach(t => {
          if (t.getUniqueId() === triggerId) ScriptApp.deleteTrigger(t);
        });
      }
      sheet.getRange(i + 1, col('Status') + 1).setValue('cancelled');
      return { success: true };
    }
  }
  return { success: false, error: 'Schedule not found.' };
}

function deleteCompletedBroadcast(scheduleId){
  const sheet = setupScheduleSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);

  for (let i = 1; i < data.length; i++){
    if (String(data[i][col('Schedule ID')]) === String(scheduleId)){
      const status = data[i][col('Status')];
      if (status !== 'sent' && status !== 'failed'){
        return { success: false, error: 'Only completed (sent or failed) broadcasts can be removed this way \u2014 cancel it instead if it\u2019s still scheduled or sending.' };
      }
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, error: 'Broadcast not found.' };
}

function annotateResendOnSchedule(scheduleId, resendSentCount, resendFailedCount){
  const sheet = setupScheduleSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);

  for (let i = 1; i < data.length; i++){
    if (String(data[i][col('Schedule ID')]) === String(scheduleId)){
      const tz = Session.getScriptTimeZone();
      const todayStr = Utilities.formatDate(new Date(), tz, 'MMMM d, yyyy');
      const note = 'Resent on ' + todayStr + ' via Edit & Resend \u2014 ' + resendSentCount + ' sent' +
        (resendFailedCount > 0 ? ', ' + resendFailedCount + ' still failed' : '') +
        ' (see Broadcast Log for exact recipients).';
      const existingError = String(data[i][col('Error')] || '');
      const newError = existingError ? existingError + ' | ' + note : note;
      sheet.getRange(i + 1, col('Error') + 1).setValue(newError);
      return { success: true };
    }
  }
  return { success: false, error: 'Original schedule not found (it may have been deleted).' };
}

/* ============================================================
   RECURRING BROADCASTS
   ------------------------------------------------------------
   Never gets its own per-campaign trigger (see the 20-trigger note
   on RECURRING_SHEET_NAME above and ensureRecurringBroadcastHourly-
   TriggerExists) \u2014 the single shared hourly trigger below checks
   every Active row and sends whichever ones are due.
   ============================================================ */

function setupRecurringSheet(){
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(RECURRING_SHEET_NAME);
  if (!sheet){
    sheet = ss.insertSheet(RECURRING_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0){
    sheet.appendRow(RECURRING_HEADERS);
    sheet.setFrozenRows(1);
  } else {
    // Same forward-compatible pattern as setupScheduleSheet \u2014 append
    // any headers missing on an existing sheet rather than inserting
    // mid-row, so nothing already stored shifts column.
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    RECURRING_HEADERS.forEach(h => {
      if (!headers.includes(h)){
        sheet.getRange(1, sheet.getLastColumn() + 1).setValue(h);
      }
    });
  }
  return sheet;
}

// Computes the next send moment strictly after `fromDate`, anchored to
// `anchorDate` \u2014 walking forward in whole frequency units from the
// original anchor rather than adding an interval to "whenever it last
// sent." Confirmed no-drift design: anchor = Jan 15, quarterly \u2192
// Jan 15, Apr 15, Jul 15, Oct 15, Jan 15... forever, with zero creep.
// Month-length edge case: if the anchor day doesn't exist in the
// target month (e.g. anchored on the 31st, target month has 30 or
// fewer days), falls back to the last day of that month \u2014 standard
// subscription-billing behavior.
function computeNextSendDate_(anchorDate, frequency, fromDate){
  const anchorDay = anchorDate.getDate();
  const anchorHour = anchorDate.getHours();

  function stepMonths(monthsDelta){
    const year = anchorDate.getFullYear();
    const month = anchorDate.getMonth() + monthsDelta;
    const targetYear = year + Math.floor(month / 12);
    const targetMonth = ((month % 12) + 12) % 12;
    const lastDayOfTargetMonth = new Date(targetYear, targetMonth + 1, 0).getDate();
    const day = Math.min(anchorDay, lastDayOfTargetMonth);
    return new Date(targetYear, targetMonth, day, anchorHour, 0, 0, 0);
  }

  if (frequency === 'daily'){
    const msPerDay = 24 * 60 * 60 * 1000;
    if (anchorDate.getTime() > fromDate.getTime()) return new Date(anchorDate.getTime());
    const daysElapsed = Math.floor((fromDate.getTime() - anchorDate.getTime()) / msPerDay) + 1;
    return new Date(anchorDate.getTime() + daysElapsed * msPerDay);
  }

  if (frequency === 'weekly'){
    const msPerWeek = 7 * 24 * 60 * 60 * 1000;
    if (anchorDate.getTime() > fromDate.getTime()) return new Date(anchorDate.getTime());
    const weeksElapsed = Math.floor((fromDate.getTime() - anchorDate.getTime()) / msPerWeek) + 1;
    return new Date(anchorDate.getTime() + weeksElapsed * msPerWeek);
  }

  const stepSize = frequency === 'monthly' ? 1 : frequency === 'quarterly' ? 3 : frequency === 'annually' ? 12 : null;
  if (stepSize === null) throw new Error('Unknown recurring frequency: ' + frequency);

  // Jump straight to an approximate month-block count via calendar math
  // (not a fixed-step walk), then correct by at most a couple of steps
  // either direction. This stays correct \u2014 and fast \u2014 even for an
  // anchor that's years stale (e.g. an account reactivated after a long
  // inactivity lock), instead of assuming a capped number of steps.
  const monthsDiff = (fromDate.getFullYear() - anchorDate.getFullYear()) * 12 + (fromDate.getMonth() - anchorDate.getMonth());
  let k = Math.max(0, Math.floor(monthsDiff / stepSize));
  let candidate = stepMonths(stepSize * k);
  let guard = 0; // hard safety stop \u2014 real-world correction is always 0-2 iterations
  while (candidate.getTime() <= fromDate.getTime() && guard < 10){
    k++;
    candidate = stepMonths(stepSize * k);
    guard++;
  }
  while (k > 0 && guard < 20){
    const prevCandidate = stepMonths(stepSize * (k - 1));
    if (prevCandidate.getTime() <= fromDate.getTime()) break;
    candidate = prevCandidate;
    k--;
    guard++;
  }
  return candidate;
}

function createRecurringBroadcast(frequency, anchorDateIso, payload){
  if (['daily','weekly','monthly','quarterly','annually'].indexOf(frequency) === -1){
    throw new Error('Invalid frequency: ' + frequency);
  }
  const anchorDate = new Date(anchorDateIso);
  if (isNaN(anchorDate.getTime())) throw new Error('Invalid anchor date.');

  const sheet = setupRecurringSheet();
  const recurringId = Utilities.getUuid();
  const now = new Date();
  const nextSendDate = computeNextSendDate_(anchorDate, frequency, now);

  sheet.appendRow([
    recurringId,
    'active',
    payload && payload.subject || '',
    JSON.stringify(payload || {}),
    frequency,
    anchorDate,
    nextSendDate,
    '',
    JSON.stringify([]),
    now,
    ''
  ]);

  return { success: true, recurringId: recurringId, nextSendDate: nextSendDate.toISOString() };
}

function getRecurringBroadcasts(){
  const sheet = setupRecurringSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const result = [];
  for (let i = 1; i < data.length; i++){
    const row = data[i];
    if (!row[col('Recurring ID')]) continue; // skip any blank trailing row
    let history = [];
    try{ history = JSON.parse(row[col('HistoryJSON')] || '[]'); }catch(e){}
    result.push({
      recurringId: row[col('Recurring ID')],
      status: row[col('Status')] || 'active',
      subject: row[col('Subject')],
      frequency: row[col('Frequency')],
      anchorDate: row[col('Anchor Date')] instanceof Date ? row[col('Anchor Date')].toISOString() : String(row[col('Anchor Date')] || ''),
      nextSendDate: row[col('Next Send Date')] instanceof Date ? row[col('Next Send Date')].toISOString() : String(row[col('Next Send Date')] || ''),
      lastSentDate: row[col('Last Sent Date')] instanceof Date ? row[col('Last Sent Date')].toISOString() : String(row[col('Last Sent Date')] || ''),
      createdAt: row[col('Created At')] instanceof Date ? row[col('Created At')].toISOString() : String(row[col('Created At')] || ''),
      lastError: row[col('Last Error')] || '',
      // Field names (sentCount/failedCount) match what the frontend's
      // refreshRecurringBroadcastsList already expects, even though
      // sendBroadcastEmailBatch itself returns sent/failed \u2014 mapped
      // once here rather than renaming on every write below.
      history: history.slice().reverse().map(h => ({ sentAt: h.sentAt, sentCount: h.sent, failedCount: h.failed }))
    });
  }
  result.sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));
  return result;
}

function setRecurringBroadcastStatus(recurringId, newStatus){
  const sheet = setupRecurringSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);

  for (let i = 1; i < data.length; i++){
    if (String(data[i][col('Recurring ID')]) === String(recurringId)){
      const rowNum = i + 1;
      sheet.getRange(rowNum, col('Status') + 1).setValue(newStatus);
      // Resuming recalculates Next Send Date forward from the anchor
      // (not from whenever it was paused), so a long pause doesn't
      // cause a burst of "catch-up" sends \u2014 it just resumes cleanly on
      // the next natural anchor-aligned slot.
      if (newStatus === 'active'){
        const anchorDate = new Date(data[i][col('Anchor Date')]);
        const frequency = data[i][col('Frequency')];
        const newNextSend = computeNextSendDate_(anchorDate, frequency, new Date());
        sheet.getRange(rowNum, col('Next Send Date') + 1).setValue(newNextSend);
      }
      return { success: true };
    }
  }
  return { success: false, error: 'Recurring campaign not found.' };
}

function deleteRecurringBroadcast(recurringId){
  const sheet = setupRecurringSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);

  for (let i = 1; i < data.length; i++){
    if (String(data[i][col('Recurring ID')]) === String(recurringId)){
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, error: 'Recurring campaign not found.' };
}

// Fires the campaign's exact saved message once, right now, to the
// advisor's own Contact Email \u2014 same "test to self" convention as
// sendDuesTestEmailToSelf/sendBirthdayTestEmailToSelf/sendAnniversary-
// TestEmailToSelf. Never touches Next Send Date, Last Sent Date, or
// History \u2014 this is a preview send, completely outside the recurring
// schedule, so it can't push a real send early or throw off the
// anchor-based date math.
function testSendRecurringBroadcast(recurringId){
  const config = getBrandConfig();
  assertConfigured(config);
  const recipient = config.contactEmail;
  if (!recipient) throw new Error('Please set a Contact Email in Your Branding first, then try the test send again.');

  const sheet = setupRecurringSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);

  for (let i = 1; i < data.length; i++){
    if (String(data[i][col('Recurring ID')]) === String(recurringId)){
      const payload = JSON.parse(data[i][col('PayloadJSON')] || '{}');
      const testSubject = 'TEST, ' + (payload.subject || '(no subject)');
      const batchResult = sendBroadcastEmailBatch(
        [{ email: recipient, clientName: 'Test' }],
        testSubject,
        payload.htmlBody || '',
        payload.attachments || [],
        payload.useTemplate
      );
      if (batchResult.failed > 0 && batchResult.failureReasons && batchResult.failureReasons.length){
        throw new Error(batchResult.failureReasons[0].reason);
      }
      return { success: true, sentTo: recipient };
    }
  }
  return { success: false, error: 'Recurring campaign not found.' };
}

// The single shared hourly handler \u2014 the only new standing trigger
// this feature ever needs. Reads every Active row, sends the ones due
// this hour via the same sendBroadcastEmailBatch used by manual and
// one-time scheduled broadcasts, advances Next Send Date from the
// anchor, and records Last Sent Date so an overlapping run can't
// double-send the same slot. Skips entirely on an inactive account \u2014
// same isAdvisorActive() gate runScheduledBroadcastTrigger already
// uses \u2014 so nothing sends on a stale/locked-out account.
//
// Two Apps Script limitations this specifically guards against:
//  1. Time-based triggers aren't minute-precise (Google's own docs:
//     up to ~15 min, sometimes up to an hour, of drift) \u2014 handled by
//     treating "Next Send Date" as a due-or-not check (<=  now), not
//     an exact-moment match, so a late tick still fires correctly.
//  2. A single execution is capped at 6 minutes (consumer) / 30
//     minutes (Workspace) \u2014 RECURRING_CHECK_MAX_RUNTIME_MS stops this
//     run before that ceiling and leaves anything left over for the
//     very next hourly tick, instead of risking an abrupt mid-batch
//     timeout.
function runRecurringBroadcastsCheck(){
  if (!isAdvisorActive()) return;

  const startTime = Date.now();
  const sheet = setupRecurringSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const now = new Date();

  for (let i = 1; i < data.length; i++){
    if (Date.now() - startTime > RECURRING_CHECK_MAX_RUNTIME_MS) break; // remaining due rows retry next hour \u2014 see note above

    const row = data[i];
    if (!row[col('Recurring ID')]) continue;
    if (row[col('Status')] !== 'active') continue;

    const nextSendDate = row[col('Next Send Date')] ? new Date(row[col('Next Send Date')]) : null;
    if (!nextSendDate || isNaN(nextSendDate.getTime()) || nextSendDate.getTime() > now.getTime()) continue;

    const lastSent = row[col('Last Sent Date')] ? new Date(row[col('Last Sent Date')]) : null;
    if (lastSent && !isNaN(lastSent.getTime()) && lastSent.getTime() >= nextSendDate.getTime()) continue; // already sent this slot \u2014 guards against an overlapping run

    const rowNum = i + 1;
    try{
      const payload = JSON.parse(row[col('PayloadJSON')] || '{}');
      const batchResult = sendBroadcastEmailBatch(
        payload.rows || [],
        payload.subject || '',
        payload.htmlBody || '',
        payload.attachments || [],
        payload.useTemplate
      );

      const anchorDate = new Date(row[col('Anchor Date')]);
      const frequency = row[col('Frequency')];
      const newNextSend = computeNextSendDate_(anchorDate, frequency, now);

      let history = [];
      try{ history = JSON.parse(row[col('HistoryJSON')] || '[]'); }catch(e){}
      history.push({ sentAt: now.toISOString(), sent: batchResult.sent, failed: batchResult.failed });
      if (history.length > RECURRING_HISTORY_CAP) history = history.slice(history.length - RECURRING_HISTORY_CAP);

      sheet.getRange(rowNum, col('Next Send Date') + 1).setValue(newNextSend);
      sheet.getRange(rowNum, col('Last Sent Date') + 1).setValue(now);
      sheet.getRange(rowNum, col('HistoryJSON') + 1).setValue(JSON.stringify(history));

      // Send itself succeeded, but individual recipients can still
      // fail (bad address, quota hit mid-send, etc.) \u2014 surface that in
      // plain English in the same place a hard failure would show, so
      // "0 failed" vs "send worked but 4 recipients bounced" is never
      // silently indistinguishable in the UI.
      if (batchResult.failed > 0 && batchResult.failureReasons && batchResult.failureReasons.length){
        const summary = batchResult.failureReasons.slice(0, 3).map(fr => fr.email + ': ' + fr.reason).join(' | ') +
          (batchResult.failureReasons.length > 3 ? ' | +' + (batchResult.failureReasons.length - 3) + ' more' : '');
        sheet.getRange(rowNum, col('Last Error') + 1).setValue(toEnglishErrorMessage(summary));
      } else {
        sheet.getRange(rowNum, col('Last Error') + 1).setValue('');
      }
    }catch(err){
      // A thrown error here means the send never happened at all for
      // this slot (e.g. branding not configured, message too large) \u2014
      // NOT advancing Next Send Date is deliberate: it keeps retrying
      // every hour, and the exact English error is written to the
      // sheet (and surfaced in the app) so the advisor can fix the
      // underlying problem, rather than silently missing every future
      // send until they happen to notice.
      const englishError = toEnglishErrorMessage(err.message || String(err));
      sheet.getRange(rowNum, col('Last Error') + 1).setValue(englishError);
      Logger.log('runRecurringBroadcastsCheck error on row ' + rowNum + ': ' + englishError);
    }
  }
}

/* ============================================================
   BROADCAST DRAFTS
   ============================================================ */

function saveDraft(draftId, payload){
  const sheet = setupDraftSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const payloadJson = JSON.stringify(payload || {});
  const now = new Date();

  if (draftId){
    for (let i = 1; i < data.length; i++){
      if (String(data[i][col('Draft ID')]) === String(draftId)){
        sheet.getRange(i + 1, col('Subject') + 1).setValue(payload && payload.subject || '');
        sheet.getRange(i + 1, col('PayloadJSON') + 1).setValue(payloadJson);
        sheet.getRange(i + 1, col('Updated At') + 1).setValue(now);
        return { success: true, draftId: draftId };
      }
    }
  }

  const newDraftId = Utilities.getUuid();
  sheet.appendRow([newDraftId, payload && payload.subject || '', payloadJson, now, now]);
  return { success: true, draftId: newDraftId };
}

// Lightweight list only \u2014 subject and dates, NOT the full payload.
// The drafts list view only ever displays a title and a date; the full
// htmlBody plus every attachment's base64 data (which is what
// PayloadJSON actually holds) was previously sent back for every
// single draft on every list load, even though nothing in the list
// view uses any of it. With even a few drafts carrying attachments or
// inline images, that's megabytes transferred and parsed just to show
// a list of titles. getDraftPayload (below) fetches the real content
// for exactly one draft, only when it's actually opened.
function getDrafts(){
  const sheet = setupDraftSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const result = [];
  for (let i = 1; i < data.length; i++){
    const row = data[i];
    result.push({
      draftId: row[col('Draft ID')],
      subject: row[col('Subject')],
      createdAt: row[col('Created At')] instanceof Date ? row[col('Created At')].toISOString() : String(row[col('Created At')]),
      updatedAt: row[col('Updated At')] instanceof Date ? row[col('Updated At')].toISOString() : String(row[col('Updated At')])
    });
  }
  result.sort((a, b) => new Date(b.updatedAt) - new Date(a.updatedAt));
  return result;
}

// Full payload for exactly ONE draft \u2014 called only when that specific
// draft is opened for editing, not as part of the list.
function getDraftPayload(draftId){
  const sheet = setupDraftSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  for (let i = 1; i < data.length; i++){
    if (String(data[i][col('Draft ID')]) === String(draftId)){
      return { success: true, draftId: draftId, payload: JSON.parse(data[i][col('PayloadJSON')] || '{}') };
    }
  }
  return { success: false, error: 'Draft not found.' };
}

function deleteDraft(draftId){
  const sheet = setupDraftSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  for (let i = 1; i < data.length; i++){
    if (String(data[i][col('Draft ID')]) === String(draftId)){
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false, error: 'Draft not found.' };
}

// GmailApp.sendEmail() (and other Google services) return error messages
// in whatever language the deploying Google account's locale is set to \u2014
// not necessarily English, e.g. Tagalog: "Nalagpasan ang Limitasyon: Laki
// ng Body ng E-mail". Since every message shown to the advisor must be
// English, this recognizes the known Gmail error patterns we've actually
// seen and maps them to a clean English equivalent. Anything unrecognized
// falls through unchanged rather than being silently hidden \u2014 better to
// show an unfamiliar-but-honest message than to guess wrong.
function toEnglishErrorMessage(rawMessage){
  const msg = String(rawMessage || '');
  const patterns = [
    // \u2500\u2500 Email size \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
    { match: /Limitasyon.*Laki ng Body|Body.*[Ll]imit exceeded|Nalagpasan.*[Ll]imitasyon|message too large|attachment.*too large|sumasobra.*laki/i,
      english: 'Email is too large to send \u2014 remove an inline image or attachment and try again.' },

    // \u2500\u2500 Invalid email address \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
    { match: /Invalid email|[Mm]ali ang email|hindi wasto ang email|invalid.*recipient|di.*wastong.*email/i,
      english: 'Invalid email address.' },

    // \u2500\u2500 Daily quota / sending limit \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
    // Covers English, Tagalog, Traditional Chinese, and Simplified Chinese
    // phrasings Google has been observed to return for this same error \u2014
    // plus Japanese now, added after a real broadcast came back with
    // "1\u65e5\u306b\u30b5\u30fc\u30d3\u30b9 email\u3092\u5b9f\u884c\u3057\u305f\u56de\u6570\u304c\u591a\u3059\u304e\u307e\u3059. " (\"You have executed the
    // email service too many times in one day\"), which fell through
    // untranslated since no Japanese pattern existed yet.
    { match: /quota|limitasyon.*araw|daily.*limit|invoked too many times|masyadong madaming beses.*araw|naabot.*limitasyon|Service.*invoked.*many|\u8abf\u7528\u6b21\u6578\u904e\u591a|\u8c03\u7528\u6b21\u6570\u8fc7\u591a|\u55ae\u65e5.*\u904e\u591a|\u5355\u65e5.*\u8fc7\u591a|1\u65e5\u306b\u30b5\u30fc\u30d3\u30b9.*\u5b9f\u884c\u3057\u305f\u56de\u6570\u304c\u591a\u3059\u304e\u307e\u3059|\u5b9f\u884c\u56de\u6570.*\u4e0a\u9650|1\u65e5\u306e.*\u4e0a\u9650.*\u8d85\u3048/i,
      english: 'Daily sending limit reached for this Google account (personal Gmail accounts get 100 emails/day; Google Workspace accounts get up to 1,500/day) \u2014 try again after the quota resets, or send the rest tomorrow.' },

    // \u2500\u2500 Rate limiting \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
    { match: /rate limit|masyadong marami|too many.*request|too fast|mabilis.*nang/i,
      english: 'Sending too fast \u2014 please wait a moment and try again.' },

    // \u2500\u2500 Recipient address \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
    { match: /Recipient address required|kinakailangan ang address|walang.*tatanggap|tatanggap.*wala/i,
      english: 'Recipient address is missing or invalid.' },

    // \u2500\u2500 Permission / authorization \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
    { match: /permiso|pahintulot|walang.*pahintulot|You do not have permission|hindi.*pinahintulutan|access.*denied|hindi.*ma-access/i,
      english: 'Permission denied \u2014 make sure the script is authorized and deployed with Execute as: Me.' },

    // \u2500\u2500 Spreadsheet not found \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
    { match: /Spreadsheet.*not found|hindi.*mahanap.*spreadsheet|walang.*spreadsheet|sheet.*not found|hindi.*sheet/i,
      english: 'Spreadsheet not found \u2014 check that the Sheet ID is correct and the script has access to it.' },

    // \u2500\u2500 Script not authorized \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
    { match: /Script.*not authorized|hindi.*awtorisado|awtorisasyon.*kailangan|Authorization.*required|kailangang.*payagan/i,
      english: 'Script not authorized \u2014 open the Apps Script editor and run any function once to complete authorization.' },

    // \u2500\u2500 Drive storage full \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
    { match: /Drive.*storage|storage.*full|puno.*na.*storage|Drive.*puno/i,
      english: 'Google Drive storage is full \u2014 free up space in Google Drive and try again.' },

    // \u2500\u2500 GmailApp disabled / not enabled \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
    { match: /GmailApp.*disabled|hindi.*pinagana.*Gmail|Gmail.*not enabled/i,
      english: 'Gmail service is not enabled for this script \u2014 add it under Services in the Apps Script editor.' },

    // \u2500\u2500 Execution time limit \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
    { match: /time.*limit|execution.*exceeded|naabot.*oras|lumampas.*oras|napatagal/i,
      english: 'Script execution timed out \u2014 the batch size may be too large. Try again; it will pick up from where it stopped.' },

    // \u2500\u2500 Network / connection errors \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
    { match: /network.*error|koneksyon.*error|walang.*koneksyon|connection.*failed|hindi.*kumokonekta/i,
      english: 'Network connection error \u2014 check your internet connection and try again.' },

    // \u2500\u2500 Blocked recipient (corporate mail gateway) \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
    { match: /blocked|na-block|message.*rejected|tinanggihan.*mensahe|550|554/i,
      english: 'Message blocked \u2014 the recipient\'s email server rejected it. This is usually a corporate mail filter. Nothing you can do on your end.' },

    // \u2500\u2500 Catch-all: any remaining Tagalog text \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500
    { match: /\b(ang|ng|na|sa|ay|hindi|wala|para|nang|ito|kami|mo|niya|sila|kayo|ako|mga|kung|pero|at|o|may|magpadala|tatanggap|mensahe|error|problema)\b/i,
      english: 'An error occurred while processing your request. Please try again. If the problem persists, check your Apps Script deployment settings.' },
  ];
  for (const p of patterns){
    if (p.match.test(msg)) return p.english;
  }
  return msg;
}

// Optional "REVIEW MY COVERAGE" button for reminder, birthday and
// anniversary emails. Returns an empty string unless the advisor has
// switched it on AND saved a secure (https) link, so every account that
// never uses it gets exactly the same email as before.
function cpCoverageBlock_(config){
  if (!config || String(config.coverageEnabled) !== '1') return '';
  const link = String(config.coverageLink || '').trim();
  if (!/^https:\/\/[^\s"'<>]+$/i.test(link)) return '';
  return '    <div style="text-align:center;margin:10px 0 6px;">'
    + '      <a href="' + link + '" style="display:inline-block;background:#FFFFFF;color:#0C447C;text-decoration:none;padding:12px 28px;border:2px solid #0C447C;border-radius:8px;font-weight:700;font-size:14px;letter-spacing:.5px;">REVIEW MY COVERAGE</a>'
    + '    </div>';
}

// Wraps an email HTML fragment into a minimal, correctly-declared
// HTML document before it goes to GmailApp.sendEmail(). Without an
// explicit charset here, some mail clients (Outlook in particular)
// ignore the charset GmailApp sets at the MIME/header level and
// fall back to guessing from the HTML itself -- guessing wrong is
// exactly what turns emoji and accented characters into
// diamond-question-mark mojibake on the reader's end, even when the
// text sent was correctly UTF-8 the whole way. This is defense in
// depth alongside escapeHtmlForEmail()'s numeric character
// references above, not a replacement for it.
function wrapEmailHtmlDocument(bodyHtml){
  return '<!DOCTYPE html><html><head><meta charset="UTF-8"></head><body style="margin:0;padding:0;">'
    + bodyHtml
    + '</body></html>';
}

// Escapes advisor-entered message text before it goes into an email.
// The custom birthday/anniversary bodies are free text typed in
// Settings, so they must never be trusted as raw HTML \u2014 a stray
// "<" or "&" would otherwise corrupt the email markup.
function escapeHtmlForEmail(text){
  const escaped = String(text == null ? '' : text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/\"/g, '&quot;');
  // Convert anything outside printable ASCII into a numeric HTML
  // character reference -- e.g. an advisor-typed party emoji becomes
  // literally "&#127881;", the exact same safe form already used for
  // the hardcoded party emoji in the default templates below. This is
  // what actually protects emoji and accented characters from being
  // corrupted into diamond-question-mark mojibake by a mail client
  // that ends up reading the HTML with the wrong charset -- numeric
  // character references are pure ASCII, so there is no multi-byte
  // sequence left for a client to misinterpret, regardless of
  // whether it honors the declared charset correctly or not.
  // Array.from() iterates by Unicode code point rather than by
  // UTF-16 code unit, so a surrogate-pair emoji is read as one whole
  // character here instead of being split into two broken halves.
  return Array.from(escaped).map(function(ch){
    const code = ch.codePointAt(0);
    return code > 126 ? '&#' + code + ';' : ch;
  }).join('');
}

// Turns a plain-text custom message into styled email paragraphs.
// Each non-empty line becomes its own <p>, so an advisor gets
// paragraph breaks just by pressing Enter \u2014 no HTML knowledge
// needed. Escaping happens BEFORE placeholder substitution, and the
// substituted values are escaped too, so neither the advisor's text
// nor a client's name can inject markup into the email.
function renderCustomMessageParagraphs(rawText, replacements){
  return String(rawText || '')
    .split('\n')
    .map(function(line){ return line.trim(); })
    .filter(function(line){ return line.length > 0; })
    .map(function(line){
      var safe = escapeHtmlForEmail(line);
      Object.keys(replacements).forEach(function(key){
        var pattern = new RegExp('\\{' + key + '\\}', 'gi');
        safe = safe.replace(pattern, escapeHtmlForEmail(replacements[key]));
      });
      return '<p style="font-size:14px;">' + safe + '</p>';
    })
    .join('');
}

function buildBirthdayEmailHtml(fullName, config){
  const greetingName = firstNameOnly(fullName);
  const connectBlock = config.connectLink
    ? ('    <p style="text-align:center;font-size:14px;margin:20px 0 0;">If there\u2019s ever anything you need, or you\u2019d simply like to catch up, I\u2019m always just a message away.</p>'
      + '    <div style="text-align:center;margin:14px 0 6px;">'
      + '      <a href="' + config.connectLink + '" style="display:inline-block;background:#C99A3B;color:#FFFFFF;text-decoration:none;padding:14px 30px;border-radius:8px;font-weight:700;font-size:14px;letter-spacing:.5px;">CONNECT WITH ME</a>'
      + '    </div>')
    : '';
  // Advisor's own wording if they've set one in Settings, otherwise the
  // original default text \u2014 byte-for-byte unchanged, so nobody who
  // hasn't customized sees any difference.
  const defaultBirthdayBody = 'On your special day, I just want you to know how much you\u2019re valued, not only as a client, but as someone I genuinely enjoy staying connected with. Wishing you good health, happiness, and a year ahead filled with everything you\u2019ve been hoping for.';
  const birthdayBodyHtml = (config.birthdayMessage && String(config.birthdayMessage).trim())
    ? renderCustomMessageParagraphs(config.birthdayMessage, { firstname: greetingName })
    : '<p style="font-size:14px;">' + defaultBirthdayBody + '</p>';

  return wrapEmailHtmlDocument(''
    + '<div style="font-family:Arial,sans-serif;max-width:480px;margin:0 auto;border:1px solid #E7DFCF;border-radius:10px;overflow:hidden;">'
    + '  <img src="cid:headerImg" alt="Header" style="width:100%;display:block;">'
    + '  <div style="padding:24px;background:#FDF8F0;color:#1C2A38;text-align:center;">'
    + '    <p style="font-size:18px;font-weight:700;color:#0C447C;margin:0 0 10px;">Happy Birthday, ' + greetingName + '! &#127881;</p>'
    + birthdayBodyHtml
    + connectBlock
    + cpCoverageBlock_(config)
    + '    <p style="margin-top:20px;text-align:left;">Warm regards,</p>'
    + '  </div>'
    + '  <img src="cid:footerImg" alt="Footer" style="width:100%;display:block;">'
    + '</div>');
}

function previewBirthdayEmail(){
  const myEmail = Session.getActiveUser().getEmail();
  const config = getBrandConfig();
  assertConfiguredForBirthday(config);
  const htmlBody = buildBirthdayEmailHtml('Juan Miguel Dela Cruz', config);
  GmailApp.sendEmail(myEmail, 'PREVIEW \u2013 HAPPY BIRTHDAY GREETING', '', {
    htmlBody: htmlBody,
    name: config.senderName,
    inlineImages: getEmailImages(config)
  });
}

function sendBirthdayTestEmailToSelf(){
  const config = getBrandConfig();
  assertConfiguredForBirthday(config);
  const recipient = config.contactEmail;
  if (!recipient) throw new Error('Please set a Contact Email in Your Branding first, then try the test email again.');
  const htmlBody = buildBirthdayEmailHtml('Juan Miguel Dela Cruz', config);
  sendWithOptionalFromAlias(recipient, 'TEST \u2013 HAPPY BIRTHDAY GREETING', {
    htmlBody: htmlBody,
    name: config.senderName,
    inlineImages: getEmailImages(config)
  }, config.contactEmail);
  return { success: true, sentTo: recipient };
}
function checkEmailQuota() {
  const remaining = MailApp.getRemainingDailyQuota();

  Logger.log("Remaining recipient quota today: " + remaining);
}
// TEMPORARY DIAGNOSTIC \u2014 paste this into Code.gs, run it directly from
// the Apps Script editor (select this function in the dropdown, click
// Run), then check View -> Logs (or the Execution log) for the output.
// Shows exactly what sendDailyReminders() sees for a specific policy \u2014
// the raw Due Date cell, its computed date string, today's advance
// target string, and whether they actually match \u2014 so we can see the
// real values instead of guessing. Safe to delete after we're done.
function diagnoseAdvanceDayMatch(){
  const policyNumbersToCheck = ['0817593993', '0850328560']; // Lobo, Villena

  const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const tz = Session.getScriptTimeZone();
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  const advanceDays = getAdvanceDays().advanceDays;
  const advanceTargetDate = new Date();
  advanceTargetDate.setDate(advanceTargetDate.getDate() + advanceDays);
  const advanceTargetStr = Utilities.formatDate(advanceTargetDate, tz, 'yyyy-MM-dd');

  Logger.log('=== DIAGNOSTIC ===');
  Logger.log('Today: ' + todayStr + ' | Advance Days setting: ' + advanceDays + ' | Advance target date: ' + advanceTargetStr);
  Logger.log('');

  let foundAny = false;
  for (let i = 1; i < data.length; i++){
    const row = data[i];
    const policyNumber = String(row[col('Policy Number')] || '').trim();
    if (!policyNumbersToCheck.includes(policyNumber)) continue;
    foundAny = true;

    const sendDues = row[col('Send Dues?')];
    const policyStatus = row[col('Policy Status')];
    const dueDateRaw = row[col('Due Date')];
    const lastReminderRaw = row[col('Last Reminder Sent')];
    const advanceReminderColIdx = col('Advance Reminder Sent');
    const advanceReminderRaw = advanceReminderColIdx !== -1 ? row[advanceReminderColIdx] : '(column not found)';

    Logger.log('--- Policy ' + policyNumber + ' (row ' + (i + 1) + ') ---');
    Logger.log('Client Name: ' + row[col('Client Name')]);
    Logger.log('Send Dues? raw value: ' + JSON.stringify(sendDues) + ' (type: ' + typeof sendDues + ')');
    Logger.log('Policy Status: ' + JSON.stringify(policyStatus));
    Logger.log('isLapsedStatus() result: ' + isLapsedStatus(policyStatus));
    Logger.log('Due Date raw value: ' + JSON.stringify(dueDateRaw) + ' (type: ' + typeof dueDateRaw + ', instanceof Date: ' + (dueDateRaw instanceof Date) + ')');
    if (dueDateRaw instanceof Date){
      const dueDateStr = Utilities.formatDate(dueDateRaw, tz, 'yyyy-MM-dd');
      Logger.log('Due Date formatted: ' + dueDateStr);
      Logger.log('Matches advance target (' + advanceTargetStr + ')? ' + (dueDateStr === advanceTargetStr));
      Logger.log('Matches today (' + todayStr + ')? ' + (dueDateStr === todayStr));
    }
    Logger.log('Last Reminder Sent (due-today column) raw value: ' + JSON.stringify(lastReminderRaw));
    Logger.log('Last Reminder Sent normalized: ' + normalizeDateCellToYmd(lastReminderRaw, tz));
    Logger.log('Advance Reminder Sent (advance-day column) raw value: ' + JSON.stringify(advanceReminderRaw));
    Logger.log('Advance Reminder Sent normalized: ' + (advanceReminderColIdx !== -1 ? normalizeDateCellToYmd(advanceReminderRaw, tz) : '(column not found)'));
    Logger.log('');
  }

  if (!foundAny){
    Logger.log('NONE of the specified policy numbers were found in the sheet at all \u2014 check for typos or extra whitespace in the Policy Number column.');
  }
  Logger.log('=== END DIAGNOSTIC ===');
}

/* ============================================================
   COMPREHENSIVE ADVANCE REMINDER DIAGNOSTIC SUITE
   ------------------------------------------------------------
   Four new, purely diagnostic/test functions \u2014 none of these send
   real reminder emails or modify Advance Reminder Sent / Last Reminder
   Sent / Due Date. Built to make it possible to conclusively answer
   "why didn't this policy get its advance reminder" without guessing,
   run directly from the Apps Script editor (select the function,
   click Run, then View -> Logs).
   ============================================================ */

// Run directly from the editor. Analyzes every row in the Dues
// Tracker against the current Advance Days setting and prints a full
// eligibility breakdown for every policy matching today's advance
// target date \u2014 no emails sent, nothing written to the sheet.
function diagnoseAdvanceReminders(){
  const tz = Session.getScriptTimeZone();
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const advanceDays = getAdvanceDays().advanceDays;
  const advanceTargetDate = new Date();
  advanceTargetDate.setDate(advanceTargetDate.getDate() + advanceDays);
  const advanceTargetStr = Utilities.formatDate(advanceTargetDate, tz, 'yyyy-MM-dd');
  const autoSend = getAutoSendStatus().enabled;
  const advisorActive = isAdvisorActive();
  const sendHour = getSendHour().hour;
  const triggerFound = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'sendDailyReminders');

  Logger.log('========================================');
  Logger.log('CLIENT PULSE ADVANCE REMINDER DIAGNOSTIC');
  Logger.log('========================================');
  Logger.log('');
  Logger.log('Today:');
  Logger.log(todayStr);
  Logger.log('');
  Logger.log('Script Timezone:');
  Logger.log(tz);
  Logger.log('');
  Logger.log('Advance Days:');
  Logger.log(String(advanceDays));
  Logger.log('');
  Logger.log('Advance Target:');
  Logger.log(advanceTargetStr);
  Logger.log('');
  Logger.log('Auto Send:');
  Logger.log(autoSend ? 'ON' : 'OFF');
  Logger.log('');
  Logger.log('Advisor Active:');
  Logger.log(advisorActive ? 'YES' : 'NO (hard-stopped)');
  Logger.log('');
  Logger.log('Daily Trigger:');
  Logger.log(triggerFound ? 'FOUND' : 'MISSING');
  Logger.log('');
  Logger.log('Send Hour:');
  Logger.log(String(sendHour));
  Logger.log('');
  Logger.log('Remaining Email Quota:');
  Logger.log(String(MailApp.getRemainingDailyQuota()));
  Logger.log('========================================');
  Logger.log('');

  const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet){
    Logger.log('SHEET NOT FOUND \u2014 cannot continue diagnostic.');
    return;
  }
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const advanceReminderColIdx = col('Advance Reminder Sent');

  let totalRows = 0, advanceTargetMatches = 0, eligibleToSend = 0, alreadySent = 0,
      missingEmail = 0, sendDuesDisabled = 0, lapsed = 0, invalidDueDate = 0;

  for (let i = 1; i < data.length; i++){
    const row = data[i];
    const policyNumber = row[col('Policy Number')];
    if (!policyNumber) continue;
    totalRows++;

    const dueDateRaw = row[col('Due Date')];
    if (!(dueDateRaw instanceof Date)){
      invalidDueDate++;
      continue;
    }
    const dueDateStr = Utilities.formatDate(dueDateRaw, tz, 'yyyy-MM-dd');
    if (dueDateStr !== advanceTargetStr) continue; // only reporting advance-target matches in detail, per spec

    advanceTargetMatches++;
    const clientName = row[col('Client Name')];
    const sendDues = row[col('Send Dues?')];
    const sendDuesBool = !(sendDues === false || sendDues === 'FALSE' || sendDues === 0 || sendDues === '0');
    const policyStatus = row[col('Policy Status')];
    const isLapsed = isLapsedStatus(policyStatus);
    const email = row[col('Email')];
    const advanceReminderRaw = advanceReminderColIdx !== -1 ? row[advanceReminderColIdx] : '';
    const advanceReminderSentStr = normalizeDateCellToYmd(advanceReminderRaw, tz);
    const wasAlreadySent = advanceReminderSentStr === todayStr;

    let expectedAction = 'SHOULD SEND';
    if (!sendDuesBool){ expectedAction = 'SKIP (Send Dues? is off)'; sendDuesDisabled++; }
    else if (isLapsed){ expectedAction = 'SKIP (lapsed)'; lapsed++; }
    else if (!email){ expectedAction = 'SKIP (no email on file)'; missingEmail++; }
    else if (wasAlreadySent){ expectedAction = 'SKIP (already sent today)'; alreadySent++; }
    else { eligibleToSend++; }

    Logger.log('Policy:');
    Logger.log(String(policyNumber));
    Logger.log('');
    Logger.log('Client:');
    Logger.log(String(clientName));
    Logger.log('');
    Logger.log('Due Date:');
    Logger.log(dueDateStr);
    Logger.log('');
    Logger.log('Send Dues?:');
    Logger.log(sendDuesBool ? 'TRUE' : 'FALSE');
    Logger.log('');
    Logger.log('Policy Status:');
    Logger.log(String(policyStatus) + (isLapsed ? ' (LAPSED)' : ''));
    Logger.log('');
    Logger.log('Email:');
    Logger.log(email ? String(email) : '(BLANK)');
    Logger.log('');
    Logger.log('Advance Reminder Sent:');
    Logger.log(advanceReminderSentStr || 'BLANK');
    Logger.log('');
    Logger.log('Matches Advance Target:');
    Logger.log('YES');
    Logger.log('');
    Logger.log('Expected Action:');
    Logger.log(expectedAction);
    Logger.log('----------------------------------------');
  }

  Logger.log('');
  Logger.log('========================================');
  Logger.log('Total Rows:');
  Logger.log(String(totalRows));
  Logger.log('');
  Logger.log('Advance Target Matches:');
  Logger.log(String(advanceTargetMatches));
  Logger.log('');
  Logger.log('Eligible To Send:');
  Logger.log(String(eligibleToSend));
  Logger.log('');
  Logger.log('Already Sent:');
  Logger.log(String(alreadySent));
  Logger.log('');
  Logger.log('Missing Email:');
  Logger.log(String(missingEmail));
  Logger.log('');
  Logger.log('Send Dues Disabled:');
  Logger.log(String(sendDuesDisabled));
  Logger.log('');
  Logger.log('Lapsed:');
  Logger.log(String(lapsed));
  Logger.log('');
  Logger.log('Invalid Due Date:');
  Logger.log(String(invalidDueDate));
  Logger.log('========================================');
}

// Diagnostic-only check for ONE specific policy \u2014 does NOT send any
// email and does NOT touch Due Date, Advance Reminder Sent, or Last
// Reminder Sent. Run from the editor after setting policyNumber below,
// or call it programmatically with a policy number string.
function testAdvanceReminderForPolicy(policyNumber){
  const tz = Session.getScriptTimeZone();
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const advanceDays = getAdvanceDays().advanceDays;
  const advanceTargetDate = new Date();
  advanceTargetDate.setDate(advanceTargetDate.getDate() + advanceDays);
  const advanceTargetStr = Utilities.formatDate(advanceTargetDate, tz, 'yyyy-MM-dd');

  const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet){ Logger.log('Dues Tracker sheet not found.'); return; }
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);

  let found = false;
  for (let i = 1; i < data.length; i++){
    const row = data[i];
    if (String(row[col('Policy Number')]).trim() !== String(policyNumber).trim()) continue;
    found = true;

    const dueDateRaw = row[col('Due Date')];
    const dueDateStr = (dueDateRaw instanceof Date) ? Utilities.formatDate(dueDateRaw, tz, 'yyyy-MM-dd') : null;
    const isAdvanceMatch = dueDateStr === advanceTargetStr;
    const isDueTodayMatch = dueDateStr === todayStr;
    const sendDues = row[col('Send Dues?')];
    const sendDuesBool = !(sendDues === false || sendDues === 'FALSE' || sendDues === 0 || sendDues === '0');
    const policyStatus = row[col('Policy Status')];
    const isLapsed = isLapsedStatus(policyStatus);
    const email = row[col('Email')];
    const advanceReminderColIdx = col('Advance Reminder Sent');
    const advanceReminderSentStr = advanceReminderColIdx !== -1 ? normalizeDateCellToYmd(row[advanceReminderColIdx], tz) : '';
    const lastReminderSentStr = normalizeDateCellToYmd(row[col('Last Reminder Sent')], tz);

    Logger.log('=== testAdvanceReminderForPolicy: ' + policyNumber + ' ===');
    Logger.log('Today: ' + todayStr + ' | Advance Days: ' + advanceDays + ' | Advance Target: ' + advanceTargetStr);
    Logger.log('Client Name: ' + row[col('Client Name')]);
    Logger.log('Due Date: ' + (dueDateStr || 'INVALID/NOT A DATE'));
    Logger.log('Is Advance-Target Match: ' + isAdvanceMatch);
    Logger.log('Is Due-Today Match: ' + isDueTodayMatch);
    Logger.log('Send Dues?: ' + sendDuesBool);
    Logger.log('Policy Status: ' + policyStatus + (isLapsed ? ' (LAPSED)' : ''));
    Logger.log('Email: ' + (email || '(BLANK)'));
    Logger.log('Advance Reminder Sent: ' + (advanceReminderSentStr || 'BLANK'));
    Logger.log('Last Reminder Sent: ' + (lastReminderSentStr || 'BLANK'));

    let verdict;
    if (!isAdvanceMatch && !isDueTodayMatch) verdict = 'NOT ELIGIBLE TODAY \u2014 due date matches neither touchpoint';
    else if (!sendDuesBool) verdict = 'WOULD SKIP \u2014 Send Dues? is off';
    else if (isLapsed) verdict = 'WOULD SKIP \u2014 policy is lapsed';
    else if (!email) verdict = 'WOULD SKIP \u2014 no email on file';
    else if (isAdvanceMatch && advanceReminderSentStr === todayStr) verdict = 'WOULD SKIP \u2014 advance reminder already sent today';
    else if (isDueTodayMatch && lastReminderSentStr === todayStr) verdict = 'WOULD SKIP \u2014 due-today reminder already sent today';
    else verdict = 'WOULD SEND (daysAhead=' + (isDueTodayMatch ? 0 : advanceDays) + ')';

    Logger.log('VERDICT: ' + verdict);
    break;
  }
  if (!found) Logger.log('Policy ' + policyNumber + ' not found in Dues Tracker.');
}

// Sends a REAL advance-style email using this policy's actual client
// name, due date, and daysAhead \u2014 but to the advisor's own Contact
// Email, not the client, and clearly marked as a TEST in the subject.
// Deliberately does NOT touch Advance Reminder Sent, matching the
// same "test emails never affect real tracking" rule the existing
// due-today test email already follows.
function sendAdvanceReminderTestEmail(policyNumber){
  const tz = Session.getScriptTimeZone();
  const advanceDays = getAdvanceDays().advanceDays;

  const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error('Dues Tracker sheet not found.');
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);

  let targetRow = null;
  for (let i = 1; i < data.length; i++){
    if (String(data[i][col('Policy Number')]).trim() === String(policyNumber).trim()){
      targetRow = data[i];
      break;
    }
  }
  if (!targetRow) throw new Error('Policy ' + policyNumber + ' not found in Dues Tracker.');

  const config = getBrandConfig();
  assertConfigured(config);
  const recipient = config.contactEmail;
  if (!recipient) throw new Error('Please set a Contact Email in Your Branding first.');

  const clientName = targetRow[col('Client Name')];
  const product = targetRow[col('Product')];
  const amount = targetRow[col('Premium Amount')];
  const dueDateRaw = targetRow[col('Due Date')];
  const dueDate = (dueDateRaw instanceof Date) ? dueDateRaw : new Date();

  const subjectDate = Utilities.formatDate(dueDate, tz, 'MMMM d').toUpperCase();
  const daysLabel = advanceDays === 1 ? ' IN 1 DAY' : ' IN ' + advanceDays + ' DAYS';
  const subject = 'TEST - PREMIUM DUE REMINDER' + daysLabel + ' - ' + subjectDate;
  const htmlBody = buildReminderEmailHtml(clientName, policyNumber, product, amount, dueDate, config, advanceDays);

  sendWithOptionalFromAlias(recipient, subject, {
    htmlBody: htmlBody,
    name: config.senderName,
    inlineImages: getEmailImages(config)
  }, config.contactEmail);

  return { success: true, sentTo: recipient, policyNumber: policyNumber, daysAhead: advanceDays };
}

// High-level troubleshooting summary \u2014 no emails sent, nothing written
// to the sheet. Run directly from the editor.
function runReminderDiagnosticNow(){
  const tz = Session.getScriptTimeZone();
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const advanceDays = getAdvanceDays().advanceDays;
  const advanceTargetDate = new Date();
  advanceTargetDate.setDate(advanceTargetDate.getDate() + advanceDays);
  const advanceTargetStr = Utilities.formatDate(advanceTargetDate, tz, 'yyyy-MM-dd');
  const autoSend = getAutoSendStatus().enabled;
  const advisorActive = isAdvisorActive();
  const triggerFound = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'sendDailyReminders');
  const quota = MailApp.getRemainingDailyQuota();

  const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
  let dueTodayMatches = 0, advanceMatches = 0, alreadySent = 0, eligible = 0, skipped = 0;

  if (sheet){
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const col = name => headers.indexOf(name);
    const advanceReminderColIdx = col('Advance Reminder Sent');

    for (let i = 1; i < data.length; i++){
      const row = data[i];
      const dueDateRaw = row[col('Due Date')];
      if (!(dueDateRaw instanceof Date)) continue;
      const dueDateStr = Utilities.formatDate(dueDateRaw, tz, 'yyyy-MM-dd');
      const isDueToday = dueDateStr === todayStr;
      const isAdvanceMatch = dueDateStr === advanceTargetStr;
      if (!isDueToday && !isAdvanceMatch) continue;
      if (isDueToday) dueTodayMatches++;
      if (isAdvanceMatch) advanceMatches++;

      const sendDues = row[col('Send Dues?')];
      const sendDuesBool = !(sendDues === false || sendDues === 'FALSE' || sendDues === 0 || sendDues === '0');
      const isLapsed = isLapsedStatus(row[col('Policy Status')]);
      const email = row[col('Email')];

      if (!sendDuesBool || isLapsed || !email){ skipped++; continue; }

      const trackingColIdx = isDueToday ? col('Last Reminder Sent') : advanceReminderColIdx;
      const sentStr = trackingColIdx !== -1 ? normalizeDateCellToYmd(row[trackingColIdx], tz) : '';
      if (sentStr === todayStr){ alreadySent++; } else { eligible++; }
    }
  }

  Logger.log('=== runReminderDiagnosticNow ===');
  Logger.log('Current Date: ' + todayStr);
  Logger.log('Advance Days Setting: ' + advanceDays);
  Logger.log('Advance Target Date: ' + advanceTargetStr);
  Logger.log('Due-Today Matches: ' + dueTodayMatches);
  Logger.log('Advance-Day Matches: ' + advanceMatches);
  Logger.log('Already Sent Today: ' + alreadySent);
  Logger.log('Eligible To Send: ' + eligible);
  Logger.log('Skipped (Send Dues off / lapsed / no email): ' + skipped);
  Logger.log('Remaining Email Quota: ' + quota);
  Logger.log('Auto-Send Status: ' + (autoSend ? 'ON' : 'OFF'));
  Logger.log('Daily Trigger Status: ' + (triggerFound ? 'FOUND' : 'MISSING'));
  Logger.log('Advisor Active: ' + (advisorActive ? 'YES' : 'NO (hard-stopped)'));
}

/* ============================================================
   BRIDGE MODE (company Google accounts, e.g. Sun Life)
   ------------------------------------------------------------
   Company accounts can't deploy with "Who has access: Anyone", so the
   Client Pulse website can't call this script directly. Instead the
   buyer opens THIS script's Web App link (signed in with the company
   Google account). The page below shows the live Client Pulse app
   from the JCC website inside it, and passes every request the app
   makes to doGet / doPost here through google.script.run \u2014 no
   internet round-trip to the script, so the company access rule is
   satisfied. Nothing else in this file changes: the license check,
   inactivity rules and triggers all run exactly as before.
   ============================================================ */
const CP_BRIDGE_APP_URL = 'https://clientpulse.jccbusinesssolutions.com/';
const CP_BRIDGE_APP_ORIGIN = 'https://clientpulse.jccbusinesssolutions.com';

function cpBridgePage_(e){
  let selfUrl = '';
  try{ selfUrl = ScriptApp.getService().getUrl() || ''; }catch(err){}
  // This script is created from inside the buyer's sheet (Extensions >
  // Apps Script), so it can connect that sheet itself \u2014 no Save & Connect.
  try{
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty('SPREADSHEET_ID')){
      const own = SpreadsheetApp.getActiveSpreadsheet();
      if (own) props.setProperty('SPREADSHEET_ID', own.getId());
    }
  }catch(err){}
  let appSrc = CP_BRIDGE_APP_URL + '?bridge=1&su=' + encodeURIComponent(selfUrl);
  // Login hand-off from clientpulse.jccbusinesssolutions.com (so the buyer
  // doesn't log in twice). Passed through untouched; the app checks it
  // with the Client Pulse login service before using it.
  const p = (e && e.parameter) || {};
  if (/^[^\s@]+@[^\s@]+$/.test(String(p.cpe || '')) && /^[A-Za-z0-9-]{10,64}$/.test(String(p.cpt || ''))){
    appSrc += '&cpe=' + encodeURIComponent(p.cpe) + '&cpt=' + encodeURIComponent(p.cpt);
  }
  const html =
    '<!doctype html><html><head><base target="_top">' +
    '<style>html,body{margin:0;height:100%;overflow:hidden;background:#F8F5EE}' +
    'iframe{border:0;display:block;width:100%;height:100%}</style></head><body>' +
    '<script>' +
    'var ORIGIN=' + JSON.stringify(CP_BRIDGE_APP_ORIGIN) + ';' +
    'var f=document.createElement("iframe");' +
    'f.src=' + JSON.stringify(appSrc) + ';' +
    'f.allow="clipboard-read; clipboard-write";' +
    'window.addEventListener("message",function(ev){' +
      'if(ev.origin!==ORIGIN||ev.source!==f.contentWindow)return;' +
      'var m=ev.data||{};' +
      'if(m.cpBridge==="hello"){f.contentWindow.postMessage({cpBridge:"ready"},ORIGIN);return;}' +
      'if(m.cpBridge!=="req")return;' +
      'google.script.run' +
        '.withSuccessHandler(function(r){f.contentWindow.postMessage({cpBridge:"res",id:m.id,ok:true,res:r},ORIGIN);})' +
        '.withFailureHandler(function(er){f.contentWindow.postMessage({cpBridge:"res",id:m.id,ok:false,error:String(er&&er.message||er)},ORIGIN);})' +
        '.cpBridgeCall(String(m.method||"GET"),String(m.query||""),m.body==null?"":String(m.body));' +
    '});' +
    'document.body.appendChild(f);' +
    '</scr' + 'ipt></body></html>';
  return HtmlService.createHtmlOutput(html)
    .setTitle('Client Pulse')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

// Called by the bridge page. Rebuilds the same request object Apps
// Script would give doGet / doPost for a normal web request, runs it,
// and hands back the text the app would have received.
function cpBridgeCall(method, query, body){
  try{
    let out;
    if (String(method).toUpperCase() === 'POST'){
      out = doPost({ parameter: cpBridgeParseQuery_(query).parameter, parameters: cpBridgeParseQuery_(query).parameters,
                     queryString: query || '', postData: { contents: body || '', type: 'text/plain', length: (body || '').length } });
    } else {
      const q = cpBridgeParseQuery_(query);
      if (!q.parameter.action) return { status: 400, body: JSON.stringify({ error: 'Unknown action' }), mime: 'application/json' };
      out = doGet({ parameter: q.parameter, parameters: q.parameters, queryString: query || '' });
    }
    const text = out && typeof out.getContent === 'function' ? out.getContent() : String(out == null ? '' : out);
    let mime = 'application/json';
    try{ if (out && typeof out.getMimeType === 'function' && String(out.getMimeType()).indexOf('JSON') === -1) mime = 'text/plain'; }catch(err){}
    return { status: 200, body: text, mime: mime };
  }catch(err){
    // Also written to Apps Script > Executions, so it can be read there.
    console.error('cpBridgeCall ' + method + ' failed: ' + (err && err.stack || err));
    return { status: 500, body: JSON.stringify({ error: 'BRIDGE_ERROR', message: String(err && err.message || err) }), mime: 'application/json' };
  }
}

function cpBridgeParseQuery_(query){
  const parameter = {}, parameters = {};
  String(query || '').split('&').forEach(function(pair){
    if (!pair) return;
    const i = pair.indexOf('=');
    const k = decodeURIComponent((i === -1 ? pair : pair.slice(0, i)).replace(/\+/g, ' '));
    const v = i === -1 ? '' : decodeURIComponent(pair.slice(i + 1).replace(/\+/g, ' '));
    if (!(k in parameter)) parameter[k] = v;
    (parameters[k] = parameters[k] || []).push(v);
  });
  return { parameter: parameter, parameters: parameters };
}

/* ============================================================
   PHOTO STORAGE \u2014 Drive, or the buyer's own Sheet when Drive is off
   ------------------------------------------------------------
   Header, footer and profile photos are normally saved as files in
   the buyer's Google Drive. Some company accounts (e.g. Sun Life)
   have Drive switched off for Apps Script ("disabled by your domain
   administrator"). Then the photo is kept in a hidden tab of the
   buyer's own Client Pulse sheet instead, and its id is saved as
   "sheet:<name>". Everything that reads a photo goes through
   cpGetImageBlob_, so both kinds of id work everywhere.
   ============================================================ */
const CP_IMAGE_SHEET = '_CP_IMAGES';
const CP_IMAGE_CHUNK = 45000; // a cell holds up to 50,000 characters
const cpImageCache_ = {};

function cpSaveImage_(name, base64, mimeType, fileName){
  if (PropertiesService.getScriptProperties().getProperty('CP_IMAGES_IN_SHEET') !== '1'){
    try{
      const blob = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, fileName);
      return DriveApp.createFile(blob).getId();
    }catch(err){
      const msg = String(err && err.message || err);
      // Only a company policy block (e.g. Sun Life: "disabled by your domain
      // administrator") switches this account to sheet storage for good.
      // Any other Drive error is a normal failure, so personal Gmail
      // accounts never move off Drive because of a one-off glitch.
      if (!/domain administrator|disabled by your (domain|organization)|admin(istrator)? has (disabled|turned off)/i.test(msg)) throw err;
      PropertiesService.getScriptProperties().setProperty('CP_IMAGES_IN_SHEET', '1');
      console.warn('Drive turned off for this account, storing ' + name + ' photo in the sheet: ' + msg);
    }
  }
  const sh = cpImageSheet_();
  const chunks = [];
  for (let i = 0; i < base64.length; i += CP_IMAGE_CHUNK) chunks.push(base64.slice(i, i + CP_IMAGE_CHUNK));
  const row = [name, mimeType, fileName, chunks.length].concat(chunks);
  const r = cpImageRow_(sh, name);
  if (r) sh.getRange(r, 1, 1, sh.getLastColumn() || 1).clearContent();
  const target = r || sh.getLastRow() + 1;
  if (sh.getMaxColumns() < row.length) sh.insertColumnsAfter(sh.getMaxColumns(), row.length - sh.getMaxColumns());
  sh.getRange(target, 1, 1, row.length).setValues([row]);
  delete cpImageCache_['sheet:' + name];
  return 'sheet:' + name;
}

function cpGetImageBlob_(id){
  id = String(id || '');
  if (id.indexOf('sheet:') !== 0) return DriveApp.getFileById(id).getBlob();
  if (cpImageCache_[id]) return cpImageCache_[id].copyBlob();
  const name = id.slice(6);
  const sh = cpImageSheet_();
  const r = cpImageRow_(sh, name);
  if (!r) throw new Error('Photo "' + name + '" not found \u2014 please upload it again.');
  const head = sh.getRange(r, 1, 1, 4).getValues()[0];
  const n = Number(head[3]) || 0;
  const base64 = n ? sh.getRange(r, 5, 1, n).getValues()[0].join('') : '';
  const blob = Utilities.newBlob(Utilities.base64Decode(base64), String(head[1] || 'image/png'), String(head[2] || name + '.png'));
  cpImageCache_[id] = blob;
  return blob.copyBlob();
}

function cpTrashImage_(id){
  id = String(id || '');
  try{
    if (id.indexOf('sheet:') === 0){
      const sh = cpImageSheet_(); const r = cpImageRow_(sh, id.slice(6));
      if (r) sh.deleteRow(r);
      delete cpImageCache_[id];
    } else if (id){
      DriveApp.getFileById(id).setTrashed(true);
    }
  }catch(e){ /* already gone, or Drive unavailable */ }
}

function cpImageSheet_(){
  const ss = getSpreadsheet();
  let sh = ss.getSheetByName(CP_IMAGE_SHEET);
  if (!sh){
    sh = ss.insertSheet(CP_IMAGE_SHEET);
    sh.hideSheet();
  }
  return sh;
}

function cpImageRow_(sh, name){
  const last = sh.getLastRow();
  if (!last) return 0;
  const names = sh.getRange(1, 1, last, 1).getValues();
  for (let i = 0; i < names.length; i++) if (String(names[i][0]) === name) return i + 1;
  return 0;
}

// True when an address is the Google account this script runs as \u2014
// used to skip CC-ing the advisor on their own emails (Sun Life
// accounts send from the same address they'd be CC'd on).
function cpIsOwnAddress_(addr){
  try{
    const me = String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
    return !!me && String(addr || '').trim().toLowerCase() === me;
  }catch(e){ return false; }
}

/* ============================================================
   COLUMN-TITLE ROWS FROM SOURCE FILES
   Some AHO exports carry a second row of column titles ("Policy
   number", "Policy owner", "Email address"...). Those must never be
   saved as a client. Uploads filter them out, and any already saved
   by an older upload are removed on the next upload.
   ============================================================ */
function cpIsDuesHeaderLike_(policyNumber, clientName, email){
  const p = String(policyNumber == null ? '' : policyNumber).trim().toLowerCase();
  const n = String(clientName == null ? '' : clientName).trim().toLowerCase();
  const e = String(email == null ? '' : email).trim().toLowerCase();
  if (/^(policy\s*(number|no\.?|#|id)?|id number)$/.test(p)) return true;
  return /^e-?mail(\s*address)?$/.test(e) && /^(policy\s*owner|client\s*name|owner|insured(\s*name)?|name)$/.test(n);
}
function cpIsBirthdayHeaderLike_(fullName, email){
  const n = String(fullName == null ? '' : fullName).trim().toLowerCase();
  const e = String(email == null ? '' : email).trim().toLowerCase();
  if (/^e-?mail(\s*address)?$/.test(e)) return true;
  return /^(full\s*name|client\s*name|name|policy\s*owner)$/.test(n) && !/@/.test(e);
}
function cpRemoveHeaderLikeRows_(sheet, isHeaderLike){
  if (!sheet) return 0;
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const values = sheet.getRange(2, 1, last - 1, Math.max(sheet.getLastColumn(), 1)).getValues();
  let removed = 0;
  for (let i = values.length - 1; i >= 0; i--){   // bottom-up so row numbers stay valid
    if (isHeaderLike(values[i])){ sheet.deleteRow(i + 2); removed++; }
  }
  return removed;
}

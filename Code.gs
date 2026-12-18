const SPREADSHEET_ID = '1X6mw_MzNMgIGbS1XMFxdXEGjONEGPRIrwGPaBrYeiqs';
const SHEET_NAME = 'Applicants';
const RESUME_FOLDER_ID = '1WftKBM2t-75Kev02byM74qpBzNrRbZlJ';

// ===== Private portal: staff accounts, sessions and the gate =====
// Every call from the page goes through apiCall, which needs a valid session. The functions behind it are
// private (their names end with an underscore), so nothing can be reached without logging in first.
var API_GLOBAL_ = this;
// functions that work on the logged-in staff member, so they are given the session's email
var API_ME_ = { meGet: 1, meSavePhoto: 1, meChangePassword: 1 };

const ACC_SHEET_NAME_ = 'Staff Accounts';
const ACC_HEADERS_ = ['EMAIL', 'NAME', 'SALT', 'HASH', 'PHOTO', 'CREATED', 'CODE HASH', 'CODE EXPIRES', 'CODE TRIES', 'LAST LOGIN', 'USERNAME'];
const ACC_SESSION_MS_ = 7 * 24 * 3600 * 1000;
const ACC_CODE_MS_ = 15 * 60 * 1000;
const ACC_PHOTO_MAX_ = 45000;

function accEmail_(v) {
  return (v === null || v === undefined ? '' : v).toString().trim().toLowerCase();
}

function accValidEmail_(e) {
  return /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(e) && e.length <= 120;
}

function accSheet_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(ACC_SHEET_NAME_);
  if (sheet) {
    if (!sheet.getRange(1, ACC_HEADERS_.length).getValue()) sheet.getRange(1, ACC_HEADERS_.length).setValue(ACC_HEADERS_[ACC_HEADERS_.length - 1]);
    return sheet;
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sheet = ss.getSheetByName(ACC_SHEET_NAME_);
    if (sheet) return sheet;
    sheet = ss.insertSheet(ACC_SHEET_NAME_);
    sheet.getRange(1, 1, 1, ACC_HEADERS_.length).setValues([ACC_HEADERS_]);
    sheet.getRange('A:K').setNumberFormat('@');
    sheet.setFrozenRows(1);
    return sheet;
  } finally {
    lock.releaseLock();
  }
}

function accRec_(v, row) {
  var r = v.map(function(x) { return x === null || x === undefined ? '' : x.toString(); });
  return { row: row, email: accEmail_(r[0]), name: r[1], salt: r[2], hash: r[3], photo: r[4], created: r[5], codeHash: r[6], codeExpires: r[7], codeTries: r[8], lastLogin: r[9], username: r[10] };
}

function accFind_(sheet, email) {
  var last = sheet.getLastRow();
  if (!email || last < 2) return null;
  var rows = sheet.getRange(2, 1, last - 1, ACC_HEADERS_.length).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (accEmail_(rows[i][0]) === email) return accRec_(rows[i], i + 2);
  }
  return null;
}

function accFindUser_(sheet, username) {
  var last = sheet.getLastRow();
  username = accEmail_(username);
  if (!username || last < 2) return null;
  var rows = sheet.getRange(2, 1, last - 1, ACC_HEADERS_.length).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (accEmail_(rows[i][10]) === username) return accRec_(rows[i], i + 2);
  }
  return null;
}

// The id in a session: the email, or "u:" and the username for an account made without an email.
function accFindById_(sheet, id) {
  id = id || '';
  return id.indexOf('u:') === 0 ? accFindUser_(sheet, id.slice(2)) : accFind_(sheet, id);
}

// Writes a whole account row (new, or the row found).
function accSave_(sheet, rec) {
  var row = rec.row || sheet.getLastRow() + 1;
  var range = sheet.getRange(row, 1, 1, ACC_HEADERS_.length);
  range.setNumberFormat('@');
  range.setValues([[rec.email, rec.name || '', rec.salt || '', rec.hash || '', rec.photo || '', rec.created || '', rec.codeHash || '', rec.codeExpires || '', rec.codeTries || '', rec.lastLogin || '', rec.username || '']]);
  rec.row = row;
  return rec;
}

// Only people whose email is in the Register sheet can have an account.
function accPerson_(email) {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Register');
  if (!sheet || sheet.getLastRow() < 2) return null;
  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (accEmail_(rows[i][2]) === email && rows[i][0]) return { name: rows[i][0].toString().trim(), email: email };
  }
  // an account a superuser made by hand does not need to be on the Register sheet
  var made = accFind_(accSheet_(), email);
  return made && made.username ? { name: made.name, email: email } : null;
}

function accHash_(salt, text) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(salt + '|' + text, cnSecret_() + '|pw'));
}

function accSign_(text) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(text, cnSecret_() + '|staff'));
}

function staffToken_(id) {
  var exp = Date.now() + ACC_SESSION_MS_;
  var body = Utilities.base64EncodeWebSafe(exp + '|' + id);
  return { token: body + '.' + accSign_(body), expiresAt: exp };
}

// The email of a valid staff session, or ''. Staff tokens are signed differently from admin tokens, so neither works as the other.
function staffEmail_(token) {
  if (typeof token !== 'string') return '';
  var parts = token.split('.');
  if (parts.length !== 2 || accSign_(parts[0]) !== parts[1]) return '';
  try {
    var payload = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString();
    var cut = payload.indexOf('|');
    if (parseInt(payload.slice(0, cut), 10) <= Date.now()) return '';
    return payload.slice(cut + 1);
  } catch (e) {
    return '';
  }
}

function sessionOk_(token) {
  return !!staffEmail_(token) || cnTokenValid_(token);
}

function accRandomCode_() {
  var n = parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 1000000;
  return ('000000' + n).slice(-6);
}

// Counts tries in the cache; returns how many there have been in the window.
function accBump_(key, seconds) {
  var cache = CacheService.getScriptCache();
  var n = (parseInt(cache.get(key), 10) || 0) + 1;
  cache.put(key, String(n), seconds);
  return n;
}

// Create an account or reset a password: a 6-digit code is emailed to the address on file.
function authRequestCode(email) {
  email = accEmail_(email);
  if (!accValidEmail_(email)) return { ok: false, error: 'Type a valid email address.' };
  var cache = CacheService.getScriptCache();
  var generic = { ok: true, message: 'If that email is on the staff list, a 6-digit code was sent to it. Check your inbox and spam folder.' };
  if (cache.get('sent:' + email)) return { ok: false, error: 'A code was just sent. Please wait a minute before asking again.' };
  if (accBump_('hour:' + email, 3600) > 5) return { ok: false, error: 'Too many requests. Please try again in an hour.' };
  cache.put('sent:' + email, '1', 60);
  var person = accPerson_(email);
  if (!person) return generic;
  if (MailApp.getRemainingDailyQuota() < 1) return { ok: false, error: 'The email limit for today is used up. Please try again tomorrow.' };
  var code = accRandomCode_();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = accSheet_();
    var rec = accFind_(sheet, email) || { email: email };
    rec.name = person.name;
    rec.codeHash = accHash_('code|' + email, code);
    rec.codeExpires = String(Date.now() + ACC_CODE_MS_);
    rec.codeTries = '0';
    accSave_(sheet, rec);
  } finally {
    lock.releaseLock();
  }
  MailApp.sendEmail({
    to: email,
    name: 'Puerto Community Hospital',
    subject: 'Your PCH portal code: ' + code,
    body: 'Hello ' + person.name + ',\n\nYour code for the Puerto Community Hospital staff portal is ' + code + '.\nIt works for 15 minutes.\n\nIf you did not ask for this, you can ignore this email.'
  });
  return generic;
}

// Sets the password with the emailed code, then logs the person in.
function authSetPassword(email, code, password) {
  email = accEmail_(email);
  password = (password === null || password === undefined ? '' : password).toString();
  if (!accValidEmail_(email)) return { ok: false, error: 'Type a valid email address.' };
  if (password.length < 8 || password.length > 64) return { ok: false, error: 'Password: 8 to 64 characters.' };
  var bad = { ok: false, error: 'That code is not right or has expired. Ask for a new one.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = accSheet_();
    var rec = accFind_(sheet, email);
    if (!rec || !rec.codeHash || Date.now() > Number(rec.codeExpires) || Number(rec.codeTries) >= 5) return bad;
    if (accHash_('code|' + email, (code === null || code === undefined ? '' : code).toString().trim()) !== rec.codeHash) {
      rec.codeTries = String(Number(rec.codeTries) + 1);
      accSave_(sheet, rec);
      return bad;
    }
    var person = accPerson_(email);
    if (!person) return bad;
    rec.name = person.name;
    rec.salt = Utilities.getUuid();
    rec.hash = accHash_(rec.salt, password);
    rec.codeHash = ''; rec.codeExpires = ''; rec.codeTries = '';
    rec.created = rec.created || Utilities.formatDate(new Date(), PB_TZ_, 'yyyy-MM-dd HH:mm');
    rec.lastLogin = Utilities.formatDate(new Date(), PB_TZ_, 'yyyy-MM-dd HH:mm');
    accSave_(sheet, rec);
    var s = staffToken_(email);
    return { ok: true, token: s.token, expiresAt: s.expiresAt, email: email, name: rec.name };
  } finally {
    lock.releaseLock();
  }
}

// Staff log in with their email or username; admins with their admin username.
function authLogin(id, password) {
  id = (id === null || id === undefined ? '' : id).toString().trim();
  password = (password === null || password === undefined ? '' : password).toString();
  if (!id || !password) return { ok: false, error: 'Type your email or username and your password.' };
  var key = 'fail:' + accEmail_(id);
  var cache = CacheService.getScriptCache();
  if ((parseInt(cache.get(key), 10) || 0) >= 5) return { ok: false, error: 'Too many tries. Wait 15 minutes, or use "Forgot password".' };
  var wrong = { ok: false, error: 'Wrong email, username or password.' };
  var sheet = accSheet_();
  var rec = id.indexOf('@') !== -1 ? accFind_(sheet, accEmail_(id)) : accFindUser_(sheet, id);
  if (rec) {
    if (!rec.hash || accHash_(rec.salt, password) !== rec.hash) {
      accBump_(key, 900);
      Utilities.sleep(800);
      return wrong;
    }
    // an account made from the Register sheet stops working when the person is taken off it
    if (!rec.username && !accPerson_(rec.email)) return { ok: false, error: 'This email is no longer on the staff list. Please contact HR.' };
    cache.remove(key);
    rec.lastLogin = Utilities.formatDate(new Date(), PB_TZ_, 'yyyy-MM-dd HH:mm');
    accSave_(sheet, rec);
    var s = staffToken_(rec.email || 'u:' + accEmail_(rec.username));
    return { ok: true, token: s.token, expiresAt: s.expiresAt, email: rec.email, name: rec.name };
  }
  if (id.indexOf('@') !== -1) {
    accBump_(key, 900);
    Utilities.sleep(800);
    return wrong;
  }
  var admin = chiefNurseLogin_({ username: id, password: password });
  if (!admin || !admin.ok) { accBump_(key, 900); return wrong; }
  return { ok: true, token: admin.token, expiresAt: admin.expiresAt, admin: true, isSuper: !!admin.isSuper, name: id };
}

// The one door into the app: checks the session, then runs the named action.
function apiCall(token, name, args) {
  if (!sessionOk_(token)) throw new Error('SESSION_EXPIRED');
  name = (name === null || name === undefined ? '' : name).toString();
  args = Array.isArray(args) ? args : [];
  if (API_ME_.hasOwnProperty(name)) {
    var email = staffEmail_(token);
    if (!email) throw new Error('Log in with your staff email to use this.');
    return API_GLOBAL_[name + '_'].apply(null, [email].concat(args));
  }
  if (!API_ALLOW_.hasOwnProperty(name) || typeof API_GLOBAL_[name + '_'] !== 'function') throw new Error('Unknown action');
  return API_GLOBAL_[name + '_'].apply(null, args);
}

// ----- the logged-in staff member's own profile (id: their email, or "u:" and username) -----
function meGet_(id) {
  var rec = accFindById_(accSheet_(), id);
  if (!rec) return { ok: false, error: 'Account not found. Please log in again.' };
  return { ok: true, email: rec.email, username: rec.username, name: rec.name, photo: rec.photo };
}

function meSavePhoto_(id, photo) {
  photo = (photo === null || photo === undefined ? '' : photo).toString();
  if (photo && !(photo.length <= ACC_PHOTO_MAX_ && /^data:image\/(jpeg|png);base64,[A-Za-z0-9+\/=]+$/.test(photo))) return { ok: false, error: 'That picture could not be used. Try a smaller JPG or PNG.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = accSheet_();
    var rec = accFindById_(sheet, id);
    if (!rec) return { ok: false, error: 'Account not found.' };
    rec.photo = photo;
    accSave_(sheet, rec);
    return { ok: true, photo: photo };
  } finally {
    lock.releaseLock();
  }
}

function meChangePassword_(id, oldPassword, newPassword) {
  newPassword = (newPassword === null || newPassword === undefined ? '' : newPassword).toString();
  if (newPassword.length < 8 || newPassword.length > 64) return { ok: false, error: 'New password: 8 to 64 characters.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = accSheet_();
    var rec = accFindById_(sheet, id);
    if (!rec || !rec.hash || accHash_(rec.salt, (oldPassword === null || oldPassword === undefined ? '' : oldPassword).toString()) !== rec.hash) return { ok: false, error: 'Your current password is not right.' };
    rec.salt = Utilities.getUuid();
    rec.hash = accHash_(rec.salt, newPassword);
    accSave_(sheet, rec);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// ----- Accounts, managed by a superuser: name, username, email and password -----
// Passwords are kept scrambled, so they cannot be shown; a superuser can set or reset one.
function accAll_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var out = [];
  sheet.getRange(2, 1, last - 1, ACC_HEADERS_.length).getValues().forEach(function(v, i) {
    var r = v.map(function(x) { return x === null || x === undefined ? '' : x.toString(); });
    if (!r[0] && !r[10]) return;
    out.push({ row: i + 2, email: accEmail_(r[0]), name: r[1], salt: r[2], hash: r[3], photo: r[4], created: r[5], codeHash: r[6], codeExpires: r[7], codeTries: r[8], lastLogin: r[9], username: r[10] });
  });
  return out;
}

function accKey_(rec) {
  return rec.email || (rec.username ? 'u:' + accEmail_(rec.username) : '');
}

function listAccounts_(data) {
  var denied = cnSuperError_(data && data.token);
  if (denied) return denied;
  var recs = accAll_(accSheet_());
  var have = {};
  var items = recs.map(function(r) {
    if (r.email) have[r.email] = true;
    return { key: accKey_(r), name: r.name, username: r.username, email: r.email, hasPassword: !!r.hash, lastLogin: r.lastLogin, hasAccount: true };
  });
  // staff with an email on file who have not made an account yet
  var reg = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Register');
  if (reg && reg.getLastRow() > 1) {
    reg.getRange(2, 1, reg.getLastRow() - 1, 3).getValues().forEach(function(v) {
      var email = accEmail_(v[2]);
      if (!email || !v[0] || have[email]) return;
      have[email] = true;
      items.push({ key: '', name: v[0].toString().trim(), username: '', email: email, hasPassword: false, lastLogin: '', hasAccount: false });
    });
  }
  items.sort(function(a, b) { var x = a.name.toLowerCase(), y = b.name.toLowerCase(); return x < y ? -1 : (x > y ? 1 : 0); });
  return { ok: true, items: items };
}

// Makes an account, or changes one (key from the list). A blank password on an existing account keeps the old one.
function saveAccount_(data) {
  var denied = cnSuperError_(data && data.token);
  if (denied) return denied;
  var clean = function(v, max) { return (v === null || v === undefined ? '' : v).toString().replace(/\s+/g, ' ').trim().slice(0, max); };
  var name = clean(data.name, 80), username = clean(data.username, 30), email = accEmail_(data.email);
  var password = (data.password === null || data.password === undefined ? '' : data.password).toString();
  if (!name) return { ok: false, error: 'Type the name.' };
  if (!username && !email) return { ok: false, error: 'Type a username or an email, so the person can log in.' };
  if (username && !/^[A-Za-z0-9._-]{3,30}$/.test(username)) return { ok: false, error: 'Username: 3 to 30 letters or numbers (no spaces).' };
  if (email && !accValidEmail_(email)) return { ok: false, error: 'That email address does not look right.' };
  if (password && (password.length < 8 || password.length > 64)) return { ok: false, error: 'Password: 8 to 64 characters.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = accSheet_();
    var recs = accAll_(sheet);
    var key = (data.key || '').toString();
    var rec = key ? recs.filter(function(r) { return accKey_(r) === key; })[0] : null;
    if (key && !rec) return { ok: false, error: 'That account was not found. Press Refresh and try again.' };
    if (!rec && recs.some(function(r) { return email && r.email === email; })) return { ok: false, error: 'An account with that email already exists.' };
    if (username) {
      var lower = username.toLowerCase();
      if (recs.some(function(r) { return r !== rec && r.username && r.username.toLowerCase() === lower; })) return { ok: false, error: 'That username is taken.' };
      if (adminRows_(adminSheet_()).some(function(a) { return a.user && a.user.toLowerCase() === lower; })) return { ok: false, error: 'That username belongs to an admin login. Choose another.' };
    }
    if (rec && email && recs.some(function(r) { return r !== rec && r.email === email; })) return { ok: false, error: 'Another account already uses that email.' };
    var isNew = !rec;
    if (isNew && !password && !email) return { ok: false, error: 'Type a password, or an email so the person can make one.' };
    rec = rec || { created: Utilities.formatDate(new Date(), PB_TZ_, 'yyyy-MM-dd HH:mm') };
    rec.name = name; rec.username = username; rec.email = email;
    if (password) { rec.salt = Utilities.getUuid(); rec.hash = accHash_(rec.salt, password); rec.codeHash = ''; rec.codeExpires = ''; rec.codeTries = ''; }
    accSave_(sheet, rec);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return listAccounts_(data);
}

// Takes the login away. The person stays on the staff list.
function removeAccount_(data) {
  var denied = cnSuperError_(data && data.token);
  if (denied) return denied;
  var key = (data.key || '').toString();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = accSheet_();
    var rec = key ? accAll_(sheet).filter(function(r) { return accKey_(r) === key; })[0] : null;
    if (!rec) return { ok: false, error: 'That account was not found. Press Refresh and try again.' };
    sheet.deleteRow(rec.row);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return listAccounts_(data);
}

// What the page needs after login (it used to be written into the page for everyone).
function getBootData_() {
  return { policyOptions: getPolicyOptions_(), departmentOptions: getDepartmentOptions_(), payrollUrl: getPayrollUrl_() };
}

// The forms (application, supply request, YAKAP, register) are served only after login.
function getFormPage_(page) {
  var appUrl = ScriptApp.getService().getUrl();
  if (page === 'apply') return getApplyHtml_(appUrl);
  if (page === 'request') return getSupplyRequestFormHtml_(appUrl);
  if (page === 'yakap') return getYakapFormHtml_(appUrl);
  if (page === 'register') return getRegisterFormHtml_(appUrl);
  throw new Error('Unknown page');
}

// A small page that asks for the login, then loads the form into itself.
function formShell_(page, title) {
  var shim = HtmlService.createHtmlOutputFromFile('Shim').getContent();
  return '<!DOCTYPE html><html><head><base target="_top"><meta name="viewport" content="width=device-width, initial-scale=1"><title>' + title + '</title></head><body>' + shim +
    '<script>window.pchOnLogin = function(){ pchRun().withSuccessHandler(function(html){ document.open(); document.write(html); document.close(); })' +
    '.withFailureHandler(function(){ pchShowGate_("Could not open the form. Please try again."); }).getFormPage(' + JSON.stringify(page) + '); };' +
    ' pchStart_();</script></body></html>';
}

function doGet(e) {
  var page = e && e.parameter && e.parameter.page;
  var titles = { apply: 'PCH Online Application Form', request: 'PCH Supply Request Form', yakap: 'PCH YAKAP', register: 'PCH Register' };
  if (page && titles.hasOwnProperty(page)) {
    return HtmlService.createHtmlOutput(formShell_(page, titles[page]))
      .setTitle(titles[page])
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  var template = HtmlService.createTemplateFromFile('Index');
  template.appUrl = ScriptApp.getService().getUrl();
  template.tabSettingsJson = JSON.stringify(readTabSettings_());
  template.deptLabelsJson = JSON.stringify(readDeptLabels_());
  template.chatTabsJson = JSON.stringify(readChatTabs_());
  return template.evaluate()
    .setTitle('app.pch.hospital')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

var API_ALLOW_ = {
  listAccounts: 1, saveAccount: 1, removeAccount: 1, submitApplication: 1, getApplicants: 1, setApplicantStatus: 1, submitSupplyRequest: 1, getSupplyRequests: 1, 
  setSupplyRequestStatus: 1, setSupplyRequestRemarks: 1, getSupplyRequestChat: 1, replySupplyRequest: 1, 
  sendSupplyRequestNotification: 1, submitEndorsement: 1, getEndorsementReports: 1, getDailyEndorsementSummary: 1, 
  setFacilityPhoto: 1, pingPresence: 1, getOnlineCount: 1, getRoomsCensusTriggerStatus: 1, getRoomsBoard: 1, 
  updateRoomStatusOnly: 1, addRoom: 1, renameRoom: 1, renameRoomType: 1, removeRoom: 1, reportFacilityCheck: 1, 
  setFacilityRemarks: 1, setFacilityResolveStatus: 1, setFacilityDefect: 1, setFacilityDefects: 1, setFacilityDefectsBulk: 1, 
  getPayrollUrl: 1, getDepartmentOptions: 1, getPolicyOptions: 1, submitIncidentReport: 1, submitYakap: 1, 
  getYakapSummary: 1, sendIncidentReportNotification: 1, getSchedule: 1, saveSchedule: 1, getRoleOptions: 1, 
  getRoleCategories: 1, getDirectoryList: 1, listStaffDirectory: 1, saveStaffEntry: 1, removeStaffEntry: 1, 
  getChat: 1, postChat: 1, removeChat: 1, saveChatTabs: 1, getChatDirectory: 1, saveChatContact: 1, removeChatContact: 1, 
  getRegisterNames: 1, getRegisterInfoByName: 1, updateRegisterInfo: 1, submitActivity: 1, getActivities: 1, 
  chiefNurseLogin: 1, uploadChiefNursePhoto: 1, submitChiefNurseRound: 1, getChiefNurseReport: 1, getTabSettings: 1, 
  saveTabSettings: 1, saveDeptLabel: 1, setAdminHr: 1, listAdminUsers: 1, addAdminUser: 1, removeAdminUser: 1, 
  getDohItems: 1, setDohStatus: 1, setDohRemarks: 1, addDohItem: 1, deleteDohItem: 1, uploadDohDocuments: 1, 
  getPlaybookChecks: 1, setPlaybookRemark: 1, setPlaybookStaff: 1, setPlaybookTick: 1, getPlaybookAudit: 1, 
  getChiefNurseQuestions: 1, saveChiefNurseQuestions: 1, getAttendance: 1, saveAttendanceMarks: 1, importAttendanceLogs: 1, 
  saveAttendanceStaff: 1, getHrIRs: 1, updateHrIR: 1, getAttendanceIRs: 1, saveAttendanceIR: 1, getPptList: 1, 
  addPptItem: 1, updatePptItem: 1, deletePptItem: 1, getPolicyList: 1, blastPolicyEmail: 1, getFeedbackCallOuts: 1, 
  setFeedbackCallOutRole: 1, setFeedbackCallOutRemarks: 1, setFeedbackCallOutStatus: 1, setFeedbackCallOutResultPhoto: 1, 
  addFeedbackCallOut: 1, deleteFeedbackCallOut: 1, renameFeedbackCallOut: 1, authenticateAdmin: 1, submitPTORequest: 1, 
  getPTORequests: 1, setPTORequestStatus: 1, getBootData: 1, getFormPage: 1
};

function submitApplication_(data) {
  var parentFolder = DriveApp.getFolderById(RESUME_FOLDER_ID);
  var applicantFolder = parentFolder.createFolder(
    (data.lastName || 'Applicant') + '_' + (data.firstName || '') + '_' + new Date().getTime()
  );
  applicantFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  var resumeUrl = '';
  if (data.resumeBase64 && data.resumeFileName) {
    var decoded = Utilities.base64Decode(data.resumeBase64);
    var blob = Utilities.newBlob(decoded, data.resumeMimeType, data.resumeFileName);
    var file = applicantFolder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    resumeUrl = file.getUrl();
  }

  var letterUrl = '';
  if (data.letterBase64 && data.letterFileName) {
    var decodedLetter = Utilities.base64Decode(data.letterBase64);
    var letterBlob = Utilities.newBlob(decodedLetter, data.letterMimeType, data.letterFileName);
    var letterFile = applicantFolder.createFile(letterBlob);
    letterFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    letterUrl = letterFile.getUrl();
  }

  var schoolEntries = (data.schoolEntries || []).filter(function(e) {
    return e && (e.school || e.graduationDate);
  });
  var workEntries = (data.workEntries || []).filter(function(e) {
    return e && (e.company || e.position || e.serviceStart || e.serviceEnd || e.yearsService);
  });

  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_NAME);

  sheet.appendRow([
    new Date(),
    data.lastName,
    data.firstName,
    data.middleName,
    data.email,
    data.contactNumber,
    data.address,
    data.position,
    JSON.stringify(schoolEntries),
    JSON.stringify(workEntries),
    applicantFolder.getUrl(),
    resumeUrl,
    letterUrl,
    ''
  ]);

  var emailSheet = ss.getSheetByName('EMAIL');
  if (emailSheet) {
    var lastRow = emailSheet.getLastRow();
    var recipients = [];
    if (lastRow > 1) {
      var emailData = emailSheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var i = 0; i < emailData.length; i++) {
        var addr = emailData[i][0];
        if (addr && addr.toString().indexOf('@') > -1) {
          recipients.push(addr.toString());
        }
      }
    }
    if (recipients.length > 0) {
      var subject = 'New Application: ' + data.position + ' - ' + data.lastName + ', ' + data.firstName;
      var body = '<h2>New Job Application Received</h2>' +
        '<p><strong>Position:</strong> ' + data.position + '</p>' +
        '<p><strong>Name:</strong> ' + data.lastName + ', ' + data.firstName + ' ' + data.middleName + '</p>' +
        '<p><strong>Email:</strong> ' + data.email + '</p>' +
        '<p><strong>Contact Number:</strong> ' + data.contactNumber + '</p>' +
        '<p><strong>Address:</strong> ' + data.address + '</p>' +
        '<p><strong>Documents:</strong> <a href="' + applicantFolder.getUrl() + '">' + applicantFolder.getUrl() + '</a></p>';
      MailApp.sendEmail({
        to: recipients.join(','),
        subject: subject,
        htmlBody: body
      });
    }
  }

  return 'success';
}

function getApplyHtml_(appUrl) {
  var html = '<!DOCTYPE html><html><head>';
  html += '<base target="_top">';
  html += '<meta name="viewport" content="width=device-width, initial-scale=1">';
  html += '<style>';
  html += '*{box-sizing:border-box;margin:0;padding:0;font-family:\'Segoe UI\', Arial, sans-serif;}';
  html += 'body{min-height:100vh;background:#f7f8fa;color:#1f2937;padding:20px;}';
  html += '.container{max-width:520px;margin:auto;}';
  html += '.back{display:inline-block;margin-bottom:16px;color:#0e7490;text-decoration:none;font-size:13px;font-weight:700;}';
  html += '.header{background:#ffffff;color:#111827;padding:30px 24px;border-radius:20px;text-align:center;box-shadow:0 1px 3px rgba(16,24,40,0.06);margin-bottom:24px;border-bottom:3px solid #0e7490;}';
  html += '.header h1{font-size:24px;font-weight:800;margin-bottom:6px;}';
  html += '.header p{font-size:14px;color:#6b7280;}';
  html += '.card{background:#ffffff;border:1px solid #e5e7eb;border-radius:18px;padding:24px;box-shadow:0 1px 3px rgba(16,24,40,0.06);}';
  html += 'label{display:block;font-size:12px;font-weight:700;color:#0e7490;text-transform:uppercase;letter-spacing:1px;margin-bottom:6px;margin-top:16px;}';
  html += 'label:first-child{margin-top:0;}';
  html += 'select, input[type=text], input[type=email], input[type=tel], input[type=date], textarea{width:100%;padding:12px 14px;border-radius:12px;border:1px solid #d1d5db;background:#ffffff;color:#111827;font-size:15px;font-family:inherit;}';
  html += 'select option{color:#000;}';
  html += 'textarea{resize:vertical;min-height:70px;font-family:inherit;}';
  html += 'input[type=file]{width:100%;padding:10px;border-radius:12px;border:1px dashed #d1d5db;background:#fafbfc;color:#4b5563;font-size:13px;}';
  html += 'button{width:100%;margin-top:24px;padding:14px;border:none;border-radius:14px;background:#0e7490;color:white;font-size:16px;font-weight:700;cursor:pointer;box-shadow:0 4px 12px rgba(14,116,144,0.25);}';
  html += 'button:disabled{opacity:0.6;cursor:not-allowed;}';
  html += '#status{margin-top:16px;text-align:center;font-size:14px;}';
  html += '#status.success{color:#15803d;}';
  html += '#status.error{color:#dc2626;}';
  html += '.section-title{font-size:14px;font-weight:800;color:#111827;margin-top:24px;margin-bottom:4px;}';
  html += '.entry-block{border:1px solid #e5e7eb;border-radius:12px;padding:14px;margin-top:12px;position:relative;background:#fafbfc;}';
  html += '.entry-remove{position:absolute;top:10px;right:10px;cursor:pointer;color:#dc2626;font-weight:700;font-size:13px;background:none;border:none;width:auto;margin:0;padding:2px 6px;box-shadow:none;}';
  html += '.add-entry-btn{width:100%;margin-top:12px;padding:10px;border:1px dashed #0e7490;border-radius:12px;background:#e6f6f6;color:#0e7490;font-weight:700;font-size:13px;cursor:pointer;box-shadow:none;}';
  html += '</style></head><body>';
  html += '<div class="container">';
  html += '<a class="back" href="' + appUrl + '">&larr; Back to PCH Team App</a>';
  html += '<div class="header"><h1>PCH Online Application Form</h1><p>Puerto Community Hospital Careers</p></div>';
  html += '<div class="card"><form id="appForm">';
  html += '<label>Position Applied For</label>';
  html += '<select id="position" required>';
  html += '<option value="" disabled selected>Select Position</option>';
  html += '<option value="Midwife">Midwife</option>';
  html += '<option value="Nurse">Nurse</option>';
  html += '<option value="Radtech">Radtech</option>';
  html += '<option value="Medtech">Medtech</option>';
  html += '</select>';
  html += '<label>Last Name</label><input type="text" id="lastName" required>';
  html += '<label>First Name</label><input type="text" id="firstName" required>';
  html += '<label>Middle Name</label><input type="text" id="middleName">';
  html += '<label>Email Address</label><input type="email" id="email" required>';
  html += '<label>Contact Number</label><input type="tel" id="contactNumber" required>';
  html += '<label>Address</label><textarea id="address" required></textarea>';

  html += '<div class="section-title">Education</div>';
  html += '<div id="schoolList"></div>';
  html += '<button type="button" class="add-entry-btn" onclick="addSchoolEntry()">+ Add School</button>';

  html += '<div class="section-title">Work Experience</div>';
  html += '<div id="workList"></div>';
  html += '<button type="button" class="add-entry-btn" onclick="addWorkEntry()">+ Add Work Experience</button>';

  html += '<label>Upload Resume</label><input type="file" id="resume" accept=".pdf,.doc,.docx" required>';
  html += '<label>Upload Application Letter</label><input type="file" id="letter" accept=".pdf,.doc,.docx" required>';
  html += '<button type="submit" id="submitBtn">Submit Application</button>';
  html += '<div id="status"></div>';
  html += '</form></div></div>';

  html += '<script>';
  html += 'var schoolCount = 0;';
  html += 'var workCount = 0;';

  html += 'function addSchoolEntry(){';
  html += 'var id = schoolCount++;';
  html += 'var div = document.createElement("div");';
  html += 'div.className = "entry-block";';
  html += 'div.id = "school-" + id;';
  html += 'div.innerHTML = \'<button type="button" class="entry-remove" onclick="removeEntry(\\\'school-\' + id + \'\\\')">&times; Remove</button>\' +';
  html += '\'<label>School Name</label><input type="text" class="school-name">\' +';
  html += '\'<label>Graduation Date</label><input type="date" class="school-grad">\';';
  html += 'document.getElementById("schoolList").appendChild(div);';
  html += '}';

  html += 'function addWorkEntry(){';
  html += 'var id = workCount++;';
  html += 'var div = document.createElement("div");';
  html += 'div.className = "entry-block";';
  html += 'div.id = "work-" + id;';
  html += 'div.innerHTML = \'<button type="button" class="entry-remove" onclick="removeEntry(\\\'work-\' + id + \'\\\')">&times; Remove</button>\' +';
  html += '\'<label>Company</label><input type="text" class="work-company">\' +';
  html += '\'<label>Position</label><input type="text" class="work-position">\' +';
  html += '\'<label>Service Start</label><input type="date" class="work-start">\' +';
  html += '\'<label>Service End</label><input type="date" class="work-end">\' +';
  html += '\'<label>Years of Service</label><input type="text" class="work-years" placeholder="e.g. 2 years 4 months">\';';
  html += 'document.getElementById("workList").appendChild(div);';
  html += '}';

  html += 'function removeEntry(id){';
  html += 'var el = document.getElementById(id);';
  html += 'if(el) el.remove();';
  html += '}';

  html += 'addSchoolEntry();';
  html += 'addWorkEntry();';

  html += 'function readFileAsBase64(file){';
  html += 'return new Promise(function(resolve, reject){';
  html += 'if(!file){ resolve(null); return; }';
  html += 'var reader = new FileReader();';
  html += 'reader.onload = function(){ resolve({ base64: reader.result.split(",")[1], fileName: file.name, mimeType: file.type }); };';
  html += 'reader.onerror = reject;';
  html += 'reader.readAsDataURL(file);';
  html += '});';
  html += '}';

  html += 'document.getElementById("appForm").addEventListener("submit", function(e) {';
  html += 'e.preventDefault();';
  html += 'var btn = document.getElementById("submitBtn");';
  html += 'var status = document.getElementById("status");';
  html += 'var resumeFile = document.getElementById("resume").files[0];';
  html += 'var letterFile = document.getElementById("letter").files[0];';
  html += 'if (!resumeFile) { status.textContent = "Please attach your resume."; status.className = "error"; return; }';
  html += 'if (!letterFile) { status.textContent = "Please attach your application letter."; status.className = "error"; return; }';
  html += 'btn.disabled = true; btn.textContent = "Submitting..."; status.textContent = ""; status.className = "";';

  html += 'Promise.all([readFileAsBase64(resumeFile), readFileAsBase64(letterFile)]).then(function(results){';
  html += 'var resumeData = results[0];';
  html += 'var letterData = results[1];';

  html += 'var schoolEntries = [];';
  html += 'document.querySelectorAll("#schoolList .entry-block").forEach(function(block){';
  html += 'var school = block.querySelector(".school-name").value;';
  html += 'var grad = block.querySelector(".school-grad").value;';
  html += 'if(school || grad) schoolEntries.push({ school: school, graduationDate: grad });';
  html += '});';

  html += 'var workEntries = [];';
  html += 'document.querySelectorAll("#workList .entry-block").forEach(function(block){';
  html += 'var company = block.querySelector(".work-company").value;';
  html += 'var position = block.querySelector(".work-position").value;';
  html += 'var start = block.querySelector(".work-start").value;';
  html += 'var end = block.querySelector(".work-end").value;';
  html += 'var years = block.querySelector(".work-years").value;';
  html += 'if(company || position || start || end || years) workEntries.push({ company: company, position: position, serviceStart: start, serviceEnd: end, yearsService: years });';
  html += '});';

  html += 'var data = {';
  html += 'position: document.getElementById("position").value,';
  html += 'lastName: document.getElementById("lastName").value,';
  html += 'firstName: document.getElementById("firstName").value,';
  html += 'middleName: document.getElementById("middleName").value,';
  html += 'email: document.getElementById("email").value,';
  html += 'contactNumber: document.getElementById("contactNumber").value,';
  html += 'address: document.getElementById("address").value,';
  html += 'schoolEntries: schoolEntries,';
  html += 'workEntries: workEntries,';
  html += 'resumeBase64: resumeData.base64,';
  html += 'resumeFileName: resumeData.fileName,';
  html += 'resumeMimeType: resumeData.mimeType,';
  html += 'letterBase64: letterData.base64,';
  html += 'letterFileName: letterData.fileName,';
  html += 'letterMimeType: letterData.mimeType';
  html += '};';

  html += 'pchRun().withSuccessHandler(function() {';
  html += 'status.textContent = "Application submitted successfully!"; status.className = "success";';
  html += 'btn.textContent = "Submitted";';
  html += 'document.getElementById("appForm").reset();';
  html += 'document.getElementById("schoolList").innerHTML = ""; document.getElementById("workList").innerHTML = "";';
  html += 'addSchoolEntry(); addWorkEntry();';
  html += '}).withFailureHandler(function(err) {';
  html += 'status.textContent = "Error: " + err.message; status.className = "error";';
  html += 'btn.disabled = false; btn.textContent = "Submit Application";';
  html += '}).submitApplication(data);';
  html += '});';
  html += '});';
  html += '</script>';
  html += '</body></html>';
  return html;
}

function getSupplyRequestFormHtml_(appUrl) {
  var html = '<!DOCTYPE html><html><head>';
  html += '<base target="_top">';
  html += '<meta name="viewport" content="width=device-width, initial-scale=1">';
  html += '<style>';
  html += '*{box-sizing:border-box;margin:0;padding:0;font-family:\'Segoe UI\', Arial, sans-serif;}';
  html += 'body{min-height:100vh;background:#f7f8fa;color:#1f2937;padding:20px;}';
  html += '.container{max-width:520px;margin:auto;}';
  html += '.back{display:inline-block;margin-bottom:16px;color:#0e7490;text-decoration:none;font-size:13px;font-weight:700;}';
  html += '.header{background:#ffffff;color:#111827;padding:30px 24px;border-radius:20px;text-align:center;box-shadow:0 1px 3px rgba(16,24,40,0.06);margin-bottom:24px;border-bottom:3px solid #0e7490;}';
  html += '.header h1{font-size:24px;font-weight:800;margin-bottom:6px;}';
  html += '.header p{font-size:14px;color:#6b7280;}';
  html += '.card{background:#ffffff;border:1px solid #e5e7eb;border-radius:18px;padding:24px;box-shadow:0 1px 3px rgba(16,24,40,0.06);}';
  html += 'label{display:block;font-size:12px;font-weight:700;color:#0e7490;text-transform:uppercase;letter-spacing:1px;margin-bottom:6px;margin-top:16px;}';
  html += 'label:first-child{margin-top:0;}';
  html += 'select, input[type=text], input[type=email], input[type=tel], textarea{width:100%;padding:12px 14px;border-radius:12px;border:1px solid #d1d5db;background:#ffffff;color:#111827;font-size:15px;font-family:inherit;}';
  html += 'textarea{resize:vertical;min-height:70px;font-family:inherit;}';
  html += 'input[type=file]{width:100%;padding:10px;border-radius:12px;border:1px dashed #d1d5db;background:#fafbfc;color:#4b5563;font-size:13px;}';
  html += 'button{width:100%;margin-top:24px;padding:14px;border:none;border-radius:14px;background:#0e7490;color:white;font-size:16px;font-weight:700;cursor:pointer;box-shadow:0 4px 12px rgba(14,116,144,0.25);}';
  html += 'button:disabled{opacity:0.6;cursor:not-allowed;}';
  html += '#status{margin-top:16px;text-align:center;font-size:14px;}';
  html += '#status.success{color:#15803d;}';
  html += '#status.error{color:#dc2626;}';
  html += '</style></head><body>';
  html += '<div class="container">';
  html += '<a class="back" href="' + appUrl + '">&larr; Back to PCH Team App</a>';
  html += '<div class="header"><h1>PCH Supply Request Form</h1><p>Puerto Community Hospital</p></div>';
  html += '<div class="card"><form id="reqForm">';
  html += '<label>Employee Name</label><input type="text" id="employeeName" required>';
  html += '<label>Phone Number</label><input type="tel" id="phoneNumber" required>';
  html += '<label>Employee Email</label><input type="email" id="employeeEmail" required>';
  html += '<label>Department</label><input type="text" id="department" placeholder="e.g. Nursing, Radiology" required>';
  html += '<label>Supply Requested</label><textarea id="supplyRequested" required placeholder="Describe the supplies you need"></textarea>';
  html += '<label>Photos (optional)</label><input type="file" id="photos" accept="image/*" multiple>';
  html += '<button type="submit" id="submitBtn">Submit Request</button>';
  html += '<div id="status"></div>';
  html += '</form></div></div>';

  html += '<script>';
  html += 'function readFileAsBase64(file){';
  html += 'return new Promise(function(resolve, reject){';
  html += 'var reader = new FileReader();';
  html += 'reader.onload = function(){ resolve({ base64: reader.result.split(",")[1], fileName: file.name, mimeType: file.type }); };';
  html += 'reader.onerror = reject;';
  html += 'reader.readAsDataURL(file);';
  html += '});';
  html += '}';

  html += 'document.getElementById("reqForm").addEventListener("submit", function(e) {';
  html += 'e.preventDefault();';
  html += 'var btn = document.getElementById("submitBtn");';
  html += 'var status = document.getElementById("status");';
  html += 'btn.disabled = true; btn.textContent = "Submitting..."; status.textContent = ""; status.className = "";';

  html += 'var files = Array.prototype.slice.call(document.getElementById("photos").files);';
  html += 'Promise.all(files.map(readFileAsBase64)).then(function(photos){';
  html += 'var data = {';
  html += 'employeeName: document.getElementById("employeeName").value,';
  html += 'phoneNumber: document.getElementById("phoneNumber").value,';
  html += 'employeeEmail: document.getElementById("employeeEmail").value,';
  html += 'department: document.getElementById("department").value,';
  html += 'supplyRequested: document.getElementById("supplyRequested").value,';
  html += 'photos: photos';
  html += '};';

  html += 'pchRun().withSuccessHandler(function() {';
  html += 'status.textContent = "Request submitted successfully!"; status.className = "success";';
  html += 'btn.textContent = "Submitted";';
  html += 'document.getElementById("reqForm").reset();';
  html += 'pchRun().sendSupplyRequestNotification(data);';
  html += '}).withFailureHandler(function(err) {';
  html += 'status.textContent = "Error: " + err.message; status.className = "error";';
  html += 'btn.disabled = false; btn.textContent = "Submit Request";';
  html += '}).submitSupplyRequest(data);';
  html += '}).catch(function(err){';
  html += 'status.textContent = "Error reading photos: " + (err && err.message ? err.message : err); status.className = "error";';
  html += 'btn.disabled = false; btn.textContent = "Submit Request";';
  html += '});';
  html += '});';
  html += '</script>';
  html += '</body></html>';
  return html;
}

function getYakapFormHtml_(appUrl) {
  var html = '<!DOCTYPE html><html><head>';
  html += '<base target="_top">';
  html += '<meta name="viewport" content="width=device-width, initial-scale=1">';
  html += '<style>';
  html += '*{box-sizing:border-box;margin:0;padding:0;font-family:\'Segoe UI\', Arial, sans-serif;}';
  html += 'body{min-height:100vh;background:#f7f8fa;color:#1f2937;padding:20px;}';
  html += '.container{max-width:520px;margin:auto;}';
  html += '.back{display:inline-block;margin-bottom:16px;color:#0e7490;text-decoration:none;font-size:13px;font-weight:700;}';
  html += '.header{background:#ffffff;color:#111827;padding:30px 24px;border-radius:20px;text-align:center;box-shadow:0 1px 3px rgba(16,24,40,0.06);margin-bottom:24px;border-bottom:3px solid #0e7490;}';
  html += '.header h1{font-size:24px;font-weight:800;margin-bottom:6px;}';
  html += '.header p{font-size:14px;color:#6b7280;}';
  html += '.card{background:#ffffff;border:1px solid #e5e7eb;border-radius:18px;padding:24px;box-shadow:0 1px 3px rgba(16,24,40,0.06);}';
  html += 'label{display:block;font-size:12px;font-weight:700;color:#0e7490;text-transform:uppercase;letter-spacing:1px;margin-bottom:6px;margin-top:16px;}';
  html += 'label:first-child{margin-top:0;}';
  html += 'input[type=text], input[type=date]{width:100%;padding:12px 14px;border-radius:12px;border:1px solid #d1d5db;background:#ffffff;color:#111827;font-size:15px;font-family:inherit;}';
  html += 'button{width:100%;margin-top:24px;padding:14px;border:none;border-radius:14px;background:#0e7490;color:white;font-size:16px;font-weight:700;cursor:pointer;box-shadow:0 4px 12px rgba(14,116,144,0.25);}';
  html += 'button:disabled{opacity:0.6;cursor:not-allowed;}';
  html += '#status{margin-top:16px;text-align:center;font-size:14px;}';
  html += '#status.success{color:#15803d;}';
  html += '#status.error{color:#dc2626;}';
  html += '</style></head><body>';
  html += '<div class="container">';
  html += '<a class="back" href="' + appUrl + '">&larr; Back to PCH Team App</a>';
  html += '<div class="header"><h1>PCH YAKAP</h1><p>Puerto Community Hospital</p></div>';
  html += '<div class="card"><form id="yakapForm">';
  html += '<label>Last Name</label><input type="text" id="lastName" required>';
  html += '<label>First Name</label><input type="text" id="firstName" required>';
  html += '<label>Birthday</label><input type="date" id="birthday" required>';
  html += '<label>Coverage</label><input type="text" id="coverage" required>';
  html += '<button type="submit" id="submitBtn">Submit</button>';
  html += '<div id="status"></div>';
  html += '</form></div></div>';
  html += '<script>';
  html += 'document.getElementById("yakapForm").addEventListener("submit", function(e){';
  html += 'e.preventDefault();';
  html += 'var btn = document.getElementById("submitBtn");';
  html += 'var status = document.getElementById("status");';
  html += 'btn.disabled = true; btn.textContent = "Submitting..."; status.textContent = ""; status.className = "";';
  html += 'var data = { lastName: document.getElementById("lastName").value.trim(), firstName: document.getElementById("firstName").value.trim(), birthday: document.getElementById("birthday").value, coverage: document.getElementById("coverage").value.trim() };';
  html += 'pchRun().withSuccessHandler(function(){';
  html += 'status.textContent = "Submitted successfully!"; status.className = "success";';
  html += 'document.getElementById("yakapForm").reset();';
  html += 'setTimeout(function(){ btn.disabled = false; btn.textContent = "Submit"; }, 2000);';
  html += '}).withFailureHandler(function(err){';
  html += 'status.textContent = "Error: " + err.message; status.className = "error";';
  html += 'btn.disabled = false; btn.textContent = "Submit";';
  html += '}).submitYakap(data);';
  html += '});';
  html += '</script>';
  html += '</body></html>';
  return html;
}

function getRegisterFormHtml_(appUrl) {
  var html = '<!DOCTYPE html><html><head>';
  html += '<base target="_top">';
  html += '<meta name="viewport" content="width=device-width, initial-scale=1">';
  html += '<style>';
  html += '*{box-sizing:border-box;margin:0;padding:0;font-family:\'Segoe UI\', Arial, sans-serif;}';
  html += 'body{min-height:100vh;background:#f7f8fa;color:#1f2937;padding:20px;}';
  html += '.container{max-width:520px;margin:auto;}';
  html += '.back{display:inline-block;margin-bottom:16px;color:#0e7490;text-decoration:none;font-size:13px;font-weight:700;}';
  html += '.header{background:#ffffff;color:#111827;padding:30px 24px;border-radius:20px;text-align:center;box-shadow:0 1px 3px rgba(16,24,40,0.06);margin-bottom:24px;border-bottom:3px solid #0e7490;}';
  html += '.header h1{font-size:24px;font-weight:800;margin-bottom:6px;}';
  html += '.header p{font-size:14px;color:#6b7280;}';
  html += '.card{background:#ffffff;border:1px solid #e5e7eb;border-radius:18px;padding:24px;box-shadow:0 1px 3px rgba(16,24,40,0.06);margin-bottom:16px;}';
  html += 'label{display:block;font-size:12px;font-weight:700;color:#0e7490;text-transform:uppercase;letter-spacing:1px;margin-bottom:6px;margin-top:16px;}';
  html += 'label:first-child{margin-top:0;}';
  html += 'input[type=text], input[type=email], input[type=tel], textarea{width:100%;padding:12px 14px;border-radius:12px;border:1px solid #d1d5db;background:#ffffff;color:#111827;font-size:15px;font-family:inherit;}';
  html += 'textarea{resize:vertical;min-height:70px;font-family:inherit;}';
  html += 'button{width:100%;margin-top:24px;padding:14px;border:none;border-radius:14px;background:#0e7490;color:white;font-size:16px;font-weight:700;cursor:pointer;box-shadow:0 4px 12px rgba(14,116,144,0.25);}';
  html += 'button:disabled{opacity:0.6;cursor:not-allowed;}';
  html += '#loginStatus, #updateStatus{margin-top:16px;text-align:center;font-size:14px;}';
  html += '#loginStatus.success, #updateStatus.success{color:#15803d;}';
  html += '#loginStatus.error, #updateStatus.error{color:#dc2626;}';
  html += '</style></head><body>';
  html += '<div class="container">';
  html += '<a class="back" href="' + appUrl + '">&larr; Back to PCH Team App</a>';
  html += '<div class="header"><h1>PCH Register</h1><p>Puerto Community Hospital</p></div>';

  html += '<div class="card" id="loginCard">';
  html += '<label>Name</label>';
  html += '<input type="text" id="regName" list="regNamesDatalist" placeholder="Search your name...">';
  html += '<datalist id="regNamesDatalist"></datalist>';
  html += '<button type="button" id="loginBtn">Continue</button>';
  html += '<div id="loginStatus"></div>';
  html += '</div>';

  html += '<div class="card" id="infoCard" style="display:none;">';
  html += '<label>Email</label><input type="email" id="regEmail" placeholder="you@example.com">';
  html += '<label>Phone Number</label><input type="tel" id="regPhone" placeholder="Contact number">';
  html += '<label>Address</label><textarea id="regAddress" placeholder="Your address"></textarea>';
  html += '<button type="button" id="updateBtn">Update</button>';
  html += '<div id="updateStatus"></div>';
  html += '</div>';

  html += '</div>';

  html += '<script>';
  html += 'var regRow = null;';

  html += 'pchRun().withSuccessHandler(function(names){';
  html += 'var datalist = document.getElementById("regNamesDatalist");';
  html += 'var html = "";';
  html += '(names || []).forEach(function(n){ html += "<option value=\\"" + n.replace(/"/g, "&quot;") + "\\">"; });';
  html += 'datalist.innerHTML = html;';
  html += '}).getRegisterNames();';

  html += 'document.getElementById("loginBtn").addEventListener("click", function(){';
  html += 'var name = document.getElementById("regName").value.trim();';
  html += 'var status = document.getElementById("loginStatus");';
  html += 'var btn = document.getElementById("loginBtn");';
  html += 'if(!name){ status.textContent = "Please select your name."; status.className = "error"; return; }';
  html += 'btn.disabled = true; btn.textContent = "Checking..."; status.textContent = ""; status.className = "";';
  html += 'pchRun().withSuccessHandler(function(result){';
  html += 'btn.disabled = false; btn.textContent = "Continue";';
  html += 'if(result && result.ok){';
  html += 'regRow = result.row;';
  html += 'document.getElementById("loginCard").style.display = "none";';
  html += 'document.getElementById("infoCard").style.display = "block";';
  html += 'document.getElementById("regEmail").value = result.email || "";';
  html += 'document.getElementById("regPhone").value = result.phone || "";';
  html += 'document.getElementById("regAddress").value = result.address || "";';
  html += '} else {';
  html += 'status.textContent = "Name not found."; status.className = "error";';
  html += '}';
  html += '}).withFailureHandler(function(err){';
  html += 'btn.disabled = false; btn.textContent = "Continue";';
  html += 'status.textContent = "Error: " + err.message; status.className = "error";';
  html += '}).getRegisterInfoByName(name);';
  html += '});';

  html += 'document.getElementById("updateBtn").addEventListener("click", function(){';
  html += 'var email = document.getElementById("regEmail").value.trim();';
  html += 'var phone = document.getElementById("regPhone").value.trim();';
  html += 'var address = document.getElementById("regAddress").value.trim();';
  html += 'var status = document.getElementById("updateStatus");';
  html += 'var btn = document.getElementById("updateBtn");';
  html += 'if(!regRow){ status.textContent = "Please select your name first."; status.className = "error"; return; }';
  html += 'btn.disabled = true; btn.textContent = "Updating..."; status.textContent = ""; status.className = "";';
  html += 'pchRun().withSuccessHandler(function(){';
  html += 'status.textContent = "Information updated successfully!"; status.className = "success";';
  html += 'btn.textContent = "Updated";';
  html += 'setTimeout(function(){ btn.disabled = false; btn.textContent = "Update"; }, 2000);';
  html += '}).withFailureHandler(function(err){';
  html += 'status.textContent = "Error: " + err.message; status.className = "error";';
  html += 'btn.disabled = false; btn.textContent = "Update";';
  html += '}).updateRegisterInfo(regRow, email, phone, address);';
  html += '});';
  html += '</script>';
  html += '</body></html>';
  return html;
}

function getApplicants_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, 14).getValues();
  var out = [];
  values.forEach(function(r, i) {
    if (!r[1] && !r[2]) return;
    var ts = r[0];
    out.push({
      row: i + 2,
      timestamp: ts instanceof Date ? Utilities.formatDate(ts, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : (ts ? ts.toString() : ''),
      lastName: r[1] ? r[1].toString() : '',
      firstName: r[2] ? r[2].toString() : '',
      middleName: r[3] ? r[3].toString() : '',
      email: r[4] ? r[4].toString() : '',
      contactNumber: r[5] ? r[5].toString() : '',
      address: r[6] ? r[6].toString() : '',
      position: r[7] ? r[7].toString() : '',
      status: r[13] ? r[13].toString().trim() : 'Pending',
      resumeUrl: r[10] ? r[10].toString() : ''
    });
  });
  out.reverse();

  var seen = {};
  var deduped = [];
  out.forEach(function(a) {
    var key = a.lastName.trim().toLowerCase() + '|' + a.firstName.trim().toLowerCase();
    if (seen[key]) return;
    seen[key] = true;
    deduped.push(a);
  });

  return deduped;
}

function setApplicantStatus_(row, status) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SHEET_NAME);
  sheet.getRange(row, 14).setValue(status);
  return 'success';
}

var SUPPLY_PHOTO_FOLDER_ID_ = '1jZmw8qBTrjU5mSJN3Xb8k8QGog7OIRsV';

function submitSupplyRequest_(data) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Supply Request 2');
  var lastRow = sheet.getLastRow();
  var targetRow = lastRow < 23 ? 24 : lastRow + 1;

  sheet.getRange(targetRow, 1, 1, 9).setValues([[
    new Date(),
    0,
    data.employeeName,
    data.phoneNumber,
    data.employeeEmail,
    data.department,
    data.supplyRequested,
    '',
    ''
  ]]);

  var photos = data.photos || [];
  if (photos.length > 0) {
    var folder = DriveApp.getFolderById(SUPPLY_PHOTO_FOLDER_ID_);
    var photoUrls = [];
    photos.forEach(function(p) {
      if (!p || !p.base64 || !p.fileName) return;
      var decoded = Utilities.base64Decode(p.base64);
      var blob = Utilities.newBlob(decoded, p.mimeType, p.fileName);
      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      photoUrls.push(file.getUrl());
    });
    if (photoUrls.length > 0) {
      ensureSupplyPhotoHeader_(sheet);
      sheet.getRange(targetRow, SUPPLY_PHOTO_COL_).setValue(photoUrls.join(', '));
    }
  }

  return 'success';
}

var SUPPLY_STATUS_COL_ = 23;
var SUPPLY_REMARKS_COL_ = 24;
var SUPPLY_PHOTO_COL_ = 25;

function ensureSupplyPhotoHeader_(sheet) {
  if (sheet.getRange(1, SUPPLY_PHOTO_COL_).getValue() !== 'Photos') {
    sheet.getRange(1, SUPPLY_PHOTO_COL_).setValue('Photos');
  }
}

function getSupplyRequests_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Supply Request 2');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var numRows = lastRow - 1;
  var values = sheet.getRange(2, 1, numRows, SUPPLY_PHOTO_COL_).getValues();
  var out = [];
  values.forEach(function(r, i) {
    if (!r[2]) return;
    var dateVal = r[0];
    var dateStr = dateVal instanceof Date ? Utilities.formatDate(dateVal, Session.getScriptTimeZone(), 'yyyy-MM-dd') : (dateVal ? dateVal.toString() : '');
    var photosRaw = r[SUPPLY_PHOTO_COL_ - 1] ? r[SUPPLY_PHOTO_COL_ - 1].toString() : '';
    out.push({
      row: i + 2,
      dateRequest: dateStr,
      name: r[2] ? r[2].toString() : '',
      phone: r[3] ? r[3].toString() : '',
      email: r[4] ? r[4].toString() : '',
      department: r[5] ? r[5].toString() : '',
      request: r[6] ? r[6].toString() : '',
      category: r[7] ? r[7].toString() : '',
      status: r[SUPPLY_STATUS_COL_ - 1] ? r[SUPPLY_STATUS_COL_ - 1].toString() : 'Pending',
      remarks: r[SUPPLY_REMARKS_COL_ - 1] ? r[SUPPLY_REMARKS_COL_ - 1].toString() : '',
      photos: photosRaw ? photosRaw.split(',').map(function(s) { return s.trim(); }).filter(function(s) { return s; }) : []
    });
  });
  return out;
}

function setSupplyRequestStatus_(row, status) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Supply Request 2');
  if (!sheet) throw new Error('Supply Request 2 sheet not found');
  if (sheet.getRange(1, SUPPLY_STATUS_COL_).getValue() !== 'Status') {
    sheet.getRange(1, SUPPLY_STATUS_COL_).setValue('Status');
  }
  sheet.getRange(row, SUPPLY_STATUS_COL_).setValue(status);
  return 'success';
}

function setSupplyRequestRemarks_(row, remarks) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Supply Request 2');
  if (!sheet) throw new Error('Supply Request 2 sheet not found');
  if (sheet.getRange(1, SUPPLY_REMARKS_COL_).getValue() !== 'Remarks') {
    sheet.getRange(1, SUPPLY_REMARKS_COL_).setValue('Remarks');
  }
  sheet.getRange(row, SUPPLY_REMARKS_COL_).setValue(remarks);
  return 'success';
}

function ensureSupplyChatSheet_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Supply Request Chat');
  if (!sheet) {
    sheet = ss.insertSheet('Supply Request Chat');
    sheet.getRange(1, 1, 1, 4).setValues([['RequestRow', 'Timestamp', 'Sender', 'Message']]);
  }
  return sheet;
}

function getSupplyRequestChat_(requestRow) {
  var sheet = ensureSupplyChatSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  var out = [];
  values.forEach(function(r) {
    if (Number(r[0]) !== Number(requestRow)) return;
    var ts = r[1];
    out.push({
      timestamp: ts instanceof Date ? Utilities.formatDate(ts, Session.getScriptTimeZone(), 'MM/dd h:mm a') : (ts ? ts.toString() : ''),
      sender: r[2] ? r[2].toString() : '',
      message: r[3] ? r[3].toString() : ''
    });
  });
  return out;
}

function replySupplyRequest_(requestRow, email, message) {
  var text = (message || '').toString().trim();
  if (!text) return 'error: message is required';
  var sheet = ensureSupplyChatSheet_();
  sheet.appendRow([requestRow, new Date(), 'Admin', text]);
  var recipient = (email || '').toString().trim();
  if (recipient) {
    MailApp.sendEmail({
      to: recipient,
      subject: 'Reply to your Supply Request',
      body: text
    });
  }
  return 'success';
}

function sendSupplyRequestNotification_(data) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var emailSheet = ss.getSheetByName('EMAIL');
  if (emailSheet) {
    var emailLastRow = emailSheet.getLastRow();
    var recipients = [];
    if (emailLastRow > 1) {
      var emailData = emailSheet.getRange(2, 3, emailLastRow - 1, 1).getValues();
      for (var i = 0; i < emailData.length; i++) {
        var addr = emailData[i][0];
        if (addr && addr.toString().indexOf('@') > -1) { recipients.push(addr.toString()); }
      }
    }
    if (recipients.length > 0) {
      var subject = 'New Supply Request: ' + data.employeeName + ' - ' + data.department;
      var body = '<h2>New Supply Request</h2>' +
        '<p><strong>Employee Name:</strong> ' + data.employeeName + '</p>' +
        '<p><strong>Phone Number:</strong> ' + data.phoneNumber + '</p>' +
        '<p><strong>Employee Email:</strong> ' + data.employeeEmail + '</p>' +
        '<p><strong>Department:</strong> ' + data.department + '</p>' +
        '<p><strong>Supply Requested:</strong> ' + data.supplyRequested + '</p>';
      MailApp.sendEmail({ to: recipients.join(','), subject: subject, htmlBody: body });
    }
  }
}

function ensureEndorsementEquipmentHeaders_(sheet) {
  var labels = ['Adult BP Apparatus', 'Adult Pulse Oximeter', 'Pedia BP Apparatus', 'Pedia Pulse Oximeter'];
  for (var i = 0; i < labels.length; i++) {
    var col = 13 + i;
    if (!sheet.getRange(1, col).getValue()) {
      sheet.getRange(1, col).setValue(labels[i]);
    }
  }
}

function submitEndorsement_(data) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Endorsement');
  if (!sheet) {
    sheet = ss.insertSheet('Endorsement');
    sheet.appendRow(['Timestamp', 'Date', 'Shift', 'Names', 'Department', 'BP Apparatus', 'Thermometers', 'Pulse Oximeter', 'Stethoscope', 'Suction Machine', 'Nebulizer', 'Others', 'Adult BP Apparatus', 'Adult Pulse Oximeter', 'Pedia BP Apparatus', 'Pedia Pulse Oximeter']);
  } else {
    ensureEndorsementEquipmentHeaders_(sheet);
  }

  sheet.appendRow([
    new Date(),
    data.date,
    data.shift,
    data.names,
    data.department,
    '',
    data.thermometers,
    '',
    data.stethoscope,
    data.suctionMachine,
    data.nebulizer,
    data.others,
    data.adultBpApparatus,
    data.adultPulseOximeter,
    data.pediaBpApparatus,
    data.pediaPulseOximeter
  ]);

  return 'success';
}

function getEndorsementReports_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Endorsement');
  if (!sheet) return [];

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var numRows = Math.min(lastRow - 1, 20);
  var startRow = lastRow - numRows + 1;
  var values = sheet.getRange(startRow, 1, numRows, 12).getValues();

  var reports = [];
  for (var i = values.length - 1; i >= 0; i--) {
    var row = values[i];
    reports.push({
      date: row[1],
      shift: row[2],
      names: row[3],
      department: row[4],
      bpApparatus: row[5],
      thermometers: row[6],
      pulseOximeter: row[7],
      stethoscope: row[8],
      suctionMachine: row[9],
      nebulizer: row[10],
      others: row[11]
    });
  }
  return reports;
}

function formatDateKey_(value) {
  if (!value) return '';
  if (Object.prototype.toString.call(value) === '[object Date]') {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return value.toString().trim();
}

function getDailyEndorsementSummary_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Endorsement');
  if (!sheet) return [];

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var values = sheet.getRange(2, 1, lastRow - 1, 16).getValues();

  var requiredShifts = ['7am-3pm', '3pm-11pm', '11pm-7am'];
  var equipmentFields = [
    { col: 12, label: 'Adult BP Apparatus' },
    { col: 13, label: 'Adult Pulse Oximeter' },
    { col: 14, label: 'Pedia BP Apparatus' },
    { col: 15, label: 'Pedia Pulse Oximeter' },
    { col: 6, label: 'Thermometers' },
    { col: 8, label: 'Stethoscope' },
    { col: 9, label: 'Suction Machine' },
    { col: 10, label: 'Nebulizer' }
  ];

  var byDate = {};
  var order = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var dateKey = formatDateKey_(row[1]);
    if (!dateKey) continue;
    var shift = row[2];
    var department = row[4] ? row[4].toString() : 'Unspecified';

    if (!byDate[dateKey]) {
      byDate[dateKey] = { order: [], depts: {} };
      order.push(dateKey);
    }
    if (!byDate[dateKey].depts[department]) {
      byDate[dateKey].depts[department] = {};
      byDate[dateKey].order.push(department);
    }
    byDate[dateKey].depts[department][shift] = row;
  }

  var days = [];
  for (var d = 0; d < order.length; d++) {
    var dateKey = order[d];
    var dayData = byDate[dateKey];

    var departments = dayData.order.map(function(department) {
      var shiftsData = dayData.depts[department];
      var shiftsSubmitted = requiredShifts.filter(function(s) { return !!shiftsData[s]; });
      var shiftsMissing = requiredShifts.filter(function(s) { return !shiftsData[s]; });
      var complete = shiftsMissing.length === 0;

      var missingDevices = [];
      if (complete) {
        requiredShifts.forEach(function(shift) {
          var row = shiftsData[shift];
          equipmentFields.forEach(function(f) {
            var val = row[f.col];
            if (val !== null && val !== undefined && val.toString().trim() === '0') {
              missingDevices.push({ shift: shift, device: f.label });
            }
          });
        });
      }

      var shiftsDetail = shiftsSubmitted.map(function(shift) {
        var row = shiftsData[shift];
        return {
          shift: shift,
          names: row[3] ? row[3].toString() : '',
          items: equipmentFields.map(function(f) {
            return { device: f.label, quantity: row[f.col] };
          }),
          others: row[11] ? row[11].toString() : ''
        };
      });

      return {
        department: department,
        complete: complete,
        shiftsSubmitted: shiftsSubmitted,
        shiftsMissing: shiftsMissing,
        shiftsDetail: shiftsDetail,
        missingDevices: missingDevices
      };
    });

    days.push({
      date: dateKey,
      departments: departments
    });
  }

  days.sort(function(a, b) { return a.date < b.date ? 1 : -1; });
  return days.slice(0, 30);
}

var FACILITY_FIELDS_ = {
  'Aircon': { remarks: 4, status: 5, date: 6 },
  'TV': { remarks: 7, status: 8, date: 9 },
  'CR': { remarks: 10, status: 11, date: 12 },
  'Room': { remarks: 13, status: 14, date: 15 }
};
var FACILITY_NAMES_ = ['Aircon', 'TV', 'CR', 'Room'];
var FACILITY_RESOLVED_DATE_COL_ = {
  'Aircon': 16,
  'TV': 17,
  'CR': 18,
  'Room': 19
};
var FACILITY_PHOTO_COL_ = {
  'Aircon': 20,
  'TV': 21,
  'CR': 22,
  'Room': 23
};
var FACILITY_PHOTO_FOLDER_ID_ = '18ax4hDOuZ6QipBKn8ZanJ1OrggGqKvFu';

function ensureRoomsHeaders_(sheet) {
  FACILITY_NAMES_.forEach(function(name) {
    var f = FACILITY_FIELDS_[name];
    sheet.getRange(1, f.remarks).setValue(name + ' Remarks');
    sheet.getRange(1, f.status).setValue(name + ' Status');
    sheet.getRange(1, f.date).setValue(name + ' Date');
    var resolvedCol = FACILITY_RESOLVED_DATE_COL_[name];
    if (!sheet.getRange(1, resolvedCol).getValue()) {
      sheet.getRange(1, resolvedCol).setValue(name + ' Resolved Date');
    }
    var photoCol = FACILITY_PHOTO_COL_[name];
    if (!sheet.getRange(1, photoCol).getValue()) {
      sheet.getRange(1, photoCol).setValue(name + ' Photo');
    }
  });
}

function replaceFacilityPhoto_(sheet, row, facility, photoBase64, photoFileName, photoMimeType) {
  var photoCol = FACILITY_PHOTO_COL_[facility];
  var cell = sheet.getRange(row, photoCol);
  var oldUrl = cell.getValue();
  if (oldUrl) {
    var m = oldUrl.toString().match(/\/d\/([a-zA-Z0-9_-]+)/);
    if (m) {
      try {
        DriveApp.getFileById(m[1]).setTrashed(true);
      } catch (e) {
        // old file may already be gone or inaccessible; ignore
      }
    }
  }

  var folder = DriveApp.getFolderById(FACILITY_PHOTO_FOLDER_ID_);
  var decoded = Utilities.base64Decode(photoBase64);
  var blob = Utilities.newBlob(decoded, photoMimeType, photoFileName);
  var file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  cell.setValue(file.getUrl());
  return file.getUrl();
}

function setFacilityPhoto_(data) {
  if (!FACILITY_PHOTO_COL_[data.facility]) throw new Error('Unknown facility: ' + data.facility);
  if (!data.photoBase64 || !data.photoFileName) throw new Error('No photo provided');

  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Rooms');
  if (!sheet) throw new Error('Rooms sheet not found');

  ensureRoomsHeaders_(sheet);

  var row = findRoomRowIndex_(sheet, data.roomType, data.bed);
  if (row === -1) throw new Error('Room not found');

  return replaceFacilityPhoto_(sheet, row, data.facility, data.photoBase64, data.photoFileName, data.photoMimeType);
}

// Room statuses; "Out of Order" is the old name for Maintenance.
var ROOM_STATUSES_ = ['Occupied', 'Available', 'For Cleaning', 'Maintenance'];

function roomStatusName_(v) {
  var s = (v === null || v === undefined ? '' : v).toString().trim();
  return s === 'Out of Order' ? 'Maintenance' : s;
}

function computeRoomsCensus_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Rooms');
  if (!sheet) return { total: 0, available: 0, occupied: 0, forCleaning: 0, maintenance: 0, flagged: [] };

  ensureRoomsHeaders_(sheet);

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { total: 0, available: 0, occupied: 0, forCleaning: 0, maintenance: 0, flagged: [] };

  var values = sheet.getRange(2, 1, lastRow - 1, 15).getValues();
  var total = 0, available = 0, occupied = 0, forCleaning = 0, maintenance = 0;
  var flagged = [];
  var seen = {};

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (!row[0] || !row[1]) continue;

    var type = row[0].toString();
    var bed = row[1].toString();
    var key = type + '|' + bed;
    if (seen[key]) continue;
    seen[key] = true;
    total++;

    var status = roomStatusName_(row[2]);

    if (status === 'Available') available++;
    else if (status === 'Occupied') occupied++;
    else if (status === 'For Cleaning') forCleaning++;
    else if (status === 'Maintenance') maintenance++;

    var alerts = [];
    FACILITY_NAMES_.forEach(function(name) {
      var f = FACILITY_FIELDS_[name];
      var remarks = row[f.remarks - 1] ? row[f.remarks - 1].toString() : '';
      var facilityStatus = row[f.status - 1] ? row[f.status - 1].toString() : '';
      var date = formatDateKey_(row[f.date - 1]);
      if (remarks && facilityStatus !== 'Resolved') {
        alerts.push({ facility: name, remarks: remarks, date: date });
      }
    });

    if (status === 'Maintenance' || alerts.length > 0) {
      flagged.push({
        type: type,
        bed: bed,
        status: status,
        alerts: alerts
      });
    }
  }

  return { total: total, available: available, occupied: occupied, forCleaning: forCleaning, maintenance: maintenance, flagged: flagged };
}

function sendRoomsCensusReport() {
  var census = computeRoomsCensus_();

  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var emailSheet = ss.getSheetByName('EMAIL');
  if (!emailSheet) return;

  var header = emailSheet.getRange(1, 5).getValue();
  if (!header) emailSheet.getRange(1, 5).setValue('ROOMS CENSUS');

  var emailLastRow = emailSheet.getLastRow();
  var recipients = [];
  if (emailLastRow > 1) {
    var emailData = emailSheet.getRange(2, 5, emailLastRow - 1, 1).getValues();
    for (var j = 0; j < emailData.length; j++) {
      var addr = emailData[j][0];
      if (addr && addr.toString().indexOf('@') > -1) { recipients.push(addr.toString()); }
    }
  }
  if (recipients.length === 0) return { sent: false, reason: 'No recipients found in EMAIL column E.', recipientCount: 0, flaggedCount: census.flagged.length };

  var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MM/dd/yyyy hh:mm a');
  var subject = 'Rooms Census Report - ' + now;

  var body = '<h2>Rooms Census Report</h2>';
  body += '<p><strong>Generated:</strong> ' + now + '</p>';
  body += '<p><strong>Total Rooms:</strong> ' + census.total + '</p>';
  body += '<p><strong>Available:</strong> ' + census.available + '</p>';
  body += '<p><strong>Occupied:</strong> ' + census.occupied + '</p>';
  body += '<p><strong>For Cleaning:</strong> ' + census.forCleaning + '</p>';
  body += '<p><strong>Maintenance:</strong> ' + census.maintenance + '</p>';

  if (census.flagged.length > 0) {
    body += '<h3>Rooms Needing Attention</h3><ul>';
    census.flagged.forEach(function(r) {
      body += '<li><strong>' + r.type + ' - ' + r.bed + '</strong>';
      body += ' | Status: ' + (r.status || 'Unset');
      r.alerts.forEach(function(a) {
        body += ' | ' + a.facility + ': ' + (a.remarks || 'No remarks') + ' (since ' + (a.date || 'unknown') + ')';
      });
      body += '</li>';
    });
    body += '</ul>';
  } else {
    body += '<p>No rooms flagged for issues.</p>';
  }

  MailApp.sendEmail({ to: recipients.join(','), subject: subject, htmlBody: body });
  return { sent: true, recipientCount: recipients.length, flaggedCount: census.flagged.length };
}

function setupDailyRoomsCensusEmailTriggers_() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'sendRoomsCensusReport') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  [7, 15, 23].forEach(function(hour) {
    ScriptApp.newTrigger('sendRoomsCensusReport')
      .timeBased()
      .atHour(hour)
      .everyDays(1)
      .create();
  });
}

var PRESENCE_WINDOW_MS_ = 3 * 60 * 1000;
var PRESENCE_CLEANUP_MS_ = 24 * 60 * 60 * 1000;

function pingPresence_(sessionId) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Presence');
  if (!sheet) {
    sheet = ss.insertSheet('Presence');
    sheet.appendRow(['SessionId', 'LastSeen']);
  }

  var now = new Date();
  var lastRow = sheet.getLastRow();
  var found = false;

  if (lastRow >= 2) {
    var values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    var rowsToDelete = [];
    for (var i = 0; i < values.length; i++) {
      var rowSessionId = values[i][0];
      var lastSeen = values[i][1];
      var age = now.getTime() - (lastSeen ? new Date(lastSeen).getTime() : 0);

      if (rowSessionId === sessionId) {
        sheet.getRange(i + 2, 2).setValue(now);
        found = true;
      } else if (age > PRESENCE_CLEANUP_MS_) {
        rowsToDelete.push(i + 2);
      }
    }
    for (var d = rowsToDelete.length - 1; d >= 0; d--) {
      sheet.deleteRow(rowsToDelete[d]);
    }
  }

  if (!found) {
    sheet.appendRow([sessionId, now]);
  }

  return getOnlineCount_();
}

function getOnlineCount_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Presence');
  if (!sheet) return 0;

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;

  var now = new Date().getTime();
  var values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  var count = 0;
  for (var i = 0; i < values.length; i++) {
    var lastSeen = values[i][1];
    if (lastSeen && (now - new Date(lastSeen).getTime()) < PRESENCE_WINDOW_MS_) {
      count++;
    }
  }
  return count;
}

function getRoomsCensusTriggerStatus_() {
  var triggers = ScriptApp.getProjectTriggers();
  var count = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'sendRoomsCensusReport') count++;
  }
  return { active: count > 0, count: count };
}

function getRoomsBoard_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Rooms');
  if (!sheet) return [];

  ensureRoomsHeaders_(sheet);

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var values = sheet.getRange(2, 1, lastRow - 1, 23).getValues();
  var rooms = [];
  var seen = {};
  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (!row[0] || !row[1]) continue;
    var key = row[0].toString() + '|' + row[1].toString();
    if (seen[key]) continue;
    seen[key] = true;

    var room = {
      type: row[0].toString(),
      bed: row[1].toString(),
      status: roomStatusName_(row[2])
    };
    FACILITY_NAMES_.forEach(function(name) {
      var f = FACILITY_FIELDS_[name];
      var key = name.toLowerCase();
      var resolvedCol = FACILITY_RESOLVED_DATE_COL_[name];
      var photoCol = FACILITY_PHOTO_COL_[name];
      room[key + '_remarks'] = row[f.remarks - 1] ? row[f.remarks - 1].toString() : '';
      room[key + '_status'] = row[f.status - 1] ? row[f.status - 1].toString() : '';
      room[key + '_date'] = formatDateKey_(row[f.date - 1]);
      room[key + '_resolveddate'] = formatDateKey_(row[resolvedCol - 1]);
      room[key + '_photo'] = row[photoCol - 1] ? row[photoCol - 1].toString() : '';
    });
    rooms.push(room);
  }
  return rooms;
}

function findRoomRowIndex_(sheet, roomType, bed) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  var values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  var normType = roomType.toString().replace(/\s+/g, ' ').trim();
  var normBed = bed.toString().replace(/\s+/g, ' ').trim();
  for (var i = 0; i < values.length; i++) {
    var type = values[i][0] ? values[i][0].toString().replace(/\s+/g, ' ').trim() : '';
    var rowBed = values[i][1] ? values[i][1].toString().replace(/\s+/g, ' ').trim() : '';
    if (type === normType && rowBed === normBed) {
      return i + 2;
    }
  }
  return -1;
}

function updateRoomStatusOnly_(data) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Rooms');
  if (!sheet) throw new Error('Rooms sheet not found');

  ensureRoomsHeaders_(sheet);

  var status = roomStatusName_(data.status);
  if (ROOM_STATUSES_.indexOf(status) === -1) throw new Error('Invalid status');

  var row = findRoomRowIndex_(sheet, data.roomType, data.bed);
  if (row === -1) throw new Error('Room not found');

  sheet.getRange(row, 3).setValue(status);
  return 'success';
}

function roomNameClean_(v) {
  return (v === null || v === undefined ? '' : v).toString().replace(/\s+/g, ' ').trim();
}

function addRoom_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var type = roomNameClean_(data.type);
  var bed = roomNameClean_(data.bed);
  if (!type || !bed) return { ok: false, error: 'Room type and room number are both required' };
  if (type.length > 50 || bed.length > 50) return { ok: false, error: 'Room type and number must be 50 characters or less' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Rooms');
    if (!sheet) return { ok: false, error: 'Rooms sheet not found' };
    ensureRoomsHeaders_(sheet);
    if (findRoomRowIndex_(sheet, type, bed) !== -1) return { ok: false, error: type + ' - ' + bed + ' already exists' };
    var range = sheet.getRange(sheet.getLastRow() + 1, 1, 1, 3);
    range.setNumberFormats([['@', '@', '@']]);
    range.setValues([[type, bed, 'Available']]);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

function renameRoom_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var type = roomNameClean_(data.type);
  var bed = roomNameClean_(data.bed);
  if (!type || !bed) return { ok: false, error: 'Room type and room number are both required' };
  if (type.length > 50 || bed.length > 50) return { ok: false, error: 'Room type and number must be 50 characters or less' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Rooms');
    if (!sheet) return { ok: false, error: 'Rooms sheet not found' };
    ensureRoomsHeaders_(sheet);
    var row = findRoomRowIndex_(sheet, roomNameClean_(data.oldType), roomNameClean_(data.oldBed));
    if (row === -1) return { ok: false, error: 'Room not found' };
    var clash = findRoomRowIndex_(sheet, type, bed);
    if (clash !== -1 && clash !== row) return { ok: false, error: type + ' - ' + bed + ' already exists' };
    var range = sheet.getRange(row, 1, 1, 2);
    range.setNumberFormats([['@', '@']]);
    range.setValues([[type, bed]]);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

function renameRoomType_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var oldType = roomNameClean_(data.oldType);
  var newType = roomNameClean_(data.type);
  if (!oldType || !newType) return { ok: false, error: 'Enter the new room name' };
  if (newType.length > 50) return { ok: false, error: 'Room names must be 50 characters or less' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Rooms');
    if (!sheet) return { ok: false, error: 'Rooms sheet not found' };
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { ok: false, error: 'Room not found' };
    var values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
    var affected = [];
    var existing = {};
    for (var i = 0; i < values.length; i++) {
      var t = roomNameClean_(values[i][0]);
      var b = roomNameClean_(values[i][1]);
      if (t === oldType) affected.push({ row: i + 2, bed: b });
      else existing[t + '\u0001' + b] = true;
    }
    if (!affected.length) return { ok: false, error: 'Room not found' };
    if (newType === oldType) return { ok: true, count: 0 };
    for (var k = 0; k < affected.length; k++) {
      if (existing[newType + '\u0001' + affected[k].bed]) return { ok: false, error: newType + ' already has a "' + affected[k].bed + '"' };
    }
    affected.forEach(function(a) {
      var cell = sheet.getRange(a.row, 1);
      cell.setNumberFormat('@');
      cell.setValue(newType);
    });
    return { ok: true, count: affected.length };
  } finally {
    lock.releaseLock();
  }
}

function removeRoom_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Rooms');
    if (!sheet) return { ok: false, error: 'Rooms sheet not found' };
    var row = findRoomRowIndex_(sheet, roomNameClean_(data.type), roomNameClean_(data.bed));
    if (row === -1) return { ok: false, error: 'Room not found' };
    sheet.deleteRow(row);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

function reportFacilityCheck_(data) {
  var f = FACILITY_FIELDS_[data.facility];
  if (!f) throw new Error('Unknown facility: ' + data.facility);

  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Rooms');
  if (!sheet) throw new Error('Rooms sheet not found');

  ensureRoomsHeaders_(sheet);

  var row = findRoomRowIndex_(sheet, data.roomType, data.bed);
  if (row === -1) throw new Error('Room not found');

  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var dateReported = data.dateReported ? data.dateReported.toString().trim() : '';
  sheet.getRange(row, f.remarks, 1, 3).setValues([[data.remarks, 'Not Resolved', dateReported || today]]);

  if (data.photoBase64 && data.photoFileName) {
    replaceFacilityPhoto_(sheet, row, data.facility, data.photoBase64, data.photoFileName, data.photoMimeType);
  }

  return 'success';
}

function setFacilityRemarks_(data) {
  var f = FACILITY_FIELDS_[data.facility];
  if (!f) throw new Error('Unknown facility: ' + data.facility);

  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Rooms');
  if (!sheet) throw new Error('Rooms sheet not found');

  ensureRoomsHeaders_(sheet);

  var row = findRoomRowIndex_(sheet, data.roomType, data.bed);
  if (row === -1) throw new Error('Room not found');

  var remarks = data.remarks ? data.remarks.toString().trim() : '';
  sheet.getRange(row, f.remarks).setValue(remarks);

  if (remarks) {
    var currentDate = sheet.getRange(row, f.date).getValue();
    if (!currentDate) {
      var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      sheet.getRange(row, f.date).setValue(today);
    }
    var currentStatus = sheet.getRange(row, f.status).getValue();
    if (!currentStatus) {
      sheet.getRange(row, f.status).setValue('Not Resolved');
    }
  }
  return 'success';
}

function setFacilityResolveStatus_(data) {
  var f = FACILITY_FIELDS_[data.facility];
  if (!f) throw new Error('Unknown facility: ' + data.facility);

  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Rooms');
  if (!sheet) throw new Error('Rooms sheet not found');

  ensureRoomsHeaders_(sheet);

  var row = findRoomRowIndex_(sheet, data.roomType, data.bed);
  if (row === -1) throw new Error('Room not found');

  sheet.getRange(row, f.status).setValue(data.resolved ? 'Resolved' : 'Not Resolved');
  var resolvedCol = FACILITY_RESOLVED_DATE_COL_[data.facility];
  if (data.resolved) {
    var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    sheet.getRange(row, resolvedCol).setValue(today);
  } else {
    sheet.getRange(row, resolvedCol).setValue('');
  }
  return 'success';
}

function setFacilityDefect_(data) {
  data = data || {};
  // Non-admins may save room issues: if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var f = FACILITY_FIELDS_[data.facility];
  if (!f) return { ok: false, error: 'Unknown facility: ' + data.facility };
  var type = roomNameClean_(data.type);
  var bed = roomNameClean_(data.bed);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Rooms');
    if (!sheet) return { ok: false, error: 'Rooms sheet not found' };
    ensureRoomsHeaders_(sheet);
    var row = findRoomRowIndex_(sheet, type, bed);
    if (row === -1) return { ok: false, error: 'Room not found' };
    var resolvedCol = FACILITY_RESOLVED_DATE_COL_[data.facility];
    var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    if (data.defect) {
      var remarks = sheet.getRange(row, f.remarks).getValue();
      var status = sheet.getRange(row, f.status).getValue();
      if (!remarks || status === 'Resolved') {
        sheet.getRange(row, f.remarks, 1, 3).setValues([[data.facility + ' defect (tagged in Census)', 'Not Resolved', today]]);
      } else {
        sheet.getRange(row, f.status).setValue('Not Resolved');
      }
      sheet.getRange(row, resolvedCol).setValue('');
    } else {
      sheet.getRange(row, f.status).setValue('Resolved');
      sheet.getRange(row, resolvedCol).setValue(today);
    }
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

function setFacilityDefects_(data) {
  data = data || {};
  // Non-admins may save room issues: if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var changes = data.changes || [];
  for (var i = 0; i < changes.length; i++) {
    var res = setFacilityDefect_({ token: data.token, type: data.type, bed: data.bed, facility: changes[i].facility, defect: !!changes[i].defect });
    if (!res || !res.ok) return res || { ok: false, error: 'Save failed' };
  }
  return { ok: true, count: changes.length };
}

function setFacilityDefectsBulk_(data) {
  data = data || {};
  // Non-admins may save room issues: if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var items = data.items || [];
  if (!items.length) return { ok: true, count: 0 };
  var failed = [];
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Rooms');
    if (!sheet) return { ok: false, error: 'Rooms sheet not found' };
    ensureRoomsHeaders_(sheet);
    var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var rowCache = {};
    items.forEach(function(it) {
      var f = FACILITY_FIELDS_[it.facility];
      if (!f) { failed.push(String(it.facility)); return; }
      var type = roomNameClean_(it.type), bed = roomNameClean_(it.bed);
      var key = type + '|' + bed;
      if (rowCache[key] === undefined) rowCache[key] = findRoomRowIndex_(sheet, type, bed);
      var row = rowCache[key];
      if (row === -1) { failed.push(type + ' - ' + bed); return; }
      var resolvedCol = FACILITY_RESOLVED_DATE_COL_[it.facility];
      if (it.defect) {
        var remarks = sheet.getRange(row, f.remarks).getValue();
        var status = sheet.getRange(row, f.status).getValue();
        if (!remarks || status === 'Resolved') {
          sheet.getRange(row, f.remarks, 1, 3).setValues([[it.facility + ' defect (tagged in Census)', 'Not Resolved', today]]);
        } else {
          sheet.getRange(row, f.status).setValue('Not Resolved');
        }
        sheet.getRange(row, resolvedCol).setValue('');
      } else {
        sheet.getRange(row, f.status).setValue('Resolved');
        sheet.getRange(row, resolvedCol).setValue(today);
      }
    });
  } finally {
    lock.releaseLock();
  }
  if (failed.length) return { ok: false, error: 'Saved the rest, but could not save: ' + failed.join(', ') };
  return { ok: true, count: items.length };
}

function getPayrollUrl_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var emailSheet = ss.getSheetByName('EMAIL');
  if (!emailSheet) return '#';
  var url = emailSheet.getRange('G2').getValue();
  return url ? url.toString().trim() : '#';
}

function getDepartmentOptions_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('EMAIL');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 8, lastRow - 1, 1).getValues();
  var options = [];
  for (var i = 0; i < values.length; i++) {
    var v = values[i][0];
    if (v) options.push(v.toString());
  }
  return options;
}

function getPolicyOptions_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('SELECTION');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var options = [];
  for (var i = 0; i < values.length; i++) {
    var v = values[i][0];
    if (v) options.push(v.toString());
  }
  return options;
}

function submitIncidentReport_(data) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Incident Report');
  if (!sheet) {
    sheet = ss.insertSheet('Incident Report');
    sheet.appendRow(['Timestamp', 'Date', 'Reported By', 'Reported Individual', 'Subject of the Incident', 'Details of the Incident', 'Employee ID', 'Policy']);
  }

  sheet.appendRow([
    new Date(),
    data.date,
    data.reportedBy,
    data.reportedIndividual,
    data.subject,
    data.details,
    data.employeeId,
    data.policy
  ]);

  return 'success';
}

function submitYakap_(data) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('YAKAP');
  if (!sheet) {
    sheet = ss.insertSheet('YAKAP');
    sheet.appendRow(['LAST NAME', 'FIRST NAME', 'BIRTHDAY', 'COVERAGE', 'DATE']);
  }
  if (!sheet.getRange(1, 5).getValue()) {
    sheet.getRange(1, 5).setValue('DATE');
  }

  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  sheet.appendRow([
    data.lastName,
    data.firstName,
    data.birthday,
    data.coverage,
    today
  ]);

  return 'success';
}

function getWeekInfo_(value) {
  var d;
  if (Object.prototype.toString.call(value) === '[object Date]') {
    d = value;
  } else if (value) {
    d = new Date(value.toString());
  } else {
    return null;
  }
  if (isNaN(d.getTime())) return null;
  var day = d.getDay();
  var diffToMonday = (day === 0 ? -6 : 1) - day;
  var monday = new Date(d.getFullYear(), d.getMonth(), d.getDate() + diffToMonday);
  var sunday = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + 6);
  var tz = Session.getScriptTimeZone();
  var key = Utilities.formatDate(monday, tz, 'yyyy-MM-dd');
  var label = Utilities.formatDate(monday, tz, 'MMM d') + ' - ' + Utilities.formatDate(sunday, tz, 'MMM d, yyyy');
  return { key: key, label: label };
}

function getYakapSummary_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('YAKAP');
  var empty = { total: 0, byCoverage: [], byDate: [], entries: [] };
  if (!sheet) return empty;
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return empty;
  var values = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  var total = 0;
  var cov = {};
  var weeks = {};
  var entries = [];
  values.forEach(function(r) {
    if (!r[0] && !r[1]) return;
    total++;
    entries.push({
      no: total,
      coverage: r[3] ? r[3].toString().trim().toUpperCase() : 'UNSPECIFIED',
      birthday: formatDateKey_(r[2]),
      date: formatDateKey_(r[4])
    });
    var c = r[3] ? r[3].toString().trim().toUpperCase() : 'UNSPECIFIED';
    cov[c] = (cov[c] || 0) + 1;
    var weekInfo = getWeekInfo_(r[4]);
    var wKey = weekInfo ? weekInfo.key : 'no-date';
    var wLabel = weekInfo ? weekInfo.label : 'No date';
    if (!weeks[wKey]) weeks[wKey] = { label: wLabel, count: 0 };
    weeks[wKey].count++;
  });
  var byCoverage = Object.keys(cov).map(function(k) { return { coverage: k, count: cov[k] }; })
    .sort(function(a, b) { return b.count - a.count; });
  var byDate = Object.keys(weeks).map(function(k) { return { date: weeks[k].label, key: k, count: weeks[k].count }; })
    .sort(function(a, b) { return a.key < b.key ? 1 : (a.key > b.key ? -1 : 0); });
  entries.reverse();
  return { total: total, byCoverage: byCoverage, byDate: byDate, entries: entries };
}

function sendIncidentReportNotification_(data) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var emailSheet = ss.getSheetByName('EMAIL');
  if (emailSheet) {
    var emailLastRow = emailSheet.getLastRow();
    var recipients = [];
    if (emailLastRow > 1) {
      var emailData = emailSheet.getRange(2, 3, emailLastRow - 1, 1).getValues();
      for (var i = 0; i < emailData.length; i++) {
        var addr = emailData[i][0];
        if (addr && addr.toString().indexOf('@') > -1) { recipients.push(addr.toString()); }
      }
    }
    if (recipients.length > 0) {
      var subject = 'New Incident Report: ' + data.subject + ' - ' + data.reportedIndividual;
      var body = '<h2>New Incident Report</h2>' +
        '<p><strong>Date:</strong> ' + data.date + '</p>' +
        '<p><strong>Reported By:</strong> ' + data.reportedBy + '</p>' +
        '<p><strong>Reported Individual:</strong> ' + data.reportedIndividual + '</p>' +
        '<p><strong>Subject of the Incident:</strong> ' + data.subject + '</p>' +
        '<p><strong>Details of the Incident:</strong> ' + data.details + '</p>' +
        '<p><strong>Employee ID:</strong> ' + data.employeeId + '</p>' +
        '<p><strong>Policy:</strong> ' + data.policy + '</p>';
      MailApp.sendEmail({ to: recipients.join(','), subject: subject, htmlBody: body });
    }
  }
}

var SCHEDULER_SHEET_NAME_ = 'PCH App Duty Schedule';

function ensureSchedulerSheet_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(SCHEDULER_SHEET_NAME_);
  if (!sheet) {
    sheet = ss.insertSheet(SCHEDULER_SHEET_NAME_);
  }
  return sheet;
}

function cellToText_(v) {
  if (!v) return '';
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'M/d');
  return v.toString();
}

var SHIFT_ENTRY_DELIM_ = ' / ';

function getSchedule_() {
  var sheet = ensureSchedulerSheet_();
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 4) return { dates: [], days: [], staff: [], year: new Date().getFullYear() };
  var headerRows = sheet.getRange(1, 1, 2, lastCol).getValues();
  var rawDates = headerRows[0].slice(3, lastCol - 1);
  var dates = rawDates.map(cellToText_);
  var days = headerRows[1].slice(3, lastCol - 1).map(cellToText_);
  var year = new Date().getFullYear();
  for (var i = rawDates.length - 1; i >= 0; i--) {
    if (rawDates[i] instanceof Date) { year = rawDates[i].getFullYear(); break; }
  }
  var staff = [];
  if (lastRow >= 3) {
    var values = sheet.getRange(3, 1, lastRow - 2, lastCol).getValues();
    values.forEach(function(r) {
      if (!r[1]) return;
      staff.push({
        name: cellToText_(r[1]),
        role: cellToText_(r[2]),
        shifts: r.slice(3, lastCol - 1).map(function(v) {
          var text = cellToText_(v);
          return text ? text.split(SHIFT_ENTRY_DELIM_) : [''];
        }),
        days: r[lastCol - 1] || 0
      });
    });
  }
  return { dates: dates, days: days, staff: staff, year: year };
}

function saveSchedule_(payload) {
  var sheet = ensureSchedulerSheet_();
  sheet.clear();
  var dates = payload.dates || [];
  var days = payload.days || [];
  var dateHeader = ['#', 'Name', 'Role'].concat(dates).concat(['Days']);
  var dayHeader = ['', '', ''].concat(days).concat(['']);
  sheet.getRange(1, 1, 1, dateHeader.length).setValues([dateHeader]);
  sheet.getRange(2, 1, 1, dayHeader.length).setValues([dayHeader]);
  var staff = payload.staff || [];
  if (staff.length > 0) {
    var rows = staff.map(function(s, i) {
      var shifts = s.shifts || [];
      var padded = dates.map(function(d, idx) {
        var entries = shifts[idx] || [];
        return entries.filter(function(e) { return e; }).join(SHIFT_ENTRY_DELIM_);
      });
      return [i + 1, s.name || '', s.role || ''].concat(padded).concat([s.days || 0]);
    });
    sheet.getRange(3, 1, rows.length, dateHeader.length).setValues(rows);
  }
  return 'success';
}

var STATION_COLS_ = { 'CHARGE': 3, 'MEDS': 4, 'ER': 5, 'OR/DR': 6 };
var OTHER_STATION_COLS_ = { 'WARD': 8, 'ER ASSIST': 9, 'OR ASSIST': 10 };

function getRoleOptions_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('ROLE');
  var empty = {
    staff: [],
    stationShifts: { 'CHARGE': [], 'MEDS': [], 'ER': [], 'OR/DR': [] },
    otherStationShifts: { 'WARD': [], 'ER ASSIST': [], 'OR ASSIST': [] }
  };
  if (!sheet) return empty;
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return empty;
  var values = sheet.getRange(1, 1, lastRow, 11).getValues();
  var staff = [];
  var stationShifts = { 'CHARGE': [], 'MEDS': [], 'ER': [], 'OR/DR': [] };
  var otherStationShifts = { 'WARD': [], 'ER ASSIST': [], 'OR ASSIST': [] };
  values.forEach(function(r, i) {
    if (r[0] && r[1]) {
      staff.push({ name: r[0].toString().trim(), role: r[1].toString().trim() });
    }
    if (i === 0) return;
    Object.keys(STATION_COLS_).forEach(function(station) {
      var val = r[STATION_COLS_[station]];
      if (val && val.toString().trim()) {
        var text = val.toString().trim();
        if (stationShifts[station].indexOf(text) === -1) stationShifts[station].push(text);
      }
    });
    Object.keys(OTHER_STATION_COLS_).forEach(function(station) {
      var val = r[OTHER_STATION_COLS_[station]];
      if (val && val.toString().trim()) {
        var text = val.toString().trim();
        if (otherStationShifts[station].indexOf(text) === -1) otherStationShifts[station].push(text);
      }
    });
  });
  return { staff: staff, stationShifts: stationShifts, otherStationShifts: otherStationShifts };
}

function getRoleCategories_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('ROLE');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return [];
  var values = sheet.getRange(1, 12, lastRow, 1).getValues();
  var out = [];
  values.forEach(function(r) {
    var role = r[0] ? r[0].toString().trim() : '';
    if (role && out.indexOf(role) === -1) out.push(role);
  });
  return out;
}

function ensureFeedbackStatusHeader_(sheet) {
  var header = sheet.getRange(1, 4).getValue();
  if (!header) sheet.getRange(1, 4).setValue('STATUS');
  var photoHeader = sheet.getRange(1, 5).getValue();
  if (!photoHeader) sheet.getRange(1, 5).setValue('PHOTO URL');
  var resultPhotoHeader = sheet.getRange(1, 6).getValue();
  if (!resultPhotoHeader) sheet.getRange(1, 6).setValue('RESULT PHOTO URL');
}

function getDirectoryList_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Directory');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  var out = [];
  values.forEach(function(r) {
    var contact = r[0] ? r[0].toString().trim() : '';
    var phone = r[1] ? r[1].toString().trim() : '';
    if (!contact && !phone) return;
    out.push({ contact: contact, phone: phone });
  });
  return out;
}

// ----- Staff directory (Admin tab, superuser only) -----
// The 'Register' sheet: A name, B password, C email, D phone, E address.
// Columns F and I copy A and C by formula (the policy email blast reads I). The password is never sent to the app.
var DIR_HEADINGS_ = /^(laboratory|emergency room|station$|midwife$|nursing attendant|philhealth|maintenance$|wardmen$|ambulance driver|canteen|dietary|housekeeping|pharmacy|electrician|expected total)/i;

function dirSheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Register');
}

function dirText_(v) {
  return v === null || v === undefined ? '' : v.toString().trim();
}

function dirRows_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, 5).getValues().map(function(v, i) {
    var name = dirText_(v[0]);
    var email = dirText_(v[2]);
    return { row: i + 2, name: name, email: email, phone: dirText_(v[3]), address: dirText_(v[4]), heading: !!name && !email && DIR_HEADINGS_.test(name) };
  });
}

function dirList_(sheet) {
  return dirRows_(sheet).filter(function(r) { return r.name && !/^expected total/i.test(r.name); });
}

function listStaffDirectory_(data) {
  var denied = cnSuperError_(data && data.token);
  if (denied) return denied;
  var sheet = dirSheet_();
  if (!sheet) return { ok: false, error: 'Register sheet not found' };
  return { ok: true, people: dirList_(sheet) };
}

// Adds a person (no row given) or changes one.
function saveStaffEntry_(data) {
  var denied = cnSuperError_(data && data.token);
  if (denied) return denied;
  var clean = function(v, max) { return dirText_(v).replace(/\s+/g, ' ').slice(0, max); };
  var name = clean(data.name, 80), email = clean(data.email, 120), phone = clean(data.phone, 40), address = clean(data.address, 200);
  if (!name) return { ok: false, error: 'Type the name.' };
  if (email && !/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(email)) return { ok: false, error: 'That email address does not look right.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = dirSheet_();
    if (!sheet) return { ok: false, error: 'Register sheet not found' };
    var rows = dirRows_(sheet);
    var row = Number(data.row) || 0;
    if (row) {
      var current = rows.filter(function(r) { return r.row === row; })[0];
      if (!current || current.name !== dirText_(data.oldName)) return { ok: false, error: 'The list changed. Press Refresh and try again.' };
    }
    var taken = rows.some(function(r) { return r.row !== row && r.name.toLowerCase() === name.toLowerCase(); });
    if (taken) return { ok: false, error: name + ' is already on the list.' };
    var isNew = !row;
    if (isNew) {
      var lastName = 1;
      rows.forEach(function(r) { if (r.name) lastName = r.row; });
      row = lastName + 1;
      if (row > sheet.getMaxRows()) sheet.insertRowAfter(sheet.getMaxRows());
    }
    var nameCell = sheet.getRange(row, 1, 1, 1);
    nameCell.setNumberFormat('@');
    nameCell.setValues([[name]]);
    var contact = sheet.getRange(row, 3, 1, 3);
    contact.setNumberFormat('@');
    contact.setValues([[email, phone, address]]);
    if (isNew) {
      // keep the copy columns working for the new row
      [[6, '=A' + row], [9, '=C' + row]].forEach(function(f) {
        var cell = sheet.getRange(row, f[0], 1, 1);
        if (!cell.getFormula() && !cell.getValue()) cell.setFormula(f[1]);
      });
    }
    SpreadsheetApp.flush();
    return { ok: true, people: dirList_(sheet) };
  } finally {
    lock.releaseLock();
  }
}

function removeStaffEntry_(data) {
  var denied = cnSuperError_(data && data.token);
  if (denied) return denied;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = dirSheet_();
    if (!sheet) return { ok: false, error: 'Register sheet not found' };
    var row = Number(data.row) || 0;
    var current = dirRows_(sheet).filter(function(r) { return r.row === row; })[0];
    if (!current || !current.name || current.heading || current.name !== dirText_(data.name)) return { ok: false, error: 'The list changed. Press Refresh and try again.' };
    // empty the person's cells; the row stays so the columns beside it keep their place
    sheet.getRange(row, 1, 1, 5).clearContent();
    SpreadsheetApp.flush();
    return { ok: true, people: dirList_(sheet) };
  } finally {
    lock.releaseLock();
  }
}

// ----- Census chat box: a short message board everyone sees -----
// Sheet 'Census Chat': ID, TIME, NAME, MESSAGE, REMOVED BY, POSTED BY. Removed messages stay in the sheet.
// Everyone can read; posting needs an admin login.
var CHAT_SHEET_NAME_ = 'Census Chat';
var CHAT_HEADERS_ = ['ID', 'TIME', 'NAME', 'MESSAGE', 'REMOVED BY', 'POSTED BY'];
var CHAT_SHOWN_ = 50;

function chatSheet_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(CHAT_SHEET_NAME_);
  if (sheet) return sheet;
  sheet = ss.insertSheet(CHAT_SHEET_NAME_);
  sheet.getRange(1, 1, 1, CHAT_HEADERS_.length).setValues([CHAT_HEADERS_]);
  sheet.setFrozenRows(1);
  return sheet;
}

function chatList_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  // only the newest rows are read, so the box stays quick as the sheet grows
  var first = Math.max(2, last - CHAT_SHOWN_ * 2);
  return sheet.getRange(first, 1, last - first + 1, CHAT_HEADERS_.length).getValues()
    .filter(function(r) { return r[0] && !r[4]; })
    .slice(-CHAT_SHOWN_)
    .map(function(r) {
      var at = Object.prototype.toString.call(r[1]) === '[object Date]' ? Utilities.formatDate(r[1], PB_TZ_, 'yyyy-MM-dd HH:mm') : String(r[1]);
      return { id: String(r[0]), at: at, name: String(r[2]), text: String(r[3]) };
    });
}

function getChat_() {
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(CHAT_SHEET_NAME_);
  return { ok: true, items: sheet ? chatList_(sheet) : [] };
}

function postChat_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var user = cnTokenUser_(data.token);
  var clean = function(v, max) { return (v === null || v === undefined ? '' : v).toString().replace(/\s+/g, ' ').trim().slice(0, max); };
  var text = clean(data.text, 300);
  if (!text) return { ok: false, error: 'Type a message first.' };
  var name = clean(data.name, 30) || clean(user, 30) || 'Admin';
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = chatSheet_();
    if (!sheet.getRange(1, CHAT_HEADERS_.length).getValue()) sheet.getRange(1, 1, 1, CHAT_HEADERS_.length).setValues([CHAT_HEADERS_]);
    var row = sheet.getLastRow() + 1;
    var range = sheet.getRange(row, 1, 1, CHAT_HEADERS_.length);
    range.setNumberFormats([['@', '@', '@', '@', '@', '@']]);
    range.setValues([[Utilities.getUuid(), Utilities.formatDate(new Date(), PB_TZ_, 'yyyy-MM-dd HH:mm'), name, text, '', user]]);
    SpreadsheetApp.flush();
    return { ok: true, items: chatList_(sheet) };
  } finally {
    lock.releaseLock();
  }
}

// Admins can take a message out of the box.
function removeChat_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var id = (data.id || '').toString();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = chatSheet_();
    var last = sheet.getLastRow();
    var ids = last < 2 ? [] : sheet.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) !== id) continue;
      sheet.getRange(i + 2, 5, 1, 1).setValues([[cnTokenUser_(data.token)]]);
      SpreadsheetApp.flush();
      break;
    }
    return { ok: true, items: chatList_(sheet) };
  } finally {
    lock.releaseLock();
  }
}

// ----- Chat panel tab order, set by an admin and the same for everyone -----
const CHAT_TABS_PROP_ = 'CHAT_TAB_ORDER';
const CHAT_TAB_KEYS_ = ['chat', 'dir'];

function cleanChatTabs_(order) {
  if (!Array.isArray(order) || order.length !== CHAT_TAB_KEYS_.length) return null;
  var ok = CHAT_TAB_KEYS_.every(function(k) { return order.indexOf(k) !== -1; });
  return ok ? order.slice() : null;
}

function readChatTabs_() {
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(CHAT_TABS_PROP_);
    return (raw && cleanChatTabs_(JSON.parse(raw))) || CHAT_TAB_KEYS_.slice();
  } catch (e) {
    return CHAT_TAB_KEYS_.slice();
  }
}

function saveChatTabs_(data) {
  if (!data || !cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var order = cleanChatTabs_(data.order);
  if (!order) return { ok: false, error: 'Invalid tab order' };
  PropertiesService.getScriptProperties().setProperty(CHAT_TABS_PROP_, JSON.stringify(order));
  return { ok: true, order: order };
}

// ----- Chat panel directory: contacts with a photo and a link, managed by a superuser -----
// Sheet 'Chat Directory': ID, NAME, LINK, PHOTO (a small picture kept as text). Everyone can read it.
var CD_SHEET_NAME_ = 'Chat Directory';
var CD_HEADERS_ = ['ID', 'NAME', 'LINK', 'PHOTO'];
var CD_FIRST_ = [['Junesa HR', 'https://www.facebook.com/junesa.fecha'], ['Shairo', 'https://www.facebook.com/shyrowgems']];

function cdSheet_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(CD_SHEET_NAME_);
  if (sheet) return sheet;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sheet = ss.getSheetByName(CD_SHEET_NAME_);
    if (sheet) return sheet;
    sheet = ss.insertSheet(CD_SHEET_NAME_);
    var rows = [CD_HEADERS_].concat(CD_FIRST_.map(function(c) { return [Utilities.getUuid(), c[0], c[1], '']; }));
    sheet.getRange(1, 1, rows.length, CD_HEADERS_.length).setValues(rows);
    sheet.setFrozenRows(1);
    return sheet;
  } finally {
    lock.releaseLock();
  }
}

function cdList_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, CD_HEADERS_.length).getValues()
    .filter(function(r) { return r[0] && r[1]; })
    .map(function(r) { return { id: String(r[0]), name: String(r[1]), link: String(r[2]), photo: String(r[3] || '') }; });
}

function getChatDirectory_() {
  return { ok: true, items: cdList_(cdSheet_()) };
}

// Adds a contact (no id) or changes one. photo: a new picture, '' to take it off, left out to keep it.
function saveChatContact_(data) {
  var denied = cnSuperError_(data && data.token);
  if (denied) return denied;
  var name = (data.name || '').toString().replace(/\s+/g, ' ').trim().slice(0, 40);
  var link = (data.link || '').toString().trim();
  if (!name) return { ok: false, error: 'Type the name.' };
  if (link.length > 300 || !/^https:\/\/[^\s"'<>]+\.[^\s"'<>]+$/i.test(link)) return { ok: false, error: 'The link must start with https:// (for example https://www.facebook.com/name).' };
  var photo = data.photo;
  if (typeof photo === 'string' && photo && !(photo.length <= 45000 && /^data:image\/(jpeg|png);base64,[A-Za-z0-9+\/=]+$/.test(photo))) return { ok: false, error: 'That picture could not be used. Try a smaller JPG or PNG.' };
  var sheet = cdSheet_();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var items = cdList_(sheet);
    var id = (data.id || '').toString();
    var row = 0;
    if (id) {
      var ids = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 1), 1).getValues();
      for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) { row = i + 2; break; }
      if (!row) return { ok: false, error: 'That contact was not found. Please refresh.' };
    } else {
      if (items.length >= 40) return { ok: false, error: 'The directory is full (40 contacts).' };
      id = Utilities.getUuid();
      row = sheet.getLastRow() + 1;
    }
    var keep = items.filter(function(x) { return x.id === id; })[0];
    var range = sheet.getRange(row, 1, 1, CD_HEADERS_.length);
    range.setNumberFormats([['@', '@', '@', '@']]);
    range.setValues([[id, name, link, typeof photo === 'string' ? photo : (keep ? keep.photo : '')]]);
    SpreadsheetApp.flush();
    return { ok: true, items: cdList_(sheet) };
  } finally {
    lock.releaseLock();
  }
}

function removeChatContact_(data) {
  var denied = cnSuperError_(data && data.token);
  if (denied) return denied;
  var id = (data.id || '').toString();
  var sheet = cdSheet_();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var last = sheet.getLastRow();
    var ids = last < 2 ? [] : sheet.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) !== id) continue;
      sheet.deleteRow(i + 2);
      SpreadsheetApp.flush();
      return { ok: true, items: cdList_(sheet) };
    }
    return { ok: false, error: 'That contact was not found. Please refresh.' };
  } finally {
    lock.releaseLock();
  }
}

function getRegisterNames_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Register');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var names = [];
  values.forEach(function(r) {
    var name = r[0] ? r[0].toString().trim() : '';
    if (name) names.push(name);
  });
  return names;
}

function getRegisterInfoByName_(name) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Register');
  if (!sheet) throw new Error('Register sheet not found');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false };

  var values = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  var normName = (name || '').toString().trim().toUpperCase();

  for (var i = 0; i < values.length; i++) {
    var rowName = values[i][0] ? values[i][0].toString().trim().toUpperCase() : '';
    if (rowName === normName) {
      return {
        ok: true,
        row: i + 2,
        email: values[i][2] ? values[i][2].toString() : '',
        phone: values[i][3] ? values[i][3].toString() : '',
        address: values[i][4] ? values[i][4].toString() : ''
      };
    }
  }
  return { ok: false };
}

function updateRegisterInfo_(row, email, phone, address) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Register');
  if (!sheet) throw new Error('Register sheet not found');
  sheet.getRange(row, 3, 1, 3).setValues([[email, phone, address]]);
  return 'success';
}

var ACTIVITY_PHOTO_FOLDER_ID_ = '1lwIgol8xslsxbzfH5sZMzLhGkDT9WrlX';

function activitySheetName_(type) {
  return (type || '').toString().trim().toLowerCase() === 'monthly' ? 'Activities Monthly' : 'Activities Weekly';
}

function ensureActivitiesSheet_(ss, type) {
  var name = activitySheetName_(type);
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(['Timestamp', 'Type', 'Date', 'Description', 'Agenda', 'Photo URL']);
  }
  return sheet;
}

function submitActivity_(data) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ensureActivitiesSheet_(ss, data.type);

  var photos = (data.photos || []).slice(0, 5);
  var photoUrls = [];
  if (photos.length > 0) {
    var folder = DriveApp.getFolderById(ACTIVITY_PHOTO_FOLDER_ID_);
    photos.forEach(function(p) {
      if (!p || !p.base64 || !p.fileName) return;
      var decoded = Utilities.base64Decode(p.base64);
      var blob = Utilities.newBlob(decoded, p.mimeType, p.fileName);
      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      photoUrls.push(file.getUrl());
    });
  }

  sheet.appendRow([
    new Date(),
    data.type,
    data.date,
    data.description,
    data.agenda,
    photoUrls.join(', ')
  ]);

  return 'success';
}

function getActivities_(type) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ensureActivitiesSheet_(ss, type);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var values = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  var out = [];
  values.forEach(function(r) {
    var dateVal = r[2];
    var date = dateVal instanceof Date ? Utilities.formatDate(dateVal, Session.getScriptTimeZone(), 'yyyy-MM-dd') : (dateVal ? dateVal.toString().trim() : '');
    var photosRaw = r[5] ? r[5].toString().trim() : '';
    out.push({
      date: date,
      description: r[3] ? r[3].toString() : '',
      agenda: r[4] ? r[4].toString() : '',
      photos: photosRaw ? photosRaw.split(',').map(function(s) { return s.trim(); }).filter(function(s) { return s; }) : []
    });
  });
  out.reverse();
  return out;
}

var CN_DEPARTMENTS_ = ['ER', 'Nurse Station', 'Room Round', 'Bedside', 'ER Wardmen', 'Station Wardmen'];
// lists that start as a copy of another list until their own questions are saved
var CN_COPY_OF_ = { 'ER Wardmen': 'Room Round', 'Station Wardmen': 'Room Round' };
var CN_SHIFTS_ = ['7am-3pm', '3pm-11pm', '11pm-7am'];
var CN_SHEET_NAME_ = 'Chief Nurse Rounds';
var CN_HEADERS_ = ['Timestamp', 'Date', 'Shift', 'Department', 'Room', 'Rounded By', 'Yes', 'No', 'Total', 'Score %', 'Job ID', 'Answers (JSON)', 'Overall Remarks', 'Item Remarks'];
var CN_COL_FORMATS_ = ['General', '@', '@', '@', '@', '@', 'General', 'General', 'General', 'General', '@', '@', '@', '@'];
var CN_TOKEN_TTL_MS_ = 12 * 60 * 60 * 1000;

function ensureChiefNurseSheet_(ss) {
  var sheet = ss.getSheetByName(CN_SHEET_NAME_);
  if (!sheet) {
    sheet = ss.insertSheet(CN_SHEET_NAME_);
    sheet.appendRow(CN_HEADERS_);
    sheet.setFrozenRows(1);
  } else {
    for (var c = 13; c <= CN_HEADERS_.length; c++) {
      if (!sheet.getRange(1, c).getValue()) sheet.getRange(1, c).setValue(CN_HEADERS_[c - 1]);
    }
  }
  return sheet;
}

function cnSecret_() {
  var props = PropertiesService.getScriptProperties();
  var s = props.getProperty('CN_TOKEN_SECRET');
  if (s) return s;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    s = props.getProperty('CN_TOKEN_SECRET');
    if (!s) {
      s = Utilities.getUuid() + Utilities.getUuid();
      props.setProperty('CN_TOKEN_SECRET', s);
    }
    return s;
  } finally {
    lock.releaseLock();
  }
}

function cnSign_(text) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(text, cnSecret_()));
}

function cnTokenValid_(token) {
  if (typeof token !== 'string') return false;
  var parts = token.split('.');
  if (parts.length !== 2 || cnSign_(parts[0]) !== parts[1]) return false;
  try {
    var payload = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString();
    return parseInt(payload.split('|')[0], 10) > Date.now();
  } catch (e) {
    return false;
  }
}

function chiefNurseLogin_(creds) {
  creds = creds || {};
  if (!authenticateAdmin_(creds.username, creds.password)) {
    Utilities.sleep(800);
    return { ok: false };
  }
  var exp = Date.now() + CN_TOKEN_TTL_MS_;
  var body = Utilities.base64EncodeWebSafe(exp + '|' + (creds.username || '').toString().trim());
  var token = body + '.' + cnSign_(body);
  return { ok: true, token: token, expiresAt: exp, isSuper: cnIsSuper_(token) };
}

function getChiefNurseFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('CN_PHOTO_FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) {}
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    id = props.getProperty('CN_PHOTO_FOLDER_ID');
    if (id) {
      try { return DriveApp.getFolderById(id); } catch (e2) {}
    }
    var folder = DriveApp.createFolder('PCH Chief Nurse Rounds - Photos');
    props.setProperty('CN_PHOTO_FOLDER_ID', folder.getId());
    return folder;
  } finally {
    lock.releaseLock();
  }
}

function uploadChiefNursePhoto_(data) {
  if (!data || !cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  if (!data.base64 || !data.fileName) return { ok: false, error: 'Missing photo data' };
  var mime = (data.mimeType || '').toString();
  if (!/^image\/(jpeg|png|webp|gif)$/.test(mime)) return { ok: false, error: 'Unsupported photo type' };
  if (data.base64.length > 8 * 1024 * 1024) return { ok: false, error: 'Photo too large' };
  var name = data.fileName.toString().replace(/[^A-Za-z0-9._-]/g, '_').slice(0, 80);
  var blob = Utilities.newBlob(Utilities.base64Decode(data.base64), mime, name);
  var file = getChiefNurseFolder_().createFile(blob);
  return { ok: true, url: file.getUrl() };
}

function submitChiefNurseRound_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var jobId = (data.jobId || '').toString();
  if (!/^[A-Za-z0-9_-]{6,64}$/.test(jobId)) return { ok: false, error: 'Invalid job id' };
  var dept = (data.department || '').toString();
  if (CN_DEPARTMENTS_.indexOf(dept) === -1) return { ok: false, error: 'Invalid department' };
  var date = (data.date || '').toString();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { ok: false, error: 'Invalid date' };
  var shift = (data.shift || '').toString();
  if (CN_SHIFTS_.indexOf(shift) === -1) return { ok: false, error: 'Invalid shift' };
  var answers = data.answers;
  if (!Array.isArray(answers) || answers.length < 1 || answers.length > 40) return { ok: false, error: 'Invalid answers' };

  var clean = [];
  var itemRemarks = [];
  var yes = 0;
  var no = 0;
  for (var i = 0; i < answers.length; i++) {
    var a = answers[i] || {};
    var ans = a.a === 'Yes' ? 'Yes' : (a.a === 'No' ? 'No' : '');
    if (!ans) return { ok: false, error: 'Item ' + (i + 1) + ' is not answered' };
    if (ans === 'Yes') yes++; else no++;
    var photos = (Array.isArray(a.photos) ? a.photos : []).filter(function(u) {
      return typeof u === 'string' && /^https:\/\/drive\.google\.com\//.test(u);
    }).slice(0, 3);
    var remark = (a.r || '').toString().trim().slice(0, 500);
    clean.push({ q: (a.q || '').toString().slice(0, 300), a: ans, l: (a.l || '').toString().trim().slice(0, 30), r: remark, photos: photos });
    if (remark) itemRemarks.push('#' + (i + 1) + ' ' + remark);
  }
  var total = yes + no;
  var score = Math.round(yes / total * 1000) / 10;

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ensureChiefNurseSheet_(ss);
    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var ids = sheet.getRange(2, 11, lastRow - 1, 1).getValues();
      for (var k = 0; k < ids.length; k++) {
        if (ids[k][0] === jobId) return { ok: true, duplicate: true };
      }
    }
    var range = sheet.getRange(lastRow + 1, 1, 1, CN_HEADERS_.length);
    range.setNumberFormats([CN_COL_FORMATS_]);
    range.setValues([[
      new Date(),
      date,
      shift,
      dept,
      (data.room || '').toString().trim().slice(0, 100),
      (data.roundedBy || '').toString().trim().slice(0, 100),
      yes,
      no,
      total,
      score,
      jobId,
      JSON.stringify(clean),
      (data.notes || '').toString().trim().slice(0, 1000),
      itemRemarks.join(' | ').slice(0, 5000)
    ]]);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

function getChiefNurseReport_(days) {
  var n = Math.max(1, Math.min(366, parseInt(days, 10) || 14));
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(CN_SHEET_NAME_);
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var cutoff = Utilities.formatDate(new Date(Date.now() - (n - 1) * 86400000), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var cols = Math.min(13, sheet.getLastColumn());
  if (cols < 10) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, cols).getValues();
  var out = [];
  values.forEach(function(r) {
    var date = formatDateKey_(r[1]);
    if (!date || date < cutoff) return;
    var total = Number(r[8]) || 0;
    if (!total) return;
    var noItems = [];
    if (r[11]) {
      try {
        JSON.parse(r[11].toString()).forEach(function(a) {
          if (a && a.a === 'No') noItems.push({ q: (a.q || '').toString(), r: (a.r || '').toString(), l: (a.l || '').toString() });
        });
      } catch (e) {}
    }
    out.push({
      date: date,
      shift: r[2] ? r[2].toString() : '',
      department: r[3] ? r[3].toString() : '',
      room: r[4] ? r[4].toString() : '',
      roundedBy: r[5] ? r[5].toString() : '',
      yes: Number(r[6]) || 0,
      total: total,
      noItems: noItems,
      notes: r[12] ? r[12].toString() : ''
    });
  });
  return out;
}

var DOH_SHEET_NAME_ = 'DOH Compliance';
var DOH_HEADERS_ = ['PERSONNEL', 'CATEGORY', 'DEFICIENCY', 'DOH REMARKS', 'STATUS', 'REMARKS', 'DOCUMENTS', 'UPDATED', 'UPDATED BY'];
var DOH_COL_FORMATS_ = ['@', '@', '@', '@', '@', '@', '@', 'General', '@'];
var DOH_CATEGORIES_ = [
  'Chief Nurse/Director of Nursing',
  'Chief Administrative Officer/Hospital Administrator',
  'Administrative Services',
  'Consultants',
  'Supervising Nurse'
];
// Source: DOH CHD-Northern Mindanao "Lacking Compliance" letter, Puerto Community Hospital, evaluated August 3, 2026.
var DOH_SEED_GROUPS_ = [
  { c: 0, d: 'Service Record/Certificate of Employment as proof of 5-year clinical experience in supervisory/managerial experience in nursing', n: '', p: ['Ray Niño G. Mercado, MN-RN'] },
  { c: 1, d: 'Diploma/Certificate of at least twenty (20) units earned (MPH, MBA, MHSA, etc.)', n: '', p: ['Fecha, Junesa'] },
  { c: 2, d: 'Certificate of trainings', n: '', p: ['Ellevera, Stephane', 'Baston, Kimberly', 'Lalucan, Jessan Love'] },
  { c: 2, d: 'Notarized proof of employment/Appointment', n: '', p: ['Senonta, Kristine', 'Seguera, Helen'] },
  { c: 3, d: 'Certificate from specialty society', n: '', p: ['Dr. Balano, Aprille Joy', 'Dr. Tamsi, Georgina Gladdys', 'Dr. Chiou, Lester Hansel'] },
  { c: 3, d: 'Residency certificate of completion', n: '', p: ['Dr. Tamsi, Georgina Gladdys', 'Dr. Chiou, Lester Hansel'] },
  { c: 3, d: 'Certificate of recent trainings attended', n: 'Certificate of trainings from 2021 to present are accepted', p: ['Dr. Peralta, Aloysius', 'Dr. Balagulan, Ruth', 'Dr. Bolong, Lexie', 'Dr. Balano, Aprille Joy', 'Dr. Tamsi, Georgina Gladdys'] },
  { c: 3, d: 'Valid ACLS Training certificate (for Anest and Surg)', n: '', p: ['Dr. Abarrientos, Jay', 'Dr. Chiou, Lester Hansel'] },
  { c: 3, d: 'Notarized proof of Employment/appointment', n: '', p: ['Dr. Bolong, Lexie', 'Dr. Baylon, Wayne', 'Dr. Chiou, Lester Hansel'] },
  { c: 4, d: "Diploma/Certificate of at least nine (9) units towards Master's Degree in nursing", n: '', p: ['Balan, Elena'] },
  { c: 4, d: 'Valid BLS training', n: '', p: ['Edrolin, Minda', 'Casino, Jaime', 'Magtajas, Cherilon', 'Ebabacal, April', 'Casino, Khrisna', 'Bonghanoy, Erille', 'Madajoyan, Love Joy', 'Rute, Vic'] },
  { c: 4, d: 'Valid ACLS training for nurses in specialty areas', n: '', p: ['Manlegro, Renimar', 'Casino, Jaime', 'Magtajas, Cherilon', 'Ebabacal, April', 'Casino, Khrisna'] },
  { c: 4, d: 'MCN/EINC trainings for delivery room nurses', n: 'Essential Intrapartum and Newborn Care trainings or related trainings', p: ['Manlegro, Renimar', 'Magtajas, Cherilon'] },
  { c: 4, d: 'Notarized proof of Employment/appointment', n: '', p: ['Magtajas, Cherilon'] }
];

function dohSeedRows_() {
  var rows = [];
  DOH_SEED_GROUPS_.forEach(function(g) {
    g.p.forEach(function(person) {
      rows.push([person, DOH_CATEGORIES_[g.c], g.d, g.n, 'NON COMPLIANCE', '', '', '', '']);
    });
  });
  return rows;
}

function ensureDohSheet_(ss) {
  var sheet = ss.getSheetByName(DOH_SHEET_NAME_);
  if (sheet) return sheet;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sheet = ss.getSheetByName(DOH_SHEET_NAME_);
    if (sheet) return sheet;
    sheet = ss.insertSheet(DOH_SHEET_NAME_);
    var seed = dohSeedRows_();
    var all = [DOH_HEADERS_].concat(seed);
    var range = sheet.getRange(1, 1, all.length, DOH_HEADERS_.length);
    range.setNumberFormats(all.map(function() { return DOH_COL_FORMATS_; }));
    range.setValues(all);
    sheet.setFrozenRows(1);
    return sheet;
  } finally {
    lock.releaseLock();
  }
}

// ----- Admin tab: rename / hide / reorder the main tabs -----
const TAB_SETTINGS_PROP_ = 'TAB_SETTINGS';

function cleanTabSettings_(tabs) {
  var out = {};
  if (!tabs || typeof tabs !== 'object') return out;
  Object.keys(tabs).slice(0, 60).forEach(function (key) {
    if (!/^[a-z]{2,30}$/.test(key) || key === 'admin') return;
    var t = tabs[key] || {};
    var label = String(t.label || '').replace(/\s+/g, ' ').trim().slice(0, 30);
    var hidden = t.hidden === true;
    var hasPos = typeof t.pos === 'number' && t.pos >= 0 && t.pos < 60 && Math.floor(t.pos) === t.pos;
    if (!label && !hidden && !hasPos) return;
    out[key] = { label: label, hidden: hidden };
    if (hasPos) out[key].pos = t.pos;
  });
  return out;
}

function readTabSettings_() {
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(TAB_SETTINGS_PROP_);
    return raw ? cleanTabSettings_(JSON.parse(raw)) : {};
  } catch (e) {
    return {};
  }
}

function getTabSettings_() {
  return { ok: true, tabs: readTabSettings_() };
}

function saveTabSettings_(data) {
  var denied = cnSuperError_(data && data.token);
  if (denied) return denied;
  if (!data.tabs || typeof data.tabs !== 'object') return { ok: false, error: 'Nothing to save' };
  var tabs = cleanTabSettings_(data.tabs);
  PropertiesService.getScriptProperties().setProperty(TAB_SETTINGS_PROP_, JSON.stringify(tabs));
  return { ok: true, tabs: tabs };
}

// Admin can rename a checklist category (ER, Nurse Station, Wardmen ...). Only the name shown changes; the saved data keeps its key.
const DEPT_LABELS_PROP_ = 'DEPT_LABELS';

function cleanDeptLabels_(labels) {
  var out = {};
  if (!labels || typeof labels !== 'object') return out;
  CN_DEPARTMENTS_.forEach(function (d) {
    var label = String(labels[d] || '').replace(/[<>&"'`]/g, '').replace(/\s+/g, ' ').trim().slice(0, 30);
    if (label && label !== d) out[d] = label;
  });
  return out;
}

function readDeptLabels_() {
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(DEPT_LABELS_PROP_);
    return raw ? cleanDeptLabels_(JSON.parse(raw)) : {};
  } catch (e) {
    return {};
  }
}

function saveDeptLabel_(data) {
  if (!data || !cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var dept = (data.department || '').toString();
  if (CN_DEPARTMENTS_.indexOf(dept) === -1) return { ok: false, error: 'Invalid department' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var labels = readDeptLabels_();
    labels[dept] = data.label;
    labels = cleanDeptLabels_(labels);
    PropertiesService.getScriptProperties().setProperty(DEPT_LABELS_PROP_, JSON.stringify(labels));
    return { ok: true, labels: labels };
  } finally {
    lock.releaseLock();
  }
}

// ----- Admin users -----
// The 'Admin' sheet: A = username, B = password, C = role. A row whose role is "Super" is a superuser:
// only a superuser can use the Admin tab (manage tabs, add or remove admin users). Other admins keep
// their access to attendance, payroll, census, PPT, the playbook and the rest.
function adminSheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Admin');
}

function adminRows_(sheet) {
  var n = Math.max(sheet.getLastRow(), 1);
  var v = sheet.getRange(1, 1, n, 3).getValues();
  var out = [];
  for (var i = 0; i < v.length; i++) {
    var user = v[i][0] === '' || v[i][0] === null ? '' : v[i][0].toString().trim();
    out.push({ row: i + 1, user: user, isHeader: i === 0 && user.toLowerCase() === 'username', super: /^super/i.test((v[i][2] || '').toString().trim()), hr: /^hr$/i.test((v[i][2] || '').toString().trim()) });
  }
  return out;
}

function cnIsSuper_(token) {
  if (!cnTokenValid_(token)) return false;
  var user = cnTokenUser_(token);
  var sheet = adminSheet_();
  if (!user || !sheet) return false;
  var rows = adminRows_(sheet);
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].user === user && !rows[i].isHeader) return rows[i].super;
  }
  return false;
}

function cnSuperError_(token) {
  if (!cnTokenValid_(token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  if (!cnIsSuper_(token)) return { ok: false, error: 'Only a superuser can do this.' };
  return null;
}

// Superusers, and users whose role is "HR", can open the HR tab.
function cnIsHr_(token) {
  if (!cnTokenValid_(token)) return false;
  var user = cnTokenUser_(token);
  var sheet = adminSheet_();
  if (!user || !sheet) return false;
  var rows = adminRows_(sheet);
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].user === user && !rows[i].isHeader) return rows[i].super || rows[i].hr;
  }
  return false;
}

function cnHrError_(token) {
  if (!cnTokenValid_(token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  if (!cnIsHr_(token)) return { ok: false, error: 'HR_ONLY' };
  return null;
}

// A superuser gives or takes away access to the HR tab.
function setAdminHr_(data) {
  var denied = cnSuperError_(data && data.token);
  if (denied) return denied;
  var user = (data.username || '').toString().trim();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = adminSheet_();
    var rows = adminRows_(sheet);
    for (var i = 0; i < rows.length; i++) {
      if (rows[i].user !== user || rows[i].isHeader) continue;
      if (rows[i].super) return { ok: false, error: 'A superuser already has HR access.' };
      sheet.getRange(rows[i].row, 3, 1, 1).setValues([[data.hr === true ? 'HR' : '']]);
      SpreadsheetApp.flush();
      return { ok: true, users: adminUserList_(data.token) };
    }
    return { ok: false, error: 'That user was not found.' };
  } finally {
    lock.releaseLock();
  }
}

function adminUserList_(token) {
  var me = cnTokenUser_(token);
  var users = [];
  adminRows_(adminSheet_()).forEach(function (r) {
    if (!r.user || r.isHeader) return;
    users.push({ username: r.user, role: r.super ? 'Superuser' : (r.hr ? 'HR' : 'Admin'), me: r.user === me });
  });
  return users;
}

function listAdminUsers_(data) {
  var denied = cnSuperError_(data && data.token);
  if (denied) return denied;
  return { ok: true, users: adminUserList_(data.token) };
}

function addAdminUser_(data) {
  var denied = cnSuperError_(data && data.token);
  if (denied) return denied;
  var user = (data.username || '').toString().trim();
  var pass = (data.password || '').toString();
  if (!/^[A-Za-z0-9._-]{3,30}$/.test(user) || user.toLowerCase() === 'username') return { ok: false, error: 'Username: 3 to 30 letters or numbers (no spaces).' };
  if (pass.length < 6 || pass.length > 40 || pass !== pass.trim()) return { ok: false, error: 'Password: 6 to 40 characters, no space at the start or end.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = adminSheet_();
    var rows = adminRows_(sheet);
    for (var i = 0; i < rows.length; i++) {
      if (rows[i].user.toLowerCase() === user.toLowerCase()) return { ok: false, error: 'That username already exists.' };
    }
    // reuse the first empty row, otherwise add at the bottom of the username column
    var at = 0;
    for (var k = 1; k < rows.length; k++) {
      if (!rows[k].user) { at = rows[k].row; break; }
    }
    if (!at) at = rows.length + 1;
    var range = sheet.getRange(at, 1, 1, 3);
    range.setNumberFormat('@');
    range.setValues([[user, pass, '']]);
    SpreadsheetApp.flush();
    return { ok: true, users: adminUserList_(data.token) };
  } finally {
    lock.releaseLock();
  }
}

function removeAdminUser_(data) {
  var denied = cnSuperError_(data && data.token);
  if (denied) return denied;
  var user = (data.username || '').toString().trim();
  if (!user) return { ok: false, error: 'Choose a user.' };
  if (user === cnTokenUser_(data.token)) return { ok: false, error: 'You cannot remove yourself.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = adminSheet_();
    var rows = adminRows_(sheet);
    for (var i = 0; i < rows.length; i++) {
      if (rows[i].user !== user || rows[i].isHeader) continue;
      if (rows[i].super) return { ok: false, error: 'A superuser cannot be removed here.' };
      // clear the cells instead of deleting the row, so the HR list beside it keeps its place
      sheet.getRange(rows[i].row, 1, 1, 3).clearContent();
      SpreadsheetApp.flush();
      return { ok: true, users: adminUserList_(data.token) };
    }
    return { ok: false, error: 'That user was not found.' };
  } finally {
    lock.releaseLock();
  }
}

function cnTokenUser_(token) {
  try {
    var payload = Utilities.newBlob(Utilities.base64DecodeWebSafe(token.split('.')[0])).getDataAsString();
    return payload.split('|').slice(1).join('|');
  } catch (e) {
    return '';
  }
}

function getDohFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('DOH_DOC_FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) {}
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    id = props.getProperty('DOH_DOC_FOLDER_ID');
    if (id) {
      try { return DriveApp.getFolderById(id); } catch (e2) {}
    }
    var folder = DriveApp.createFolder('PCH DOH Compliance - Documents');
    props.setProperty('DOH_DOC_FOLDER_ID', folder.getId());
    return folder;
  } finally {
    lock.releaseLock();
  }
}

function dohTouch_(sheet, row, token) {
  var r = sheet.getRange(row, 8, 1, 2);
  r.setNumberFormats([['General', '@']]);
  r.setValues([[new Date(), cnTokenUser_(token)]]);
}

function dohValidRow_(sheet, row) {
  row = parseInt(row, 10);
  return (row >= 2 && row <= sheet.getLastRow()) ? row : 0;
}

function getDohItems_(token) {
  if (!cnTokenValid_(token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var sheet = ensureDohSheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
  var lastRow = sheet.getLastRow();
  var items = [];
  if (lastRow >= 2) {
    var tz = Session.getScriptTimeZone();
    sheet.getRange(2, 1, lastRow - 1, DOH_HEADERS_.length).getValues().forEach(function(r, i) {
      var requirement = r[2] ? r[2].toString().trim() : '';
      if (!requirement) return;
      var status = r[4] ? r[4].toString().trim().toUpperCase() : '';
      var docsRaw = r[6] ? r[6].toString().trim() : '';
      items.push({
        row: i + 2,
        person: r[0] ? r[0].toString().trim() : '',
        category: r[1] ? r[1].toString().trim() : '',
        requirement: requirement,
        dohRemarks: r[3] ? r[3].toString().trim() : '',
        status: status || 'NON COMPLIANCE',
        compliant: status === 'COMPLIANCE',
        remarks: r[5] ? r[5].toString().trim() : '',
        docs: docsRaw ? docsRaw.split(',').map(function(s) { return s.trim(); }).filter(function(s) { return s; }) : [],
        updated: r[7] instanceof Date ? Utilities.formatDate(r[7], tz, 'yyyy-MM-dd HH:mm') : '',
        updatedBy: r[8] ? r[8].toString() : ''
      });
    });
  }
  items.sort(function(a, b) {
    var ca = DOH_CATEGORIES_.indexOf(a.category); if (ca === -1) ca = DOH_CATEGORIES_.length;
    var cb = DOH_CATEGORIES_.indexOf(b.category); if (cb === -1) cb = DOH_CATEGORIES_.length;
    return ca !== cb ? ca - cb : a.row - b.row;
  });
  return { ok: true, items: items, categories: DOH_CATEGORIES_ };
}

function setDohStatus_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var status = (data.status || '').toString();
  if (status !== 'COMPLIANCE' && status !== 'NON COMPLIANCE') return { ok: false, error: 'Invalid status' };
  var sheet = ensureDohSheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
  var row = dohValidRow_(sheet, data.row);
  if (!row) return { ok: false, error: 'Item not found' };
  sheet.getRange(row, 5).setValue(status);
  dohTouch_(sheet, row, data.token);
  return { ok: true };
}

function setDohRemarks_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var sheet = ensureDohSheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
  var row = dohValidRow_(sheet, data.row);
  if (!row) return { ok: false, error: 'Item not found' };
  var cell = sheet.getRange(row, 6);
  cell.setNumberFormat('@');
  cell.setValue((data.remarks || '').toString().trim().slice(0, 1000));
  dohTouch_(sheet, row, data.token);
  return { ok: true };
}

function addDohItem_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var requirement = (data.requirement || '').toString().trim().slice(0, 500);
  if (!requirement) return { ok: false, error: 'Requirement is required' };
  var category = (data.category || '').toString();
  if (DOH_CATEGORIES_.indexOf(category) === -1) return { ok: false, error: 'Invalid category' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = ensureDohSheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
    var range = sheet.getRange(sheet.getLastRow() + 1, 1, 1, DOH_HEADERS_.length);
    range.setNumberFormats([DOH_COL_FORMATS_]);
    range.setValues([[
      (data.person || '').toString().trim().slice(0, 150),
      category,
      requirement,
      (data.dohRemarks || '').toString().trim().slice(0, 500),
      'NON COMPLIANCE',
      '',
      '',
      new Date(),
      cnTokenUser_(data.token)
    ]]);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

function deleteDohItem_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = ensureDohSheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
    var row = dohValidRow_(sheet, data.row);
    if (!row) return { ok: false, error: 'Item not found' };
    sheet.deleteRow(row);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

function uploadDohDocuments_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var files = Array.isArray(data.files) ? data.files.slice(0, 5) : [];
  if (!files.length) return { ok: false, error: 'No files' };
  var sheet = ensureDohSheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
  var row = dohValidRow_(sheet, data.row);
  if (!row) return { ok: false, error: 'Item not found' };
  var folder = getDohFolder_();
  var urls = [];
  for (var i = 0; i < files.length; i++) {
    var f = files[i] || {};
    var mime = (f.mimeType || '').toString();
    if (!/^(image\/(jpeg|png|webp)|application\/pdf)$/.test(mime)) return { ok: false, error: 'Unsupported file type' };
    if (!f.base64 || f.base64.length > 8 * 1024 * 1024) return { ok: false, error: 'File missing or too large' };
    var name = 'DOH_r' + row + '_' + (i + 1) + '_' + (f.fileName || 'doc').toString().replace(/[^A-Za-z0-9._-]/g, '_').slice(0, 60);
    var file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(f.base64), mime, name));
    urls.push(file.getUrl());
  }
  var cell = sheet.getRange(row, 7);
  cell.setNumberFormat('@');
  cell.setValue(urls.join(', '));
  dohTouch_(sheet, row, data.token);
  return { ok: true, docs: urls };
}

var CN_Q_DEFAULTS_ = {
  "ER": [
    "Triage area staffed, triage tags/forms available",
    "Nurse hair is well kept",
    "Bed is well mitered",
    "Oxygen, suction, ambu bag, and laryngoscope working at each bay",
    "Emergency drugs and IV fluids stocked, none expired, ref temp logged",
    "Vital-sign equipment present (BP apparatus, pulse oximeter, thermometer, stethoscope)",
    "Stretchers and wheelchairs available, clean, and functional",
    "Patient charts complete (consent, orders, vitals, nurses' notes)",
    "Patients in bays: ID band on, side rails up, call bell within reach",
    "Infection control: hand-hygiene stations stocked, PPE available, sharps container not overfull, waste segregated",
    "Clean and soiled areas separated; floors dry; exits clear",
    "ER pathway: no blocking, no hindrance, smooth flow",
    "Endorsement done and signed by outgoing/incoming nurse",
    "Kitchen sink is clean"
  ],
  "Nurse Station": [
    "Complete staff on duty; breaks and assignments posted",
    "Census board updated and matches actual patients",
    "Charts in order; no unsigned orders or pending labs/results",
    "Medication cart locked, MAR up to date, no missed or late doses",
    "Narcotics and controlled drugs counted and logbook signed",
    "Ref temperature logged; no food or personal drinks in the med area",
    "Emergency contact numbers, fire plan, and policy references posted and visible",
    "Equipment inventory complete (BP apparatus, pulse oximeters, thermometers, stethoscopes, suction, nebulizers)",
    "Health teaching and medication signatures are signed",
    "Supplies stocked (gloves, syringes, IV sets, dressings); stock requests filed",
    "Endorsement and incident reports complete for the shift",
    "Station clean, organized, and free of clutter"
  ],
  "Room Round": [
    "Wardmen present, in uniform, and assigned per area",
    "Room cleaned: floor, bed, bedside table, window, walls",
    "Linen fresh and bed made; soiled linen removed",
    "Bathroom/CR clean; no leaks; flush, light, and grab bars working",
    "Aircon working and at an acceptable temperature",
    "TV and remote working",
    "Lights, outlets, and call bell working",
    "Oxygen outlet, flowmeter, and humidifier intact; suction working",
    "IV pole, bed rails, and wheels working",
    "Trash bins emptied and correctly segregated (general, infectious, sharps)",
    "Room status matches the board (Occupied / Available / Under Cleaning / For Repair)",
    "Hallways clear; wheelchairs and stretchers parked properly; spills wiped",
    "Defects reported and logged (Aircon / TV / CR / Room)"
  ],
  "Bedside": [
    "Drop factor is correct",
    "Timely change of dressings",
    "Timely transfer of IV site",
    "Timely termination of IV"
  ]
};

var CN_Q_SHEET_NAME_ = 'Chief Nurse Questions';
var CN_Q_HEADERS_ = ['DEPARTMENT', 'ORDER', 'QUESTION', 'CHOICES (first one counts toward the score; separate with |)'];
var CN_Q_MAX_ = 40;
var CN_CHOICE_MIN_ = 2;
var CN_CHOICE_MAX_ = 6;
var CN_CHOICE_LEN_ = 30;
var CN_DEFAULT_CHOICES_ = ['Yes', 'No'];

// Returns a clean list of choices, or null when the list is not usable.
function cnCleanChoices_(list) {
  if (!Array.isArray(list)) return null;
  var out = [];
  var seen = {};
  for (var i = 0; i < list.length; i++) {
    var c = (list[i] === null || list[i] === undefined ? '' : list[i]).toString().replace(/[|\s]+/g, ' ').trim();
    if (!c || c.length > CN_CHOICE_LEN_) return null;
    var key = c.toLowerCase();
    if (seen[key]) return null;
    seen[key] = true;
    out.push(c);
  }
  return (out.length >= CN_CHOICE_MIN_ && out.length <= CN_CHOICE_MAX_) ? out : null;
}

function cnQuestionsFromSheet_(sheet) {
  var q = {};
  var c = {};
  CN_DEPARTMENTS_.forEach(function(d) { q[d] = []; c[d] = []; });
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var rows = [];
    sheet.getRange(2, 1, lastRow - 1, 4).getValues().forEach(function(r, i) {
      var dept = r[0] ? r[0].toString().trim() : '';
      var text = r[2] ? r[2].toString().trim() : '';
      if (CN_DEPARTMENTS_.indexOf(dept) === -1 || !text) return;
      var choices = cnCleanChoices_(r[3] ? r[3].toString().split('|') : []) || CN_DEFAULT_CHOICES_.slice();
      rows.push({ dept: dept, order: Number(r[1]) || 0, i: i, q: text.slice(0, 300), c: choices });
    });
    rows.sort(function(a, b) { return a.dept === b.dept ? (a.order - b.order || a.i - b.i) : 0; });
    rows.forEach(function(r) {
      if (q[r.dept].length < CN_Q_MAX_) { q[r.dept].push(r.q); c[r.dept].push(r.c); }
    });
  }
  CN_DEPARTMENTS_.forEach(function(d) {
    if (q[d].length) return;
    var from = CN_COPY_OF_[d];
    if (from && q[from].length) {
      q[d] = q[from].slice();
      c[d] = c[from].map(function(x) { return x.slice(); });
    } else {
      q[d] = (CN_Q_DEFAULTS_[from || d] || []).slice();
      c[d] = q[d].map(function() { return CN_DEFAULT_CHOICES_.slice(); });
    }
  });
  return { questions: q, choices: c };
}

function cnQuestionsSheet_(ss) {
  var sheet = ss.getSheetByName(CN_Q_SHEET_NAME_);
  if (sheet) return sheet;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sheet = ss.getSheetByName(CN_Q_SHEET_NAME_);
    if (sheet) return sheet;
    sheet = ss.insertSheet(CN_Q_SHEET_NAME_);
    var q = {};
    var c = {};
    CN_DEPARTMENTS_.forEach(function(d) {
      q[d] = (CN_Q_DEFAULTS_[CN_COPY_OF_[d] || d] || []).slice();
      c[d] = q[d].map(function() { return CN_DEFAULT_CHOICES_.slice(); });
    });
    cnWriteQuestions_(sheet, q, c);
    return sheet;
  } finally {
    lock.releaseLock();
  }
}

function cnWriteQuestions_(sheet, q, c) {
  var rows = [CN_Q_HEADERS_];
  CN_DEPARTMENTS_.forEach(function(d) {
    (q[d] || []).forEach(function(text, i) {
      rows.push([d, i + 1, text, ((c[d] && c[d][i]) || CN_DEFAULT_CHOICES_).join(' | ')]);
    });
  });
  sheet.clearContents();
  var range = sheet.getRange(1, 1, rows.length, 4);
  range.setNumberFormats(rows.map(function() { return ['@', 'General', '@', '@']; }));
  range.setValues(rows);
  sheet.setFrozenRows(1);
}

// ----- Playbook daily checklist: a staff column per shift (name), one for admin -----
const PB_SHEET_ = 'Playbook Checks';
const PB_HEADERS_ = ['DATE', 'DEPARTMENT', 'QUESTION', '7AM-3PM NAME', '7AM-3PM TIME', 'ADMIN NAME', 'ADMIN TIME', '3PM-11PM NAME', '3PM-11PM TIME', '11PM-7AM NAME', '11PM-7AM TIME', 'REMARKS'];
// zero-based position of each column's name cell; its time cell follows it
const PB_COLS_ = { s1: 3, s2: 7, s3: 9, admin: 5 };
const PB_TZ_ = 'Asia/Singapore';

function pbSheet_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(PB_SHEET_);
  if (sheet && sheet.getRange(1, PB_HEADERS_.length).getValue() === PB_HEADERS_[PB_HEADERS_.length - 1]) return sheet;
  if (!sheet) sheet = ss.insertSheet(PB_SHEET_);
  sheet.getRange('A:L').setNumberFormat('@');
  sheet.getRange(1, 1, 1, PB_HEADERS_.length).setValues([PB_HEADERS_]);
  sheet.setFrozenRows(1);
  return sheet;
}

function pbDay_(offsetDays) {
  return Utilities.formatDate(new Date(Date.now() + offsetDays * 86400000), PB_TZ_, 'yyyy-MM-dd');
}

function pbText_(v, format) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, PB_TZ_, format);
  return (v === null || v === undefined ? '' : v).toString();
}

function pbItem_(row) {
  var item = { q: pbText_(row[2]), remark: pbText_(row[11]) };
  Object.keys(PB_COLS_).forEach(function(c) {
    item[c] = pbText_(row[PB_COLS_[c]]);
    item[c + 'At'] = pbText_(row[PB_COLS_[c] + 1], 'yyyy-MM-dd HH:mm');
  });
  return item;
}

function pbCheckKey_(data) {
  var date = (data.date || '').toString();
  var dept = (data.department || '').toString();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { error: 'Invalid date' };
  if (CN_DEPARTMENTS_.indexOf(dept) === -1) return { error: 'Invalid department' };
  return { date: date, dept: dept };
}

function getPlaybookChecks_(data) {
  var key = pbCheckKey_(data || {});
  if (key.error) return { ok: false, error: key.error };
  var rows = pbSheet_().getDataRange().getValues();
  var items = [];
  for (var i = 1; i < rows.length; i++) {
    if (pbText_(rows[i][0], 'yyyy-MM-dd') === key.date && pbText_(rows[i][1]) === key.dept) items.push(pbItem_(rows[i]));
  }
  return { ok: true, items: items };
}

// the row that holds the staff name on duty for each shift, one per date and department
const PB_STAFF_ROW_ = '#staff';
const PB_TICK_MARK_ = '✓';

function pbCleanName_(v) {
  return (v || '').toString().replace(/\s+/g, ' ').replace(/^[\s=+\-@']+/, '').trim().slice(0, 60);
}

function pbWriteRow_(sheet, rowNo, key, item) {
  var range = sheet.getRange(rowNo, 1, 1, PB_HEADERS_.length);
  range.setNumberFormat('@');
  var out = [key.date, key.dept, item.q];
  Object.keys(PB_COLS_).forEach(function(c) {
    out[PB_COLS_[c]] = item[c];
    out[PB_COLS_[c] + 1] = item[c + 'At'];
  });
  out[11] = item.remark || '';
  range.setValues([out]);
  SpreadsheetApp.flush();
}

// A remark on one checklist item for one date, shared by the three shifts.
function setPlaybookRemark_(data) {
  data = data || {};
  var key = pbCheckKey_(data);
  if (key.error) return { ok: false, error: key.error };
  var isAdmin = !!data.token && cnTokenValid_(data.token);
  if (key.date > pbDay_(0)) return { ok: false, error: 'That date is in the future' };
  if (!isAdmin && key.date < pbDay_(-1)) return { ok: false, error: 'Staff can only add remarks for today or yesterday' };
  var question = (data.question || '').toString();
  var all = cnQuestionsFromSheet_(cnQuestionsSheet_(SpreadsheetApp.openById(SPREADSHEET_ID)));
  if ((all.questions[key.dept] || []).indexOf(question) === -1) return { ok: false, error: 'That item changed. Please refresh.' };
  var remark = (data.remark || '').toString().replace(/\s+/g, ' ').trim().slice(0, 300);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = pbSheet_();
    var rows = sheet.getDataRange().getValues();
    var at = -1;
    for (var i = 1; i < rows.length; i++) {
      if (pbText_(rows[i][0], 'yyyy-MM-dd') === key.date && pbText_(rows[i][1]) === key.dept && pbText_(rows[i][2]) === question) { at = i; break; }
    }
    var item = pbItem_(at === -1 ? ['', '', question] : rows[at]);
    item.remark = remark;
    pbWriteRow_(sheet, at === -1 ? sheet.getLastRow() + 1 : at + 1, key, item);
    return { ok: true, item: item };
  } finally {
    lock.releaseLock();
  }
}

function setPlaybookStaff_(data) {
  data = data || {};
  var key = pbCheckKey_(data);
  if (key.error) return { ok: false, error: key.error };
  var column = data.column;
  if (['s1', 's2', 's3'].indexOf(column) === -1) return { ok: false, error: 'Invalid shift' };
  var isAdmin = !!data.token && cnTokenValid_(data.token);
  if (key.date > pbDay_(0)) return { ok: false, error: 'That date is in the future' };
  if (!isAdmin && key.date < pbDay_(-1)) return { ok: false, error: 'Staff can only change today or yesterday' };
  var name = pbCleanName_(data.name);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = pbSheet_();
    var rows = sheet.getDataRange().getValues();
    var at = -1;
    for (var i = 1; i < rows.length; i++) {
      if (pbText_(rows[i][0], 'yyyy-MM-dd') === key.date && pbText_(rows[i][1]) === key.dept && pbText_(rows[i][2]) === PB_STAFF_ROW_) { at = i; break; }
    }
    var item = pbItem_(at === -1 ? ['', '', PB_STAFF_ROW_] : rows[at]);
    item[column] = name;
    item[column + 'At'] = name ? Utilities.formatDate(new Date(), PB_TZ_, 'yyyy-MM-dd HH:mm') : '';
    pbWriteRow_(sheet, at === -1 ? sheet.getLastRow() + 1 : at + 1, key, item);
    return { ok: true, item: item };
  } finally {
    lock.releaseLock();
  }
}

function setPlaybookTick_(data) {
  data = data || {};
  var key = pbCheckKey_(data);
  if (key.error) return { ok: false, error: key.error };
  var column = data.column;
  if (!PB_COLS_.hasOwnProperty(column)) return { ok: false, error: 'Please reload the page, then tick again' };
  var isAdmin = !!data.token && cnTokenValid_(data.token);
  if (column === 'admin' && !isAdmin) return { ok: false, error: 'LOGIN_REQUIRED' };
  if (key.date > pbDay_(0)) return { ok: false, error: 'That date is in the future' };
  if (!isAdmin && key.date < pbDay_(-1)) return { ok: false, error: 'Staff can only tick today or yesterday' };
  var checked = data.checked === true;
  var name = '';
  if (checked) {
    name = column === 'admin' ? cnTokenUser_(data.token) : (data.name || '').toString();
    // staff no longer type a name: a tick is kept with a check mark and the time
    name = pbCleanName_(name) || PB_TICK_MARK_;
  }
  var question = (data.question || '').toString();
  var all = cnQuestionsFromSheet_(cnQuestionsSheet_(SpreadsheetApp.openById(SPREADSHEET_ID)));
  var list = all.questions[key.dept] || [];
  if (list.indexOf(question) === -1) return { ok: false, error: 'That item changed. Please refresh.' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = pbSheet_();
    var rows = sheet.getDataRange().getValues();
    var at = -1;
    for (var i = 1; i < rows.length; i++) {
      if (pbText_(rows[i][0], 'yyyy-MM-dd') === key.date && pbText_(rows[i][1]) === key.dept && pbText_(rows[i][2]) === question) { at = i; break; }
    }
    var item = pbItem_(at === -1 ? ['', '', question] : rows[at]);
    // staff may still fill an empty shift box after the admin tick, but not remove a tick the admin has seen
    if (column !== 'admin' && !checked && !isAdmin && item.admin && item[column]) return { ok: false, error: 'Admin already checked this item', item: item };
    // two people ticking the same box: the first name stays
    if (checked && item[column]) return { ok: true, item: item };
    item[column] = name;
    item[column + 'At'] = checked ? Utilities.formatDate(new Date(), PB_TZ_, 'yyyy-MM-dd HH:mm') : '';
    pbWriteRow_(sheet, at === -1 ? sheet.getLastRow() + 1 : at + 1, key, item);
    return { ok: true, item: item };
  } finally {
    lock.releaseLock();
  }
}

// ----- Playbook audit: raw checklist records for a date range (admin only) -----
const PB_AUDIT_DEPTS_ = ['ER', 'ER Wardmen', 'Nurse Station', 'Bedside', 'Station Wardmen'];
const PB_AUDIT_MAX_DAYS_ = 31;

function getPlaybookAudit_(data) {
  if (!data || !cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var from = (data.from || '').toString();
  var to = (data.to || '').toString();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to) || from > to) return { ok: false, error: 'Choose a From date that is not after the To date' };
  if ((Date.parse(to) - Date.parse(from)) / 86400000 >= PB_AUDIT_MAX_DAYS_) return { ok: false, error: 'Choose ' + PB_AUDIT_MAX_DAYS_ + ' days or less' };
  var all = cnQuestionsFromSheet_(cnQuestionsSheet_(SpreadsheetApp.openById(SPREADSHEET_ID)));
  var questions = {};
  PB_AUDIT_DEPTS_.forEach(function(d) { questions[d] = all.questions[d] || []; });
  var rows = pbSheet_().getDataRange().getValues();
  var items = [];
  var start = '';
  for (var i = 1; i < rows.length; i++) {
    var date = pbText_(rows[i][0], 'yyyy-MM-dd');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) continue;
    if (!start || date < start) start = date;
    var dept = pbText_(rows[i][1]);
    if (date < from || date > to || PB_AUDIT_DEPTS_.indexOf(dept) === -1) continue;
    var item = pbItem_(rows[i]);
    item.date = date;
    item.dept = dept;
    items.push(item);
  }
  return { ok: true, depts: PB_AUDIT_DEPTS_, questions: questions, items: items, start: start };
}

function getChiefNurseQuestions_() {
  var sheet = cnQuestionsSheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
  var data = cnQuestionsFromSheet_(sheet);
  return { ok: true, questions: data.questions, choices: data.choices };
}

function saveChiefNurseQuestions_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var dept = (data.department || '').toString();
  if (CN_DEPARTMENTS_.indexOf(dept) === -1) return { ok: false, error: 'Invalid department' };
  var list = data.questions;
  if (!Array.isArray(list) || list.length < 1 || list.length > CN_Q_MAX_) return { ok: false, error: 'A checklist needs 1 to ' + CN_Q_MAX_ + ' questions' };
  var rawChoices = Array.isArray(data.choices) ? data.choices : [];
  var cleanQ = [];
  var cleanC = [];
  for (var i = 0; i < list.length; i++) {
    var q = (list[i] === null || list[i] === undefined ? '' : list[i]).toString().replace(/\s+/g, ' ').trim();
    if (!q) return { ok: false, error: 'Question ' + (i + 1) + ' is empty' };
    if (q.length > 300) return { ok: false, error: 'Question ' + (i + 1) + ' is longer than 300 characters' };
    var ch = cnCleanChoices_(rawChoices[i]);
    if (!ch) return { ok: false, error: 'Question ' + (i + 1) + ' needs ' + CN_CHOICE_MIN_ + ' to ' + CN_CHOICE_MAX_ + ' different choices (up to ' + CN_CHOICE_LEN_ + ' characters each)' };
    cleanQ.push(q);
    cleanC.push(ch);
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = cnQuestionsSheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
    var all = cnQuestionsFromSheet_(sheet);
    all.questions[dept] = cleanQ;
    all.choices[dept] = cleanC;
    cnWriteQuestions_(sheet, all.questions, all.choices);
    return { ok: true, questions: all.questions, choices: all.choices };
  } finally {
    lock.releaseLock();
  }
}

var ATT_STAFF_SHEET_ = 'Attendance Staff';
var ATT_MARKS_SHEET_ = 'Attendance Marks';
var ATT_START_ = '2026-12-01';
// Each attendance period is a whole calendar month; the first one is November 2026.
var ATT_NOV_ = '2026-11-01';
var ATT_MARKS_ = ['', 'P', 'A', 'L', 'R', 'OFF', 'LV'];

function attDayNumber_(key) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(key || '');
  if (!m) return NaN;
  var t = Date.UTC(+m[1], +m[2] - 1, +m[3]);
  var d = new Date(t);
  if (d.getUTCMonth() !== +m[2] - 1 || d.getUTCDate() !== +m[3]) return NaN;
  return Math.round(t / 86400000);
}

function attDateKey_(dayNumber) {
  var d = new Date(dayNumber * 86400000);
  return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
}

// Dates the sheet accepts: from Nov 1, 2026 up to five years after Dec 1, 2026.
function attValidDate_(key) {
  var n = attDayNumber_(key);
  return n >= attDayNumber_(ATT_NOV_) && n < attDayNumber_(ATT_START_) + 366 * 5;
}

function attCleanName_(v) {
  return (v === null || v === undefined ? '' : v).toString().replace(/\s+/g, ' ').trim();
}

function attStaffSheet_(ss) {
  var sheet = ss.getSheetByName(ATT_STAFF_SHEET_);
  if (sheet) return sheet;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sheet = ss.getSheetByName(ATT_STAFF_SHEET_);
    if (sheet) return sheet;
    var names = [];
    var seen = {};
    try {
      getSchedule_().staff.forEach(function(s) {
        var n = attCleanName_(s.name).slice(0, 80);
        if (n && !seen[n.toLowerCase()]) { seen[n.toLowerCase()] = true; names.push(n); }
      });
    } catch (e) {}
    sheet = ss.insertSheet(ATT_STAFF_SHEET_);
    var rows = [['ID', 'NAME']].concat(names.map(function(n) { return [Utilities.getUuid(), n]; }));
    var range = sheet.getRange(1, 1, rows.length, 2);
    range.setNumberFormats(rows.map(function() { return ['@', '@']; }));
    range.setValues(rows);
    sheet.setFrozenRows(1);
    return sheet;
  } finally {
    lock.releaseLock();
  }
}

function attMarksSheet_(ss) {
  var sheet = ss.getSheetByName(ATT_MARKS_SHEET_);
  if (sheet) return sheet;
  sheet = ss.insertSheet(ATT_MARKS_SHEET_);
  sheet.getRange(1, 1, 1, 6).setValues([['DATE', 'STAFF ID', 'NAME', 'MARK', 'UPDATED', 'UPDATED BY']]);
  sheet.setFrozenRows(1);
  return sheet;
}

function attReadStaff_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var out = [];
  sheet.getRange(2, 1, lastRow - 1, 3).getValues().forEach(function(r, i) {
    var id = r[0] ? r[0].toString() : '';
    var name = attCleanName_(r[1]);
    var bio = r[2] ? r[2].toString().split(';').map(attCleanName_).filter(String) : [];
    if (id && name) out.push({ id: id, name: name, bio: bio, row: i + 2 });
  });
  return out;
}

// ----- Shift rules: starts 7:00 AM, 3:00 PM and 11:00 PM, 15 minutes grace -----
var ATT_SHIFT_STARTS_ = [420, 900, 1380];
var ATT_GRACE_ = 15;

// Minutes after (+) or before (-) the shift a time-in belongs to. A punch up to
// 3 hours ahead of a start counts as early for it, otherwise as late for the last one.
function attShiftOffset_(minute) {
  var late = Math.min.apply(null, ATT_SHIFT_STARTS_.map(function(s) { return (minute - s + 1440) % 1440; }));
  var early = Math.min.apply(null, ATT_SHIFT_STARTS_.map(function(s) { return (s - minute + 1440) % 1440; }));
  return early <= 180 && early < late ? -early : late;
}

function attPairScore_(inAt, outAt) {
  var d = outAt - inAt;
  var score = d < 240 || d > 1050 ? -1 : (d < 390 ? 3 : (d <= 630 ? 10 : (d <= 780 ? 7 : 4)));
  if (score < 0) return score;
  return score + (Math.abs(attShiftOffset_(inAt % 1440)) <= 120 ? 3 : 0);
}

// One person's punches ({ 'yyyy-MM-dd': 'HH:mm HH:mm' }) in time order, each with a role:
// 'in', 'out' or 'single' (no partner). The file does not say which punch is in or out,
// so punches are paired into the most plausible shifts, including night shifts that
// end next day.
function attPairPunches_(timesByDate) {
  var all = [];
  Object.keys(timesByDate).forEach(function(date) {
    String(timesByDate[date]).split(' ').forEach(function(t) {
      var m = /^(\d{2}):(\d{2})$/.exec(t);
      if (m) all.push({ date: date, time: t, at: attDayNumber_(date) * 1440 + (+m[1]) * 60 + (+m[2]) });
    });
  });
  all.sort(function(a, b) { return a.at - b.at; });
  // Repeat taps within 30 minutes count once.
  var p = all.filter(function(x, i) { return i === 0 || x.at - all[i - 1].at > 30; });

  var best = [0];
  var paired = [false];
  for (var i = 1; i <= p.length; i++) {
    best[i] = best[i - 1];
    paired[i] = false;
    if (i >= 2) {
      var s = attPairScore_(p[i - 2].at, p[i - 1].at);
      if (s > 0 && best[i - 2] + s > best[i]) { best[i] = best[i - 2] + s; paired[i] = true; }
    }
  }
  var role = [];
  for (var k = p.length; k > 0;) {
    if (paired[k]) { role[k - 1] = 'out'; role[k - 2] = 'in'; k -= 2; }
    else { role[k - 1] = 'single'; k -= 1; }
  }
  return { punches: p, role: role };
}

// The times as shifts: { date: 'in out' } under the date the shift started, so an 11 PM shift shows its
// time-in and the next morning's time-out together. A punch with no partner stays on its own date.
function attShiftTimes_(timesByDate) {
  var pairs = attPairPunches_(timesByDate);
  var p = pairs.punches;
  var out = {};
  p.forEach(function(x, i) {
    if (pairs.role[i] === 'out') return;
    var list = out[x.date] || (out[x.date] = []);
    list.push(x.time);
    if (pairs.role[i] === 'in') list.push(p[i + 1].time);
  });
  Object.keys(out).forEach(function(d) { out[d] = out[d].join(' '); });
  return out;
}

// Shifts with only one time (a time-in and no time-out) -> { date: 'HH:mm' }.
// A night time-in on the newest imported date still has its time-out to come.
function attMissedOut_(timesByDate, lastDate) {
  var shifts = attShiftTimes_(timesByDate);
  var out = {};
  Object.keys(shifts).forEach(function(date) {
    var t = shifts[date].split(' ');
    if (t.length !== 1) return;
    if (date === lastDate && +t[0].slice(0, 2) >= 20) return;
    out[date] = t[0];
  });
  return out;
}

// { date: { 'HH:mm': 'early' | 'grace' | 'late' } } for time-ins only.
function attShiftCheck_(timesByDate) {
  var pairs = attPairPunches_(timesByDate);
  var p = pairs.punches;
  var role = pairs.role;
  var out = {};
  p.forEach(function(x, i) {
    if (role[i] === 'out') return;
    var minute = x.at % 1440;
    var offset = attShiftOffset_(minute);
    if (role[i] === 'single') {
      var next = p[i + 1];
      // A morning punch just before that night's time-in is last night's time-out.
      if (minute < 600 && next && next.date === x.date && next.at % 1440 >= 1200) return;
      // A lone punch hours past a start is more likely a time-out with no time-in.
      if (offset > 120) return;
    }
    (out[x.date] || (out[x.date] = {}))[x.time] = offset <= 0 ? 'early' : (offset <= ATT_GRACE_ ? 'grace' : 'late');
  });
  return out;
}

function attHasLate_(day) {
  return !!day && Object.keys(day).some(function(t) { return day[t] === 'late'; });
}

function getAttendance_(opts) {
  opts = opts || {};
  var start = (opts.start || ATT_START_).toString();
  if (!attValidDate_(start) || start.slice(8) !== '01') start = ATT_START_;
  var days = new Date(Date.UTC(+start.slice(0, 4), +start.slice(5, 7), 0)).getUTCDate();
  var first = attDayNumber_(start);
  var dates = [];
  for (var i = 0; i < days; i++) dates.push(attDateKey_(first + i));

  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var staff = attReadStaff_(attStaffSheet_(ss));
  var byId = {};
  staff.forEach(function(s) { byId[s.id] = { id: s.id, name: s.name, bio: s.bio, marks: {}, times: {}, checks: {}, missed: {}, totalMissed: 0, totalAbsent: 0, totalLate: 0, totalReliever: 0, irCount: 0 }; });

  var marks = ss.getSheetByName(ATT_MARKS_SHEET_);
  if (marks && marks.getLastRow() >= 2) {
    var inPeriod = {};
    dates.forEach(function(d) { inPeriod[d] = true; });
    var rows = marks.getRange(2, 1, marks.getLastRow() - 1, 8).getValues();
    var punches = {};
    rows.forEach(function(r) {
      var id = r[1] ? r[1].toString() : '';
      if (byId[id] && r[6]) (punches[id] || (punches[id] = {}))[formatDateKey_(r[0])] = r[6].toString();
    });
    var checks = {};
    var lastDate = '';
    Object.keys(punches).forEach(function(id) { Object.keys(punches[id]).forEach(function(d) { if (d > lastDate) lastDate = d; }); });
    Object.keys(punches).forEach(function(id) {
      checks[id] = attShiftCheck_(punches[id]);
      // shown by shift: time-in on top, time-out below it
      var shifts = attShiftTimes_(punches[id]);
      Object.keys(shifts).forEach(function(d) {
        if (!inPeriod[d]) return;
        byId[id].times[d] = shifts[d];
        byId[id].checks[d] = checks[id][d] || {};
      });
      var missed = attMissedOut_(punches[id], lastDate);
      Object.keys(missed).forEach(function(d) {
        if (!attValidDate_(d)) return;
        byId[id].totalMissed++;
        if (inPeriod[d]) byId[id].missed[d] = missed[d];
      });
    });
    rows.forEach(function(r) {
      var date = formatDateKey_(r[0]);
      var person = byId[r[1] ? r[1].toString() : ''];
      var mark = r[3] ? r[3].toString().trim().toUpperCase() : '';
      var day = person && checks[person.id] ? checks[person.id][date] : null;
      // A late time-in turns Present into Late unless an admin chose the mark by hand.
      if (mark === 'P' && r[7] !== 'manual' && attHasLate_(day)) mark = 'L';
      if (!person || !mark || ATT_MARKS_.indexOf(mark) === -1 || !attValidDate_(date)) return;
      if (mark === 'A') person.totalAbsent++;
      if (mark === 'L') person.totalLate++;
      if (mark === 'R') person.totalReliever++;
      if (inPeriod[date]) person.marks[date] = mark;
    });
  }

  // The IR counts, like the reports themselves, are sent to a superuser only.
  var irShown = !!opts.token && cnIsSuper_(opts.token);
  if (irShown) {
    var irCounts = irCountsByStaff_(ss, staff);
    Object.keys(irCounts).forEach(function(id) { if (byId[id]) byId[id].irCount = irCounts[id]; });
  }

  var list = staff.map(function(s) { return byId[s.id]; });
  list.sort(function(a, b) { var x = a.name.toLowerCase(), y = b.name.toLowerCase(); return x < y ? -1 : (x > y ? 1 : 0); });
  return { ok: true, start: start, firstDate: ATT_NOV_, periodDays: days, dates: dates, staff: list, irShown: irShown };
}

function saveAttendanceMarks_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var changes = Array.isArray(data.changes) ? data.changes : [];
  if (!changes.length) return { ok: true, count: 0 };
  if (changes.length > 1000) return { ok: false, error: 'Too many changes at once. Save in smaller batches.' };
  for (var i = 0; i < changes.length; i++) {
    var c = changes[i] || {};
    if (!attValidDate_(c.date) || ATT_MARKS_.indexOf((c.mark || '').toString()) === -1 || !c.id) return { ok: false, error: 'Invalid change' };
  }
  var user = cnTokenUser_(data.token);
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var names = {};
    attReadStaff_(attStaffSheet_(ss)).forEach(function(s) { names[s.id] = s.name; });
    var sheet = attMarksSheet_(ss);
    var lastRow = sheet.getLastRow();
    var rowOf = {};
    if (lastRow >= 2) {
      sheet.getRange(2, 1, lastRow - 1, 2).getValues().forEach(function(r, idx) {
        rowOf[formatDateKey_(r[0]) + '|' + r[1]] = idx + 2;
      });
    }
    var added = {};
    var addedKeys = [];
    var saved = 0;
    var skipped = 0;
    var now = new Date();
    changes.forEach(function(c) {
      if (!names[c.id]) { skipped++; return; }
      var key = c.date + '|' + c.id;
      var record = [c.date, c.id, names[c.id], (c.mark || '').toString(), now, user];
      if (rowOf[key]) sheet.getRange(rowOf[key], 8).setValue('manual');
      if (rowOf[key]) {
        var range = sheet.getRange(rowOf[key], 1, 1, 6);
        range.setNumberFormats([['@', '@', '@', '@', 'General', '@']]);
        range.setValues([record]);
      } else if (record[3]) {
        if (!added[key]) addedKeys.push(key);
        added[key] = record;
      } else {
        delete added[key];
      }
      saved++;
    });
    var rows = addedKeys.filter(function(k) { return added[k]; }).map(function(k) { return added[k]; });
    if (rows.length) {
      var first = sheet.getLastRow() + 1;
      var block = sheet.getRange(first, 1, rows.length, 6);
      block.setNumberFormats(rows.map(function() { return ['@', '@', '@', '@', 'General', '@']; }));
      block.setValues(rows);
      sheet.getRange(first, 8, rows.length, 1).setValues(rows.map(function() { return ['manual']; }));
    }
    if (skipped) return { ok: false, error: 'Saved ' + saved + ', but ' + skipped + ' were for staff no longer on the list.' };
    return { ok: true, count: saved };
  } finally {
    lock.releaseLock();
  }
}

// Biometric import: stores the punches (24-hour "HH:mm", the page shows them in
// 12-hour time) and tags the day Present unless a mark was already chosen.
// "links" remembers which biometric name belongs to which person on the list.
function importAttendanceLogs_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var entries = Array.isArray(data.entries) ? data.entries : [];
  var links = Array.isArray(data.links) ? data.links : [];
  if (!entries.length) return { ok: false, error: 'Nothing to import' };
  if (entries.length > 3000) return { ok: false, error: 'The file is too large. Import one period at a time.' };
  for (var i = 0; i < entries.length; i++) {
    var e = entries[i] || {};
    if (!e.id || !attValidDate_(e.date) || !Array.isArray(e.times) || !e.times.length || e.times.length > 12 ||
        !e.times.every(function(t) { return /^([01]\d|2[0-3]):[0-5]\d$/.test(t); })) return { ok: false, error: 'Invalid entry in the file' };
  }
  var user = cnTokenUser_(data.token);
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var staffSheet = attStaffSheet_(ss);
    var people = {};
    attReadStaff_(staffSheet).forEach(function(s) { people[s.id] = s; });

    if (!staffSheet.getRange(1, 3).getValue()) staffSheet.getRange(1, 3).setValue('BIO NAMES');
    links.slice(0, 500).forEach(function(l) {
      var p = people[l && l.id];
      var bio = attCleanName_(l && l.bio).replace(/;/g, ' ').slice(0, 80);
      if (!p || !bio || p.bio.indexOf(bio) !== -1) return;
      p.bio.push(bio);
      var cell = staffSheet.getRange(p.row, 3);
      cell.setNumberFormat('@');
      cell.setValue(p.bio.join(';'));
    });

    var sheet = attMarksSheet_(ss);
    if (!sheet.getRange(1, 7).getValue()) sheet.getRange(1, 7).setValue('TIMES');
    var lastRow = sheet.getLastRow();
    var rowOf = {};
    var rows = [];
    if (lastRow >= 2) {
      rows = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
      rows.forEach(function(r, idx) { rowOf[formatDateKey_(r[0]) + '|' + r[1]] = idx; });
    }
    var added = [];
    var now = new Date();
    var saved = 0;
    var kept = 0;
    entries.forEach(function(e) {
      var p = people[e.id];
      if (!p) return;
      var times = e.times.join(' ');
      var idx = rowOf[e.date + '|' + e.id];
      if (idx === undefined) {
        added.push([e.date, e.id, p.name, 'P', now, user, times]);
      } else {
        var old = rows[idx];
        var mark = old[3] ? old[3].toString() : '';
        if (mark && mark !== 'P') kept++;
        var range = sheet.getRange(idx + 2, 1, 1, 7);
        range.setNumberFormats([['@', '@', '@', '@', 'General', '@', '@']]);
        range.setValues([[e.date, e.id, p.name, mark || 'P', now, user, times]]);
      }
      saved++;
    });
    if (added.length) {
      var block = sheet.getRange(sheet.getLastRow() + 1, 1, added.length, 7);
      block.setNumberFormats(added.map(function() { return ['@', '@', '@', '@', 'General', '@', '@']; }));
      block.setValues(added);
    }
    var late = attApplyLate_(sheet, entries);
    return { ok: true, count: saved, kept: kept, late: late };
  } finally {
    lock.releaseLock();
  }
}

// Writes L into the sheet for imported days with a late time-in. Returns how many.
function attApplyLate_(sheet, entries) {
  var wanted = {};
  entries.forEach(function(e) { wanted[e.date + '|' + e.id] = true; });
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  var rows = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  var punches = {};
  rows.forEach(function(r) {
    if (r[6]) (punches[r[1]] || (punches[r[1]] = {}))[formatDateKey_(r[0])] = r[6].toString();
  });
  var checks = {};
  var count = 0;
  rows.forEach(function(r, i) {
    var date = formatDateKey_(r[0]);
    if (!wanted[date + '|' + r[1]] || r[7] === 'manual' || !punches[r[1]]) return;
    var day = (checks[r[1]] || (checks[r[1]] = attShiftCheck_(punches[r[1]])))[date];
    if (!attHasLate_(day) || (r[3] !== 'P' && r[3] !== 'L')) return;
    if (r[3] === 'P') sheet.getRange(i + 2, 4).setValue('L');
    count++;
  });
  return count;
}

function saveAttendanceStaff_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var action = (data.action || '').toString();
  var name = attCleanName_(data.name);
  if (action === 'add' || action === 'rename') {
    if (!name) return { ok: false, error: 'Enter a name' };
    if (name.length > 80) return { ok: false, error: 'Names must be 80 characters or less' };
  } else if (action !== 'remove') {
    return { ok: false, error: 'Invalid action' };
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = attStaffSheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
    var staff = attReadStaff_(sheet);
    var target = staff.filter(function(s) { return s.id === data.id; })[0];
    if (action !== 'add' && !target) return { ok: false, error: 'That person is no longer on the list' };
    if (action === 'remove') {
      sheet.deleteRow(target.row);
      return { ok: true };
    }
    var clash = staff.some(function(s) { return s.name.toLowerCase() === name.toLowerCase() && s.id !== (target && target.id); });
    if (clash) return { ok: false, error: name + ' is already on the list' };
    var row = target ? target.row : sheet.getLastRow() + 1;
    var range = sheet.getRange(row, 1, 1, 2);
    range.setNumberFormats([['@', '@']]);
    range.setValues([[target ? target.id : Utilities.getUuid(), name]]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

var IR_SHEET_NAME_ = 'Incident Report';
var IR_HEADERS_ = ['Timestamp', 'Date', 'Reported By', 'Reported Individual', 'Subject of the Incident', 'Details of the Incident', 'Employee ID', 'Policy', 'IR NO', 'OFFENSE', 'ACTION', 'FILED BY', 'SERVED ON', 'SERVED BY', 'HR NOTE'];
// An IR is voided this many months after the day it was served.
var IR_VOID_MONTHS_ = 3;

function irToday_() {
  return Utilities.formatDate(new Date(), PB_TZ_, 'yyyy-MM-dd');
}

function irAddMonths_(key, months) {
  var p = key.split('-');
  var y = +p[0], m = +p[1] - 1 + months, d = +p[2];
  var last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
  return new Date(Date.UTC(y, m, Math.min(d, last))).toISOString().slice(0, 10);
}

// '' when the IR has not been served
function irServedKey_(v) {
  if (!v) return '';
  var key = formatDateKey_(v);
  return /^\d{4}-\d{2}-\d{2}$/.test(key) ? key : '';
}

function irWidth_(sheet, wanted) {
  return sheet.getMaxColumns ? Math.min(wanted, sheet.getMaxColumns()) : wanted;
}
var IR_OFFENSES_ = ['1st', '2nd', '3rd', '4th'];

function irSheet_(ss) {
  var sheet = ss.getSheetByName(IR_SHEET_NAME_);
  if (!sheet) {
    sheet = ss.insertSheet(IR_SHEET_NAME_);
    sheet.getRange(1, 1, 1, IR_HEADERS_.length).setValues([IR_HEADERS_]);
    sheet.setFrozenRows(1);
    return sheet;
  }
  if (sheet.getMaxColumns && sheet.getMaxColumns() < IR_HEADERS_.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), IR_HEADERS_.length - sheet.getMaxColumns());
  for (var c = 9; c <= IR_HEADERS_.length; c++) {
    if (!sheet.getRange(1, c).getValue()) sheet.getRange(1, c).setValue(IR_HEADERS_[c - 1]);
  }
  return sheet;
}

function irRead_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var out = [];
  var today = irToday_();
  sheet.getRange(2, 1, lastRow - 1, irWidth_(sheet, IR_HEADERS_.length)).getValues().forEach(function(r) {
    var irNo = r[8] ? r[8].toString() : '';
    if (!irNo) return;
    var s = function(v) { return v === null || v === undefined ? '' : v.toString(); };
    var servedOn = irServedKey_(r[12]);
    var voidOn = servedOn ? irAddMonths_(servedOn, IR_VOID_MONTHS_) : '';
    out.push({
      irNo: irNo,
      servedOn: servedOn,
      servedBy: s(r[13]),
      hrNote: s(r[14]),
      voidOn: voidOn,
      voided: !!voidOn && today >= voidOn,
      staffId: s(r[6]).trim(),
      date: formatDateKey_(r[1]),
      reportedBy: s(r[2]),
      employee: s(r[3]),
      subject: s(r[4]),
      details: s(r[5]),
      policy: s(r[7]),
      offense: s(r[9]),
      action: s(r[10]),
      prepared: r[0] instanceof Date ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') : s(r[0])
    });
  });
  return out;
}

// Number of incident reports per staff id. A report belongs to a person by the staff id saved with it,
// or, for older reports that have none, by the name.
function irCountsByStaff_(ss, staff) {
  var counts = {};
  var sheet = ss.getSheetByName(IR_SHEET_NAME_);
  if (!sheet || sheet.getLastRow() < 2) return counts;
  var byId = {}, byName = {};
  staff.forEach(function(s) {
    byId[s.id] = true;
    var k = s.name.toString().toLowerCase().trim();
    if (!byName[k]) byName[k] = s.id;
  });
  var today = irToday_();
  sheet.getRange(2, 1, sheet.getLastRow() - 1, irWidth_(sheet, 13)).getValues().forEach(function(r) {
    if (!r[8]) return;
    // a voided IR no longer counts against the person
    var servedOn = irServedKey_(r[12]);
    if (servedOn && today >= irAddMonths_(servedOn, IR_VOID_MONTHS_)) return;
    var id = r[6] ? r[6].toString().trim() : '';
    var hit = byId[id] ? id : byName[(r[3] === null || r[3] === undefined ? '' : r[3]).toString().toLowerCase().trim()];
    if (hit) counts[hit] = (counts[hit] || 0) + 1;
  });
  return counts;
}

// ----- HR tab: every IR, whether it was served, and its 3-month countdown (superuser and HR users) -----
function getHrIRs_(token) {
  var denied = cnHrError_(token);
  if (denied) return denied;
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(IR_SHEET_NAME_);
  var items = sheet ? irRead_(sheet) : [];
  items.reverse();
  return { ok: true, today: irToday_(), months: IR_VOID_MONTHS_, items: items };
}

// Marks an IR served (or not served) and saves the HR note.
function updateHrIR_(data) {
  data = data || {};
  var denied = cnHrError_(data.token);
  if (denied) return denied;
  var irNo = (data.irNo || '').toString();
  if (!irNo) return { ok: false, error: 'Choose the IR' };
  var today = irToday_();
  var servedOn = '';
  if (data.served === true) {
    servedOn = (data.servedOn || today).toString();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(servedOn) || isNaN(attDayNumber_(servedOn))) return { ok: false, error: 'Choose the date it was served' };
    if (servedOn > today) return { ok: false, error: 'The served date cannot be in the future' };
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = irSheet_(ss);
    var last = sheet.getLastRow();
    var numbers = last < 2 ? [] : sheet.getRange(2, 9, last - 1, 1).getValues();
    var row = 0;
    for (var i = 0; i < numbers.length; i++) {
      if (String(numbers[i][0]) === irNo) { row = i + 2; break; }
    }
    if (!row) return { ok: false, error: 'That IR was not found. Please refresh.' };
    if (data.served === true || data.served === false) {
      var served = sheet.getRange(row, 13, 1, 2);
      served.setNumberFormats([['@', '@']]);
      served.setValues([[servedOn, servedOn ? cnTokenUser_(data.token) : '']]);
    }
    if (typeof data.note === 'string') {
      var note = sheet.getRange(row, 15, 1, 1);
      note.setNumberFormats([['@']]);
      note.setValues([[data.note.trim().slice(0, 500)]]);
    }
    SpreadsheetApp.flush();
    var item = irRead_(sheet).filter(function(r) { return r.irNo === irNo; })[0];
    return { ok: true, item: item };
  } finally {
    lock.releaseLock();
  }
}

// What an incident report says is for a superuser only (the HR tab is also open to HR users).
function getAttendanceIRs_(token) {
  var denied = cnSuperError_(token);
  if (denied) return denied;
  var sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(IR_SHEET_NAME_);
  if (!sheet) return { ok: true, items: [] };
  var items = irRead_(sheet);
  items.reverse();
  return { ok: true, items: items.slice(0, 200) };
}

function saveAttendanceIR_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var clean = function(v, max) { return (v === null || v === undefined ? '' : v).toString().trim().slice(0, max); };
  var date = clean(data.date, 10);
  if (isNaN(attDayNumber_(date))) return { ok: false, error: 'Choose the date of the incident' };
  var subject = clean(data.subject, 200);
  if (!subject) return { ok: false, error: 'Enter the subject of the incident' };
  var policy = clean(data.policy, 300);
  if (!policy) return { ok: false, error: 'Choose the policy' };
  var details = clean(data.details, 5000);
  if (!details) return { ok: false, error: 'Write the details of the incident' };
  var offense = clean(data.offense, 5);
  if (IR_OFFENSES_.indexOf(offense) === -1) return { ok: false, error: 'Choose the offense level' };
  var action = clean(data.action, 300);
  var reportedBy = clean(data.reportedBy, 100);
  if (!reportedBy) return { ok: false, error: 'Enter who is reporting' };

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var person = attReadStaff_(attStaffSheet_(ss)).filter(function(p) { return p.id === data.staffId; })[0];
    if (!person) return { ok: false, error: 'Choose a name from the attendance list' };
    var sheet = irSheet_(ss);
    var prefix = 'IR-' + date.replace(/-/g, '') + '-';
    var seq = 0;
    irRead_(sheet).forEach(function(r) {
      if (r.irNo.indexOf(prefix) === 0) seq = Math.max(seq, parseInt(r.irNo.slice(prefix.length), 10) || 0);
    });
    var irNo = prefix + ('00' + (seq + 1)).slice(-3);
    var row = sheet.getLastRow() + 1;
    var range = sheet.getRange(row, 1, 1, IR_HEADERS_.length);
    range.setNumberFormats([['General', '@', '@', '@', '@', '@', '@', '@', '@', '@', '@', '@', '@', '@', '@']]);
    range.setValues([[new Date(), date, reportedBy, person.name, subject, details, person.id, policy, irNo, offense, action, cnTokenUser_(data.token), '', '', '']]);
    return { ok: true, irNo: irNo, employee: person.name };
  } finally {
    lock.releaseLock();
  }
}

var PPT_SHEET_NAME_ = 'PPT';
var PPT_HEADERS_ = ['ID', 'TITLE', 'LINK', 'UPDATED', 'UPDATED BY'];
var PPT_MAX_ITEMS_ = 500;

function pptSheet_(ss) {
  var sheet = ss.getSheetByName(PPT_SHEET_NAME_);
  if (sheet) return sheet;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sheet = ss.getSheetByName(PPT_SHEET_NAME_);
    if (sheet) return sheet;
    sheet = ss.insertSheet(PPT_SHEET_NAME_);
    sheet.getRange(1, 1, 1, PPT_HEADERS_.length).setValues([PPT_HEADERS_]);
    sheet.setFrozenRows(1);
    return sheet;
  } finally {
    lock.releaseLock();
  }
}

// Only plain web links are kept; anything else (javascript:, data:, ftp:, ...) is refused.
function pptCleanUrl_(raw) {
  var s = (raw === null || raw === undefined ? '' : raw).toString().trim();
  if (!s || s.length > 2000 || /[\s\u0000-\u001f]/.test(s)) return '';
  if (/^[a-z][a-z0-9+.\-]*:/i.test(s)) return /^https?:\/\/[^\/\s]+/i.test(s) ? s : '';
  s = 'https://' + s.replace(/^\/+/, '');
  return /^https?:\/\/[^\/\s]+\.[^\/\s]+/i.test(s) ? s : '';
}

function pptCleanTitle_(raw) {
  return (raw === null || raw === undefined ? '' : raw).toString().replace(/\s+/g, ' ').trim();
}

function pptSortKey_(title) {
  return title.toLowerCase().replace(/\d+/g, function(n) { return ('0000000000' + n).slice(-10); });
}

function getPptList_() {
  var sheet = pptSheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
  var lastRow = sheet.getLastRow();
  var items = [];
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, 3).getValues().forEach(function(r) {
      var title = pptCleanTitle_(r[1]);
      if (!title) return;
      items.push({ id: r[0] ? r[0].toString() : '', title: title.slice(0, 150), url: pptCleanUrl_(r[2]) });
    });
  }
  items.sort(function(a, b) {
    var ka = pptSortKey_(a.title), kb = pptSortKey_(b.title);
    return ka < kb ? -1 : (ka > kb ? 1 : 0);
  });
  return { ok: true, items: items };
}

function pptFindRow_(sheet, id) {
  id = (id || '').toString();
  if (!id) return 0;
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (ids[i][0] && ids[i][0].toString() === id) return i + 2;
  }
  return 0;
}

function pptStamp_(sheet, row, token) {
  var range = sheet.getRange(row, 4, 1, 2);
  range.setNumberFormats([['General', '@']]);
  range.setValues([[new Date(), cnTokenUser_(token)]]);
}

function addPptItem_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var title = pptCleanTitle_(data.title);
  if (!title) return { ok: false, error: 'Enter a title' };
  if (title.length > 150) return { ok: false, error: 'Titles must be 150 characters or less' };
  var url = pptCleanUrl_(data.url);
  if (!url) return { ok: false, error: 'Enter a valid web link (it must start with http:// or https://)' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = pptSheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
    if (sheet.getLastRow() - 1 >= PPT_MAX_ITEMS_) return { ok: false, error: 'The list is full (' + PPT_MAX_ITEMS_ + ' items)' };
    var row = sheet.getLastRow() + 1;
    var range = sheet.getRange(row, 1, 1, 3);
    range.setNumberFormats([['@', '@', '@']]);
    range.setValues([[Utilities.getUuid(), title, url]]);
    pptStamp_(sheet, row, data.token);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

function updatePptItem_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var title = pptCleanTitle_(data.title);
  if (!title) return { ok: false, error: 'Enter a title' };
  if (title.length > 150) return { ok: false, error: 'Titles must be 150 characters or less' };
  var url = pptCleanUrl_(data.url);
  if (!url) return { ok: false, error: 'Enter a valid web link (it must start with http:// or https://)' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = pptSheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
    var row = pptFindRow_(sheet, data.id);
    if (!row) return { ok: false, error: 'That item no longer exists' };
    var range = sheet.getRange(row, 2, 1, 2);
    range.setNumberFormats([['@', '@']]);
    range.setValues([[title, url]]);
    pptStamp_(sheet, row, data.token);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

function deletePptItem_(data) {
  data = data || {};
  if (!cnTokenValid_(data.token)) return { ok: false, error: 'LOGIN_REQUIRED' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = pptSheet_(SpreadsheetApp.openById(SPREADSHEET_ID));
    var row = pptFindRow_(sheet, data.id);
    if (!row) return { ok: false, error: 'That item no longer exists' };
    sheet.deleteRow(row);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

function getPolicyList_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Policy');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];

  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var colIndex = {};
  headers.forEach(function(h, i) {
    var key = (h || '').toString().trim().toUpperCase();
    if (key) colIndex[key] = i;
  });

  function col(name) {
    return colIndex.hasOwnProperty(name) ? colIndex[name] : -1;
  }

  var dateCol = col('DATE CREATED');
  var memoCol = col('MEMO #');
  var categoryCol = col('CATEGORY');
  var titleCol = col('TITLE');
  var policyCol = col('POLICY');
  var definitionsCol = col('DEFINITIONS');
  var purposeCol = col('PURPOSE ANBD RERPONSIBILITIES');
  if (purposeCol < 0) purposeCol = col('PURPOSE AND RESPONSIBILITIES');
  if (purposeCol < 0) purposeCol = col('PURPOSE');
  var scopeCol = col('SCOPE');
  var scenarioCol = col('SCENARIO');
  var progressionCol = col('PROGRESSION');
  var legalBasisCol = col('LEGAL BASIS');
  var videoCol = col('VIDEO');
  var effectiveDateCol = col('EFFECTIVE DATE');
  var preparedByCol = col('PREPARED BY');
  var approvedByCol = col('APPROVED BY');

  function cellStr(r, c) {
    if (c < 0 || !r[c]) return '';
    var v = r[c];
    if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    return v.toString().trim();
  }

  var values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  var out = [];
  values.forEach(function(r) {
    var date = cellStr(r, dateCol);
    var memo = cellStr(r, memoCol);
    var category = cellStr(r, categoryCol);
    var title = cellStr(r, titleCol);
    var policy = cellStr(r, policyCol);
    var definitions = cellStr(r, definitionsCol);
    var purpose = cellStr(r, purposeCol);
    var scope = cellStr(r, scopeCol);
    var scenario = cellStr(r, scenarioCol);
    var progression = cellStr(r, progressionCol);
    var legalBasis = cellStr(r, legalBasisCol);
    var video = cellStr(r, videoCol);
    var effectiveDate = cellStr(r, effectiveDateCol);
    var preparedBy = cellStr(r, preparedByCol);
    var approvedBy = cellStr(r, approvedByCol);
    if (!date && !memo && !category && !title && !policy && !definitions && !purpose && !scope &&
        !scenario && !progression && !legalBasis && !video && !effectiveDate && !preparedBy && !approvedBy) return;
    out.push({
      date: date, memo: memo, category: category, title: title, policy: policy, definitions: definitions,
      purpose: purpose, scope: scope, scenario: scenario, progression: progression, legalBasis: legalBasis,
      video: video, effectiveDate: effectiveDate, preparedBy: preparedBy, approvedBy: approvedBy
    });
  });
  out.reverse();
  out.sort(function(a, b) {
    if (a.date && b.date) return a.date < b.date ? 1 : (a.date > b.date ? -1 : 0);
    return 0;
  });
  return out;
}

function policyVideoEmailHtml_(url) {
  if (!url) return '';
  var raw = url.toString().trim();
  var yt = raw.match(/(?:youtube\.com\/watch\?v=|youtu\.be\/|youtube\.com\/embed\/)([a-zA-Z0-9_-]+)/);
  if (yt) {
    var thumb = 'https://img.youtube.com/vi/' + yt[1] + '/hqdefault.jpg';
    return '<p><strong>Video:</strong><br><a href="' + raw + '"><img src="' + thumb + '" alt="Video" style="max-width:480px; width:100%; border-radius:8px; display:block;"></a></p>';
  }
  var drive = raw.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (drive) {
    return '<p><strong>Video:</strong><br><a href="' + raw + '" style="display:inline-block; margin-top:6px; padding:10px 18px; background:#0e7490; color:#ffffff; text-decoration:none; border-radius:8px; font-weight:bold;">&#9654; Watch Video</a></p>';
  }
  return '<p><strong>Video:</strong> <a href="' + raw + '">' + raw + '</a></p>';
}

function blastPolicyEmail_(policy) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Register');
  if (!sheet) throw new Error('Register sheet not found');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { sent: false, reason: 'No recipients found in Register.' };

  var emailValues = sheet.getRange(2, 9, lastRow - 1, 1).getValues();
  var recipients = [];
  emailValues.forEach(function(r) {
    var email = r[0] ? r[0].toString().trim() : '';
    if (email && email.indexOf('@') > -1) recipients.push(email);
  });

  if (recipients.length === 0) return { sent: false, reason: 'No recipients found in Register.' };

  var subject = 'Policy Update: ' + (policy.title || policy.memo || 'New Policy');
  var body = '<h2>' + (policy.title || '') + '</h2>';
  if (policy.memo) body += '<p><strong>Memo #:</strong> ' + policy.memo + '</p>';
  if (policy.category) body += '<p><strong>Category:</strong> ' + policy.category + '</p>';
  if (policy.date) body += '<p><strong>Date Created:</strong> ' + policy.date + '</p>';
  if (policy.policy) body += '<p><strong>Policy:</strong> ' + policy.policy + '</p>';
  if (policy.definitions) body += '<p><strong>Definitions:</strong> ' + policy.definitions + '</p>';
  if (policy.purpose) body += '<p><strong>Purpose and Responsibilities:</strong> ' + policy.purpose + '</p>';
  if (policy.scope) body += '<p><strong>Scope:</strong> ' + policy.scope + '</p>';
  if (policy.scenario) body += '<p><strong>Scenario:</strong> ' + policy.scenario + '</p>';
  if (policy.progression) body += '<p><strong>Progression:</strong> ' + policy.progression + '</p>';
  if (policy.legalBasis) body += '<p><strong>Legal Basis:</strong> ' + policy.legalBasis + '</p>';
  if (policy.video) body += policyVideoEmailHtml_(policy.video);
  if (policy.effectiveDate) body += '<p><strong>Effective Date:</strong> ' + policy.effectiveDate + '</p>';
  if (policy.preparedBy) body += '<p><strong>Prepared by:</strong> ' + policy.preparedBy + '</p>';
  if (policy.approvedBy) body += '<p><strong>Approved by:</strong> ' + policy.approvedBy + '</p>';

  MailApp.sendEmail({
    to: recipients.join(','),
    subject: subject,
    htmlBody: body
  });

  return { sent: true, recipientCount: recipients.length };
}

function getFeedbackCallOuts_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Feedback');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  ensureFeedbackStatusHeader_(sheet);
  var values = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  var out = [];
  values.forEach(function(r, i) {
    var callOut = r[0] ? r[0].toString().trim() : '';
    if (!callOut) return;
    var status = r[3] ? r[3].toString().trim().toUpperCase() : '';
    var compliant = status === 'COMPLIANCE';
    var photosRaw = r[4] ? r[4].toString().trim() : '';
    var resultPhotosRaw = r[5] ? r[5].toString().trim() : '';
    out.push({
      row: i + 2,
      callOut: callOut,
      role: r[1] ? r[1].toString().trim() : '',
      remarks: r[2] ? r[2].toString().trim() : '',
      status: status || 'NON COMPLIANCE',
      compliant: compliant,
      photos: photosRaw ? photosRaw.split(',').map(function(s) { return s.trim(); }).filter(function(s) { return s; }) : [],
      resultPhotos: resultPhotosRaw ? resultPhotosRaw.split(',').map(function(s) { return s.trim(); }).filter(function(s) { return s; }) : []
    });
  });
  var roleOrder = getRoleCategories_();
  function roleIndex(role) {
    var idx = roleOrder.indexOf(role);
    return idx === -1 ? roleOrder.length : idx;
  }
  out.sort(function(a, b) {
    var ri = roleIndex(a.role) - roleIndex(b.role);
    if (ri !== 0) return ri;
    return a.row - b.row;
  });
  return out;
}

function setFeedbackCallOutRole_(row, role) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Feedback');
  sheet.getRange(row, 2).setValue(role);
  return 'success';
}

function setFeedbackCallOutRemarks_(row, remarks) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Feedback');
  sheet.getRange(row, 3).setValue(remarks);
  return 'success';
}

function setFeedbackCallOutStatus_(row, status) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Feedback');
  ensureFeedbackStatusHeader_(sheet);
  sheet.getRange(row, 4).setValue(status);
  return 'success';
}

var CALLOUT_PHOTO_FOLDER_ID_ = '1z0c-8tIW4jEQr5gXK-VzFS0qc3VDCIIu';

function setFeedbackCallOutResultPhoto_(row, photos) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Feedback');
  ensureFeedbackStatusHeader_(sheet);

  var photoList = (photos || []).slice(0, 3);
  var photoUrls = [];
  if (photoList.length > 0) {
    var folder = DriveApp.getFolderById(CALLOUT_PHOTO_FOLDER_ID_);
    photoList.forEach(function(p) {
      if (!p || !p.base64 || !p.fileName) return;
      var decoded = Utilities.base64Decode(p.base64);
      var blob = Utilities.newBlob(decoded, p.mimeType, p.fileName);
      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      photoUrls.push(file.getUrl());
    });
  }

  sheet.getRange(row, 6).setValue(photoUrls.join(', '));
  return 'success';
}

function addFeedbackCallOut_(data) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Feedback');
  ensureFeedbackStatusHeader_(sheet);
  var callOut = (data.callOut || '').toString().trim();
  if (!callOut) return 'error: call out text is required';

  var photos = (data.photos || []).slice(0, 3);
  var photoUrls = [];
  if (photos.length > 0) {
    var folder = DriveApp.getFolderById(CALLOUT_PHOTO_FOLDER_ID_);
    photos.forEach(function(p) {
      if (!p || !p.base64 || !p.fileName) return;
      var decoded = Utilities.base64Decode(p.base64);
      var blob = Utilities.newBlob(decoded, p.mimeType, p.fileName);
      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      photoUrls.push(file.getUrl());
    });
  }

  sheet.appendRow([
    callOut,
    data.role || '',
    data.remarks || '',
    '',
    photoUrls.join(', ')
  ]);
  return 'success';
}

function deleteFeedbackCallOut_(row) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Feedback');
  sheet.deleteRow(row);
  return 'success';
}

function renameFeedbackCallOut_(row, text) {
  var newText = (text || '').toString().trim();
  if (!newText) return 'error: call out text is required';
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Feedback');
  sheet.getRange(row, 1).setValue(newText);
  return 'success';
}

function authenticateAdmin_(username, password) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName('Admin');
  if (!sheet) return false;
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return false;
  var values = sheet.getRange(1, 1, lastRow, 2).getValues();
  var u = (username || '').toString().trim();
  var p = (password || '').toString();
  for (var i = 0; i < values.length; i++) {
    var rowUser = values[i][0] ? values[i][0].toString().trim() : '';
    var rowPass = values[i][1] ? values[i][1].toString() : '';
    if (rowUser && rowUser === u && rowPass === p) return true;
  }
  return false;
}

var PTO_SHEET_NAME_ = 'Request time off';

function ensurePTOSheet_() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sheet = ss.getSheetByName(PTO_SHEET_NAME_);
  if (!sheet) {
    sheet = ss.insertSheet(PTO_SHEET_NAME_);
    sheet.getRange(1, 1, 1, 4).setValues([['Timestamp', 'Name', 'Date Off', 'Status']]);
  }
  return sheet;
}

function submitPTORequest_(data) {
  var sheet = ensurePTOSheet_();
  var dateOff = data.dateOff ? new Date(data.dateOff + 'T00:00:00') : '';
  sheet.appendRow([new Date(), data.name || '', dateOff, 'Pending']);
  return 'success';
}

function getPTORequests_() {
  var sheet = ensurePTOSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    var r = values[i];
    if (!r[1]) continue;
    out.push({
      row: i + 2,
      name: r[1].toString(),
      dateOff: formatDateKey_(r[2]),
      status: r[3] ? r[3].toString() : 'Pending'
    });
  }
  return out;
}

function setPTORequestStatus_(row, status) {
  var sheet = ensurePTOSheet_();
  sheet.getRange(row, 4).setValue(status);
  if (status === 'Approved') {
    var values = sheet.getRange(row, 1, 1, 4).getValues()[0];
    var name = values[1] ? values[1].toString() : '';
    var dateStr = formatDateKey_(values[2]);
    tagScheduleRTO_(name, dateStr);
  }
  return 'success';
}

var MONTH_ABBR_ = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function tagScheduleRTO_(name, dateStr) {
  if (!name || !dateStr) return;
  var parts = dateStr.split('-');
  if (parts.length < 3) return;
  var monthNum = parseInt(parts[1], 10);
  var dayNum = parseInt(parts[2], 10).toString();
  var monthAbbr = MONTH_ABBR_[monthNum - 1];
  var slashFormat = monthNum + '/' + dayNum;
  var abbrFormat = monthAbbr + ' ' + dayNum;

  var sheet = ensureSchedulerSheet_();
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 4) return;

  var header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var dateCol = -1;
  var dayOnlyCol = -1;
  for (var c = 3; c < lastCol - 1; c++) {
    var headerText = cellToText_(header[c]).trim();
    if (!headerText) continue;
    if (headerText === slashFormat || headerText === abbrFormat) { dateCol = c + 1; break; }
    var m = headerText.match(/(\d+)\s*$/);
    if (m && m[1] === dayNum) dayOnlyCol = c + 1;
  }
  if (dateCol === -1) dateCol = dayOnlyCol;
  if (dateCol === -1) return;

  var values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  var targetName = name.trim().toUpperCase();
  for (var r = 0; r < values.length; r++) {
    var rowName = values[r][1] ? values[r][1].toString().trim().toUpperCase() : '';
    if (rowName === targetName) {
      var cellRow = r + 2;
      var existing = cellToText_(sheet.getRange(cellRow, dateCol).getValue());
      var entries = existing ? existing.split(SHIFT_ENTRY_DELIM_) : [];
      if (entries.indexOf('RTO') === -1) entries.push('RTO');
      sheet.getRange(cellRow, dateCol).setValue(entries.filter(function(e) { return e; }).join(SHIFT_ENTRY_DELIM_));
      break;
    }
  }
}

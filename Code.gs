// ============================================================
//  IT TICKETING SYSTEM — Code.gs (Google Apps Script Backend)
//
//  Setup: Project Settings > Script Properties must contain
//  ADMIN_PASSCODE (at least 10 characters). Never write it here.
//
//  Every function except doGet/doPost ends with "_". Apps Script
//  lets web pages call functions without it directly, which would
//  skip the passcode check, so keep the underscore on new ones.
// ============================================================

const SHEET_NAME = "Tickets";
const HEADERS = [
  "Ticket ID", "Date Submitted", "Requester Name", "Department",
  "Email", "Category", "Priority", "Subject", "Description",
  "Status", "Assigned To", "Resolution Notes", "Date Resolved", "Last Updated", "Signature", "Acknowledged By"
];

// What visitors may see. Anything not listed here is sent to admins only.
const PUBLIC_FIELDS = [
  "Ticket ID", "Date Submitted", "Requester Name", "Department",
  "Category", "Priority", "Subject", "Status", "Assigned To",
  "Resolution Notes", "Date Resolved", "Last Updated", "Acknowledged By"
];
const ADMIN_FIELDS = ["Subject", "Status", "Priority", "Assigned To", "Resolution Notes", "Signature", "Acknowledged By"];
const STATUSES     = ["Open", "In Progress", "Resolved", "Closed"];
const PRIORITIES   = ["Low", "Medium", "High", "Critical"];

const MIN_PASSCODE_LENGTH = 10;
const SESSION_SECONDS     = 21600; // 6 hours, the longest Apps Script allows
const MAX_WRONG_PASSCODES = 10;    // per 15 minutes
const MAX_TICKETS         = 30;    // per hour, from everyone together
const MAX_EMAILS          = 5;     // per address, per 6 hours

// ── Entry Points ─────────────────────────────────────────────
// doGet serves the HTML page, or the public actions as JSONP.
// Admin actions are refused here so keys never appear in a URL.
function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};

  if (!params.fn) {
    return HtmlService
      .createHtmlOutputFromFile("index")
      .setTitle("IT Ticketing System")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  var callback = /^[A-Za-z_$][\w$]{0,63}$/.test(params.callback || '') ? params.callback : 'jsonpCb';
  var result = (params.fn === 'getAllTickets' || params.fn === 'submitTicket')
    ? run_(params.fn, params.params, '')
    : fail_('Not allowed. Please refresh the page.', 'AUTH');

  return ContentService
    .createTextOutput(callback + '(' + JSON.stringify(result) + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

// Body: { fn, params, token }
function doPost(e) {
  var result;
  try {
    var payload = JSON.parse(e.postData.contents);
    result = run_(payload.fn, payload.params, payload.token);
  } catch (err) {
    result = fail_('Invalid request.');
  }
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function run_(fn, params, token) {
  try {
    var admin = isAdmin_(token);

    // Open to everyone
    if (fn === 'getAllTickets')     return getAllTickets_(admin);
    if (fn === 'submitTicket')      return submitTicket_(JSON.parse(params));
    if (fn === 'acknowledgeTicket') return acknowledgeTicket_(JSON.parse(params), admin);
    if (fn === 'login')             return login_(params);
    if (fn === 'logout')            return logout_(token);

    // Admins only
    if (fn === 'updateTicket' || fn === 'deleteTicket') {
      if (!admin) return fail_('Admin passcode required.', 'AUTH');
      return fn === 'updateTicket' ? updateTicket_(JSON.parse(params)) : deleteTicket_(params);
    }
    return fail_('Unknown function.');
  } catch (err) {
    console.error(fn + ': ' + (err && err.stack || err));
    return fail_('Something went wrong. Please try again.');
  }
}

function fail_(message, code) {
  return { success: false, error: message, code: code || '' };
}

// ── Admin Sessions ───────────────────────────────────────────
function passcode_() {
  return String(PropertiesService.getScriptProperties().getProperty('ADMIN_PASSCODE') || '').trim();
}

function hash_(text) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8));
}

function login_(given) {
  var passcode = passcode_();
  if (!passcode) return fail_('No admin passcode is set. Add ADMIN_PASSCODE in Apps Script.');
  if (passcode.length < MIN_PASSCODE_LENGTH) return fail_('ADMIN_PASSCODE must be at least ' + MIN_PASSCODE_LENGTH + ' characters. Change it in Apps Script.');

  return locked_(function() {
    if (count_('login', 900) >= MAX_WRONG_PASSCODES) return fail_('Too many wrong tries. Wait 15 minutes and try again.');
    if (hash_(String(given || '').trim()) !== hash_(passcode)) {
      addCount_('login', 900);
      return fail_('Wrong passcode.');
    }
    var token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    // Storing the passcode's hash means changing the passcode ends every session
    CacheService.getScriptCache().put('admin_' + token, hash_(passcode), SESSION_SECONDS);
    return { success: true, token: token };
  });
}

function logout_(token) {
  if (validToken_(token)) CacheService.getScriptCache().remove('admin_' + token);
  return { success: true };
}

function validToken_(token) {
  return typeof token === 'string' && /^[0-9a-f]{64}$/.test(token);
}

function isAdmin_(token) {
  if (!validToken_(token)) return false;
  var saved = CacheService.getScriptCache().get('admin_' + token);
  var passcode = passcode_();
  return !!saved && passcode.length >= MIN_PASSCODE_LENGTH && saved === hash_(passcode);
}

// ── Limits and Locking ───────────────────────────────────────
function countKey_(name, seconds) {
  return 'count_' + name + '_' + Math.floor(Date.now() / 1000 / seconds);
}
function count_(name, seconds) {
  return Number(CacheService.getScriptCache().get(countKey_(name, seconds)) || 0);
}
function addCount_(name, seconds) {
  CacheService.getScriptCache().put(countKey_(name, seconds), String(count_(name, seconds) + 1), seconds);
}

// One change at a time, so two people cannot get the same ticket number
// and a row cannot move while it is being edited.
function locked_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

// ── Helpers ──────────────────────────────────────────────────
function safeStr_(val) {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) return isNaN(val.getTime()) ? '' : dateStr_(val);
  return String(val);
}

function dateStr_(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
}

// Typed text must never run as a spreadsheet formula, which could copy
// the sheet's contents to another site. A leading ' keeps it as text.
function cellText_(val, maxLength) {
  var text = safeStr_(val).substring(0, maxLength);
  return /^[=+\-@']/.test(text.trim()) ? "'" + text : text;
}

function getOrCreateSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);

    var headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setBackground("#1a1a2e");
    headerRange.setFontColor("#ffffff");
    headerRange.setFontWeight("bold");
    headerRange.setFontSize(11);
    sheet.setFrozenRows(1);

    sheet.setColumnWidth(1, 120);
    sheet.setColumnWidth(2, 150);
    sheet.setColumnWidth(8, 200);
    sheet.setColumnWidth(9, 300);
    sheet.setColumnWidth(12, 300);
  }

  return sheet;
}

// Returns { sheet, headers, values, rowNum } or null
function findTicket_(ticketId) {
  var sheet = getOrCreateSheet_();
  var data  = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (safeStr_(data[i][0]) && safeStr_(data[i][0]) === ticketId) {
      return { sheet: sheet, headers: data[0], values: data[i], rowNum: i + 1 };
    }
  }
  return null;
}

function setField_(ticket, field, value) {
  var index = ticket.headers.indexOf(field);
  if (index === -1) {
    // Older sheets lack some columns (such as Signature), so add the heading.
    // Use its usual place, which submitTicket_ relies on, unless that is taken.
    index = HEADERS.indexOf(field);
    if (ticket.headers[index]) index = ticket.headers.length;
    ticket.sheet.getRange(1, index + 1).setValue(field);
    ticket.headers[index] = field;
  }
  ticket.sheet.getRange(ticket.rowNum, index + 1).setValue(value);
}

function generateTicketId_(sheet) {
  var year = new Date().getFullYear();
  var lastRow = sheet.getLastRow();
  var max = 0;
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 1).getValues().forEach(function(row) {
      var match = String(row[0]).match(/-(\d+)$/);
      if (match) max = Math.max(max, parseInt(match[1], 10));
    });
  }
  return "TKT-" + year + "-" + String(max + 1).padStart(4, "0");
}

// ── Get All Tickets ──────────────────────────────────────────
function getAllTickets_(admin) {
  var data = getOrCreateSheet_().getDataRange().getValues();
  var headers = data[0];
  var tickets = data.slice(1).map(function(row) {
    var obj = {};
    headers.forEach(function(h, i) {
      if (admin || PUBLIC_FIELDS.indexOf(h) !== -1) obj[h] = safeStr_(row[i]);
    });
    return obj;
  }).reverse();
  return { success: true, admin: admin, tickets: tickets };
}

// ── Submit New Ticket ────────────────────────────────────────
function submitTicket_(data) {
  var required = ['requesterName', 'department', 'category', 'priority', 'subject', 'description'];
  var complete = required.every(function(k) { return typeof data[k] === 'string' && data[k].trim(); });
  if (!complete) return fail_('Please fill in all required fields.');
  if (PRIORITIES.indexOf(data.priority) === -1) return fail_('Choose a valid priority.');

  var email = String(data.email || '').trim();
  if (email && (email.length > 200 || !/^[^\s@,;<>"]+@[^\s@,;<>"]+\.[^\s@,;<>"]+$/.test(email))) {
    return fail_('Enter a valid email address.');
  }

  var result = locked_(function() {
    if (count_('submit', 3600) >= MAX_TICKETS) return fail_('Too many tickets were submitted this hour. Please contact IT directly.');

    var sheet = getOrCreateSheet_();
    var ticketId = generateTicketId_(sheet);
    var now = dateStr_(new Date());
    sheet.appendRow([
      ticketId, now,
      cellText_(data.requesterName, 100), cellText_(data.department, 100), cellText_(email, 200),
      cellText_(data.category, 100), data.priority, cellText_(data.subject, 200), cellText_(data.description, 5000),
      "Open", "", "", "", now, "", ""
    ]);
    sheet.getRange(sheet.getLastRow(), 1, 1, HEADERS.length).setBackground(
      { Critical: "#ffd6d6", High: "#fff3cd", Medium: "#d6eaff", Low: "#f0fff0" }[data.priority]);
    addCount_('submit', 3600);
    return { success: true, ticketId: ticketId };
  });

  if (result.success && email) sendEmailNotification_(data, email, result.ticketId);
  return result;
}

// ── Acknowledge Ticket ───────────────────────────────────────
// Visitors can sign a ticket once. Only admins can replace a signature.
function acknowledgeTicket_(data, admin) {
  var name = String(data.name || '').trim();
  var signature = String(data.signature || '');
  if (!name) return fail_('Enter your name before signing.');
  // A sheet cell holds at most 50,000 characters
  if (signature.length > 49000 || !/^data:image\/png;base64,[A-Za-z0-9+\/]+=*$/.test(signature)) {
    return fail_('The signature could not be read. Please sign again.');
  }

  return locked_(function() {
    var ticket = findTicket_(data.ticketId);
    if (!ticket) return fail_('Ticket not found.');
    var signedBy = safeStr_(ticket.values[ticket.headers.indexOf("Acknowledged By")]);
    if (signedBy && !admin) return fail_('This ticket has already been signed.', 'AUTH');
    setField_(ticket, "Signature", signature);
    setField_(ticket, "Acknowledged By", cellText_(name, 100));
    return { success: true };
  });
}

// ── Update Ticket (admin) ────────────────────────────────────
function updateTicket_(payload) {
  var updates = payload.updates || {};
  var fields = Object.keys(updates).filter(function(f) { return ADMIN_FIELDS.indexOf(f) !== -1; });
  if (!fields.length) return fail_('Nothing to update.');
  if (fields.indexOf("Status") !== -1 && STATUSES.indexOf(updates["Status"]) === -1) return fail_('Choose a valid status.');
  if (fields.indexOf("Priority") !== -1 && PRIORITIES.indexOf(updates["Priority"]) === -1) return fail_('Choose a valid priority.');

  return locked_(function() {
    var ticket = findTicket_(payload.ticketId);
    if (!ticket) return fail_('Ticket not found.');
    fields.forEach(function(f) { setField_(ticket, f, cellText_(updates[f], 49000)); });

    var now = dateStr_(new Date());
    if (updates["Status"] === "Resolved" || updates["Status"] === "Closed") setField_(ticket, "Date Resolved", now);
    // Don't bump Last Updated for signature-only saves
    var signatureOnly = fields.every(function(f) { return f === "Signature" || f === "Acknowledged By"; });
    if (!signatureOnly) setField_(ticket, "Last Updated", now);
    return { success: true };
  });
}

// ── Delete Ticket (admin) ────────────────────────────────────
function deleteTicket_(ticketId) {
  return locked_(function() {
    var ticket = findTicket_(ticketId);
    if (!ticket) return fail_('Ticket not found.');
    ticket.sheet.deleteRow(ticket.rowNum);
    return { success: true };
  });
}

// ── Email Notification (Optional) ───────────────────────────
function sendEmailNotification_(data, email, ticketId) {
  try {
    var key = 'email_' + hash_(email.toLowerCase());
    if (count_(key, 21600) >= MAX_EMAILS) return;
    addCount_(key, 21600);

    var subject = "[IT Ticket " + ticketId + "] " + data.subject.substring(0, 200);
    var body = "Hello " + data.requesterName.substring(0, 100) + ",\n\n"
      + "Your IT support ticket has been submitted successfully.\n\n"
      + "Ticket ID   : " + ticketId + "\n"
      + "Category    : " + data.category.substring(0, 100) + "\n"
      + "Priority    : " + data.priority + "\n"
      + "Subject     : " + data.subject.substring(0, 200) + "\n"
      + "Description : " + data.description.substring(0, 5000) + "\n"
      + "Status      : Open\n\n"
      + "Our IT team will review your request and get back to you shortly.\n\n"
      + "Thank you,\nIT Support Team";
    MailApp.sendEmail({ to: email, subject: subject, body: body });
  } catch (e) {
    console.error("Email error: " + e.message);
  }
}

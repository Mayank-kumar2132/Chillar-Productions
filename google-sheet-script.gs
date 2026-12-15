// ===== ADDED: welcome email settings =====
var FROM_EMAIL = 'supportchillarproductions@gmail.com';
var FROM_NAME  = 'Chillar Productions';
var SUBJECT    = "Let's start a conversation";
var MAIL_COL   = 14; // column N – shows if the welcome email was sent
var SHEET_TAB  = 'December'; // which tab new leads go into
// ===== END ADDED =====

var HEADERS = [
  'Timestamp', 'Lead ID', 'Status', 'What do you do', 'Looking for', 'Name', 'Contact number',
  'Email', 'Existing channel?', 'Channel link', 'OK with ₹50k/month retainer?', 'Time frame', 'Page'
];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_TAB) || ss.insertSheet(SHEET_TAB);
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
    var p = (e && e.parameter) || {};
    var row = [
      new Date(), clean(p.lead_id), clean(p.status), clean(p.what_do), clean(p.looking_for),
      clean(p.name), p.phone ? "'" + String(p.phone).slice(0, 40) : '', clean(p.email),
      clean(p.has_channel), clean(p.channel_link), clean(p.retainer), clean(p.duration), clean(p.page)
    ];
    var target = 0, last = sheet.getLastRow();
    if (p.lead_id && last > 1) {
      var ids = sheet.getRange(2, 2, last - 1, 1).getValues();
      for (var i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]) === String(p.lead_id)) { target = i + 2; break; }
      }
    }
    if (target) sheet.getRange(target, 1, 1, row.length).setValues([row]);
    else sheet.appendRow(row);

    // ===== ADDED: welcome email (runs only AFTER the lead is saved; can never stop the save) =====
    try {
      if (String(p.status) === 'Submitted') {
        var rowNo = target || sheet.getLastRow();
        sheet.getRange(1, MAIL_COL).setValue('Welcome email').setFontWeight('bold');
        var mailCell = sheet.getRange(rowNo, MAIL_COL);
        if (!mailCell.getValue()) mailCell.setValue(sendWelcome(p.email, p.name));
      }
    } catch (mailErr) {
      // ignore – the lead is already saved above
    }
    // ===== END ADDED =====

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('Chillar form endpoint v3 is working');
}

function clean(v) {
  var s = String(v || '').slice(0, 2000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// ===== ADDED: welcome email functions =====
function sendWelcome(email, name) {
  email = String(email || '').trim();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return 'Not sent – no valid email';
  var first = String(name || '').trim().split(/\s+/)[0] || 'there';
  first = first.charAt(0).toUpperCase() + first.slice(1);

  var text = 'Hi ' + first + ',\n\n' +
    "Good things start with a conversation. Glad we're starting one.\n\n" +
    "We've received your details and look forward to exploring what we can create together.\n\n" +
    'Talk soon,\nTeam Chillar Productions';
  var html = '<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.6;color:#222">' +
    '<p>Hi ' + escapeHtml(first) + ',</p>' +
    '<p>Good things start with a conversation. Glad we&#39;re starting one.</p>' +
    '<p>We&#39;ve received your details and look forward to exploring what we can create together.</p>' +
    '<p>Talk soon,<br>Team Chillar Productions</p></div>';

  var opts = { name: FROM_NAME, htmlBody: html, replyTo: FROM_EMAIL };
  var me = Session.getEffectiveUser().getEmail();
  var canSendAs = me === FROM_EMAIL || GmailApp.getAliases().indexOf(FROM_EMAIL) !== -1;
  if (me !== FROM_EMAIL && canSendAs) opts.from = FROM_EMAIL;

  try {
    GmailApp.sendEmail(email, SUBJECT, text, opts);
    return 'Sent ' + Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM yyyy, HH:mm') +
      (canSendAs ? '' : ' (from ' + me + ', replies go to support)');
  } catch (err) {
    return 'Failed: ' + String(err).slice(0, 200);
  }
}

// Run this once from the editor to test – sends the email to the support inbox
function testWelcomeEmail() {
  Logger.log(sendWelcome(FROM_EMAIL, 'Test'));
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}
// ===== END ADDED =====

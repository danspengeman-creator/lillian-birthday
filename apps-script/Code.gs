// ============================================================
// Lillian's 9th Birthday Party - Google Apps Script Backend
// ============================================================
//
// SETUP INSTRUCTIONS:
//
// 1. Your spreadsheet ID is already set below.
//    Sheet tab must be named "RSVPs" with these headers in row 1:
//      A1: Person/People
//      B1: Going/Not Going
//      C1: Guest Count
//      D1: Timestamp
//      E1: Email
//
// 2. Go to Extensions > Apps Script, paste this file in full.
//
// 3. Deploy > Manage deployments > pencil icon > Version: New version > Deploy.
//    (Editing the existing deployment keeps the same Web App URL.)
//
// 4. SET UP SCHEDULED REMINDERS (do this once):
//    a. Click the clock icon (Triggers) in the left sidebar
//    b. Add trigger 1:
//         Function: sendWeekReminder
//         Event source: Time-driven > Specific date and time
//         Date: June 21, 2026 at 8:00 AM Eastern
//    c. Add trigger 2:
//         Function: sendDayReminder
//         Event source: Time-driven > Specific date and time
//         Date: June 27, 2026 at 8:00 AM Eastern
//
// 5. HOST LOGIN: the "Host login" link at the bottom of the party page uses
//    action=admin. The passcode defaults to 'party'. To change it, set
//    ADMIN_PASSCODE under Project Settings > Script Properties.
//
// ============================================================

const SHEET_ID   = '1E54VM845fYWwFl6sja7YaBCLBsyce-sK2YOQSnLrxMI';
const SHEET_NAME = 'RSVPs';
const FROM_EMAIL = 'danspengeman@gmail.com';
const SENDER_NAME = "Lillian's Birthday Party";

const PARTY_DATE = 'Sunday, June 28th, 2026';
const PARTY_TIME = '11:00 AM to 7:00 PM';
const PARTY_ADDR = '1500 Heritage Court, Wall, NJ 07753';
const MAP_LINK   = 'https://maps.google.com/?q=1500+Heritage+Court+Wall+NJ+07753';
const WISH_LIST  = 'https://spengeman.com/gifts_lillian';
const GCAL_LINK  = 'https://calendar.google.com/calendar/render?action=TEMPLATE&text=Lillian%27s+9th+Birthday+Pool+Party&dates=20260628T150000Z%2F20260629T000000Z&details=Pool+Party!+Ice+Cream+Truck+at+1%3A30PM.+Wishlist%3A+https%3A%2F%2Fspengeman.com%2Fgifts_lillian&location=1500+Heritage+Court%2C+Wall%2C+NJ+07753';

// ============================================================
// WEB APP ENTRY POINT
// ============================================================
function doGet(e) {
  const action = e.parameter.action;
  let result;
  try {
    if (action === 'rsvp')        { result = handleRsvp(e.parameter); }
    else if (action === 'email')  { result = handleEmail(e.parameter.to); }
    else if (action === 'admin')  { result = handleAdmin_(e.parameter); }
    else { result = { success: false, error: 'Unknown action' }; }
  } catch (err) {
    result = { success: false, error: err.message };
  }
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================================
// HOST VIEW (used by the "Host login" link on the party page)
// The passcode defaults to 'party'. To change it, set ADMIN_PASSCODE
// under Project Settings > Script Properties in the Apps Script editor.
// Five wrong tries in a row lock the host view for 10 minutes.
// ============================================================
function handleAdmin_(p) {
  const expected = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSCODE') || 'party';

  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('admin_fails') || 0);
  if (fails >= 5) return { success: false, error: 'Too many wrong tries. Wait 10 minutes and try again.' };

  const given = String(p.passcode || '');
  let diff = given.length === expected.length ? 0 : 1;
  for (let i = 0; i < expected.length; i++) {
    diff |= (given.charCodeAt(i) || 0) ^ expected.charCodeAt(i);
  }
  if (diff !== 0) {
    cache.put('admin_fails', String(fails + 1), 600);
    return { success: false, error: 'Wrong passcode' };
  }
  cache.remove('admin_fails');

  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(SHEET_NAME);
  const rsvps = [];
  if (sheet && sheet.getLastRow() >= 2) {
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const col = {};
    headers.forEach(function(h, i) { col[h.toString().trim()] = i; }); // 0-indexed
    const iNames = col['Person/People']   !== undefined ? col['Person/People']   : 0;
    const iGoing = col['Going/Not Going'] !== undefined ? col['Going/Not Going'] : 1;
    const iCount = col['Guest Count']     !== undefined ? col['Guest Count']     : 2;
    const iTime  = col['Timestamp']       !== undefined ? col['Timestamp']       : 3;
    const iEmail = col['Email']           !== undefined ? col['Email']           : 4;

    sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues().forEach(function(r) {
      const going = String(r[iGoing]).trim();
      if (going !== 'Yes' && going !== 'No') return;
      const ts = r[iTime];
      rsvps.push({
        timestamp: ts instanceof Date ? ts.toISOString() : String(ts || ''),
        names:  String(r[iNames] || ''),
        going:  going,
        guests: going === 'Yes' ? (Number(r[iCount]) || 0) : 0,
        email:  String(r[iEmail] || '')
      });
    });
  }
  return { success: true, rsvps: rsvps };
}

// ============================================================
// RSVP HANDLER
// ============================================================
function handleRsvp(params) {
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

  // Ensure header row exists
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Person/People', 'Going/Not Going', 'Guest Count', 'Timestamp', 'Email']);
    sheet.getRange(1, 1, 1, 5).setFontWeight('bold');
  }

  // Find column positions by header name so order doesn't matter
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const col = {};
  headers.forEach(function(h, i) { col[h.toString().trim()] = i + 1; });

  // Build the new row using named columns
  const newRow = new Array(Math.max(5, sheet.getLastColumn())).fill('');
  newRow[(col['Person/People']    || 1) - 1] = params.names || 'Unknown';
  newRow[(col['Going/Not Going']  || 2) - 1] = params.going || 'Yes';
  newRow[(col['Guest Count']      || 3) - 1] = params.count || '?';
  newRow[(col['Timestamp']        || 4) - 1] = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MM/dd/yyyy hh:mm a');
  newRow[(col['Email']            || 5) - 1] = params.email || '';

  sheet.appendRow(newRow);

  // Color-code the Going cell
  const lastRow   = sheet.getLastRow();
  const goingCol  = col['Going/Not Going'] || 2;
  const goingCell = sheet.getRange(lastRow, goingCol);

  if (params.going === 'Yes') {
    goingCell.setBackground('#d4edda').setFontColor('#155724');
    // Send immediate confirmation email if email provided
    const email = (params.email || '').trim();
    if (email && email.includes('@')) {
      sendEmailTemplate(email, params.names || 'Friend', 'confirmation');
    }
  } else {
    goingCell.setBackground('#f8d7da').setFontColor('#721c24');
  }

  return { success: true };
}

// ============================================================
// STANDALONE EMAIL REMINDER
// ============================================================
function handleEmail(toAddress) {
  if (!toAddress || !toAddress.includes('@')) {
    return { success: false, error: 'Invalid email' };
  }
  sendEmailTemplate(toAddress, 'Friend', 'standalone');
  return { success: true };
}

// ============================================================
// SCHEDULED: 1 WEEK OUT - set trigger for June 21 at 8 AM
// ============================================================
function sendWeekReminder() {
  sendReminderToAllYes('week');
}

// ============================================================
// SCHEDULED: 1 DAY OUT - set trigger for June 27 at 8 AM
// ============================================================
function sendDayReminder() {
  sendReminderToAllYes('day');
}

// ============================================================
// LOOP SHEET AND EMAIL ALL YES RSVPs
// ============================================================
function sendReminderToAllYes(timing) {
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return;

  // Find column positions by header
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const col = {};
  headers.forEach(function(h, i) { col[h.toString().trim()] = i; }); // 0-indexed for array access

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();

  data.forEach(function(row) {
    const name  = row[col['Person/People']   || 0];
    const going = row[col['Going/Not Going'] || 1];
    const email = (row[col['Email']          || 4] || '').toString().trim();

    if (going === 'Yes' && email && email.includes('@')) {
      try {
        sendEmailTemplate(email, name, timing);
        Utilities.sleep(500);
      } catch(err) {
        Logger.log('Failed sending to ' + email + ': ' + err.message);
      }
    }
  });
}

// ============================================================
// EMAIL TEMPLATE ENGINE
// timing: 'confirmation' | 'week' | 'day' | 'standalone'
// ============================================================
function sendEmailTemplate(toAddress, recipientName, timing) {
  const firstName = recipientName.split(/[,&]/)[0].trim();

  let subject, headerBg, headerLine1, headerLine2, bodyIntro, urgencyHtml;

  if (timing === 'confirmation') {
    subject     = "You're in! Lillian's Birthday Party - June 28th";
    headerBg    = '#ff6eb4';
    headerLine1 = "You're on the list!";
    headerLine2 = "We can't wait to celebrate with you.";
    bodyIntro   = 'Hi ' + firstName + '! Your RSVP is confirmed and we are so excited to see you at Lillian\'s 9th birthday party. Here are all the details you need:';
    urgencyHtml = '';
  } else if (timing === 'week') {
    subject     = "One week until Lillian's Birthday Pool Party!";
    headerBg    = '#3ecfcf';
    headerLine1 = "One Week To Go!";
    headerLine2 = "The countdown is on!";
    bodyIntro   = 'Hi ' + firstName + '! Just a friendly reminder that Lillian\'s 9th birthday pool party is ONE WEEK from today. We are getting so excited and cannot wait to see you there. Here are the details one more time:';
    urgencyHtml =
      '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:20px;">' +
        '<tr><td style="background:#e0f5ff;border:2px solid #3ecfcf;border-radius:10px;padding:14px 18px;text-align:center;">' +
          '<div style="font-size:15px;font-weight:bold;color:#0e5f6e;">Only 7 days away! Time to dig out that swimsuit and towel.</div>' +
        '</td></tr>' +
      '</table>';
  } else if (timing === 'day') {
    subject     = "TOMORROW! Lillian's Birthday Pool Party!";
    headerBg    = '#a78bfa';
    headerLine1 = "It's Almost Party Time!";
    headerLine2 = "See you tomorrow!";
    bodyIntro   = 'Hi ' + firstName + '! The big day is TOMORROW and we are absolutely buzzing with excitement! Lillian cannot wait to celebrate with you. Here is everything you need for tomorrow:';
    urgencyHtml =
      '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:20px;">' +
        '<tr><td style="background:#ede9fe;border:2px solid #a78bfa;border-radius:10px;padding:14px 18px;text-align:center;">' +
          '<div style="font-size:15px;font-weight:bold;color:#4c1d95;">Tomorrow, June 28th at 11 AM! Don\'t forget your swimsuit and a towel!</div>' +
        '</td></tr>' +
      '</table>';
  } else {
    subject     = "Party Details - Lillian's 9th Birthday Pool Party";
    headerBg    = '#ff6eb4';
    headerLine1 = "You're Invited!";
    headerLine2 = "Lillian's 9th Birthday Pool Party";
    bodyIntro   = 'Here are all the details for Lillian\'s 9th birthday pool party:';
    urgencyHtml = '';
  }

  const htmlBody =
    '<!DOCTYPE html><html><head><meta charset="UTF-8"></head>' +
    '<body style="margin:0;padding:0;background:#f5f5f5;font-family:Arial,Helvetica,sans-serif;">' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="background:#f5f5f5;padding:20px 0;">' +
      '<tr><td align="center">' +
      '<table width="600" cellpadding="0" cellspacing="0" style="max-width:600px;width:100%;background:#ffffff;border-radius:12px;overflow:hidden;border:1px solid #f0c0d8;">' +

        '<tr><td style="background:' + headerBg + ';padding:36px 32px;text-align:center;">' +
          '<h1 style="color:#ffffff;font-size:30px;margin:0 0 6px;font-family:Georgia,serif;">' + headerLine1 + '</h1>' +
          '<h2 style="color:rgba(255,255,255,0.88);font-size:18px;margin:0;font-weight:normal;font-family:Georgia,serif;">' + headerLine2 + '</h2>' +
        '</td></tr>' +

        '<tr><td style="padding:28px 32px 0;">' +
          '<p style="font-size:15px;color:#2d1a2e;line-height:1.7;margin-bottom:20px;">' + bodyIntro + '</p>' +
          urgencyHtml +

          '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:10px;">' +
            '<tr><td style="background:#fff0f8;border-radius:10px;padding:14px 18px;">' +
              '<div style="font-size:11px;font-weight:bold;color:#c94e8a;text-transform:uppercase;letter-spacing:0.1em;margin-bottom:4px;">Date</div>' +
              '<div style="font-size:16px;color:#2d1a2e;font-weight:bold;">' + PARTY_DATE + '</div>' +
            '</td></tr>' +
          '</table>' +

          '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:10px;">' +
            '<tr><td style="background:#e0f5ff;border-radius:10px;padding:14px 18px;">' +
              '<div style="font-size:11px;font-weight:bold;color:#0e7a7a;text-transform:uppercase;letter-spacing:0.1em;margin-bottom:4px;">Time</div>' +
              '<div style="font-size:16px;color:#2d1a2e;font-weight:bold;">' + PARTY_TIME + '</div>' +
            '</td></tr>' +
          '</table>' +

          '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:10px;">' +
            '<tr><td style="background:#fff5e0;border-radius:10px;padding:14px 18px;">' +
              '<div style="font-size:11px;font-weight:bold;color:#7a5000;text-transform:uppercase;letter-spacing:0.1em;margin-bottom:4px;">Location</div>' +
              '<div style="font-size:16px;color:#2d1a2e;font-weight:bold;margin-bottom:4px;">' + PARTY_ADDR + '</div>' +
              '<a href="' + MAP_LINK + '" style="color:#0e7a7a;font-size:14px;font-weight:bold;text-decoration:none;">Open in Google Maps &rarr;</a>' +
            '</td></tr>' +
          '</table>' +

          '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:10px;">' +
            '<tr><td style="background:#f0fff4;border-radius:10px;padding:14px 18px;">' +
              '<div style="font-size:11px;font-weight:bold;color:#1a6b3a;text-transform:uppercase;letter-spacing:0.1em;margin-bottom:4px;">What to Bring</div>' +
              '<div style="font-size:15px;color:#2d1a2e;font-weight:bold;">Swimsuit, towel, and your best pool party energy!</div>' +
            '</td></tr>' +
          '</table>' +

          '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:20px;">' +
            '<tr><td style="background:#fffbe0;border:2px dashed #e8b800;border-radius:12px;padding:16px 20px;text-align:center;">' +
              '<div style="font-size:13px;font-weight:900;color:#7a5000;text-transform:uppercase;letter-spacing:0.08em;margin-bottom:4px;">Best Day Ever Ice Cream Truck!</div>' +
              '<div style="font-size:14px;color:#a07020;">Rolling up around 1:30 PM. Don\'t miss it!</div>' +
            '</td></tr>' +
          '</table>' +

          '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:20px;">' +
            '<tr><td style="text-align:center;">' +
              '<div style="font-size:13px;font-weight:bold;color:#7a5c7e;margin-bottom:10px;">Add to your calendar:</div>' +
              '<a href="' + GCAL_LINK + '" style="display:inline-block;background:#4285f4;color:#ffffff;padding:12px 28px;border-radius:999px;text-decoration:none;font-size:14px;font-weight:bold;">Add to Google Calendar</a>' +
            '</td></tr>' +
          '</table>' +

          '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:24px;">' +
            '<tr><td style="background:#ede9fe;border-radius:12px;padding:16px 20px;text-align:center;">' +
              '<div style="font-size:15px;font-weight:bold;color:#4c1d95;margin-bottom:6px;">Gift ideas? Lillian has a wish list!</div>' +
              '<a href="' + WISH_LIST + '" style="color:#6d28d9;font-size:14px;font-weight:bold;text-decoration:none;">' + WISH_LIST + ' &rarr;</a>' +
            '</td></tr>' +
          '</table>' +

          '<table width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:24px;">' +
            '<tr><td style="border-top:1px solid #f5c0dc;padding-top:20px;text-align:center;">' +
              '<div style="font-size:13px;color:#7a5c7e;line-height:1.8;">' +
                'Questions? Reach Dan at <a href="mailto:danspengeman@gmail.com" style="color:#c94e8a;">danspengeman@gmail.com</a><br>' +
                'Made with love for Lillian\'s 9th Birthday' +
              '</div>' +
            '</td></tr>' +
          '</table>' +

        '</td></tr>' +
      '</table>' +
      '</td></tr>' +
    '</table>' +
    '</body></html>';

  const plainBody =
    subject + '\n=================================================\n\n' +
    bodyIntro + '\n\n' +
    'Date: ' + PARTY_DATE + '\n' +
    'Time: ' + PARTY_TIME + '\n' +
    'Location: ' + PARTY_ADDR + '\n' +
    'Map: ' + MAP_LINK + '\n\n' +
    'Bring: Swimsuit and a towel!\n\n' +
    'Best Day Ever Ice Cream Truck rolls up around 1:30 PM!\n\n' +
    'Add to Google Calendar:\n' + GCAL_LINK + '\n\n' +
    'Gift ideas for Lillian:\n' + WISH_LIST + '\n\n' +
    'Questions? danspengeman@gmail.com';

  GmailApp.sendEmail(toAddress, subject, plainBody, {
    htmlBody: htmlBody,
    from:     FROM_EMAIL,
    name:     SENDER_NAME
  });
}

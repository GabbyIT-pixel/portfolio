/**
 * Booking service for gabrielmugisha.tech
 * Free, runs on Google Apps Script. It stores every booking in a Google Sheet,
 * refuses a second booking of the same time, creates a Google Calendar event
 * with the visitor as a guest, emails you, and sends the visitor a confirmation.
 *
 * SETUP (about 3 minutes)
 * 1. Go to script.google.com, create a new project and paste this file. The first run creates the
 *    "Portfolio bookings" spreadsheet in your Drive by itself.
 * 3. Click Deploy > New deployment > type "Web app".
 *      Execute as: Me
 *      Who has access: Anyone
 *    Approve the permissions (Sheets, Calendar, Mail) when asked.
 * 4. Copy the Web app URL. In the portfolio code, paste it into:  var BOOKINGS_API='...';
 * 5. If you change this file later, use Deploy > Manage deployments > Edit > New version.
 */

var OWNER_EMAIL = 'mugishagabriel2003@gmail.com';
var SHEET_NAME = 'Bookings';
var KIGALI_OFFSET_HOURS = 2;
var LEAD_MS = 12 * 3600 * 1000; // same 12-hour notice as the page

// Same weekly availability as the page (Kigali time, 24h clock).
function slotsFor(dow) { // 0 = Sunday ... 6 = Saturday
  if (dow === 0) { var a = []; for (var h = 14; h <= 20; h++) { a.push((h < 10 ? '0' : '') + h + ':00'); a.push((h < 10 ? '0' : '') + h + ':30'); } return a; } // Sunday 14:00-20:30
  if (dow >= 1 && dow <= 4) return ['16:00', '16:30', '17:00', '17:30', '18:00', '18:30'];
  if (dow === 5) return ['16:00', '16:30']; // Friday ends 17:00; no calls Friday 17:00 to Saturday 18:00
  return [];
}

function sheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (err) { ss = null; } }
  if (!ss) { // first run: create the "Portfolio bookings" spreadsheet in your Drive
    ss = SpreadsheetApp.create('Portfolio bookings');
    props.setProperty('SHEET_ID', ss.getId());
  }
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.getSheets()[0];
    sh.setName(SHEET_NAME);
    sh.appendRow(['Start (UTC ISO)', 'Topic', 'Minutes', 'Name', 'Email', 'Reason', 'Visitor time zone', 'Created']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Returns the start times that are already taken. Names and emails are never exposed.
function doGet(e) {
  var rows = sheet_().getDataRange().getValues();
  var now = Date.now(), booked = [];
  for (var i = 1; i < rows.length; i++) {
    var t = new Date(rows[i][0]).getTime();
    if (!isNaN(t) && t > now - 24 * 3600 * 1000) booked.push(new Date(t).toISOString());
  }
  return json_({ booked: booked });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000); // only one booking is processed at a time, so two people cannot take the same slot
  } catch (err) {
    return json_({ ok: false, error: 'busy', message: 'The service is busy. Please try again in a moment.' });
  }
  try {
    var d = JSON.parse(e.postData.contents);
    if (d.website) return json_({ ok: true }); // honeypot: bots fill this hidden field

    var name = String(d.name || '').trim().slice(0, 120);
    var email = String(d.email || '').trim().slice(0, 160);
    var msg = String(d.msg || '').trim().slice(0, 1500);
    var minutes = (Number(d.minutes) === 15) ? 15 : 30;
    var topic = String(d.typeLabel || 'Call').slice(0, 80);
    var start = new Date(d.start);
    if (!name || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return json_({ ok: false, error: 'invalid', message: 'Please add your name and a valid email.' });
    if (isNaN(start.getTime()) || start.getTime() < Date.now() + LEAD_MS) return json_({ ok: false, error: 'invalid', message: 'That time is no longer available.' });

    // The time must be one of the real slots (Kigali time).
    var k = new Date(start.getTime() + KIGALI_OFFSET_HOURS * 3600 * 1000);
    var hm = ('0' + k.getUTCHours()).slice(-2) + ':' + ('0' + k.getUTCMinutes()).slice(-2);
    if (slotsFor(k.getUTCDay()).indexOf(hm) < 0) return json_({ ok: false, error: 'invalid', message: 'That is not a bookable time.' });

    var sh = sheet_(), rows = sh.getDataRange().getValues(), key = start.toISOString();
    for (var i = 1; i < rows.length; i++) {
      if (new Date(rows[i][0]).toISOString() === key) return json_({ ok: false, error: 'taken' });
    }
    sh.appendRow([key, topic, minutes, name, email, msg, String(d.tz || ''), new Date().toISOString()]);
    SpreadsheetApp.flush();

    var end = new Date(start.getTime() + minutes * 60000);
    var meet = '', phoneNo = '', phonePin = '';
    var evTitle = topic + ' with ' + name;
    var evDesc = 'Booked through gabrielmugisha.tech\n\nReason: ' + (msg || '(none given)') + '\nEmail: ' + email;
    try {
      // Calendar advanced service: creates the event with a Google Meet link and invites the visitor.
      var ev = Calendar.Events.insert({
        summary: evTitle, description: evDesc,
        start: { dateTime: start.toISOString() }, end: { dateTime: end.toISOString() },
        attendees: [{ email: email, displayName: name }],
        conferenceData: { createRequest: { requestId: Utilities.getUuid(), conferenceSolutionKey: { type: 'hangoutsMeet' } } }
      }, 'primary', { conferenceDataVersion: 1, sendUpdates: 'all' });
      meet = ev.hangoutLink || '';
      var eps = (ev.conferenceData && ev.conferenceData.entryPoints) || [];
      for (var q = 0; q < eps.length; q++) {
        if (eps[q].entryPointType === 'phone' && !phoneNo) { phoneNo = String(eps[q].uri || '').replace('tel:', ''); phonePin = eps[q].pin || ''; }
      }
    } catch (calErr) {
      try { // fallback without a Meet link
        CalendarApp.getDefaultCalendar().createEvent(evTitle, start, end, { description: evDesc, guests: email, sendInvites: true });
      } catch (calErr2) { /* the booking is saved even if the calendar step fails */ }
    }
    var DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
    var MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
    var kigaliWhen = DAYS[k.getUTCDay()] + ' ' + k.getUTCDate() + ' ' + MONTHS[k.getUTCMonth()] + ' ' + k.getUTCFullYear() + ' at ' + hm + ' (Kigali time, CAT)';
    var code = meet ? meet.split('/').pop() : '';
    var meetLine = meet ? ('Meeting link: ' + meet + '\nOn a phone: open the Google Meet app, tap "Join with a code" and type: ' + code +
      (phoneNo ? ('\nOr dial in: ' + phoneNo + (phonePin ? ' (PIN ' + phonePin + '#)' : '')) : '')) : 'Meeting link: (none was created, please reply to arrange one)';
    var dayName = DAYS[k.getUTCDay()].toUpperCase();
    var dayFull = DAYS[k.getUTCDay()], dateLine = k.getUTCDate() + ' ' + MONTHS[k.getUTCMonth()] + ' ' + k.getUTCFullYear();
    var common = { day: dayFull, date: dateLine, time: hm, minutes: minutes, topic: topic, meet: meet, code: code, phone: phoneNo, pin: phonePin };
    // 1. Email to you (reply goes straight to the visitor).
    var ownerHtml = mailHtml_(Object.assign({}, common, {
      heading: 'New booking', intro: esc_(name) + ' booked a call with you.',
      rows: [['Name', esc_(name)], ['Email', '<a href="mailto:' + esc_(email) + '" style="color:#0A0A0A;">' + esc_(email) + '</a>'], ['Topic', esc_(topic)], ['Reason', esc_(msg || 'None given')]],
      action: { label: 'Reply to ' + esc_(name.split(' ')[0]), href: 'mailto:' + email }
    }));
    MailApp.sendEmail(OWNER_EMAIL, 'New booking: ' + dayFull + ' ' + hm + ' - ' + topic + ' with ' + name,
      'DAY: ' + dayName + '\nWhen: ' + kigaliWhen + '\n' + meetLine + '\nDuration: ' + minutes + ' min\nName: ' + name + '\nEmail: ' + email + '\nReason: ' + (msg || '(none given)'),
      { htmlBody: ownerHtml, replyTo: email, name: 'Portfolio bookings' });
    // 2. Confirmation email to the visitor.
    try {
      var visitorHtml = mailHtml_(Object.assign({}, common, {
        heading: 'Your call is booked', intro: 'Hello ' + esc_(name) + ', thank you for booking. Here are your details.',
        rows: [['Topic', esc_(topic)], ['Duration', minutes + ' minutes']],
        note: 'A Google Calendar invitation was also sent to this address. To change the time, just reply to this email.'
      }));
      MailApp.sendEmail(email, 'Your call with Gabriel Mugisha is booked: ' + dayFull + ' ' + hm,
        'Hello ' + name + ',\n\nYour call is booked.\n\nTopic: ' + topic + '\nDay: ' + dayFull + '\nWhen: ' + kigaliWhen + '\n' + meetLine +
        '\n\nA Google Calendar invitation has also been sent to this address. If you need to change the time, just reply to this email.\n\nThank you,\nGabriel Mugisha\nhttps://gabrielmugisha.tech',
        { htmlBody: visitorHtml, replyTo: OWNER_EMAIL, name: 'Gabriel Mugisha' });
    } catch (mailErr) { /* the booking is saved even if this email fails */ }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: 'server', message: 'Something went wrong. Please email ' + OWNER_EMAIL + '.' });
  } finally {
    lock.releaseLock();
  }
}

function esc_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

// Clean black-and-white HTML email (inline styles only, works in Gmail, Outlook and phones).
function mailHtml_(o) {
  var F = 'font-family:Arial,Helvetica,sans-serif;';
  var btn = function (href, label, dark) {
    return '<a href="' + esc_(href) + '" style="display:inline-block;padding:14px 34px;border-radius:26px;font-weight:700;font-size:17px;text-decoration:none;' + F +
      (dark ? 'background:#1A73E8;color:#ffffff;' : 'background:#ffffff;color:#1A73E8;border:1px solid #DADCE0;') + '">' + label + '</a>';
  };
  var rows = '';
  (o.rows || []).forEach(function (r) {
    rows += '<tr><td style="padding:11px 0;border-top:1px solid #E2E2E2;color:#595959;font-size:14px;width:96px;vertical-align:top;">' + r[0] +
      '</td><td style="padding:11px 0;border-top:1px solid #E2E2E2;color:#0A0A0A;font-size:16px;font-weight:600;">' + r[1] + '</td></tr>';
  });
  var join = '';
  if (o.meet) {
    join = '<div style="text-align:center;padding:26px 0 8px;">' + btn(o.meet, 'Join with Google Meet', true) + '</div>' +
      '<div style="text-align:center;color:#595959;font-size:13px;padding-bottom:20px;">On a phone, this button opens the Google Meet app.</div>' +
      '<div style="background:#F1F3F4;border-radius:14px;padding:20px;text-align:center;">' +
      '<div style="color:#595959;font-size:13px;letter-spacing:1px;text-transform:uppercase;padding-bottom:10px;">Meeting code</div>' +
      '<div style="font-family:Consolas,Menlo,monospace;font-size:30px;font-weight:700;letter-spacing:2px;color:#202124;background:#ffffff;border:2px dashed #1A73E8;border-radius:10px;padding:14px 10px;-webkit-user-select:all;user-select:all;">' + esc_(o.code) + '</div>' +
      '<div style="color:#595959;font-size:13px;padding-top:10px;">Press and hold the code to copy it. In the Meet app, tap <b>Join with a code</b> and paste it.</div>' +
      (o.phone ? '<div style="color:#0A0A0A;font-size:15px;padding-top:12px;">Or dial in: <b>' + esc_(o.phone) + '</b>' + (o.pin ? ' &nbsp;PIN <b>' + esc_(o.pin) + '#</b>' : '') + '</div>' : '') +
      '</div>';
  } else {
    join = '<div style="background:#F5F5F5;border-radius:14px;padding:18px;text-align:center;color:#0A0A0A;font-size:15px;margin-top:20px;">The meeting link will be sent separately. Please reply to this email.</div>';
  }
  return '<div style="background:#EDEDED;padding:24px 12px;' + F + '">' +
    '<table role="presentation" align="center" width="100%" style="max-width:560px;margin:0 auto;background:#ffffff;border-radius:18px;border-collapse:separate;"><tr><td style="padding:30px 28px;">' +
    '<div style="font-size:13px;color:#595959;letter-spacing:1px;text-transform:uppercase;">gabrielmugisha.tech</div>' +
    '<div style="font-size:27px;font-weight:800;color:#0A0A0A;padding:6px 0 4px;">' + o.heading + '</div>' +
    '<div style="font-size:16px;color:#595959;padding-bottom:20px;">' + o.intro + '</div>' +
    '<div style="background:#E8F0FE;border-radius:14px;padding:22px;text-align:center;">' +
    '<div style="color:#174EA6;font-size:34px;font-weight:800;letter-spacing:3px;text-transform:uppercase;">' + esc_(o.day) + '</div>' +
    '<div style="color:#3C4043;font-size:18px;padding-top:4px;">' + esc_(o.date) + '</div>' +
    '<div style="color:#202124;font-size:30px;font-weight:700;padding-top:6px;">' + esc_(o.time) + '</div>' +
    '<div style="color:#5F6368;font-size:13px;padding-top:4px;">Kigali time (CAT) &middot; ' + o.minutes + ' minutes</div></div>' +
    join +
    '<table role="presentation" width="100%" style="border-collapse:collapse;margin-top:24px;">' + rows + '</table>' +
    (o.action ? '<div style="text-align:center;padding-top:22px;">' + btn(o.action.href, o.action.label, false) + '</div>' : '') +
    (o.note ? '<div style="color:#595959;font-size:14px;padding-top:22px;border-top:1px solid #E2E2E2;margin-top:22px;">' + o.note + '</div>' : '') +
    '<div style="color:#8A8A8A;font-size:12px;padding-top:22px;text-align:center;">Gabriel Mugisha &middot; Kigali, Rwanda</div>' +
    '</td></tr></table></div>';
}

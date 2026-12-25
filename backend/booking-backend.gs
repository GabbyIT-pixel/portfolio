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
    // 1. Email to you (reply goes straight to the visitor).
    MailApp.sendEmail(OWNER_EMAIL, 'New booking: ' + DAYS[k.getUTCDay()] + ' ' + hm + ' - ' + topic + ' with ' + name,
      'DAY: ' + dayName + '\nWhen: ' + kigaliWhen + '\n' + meetLine + '\nUTC: ' + start.toISOString() +
      '\nDuration: ' + minutes + ' min\nName: ' + name + '\nEmail: ' + email + '\nReason: ' + (msg || '(none given)'),
      { replyTo: email, name: 'Portfolio bookings' });
    // 2. Confirmation email to the visitor.
    try {
      MailApp.sendEmail(email, 'Your call with Gabriel Mugisha is booked',
        'Hello ' + name + ',\n\nYour call is booked.\n\nTopic: ' + topic + '\nDay: ' + DAYS[k.getUTCDay()] + '\nWhen: ' + kigaliWhen + '\n' + meetLine +
        '\n\nA Google Calendar invitation has also been sent to this address. If you need to change the time, just reply to this email.\n\nThank you,\nGabriel Mugisha\nhttps://gabrielmugisha.tech',
        { replyTo: OWNER_EMAIL, name: 'Gabriel Mugisha' });
    } catch (mailErr) { /* the booking is saved even if this email fails */ }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: 'server', message: 'Something went wrong. Please email ' + OWNER_EMAIL + '.' });
  } finally {
    lock.releaseLock();
  }
}

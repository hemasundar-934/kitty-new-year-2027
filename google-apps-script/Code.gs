/**
 * Kitty New Year 2027 — selection acknowledgement endpoint
 *
 * Deploy as a Web App:
 *   Execute as: Me
 *   Who has access: Anyone
 *
 * Then set Script Properties:
 *   NOTIFICATION_EMAIL = your Gmail address
 *
 * The first valid event creates a private Google Sheet automatically.
 */
function doPost(e) {
  try {
    var data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var eventName = String(data.event || '').slice(0, 60);
    var choice = String(data.choice || '').slice(0, 240);
    var page = 'Kitty New Year 2027';

    if (!eventName || !choice) {
      return json_({ ok: false, error: 'Missing event or choice' });
    }

    var props = PropertiesService.getScriptProperties();
    var recipient = props.getProperty('NOTIFICATION_EMAIL');
    if (!recipient) {
      throw new Error('Set NOTIFICATION_EMAIL in Project Settings > Script properties.');
    }

    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      var sheetId = props.getProperty('ACTIVITY_SHEET_ID');
      var ss;
      if (sheetId) {
        ss = SpreadsheetApp.openById(sheetId);
      } else {
        ss = SpreadsheetApp.create('Kitty New Year 2027 — Activity Log');
        var sheet = ss.getSheets()[0];
        sheet.setName('Selections');
        sheet.appendRow(['Received at', 'Activity', 'Kitty selected']);
        sheet.setFrozenRows(1);
        props.setProperty('ACTIVITY_SHEET_ID', ss.getId());
      }

      var log = ss.getSheetByName('Selections') || ss.getSheets()[0];
      var receivedAt = new Date();
      log.appendRow([receivedAt, eventName, choice]);

      var timezone = Session.getScriptTimeZone() || 'Asia/Kolkata';
      var formatted = Utilities.formatDate(receivedAt, timezone, 'dd MMM yyyy, hh:mm:ss a');
      var subject = '💗 Kitty chose: ' + choice;
      var body = [
        'Kitty interacted with her New Year surprise!',
        '',
        'Activity: ' + eventName,
        'Her selection: ' + choice,
        'Received: ' + formatted + ' (' + timezone + ')',
        '',
        'Activity history: ' + ss.getUrl(),
        '',
        '— Kitty New Year 2027'
      ].join('\n');

      MailApp.sendEmail({
        to: recipient,
        subject: subject,
        body: body,
        name: 'Kitty New Year Surprise'
      });
    } finally {
      lock.releaseLock();
    }

    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function doGet() {
  return json_({ ok: true, service: 'Kitty New Year acknowledgement is ready.' });
}

function json_(value) {
  return ContentService
    .createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * LiveActive party RSVP: Google Sheet receiver.
 *
 * Use: open your Google Sheet > Extensions > Apps Script > paste this file > run setup() once
 * > Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 */

var RSVP_SHEET = 'RSVPs';
var HEADERS = ['Submitted (IST)', 'Name', 'Phone', 'Attending', 'Drinks', 'Message'];

/** Run once. Creates the RSVPs and Summary tabs and a secret key. */
function setup() {
  var ss = SpreadsheetApp.getActive();

  var sh = ss.getSheetByName(RSVP_SHEET) || ss.insertSheet(RSVP_SHEET);
  sh.clear();
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  // Plain text for every column so nothing a guest types is ever treated as a formula.
  sh.getRange('A2:F').setNumberFormat('@');
  sh.setColumnWidths(1, 1, 150);
  sh.setColumnWidths(2, 1, 200);
  sh.setColumnWidths(3, 1, 130);
  sh.setColumnWidths(4, 2, 150);
  sh.setColumnWidth(6, 360);

  var sum = ss.getSheetByName('Summary') || ss.insertSheet('Summary');
  sum.clear();
  sum.getRange('A1:B6').setValues([
    ['Summary', ''],
    ['Total responses', '=COUNTA(RSVPs!B2:B)'],
    ['Coming (Yes)', '=COUNTIF(RSVPs!D2:D,"Yes")'],
    ['Not coming (No)', '=COUNTIF(RSVPs!D2:D,"No")'],
    ['Alcoholic drinks', '=COUNTIF(RSVPs!E2:E,"Alcoholic drinks")'],
    ['Non-alcoholic drinks', '=COUNTIF(RSVPs!E2:E,"Non-alcoholic drinks")']
  ]);
  sum.getRange('A1').setFontWeight('bold').setFontSize(14);
  sum.setColumnWidth(1, 200);

  var props = PropertiesService.getScriptProperties();
  var secret = props.getProperty('SECRET');
  if (!secret) {
    secret = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    props.setProperty('SECRET', secret);
  }
  Logger.log('Setup done. Copy this into Vercel as SHEET_WEBHOOK_SECRET:\n' + secret);
}

/** Receives one RSVP from the Vercel function and appends a row. */
function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var secret = PropertiesService.getScriptProperties().getProperty('SECRET');
    if (!secret || data.secret !== secret) return reply({ ok: false, error: 'unauthorized' });

    // One submission is written at a time; anyone else waits their turn (up to 20 seconds).
    var updated = false;
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      var sh = SpreadsheetApp.getActive().getSheetByName(RSVP_SHEET);
      if (!sh) return reply({ ok: false, error: 'run setup() first' });
      var stamp = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM yyyy, HH:mm');
      var row = [
        stamp,
        String(data.name || ''),
        String(data.phone || ''),
        String(data.attending || ''),
        String(data.drinks || ''),
        String(data.message || '')
      ];

      // Same phone number already RSVP'd? Update that row instead of adding a duplicate.
      var key = phoneKey(data.phone);
      var found = 0;
      var last = sh.getLastRow();
      if (key && last >= 2) {
        var phones = sh.getRange(2, 3, last - 1, 1).getValues();
        for (var i = 0; i < phones.length; i++) {
          if (phoneKey(phones[i][0]) === key) { found = i + 2; break; }
        }
      }
      if (found) {
        sh.getRange(found, 1, 1, row.length).setValues([row]);
      } else {
        sh.appendRow(row);
      }
      updated = !!found;
    } finally {
      lock.releaseLock();
    }
    return reply({ ok: true, updated: updated });
  } catch (err) {
    return reply({ ok: false, error: String(err) });
  }
}

/** Last 10 digits of a phone number, so "+91 99677 29871" and "9967729871" match. */
function phoneKey(v) {
  var d = String(v || '').replace(/\D/g, '');
  return d.length > 10 ? d.slice(-10) : d;
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
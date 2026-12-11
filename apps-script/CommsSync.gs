/**
 * Direct-line comms -> CRM sync.
 * Every 10 minutes, reads RingCentral (203/201) and 800.com notification emails in
 * office@benanthony.com - voicemails, missed calls and texts - and adds each one to the
 * CRM sheet once, with caller, line called, market and the message preview.
 * Run setupCommsSync() once from the editor to install the trigger and backfill 30 days.
 */
var COMMS_KEY = 'commsSyncedIds';
var COMMS_QUERY = 'in:anywhere (from:notify@ringcentral.com OR from:service@ringcentral.com OR from:api-no-reply@800.com) ' +
  '(subject:"Voice Message" OR subject:"Missed Call" OR subject:"Text Message" OR subject:"new voicemail") newer_than:30d';

function setupCommsSync() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncComms') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('syncComms').timeBased().everyMinutes(10).create();
  syncComms();
}

function phone_(s) {
  var d = String(s || '').replace(/\D/g, '');
  if (d.length === 11 && d.charAt(0) === '1') d = d.slice(1);
  return d.length === 10 ? d.slice(0, 3) + '-' + d.slice(3, 6) + '-' + d.slice(6) : String(s || '').trim();
}

function line_(body, label) {
  var m = body.match(new RegExp('\\*?' + label + ':\\*?\\s*\\|?\\s*([^|\\n]+)', 'i'));
  return m ? m[1].trim() : '';
}

function market_(to) {
  var d = String(to).replace(/\D/g, '').slice(-10);
  if (d.indexOf('203') === 0) return 'Connecticut';
  if (d.indexOf('201') === 0) return 'New Jersey';
  return '';
}

function parseComm_(msg) {
  var subject = msg.getSubject() || '';
  var body = msg.getPlainBody() || '';
  var is800 = /800\.com/i.test(msg.getFrom());
  var kind = /missed call/i.test(subject) ? 'Missed call'
    : /text message/i.test(subject) ? 'Text'
    : 'Voicemail';

  var from = '', to = '', name = '', preview = '', length = '';
  if (is800) {
    // "You received a new voicemail to +12012852252 from (202) 771-5420"
    var m = subject.match(/to\s+(\+?[\d\-\(\) ]{10,})\s+from\s+(.+)$/i);
    to = m ? m[1] : '';
    from = m ? m[2] : '';
    preview = (line_(body, 'Transcription') || line_(body, 'Transcript') || '').slice(0, 300);
  } else {
    var f = line_(body, 'From');                 // "COOPER,CRISTINA (508) 851-4052"
    var pm = f.match(/(\+?1?[\s\-\.]?\(?\d{3}\)?[\s\-\.]?\d{3}[\s\-\.]?\d{4})/);
    from = pm ? pm[1] : f;
    name = pm ? f.replace(pm[1], '').replace(/[,\s]+$/, '').trim() : '';
    to = line_(body, 'To').replace(/[A-Za-z].*$/, '').trim();   // "(201) 696-4291 Ben Anthony Cooper"
    length = line_(body, 'Length');
    // Text after the "Voicemail Preview" (or text "Message") heading; skip header lines like "*From:*"
    preview = '';
    var pv = body.match(/(?:Voicemail Preview|Text Message|^\s*\*?Message)\s*:?\*?[ \t]*\n?([\s\S]{0,600})/im);
    if (pv) {
      var ls = pv[1].split('\n');
      for (var i = 0; i < ls.length; i++) {
        var t = ls[i].replace(/^[\s\*"|]+|[\s\*"|]+$/g, '');
        if (t && !/^(From|To|Received|Length|Date|Time)\s*:/i.test(t)) { preview = t.slice(0, 300); break; }
      }
    }
    if (!from) {
      var s = subject.match(/from\s+(.+?)\s+on\s+\d/i);
      from = s ? s[1] : '';
    }
  }
  if (name) name = name.split(',').reverse().join(' ').toLowerCase().replace(/\b\w/g, function (c) { return c.toUpperCase(); }).trim();
  var line = is800 ? '800.com' : 'Direct line';
  var notes = ['To ' + phone_(to)];
  if (length) notes.push('Length ' + length);
  return {
    when: msg.getDate(),
    name: name || 'Unknown caller',
    phone: phone_(from),
    market: market_(to),
    reason: preview,
    source: kind + ' (' + line + ')',
    notes: notes.join(' | ')
  };
}

function syncComms() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    var props = PropertiesService.getScriptProperties();
    var done = JSON.parse(props.getProperty(COMMS_KEY) || '[]');
    var sheet = SpreadsheetApp.openById(CRM_ID).getSheets()[0];
    var rows = [];
    GmailApp.search(COMMS_QUERY, 0, 100).forEach(function (thread) {
      thread.getMessages().forEach(function (msg) {
        var id = msg.getId();
        if (done.indexOf(id) !== -1) return;
        var c = parseComm_(msg);
        // Timestamp | Name | Phone | Email | Market | Reason | Source | Appointment | Stage | Notes
        rows.push([c.when, c.name, c.phone, '', c.market, c.reason, c.source, '', 'New', c.notes]);
        done.push(id);
      });
    });
    rows.sort(function (a, b) { return a[0] - b[0]; });
    rows.forEach(function (r) { sheet.appendRow(r); });
    props.setProperty(COMMS_KEY, JSON.stringify(done.slice(-1000)));
    if (rows.length) console.log('Comms sync: added ' + rows.length);
  } finally {
    lock.releaseLock();
  }
}

// One-time repair: rewrite Reason cells that captured an email header (e.g. "*From:* ...").
function repairCommsReasons() {
  var sheet = SpreadsheetApp.openById(CRM_ID).getSheets()[0];
  var data = sheet.getDataRange().getValues();
  var parsed = [];
  GmailApp.search(COMMS_QUERY, 0, 100).forEach(function (t) {
    t.getMessages().forEach(function (m) { parsed.push(parseComm_(m)); });
  });
  var fixed = 0;
  for (var r = 1; r < data.length; r++) {
    if (!/^\s*\*?From/i.test(String(data[r][5]))) continue;
    for (var i = 0; i < parsed.length; i++) {
      var c = parsed[i];
      if (c.phone === data[r][2] && c.source === data[r][6] && c.reason &&
          Math.abs(new Date(c.when) - new Date(data[r][0])) < 300000) {
        sheet.getRange(r + 1, 6).setValue(c.reason); fixed++; break;
      }
    }
  }
  console.log('Repaired ' + fixed + ' row(s)');
}

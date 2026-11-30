/**
 * Friday -> CRM sync.
 * Friday (ElevenLabs phone agent) books calls straight onto the calendar.
 * This copies each new Friday booking into the CRM sheet, once.
 * Run setupFridaySync() once from the editor to install the 15-minute trigger.
 */
var SYNC_KEY = 'fridaySyncedIds';

function setupFridaySync() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncFridayBookings') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('syncFridayBookings').timeBased().everyMinutes(15).create();
  syncFridayBookings();
}

function field_(desc, label) {
  var m = desc.match(new RegExp(label + ':\\s*([^|]+)', 'i'));
  return m ? m[1].trim() : '';
}

function syncFridayBookings() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    var props = PropertiesService.getScriptProperties();
    var done = JSON.parse(props.getProperty(SYNC_KEY) || '[]');
    var now = new Date();
    var from = new Date(now.getTime() - 2 * 86400000);
    var to = new Date(now.getTime() + 90 * 86400000);
    var sheet = SpreadsheetApp.openById(CRM_ID).getSheets()[0];
    var added = 0;

    CalendarApp.getDefaultCalendar().getEvents(from, to).forEach(function (ev) {
      var desc = ev.getDescription() || '';
      if (desc.indexOf('Callback:') !== 0) return;          // Friday bookings only
      var id = ev.getId();
      if (done.indexOf(id) !== -1) return;

      // Title: "Call with <Name> - <Market>"
      var title = ev.getTitle().replace(/^Call with\s+/i, '');
      var dash = title.lastIndexOf(' - ');
      var name = dash > -1 ? title.slice(0, dash) : title;
      var market = dash > -1 ? title.slice(dash + 3) : '';

      // Description: "Callback: X | Email: Y | [Caller type:] Buyer | [Reason:] ..."
      var parts = desc.split('|').map(function (s) { return s.trim(); });
      var type = field_(desc, 'Caller type') || (parts[2] || '').replace(/^.*:\s*/, '');
      var reason = field_(desc, 'Reason') || parts.slice(3).join(' | ');
      var when = Utilities.formatDate(ev.getStartTime(), TZ, "EEEE, MMMM d 'at' h:mm a") + ' ET';

      // Timestamp | Name | Phone | Email | Market | Reason | Source | Appointment | Stage | Notes
      sheet.appendRow([
        ev.getDateCreated(), name, field_(desc, 'Callback'), field_(desc, 'Email'),
        market, type, 'Phone (Friday)', when, 'New', reason
      ]);
      done.push(id);
      added++;
    });

    props.setProperty(SYNC_KEY, JSON.stringify(done.slice(-300)));
    if (added) console.log('Friday sync: added ' + added);
  } finally {
    lock.releaseLock();
  }
}

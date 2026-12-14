/* ════════════════════════════════════════════════════════════════════
   OfficeBreaks.gs — pause reminders during an office break, send staff a
   short season's greeting on its first day, and a "welcome back" email on
   the first working day after it.

   Breaks are made in the web app: Admin → Holidays → 🎄 Office Breaks.
   Each weekday of a break is a row in the holidays table with type 'break'.

   How it works: this file wraps the timed reminder jobs. The triggers keep
   calling the same function names, so no trigger needs changing.
     • On a break day the wrapped reminders do nothing.
     • On the first day of a break, sendMorningClockInReminders sends one
       short season's greeting ("stay safe") to all active staff.
     • On the first working day after a break, sendMorningClockInReminders
       first sends one welcome-back email to all active staff (once per
       break), then sends the normal clock-in reminders.
   Contract, grant, birthday, monthly report and sync jobs are NOT paused,
   so no once-only expiry warning is lost.

   Keep this file LAST in the file list so the jobs it wraps already exist.
   Run testOfficeBreaks() to see what it would do today; it sends nothing.
   ════════════════════════════════════════════════════════════════════ */

var OFFICE_BREAK_PAUSED_JOBS = ['sendMorningClockInReminders', 'checkPendingLeaveReminders'];
var OFFICE_BREAK_TZ = 'Africa/Accra';

function obToday_() {
  return Utilities.formatDate(new Date(), OFFICE_BREAK_TZ, 'yyyy-MM-dd');
}
function obShift_(iso, days) {
  var d = new Date(iso + 'T12:00:00Z');
  d.setUTCDate(d.getUTCDate() + days);
  return d.toISOString().slice(0, 10);
}
function obRows_(r) {
  if (typeof r === 'string') { try { r = JSON.parse(r); } catch (e) { r = []; } }
  return Array.isArray(r) ? r : [];
}

/* All holiday rows (breaks included), cached for this run. */
var OB_HOLS_ = null;
function obHolidays_() {
  if (!OB_HOLS_) OB_HOLS_ = obRows_(sbFetch('holidays', 'select=id,name,date,type,recurring'));
  return OB_HOLS_;
}
/* Fixed Ghana public holidays, in case they are not in the table. */
var OB_FIXED_ = ['01-01', '01-07', '03-06', '05-01', '07-01', '08-04', '09-21', '12-25', '12-26'];

function obBreakOn_(iso) {
  var hit = null;
  obHolidays_().forEach(function (h) {
    if (h.type === 'break' && String(h.date).slice(0, 10) === iso) hit = h;
  });
  return hit;
}
function obIsWorkingDay_(iso) {
  var dow = new Date(iso + 'T12:00:00Z').getUTCDay();
  if (dow === 0 || dow === 6) return false;
  if (OB_FIXED_.indexOf(iso.slice(5)) >= 0) return false;
  return !obHolidays_().some(function (h) {
    var d = String(h.date).slice(0, 10);
    return d === iso || (h.recurring === 'yes' && d.slice(5) === iso.slice(5));
  });
}

/* If today is the first working day after a break, return that break. */
function obBreakJustEnded_() {
  var today = obToday_();
  if (!obIsWorkingDay_(today)) return null;
  for (var i = 1, d = obShift_(today, -1); i <= 10; i++, d = obShift_(d, -1)) {
    var b = obBreakOn_(d);
    if (b) return b;
    if (obIsWorkingDay_(d)) return null; // a normal working day came first
  }
  return null;
}

/* Send one email to all active staff (BCC), once per break and kind. */
function obMailStaff_(brk, kind, subject, text) {
  var group = String(brk.id).split('_')[0];
  var props = PropertiesService.getScriptProperties();
  var key = 'break_' + kind + '_' + group;
  if (props.getProperty(key)) return 0;

  var staff = obRows_(sbFetch('staff', 'select=id,name,email,active'))
    .filter(function (s) { return s.active !== false && /@/.test(s.email || ''); });
  if (!staff.length) return 0;

  var html = '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.6;color:#1f2937">'
    + text.split('\n\n').map(function (p) {
        return '<p>' + p.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/\n/g, '<br>') + '</p>';
      }).join('')
    + '</div>';

  // One email, staff in BCC, sent in batches of 50 to stay within limits.
  var emails = staff.map(function (s) { return s.email.trim(); });
  for (var i = 0; i < emails.length; i += 50) {
    MailApp.sendEmail({
      to: Session.getEffectiveUser().getEmail(),
      bcc: emails.slice(i, i + 50).join(','),
      subject: subject, body: text, htmlBody: html, name: 'THP-Ghana'
    });
  }
  props.setProperty(key, obToday_());
  return emails.length;
}

/* First day of a break: a short season's greeting. */
function sendBreakGreeting_(brk) {
  var name = String(brk.name || 'the break');
  var xmas = /christmas|xmas|festive|holiday|year/i.test(name);
  var subject = xmas ? 'Merry Christmas and a Happy New Year from THP-Ghana' : 'Enjoy ' + name;
  var back = '';
  if (brk.lastDay) {
    back = obShift_(String(brk.lastDay), 1);
    for (var i = 0; i < 10 && !obIsWorkingDay_(back); i++) back = obShift_(back, 1);
  }
  var text = 'Hello team,\n\n'
    + (xmas
      ? 'Merry Christmas! Thank you for all your hard work this year. '
      : 'Thank you for all your hard work. ')
    + 'The office is now on ' + name + ', so there is no need to clock in and no reminders will be sent.'
    + (back ? ' We are back at work on ' + Utilities.formatDate(new Date(back + 'T12:00:00Z'), OFFICE_BREAK_TZ, 'EEEE d MMMM') + '.' : '')
    + '\n\n'
    + 'Rest well, enjoy the time with your family and friends, and please stay safe, especially on the roads.'
    + (xmas ? '\n\nWishing you and your loved ones a joyful season and a happy New Year.' : '')
    + '\n\nTHP-Ghana';
  return obMailStaff_(brk, 'greeting', subject, text);
}

/* First working day after a break: welcome back. */
function sendBreakWelcomeBack_(brk) {
  var name = String(brk.name || 'the break');
  var text = 'Hello team,\n\n'
    + 'Welcome back! We hope you had a restful ' + name + ' and are ready for the days ahead.\n\n'
    + 'Normal working days start again today, so please remember to clock in when you arrive. '
    + 'Daily clock-in and leave reminders are running again from today.\n\n'
    + 'Thank you, and here is to a great season of work together.\n\n'
    + 'THP-Ghana';
  return obMailStaff_(brk, 'welcome', 'Welcome back from ' + name, text);
}

/* The break's first and last weekday off, from its rows. */
function obBreakSpan_(brk) {
  var g = String(brk.id).split('_')[0], first = null, last = null;
  obHolidays_().forEach(function (h) {
    if (h.type !== 'break' || String(h.id).split('_')[0] !== g) return;
    var d = String(h.date).slice(0, 10);
    if (!first || d < first) first = d;
    if (!last || d > last) last = d;
  });
  return { first: first, last: last };
}

/* Wrap the paused jobs. Triggers call these names, so they get the wrapper. */
(function () {
  OFFICE_BREAK_PAUSED_JOBS.forEach(function (fn) {
    var orig = globalThis[fn];
    if (typeof orig !== 'function' || orig._breakAware) return;
    var wrapped = function () {
      OB_HOLS_ = null;
      var today = obToday_();
      var brk = obBreakOn_(today);
      if (brk) {
        console.log(fn + ': skipped, office break "' + brk.name + '" today');
        if (fn === 'sendMorningClockInReminders') {
          try {
            var span = obBreakSpan_(brk);
            if (span.first === today) {
              brk.lastDay = span.last;
              console.log('Break greeting sent to ' + sendBreakGreeting_(brk) + ' staff');
            }
          } catch (e) { console.error('Break greeting failed: ' + e); }
        }
        return;
      }
      if (fn === 'sendMorningClockInReminders') {
        try {
          var ended = obBreakJustEnded_();
          if (ended) console.log('Welcome-back email sent to ' + sendBreakWelcomeBack_(ended) + ' staff');
        } catch (e) { console.error('Welcome-back email failed: ' + e); }
      }
      return orig.apply(this, arguments);
    };
    wrapped._breakAware = true;
    globalThis[fn] = wrapped;
  });
})();

/* Run this from the editor to check: it only logs, it sends nothing. */
function testOfficeBreaks() {
  OB_HOLS_ = null;
  var today = obToday_();
  var breaks = {};
  obHolidays_().forEach(function (h) {
    if (h.type !== 'break') return;
    var g = String(h.id).split('_')[0];
    var b = breaks[g] || (breaks[g] = { name: h.name, first: h.date, last: h.date, days: 0 });
    if (h.date < b.first) b.first = h.date;
    if (h.date > b.last) b.last = h.date;
    b.days++;
  });
  console.log('Today (' + today + '): ' + (obBreakOn_(today) ? 'BREAK, reminders paused' : 'not a break day'));
  console.log('Breaks saved: ' + JSON.stringify(Object.keys(breaks).map(function (k) { return breaks[k]; })));
  var ended = obBreakJustEnded_();
  var tb = obBreakOn_(today);
  console.log('Greeting email today: ' + (tb && obBreakSpan_(tb).first === today ? 'yes, for "' + tb.name + '"' : 'no'));
  console.log('Welcome-back email today: ' + (ended ? 'yes, for "' + ended.name + '"' : 'no'));
  console.log('Wrapped jobs: ' + OFFICE_BREAK_PAUSED_JOBS.map(function (f) {
    return f + (globalThis[f] && globalThis[f]._breakAware ? ' ✓' : ' ✗ not wrapped');
  }).join(', '));
}

/**
 * THP-Ghana Attendance — "Review this request" button for leave emails
 * (December 2026 review, feature F1)
 *
 * WHAT IT DOES
 * Adds a THP-blue button to the leave emails that go to a supervisor or the
 * Country Leader. Tapping it opens the Attendance app straight on that
 * request: if they are already signed in on that phone it opens at once,
 * otherwise right after they sign in. The decision is still made inside the
 * app with their own sign-in, so a forwarded email cannot be used by anyone
 * else.
 *
 * HOW TO INSTALL (5 minutes, in the thpg.notify Apps Script project)
 * 1. Add this file to the project (File → New → Script, name it LeaveReviewLink).
 * 2. In Code.gs, find where the email to the approver is built for
 *    action 'applyLeave' (new request → supervisor) and for 'updateLeave'
 *    when the supervisor approves (→ Country Leader / delegate).
 * 3. Put  leaveReviewButton_(leaveId)  into that email's HTML, just under
 *    the request details. leaveId is the request's id (the "id" field the app
 *    sends with the leave).
 * 4. Deploy → Manage deployments → edit → New version.
 * The web app part is already in the Attendance app; nothing else to change.
 */
var ATTENDANCE_URL = 'https://attendance.thpghana.org/';

function leaveReviewLink_(leaveId) {
  return ATTENDANCE_URL + '?leave=' + encodeURIComponent(String(leaveId || ''));
}

function leaveReviewButton_(leaveId) {
  var url = leaveReviewLink_(leaveId);
  return '' +
    '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="margin:22px 0 8px">' +
    '<tr><td align="center" bgcolor="#2D3592" style="border-radius:10px">' +
    '<a href="' + url + '" target="_blank" ' +
    'style="display:inline-block;padding:13px 26px;font-family:Arial,Helvetica,sans-serif;' +
    'font-size:15px;font-weight:bold;color:#ffffff;text-decoration:none;border-radius:10px">' +
    'Review this request</a></td></tr></table>' +
    '<div style="font-family:Arial,Helvetica,sans-serif;font-size:12px;color:#64748b">' +
    'Opens the Attendance app on this request. You will be asked to sign in if you are not already.</div>';
}

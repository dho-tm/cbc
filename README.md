# CBC Guest to Member

A membership application for Citizens for Better Communicators Toastmasters
that walks a guest all the way to member — and keeps walking with them for
their first month.

## Why

The old Google Form collected an application and then relied on people
remembering the next steps: the applicant paying, the Treasurer checking,
the VP Membership submitting to Toastmasters International and adding the
member to the club website. Steps got missed, and nobody could see where
an application was stuck.

This replaces that with a small state machine. Every step has an owner, a
confirmation link, and a reminder if it sits too long.

## How it works for an applicant

1. Confirm your email with a 6-digit code.
2. Fill in the application. Pick a starting month (the page suggests one)
   and a membership type, and the page calculates your total — no fee
   table math.
3. Submit, then pay right away: the page shows the Zelle QR code and
   amount, plus a QR code to join the club WhatsApp group.
4. Over the following weeks you get short emails introducing your first
   meeting role, Pathways, running Table Topics, and your Ice Breaker
   speech.

## How it works for officers

- The Treasurer gets an email to check for payment, with a link to
  confirm it (or mark that the member decided not to go forward).
  Reminders at 7-day intervals; unconfirmed after 30 days, the
  application closes itself.
- The VP Membership gets the application details and a link to confirm
  the Toastmasters International submission and the club website entry,
  with weekly reminders until both are done.
- The President is CC'd on officer emails.
- Every confirmation link opens a status page showing all steps for
  that applicant. Anyone with the link can confirm; merely opening it
  changes nothing.

All email is plain text with minimal links, so it lands in inboxes
instead of junk folders.

## Files

- `member-app.html` — the application page and officer status page
  (GitHub Pages).
- `apps-script/Code.gs` — the backend, bound to the "Guest Member
  Application" spreadsheet under the club Google account. Sends all
  email and runs the daily reminder/follow-up check.
- `tests/run-tests.js` — local mock tests for the backend logic
  (`node tests/run-tests.js`).

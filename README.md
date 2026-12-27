# Housed attendance

Phone page (GitHub Pages) and Google Apps Script backend bound to a Sheet. Adapted from vangavamshi8500/field-attendance-gps-selfie (MIT, see LICENSE).

Test: `node test.js`

A code is typed once and the phone keeps it. A nightly job (kept outside this repo) compares each photo with the person's approved first photo.

Limits: a phone with faked GPS or a hand-made request can still cheat.

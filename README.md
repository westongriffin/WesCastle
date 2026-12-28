# WesCastle

Guest PWA for Wes's Castle chamber reservations.

New bookings use a `WCXXXX` confirmation code (`WC` plus 4 digits, no hyphen). Those same 4 digits are the front door PIN. Existing stays may still show a legacy `WC-XXXXXX` confirmation code and a 6-digit door PIN; the app displays, edits, and cancels both formats as stored.

The live ledger is a private Firebase backend. This repository holds the public frontend (`index.html`, `sw.js`) served on GitHub Pages.

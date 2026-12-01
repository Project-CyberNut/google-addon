# Gmail add-on: can't finish a report on a suspicious email

Covers why `handleStep1` (`code.gs`) skips the step 1 survey for some
emails. Ticket: CYB2-1495 (ESU 13, HubSpot ticket 51909391032).

## Symptom
A user presses **Report Email**, gets the survey ("Please select from the
list below if applicable"), but can't finish: "None of the above" or the
**Report** button doesn't respond. Gmail shows a dark box at the bottom of the
add-on panel:

> Spam and suspicious messages can't be used for recommended content or
> actions. Try searching messages in your inbox.

Closing the box doesn't help. The email is usually in the **Inbox**, not Spam,
often with Gmail's grey "?" sender avatar or a `[Possible SPAM]` subject tag.
In a HAR, the first Report Email click sends a `CardActionService/SubmitForm`
request, but the survey's Report click sends none.

## Root cause
Gmail has its own "suspicious" verdict, separate from the Spam folder. For
those emails it blocks add-on actions after the first card, so the survey's
Report button never reaches our script. Ticking checkboxes happens only in the
browser, which is why some boxes seemed to work. Gmail doesn't give add-ons
that verdict, and `isInSpam()` is false because the email is in the Inbox.
Until v 2.5.10 the add-on only skipped the survey for emails in Spam.

## Fix (v 2.5.10)
On the first Report Email click, `handleStep1` checks the email's headers with
`suspiciousSignals()`. If any signal is found, it skips the survey and sends
the report straight away (`handleStep2(e, note)`), like it already did for
Spam. Signals:

| Signal | Header check |
| --- | --- |
| `subjectSpamTag` | Subject has a `[...spam...]` tag, e.g. `[Possible SPAM]` |
| `xSpamFlag` | `X-Spam-Flag: YES` |
| `dmarcFail` | Google's `Authentication-Results` has `dmarc=fail` |
| `spfFail` | Google's `Authentication-Results` has `spf=fail` or `softfail` |
| `unauthenticated` | Google's `Authentication-Results` has neither `spf=pass` nor `dkim=pass` |

Only `Authentication-Results: mx.google.com` lines count; the sender can
write any others. Simulation and v2 campaign emails are checked first and still
redirect to the portal or training page as before.

When the survey is skipped, IT gets this in the "actions taken" field instead
of checkbox answers:
- `Not asked (Gmail marked this email as suspicious)`
- `Not asked (email is in Spam)` (Spam emails were already skipped; the field
  used to be blank)

A false positive only loses the survey answers; the report still goes out.

## If it happens again
1. Apps Script → **Executions** → the user's `handleStep1` run. Read the
   `handleStep1|suspiciousSignals|` line.
2. `signals: []` but Gmail still showed the dark box: Gmail flagged the email
   for a reason we don't check. Ask for the email's headers (Gmail → ⋮ →
   **Show original**) and add the missing signal to `suspiciousSignals` with a
   test case in `scripts/check.js` (section 6).
3. Until a fix ships, the user can forward the email to the IT address from
   the report settings, or report it from an email that isn't flagged.

## Verify
1. `npm test`: section 6 covers each signal.
2. In Gmail (dev build), open an email that fails sender checks or has a
   `[SPAM]` subject tag → Report Email.
3. Expect the confirmation card straight away (no survey), and
   `Survey skipped, suspicious signals ...` in telemetry.
4. The report reaching IT says `Not asked (Gmail marked this email as
   suspicious)`.
5. A normal, authenticated email still shows the survey.

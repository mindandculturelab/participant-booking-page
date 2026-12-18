# Deploy & smoke-test (Mind & Culture Lab)

After editing this local folder, apply the same files in the Google Sheet's Apps Script project.

## 1. Copy code into Apps Script

1. Open the lab Google Sheet → **Extensions → Apps Script**.
2. Replace `Code.gs` with the contents of local [`Code.gs`](Code.gs).
3. Add or replace the HTML file named **`Index`** (Apps Script is case-sensitive for `createHtmlOutputFromFile('Index')`) with local [`index.html`](index.html).
4. Save the project. Reload the spreadsheet so the **Bookings** menu rebuilds.

## 2. Configure sheets

1. Run **Bookings → Setup Settings sheet**. This **merges** (it does not wipe your address, website, Facebook, or email templates). Confirm `LAB_EMAIL` is `dukemaclab@gmail.com` and `PRINCIPAL_INVESTIGATOR` is `Dorsa Amir`. Fill `ADMIN_EMAILS` (comma-separated) and `SHIFT_START_BUFFER_MIN` (default `15`). Calendar ID and consent no longer live here. Set `QUALTRICS_DATACENTER` if needed (Duke is often `yul1` or `iad1` — Qualtrics Account Settings → Qualtrics IDs; not the `duke.qualtrics.com` brand URL).
2. Run **Bookings → Setup Studies sheet**. One row per study, columns in this order: `DurationMins`, `CalendarColor`, `StudyName`, `CalendarId`, `ConsentFormUrl`, `QualtricsSurveyId`, `Active`.
   - `CalendarId`: that study’s Google Calendar ID (each study can have its own calendar).
   - `ConsentFormUrl`: parent-facing Qualtrics link. Booking/reminder emails append `ParentEmail` and `ChildName` query params.
   - `QualtricsSurveyId`: `SV_…` from Qualtrics. Leave blank to skip consent checks for that study. **Do not** export the survey to Google Sheets.
3. Qualtrics (once per consent survey):
   - Survey flow: embedded data `ParentEmail` and `ChildName` (from URL).
   - **Bookings → Set Qualtrics API token** (stored in script properties, not the Settings tab).
   - Do not turn on Qualtrics → Google Sheets. Form answers stay in Qualtrics. Reminders call the Qualtrics Responses API and only match email, child name, and recorded date.
4. Run **Bookings → Setup Experimenters sheet** only on a **new** sheet (it clears example rows). Availability: one column per day (`Mon`–`Sun`) with hours like `9:00 AM-5:00 PM`; leave blank if unavailable. Put each person’s Slack member ID in `SlackUserID` if you want a booking ping. Fill **Studies** with comma-separated study names (`SAS`, `GPS&PAL`, `CREATE`) so one team’s hours are not offered on another study. Blank Studies still means every study. RAs are not eligible until **15 minutes after** their shift start (a 9:00 shift’s first slot is 9:15).
5. Run **Bookings → Setup SpecialDates sheet** (renamed from ExperimenterDateRanges). `Available = No` = RA out; `Available = Yes` = special-in window. These apply when generating slots **and** when families book.
6. Run **Bookings → Setup LabBlackouts sheet** for lab-wide closures (winter break). Then **Apply lab blackouts (remove unbooked)** to delete empty slots in those ranges. Existing bookings stay. Those days also hide from the booking page even if leftover slots remain.
7. Set `SLACK_WEBHOOK_URL` if experimenters should be pinged in Slack when someone books.
8. Generate slots **once per active study**: **Bookings → Bookings: generate slots**. Do not run **Transition to new slot duration** across every study; that tool only replaces unbooked slots for the study you name. Slots created before studies existed have a blank Study column and will not appear on a study page, so generate fresh slots for each study.

## 3. Redeploy the web app

1. Apps Script → **Deploy → Manage deployments** (or New deployment).
2. Type: **Web app**. Execute as: you. Who has access: anyone / anyone with link (per lab policy).
3. Deploy and copy the new URL. If updating an existing deployment, create a **New version**.
4. Share `.../exec?study=StudyName` for a single study, or the bare URL so families pick a study first.

## 4. Smoke-test checklist

- [ ] Open the bare web app: study cards list each study and its duration.
- [ ] Open `?study=StudyName`: calendar is only that study, the heading is the study name, and the slot length matches.
- [ ] Days within 48 hours are locked.
- [ ] A 9:00 AM RA shift does not offer 9:00 slots (first slot 9:15 unless buffer is changed).
- [ ] GPS&PAL (or any study) only shows times when someone whose Studies list includes that study is free. SAS Sunday hours must not appear on GPS&PAL if no GPS&PAL person works Sunday.
- [ ] A LabBlackouts row for today hides those days; **Apply lab blackouts** deletes unbooked slots only.
- [ ] Book a test appointment → confirmation email to the parent includes **that study’s** consent link; experimenter and `LAB_EMAIL` still get mail.
- [ ] Calendar event is on **that study’s** calendar, title is the study name, color matches the Studies sheet.
- [ ] A 45-minute booking blocks an overlapping 25-minute slot for that experimenter on the same calendar.
- [ ] **Bookings → Reminder Emails → Test reminder email** and **Test consent form check** (study name). Consent is a Qualtrics API match, not a Sheet dump.
- [ ] Booking email consent URL includes `ParentEmail` and `ChildName` query params.
- [ ] ~48h before a session with no consent match, parents get the consent-needed email; ~24h they still get the usual reminder.
- [ ] Cancel via calendar decline or **Bookings → Cancel booking**; slot capacity restored; cancel emails sent.
- [ ] With `SLACK_WEBHOOK_URL` and a `SlackUserID`, the assigned experimenter gets a Slack ping. **Test Fiabot** names the reason if it cannot send (no webhook, no appointments today, or missing SlackUserID).
- [ ] Non-admins listed only in `ADMIN_EMAILS` (plus the script owner / `LAB_EMAIL`) see tests and stats, not setup/generate/cancel.

## 5. Triggers (once)

- Reminder emails (24h + 48h consent nudge): **Bookings → Reminder Emails → Setup automatic reminders**
- Cancellation detection: **Bookings → Cancellation Detection → Setup…**
- Slack: **Bookings → Fiabot → Setup** (optional)

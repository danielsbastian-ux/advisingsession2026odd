# Academic Advising Session Scheduler

A single-page, static web app (HTML + CSS + vanilla JS) for booking academic
advising sessions, backed by a Google Spreadsheet via Google Apps Script.
No frameworks, no build step — just static files plus one Apps Script Web App.

**Files**

| File | Purpose |
|---|---|
| `index.html` | Page structure/markup |
| `style.css` | Glassmorphism styling, dark mode, animations |
| `script.js` | All app logic (calendar, buffer rule, validation, booking flow) |
| `appscript.gs` | Google Apps Script backend (reads/writes the spreadsheet) |
| `README.md` | This file |

---

## 1. Create the Google Spreadsheet

1. Go to [sheets.google.com](https://sheets.google.com) and create a **new blank spreadsheet**.
2. Name it something like `Advising Bookings`.
3. You don't need to add headers yourself — the script creates a `Bookings`
   sheet with headers automatically the first time it runs. If you'd rather
   set it up yourself, rename the first sheet tab to `Bookings` and add this
   header row:

   ```
   Timestamp | Student Name | Student ID | Semester | Email | Phone | Date | Time | Location | Discussion Topic | Status
   ```

## 2. Create the Apps Script project

1. In the spreadsheet, click **Extensions → Apps Script**.
2. Delete the default `Code.gs` boilerplate.
3. Paste the entire contents of `appscript.gs` from this project into the editor.
4. Click the **Save** icon (or `Ctrl/Cmd+S`), and name the project
   `Advising Scheduler Backend`.

## 3. Deploy as a Web App

1. In the Apps Script editor, click **Deploy → New deployment**.
2. Click the gear icon next to "Select type" and choose **Web app**.
3. Configure:
   - **Description:** `Advising Scheduler API v1`
   - **Execute as:** `Me` (your account — this lets the script write to the
     spreadsheet regardless of who opens the booking page)
   - **Who has access:** `Anyone` (required so students can submit bookings
     without signing in). If your institution requires Google sign-in, choose
     `Anyone within [your organization]` instead — students will then need to
     be signed into a matching Google account.
4. Click **Deploy**.
5. Google will ask you to **authorize** the script the first time:
   - Click **Authorize access**.
   - Choose your Google account.
   - You may see an "unverified app" warning because this is a personal
     script — click **Advanced → Go to Advising Scheduler Backend (unsafe)**,
     then **Allow**. This warning is expected for scripts you write yourself
     and haven't submitted for Google's verification review; it does not mean
     anything is wrong.
6. Copy the **Web app URL** shown after deployment. It looks like:

   ```
   https://script.google.com/macros/s/AKfycb.../exec
   ```

## 4. Point the front-end at your Web App

1. Open `script.js`.
2. Find this line near the top:

   ```js
   const APPS_SCRIPT_URL = "https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec";
   ```

3. Replace the placeholder URL with the Web app URL you copied in step 3.6.
4. Save the file.

## 5. Redeploying after future edits

Apps Script Web App URLs stay the same across "manage deployments" updates,
but **editing the script code does not automatically update the live URL**.
Whenever you change `appscript.gs`:

1. **Deploy → Manage deployments**.
2. Click the pencil (edit) icon on your existing deployment.
3. Under **Version**, choose **New version**.
4. Click **Deploy**.

This keeps the same URL, so you won't need to update `script.js` again.

## 6. Permissions checklist

- The spreadsheet and the Apps Script project must be owned by (or shared
  with edit access to) whichever Google account you chose in **Execute as**.
- If you rename the `Bookings` sheet tab, update `SHEET_NAME` at the top of
  `appscript.gs` to match.
- If bookings should only be visible to advisors (not the public GET
  endpoint), restrict **Who has access** to your organization and require
  students to sign in — see step 3.3.
- Filing forms to Drive (see section 6a below) needs Drive access. The
  first booking after you deploy this version will prompt you to
  **re-authorize** the script — click through it once from the Apps Script
  editor (**Run → generateAndFileAdvisingForm_** on a dummy object, or just
  let the first real booking trigger it) so the authorization dialog
  appears under your own account rather than a student's.

## 6a. Auto-generated advising form (Word template + Drive filing)

`Academic Advising Session Form - English Literature.docx` (shipped
alongside these files) is the master design for the printed form — kop
(letterhead), student info, session details, discussion topic, and
signature lines. You can hand this file to Word/Google Docs to tweak the
layout by eye.

`appscript.gs` mirrors that same layout in code (`generateAndFileAdvisingForm_`)
so it can build one automatically, with the real booking data filled in,
every time `doPost` successfully creates a booking:

1. It builds a Google Doc matching the template's sections.
2. Exports that Doc as a PDF.
3. Saves the PDF into the matching student's Drive folder, using the
   `STUDENT_FOLDERS` map near the top of `appscript.gs` (name → folder ID,
   taken from the folder URLs you provide — the ID is the part after
   `/folders/`).
4. Trashes the intermediate Google Doc, keeping only the PDF.
5. Writes the PDF's link into a new **Form Link** column (column L) in the
   `Bookings` sheet.

**Name matching:** a submission's "Student Name" field is matched against
`STUDENT_FOLDERS` case-insensitively with extra spaces collapsed, but it
still has to be spelled the same way (e.g. `"Erika I.S."` matches
`"ERIKA I.S."` but not `"Erika Sinaga"`). A name that doesn't match any key
falls back to `UNMATCHED_FOLDER_ID` (or, if that's left blank, the folder
the spreadsheet itself lives in) — check that fallback location and the
**Form Link** column for anyone who typed their name differently than
expected.

**Existing sheets:** `getSheet_()` only writes the header row the very
first time a sheet is created, so if you already had bookings before this
update, add `Form Link` to cell **L1** yourself — new bookings will fill
column L in either case.

**On the web page:** because the booking `POST` uses `mode: "no-cors"` (see
section 9), the browser can't read `doPost`'s response directly. Instead,
after a successful booking `script.js` re-fetches the list (a normal GET)
and looks up that booking's `Form Link` to reveal a "View your filed
advising form" button on the success screen — this typically appears
within a second or two once the PDF finishes generating.

**Email confirmation:** right after the PDF is filed, `sendConfirmationEmail_`
emails the student (the address they typed in the "Email" field) the
session details, the Drive link to their filed form, and the PDF itself as
an attachment. It uses `MailApp`, so it sends from whichever Google account
you deployed the script as (**Execute as: Me**) — the student sees that
account as the sender. Two things worth knowing:
- **Quota:** `MailApp` is capped at 100 emails/day on a plain Gmail
  account, or up to 1,500/day on Google Workspace — plenty for advising
  volume, but worth knowing if the department shares that account for
  other automated mail too.
- **Failures don't block bookings:** if the address is invalid or the
  quota is hit, the booking and Drive filing still succeed — only the
  email step is skipped, logged to **Apps Script → Executions**.

## 7. Hosting the static files

Any static host works: GitHub Pages, Netlify, Vercel, Google Sites embed, or
even your institution's LMS file storage. Just upload `index.html`,
`style.css`, and `script.js` together in the same folder — no server-side
processing is required for the front end itself.

## 8. Testing

1. Open `index.html` (via your static host, or `File → Open` locally for a
   quick check — note local `file://` testing may be blocked by CORS for the
   `fetch` calls; a local static server like `npx serve` or "Live Server" in
   VS Code works better).
2. Confirm the calendar loads and today's date is highlighted.
3. Select an available date, then a time slot, and fill out the form.
4. Submit a test booking and confirm:
   - The success screen and QR code appear.
   - A new row appears in the `Bookings` sheet within a few seconds.
   - Refreshing the page shows that slot (and the 2‑hour buffer around it)
     as unavailable.
5. Try booking two sessions within two hours of each other on the same date —
   the second attempt should be blocked with the buffer-rule toast message.

## 9. Troubleshooting

| Symptom | Likely cause / fix |
|---|---|
| Calendar loads but bookings never appear | `APPS_SCRIPT_URL` still has the placeholder, or the deployment's "Who has access" isn't `Anyone`. |
| Browser console shows a CORS error on GET | Apps Script `doGet` JSON responses are CORS-permissive by default; double-check the URL ends in `/exec`, not `/dev`. |
| New bookings don't appear in the sheet | POST uses `mode: "no-cors"`, so the browser can't report failures directly — check **Apps Script → Executions** (left sidebar) for error logs. |
| "Unverified app" screen won't go away | Click **Advanced**, then the "Go to (unsafe)" link — this is expected for personal scripts and only shown to you as the developer/tester, not to students submitting the form. |
| Wrong timezone on times | Set the Apps Script project's timezone: **Project Settings → General settings → Time zone**, and match it to the spreadsheet's **File → Settings → Time zone**. |
| Booking succeeds (row appears in the sheet) but no email arrives and no new PDF shows up in Drive | The script gained new permission scopes (`DriveApp`, `DocumentApp`, `MailApp`) that your original authorization doesn't cover yet. Web app requests can't show an authorization prompt, so they fail silently into the `try/catch`. Run `testAdvisingForm_` once from the Apps Script editor (function dropdown → ▶ Run) to trigger the consent screen, click **Advanced → Go to (unsafe) → Allow**, then try a real booking again. |
| Duplicate/overlapping bookings slipped through | Confirm `LockService` isn't being blocked by a very old cached deployment — redeploy a new version per step 5. |

---

### Notes on data privacy

The public "Today's Booked Schedule" panel intentionally shows only times and
dates, never student names, to protect privacy while still letting students
see how full a day is before choosing a slot.

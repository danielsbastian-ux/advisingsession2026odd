/**
 * ============================================================================
 * Academic Advising Session Scheduler — Google Apps Script backend
 * ============================================================================
 * Deploy this script bound to (or attached to, via the Apps Script editor
 * opened from) the Google Spreadsheet that stores bookings.
 *
 * Endpoints (both routed through this single Web App URL):
 *   GET  ?action=list                -> returns all bookings as JSON
 *   POST { action: "create", ... }   -> appends a new booking row
 *
 * On every successful booking this script also generates a printable
 * "Academic Advising Session — English Literature" form (matching the
 * Word template design) as a PDF, and files it into that student's Google
 * Drive folder — see STUDENT_FOLDERS below. See README.md for full
 * deployment instructions.
 * ============================================================================
 */

const SHEET_NAME = "Bookings";

const HEADERS = [
  "Timestamp", "Student Name", "Student ID", "Semester", "Email", "Phone",
  "Date", "Time", "Location", "Discussion Topic", "Status", "Form Link"
];

// Maps each student's exact name (as they'll type it in the "Student Name"
// field) to the Drive folder ID where their filled advising form gets
// filed. Matching is case-insensitive and ignores extra spaces, but the
// student still has to spell their name the same way each time — if a
// submission doesn't match any key below, the form is filed into
// UNMATCHED_FOLDER_ID (or the spreadsheet's own folder if that's blank)
// instead, and the mismatch is visible in the "Form Link" column / logs.
const STUDENT_FOLDERS = {
  "DEDIFIS BERKAT ZENDRATO": "11gUhRPcm2i76E4kp5EbjF262jz8maz6h",
  "SERLINA RADA METTI": "10YvXzQNq6ge8KGrfiwiM-XND3AVSUGDZ",
  "IMELDA THERESIA SINAGA": "1QFj4CStexIe9hevJYaeIXDlgHPyz9sj0",
  "JULLIO RUDOLFO ARWAM": "10v2O5UULcpXasz7hiZ20OmGsJr1pBOld",
  "MICHELLE CAESARANI": "1IcID1SdB-G_HRTuoOpB6Tj8WI6r_PcRd",
  "RAHEL RIBHOY YOKU": "16mpEyOUbYOZjgc7AGkf22K8MCY1tzBrW",
  "SAMUEL DWI CAHYO JAYA": "1OIRcGRlwIKoyQUdD6JPHW_x37vo2_6lc",
  "TESALONIKA TAMBA": "1G0l0ZbpvuBcLiFOEu4vo-FiNthnY1Qje",
  "VIRGINIA SYALOMITHA MARYAM MANOARFA": "1ZjXnyxd_rFWfHaaXnVXupcDPgNE_U8xF",
  "SITINDAON, WINONA RUTH RENTAMA": "1jP-9oyor8dTn_625lsRRw7V21A1vHFKP",
  "JENNIFER CHEZYARIKA M. LODONG": "13NYsht5-pBY-flaC2-E7OBdzM-6CLMwk",
  "LUBIYANI TIIYO": "1UjQoECv4QnU76fFr29HgxLDV1pjGEq9s",
  "SURYANI LUKITA GUSTINI HILI": "1lqLWC_gXtrPw6uPAsNYuWYBYpaTEFhuk",
  "HESTIA SAPUTRI RAMBU PEDA JATI": "1PjBWdhsSB-ui05yFHdzFI1hzoX8-KtDm",
  "ERIKA I.S.": "1_-we8mvZVxDfjHivhUh11foHIFcky48w",
  "HERLINDA RAMBU ATAHUMBA LANDUTANA": "1VRiQSin_Zhr9us6ezBZZPPwYWVAdyWDB",
  "ALDRIANO FERDINAND MARANY": "1XeU0Fx5DiThEk9atVb5Krynf19PfcTuQ",
  "PAULIN E. KAKA JALA PADI": "1Xo3IWNk7dEO8pltvz1I8sf_ksXYD_H9B",
  "CHICHA MARIA": "1fPM5LP8cWlnkHJt1lb6or2NCqT_WhP0q",
  "ABIGAIL NADINE PUTRI RIANTO": "1or9TLQaNXlkPa0ZHBjYHvmz6eXnrtP-N",
};

// Fallback folder for a submitted name that doesn't match any key above.
// Leave "" to just file next to the spreadsheet itself instead.
const UNMATCHED_FOLDER_ID = "";

/**
 * Returns the target sheet, creating it (with headers) if it doesn't exist.
 */
function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * Builds a JSON response with permissive CORS-friendly headers.
 * (Apps Script Web Apps do not support custom CORS headers on doGet/doPost
 * responses; browsers accessing this from static hosting should use
 * `mode: 'no-cors'` for POST, and GET works cross-origin by default since
 * the response has no custom headers that would trigger a preflight.)
 */
function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * GET handler — supports ?action=list to fetch all bookings.
 */
function doGet(e) {
  try {
    const action = (e.parameter && e.parameter.action) || "list";

    if (action === "list") {
      const sheet = getSheet_();
      const values = sheet.getDataRange().getValues();
      const rows = values.slice(1); // drop header row

      const bookings = rows
        .filter((r) => r[1]) // must have a student name
        .map((r) => ({
          timestamp: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
          studentName: r[1],
          studentId: r[2],
          semester: r[3],
          email: r[4],
          phone: r[5],
          date: formatDateCell_(r[6]),
          time: formatTimeCell_(r[7]),
          location: r[8],
          topic: r[9],
          status: r[10] || "Booked",
          formLink: r[11] || "",
        }));

      return jsonResponse_({ success: true, bookings: bookings });
    }

    return jsonResponse_({ success: false, error: "Unknown action: " + action });
  } catch (err) {
    return jsonResponse_({ success: false, error: err.message });
  }
}

/**
 * POST handler — supports action:"create" to append a new booking.
 * Performs a server-side re-check of the two-hour buffer rule and duplicate
 * slot detection so the spreadsheet stays the single source of truth even
 * if two students submit at nearly the same moment.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000); // wait up to 10s for exclusive access

    const body = JSON.parse(e.postData.contents);
    if (body.action !== "create") {
      return jsonResponse_({ success: false, error: "Unknown action: " + body.action });
    }

    const required = ["studentName", "studentId", "semester", "email", "phone", "date", "time", "location", "topic"];
    for (const field of required) {
      if (!body[field]) {
        return jsonResponse_({ success: false, error: "Missing field: " + field });
      }
    }

    const sheet = getSheet_();
    const values = sheet.getDataRange().getValues();
    const rows = values.slice(1);

    // --- Duplicate / buffer-rule check (server-side source of truth) ---
    const BUFFER_MINUTES = 120;
    const toMinutes = (t) => {
      const [h, m] = String(t).split(":").map(Number);
      return h * 60 + m;
    };
    const requestedMinutes = toMinutes(body.time);

    const conflict = rows.some((r) => {
      const rowDate = formatDateCell_(r[6]);
      const rowTime = formatTimeCell_(r[7]);
      const rowStatus = (r[10] || "Booked").toString().toLowerCase();
      if (rowDate !== body.date || rowStatus === "cancelled") return false;
      return Math.abs(toMinutes(rowTime) - requestedMinutes) < BUFFER_MINUTES;
    });

    if (conflict) {
      return jsonResponse_({
        success: false,
        error: "This slot is unavailable because another advising session is scheduled within two hours.",
      });
    }

    sheet.appendRow([
      new Date(),
      body.studentName,
      body.studentId,
      body.semester,
      body.email,
      body.phone,
      body.date,
      body.time,
      body.location,
      body.topic,
      "Booked",
      "", // Form Link — filled in below once the PDF is generated
    ]);
    const rowNum = sheet.getLastRow();

    // --- Generate the printable advising form and file it in the
    //     student's Drive folder. This never blocks the booking itself —
    //     if Drive filing fails for any reason, the booking still succeeds
    //     and the failure is only logged (Apps Script -> Executions).
    let formUrl = "";
    try {
      formUrl = generateAndFileAdvisingForm_({
        studentName: body.studentName,
        studentId: body.studentId,
        semester: body.semester,
        email: body.email,
        phone: body.phone,
        date: body.date,
        time: body.time,
        location: body.location,
        topic: body.topic,
        status: "Booked",
      });
      sheet.getRange(rowNum, HEADERS.indexOf("Form Link") + 1).setValue(formUrl);
    } catch (fileErr) {
      console.error("Could not file advising form to Drive: " + fileErr.message);
    }

    return jsonResponse_({ success: true, message: "Booking created.", formLink: formUrl });
  } catch (err) {
    return jsonResponse_({ success: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

/** Normalizes a spreadsheet Date cell (or string) to "YYYY-MM-DD". */
function formatDateCell_(cell) {
  if (cell instanceof Date) {
    return Utilities.formatDate(cell, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return String(cell);
}

/** Normalizes a spreadsheet Time cell (or string) to "HH:mm". */
function formatTimeCell_(cell) {
  if (cell instanceof Date) {
    return Utilities.formatDate(cell, Session.getScriptTimeZone(), "HH:mm");
  }
  return String(cell);
}

/** "2026-08-14" -> "August 14, 2026" for the printed form. */
function formatDateLong_(iso) {
  try {
    const [y, m, d] = String(iso).split("-").map(Number);
    return Utilities.formatDate(new Date(y, m - 1, d), Session.getScriptTimeZone(), "MMMM d, yyyy");
  } catch (e) {
    return String(iso);
  }
}

/** Collapses whitespace and case so name matching is forgiving. */
function normalizeName_(name) {
  return String(name || "").trim().replace(/\s+/g, " ").toUpperCase();
}

/**
 * Looks up the Drive folder for a student by name (see STUDENT_FOLDERS).
 * Falls back to UNMATCHED_FOLDER_ID, or the spreadsheet's own parent
 * folder if that's blank, so a spelling mismatch never throws — it's just
 * filed somewhere findable and left for an advisor to move manually.
 */
function findStudentFolder_(studentName) {
  const key = normalizeName_(studentName);
  const folderId = STUDENT_FOLDERS[key];
  if (folderId) return DriveApp.getFolderById(folderId);

  if (UNMATCHED_FOLDER_ID) return DriveApp.getFolderById(UNMATCHED_FOLDER_ID);

  const ssFile = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId());
  const parents = ssFile.getParents();
  return parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
}

/**
 * Builds the "Academic Advising Session — English Literature" form
 * (mirrors the layout of the Word template), exports it as a PDF, files
 * it into the matching student's Drive folder, and returns the PDF's URL.
 * The intermediate Google Doc is trashed once the PDF is saved.
 */
function generateAndFileAdvisingForm_(booking) {
  const docName = `Advising Form - ${booking.studentName} - ${booking.date}`;
  const doc = DocumentApp.create(docName);
  const body = doc.getBody();
  body.clear();
  body.setMarginTop(48).setMarginBottom(48).setMarginLeft(56).setMarginRight(56);

  // ---- Kop / letterhead ----
  body.appendParagraph("JAKARTA INTERNATIONAL UNIVERSITY")
    .setAlignment(DocumentApp.HorizontalAlignment.CENTER)
    .setBold(true).setFontSize(15);
  body.appendParagraph("English Literature Study Program")
    .setAlignment(DocumentApp.HorizontalAlignment.CENTER)
    .setFontSize(10).setForegroundColor("#6871A0");
  body.appendHorizontalRule();

  // ---- Title ----
  body.appendParagraph("ACADEMIC ADVISING SESSION")
    .setAlignment(DocumentApp.HorizontalAlignment.CENTER)
    .setBold(true).setFontSize(20);
  const subtitle = body.appendParagraph("English Literature");
  subtitle.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  subtitle.editAsText().setItalic(true).setForegroundColor("#4F46E5").setBold(true);
  body.appendParagraph("");

  // ---- Status strip ----
  const statusPara = body.appendParagraph(
    `Submitted: ${new Date().toLocaleString()}     |     Status: ${booking.status}`
  );
  statusPara.setFontSize(9).setForegroundColor("#6871A0");
  body.appendParagraph("");

  // ---- Student information ----
  appendSectionHeading_(body, "Student Information");
  appendLabelValueTable_(body, [
    ["Student Name", booking.studentName],
    ["Student ID (NIM)", booking.studentId],
    ["Semester", booking.semester],
    ["Email", booking.email],
    ["Phone Number", booking.phone],
  ]);

  // ---- Session details ----
  appendSectionHeading_(body, "Session Details");
  appendLabelValueTable_(body, [
    ["Advising Date", formatDateLong_(booking.date)],
    ["Advising Time", booking.time],
    ["Location", booking.location],
  ]);

  // ---- Discussion topic ----
  appendSectionHeading_(body, "Additional Discussion Topic");
  body.appendParagraph(booking.topic || "-").setFontSize(11);
  body.appendParagraph("");

  const note = body.appendParagraph(
    "Note: The primary advising agenda always includes next-semester course enrollment and an academic performance review. The discussion topic above is an additional consultation request."
  );
  note.editAsText().setItalic(true).setFontSize(9);
  body.appendParagraph("");

  // ---- Signatures ----
  appendSectionHeading_(body, "Confirmation");
  const sigTable = body.appendTable([
    ["_____________________________", "_____________________________"],
    ["Student Signature", "Academic Advisor Signature"],
  ]);
  styleBorderlessTable_(sigTable);
  sigTable.getRow(1).getCell(0).editAsText().setFontSize(9).setForegroundColor("#6871A0");
  sigTable.getRow(1).getCell(1).editAsText().setFontSize(9).setForegroundColor("#6871A0");

  body.appendParagraph("");
  body.appendParagraph(
    "This form is generated automatically from the online booking system upon submission and filed to the student's advising records folder."
  ).setAlignment(DocumentApp.HorizontalAlignment.CENTER).setFontSize(8).setItalic(true);

  doc.saveAndClose();

  // ---- Export as PDF into the student's Drive folder ----
  const folder = findStudentFolder_(booking.studentName);
  const pdfBlob = DriveApp.getFileById(doc.getId()).getAs(MimeType.PDF);
  pdfBlob.setName(docName + ".pdf");
  const pdfFile = folder.createFile(pdfBlob);

  // The intermediate editable Doc isn't needed once the PDF exists.
  DriveApp.getFileById(doc.getId()).setTrashed(true);

  // Email the student their confirmation + Drive link, with the PDF
  // attached. Wrapped separately so a mail failure (bad address, quota,
  // etc.) never affects the booking or the Drive filing above — it's only
  // logged to Executions.
  try {
    sendConfirmationEmail_(booking, pdfFile.getUrl(), pdfBlob);
  } catch (mailErr) {
    console.error("Could not email confirmation to " + booking.email + ": " + mailErr.message);
  }

  return pdfFile.getUrl();
}

/**
 * Emails the student their advising session confirmation: session details,
 * the direct Drive link to their filed PDF, and the PDF itself attached.
 * Uses MailApp, which needs no extra scopes beyond what Drive/Docs already
 * triggered — but is subject to the account's daily send quota (100/day on
 * a plain Gmail account, higher on Google Workspace).
 */
function sendConfirmationEmail_(booking, formUrl, pdfBlob) {
  const subject = `Advising Session Confirmed — ${formatDateLong_(booking.date)} at ${booking.time}`;

  const plainBody = [
    `Hi ${booking.studentName},`,
    ``,
    `Your academic advising session (English Literature) is confirmed:`,
    ``,
    `Date: ${formatDateLong_(booking.date)}`,
    `Time: ${booking.time}`,
    `Location: ${booking.location}`,
    `Discussion topic: ${booking.topic}`,
    ``,
    `Your filled advising form has been filed to your Drive folder:`,
    formUrl,
    ``,
    `A copy is also attached to this email.`,
    ``,
    `— Academic Advising, English Literature Study Program`,
    `Jakarta International University`,
  ].join("\n");

  const htmlBody = `
    <p>Hi ${escapeHtml_(booking.studentName)},</p>
    <p>Your academic advising session (English Literature) is confirmed:</p>
    <table style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:13px;">
      <tr><td style="padding:4px 12px 4px 0;color:#6871A0;">Date</td><td>${escapeHtml_(formatDateLong_(booking.date))}</td></tr>
      <tr><td style="padding:4px 12px 4px 0;color:#6871A0;">Time</td><td>${escapeHtml_(booking.time)}</td></tr>
      <tr><td style="padding:4px 12px 4px 0;color:#6871A0;">Location</td><td>${escapeHtml_(booking.location)}</td></tr>
      <tr><td style="padding:4px 12px 4px 0;color:#6871A0;">Topic</td><td>${escapeHtml_(booking.topic)}</td></tr>
    </table>
    <p>Your filled advising form has been filed to your Drive folder:<br>
      <a href="${formUrl}">${formUrl}</a>
    </p>
    <p>A copy is also attached to this email.</p>
    <p style="color:#6871A0;font-size:12px;">— Academic Advising, English Literature Study Program<br>Jakarta International University</p>
  `;

  MailApp.sendEmail({
    to: booking.email,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody,
    attachments: [pdfBlob],
    name: "JIU Academic Advising — English Literature",
  });
}

function escapeHtml_(str) {
  return String(str || "").replace(/[&<>"']/g, (c) => ({ "&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;" }[c]));
}

function appendSectionHeading_(body, text) {
  const p = body.appendParagraph(text.toUpperCase());
  p.setBold(true).setFontSize(10.5).setForegroundColor("#4F46E5").setSpacingBefore(14);
}

function appendLabelValueTable_(body, rows) {
  const table = body.appendTable(rows.map(([label, value]) => [label, String(value || "")]));
  styleBorderlessTable_(table);
  for (let i = 0; i < table.getNumRows(); i++) {
    table.getRow(i).getCell(0).editAsText().setBold(true).setFontSize(9).setForegroundColor("#6871A0");
    table.getRow(i).getCell(1).editAsText().setFontSize(11);
  }
}

function styleBorderlessTable_(table) {
  table.setBorderWidth(0);
  for (let i = 0; i < table.getNumRows(); i++) {
    const row = table.getRow(i);
    for (let j = 0; j < row.getNumCells(); j++) {
      row.getCell(j).setPaddingTop(2).setPaddingBottom(6);
    }
  }
}

/**
 * ============================================================================
 * MANUAL TEST — run this once from the Apps Script editor (not the web app)
 * ============================================================================
 * generateAndFileAdvisingForm_ / sendConfirmationEmail_ use DriveApp,
 * DocumentApp, and MailApp — scopes your original authorization (back when
 * this script only touched the Spreadsheet) doesn't include. Web app
 * requests can't show you an authorization prompt; they just fail silently
 * into the try/catch, which is why bookings still succeed while the PDF
 * and email quietly do nothing.
 *
 * To fix that:
 *   1. Change TEST_EMAIL below to an address you can actually check.
 *   2. In the Apps Script editor's function dropdown (top toolbar), select
 *      "testAdvisingForm_", then click ▶ Run.
 *   3. Google will show an authorization prompt — click through
 *      "Advanced" → "Go to <project name> (unsafe)" → "Allow". This is
 *      expected for your own unpublished script, same as the first time.
 *   4. Check the Executions log (clock icon, left sidebar) for errors, and
 *      check TEST_EMAIL's inbox + the STUDENT_FOLDERS folder for the PDF.
 *   5. Once this run succeeds, real bookings through the web app will too
 *      — no redeploy needed, authorization is tied to your account, not
 *      the deployment version. If it still fails, do redeploy a new
 *      version afterward just to rule out a stale one (Deploy → Manage
 *      deployments → pencil icon → New version → Deploy).
 * ============================================================================
 */
function testAdvisingForm_() {
  const TEST_EMAIL = "your.email@jiu.ac"; // <-- change this

  const url = generateAndFileAdvisingForm_({
    studentName: "Test Student",
    studentId: "000000",
    semester: "Semester 1",
    email: TEST_EMAIL,
    phone: "081234567890",
    date: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd"),
    time: "09:00",
    location: "Cafeteria",
    topic: "This is a manual test of the form + email pipeline.",
    status: "Booked",
  });

  Logger.log("Filed form URL: " + url);
}

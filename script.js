/* ==========================================================================
   Academic Advising Session Scheduler — script.js
   Vanilla JS, ES6+, no frameworks. Talks to a Google Apps Script Web App
   backed by a Google Spreadsheet (see appscript.gs + README.md).
   ========================================================================== */

/* ------------------------------------------------------------------------ *
 * 1. CONFIGURATION
 * ------------------------------------------------------------------------ */

// TODO: replace with your deployed Apps Script Web App URL (see README.md)
const APPS_SCRIPT_URL = "https://script.google.com/macros/s/AKfycbwKHGPSy9hkAfv3Tp0tin2Nm9HwmUFHoDnZoBIZvC7NfyBS2iifn55dlIELWXZuNZ9J/exec";

// All time slots the advisor offers, in 24h "HH:MM" format.
// Window: 09:00–16:00, lunch break 12:00–13:00 excluded, 4 slots/day,
// each spaced 2 hours apart (matches the BUFFER_MINUTES rule below).
const TIME_SLOTS = ["09:00","11:00","13:00","15:00"];

// Minimum gap (minutes) the advisor requires between two sessions.
const BUFFER_MINUTES = 120;

// Character minimum for the discussion topic field.
const TOPIC_MIN_CHARS = 10;

// Suggested advising locations (autocomplete).
const LOCATION_SUGGESTIONS = [
  "Cafeteria","Bliss Cafe","M207",
  "Library (Study Room 1)","Library (Study Room 2)","Library (Study Room 3)",
  "Parking Lot (CGA)","Parking Lot (JIU)",
  "Basketball Court (JIU)","Basketball Court (CGA)",
  "Balcony 1st Floor","Balcony 2nd Floor","Balcony 3rd Floor",
  "Museum","Security Post"
];

// Admin-controlled availability window. Leave ADMIN_AVAILABLE_DATES empty ([])
// to auto-allow every weekday between today and ADMIN_WINDOW_DAYS from now.
// To restrict advising to specific dates, list them here as "YYYY-MM-DD".
const ADMIN_AVAILABLE_DATES = []; // e.g. ["2026-07-27","2026-07-28"]
const ADMIN_WINDOW_DAYS = 45;

/* ------------------------------------------------------------------------ *
 * 2. STATE
 * ------------------------------------------------------------------------ */

const state = {
  bookings: [],           // raw booking rows from the spreadsheet
  calendarCursor: new Date(),   // month currently shown on the calendar
  selectedDate: null,     // "YYYY-MM-DD"
  selectedTime: null,     // "HH:MM"
  loading: true,
};

/* ------------------------------------------------------------------------ *
 * 3. DOM SHORTCUTS
 * ------------------------------------------------------------------------ */

const $ = (id) => document.getElementById(id);
const form = $("bookingForm");

/* ------------------------------------------------------------------------ *
 * 4. INITIALIZATION
 * ------------------------------------------------------------------------ */

async function initializeApp(){
  restoreDarkMode();
  bindStaticEvents();
  buildLocationAutocomplete();
  restoreDraft();
  await fetchBookings();
  renderCalendar();
  renderTimeSlots();
  updateStatistics();
  updateSummary();
  updateProgress();
  hideLoadingOverlay();
}

document.addEventListener("DOMContentLoaded", initializeApp);

/* ------------------------------------------------------------------------ *
 * 5. DATA LAYER — Google Apps Script + localStorage fallback/cache
 * ------------------------------------------------------------------------ */

async function fetchBookings(){
  state.loading = true;
  try{
    const res = await fetch(`${APPS_SCRIPT_URL}?action=list`, { method: "GET" });
    if(!res.ok) throw new Error("Network response was not ok");
    const data = await res.json();
    state.bookings = Array.isArray(data.bookings) ? data.bookings : [];
    localStorage.setItem("advising_bookings_cache", JSON.stringify(state.bookings));
  }catch(err){
    console.warn("Could not reach Apps Script, using local cache instead:", err);
    const cached = localStorage.getItem("advising_bookings_cache");
    state.bookings = cached ? JSON.parse(cached) : [];
    if(!APPS_SCRIPT_URL.includes("YOUR_DEPLOYMENT_ID")){
      showToast("Could not refresh live data — showing last saved schedule.", "warn");
    }
  }
  state.loading = false;
}

async function refreshBookings(){
  await fetchBookings();
  renderCalendar();
  renderTimeSlots();
  updateStatistics();
  renderSchedulePanel();
}

async function submitBookingToBackend(payload){
  // Google Apps Script Web Apps require no-cors for simple cross-origin POSTs
  // from static hosting; we cannot read the response body in that mode, so we
  // optimistically trust the request and reconcile on the next refresh.
  await fetch(APPS_SCRIPT_URL, {
    method: "POST",
    mode: "no-cors",
    headers: { "Content-Type": "text/plain;charset=utf-8" },
    body: JSON.stringify({ action: "create", ...payload }),
  });
}

/* ------------------------------------------------------------------------ *
 * 6. DATE / TIME HELPERS
 * ------------------------------------------------------------------------ */

const pad2 = (n) => String(n).padStart(2, "0");
const toISODate = (d) => `${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}`;
const isWeekend = (d) => d.getDay() === 0 || d.getDay() === 6;
const timeToMinutes = (t) => { const [h,m] = t.split(":").map(Number); return h*60+m; };
const formatDateLong = (iso) => {
  const [y,m,d] = iso.split("-").map(Number);
  return new Date(y, m-1, d).toLocaleDateString("en-US", { month: "long", day: "numeric", year: "numeric" });
};

function isDateAdminAvailable(iso, dateObj){
  if(ADMIN_AVAILABLE_DATES.length > 0){
    return ADMIN_AVAILABLE_DATES.includes(iso);
  }
  const today = new Date(); today.setHours(0,0,0,0);
  const limit = new Date(today); limit.setDate(limit.getDate() + ADMIN_WINDOW_DAYS);
  return dateObj >= today && dateObj <= limit && !isWeekend(dateObj);
}

/* ------------------------------------------------------------------------ *
 * 7. SMART SCHEDULING — two-hour buffer rule
 * ------------------------------------------------------------------------ */

// Given the bookings for one date, returns:
//  { bookedSet, blockedSet } — bookedSet = slots taken directly,
//  blockedSet = additional slots disabled by the 2-hour buffer rule.
function applyBufferRule(dateISO){
  const dayBookings = state.bookings.filter(
    (b) => b.date === dateISO && (b.status || "Booked").toLowerCase() !== "cancelled"
  );
  const bookedSet = new Set(dayBookings.map((b) => b.time));
  const blockedSet = new Set();

  TIME_SLOTS.forEach((slot) => {
    if(bookedSet.has(slot)) return;
    const slotMin = timeToMinutes(slot);
    const collides = dayBookings.some((b) => Math.abs(timeToMinutes(b.time) - slotMin) < BUFFER_MINUTES);
    if(collides) blockedSet.add(slot);
  });

  return { bookedSet, blockedSet };
}

function getDayAvailability(dateISO){
  const { bookedSet, blockedSet } = applyBufferRule(dateISO);
  const available = TIME_SLOTS.length - bookedSet.size - blockedSet.size;
  return { total: TIME_SLOTS.length, booked: bookedSet.size, blocked: blockedSet.size, available };
}

/* ------------------------------------------------------------------------ *
 * 8. CALENDAR RENDERING
 * ------------------------------------------------------------------------ */

const DOW = ["Su","Mo","Tu","We","Th","Fr","Sa"];

function renderCalendar(){
  const grid = $("calendarGrid");
  grid.innerHTML = "";
  const cursor = state.calendarCursor;
  const year = cursor.getFullYear();
  const month = cursor.getMonth();

  $("calMonthLabel").textContent = cursor.toLocaleDateString("en-US", { month: "long", year: "numeric" });

  DOW.forEach((d) => {
    const el = document.createElement("div");
    el.className = "cal-dow";
    el.textContent = d;
    grid.appendChild(el);
  });

  const firstDay = new Date(year, month, 1);
  const startOffset = firstDay.getDay();
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const todayISO = toISODate(new Date());

  for(let i = 0; i < startOffset; i++){
    const empty = document.createElement("div");
    empty.className = "cal-day empty";
    grid.appendChild(empty);
  }

  for(let day = 1; day <= daysInMonth; day++){
    const dateObj = new Date(year, month, day);
    const iso = toISODate(dateObj);
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "cal-day";
    btn.setAttribute("role", "gridcell");

    const available = isDateAdminAvailable(iso, dateObj);
    const { available: slotsAvailable, booked, blocked } = available ? getDayAvailability(iso) : { available:0, booked:0, blocked:0 };

    if(!available){
      btn.classList.add("disabled");
      btn.disabled = true;
    }else{
      btn.setAttribute(
        "data-tip",
        `Available Slots: ${slotsAvailable}\nBooked Slots: ${booked}\nBlocked by Interval Rule: ${blocked}`
      );
      btn.addEventListener("click", () => selectDate(iso));
    }
    if(iso === todayISO) btn.classList.add("today");
    if(iso === state.selectedDate) btn.classList.add("selected");

    const num = document.createElement("span");
    num.className = "num";
    num.textContent = day;
    btn.appendChild(num);

    if(available){
      const dot = document.createElement("span");
      dot.className = "dot " + availabilityColorClass(slotsAvailable);
      btn.appendChild(dot);
    }

    grid.appendChild(btn);
  }
}

function availabilityColorClass(availableCount){
  if(availableCount <= 0) return "dot-red";
  if(availableCount <= 5) return "dot-yellow";
  return "dot-green";
}

$("calPrev").addEventListener("click", () => {
  state.calendarCursor.setMonth(state.calendarCursor.getMonth() - 1);
  renderCalendar();
});
$("calNext").addEventListener("click", () => {
  state.calendarCursor.setMonth(state.calendarCursor.getMonth() + 1);
  renderCalendar();
});

function selectDate(iso){
  state.selectedDate = iso;
  state.selectedTime = null;
  $("selectedDate").value = iso;
  $("selectedTime").value = "";
  clearFieldError("selectedDate");
  renderCalendar();
  renderTimeSlots();
  updateStatistics();
  updateSummary();
  updateProgress();
  saveDraft();
}

/* ------------------------------------------------------------------------ *
 * 9. TIME SLOT RENDERING
 * ------------------------------------------------------------------------ */

function renderTimeSlots(){
  const grid = $("slotsGrid");
  const hint = $("timeHint");
  grid.innerHTML = "";

  if(!state.selectedDate){
    hint.style.display = "block";
    hint.textContent = "Select a date above to see available times.";
    return;
  }

  const { bookedSet, blockedSet } = applyBufferRule(state.selectedDate);
  hint.style.display = "none";

  TIME_SLOTS.forEach((slot) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "slot-btn";
    btn.setAttribute("role", "radio");
    btn.setAttribute("aria-checked", "false");

    const isBooked = bookedSet.has(slot);
    const isBlocked = blockedSet.has(slot);
    const isLocked = isBooked || isBlocked;

    if(isLocked){
      btn.classList.add("locked");
      btn.disabled = true;
      btn.innerHTML = `🔒 ${slot}`;
      btn.title = isBooked ? "Already booked" : "Unavailable — within 2 hours of another session";
    }else{
      btn.textContent = slot;
      btn.addEventListener("click", (e) => selectTime(slot, btn, e));
    }

    if(slot === state.selectedTime && !isLocked){
      btn.classList.add("selected");
      btn.innerHTML = `✓ ${slot}`;
      btn.setAttribute("aria-checked", "true");
    }

    grid.appendChild(btn);
  });
}

function selectTime(slot, btnEl, evt){
  state.selectedTime = slot;
  $("selectedTime").value = slot;
  clearFieldError("selectedTime");
  spawnRipple(btnEl, evt);
  renderTimeSlots();
  updateSummary();
  updateProgress();
  saveDraft();
}

function spawnRipple(el, evt){
  const rect = el.getBoundingClientRect();
  const ripple = document.createElement("span");
  ripple.className = "ripple";
  const size = Math.max(rect.width, rect.height);
  ripple.style.width = ripple.style.height = size + "px";
  const x = (evt?.clientX ?? rect.left + rect.width/2) - rect.left - size/2;
  const y = (evt?.clientY ?? rect.top + rect.height/2) - rect.top - size/2;
  ripple.style.left = x + "px";
  ripple.style.top = y + "px";
  el.style.position = "relative";
  el.style.overflow = "hidden";
  el.appendChild(ripple);
  setTimeout(() => ripple.remove(), 650);
}

/* ------------------------------------------------------------------------ *
 * 10. AVAILABILITY DASHBOARD (statistics)
 * ------------------------------------------------------------------------ */

function updateStatistics(){
  if(!state.selectedDate){
    $("statAvailable").textContent = "–";
    $("statBooked").textContent = "–";
    $("statBlocked").textContent = "–";
    $("statRemaining").textContent = "–";
    return;
  }
  const { total, booked, blocked, available } = getDayAvailability(state.selectedDate);
  animateStat("statAvailable", available);
  animateStat("statBooked", booked);
  animateStat("statBlocked", blocked);
  $("statRemaining").textContent = `${available} / ${total}`;
  document.querySelectorAll(".stat-card").forEach((c) => {
    c.classList.remove("bump"); void c.offsetWidth; c.classList.add("bump");
  });
}

function animateStat(id, value){
  $(id).textContent = value;
}

/* ------------------------------------------------------------------------ *
 * 11. TODAY'S BOOKED SCHEDULE PANEL
 * ------------------------------------------------------------------------ */

function renderSchedulePanel(){
  const el = $("scheduleList");
  const todayISO = toISODate(new Date());
  const upcoming = state.bookings
    .filter((b) => b.date >= todayISO && (b.status || "Booked").toLowerCase() !== "cancelled")
    .sort((a,b) => (a.date + a.time).localeCompare(b.date + b.time));

  if(upcoming.length === 0){
    el.innerHTML = `<p class="schedule-empty">No sessions booked yet. Be the first!</p>`;
    return;
  }

  const grouped = {};
  upcoming.slice(0, 40).forEach((b) => {
    (grouped[b.date] ??= []).push(b);
  });

  el.innerHTML = "";
  Object.keys(grouped).slice(0,6).forEach((date) => {
    const title = document.createElement("div");
    title.className = "schedule-group-title";
    title.textContent = formatDateLong(date);
    el.appendChild(title);

    grouped[date].forEach((b) => {
      const row = document.createElement("div");
      row.className = "schedule-item";
      row.innerHTML = `<span class="time">${b.time}</span><span>— Booked</span><span class="badge">Reserved</span>`;
      el.appendChild(row);
    });
  });
}

/* ------------------------------------------------------------------------ *
 * 12. LOCATION AUTOCOMPLETE
 * ------------------------------------------------------------------------ */

function buildLocationAutocomplete(){
  const input = $("location");
  const list = $("locationList");

  const render = (query) => {
    const q = query.trim().toLowerCase();
    const matches = q
      ? LOCATION_SUGGESTIONS.filter((l) => l.toLowerCase().includes(q))
      : LOCATION_SUGGESTIONS;
    list.innerHTML = "";
    if(matches.length === 0){ list.hidden = true; return; }
    matches.forEach((m) => {
      const li = document.createElement("li");
      li.textContent = m;
      li.setAttribute("role", "option");
      li.addEventListener("mousedown", (e) => {
        e.preventDefault();
        input.value = m;
        list.hidden = true;
        updateSummary(); updateProgress(); saveDraft();
      });
      list.appendChild(li);
    });
    list.hidden = false;
  };

  input.addEventListener("focus", () => render(input.value));
  input.addEventListener("input", () => { render(input.value); updateSummary(); updateProgress(); saveDraft(); });
  input.addEventListener("blur", () => setTimeout(() => (list.hidden = true), 120));
}

/* ------------------------------------------------------------------------ *
 * 13. LIVE SUMMARY + PROGRESS
 * ------------------------------------------------------------------------ */

function currentFormData(){
  return {
    studentName: $("studentName").value.trim(),
    studentId: $("studentId").value.trim(),
    semester: $("semester").value,
    email: $("email").value.trim(),
    phone: $("phone").value.trim(),
    date: state.selectedDate,
    time: state.selectedTime,
    location: $("location").value.trim(),
    topic: $("topic").value.trim(),
  };
}

function updateSummary(){
  const d = currentFormData();
  $("sumName").textContent = d.studentName || "—";
  $("sumId").textContent = d.studentId || "—";
  $("sumSemester").textContent = d.semester || "—";
  $("sumDate").textContent = d.date ? formatDateLong(d.date) : "—";
  $("sumTime").textContent = d.time || "—";
  $("sumLocation").textContent = d.location || "—";
  $("sumTopic").textContent = d.topic || "—";
}

function updateProgress(){
  const d = currentFormData();
  const fields = [d.studentName, d.studentId, d.semester, d.email, d.phone, d.date, d.time, d.location, d.topic.length >= TOPIC_MIN_CHARS ? d.topic : ""];
  const filled = fields.filter(Boolean).length;
  const pct = Math.round((filled / fields.length) * 100);
  $("progressPercent").textContent = `${pct}%`;
  const ring = $("progressRingFill");
  const circumference = 97.4;
  ring.style.strokeDashoffset = String(circumference - (circumference * pct) / 100);
}

/* Live-update summary/progress/char-counter as the user types */
["studentName","studentId","semester","email","phone"].forEach((id) => {
  $(id).addEventListener("input", () => { updateSummary(); updateProgress(); clearFieldError(id); saveDraft(); });
  $(id).addEventListener("change", () => { updateSummary(); updateProgress(); clearFieldError(id); saveDraft(); });
});

$("topic").addEventListener("input", () => {
  const len = $("topic").value.trim().length;
  $("charCount").textContent = len;
  updateSummary(); updateProgress(); clearFieldError("topic"); saveDraft();
});

/* ------------------------------------------------------------------------ *
 * 14. FORM DRAFT PERSISTENCE (Local Storage)
 * ------------------------------------------------------------------------ */

function saveDraft(){
  const d = currentFormData();
  localStorage.setItem("advising_draft", JSON.stringify(d));
}

function restoreDraft(){
  const raw = localStorage.getItem("advising_draft");
  if(!raw) return;
  try{
    const d = JSON.parse(raw);
    $("studentName").value = d.studentName || "";
    $("studentId").value = d.studentId || "";
    $("semester").value = d.semester || "";
    $("email").value = d.email || "";
    $("phone").value = d.phone || "";
    $("location").value = d.location || "";
    $("topic").value = d.topic || "";
    $("charCount").textContent = ($("topic").value || "").length;
    if(d.date){ state.selectedDate = d.date; $("selectedDate").value = d.date; state.calendarCursor = new Date(d.date); }
    if(d.time){ state.selectedTime = d.time; $("selectedTime").value = d.time; }
  }catch{ /* ignore corrupt draft */ }
}

/* ------------------------------------------------------------------------ *
 * 15. VALIDATION
 * ------------------------------------------------------------------------ */

function setFieldError(fieldId, message){
  const errEl = $("err-" + fieldId);
  if(errEl) errEl.textContent = message;
  const input = $(fieldId);
  const wrapper = input?.closest(".field") || input?.closest("fieldset");
  wrapper?.classList.add("invalid");
}

function clearFieldError(fieldId){
  const errEl = $("err-" + fieldId);
  if(errEl) errEl.textContent = "";
  const input = $(fieldId);
  const wrapper = input?.closest(".field") || input?.closest("fieldset");
  wrapper?.classList.remove("invalid");
}

function validateForm(){
  const d = currentFormData();
  let valid = true;

  ["selectedDate","selectedTime","studentName","studentId","semester","email","phone","location","topic"]
    .forEach(clearFieldError);

  if(!d.studentName){ setFieldError("studentName", "Student name is required."); valid = false; }
  if(!d.studentId){ setFieldError("studentId", "Student ID is required."); valid = false; }
  if(!d.semester){ setFieldError("semester", "Please select a semester."); valid = false; }

  const emailOk = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(d.email);
  if(!emailOk){ setFieldError("email", "Enter a valid email address."); valid = false; }

  const phoneOk = /^\d{8,15}$/.test(d.phone.replace(/[\s-]/g, ""));
  if(!phoneOk){ setFieldError("phone", "Phone number must contain digits only."); valid = false; }

  if(!d.date){ setFieldError("selectedDate", "Please choose an advising date."); valid = false; }
  if(!d.time){ setFieldError("selectedTime", "Please choose an available time slot."); valid = false; }

  if(!d.location){ setFieldError("location", "Please enter a preferred location."); valid = false; }

  if(d.topic.length < TOPIC_MIN_CHARS){
    setFieldError("topic", `Please write at least ${TOPIC_MIN_CHARS} characters.`);
    valid = false;
  }

  if(d.date && d.time){
    const { bookedSet, blockedSet } = applyBufferRule(d.date);
    if(bookedSet.has(d.time)){
      showToast("This slot is already booked.", "error");
      setFieldError("selectedTime", "This slot was just taken — pick another.");
      valid = false;
    }else if(blockedSet.has(d.time)){
      showToast("This slot is unavailable because another advising session is scheduled within two hours.", "error");
      setFieldError("selectedTime", "Too close to another session — pick another slot.");
      valid = false;
    }
  }

  if(!valid) showToast("Please complete all required fields correctly.", "error");
  return valid;
}

/* ------------------------------------------------------------------------ *
 * 16. SUBMIT FLOW — validate -> confirm modal -> submit -> success screen
 * ------------------------------------------------------------------------ */

form.addEventListener("submit", (e) => {
  e.preventDefault();
  if(!validateForm()) return;
  openConfirmModal();
});

function openConfirmModal(){
  const d = currentFormData();
  $("modalName").textContent = d.studentName;
  $("modalDate").textContent = formatDateLong(d.date);
  $("modalTime").textContent = d.time;
  $("modalLocation").textContent = d.location;
  $("modalTopic").textContent = d.topic;
  showModal("confirmModal");
}

$("modalCancel").addEventListener("click", () => closeModal("confirmModal"));

$("modalConfirm").addEventListener("click", async () => {
  const d = currentFormData();
  $("modalConfirm").disabled = true;
  $("modalConfirm").textContent = "Booking…";

  // Re-validate against freshest data before committing (prevents race conditions)
  await fetchBookings();
  const { bookedSet, blockedSet } = applyBufferRule(d.date);
  if(bookedSet.has(d.time) || blockedSet.has(d.time)){
    closeModal("confirmModal");
    showToast("This slot is already booked.", "error");
    renderCalendar(); renderTimeSlots(); updateStatistics();
    $("modalConfirm").disabled = false;
    $("modalConfirm").textContent = "Confirm Booking";
    return;
  }

  try{
    await submitBookingToBackend(d);
    // Optimistically add to local state so the UI reflects it immediately
    state.bookings.push({ ...d, status: "Booked", timestamp: new Date().toISOString() });
    localStorage.setItem("advising_bookings_cache", JSON.stringify(state.bookings));
    closeModal("confirmModal");
    showToast("Booking successful.", "success");
    openSuccessModal(d);
    resetForm();
    // The POST above runs in "no-cors" mode, so its response body (which
    // would include the filed form's link) can't be read directly. Instead,
    // re-fetch the list (a normal CORS GET) and look up this booking's
    // "Form Link" column, which the backend fills in before responding.
    await refreshBookings();
    revealFiledFormLink_(d);
  }catch(err){
    console.error(err);
    closeModal("confirmModal");
    showToast("Booking failed — please try again.", "error");
  }finally{
    $("modalConfirm").disabled = false;
    $("modalConfirm").textContent = "Confirm Booking";
  }
});

function resetForm(){
  form.reset();
  state.selectedDate = null;
  state.selectedTime = null;
  $("selectedDate").value = "";
  $("selectedTime").value = "";
  $("charCount").textContent = "0";
  localStorage.removeItem("advising_draft");
  renderCalendar();
  renderTimeSlots();
  updateStatistics();
  updateSummary();
  updateProgress();
}

/* ------------------------------------------------------------------------ *
 * 17. MODALS
 * ------------------------------------------------------------------------ */

function showModal(id){
  const modal = $(id);
  modal.hidden = false;
  document.body.style.overflow = "hidden";
  modal.querySelector(".btn-primary, .btn-ghost")?.focus();
}

function closeModal(id){
  $(id).hidden = true;
  document.body.style.overflow = "";
}

$("confirmModal").addEventListener("click", (e) => { if(e.target.id === "confirmModal") closeModal("confirmModal"); });
$("successModal").addEventListener("click", (e) => { if(e.target.id === "successModal") closeModal("successModal"); });
document.addEventListener("keydown", (e) => {
  if(e.key === "Escape"){ closeModal("confirmModal"); closeModal("successModal"); }
});

let lastSuccessBooking = null;

function openSuccessModal(bookingData){
  lastSuccessBooking = bookingData;
  $("qrcode").innerHTML = "";
  const qrPayload = `Student: ${bookingData.studentName}\nID: ${bookingData.studentId}\nDate: ${bookingData.date}\nTime: ${bookingData.time}\nLocation: ${bookingData.location}`;
  generateQRCode("qrcode", qrPayload);
  $("formLinkRow").hidden = true;
  $("formLinkPending").classList.remove("hide");
  showModal("successModal");
}

// Finds this booking in the freshly-refreshed list and, if the backend has
// already filed its PDF (see appscript.gs generateAndFileAdvisingForm_),
// reveals the "View your filed advising form" link. If it's not there yet
// (e.g. Drive was briefly slow), the pending note just stays as-is — the
// form is still viewable straight from the student's Drive folder.
function revealFiledFormLink_(bookingData){
  const match = state.bookings.find((b) =>
    b.studentId === bookingData.studentId && b.date === bookingData.date && b.time === bookingData.time
  );
  if(match && match.formLink){
    $("formLinkAnchor").href = match.formLink;
    $("formLinkRow").hidden = false;
    $("formLinkPending").classList.add("hide");
  }else{
    $("formLinkPending").textContent = "Your form is being filed — it'll appear in your advising folder shortly.";
  }
}

$("successDone").addEventListener("click", () => closeModal("successModal"));

/* ------------------------------------------------------------------------ *
 * 18. QR CODE / PDF / PRINT
 * ------------------------------------------------------------------------ */

function generateQRCode(containerId, text){
  if(typeof QRCode === "undefined"){
    $(containerId).textContent = "QR code library unavailable.";
    return;
  }
  new QRCode($(containerId), { text, width: 140, height: 140, colorDark: "#131A3A", colorLight: "#ffffff" });
}

$("pdfBtn").addEventListener("click", downloadPDF);
function downloadPDF(){
  if(!lastSuccessBooking || typeof window.jspdf === "undefined"){
    showToast("PDF generation unavailable.", "error");
    return;
  }
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF();
  const b = lastSuccessBooking;

  doc.setFontSize(16);
  doc.text("Jakarta International University", 20, 22);
  doc.setFontSize(12);
  doc.text("Academic Advising Session — Confirmation", 20, 30);
  doc.setDrawColor(79,70,229);
  doc.line(20, 34, 190, 34);

  doc.setFontSize(11);
  const lines = [
    `Student Name: ${b.studentName}`,
    `Student ID: ${b.studentId}`,
    `Semester: ${b.semester}`,
    `Date: ${formatDateLong(b.date)}`,
    `Time: ${b.time}`,
    `Location: ${b.location}`,
    `Discussion Topic: ${b.topic}`,
    `Booked at: ${new Date().toLocaleString()}`,
  ];
  lines.forEach((line, i) => doc.text(line, 20, 46 + i * 8));

  const canvas = document.querySelector("#qrcode canvas");
  if(canvas){
    const imgData = canvas.toDataURL("image/png");
    doc.addImage(imgData, "PNG", 140, 40, 40, 40);
  }

  doc.save(`advising-confirmation-${b.studentId || "student"}.pdf`);
}

$("printBtn").addEventListener("click", printConfirmation);
function printConfirmation(){
  if(!lastSuccessBooking) return;
  const b = lastSuccessBooking;
  const w = window.open("", "_blank", "width=480,height=640");
  w.document.write(`
    <html><head><title>Advising Confirmation</title>
    <style>body{font-family:sans-serif;padding:32px;color:#131A3A;} h1{font-size:18px;} dl{display:grid;grid-template-columns:120px 1fr;gap:8px;font-size:13px;} dt{color:#666;}</style>
    </head><body>
    <h1>Academic Advising Session — Confirmation</h1>
    <dl>
      <dt>Student</dt><dd>${escapeHTML(b.studentName)}</dd>
      <dt>Student ID</dt><dd>${escapeHTML(b.studentId)}</dd>
      <dt>Semester</dt><dd>${escapeHTML(b.semester)}</dd>
      <dt>Date</dt><dd>${formatDateLong(b.date)}</dd>
      <dt>Time</dt><dd>${escapeHTML(b.time)}</dd>
      <dt>Location</dt><dd>${escapeHTML(b.location)}</dd>
      <dt>Topic</dt><dd>${escapeHTML(b.topic)}</dd>
    </dl>
    </body></html>
  `);
  w.document.close();
  w.focus();
  w.print();
}

function escapeHTML(str=""){
  return str.replace(/[&<>"']/g, (c) => ({ "&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;" }[c]));
}

/* ------------------------------------------------------------------------ *
 * 19. TOASTS
 * ------------------------------------------------------------------------ */

function showToast(message, type = "info"){
  const stack = $("toastStack");
  const toast = document.createElement("div");
  toast.className = `toast ${type}`;
  toast.setAttribute("role", "status");
  toast.textContent = message;
  stack.appendChild(toast);
  setTimeout(() => toast.remove(), 4000);
}

/* ------------------------------------------------------------------------ *
 * 20. DARK MODE
 * ------------------------------------------------------------------------ */

function restoreDarkMode(){
  const saved = localStorage.getItem("advising_theme");
  const prefersDark = window.matchMedia?.("(prefers-color-scheme: dark)").matches;
  const theme = saved || (prefersDark ? "dark" : "light");
  document.documentElement.setAttribute("data-theme", theme);
  $("darkModeToggle").setAttribute("aria-pressed", String(theme === "dark"));
}

$("darkModeToggle").addEventListener("click", () => {
  const current = document.documentElement.getAttribute("data-theme");
  const next = current === "dark" ? "light" : "dark";
  document.documentElement.setAttribute("data-theme", next);
  localStorage.setItem("advising_theme", next);
  $("darkModeToggle").setAttribute("aria-pressed", String(next === "dark"));
});

/* ------------------------------------------------------------------------ *
 * 21. MISC EVENT BINDINGS
 * ------------------------------------------------------------------------ */

function bindStaticEvents(){
  renderSchedulePanel();
}

function hideLoadingOverlay(){
  setTimeout(() => $("loadingOverlay").classList.add("hide"), 350);
}

// ═══════════════════════════════════════════════════════════════════════
//  UPSKILLS ACADEMY — Booking Backend (Google Apps Script)
//
//  SETUP STEPS:
//  1. Go to https://script.google.com → New Project
//  2. Paste this entire file into the editor (replace the placeholder code)
//  3. In Project Settings (⚙ gear icon), set Timezone to "America/Los_Angeles"
//  4. Click Deploy → New deployment → Web app
//     • Execute as: Me
//     • Who has access: Anyone
//  5. Copy the Web app URL
//  6. Paste that URL into schedule/index.html where it says APPS_SCRIPT_URL
// ═══════════════════════════════════════════════════════════════════════

const CONFIG = {
  calendarId:     'primary',           // 'primary' = your main Google Calendar
  timezone:       'America/Los_Angeles',
  workingStart:   9,                   // 9 AM
  workingEnd:     17,                  // 5 PM
  workingDays:    [1, 2, 3, 4, 5],    // 0=Sun  1=Mon … 6=Sat
  slotInterval:   30,                  // minutes between slot start times
  minNoticeHours: 24,                  // minimum advance booking (hours)
  maxDaysAhead:   30,                  // how far ahead people can book (days)
  yourName:       'Aly Owens',
  schoolName:     'Upskills Academy',
};

const SESSION_TYPES = {
  discovery: { label: 'Discovery Call',        duration: 20 },
  coaching:  { label: '1:1 Coaching Session',  duration: 60 },
};

// ── ROUTING ─────────────────────────────────────────────────────────────

function doGet(e) {
  const p = e.parameter;
  let result;
  try {
    switch (p.action) {
      case 'month': result = getAvailableDates(+p.year, +p.month, +p.duration); break;
      case 'slots': result = getAvailableSlots(p.date, +p.duration);            break;
      case 'book':  result = createBooking(JSON.parse(p.data));                 break;
      default:      result = { error: 'Unknown action' };
    }
  } catch (err) {
    result = { error: err.message };
  }
  return jsonpResponse(result, p.callback);
}

function jsonpResponse(data, callback) {
  const json = JSON.stringify(data);
  // JSONP: wrap in callback function so static sites can call without CORS issues
  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

// ── AVAILABILITY ─────────────────────────────────────────────────────────

function getAvailableDates(year, month, duration) {
  const cal    = CalendarApp.getCalendarById(CONFIG.calendarId);
  const start  = new Date(year, month - 1, 1, 0, 0, 0);
  const end    = new Date(year, month, 0, 23, 59, 59);
  const events = cal.getEvents(start, end);
  const busy   = events.map(ev => ({ s: ev.getStartTime().getTime(), e: ev.getEndTime().getTime() }));

  const now     = new Date();
  const minTime = now.getTime() + CONFIG.minNoticeHours * 3600000;
  const maxTime = now.getTime() + CONFIG.maxDaysAhead * 86400000;
  const days    = new Date(year, month, 0).getDate();
  const result  = [];

  for (let d = 1; d <= days; d++) {
    const date = new Date(year, month - 1, d);
    if (!CONFIG.workingDays.includes(date.getDay())) continue;
    if (date.getTime() > maxTime) break;
    if (_hasSlot(year, month, d, duration, busy, minTime)) {
      result.push(fmt(date, 'yyyy-MM-dd'));
    }
  }
  return { dates: result };
}

function getAvailableSlots(dateStr, duration) {
  const [y, m, d] = dateStr.split('-').map(Number);
  const cal    = CalendarApp.getCalendarById(CONFIG.calendarId);
  const start  = new Date(y, m - 1, d, CONFIG.workingStart, 0);
  const end    = new Date(y, m - 1, d, CONFIG.workingEnd, 0);
  const events = cal.getEvents(start, end);
  const busy   = events.map(ev => ({ s: ev.getStartTime().getTime(), e: ev.getEndTime().getTime() }));
  const minTime = new Date().getTime() + CONFIG.minNoticeHours * 3600000;
  const slots   = [];

  for (let mins = CONFIG.workingStart * 60; mins + duration <= CONFIG.workingEnd * 60; mins += CONFIG.slotInterval) {
    const ss = new Date(y, m - 1, d, ~~(mins / 60), mins % 60);
    const se = new Date(ss.getTime() + duration * 60000);
    if (ss.getTime() < minTime) continue;
    if (busy.some(b => ss.getTime() < b.e && se.getTime() > b.s)) continue;
    slots.push({ start: fmt(ss, 'h:mm a'), end: fmt(se, 'h:mm a'), startISO: ss.toISOString() });
  }
  return { slots };
}

function _hasSlot(y, m, d, duration, busy, minTime) {
  for (let mins = CONFIG.workingStart * 60; mins + duration <= CONFIG.workingEnd * 60; mins += CONFIG.slotInterval) {
    const ss = new Date(y, m - 1, d, ~~(mins / 60), mins % 60);
    const se = new Date(ss.getTime() + duration * 60000);
    if (ss.getTime() < minTime) continue;
    if (!busy.some(b => ss.getTime() < b.e && se.getTime() > b.s)) return true;
  }
  return false;
}

// ── BOOKING ──────────────────────────────────────────────────────────────

function createBooking(data) {
  const { name, email, sessionType, startISO, notes } = data;
  if (!SESSION_TYPES[sessionType]) throw new Error('Invalid session type');

  const session   = SESSION_TYPES[sessionType];
  const startTime = new Date(startISO);
  const endTime   = new Date(startTime.getTime() + session.duration * 60000);
  const cal       = CalendarApp.getCalendarById(CONFIG.calendarId);

  cal.createEvent(
    `${session.label} — ${name}`,
    startTime, endTime,
    {
      description: `Session: ${session.label}\nGuest: ${name} <${email}>${notes ? '\n\nNotes:\n' + notes : ''}`,
      guests:      email,
      sendInvites: true,
    }
  );

  const dateStr = fmt(startTime, 'EEEE, MMMM d, yyyy');
  const timeStr = fmt(startTime, 'h:mm a') + ' Pacific Time';

  GmailApp.sendEmail(
    email,
    `Confirmed: ${session.label} with ${CONFIG.yourName} — ${CONFIG.schoolName}`,
    `Hi ${name},\n\nYour ${session.label} is confirmed!\n\n` +
    `Date:     ${dateStr}\nTime:     ${timeStr}\nDuration: ${session.duration} minutes\n\n` +
    `A Google Calendar invite has been sent to ${email}.\n\n` +
    (notes ? `Your notes: "${notes}"\n\n` : '') +
    `Looking forward to our session!\n\n${CONFIG.yourName}\n${CONFIG.schoolName}`,
    { name: `${CONFIG.yourName} — ${CONFIG.schoolName}` }
  );

  return { success: true };
}

function fmt(date, pattern) {
  return Utilities.formatDate(date, CONFIG.timezone, pattern);
}

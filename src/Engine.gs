/**
 * Engine.gs — the pure rules engine (ARCHITECTURE.md §6).
 * Please don't edit — use the Start Here checkboxes.
 *
 * No Google APIs in this file: it takes plain objects + `now` and returns changes,
 * events and emails. The same file runs in Node (tests/run.js, TZ=Asia/Kolkata),
 * so dates are built from local getters and checked by duck typing (vm realms differ).
 */

// ---------------------------------------------------------------- constants

var ENGINE_STATES = { OPEN: 'Open', DONE: 'Done', LATE: 'Done late', MISSED: 'Missed', EXCUSED: 'Excused' };
var ENGINE_ACTIONS = ['Chased', 'Excused', 'Blocker'];
var ENGINE_PROOF = { TICKET: 'Ticket ID', TEXT: 'WhatsApp text' };

// Cycle History headers (§4.7, exact order) ↔ object keys.
var ENGINE_CYCLE_FIELDS = [
  ['Cycle ID', 'cycleId'],
  ['Task ID', 'taskId'],
  ['Task', 'task'],
  ['Employee', 'employee'],
  ['Frequency', 'frequency'],
  ['Proof Type', 'proofType'],
  ['Scheduled', 'scheduled'],
  ['Due At', 'dueAt'],
  ['Visible From', 'visibleFrom'],
  ['Closes At', 'closesAt'],
  ['State', 'state'],
  ['Completed At', 'completedAt'],
  ['Completed By', 'completedBy'],
  ['Account', 'account'],
  ['Proof', 'proof'],
  ['Flag', 'flag'],
  ['Reminder Sent At', 'reminderSentAt'],
  ['Manager Alerted At', 'managerAlertedAt'],
  ['Manager Action', 'managerAction'],
  ['Action At', 'actionAt'],
  ['Action Via', 'actionVia'],
  ['Action Note', 'actionNote'],
  ['Escalated At', 'escalatedAt'],
  ['Escalation Reason', 'escalationReason'],
  ['Token', 'token'],
  ['Created At', 'createdAt'],
  ['Resolved Notified At', 'resolvedNotifiedAt'], // added later: new columns always go last, so older ones never shift
  ['Upcoming Sent At', 'upcomingSentAt'],
  ['Overdue Sent At', 'overdueSentAt'],
  ['Action Notified', 'actionNotified'],            // "<action>|<action time ms>" the employee was last told about
  ['Lead Resolved At', 'leadResolvedAt']
];

// Cycle fields that hold a Date (or null).
var ENGINE_CYCLE_DATE_KEYS = ['scheduled', 'dueAt', 'visibleFrom', 'closesAt', 'completedAt',
  'reminderSentAt', 'managerAlertedAt', 'actionAt', 'escalatedAt', 'createdAt', 'resolvedNotifiedAt',
  'upcomingSentAt', 'overdueSentAt', 'leadResolvedAt'];

// A "resolved" email covers completions from the last 7 days only (no flood of old items).
var ENGINE_RESOLVED_WINDOW_DAYS = 7;

// "Upcoming" / "Overdue" employee emails only for cycles that became visible / due in the last
// 3 days, so switching the feature on never mails old items.
var ENGINE_EMP_WINDOW_DAYS = 3;

// Employee email kinds (one digest per employee per run), in display order.
var ENGINE_EMP_KINDS = ['NEW_TASK', 'ACTED', 'OVERDUE', 'DUE', 'UPCOMING'];

// Settings tab labels (§4.5): [label, key, type, default].
var ENGINE_SETTING_LABELS = [
  ['Daily due time', 'dailyDue', 'time', '11:00'],
  ['Daily manager alert time', 'dailyAlert', 'time', '12:00'],
  ['Daily cycle closes at', 'dailyClose', 'time', '23:59'],
  ['Portal due time', 'portalDue', 'time', '17:00'],
  ['Portal manager alert time', 'portalAlert', 'time', '18:00'],
  ['Show portal tasks days before due', 'showBeforeDays', 'int', 3],
  ['Employee reminder time', 'reminderTime', 'time', '09:30'],
  ['Remind for daily task', 'remindDaily', 'bool', 'No'],
  ['Leadership escalation time', 'leadTime', 'time', '12:00'],
  ['Extra grace days (7-day)', 'grace7', 'int', 0],
  ['Extra grace days (15-day)', 'grace15', 'int', 0],
  ['Extra grace days (30-day)', 'grace30', 'int', 0],
  ['Escalate if manager did not act but task done', 'escalateIfDoneNoAction', 'bool', 'No'],
  ['Working days', 'workingDays', 'days', 'Mon, Tue, Wed, Thu, Fri, Sat'],
  ['Min ticket length', 'minTicketLen', 'int', 3],
  ['Min WhatsApp text length', 'minWhatsAppLen', 'int', 10],
  ['Max catch-up days', 'maxCatchUpDays', 'int', 14],
  ['Email mode', 'emailMode', 'mode', 'Live'],
  ['Email quota reserve', 'quotaReserve', 'int', 5],
  ['Sender name', 'senderName', 'text', 'Allo Task Tracker'],
  ['Web app URL', 'webAppUrl', 'text', ''],
  ['Time zone', 'timeZone', 'text', 'Asia/Kolkata'],
  ['Main-Sheet-only tasks', 'mainOnlyTasks', 'list', 'T-005']
];

// Parsed default settings (no team, no holidays). Filled in after the parsers below are defined.
var ENGINE_DEFAULTS = null;

var ENGINE_DAY_NAMES = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
var ENGINE_MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
var ENGINE_HOUR_MS = 3600000;
var ENGINE_DAY_MS = 86400000;

// ---------------------------------------------------------------- date helpers

function eng_isDate(v) {
  return !!v && typeof v === 'object' && typeof v.getTime === 'function' && !isNaN(v.getTime());
}

function eng_dateOnly(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function eng_addDays(d, n) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
}

function eng_daysBetween(a, b) {
  return Math.round((eng_dateOnly(b).getTime() - eng_dateOnly(a).getTime()) / ENGINE_DAY_MS);
}

function eng_pad(n) {
  return (n < 10 ? '0' : '') + n;
}

function eng_ymd(d) {
  return d.getFullYear() + '-' + eng_pad(d.getMonth() + 1) + '-' + eng_pad(d.getDate());
}

/** Date + 'HH:mm' → Date on that day at that local time. */
function eng_atTime(date, hhmm) {
  var p = String(hhmm || '00:00').split(':');
  return new Date(date.getFullYear(), date.getMonth(), date.getDate(), Number(p[0]) || 0, Number(p[1]) || 0);
}

/** Accepts a Date, 'yyyy-MM-dd', or any string Date can parse. Returns a Date or null. */
function eng_parseDate(v) {
  if (eng_isDate(v)) return new Date(v.getTime());
  if (v === null || v === undefined || v === '') return null;
  var m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(String(v).trim());
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  var d = new Date(v);
  return isNaN(d.getTime()) ? null : d;
}

function eng_isWorkingDay(d, s) {
  return s.workingDays.indexOf(d.getDay()) !== -1 && !s.holidays.has(eng_ymd(d));
}

function eng_nextWorkingDayOnOrAfter(d, s) {
  var x = eng_dateOnly(d);
  for (var i = 0; i < 400 && !eng_isWorkingDay(x, s); i++) x = eng_addDays(x, 1);
  return x;
}

/** Moves forward n working days from d's date (n = 0 returns d's date). */
function eng_addWorkingDays(d, n, s) {
  var x = eng_dateOnly(d);
  for (var count = 0, guard = 0; count < n && guard < 1000; guard++) {
    x = eng_addDays(x, 1);
    if (eng_isWorkingDay(x, s)) count++;
  }
  return x;
}

function eng_fmtDate(d) {
  return ENGINE_DAY_NAMES[d.getDay()] + ' ' + d.getDate() + ' ' + ENGINE_MONTH_NAMES[d.getMonth()];
}

function eng_fmtTime(d) {
  return eng_pad(d.getHours()) + ':' + eng_pad(d.getMinutes());
}

function eng_fmtDateTime(d) {
  return eng_fmtDate(d) + ', ' + eng_fmtTime(d);
}

/** "45 min", "3 h 10 min", "2 d 4 h". */
function eng_fmtDuration(ms) {
  var mins = Math.max(0, Math.floor(ms / 60000));
  if (mins < 60) return mins + ' min';
  var h = Math.floor(mins / 60), m = mins % 60;
  if (h < 24) return h + ' h' + (m ? ' ' + m + ' min' : '');
  var d = Math.floor(h / 24), rh = h % 24;
  return d + ' d' + (rh ? ' ' + rh + ' h' : '');
}

// ---------------------------------------------------------------- parsing

function eng_parseValue(v, type) {
  if (v === null || v === undefined || v === '') return null;
  switch (type) {
    case 'time': return eng_parseTime(v);
    case 'int': {
      var n = Number(v);
      return isFinite(n) && n >= 0 ? Math.floor(n) : null;
    }
    case 'bool': return eng_parseBool(v);
    case 'days': return eng_parseDays(v);
    case 'mode': return /log/i.test(String(v)) ? 'Log only' : 'Live';
    case 'list': return eng_parseIdList(v);
    default: return String(v).trim();
  }
}

/** 'T-005, T-007' → ['T-005', 'T-007'] (upper case). "none" or "-" → []. */
function eng_parseIdList(v) {
  if (Array.isArray(v)) return v.map(function (x) { return String(x).trim().toUpperCase(); }).filter(String);
  var t = String(v).trim();
  if (/^(none|no|-|—)$/i.test(t)) return [];
  return t.split(/[\s,;]+/).map(function (x) { return x.trim().toUpperCase(); }).filter(function (x) { return x; });
}

/** Time cell or text → 'HH:mm' (null if unreadable). */
function eng_parseTime(v) {
  if (eng_isDate(v)) return eng_fmtTime(v);
  if (typeof v === 'number' && v >= 0 && v < 1) {
    var mins = Math.round(v * 1440);
    return eng_pad(Math.floor(mins / 60)) + ':' + eng_pad(mins % 60);
  }
  var m = /^(\d{1,2})[:.](\d{2})/.exec(String(v).trim());
  if (!m || Number(m[1]) > 23 || Number(m[2]) > 59) return null;
  return eng_pad(Number(m[1])) + ':' + m[2];
}

function eng_parseBool(v) {
  if (v === true || v === false) return v;
  var t = String(v).trim().toLowerCase();
  if (['yes', 'y', 'true', '1', 'on'].indexOf(t) !== -1) return true;
  if (['no', 'n', 'false', '0', 'off'].indexOf(t) !== -1) return false;
  return null;
}

/** Active flags: only an explicit false/No turns something off (blank = active). */
function eng_parseActive(v) {
  if (v === undefined || v === null || v === '') return true;
  return eng_parseBool(v) !== false;
}

/** 'Mon, Tue, Sat' or 'Mon-Sat' or [1,2] → sorted day numbers (0 = Sunday). */
function eng_parseDays(v) {
  var out = [];
  var idx = function (name) {
    return ENGINE_DAY_NAMES.map(function (x) { return x.toLowerCase(); })
      .indexOf(String(name).trim().slice(0, 3).toLowerCase());
  };
  if (Array.isArray(v)) {
    v.forEach(function (x) {
      var n = typeof x === 'number' ? x : idx(x);
      if (n >= 0 && n <= 6 && out.indexOf(n) === -1) out.push(n);
    });
  } else {
    var text = String(v).trim();
    var range = /^([a-z]+)\s*[-–]\s*([a-z]+)$/i.exec(text);
    if (range) {
      var a = idx(range[1]), b = idx(range[2]);
      if (a >= 0 && b >= 0) for (var i = a; ; i = (i + 1) % 7) { out.push(i); if (i === b) break; }
    } else {
      text.split(/[\s,;\/]+/).forEach(function (name) {
        var n = idx(name);
        if (n >= 0 && out.indexOf(n) === -1) out.push(n);
      });
    }
  }
  out.sort();
  return out.length ? out : null;
}

/** 'Daily' → {periodDays:null}; 'Every 7 days' / 7 → {periodDays:7}; else null. */
function eng_parseFrequency(v) {
  if (typeof v === 'number' && v > 0) return { label: 'Every ' + v + ' days', periodDays: Math.floor(v) };
  var t = String(v === undefined || v === null ? '' : v).trim();
  if (/^daily$/i.test(t)) return { label: 'Daily', periodDays: null };
  var m = /every\s*(\d+)\s*day/i.exec(t) || /^(\d+)$/.exec(t);
  if (m && Number(m[1]) > 0) {
    var n = Number(m[1]);
    return n === 1 ? { label: 'Daily', periodDays: null } : { label: 'Every ' + n + ' days', periodDays: n };
  }
  return null;
}

function eng_isTicket(proofType) {
  return !/whats|text|message/i.test(String(proofType || ''));
}

function eng_normProofType(v) {
  return eng_isTicket(v) ? ENGINE_PROOF.TICKET : ENGINE_PROOF.TEXT;
}

/** Looks a label up in a raw settings object: exact label, then loose match, then camelKey. */
function eng_lookupLabel(raw, label, key) {
  if (Object.prototype.hasOwnProperty.call(raw, label)) return raw[label];
  var norm = function (x) { return String(x).trim().toLowerCase().replace(/\s+/g, ' '); };
  var want = norm(label);
  for (var k in raw) {
    if (Object.prototype.hasOwnProperty.call(raw, k) && norm(k) === want) return raw[k];
  }
  return Object.prototype.hasOwnProperty.call(raw, key) ? raw[key] : undefined;
}

/**
 * raw: {label: value} from Settings A:C (camelKeys also accepted, handy for tests).
 * team: rows [name, role, email, active] or objects. holidays: Dates / 'yyyy-MM-dd' / [date, name] rows.
 * Returns the parsed settings; it also carries `team` (normalized) and `holidays` (Set of 'yyyy-MM-dd').
 */
function eng_parseSettings(raw, team, holidays) {
  raw = eng_rowsToObject(raw);
  var s = {};
  ENGINE_SETTING_LABELS.forEach(function (row) {
    var parsed = eng_parseValue(eng_lookupLabel(raw, row[0], row[1]), row[2]);
    s[row[1]] = parsed === null ? eng_parseValue(row[3], row[2]) : parsed;
  });
  if (s.webAppUrl === null) s.webAppUrl = '';
  s.graceDays = { 7: s.grace7, 15: s.grace15, 30: s.grace30 };
  s.holidays = eng_parseHolidays(holidays);
  s.team = eng_parseTeam(team);
  return s;
}

/** Settings A:C rows [label, value, note] → {label: value}; objects pass through. */
function eng_rowsToObject(raw) {
  if (!Array.isArray(raw)) return raw || {};
  var o = {};
  raw.forEach(function (r) {
    if (Array.isArray(r) && r[0] !== '' && r[0] !== null && r[0] !== undefined) o[String(r[0]).trim()] = r[1];
  });
  return o;
}

function eng_parseHolidays(rows) {
  var set = new Set();
  (rows || []).forEach(function (r) {
    var v = Array.isArray(r) ? r[0] : (r && !eng_isDate(r) && typeof r === 'object' ? r.date : r);
    var d = eng_parseDate(v);
    if (d) set.add(eng_ymd(d));
  });
  return set;
}

function eng_parseTeam(rows) {
  var roles = { employee: 'Employee', manager: 'Manager', leadership: 'Leadership' };
  var out = [];
  (rows || []).forEach(function (r) {
    var o = Array.isArray(r) ? { name: r[0], role: r[1], email: r[2], active: r[3] } : (r || {});
    var name = String(o.name || '').trim();
    if (!name) return;
    out.push({
      name: name,
      role: roles[String(o.role || '').trim().toLowerCase()] || 'Employee',
      email: String(o.email || '').trim(),
      active: eng_parseActive(o.active)
    });
  });
  return out;
}

/** Task Master row (object) → engine task. `valid` is false when a required field is missing. */
function eng_makeTask(raw) {
  raw = raw || {};
  var f = eng_parseFrequency(raw.frequency);
  var start = eng_parseDate(raw.startDate);
  var t = {
    id: String(raw.id || '').trim(),
    name: String(raw.name || '').trim(),
    employee: String(raw.employee || '').trim(),
    frequency: f ? f.label : String(raw.frequency || '').trim(),
    periodDays: f ? f.periodDays : null,
    proofType: eng_normProofType(raw.proofType),
    startDate: start ? eng_dateOnly(start) : null,
    hint: String(raw.hint || '').trim(),
    active: eng_parseActive(raw.active)
  };
  t.valid = !!(t.id && t.employee && f && start);
  return t;
}

/** A multi-line paste spills one line per row; join the non-empty lines back into one line. */
function eng_joinPastedLines(values) {
  return (values || [])
    .map(function (v) { return v === null || v === undefined ? '' : String(v).trim(); })
    .filter(function (v) { return v !== ''; })
    .join(' ');
}

function eng_randomToken() {
  var out = '';
  for (var i = 0; i < 16; i++) out += Math.floor(Math.random() * 16).toString(16);
  return out;
}

ENGINE_DEFAULTS = eng_parseSettings({}, [], []);

// ---------------------------------------------------------------- schedule

/** Scheduled dates (00:00) of a task between two dates, inclusive. */
function eng_schedule(task, fromDate, toDate, s) {
  var out = [];
  if (!task.startDate) return out;
  var start = eng_dateOnly(task.startDate);
  var from = eng_dateOnly(fromDate);
  if (from < start) from = start;
  var to = eng_dateOnly(toDate);
  if (from > to) return out;
  if (!task.periodDays) {
    for (var d = from; d <= to; d = eng_addDays(d, 1)) if (eng_isWorkingDay(d, s)) out.push(d);
    return out;
  }
  var n = task.periodDays;
  for (var k = Math.ceil(eng_daysBetween(start, from) / n); ; k++) {
    var x = eng_addDays(start, k * n);
    if (x > to) break;
    out.push(x);
  }
  return out;
}

/** {dueAt, visibleFrom, closesAt} for one scheduled date. */
function eng_cycleTimes(task, scheduled, s) {
  var day = eng_dateOnly(scheduled);
  if (!task.periodDays) {
    return {
      dueAt: eng_atTime(day, s.dailyDue),
      visibleFrom: day,
      closesAt: eng_atTime(day, s.dailyClose)
    };
  }
  // Due date moves to the next working day; the Cycle ID keeps the scheduled date.
  var dueDay = eng_nextWorkingDayOnOrAfter(day, s);
  var nextDueDay = eng_nextWorkingDayOnOrAfter(eng_addDays(day, task.periodDays), s);
  return {
    dueAt: eng_atTime(dueDay, s.portalDue),
    visibleFrom: eng_addDays(dueDay, -s.showBeforeDays),
    closesAt: eng_atTime(nextDueDay, s.portalDue)
  };
}

/** Manager alert and leadership times from a due time. */
function eng_deadlinesFromDue(dueAt, periodDays, s) {
  var alertAt = eng_atTime(dueAt, periodDays ? s.portalAlert : s.dailyAlert);
  if (alertAt <= dueAt) alertAt = new Date(dueAt.getTime() + ENGINE_HOUR_MS);
  var grace = periodDays ? (s.graceDays[periodDays] || 0) : 0;
  var l2At = eng_atTime(eng_addWorkingDays(alertAt, 1 + grace, s), s.leadTime);
  return { dueAt: dueAt, alertAt: alertAt, l2At: l2At };
}

function eng_deadlines(task, scheduled, s) {
  return eng_deadlinesFromDue(eng_cycleTimes(task, scheduled, s).dueAt, task.periodDays, s);
}

/** Deadlines for a stored cycle (uses its own Due At, so later Settings edits don't move it). */
function eng_cycleDeadlines(cycle, s) {
  var f = eng_parseFrequency(cycle.frequency);
  return eng_deadlinesFromDue(cycle.dueAt, f ? f.periodDays : null, s);
}

/**
 * The task's current scheduled date (latest one already visible, or the first one)
 * and the one after it.
 */
function eng_currentAndNext(task, now, s) {
  var today = eng_dateOnly(now);
  var n = task.periodDays || 1;
  var back = 2 * n + s.maxCatchUpDays + s.showBeforeDays + 20;
  var fwd = s.showBeforeDays + 2 * n + 30;
  var base = today > task.startDate ? today : task.startDate;
  var dates = eng_schedule(task, eng_addDays(today, -back), eng_addDays(base, fwd), s);
  if (!dates.length) return null;
  var idx = 0;
  for (var i = 0; i < dates.length; i++) {
    if (eng_cycleTimes(task, dates[i], s).visibleFrom <= now) idx = i;
    else break;
  }
  return { current: dates[idx], next: dates[idx + 1] || null };
}

/** The scheduled date that follows `after` (or null). */
function eng_nextScheduled(task, after, s) {
  var from = eng_addDays(after, 1);
  var list = eng_schedule(task, from, eng_addDays(from, (task.periodDays || 1) + 40), s);
  return list.length ? list[0] : null;
}

// ---------------------------------------------------------------- state helpers

/** Usable for planning: active and complete (tasks not built by eng_makeTask count if complete). */
function eng_taskUsable(task) {
  return !!(task && task.valid !== false && eng_parseActive(task.active) && task.id && task.employee &&
    eng_isDate(task.startDate));
}

function eng_cycleId(taskId, scheduled) {
  return taskId + '_' + eng_ymd(scheduled);
}

function eng_findCycle(state, cycleId) {
  for (var i = 0; i < state.cycles.length; i++) if (state.cycles[i].cycleId === cycleId) return state.cycles[i];
  return null;
}

function eng_findTask(state, taskId) {
  for (var i = 0; i < state.tasks.length; i++) if (state.tasks[i].id === taskId) return state.tasks[i];
  return null;
}

function eng_event(state, event, cycle, details) {
  if (!state.events) state.events = [];
  state.events.push({
    event: event,
    cycleId: cycle ? cycle.cycleId : '',
    employee: cycle ? cycle.employee : '',
    details: details || ''
  });
}

function eng_isDone(c) {
  return c.state === ENGINE_STATES.DONE || c.state === ENGINE_STATES.LATE;
}

/** Open or Missed: the task itself is still not done. */
function eng_isUnresolved(c) {
  return c.state === ENGINE_STATES.OPEN || c.state === ENGINE_STATES.MISSED;
}

function eng_newCycle(task, scheduled, s, now, tokenFn) {
  var t = eng_cycleTimes(task, scheduled, s);
  var c = {};
  ENGINE_CYCLE_FIELDS.forEach(function (f) { c[f[1]] = ''; });
  ENGINE_CYCLE_DATE_KEYS.forEach(function (k) { c[k] = null; });
  c.cycleId = eng_cycleId(task.id, scheduled);
  c.taskId = task.id;
  c.task = task.name;
  c.employee = task.employee;
  c.frequency = task.frequency;
  c.proofType = task.proofType;
  c.scheduled = eng_dateOnly(scheduled);
  c.dueAt = t.dueAt;
  c.visibleFrom = t.visibleFrom;
  c.closesAt = t.closesAt;
  c.state = ENGINE_STATES.OPEN;
  c.token = tokenFn();
  c.createdAt = new Date(now.getTime());
  return c;
}

/** Adds a cycle unless its ID already exists. Returns the new cycle or null. */
function eng_addCycle(state, task, scheduled, now, tokenFn) {
  var id = eng_cycleId(task.id, scheduled);
  if (eng_findCycle(state, id)) return null;
  var c = eng_newCycle(task, scheduled, state.settings, now, tokenFn);
  state.cycles.push(c);
  eng_event(state, 'CYCLE_CREATED', c, 'Due ' + eng_fmtDateTime(c.dueAt));
  return c;
}

// ---------------------------------------------------------------- planCycles / closeExpired

/**
 * Makes sure each active task has its current and next cycle, plus any missed gap
 * cycles since its newest one (capped at Max catch-up days). A task's first-ever
 * creation skips cycles that are already closed (no backfill).
 */
function eng_planCycles(state, now, tokenFn) {
  tokenFn = tokenFn || eng_randomToken;
  if (!state.events) state.events = [];
  var s = state.settings;
  var today = eng_dateOnly(now);
  var catchUp = [];

  state.tasks.forEach(function (task) {
    if (!eng_taskUsable(task)) return;
    var plan = eng_currentAndNext(task, now, s);
    if (!plan) return;
    var targets = [plan.current];
    if (plan.next) targets.push(plan.next);

    var newest = null;
    state.cycles.forEach(function (c) {
      if (c.taskId === task.id && eng_isDate(c.scheduled) && (!newest || c.scheduled > newest)) newest = c.scheduled;
    });

    if (!newest) {
      targets.forEach(function (d) {
        if (eng_cycleTimes(task, d, s).closesAt > now) eng_addCycle(state, task, d, now, tokenFn);
      });
      return;
    }

    var floor = eng_addDays(today, -s.maxCatchUpDays);
    var gaps = eng_schedule(task, eng_addDays(newest, 1), eng_addDays(plan.current, -1), s)
      .filter(function (d) { return d >= floor; });
    var made = 0;
    gaps.concat(targets).forEach(function (d) {
      if (d <= newest) return;
      var c = eng_addCycle(state, task, d, now, tokenFn);
      if (c && d < plan.current) made++;
    });
    if (made) catchUp.push(task.id + ' ×' + made);
  });

  if (catchUp.length) eng_event(state, 'CATCH_UP', null, 'Created missed cycles after downtime: ' + catchUp.join(', '));
}

/** Open cycles past their closing time become Missed. */
function eng_closeExpired(state, now) {
  state.cycles.forEach(function (c) {
    if (c.state === ENGINE_STATES.OPEN && eng_isDate(c.closesAt) && c.closesAt <= now) {
      c.state = ENGINE_STATES.MISSED;
      eng_event(state, 'MISSED', c, 'Not completed by ' + eng_fmtDateTime(c.closesAt));
    }
  });
}

// ---------------------------------------------------------------- proof

function eng_normTicket(v) {
  return String(v || '').trim().toUpperCase();
}

function eng_normText(v) {
  return String(v || '').trim().replace(/\s+/g, ' ').toLowerCase();
}

/** Non-blocking flag: reused ticket (any earlier cycle) or WhatsApp text equal to the last proof. */
function eng_proofFlag(state, cycle, text) {
  var earlier = state.cycles
    .filter(function (c) {
      return c.taskId === cycle.taskId && c.cycleId !== cycle.cycleId && eng_isDate(c.scheduled) && c.scheduled < cycle.scheduled;
    })
    .sort(function (a, b) { return b.scheduled - a.scheduled; });

  if (eng_isTicket(cycle.proofType)) {
    var t = eng_normTicket(text);
    for (var i = 0; i < earlier.length; i++) {
      if (earlier[i].proof !== '' && earlier[i].proof !== null && eng_normTicket(earlier[i].proof) === t) {
        return 'Same ticket as ' + eng_fmtDate(earlier[i].scheduled) + ' cycle';
      }
    }
    return '';
  }
  for (var j = 0; j < earlier.length; j++) {
    var p = earlier[j].proof;
    if (p === '' || p === null || p === undefined) continue;
    if (eng_normText(p) !== eng_normText(text)) return '';
    return j === 0
      ? 'Same text as previous day (' + eng_fmtDate(earlier[j].scheduled) + ')'
      : 'Same text as ' + eng_fmtDate(earlier[j].scheduled);
  }
  return '';
}

/** The next cycle (by schedule) of the same task, if it exists. */
function eng_nextCycleOf(state, cycle) {
  var best = null;
  state.cycles.forEach(function (c) {
    if (c.taskId === cycle.taskId && eng_isDate(c.scheduled) && c.scheduled > cycle.scheduled &&
        (!best || c.scheduled < best.scheduled)) best = c;
  });
  return best;
}

/** "Done ✓ 10:42 · next due Mon 14 Dec" (adds "(late)" for Done late). */
function eng_doneMessage(state, cycle) {
  var msg = 'Done ✓ ' + (eng_isDate(cycle.completedAt) ? eng_fmtTime(cycle.completedAt) : '') +
    (cycle.state === ENGINE_STATES.LATE ? ' (late)' : '');
  var next = eng_nextCycleOf(state, cycle);
  if (next) msg += ' · next due ' + eng_fmtDate(next.dueAt);
  return msg;
}

/**
 * Employee proof entry. Returns {ok, message, flag}.
 * tokenFn is optional (used only if the next cycle has to be created).
 */
function eng_applyProof(state, cycleId, rawText, now, account, tokenFn) {
  var s = state.settings;
  var c = eng_findCycle(state, cycleId);
  var reject = function (msg) {
    if (c) eng_event(state, 'REJECTED', c, msg);
    return { ok: false, message: '✗ ' + msg, flag: '' };
  };
  if (!c) return { ok: false, message: '✗ Unknown task row — please refresh', flag: '' };

  var text = String(rawText === null || rawText === undefined ? '' : rawText).trim();
  var ticket = eng_isTicket(c.proofType);
  var min = ticket ? s.minTicketLen : s.minWhatsAppLen;

  if (c.state === ENGINE_STATES.MISSED || c.state === ENGINE_STATES.EXCUSED) return reject('This cycle is closed');
  if (!text) return reject(ticket ? 'Empty — enter the Ticket ID' : 'Empty — paste the message you posted');
  if (text.length < min) {
    return reject(ticket
      ? 'Too short — a Ticket ID needs at least ' + min + ' characters'
      : 'Too short — paste the full WhatsApp message (at least ' + min + ' characters)');
  }
  if (eng_isDate(c.visibleFrom) && now < c.visibleFrom) return reject('Not due yet — opens ' + eng_fmtDate(c.visibleFrom));

  var flag = eng_proofFlag(state, c, text);

  if (eng_isDone(c)) {
    // The same proof again changes nothing and logs nothing.
    var norm = ticket ? eng_normTicket : eng_normText;
    if (norm(text) === norm(c.proof)) return { ok: true, message: eng_doneMessage(state, c), flag: c.flag || '' };
    // A second entry only corrects the proof; the completion time stays.
    var old = String(c.proof);
    c.proof = text;
    c.flag = flag;
    eng_event(state, 'PROOF_CORRECTED', c, old === text ? 'Same proof re-entered' : 'Proof changed from "' + old.slice(0, 40) + '"');
    if (flag && flag !== '') eng_event(state, 'FLAGGED', c, flag);
    return { ok: true, message: eng_doneMessage(state, c), flag: flag };
  }

  c.state = now <= c.dueAt ? ENGINE_STATES.DONE : ENGINE_STATES.LATE;
  c.completedAt = new Date(now.getTime());
  c.completedBy = c.employee;
  c.account = account || '';
  c.proof = text;
  c.flag = flag;
  eng_event(state, 'COMPLETED', c, c.state + ' at ' + eng_fmtTime(now) + ' · proof: ' + text.slice(0, 60));
  if (flag) eng_event(state, 'FLAGGED', c, flag);

  var task = eng_findTask(state, c.taskId);
  if (eng_taskUsable(task)) {
    var next = eng_nextScheduled(task, c.scheduled, s);
    if (next) eng_addCycle(state, task, next, now, tokenFn || eng_randomToken);
  }
  return { ok: true, message: eng_doneMessage(state, c), flag: flag };
}

// ---------------------------------------------------------------- manager action

/** Chased | Excused | Blocker (+ note). Returns {ok, message}. */
function eng_applyAction(state, cycleId, action, note, via, now) {
  var c = eng_findCycle(state, cycleId);
  if (!c) return { ok: false, message: '✗ Unknown item' };
  action = String(action || '').trim();
  note = String(note || '').trim();
  var match = ENGINE_ACTIONS.filter(function (a) { return a.toLowerCase() === action.toLowerCase(); })[0];
  if (!match) return { ok: false, message: '✗ Choose Chased, Excused or Blocker' };
  if (match === 'Excused' && !note) return { ok: false, message: '✗ Excused needs a note (the reason)' };

  if (c.managerAction === match) {
    if (!note || note === c.actionNote) {
      return { ok: true, message: 'Already recorded: ' + match + ' at ' + eng_fmtTime(c.actionAt) };
    }
    c.actionNote = note;
    eng_event(state, 'ACTION', c, match + ' · note updated: ' + note);
    return { ok: true, message: 'Note updated: ' + match };
  }

  var previous = c.managerAction;
  c.managerAction = match;
  if (!eng_isDate(c.actionAt)) c.actionAt = new Date(now.getTime()); // first action time is kept
  c.actionVia = via || '';
  c.actionNote = note;
  eng_event(state, 'ACTION', c, match + ' via ' + (via || '?') + (previous ? ' (was ' + previous + ')' : '') + (note ? ' · ' + note : ''));

  if (match === 'Excused' && eng_isUnresolved(c)) {
    c.state = ENGINE_STATES.EXCUSED;
    eng_event(state, 'EXCUSED', c, note);
  }
  return { ok: true, message: 'Recorded: ' + match + ' at ' + eng_fmtTime(now) };
}

// ---------------------------------------------------------------- emails

function eng_emailsOf(team, role) {
  return team
    .filter(function (p) { return p.active && p.role === role && p.email; })
    .map(function (p) { return p.email; });
}

/**
 * Builds the digests due now and claims them on the cycles (sets the sent-at fields).
 * Returns [{level, to, cc, cycles, reasons, employee?, items?}]. Nothing on non-working days.
 * EMP = ONE digest per employee per run; its `items` = [{kind, cycle, taskId, reason}] with kind in
 * ENGINE_EMP_KINDS (NEW_TASK, ACTED, OVERDUE, DUE, UPCOMING). Each item+kind is claimed once.
 * state.newTaskKnown = task IDs already known to be active (null/undefined on the very first run:
 * then every active task becomes the baseline and nothing is mailed for it).
 */
function eng_collectEmails(state, now) {
  var s = state.settings;
  var team = state.team || s.team || [];
  var out = [];
  var tasksById = {};
  state.tasks.forEach(function (t) { tasksById[t.id] = t; });
  var activeIds = state.tasks.filter(eng_taskUsable).map(function (t) { return t.id; });
  // First run of this code: today's active tasks, actions and overdue / visible cycles become the
  // baseline (marked as already told, nothing mailed), so switching the feature on never floods.
  if (!Array.isArray(state.newTaskKnown)) {
    state.newTaskKnown = activeIds.slice();
    eng_baselineEmpClaims(state, now);
  }
  if (!eng_isWorkingDay(now, s)) return out;
  var today = eng_ymd(now);
  var byDue = function (a, b) { return a.dueAt - b.dueAt; };
  // Cycles of a task whose Active box is unticked raise no emails.
  var inactive = function (c) {
    var t = tasksById[c.taskId];
    return !!t && !eng_parseActive(t.active);
  };
  var stamp = function () { return new Date(now.getTime()); };

  // ---- Employee digest (one per employee per run)
  var remindAt = eng_atTime(now, s.reminderTime);
  var empWindow = now.getTime() - ENGINE_EMP_WINDOW_DAYS * ENGINE_DAY_MS;
  var actWindow = now.getTime() - ENGINE_RESOLVED_WINDOW_DAYS * ENGINE_DAY_MS;
  var perEmp = {};
  var add = function (name, item) { (perEmp[name] = perEmp[name] || []).push(item); };
  var isPortal = function (c) { var f = eng_parseFrequency(c.frequency); return !!(f && f.periodDays); };

  // #1 New task: active now, not active at the last run.
  var known = {};
  state.newTaskKnown.forEach(function (id) { known[id] = true; });
  var newCycleIds = {};
  activeIds.forEach(function (id) {
    if (known[id]) return;
    var t = tasksById[id];
    var first = state.cycles.filter(function (c) {
      return c.taskId === id && c.state === ENGINE_STATES.OPEN && eng_isDate(c.dueAt);
    }).sort(byDue)[0] || null;
    if (first) newCycleIds[first.cycleId] = true;
    add(t.employee, { kind: 'NEW_TASK', taskId: id, task: t, cycle: first,
      reason: 'New task · ' + t.frequency + (first ? ' · first due ' + eng_fmtDateTime(first.dueAt) : '') });
  });
  state.newTaskKnown = activeIds.slice();

  state.cycles.forEach(function (c) {
    if (!eng_isDate(c.dueAt) || inactive(c)) return;
    var open = c.state === ENGINE_STATES.OPEN;
    // #6 Manager acted (Chased / Excused / Blocker): tell the employee once per action.
    if (c.managerAction && c.actionNotified !== eng_actionKey(c) && eng_isDate(c.actionAt) &&
        c.actionAt.getTime() >= actWindow && c.actionAt <= now) {
      add(c.employee, { kind: 'ACTED', cycle: c, prev: c.actionNotified || '',
        reason: c.managerAction + (c.actionNote ? ' · ' + c.actionNote : '') });
    }
    if (!open) return;
    // #4 Overdue: at the deadline, if not done (daily and portal).
    if (now >= c.dueAt && !eng_isDate(c.overdueSentAt) && c.dueAt.getTime() >= empWindow) {
      var alertAt = eng_cycleDeadlines(c, s).alertAt;
      add(c.employee, { kind: 'OVERDUE', cycle: c, alertAt: alertAt,
        reason: 'Overdue since ' + eng_fmtDateTime(c.dueAt) + (eng_isDate(c.managerAlertedAt) || now >= alertAt
          ? ' · your manager has been told' : ' · manager is told at ' + eng_fmtTime(alertAt)) });
    }
    if (now < remindAt) return;
    // #3 Due-day reminder (portal; daily only if "Remind for daily task" = Yes).
    if (!eng_isDate(c.reminderSentAt) && eng_ymd(c.dueAt) === today && now < c.dueAt && (isPortal(c) || s.remindDaily)) {
      add(c.employee, { kind: 'DUE', cycle: c, reason: 'Due today ' + eng_fmtTime(c.dueAt) });
    }
    // #2 Upcoming (portal only): the cycle has just appeared in their Sheet, due on a later day.
    if (isPortal(c) && !eng_isDate(c.upcomingSentAt) && eng_isDate(c.visibleFrom) && c.visibleFrom <= now &&
        c.visibleFrom.getTime() >= empWindow && eng_ymd(c.dueAt) > today) {
      add(c.employee, { kind: 'UPCOMING', cycle: c, quiet: !!newCycleIds[c.cycleId],
        reason: 'Due ' + eng_fmtDateTime(c.dueAt) });
    }
  });

  Object.keys(perEmp).forEach(function (name) {
    var person = team.filter(function (p) { return p.name === name && p.active && p.email; })[0];
    if (!person) {
      // No address: nothing is claimed, so everything (new-task notes too) goes once one is added.
      var ids = perEmp[name].filter(function (it) { return it.kind === 'NEW_TASK'; }).map(function (it) { return it.taskId; });
      state.newTaskKnown = state.newTaskKnown.filter(function (id) { return ids.indexOf(id) === -1; });
      return;
    }
    var items = perEmp[name];
    items.forEach(function (it) { eng_claimEmpItem(it, now); });
    // The "new task" note already shows its first cycle: its "upcoming" item stays on the email
    // (tagged quiet, so a revert clears it too) but is not shown.
    if (!items.some(function (it) { return !it.quiet; })) return;
    items.sort(function (a, b) {
      return ENGINE_EMP_KINDS.indexOf(a.kind) - ENGINE_EMP_KINDS.indexOf(b.kind) ||
        (a.cycle && b.cycle ? a.cycle.dueAt - b.cycle.dueAt : 0);
    });
    var cycles = [], reasons = {};
    items.forEach(function (it) {
      if (!it.cycle || it.quiet) return;
      if (cycles.indexOf(it.cycle) === -1) cycles.push(it.cycle);
      if (!reasons[it.cycle.cycleId]) reasons[it.cycle.cycleId] = it.reason;
    });
    out.push({ level: 'EMP', to: [person.email], cc: [], cycles: cycles, reasons: reasons, employee: name, items: items });
  });

  var managers = eng_emailsOf(team, 'Manager');
  var leaders = eng_emailsOf(team, 'Leadership');

  // MGR (L1): still not done one hour after the deadline.
  if (managers.length) {
    var l1 = [], r1 = {};
    state.cycles.forEach(function (c) {
      if (!eng_isUnresolved(c) || eng_isDate(c.managerAlertedAt) || !eng_isDate(c.dueAt) || inactive(c)) return;
      if (now < eng_cycleDeadlines(c, s).alertAt) return;
      c.managerAlertedAt = stamp();
      l1.push(c);
      r1[c.cycleId] = (c.state === ENGINE_STATES.MISSED ? 'Missed' : 'Not done') + ' — ' +
        eng_fmtDuration(now - c.dueAt) + ' late';
    });
    if (l1.length) out.push({ level: 'MGR', to: managers, cc: [], cycles: l1.sort(byDue), reasons: r1 });

    // MGR_RESOLVED: an item the manager was alerted about has now been completed (done late).
    // Excused (the manager's own action) and never-alerted completions stay silent.
    var from = now.getTime() - ENGINE_RESOLVED_WINDOW_DAYS * ENGINE_DAY_MS;
    var rs = [], rr = {};
    state.cycles.forEach(function (c) {
      if (!eng_isDone(c) || !eng_isDate(c.managerAlertedAt) || eng_isDate(c.resolvedNotifiedAt) || inactive(c)) return;
      if (!eng_isDate(c.completedAt) || c.completedAt.getTime() < from || c.completedAt > now) return;
      c.resolvedNotifiedAt = stamp();
      rs.push(c);
      rr[c.cycleId] = 'Done ' + eng_fmtDateTime(c.completedAt) +
        (eng_isDate(c.dueAt) && c.completedAt > c.dueAt ? ' (' + eng_fmtDuration(c.completedAt - c.dueAt) + ' late)' : '');
    });
    if (rs.length) out.push({ level: 'MGR_RESOLVED', to: managers, cc: [], cycles: rs.sort(byDue), reasons: rr });
  }

  // LEAD (L2): Blocker at once; otherwise at the leadership deadline if the task is still not done.
  // A task done before that time is resolved (no email) unless "Escalate if manager did not act
  // but task done" = Yes. Excused never escalates. Once only per item.
  if (leaders.length) {
    var l2 = [], r2 = {};
    state.cycles.forEach(function (c) {
      if (!eng_isDate(c.managerAlertedAt) || eng_isDate(c.escalatedAt) || !eng_isDate(c.dueAt) || inactive(c)) return;
      var reason = '';
      if (c.managerAction === 'Blocker') {
        if (eng_isUnresolved(c)) reason = 'Blocker raised by manager';
      } else if (now >= eng_cycleDeadlines(c, s).l2At) {
        if (eng_isUnresolved(c)) {
          reason = c.managerAction === 'Chased' ? 'Not done — manager chased' : 'Manager did not act — task still not done';
        } else if (eng_isDone(c) && !c.managerAction && s.escalateIfDoneNoAction) {
          reason = 'Manager did not act (task done ' + eng_fmtTime(c.completedAt) + ')';
        }
      }
      if (!reason) return;
      c.escalatedAt = stamp();
      c.escalationReason = reason;
      l2.push(c);
      r2[c.cycleId] = reason;
    });
    if (l2.length) out.push({ level: 'LEAD', to: leaders, cc: managers, cycles: l2.sort(byDue), reasons: r2 });

    // LEAD_RESOLVED: an escalated item that was done after the escalation → one note to leadership.
    var lr = [], rl = {};
    state.cycles.forEach(function (c) {
      if (!eng_isDone(c) || !eng_isDate(c.escalatedAt) || eng_isDate(c.leadResolvedAt) || inactive(c)) return;
      if (!eng_isDate(c.completedAt) || c.completedAt < c.escalatedAt || c.completedAt > now ||
          c.completedAt.getTime() < actWindow) return;
      c.leadResolvedAt = stamp();
      lr.push(c);
      rl[c.cycleId] = 'Done ' + eng_fmtDateTime(c.completedAt) + ' (escalated ' + eng_fmtDateTime(c.escalatedAt) + ')';
    });
    if (lr.length) out.push({ level: 'LEAD_RESOLVED', to: leaders, cc: [], cycles: lr.sort(byDue), reasons: rl });
  }
  return out;
}

/** "Chased|<action time ms>": what the employee was told about (a re-picked action is a new note). */
function eng_actionKey(c) {
  return c.managerAction + '|' + (eng_isDate(c.actionAt) ? c.actionAt.getTime() : '');
}

/** First run only: mark existing actions and overdue / visible cycles as already told (no email). */
function eng_baselineEmpClaims(state, now) {
  var today = eng_ymd(now);
  state.cycles.forEach(function (c) {
    if (c.managerAction && !c.actionNotified) c.actionNotified = eng_actionKey(c);
    if (c.state !== ENGINE_STATES.OPEN || !eng_isDate(c.dueAt)) return;
    if (now >= c.dueAt && !eng_isDate(c.overdueSentAt)) c.overdueSentAt = new Date(now.getTime());
    var f = eng_parseFrequency(c.frequency);
    if (f && f.periodDays && !eng_isDate(c.upcomingSentAt) && eng_isDate(c.visibleFrom) && c.visibleFrom <= now &&
        eng_ymd(c.dueAt) > today) c.upcomingSentAt = new Date(now.getTime());
  });
}

/** Sets the claim of one employee-email item. */
function eng_claimEmpItem(it, now) {
  var c = it.cycle, at = new Date(now.getTime());
  if (it.kind === 'DUE') c.reminderSentAt = at;
  else if (it.kind === 'UPCOMING') c.upcomingSentAt = at;
  else if (it.kind === 'OVERDUE') c.overdueSentAt = at;
  else if (it.kind === 'ACTED') c.actionNotified = eng_actionKey(c);
}

/** Undo a claim after a failed / deferred send, so the next run retries. */
function eng_revertClaim(state, email) {
  if (email.level === 'EMP' && email.items) {
    email.items.forEach(function (it) {
      if (it.kind === 'NEW_TASK') {
        state.newTaskKnown = (state.newTaskKnown || []).filter(function (id) { return id !== it.taskId; });
        return;
      }
      var c = eng_findCycle(state, it.cycle.cycleId) || it.cycle;
      if (it.kind === 'DUE') c.reminderSentAt = null;
      else if (it.kind === 'UPCOMING') c.upcomingSentAt = null;
      else if (it.kind === 'OVERDUE') c.overdueSentAt = null;
      else if (it.kind === 'ACTED') c.actionNotified = it.prev || '';
    });
    return;
  }
  (email.cycles || []).forEach(function (ec) {
    var c = eng_findCycle(state, ec.cycleId) || ec;
    if (email.level === 'EMP') c.reminderSentAt = null;
    else if (email.level === 'MGR') c.managerAlertedAt = null;
    else if (email.level === 'MGR_RESOLVED') c.resolvedNotifiedAt = null;
    else if (email.level === 'LEAD') { c.escalatedAt = null; c.escalationReason = ''; }
    else if (email.level === 'LEAD_RESOLVED') c.leadResolvedAt = null;
  });
}

/** One timer run: plan → close → collect. Returns {events, emails}. */
function eng_runEngine(state, now, tokenFn) {
  if (!state.events) state.events = [];
  var start = state.events.length;
  eng_planCycles(state, now, tokenFn);
  eng_closeExpired(state, now);
  var emails = eng_collectEmails(state, now);
  return { events: state.events.slice(start), emails: emails };
}

// ---------------------------------------------------------------- views

function eng_displayStatus(cycle, now) {
  switch (cycle.state) {
    case ENGINE_STATES.DONE: return 'Done ✓';
    case ENGINE_STATES.LATE: return 'Done late';
    case ENGINE_STATES.MISSED: return 'Missed';
    case ENGINE_STATES.EXCUSED: return 'Excused';
  }
  if (eng_isDate(cycle.escalatedAt)) return 'Escalated';
  if (eng_isDate(cycle.managerAlertedAt)) return 'Manager alerted';
  if (eng_isDate(cycle.visibleFrom) && now < cycle.visibleFrom) return 'Upcoming';
  if (now > cycle.dueAt) return 'Overdue';
  if (eng_ymd(cycle.dueAt) === eng_ymd(now)) return 'Due today';
  return 'Upcoming';
}

/**
 * All time: share of cycles that are due (or done early) that were done on time (null if none).
 * Excused cycles and Open cycles not due yet are left out. Same rule as eng_personStats.
 */
function eng_onTimeRate(cycles, now) {
  var done = 0, total = 0;
  cycles.forEach(function (c) {
    // A cycle not due yet counts only once it is done (finished early = on time).
    if (!eng_isDate(c.dueAt)) return;
    if (c.dueAt > now && c.state !== ENGINE_STATES.DONE) return;
    if (c.state === ENGINE_STATES.EXCUSED) return;
    if (c.state === ENGINE_STATES.OPEN && now <= c.dueAt) return;
    total++;
    if (c.state === ENGINE_STATES.DONE) done++;
  });
  return total ? done / total : null;
}

/**
 * Plain data for the renderers. Dates stay Dates; composite cells are ready-made text.
 * opts.keepIds: cycles whose action was just recorded; they stay in "attention" for this
 * redraw even if now resolved (so the manager sees the confirmation), and drop at the next check.
 */
function eng_viewModels(state, now, opts) {
  opts = opts || {};
  var s = state.settings;
  var team = state.team || s.team || [];
  var today = eng_ymd(now);
  var day14 = now.getTime() - 14 * ENGINE_DAY_MS;
  var tasksById = {};
  state.tasks.forEach(function (t) { tasksById[t.id] = t; });
  // A deactivated task leaves the views (its history stays in Cycle History and the Log).
  var cycles = state.cycles.filter(function (c) {
    var t = tasksById[c.taskId];
    return !t || eng_parseActive(t.active);
  });

  var employees = team.filter(function (p) { return p.role === 'Employee'; }).map(function (p) { return p.name; });
  var order = function (name) { var i = employees.indexOf(name); return i === -1 ? 999 : i; };

  var isOpenVisible = function (c) {
    return c.state === ENGINE_STATES.OPEN && (!eng_isDate(c.visibleFrom) || c.visibleFrom <= now);
  };
  var isOverdue = function (c) { return c.state === ENGINE_STATES.OPEN && now > c.dueAt; };
  // Pending Manager Actions: late and not resolved; stays up to 14 days after the alert.
  // Resolved (Done ✓ / Done late / Excused), or Missed with an action recorded, drops out at the next check.
  var keep = {};
  (opts.keepIds || []).forEach(function (id) { keep[id] = true; });
  var inAttention = function (c) {
    if (!eng_isDate(c.dueAt) || now <= c.dueAt) return false;
    var recent = eng_isDate(c.managerAlertedAt) ? c.managerAlertedAt.getTime() >= day14 : c.dueAt.getTime() >= day14;
    // Closed as Missed with an action already recorded: nothing left to do, drops out (still in Completion Log).
    var handled = c.state === ENGINE_STATES.MISSED && !!c.managerAction;
    if (eng_isUnresolved(c) && !handled) return recent;
    return !!keep[c.cycleId] && recent;
  };
  // "Awaiting action" = attention rows with no action recorded yet (tile and rows agree).
  var isAwaiting = function (c) { return inAttention(c) && !c.managerAction; };
  var isEscalatedOpen = function (c) { return eng_isDate(c.escalatedAt) && eng_isUnresolved(c); };
  var doneToday = function (c) { return eng_isDone(c) && eng_isDate(c.completedAt) && eng_ymd(c.completedAt) === today; };

  // My Tasks
  var myRows = cycles.filter(function (c) { return isOpenVisible(c) || doneToday(c); })
    .sort(function (a, b) { return order(a.employee) - order(b.employee) || a.employee.localeCompare(b.employee) || a.dueAt - b.dueAt; })
    .map(function (c) {
      var t = tasksById[c.taskId];
      return {
        cycleId: c.cycleId, employee: c.employee, task: c.task, scheduled: c.scheduled, dueAt: c.dueAt,
        status: eng_displayStatus(c, now), hint: t ? t.hint : '',
        proof: eng_isDone(c) ? String(c.proof) : '',
        result: eng_isDone(c) ? eng_doneMessage(state, c) : ''
      };
    });
  var myCounts = { open: 0, dueToday: 0, overdue: 0, doneToday: 0 };
  cycles.forEach(function (c) {
    if (isOpenVisible(c)) myCounts.open++;
    if (c.state === ENGINE_STATES.OPEN && eng_ymd(c.dueAt) === today && now <= c.dueAt) myCounts.dueToday++; // not late yet
    if (isOverdue(c)) myCounts.overdue++;
    if (doneToday(c)) myCounts.doneToday++;
  });

  // On-time %: same rule and same cycles (active tasks only) as All Tasks, the personal files and Team Performance.
  var pctCycles = eng_personalState(state, []).cycles;
  var pctOf = function (list) { return eng_personStats(list, now).onTimePct; };

  // Manager View tiles
  var tiles = {
    open: cycles.filter(isOpenVisible).length,
    dueToday: myCounts.dueToday,
    overdue: cycles.filter(isOverdue).length,
    awaiting: cycles.filter(isAwaiting).length,
    escalated: cycles.filter(isEscalatedOpen).length,
    onTimeAll: pctOf(pctCycles)
  };

  // Team summary (one row per active employee)
  var summary = team.filter(function (p) { return p.role === 'Employee' && p.active; }).map(function (p) {
    var mine = cycles.filter(function (c) { return c.employee === p.name; });
    var last = null;
    mine.forEach(function (c) { if (eng_isDone(c) && eng_isDate(c.completedAt) && (!last || c.completedAt > last)) last = c.completedAt; });
    return {
      employee: p.name,
      pending: mine.filter(isOpenVisible).length,
      overdue: mine.filter(isOverdue).length,
      awaiting: mine.filter(isAwaiting).length,
      escalated: mine.filter(isEscalatedOpen).length,
      excusedAll: mine.filter(function (c) { return c.state === ENGINE_STATES.EXCUSED; }).length,
      onTimeAll: pctOf(pctCycles.filter(function (c) { return c.employee === p.name; })),
      lastCompleted: last
    };
  });

  // Pending Manager Actions (needs attention): see inAttention above
  var attention = cycles.filter(inAttention).sort(function (a, b) { return a.dueAt - b.dueAt; }).map(function (c) {
    var outcome = eng_isDone(c) ? c.state + ' ' + eng_fmtDateTime(c.completedAt)
      : c.state === ENGINE_STATES.OPEN ? 'Still open' : c.state;
    var lateEnd = eng_isDone(c) ? c.completedAt : now;
    return {
      cycleId: c.cycleId, employee: c.employee, task: c.task, dueAt: c.dueAt,
      howLate: lateEnd > c.dueAt ? eng_fmtDuration(lateEnd - c.dueAt) : '',
      status: eng_displayStatus(c, now), flag: c.flag || '',
      alertedAt: eng_isDate(c.managerAlertedAt) ? c.managerAlertedAt : null,
      action: c.managerAction || '', note: c.actionNote || '',
      actionRecorded: eng_isDate(c.actionAt) ? eng_fmtDateTime(c.actionAt) + ' · ' + (c.actionVia || '') : '',
      outcome: outcome,
      escalation: eng_isDate(c.escalatedAt) ? eng_fmtDateTime(c.escalatedAt) + ' · ' + (c.escalationReason || '') : ''
    };
  });

  // Daily Task Completion Tracking: last 10 cycles of the daily WhatsApp task(s)
  var dailyTasks = state.tasks.filter(function (t) { return t.valid !== false && !t.periodDays; });
  var textTasks = dailyTasks.filter(function (t) { return !eng_isTicket(t.proofType); });
  var trackIds = (textTasks.length ? textTasks : dailyTasks).map(function (t) { return t.id; });
  var daily = cycles.filter(function (c) {
    return trackIds.indexOf(c.taskId) !== -1 && eng_isDate(c.scheduled) && eng_ymd(c.scheduled) <= today;
  }).sort(function (a, b) { return b.scheduled - a.scheduled || a.taskId.localeCompare(b.taskId); })
    .slice(0, 10 * trackIds.length)
    .map(function (c) {
      return {
        cycleId: c.cycleId, taskId: c.taskId, task: c.task, employee: c.employee, date: c.scheduled,
        postedAt: eng_isDate(c.completedAt) ? c.completedAt : null,
        preview: String(c.proof || '').replace(/\s+/g, ' ').slice(0, 60),
        state: eng_displayStatus(c, now), flag: c.flag || ''
      };
    });

  // Task Master read-outs
  var taskMaster = {};
  state.tasks.forEach(function (t) {
    var nextDue = null, lastDone = null;
    cycles.forEach(function (c) {
      if (c.taskId !== t.id) return;
      if (c.state === ENGINE_STATES.OPEN && (!nextDue || c.dueAt < nextDue)) nextDue = c.dueAt;
      if (eng_isDone(c) && eng_isDate(c.completedAt) && (!lastDone || c.completedAt > lastDone)) lastDone = c.completedAt;
    });
    taskMaster[t.id] = { nextDue: nextDue, lastCompleted: lastDone };
  });

  return {
    myTasks: { rows: myRows, counts: myCounts },
    tiles: tiles,
    summary: summary,
    attention: attention,
    daily: daily,
    taskMaster: taskMaster
  };
}

// ---------------------------------------------------------------- personal Sheets

/**
 * A copy of state for the personal Sheets: tasks listed in "Main-Sheet-only tasks" are left
 * out completely, and cycles of inactive tasks are dropped (as in every view).
 */
function eng_personalState(state, excludedIds, opts) {
  opts = opts || {};
  var skip = {};
  (excludedIds || []).forEach(function (id) { skip[String(id).trim().toUpperCase()] = true; });
  var tasks = state.tasks.filter(function (t) { return !skip[String(t.id).toUpperCase()]; });
  var byId = {};
  tasks.forEach(function (t) { byId[t.id] = t; });
  var cycles = state.cycles.filter(function (c) {
    if (skip[String(c.taskId).toUpperCase()]) return false;
    var t = byId[c.taskId];
    if (!t || eng_parseActive(t.active)) return true;
    // History view: a switched-off task keeps its finished cycles (open ones stay hidden).
    return !!opts.keepInactiveClosed && c.state !== ENGINE_STATES.OPEN;
  });
  return { settings: state.settings, team: state.team, tasks: tasks, cycles: cycles, events: [] };
}

/**
 * All-time numbers for one person's cycles (same rules as eng_onTimeRate): a cycle counts once it is due or closed; one finished early counts as on time;
 * an Open cycle that is not due yet does not count. Excused cycles are left out of the %.
 * streak = most-recent counted cycles (newest due first) done on time, in a row.
 * cycles = onTime + late + missed + excused + overdue.
 */
function eng_personStats(cycles, now) {
  var o = { pending: 0, overdue: 0, onTime: 0, late: 0, missed: 0, excused: 0, done: 0, cycles: 0,
    onTimePct: null, streak: 0 };
  var counted = [];
  (cycles || []).forEach(function (c) {
    if (c.state === ENGINE_STATES.OPEN) {
      if (!eng_isDate(c.visibleFrom) || c.visibleFrom <= now) o.pending++;
      if (eng_isDate(c.dueAt) && now > c.dueAt) { o.overdue++; counted.push(c); }
      return;
    }
    if (c.state === ENGINE_STATES.DONE) o.onTime++;
    else if (c.state === ENGINE_STATES.LATE) o.late++;
    else if (c.state === ENGINE_STATES.MISSED) o.missed++;
    else if (c.state === ENGINE_STATES.EXCUSED) { o.excused++; return; }
    else return;
    counted.push(c);
  });
  o.done = o.onTime + o.late;
  o.cycles = o.onTime + o.late + o.missed + o.excused + o.overdue;
  var total = counted.length;
  o.onTimePct = total ? o.onTime / total : null;
  counted.sort(function (a, b) { return (b.dueAt || 0) - (a.dueAt || 0); });
  for (var i = 0; i < counted.length && counted[i].state === ENGINE_STATES.DONE; i++) o.streak++;
  return o;
}

/** Open cycles that are not shown yet (the next cycle of each task), soonest first. Inactive tasks skipped. */
function eng_upcomingRows(state, now, employee) {
  var tasksById = {}, seen = {};
  state.tasks.forEach(function (t) { tasksById[t.id] = t; });
  return state.cycles.filter(function (c) {
    var t = tasksById[c.taskId];
    if (t && !eng_parseActive(t.active)) return false; // inactive tasks are left out
    return c.state === ENGINE_STATES.OPEN && eng_isDate(c.visibleFrom) && c.visibleFrom > now &&
      (!employee || c.employee === employee);
  }).sort(function (a, b) { return a.dueAt - b.dueAt; }).filter(function (c) {
    // One row per task: only its nearest upcoming cycle.
    if (seen[c.taskId]) return false;
    seen[c.taskId] = true;
    return true;
  }).map(function (c) {
    var t = tasksById[c.taskId];
    return {
      cycleId: c.cycleId, employee: c.employee, task: c.task, scheduled: c.scheduled, dueAt: c.dueAt,
      visibleFrom: c.visibleFrom, status: eng_displayStatus(c, now), hint: t ? t.hint : '',
      repeats: t ? t.frequency : '', opensIn: eng_opensInLabel(now, c.visibleFrom)
    };
  });
}

/** 'tomorrow' / 'in 3 days' for a Coming Next row (whole calendar days from today). */
function eng_opensInLabel(now, when) {
  var d = eng_daysBetween(now, when);
  return d <= 0 ? 'today' : d === 1 ? 'tomorrow' : 'in ' + d + ' days';
}

/**
 * History rows, newest due first. opts.employee limits to one person; opts.closedOnly keeps
 * only Done / Done late / Missed / Excused. Cycles not shown yet are never listed.
 */
function eng_historyRows(state, now, opts) {
  opts = opts || {};
  return state.cycles.filter(function (c) {
    if (opts.employee && c.employee !== opts.employee) return false;
    if (c.state === ENGINE_STATES.OPEN) {
      if (opts.closedOnly) return false;
      return !eng_isDate(c.visibleFrom) || c.visibleFrom <= now;
    }
    return true;
  }).sort(function (a, b) {
    return (b.dueAt || 0) - (a.dueAt || 0) || String(a.taskId).localeCompare(String(b.taskId));
  }).map(function (c) {
    return {
      cycleId: c.cycleId, employee: c.employee, task: c.task, scheduled: c.scheduled, dueAt: c.dueAt,
      status: eng_displayStatus(c, now),
      completedAt: eng_isDone(c) && eng_isDate(c.completedAt) ? c.completedAt : null,
      proof: eng_isDone(c) ? String(c.proof || '') : '',
      flag: c.flag || '',
      action: c.managerAction ? c.managerAction + (c.actionNote ? ' · ' + c.actionNote : '') : '',
      escalated: eng_isDate(c.escalatedAt) ? eng_fmtDateTime(c.escalatedAt) + ' · ' + (c.escalationReason || '') : ''
    };
  });
}

// Urgency order for the manager's Team Tasks tab (lower = more urgent).
// Team Tasks label for every future cycle: "Upcoming" (visible, due later) and not visible yet.
// Change the word here only.
var ENGINE_TEAM_FUTURE = 'Pending';

var ENGINE_TEAM_RANK = { 'Escalated': 0, 'Overdue': 1, 'Manager alerted': 1, 'Due today': 2,
  'Done ✓': 3, 'Done late': 3 };
ENGINE_TEAM_RANK[ENGINE_TEAM_FUTURE] = 4;

/** "19 h", "3 d", "< 1 h": whole hours under 48 h, otherwise whole days. */
function eng_shortSpan(ms) {
  var h = Math.floor(Math.max(0, ms) / ENGINE_HOUR_MS);
  if (h < 1) return '< 1 h';
  return h < 48 ? h + ' h' : Math.floor(h / 24) + ' d';
}

/** Text cut to n characters with "…" when longer. */
function eng_clip(t, n) {
  return t.length > n ? t.slice(0, n - 1).replace(/\s+$/, '') + '…' : t;
}

/** "Daily" or "7 days". */
function eng_freqShort(task) {
  return task && task.periodDays ? task.periodDays + ' days' : 'Daily';
}

/**
 * Manager's Team Tasks tab: one row per active task (pass eng_personalState so main-only tasks
 * are already gone), most urgent first. Each open visible cycle gives a row; with none, a cycle
 * done today gives one, else one ENGINE_TEAM_FUTURE ("Pending") row for the next cycle. Visible
 * cycles due after today ("Upcoming" elsewhere) get the same label here. nextDue = due time of the
 * next cycle after the row's cycle (an existing cycle, else the schedule); blank on future rows,
 * whose Due already is the next due.
 */
function eng_teamTaskRows(state, now) {
  var s = state.settings;
  var team = state.team || (s && s.team) || [];
  var employees = team.filter(function (p) { return p.role === 'Employee'; }).map(function (p) { return p.name; });
  var order = function (n) { var i = employees.indexOf(n); return i === -1 ? 999 : i; };
  var today = eng_ymd(now);
  var visible = function (c) { return !eng_isDate(c.visibleFrom) || c.visibleFrom <= now; };
  var nextDue = function (task, c) {
    var n = eng_nextCycleOf(state, c);
    if (n) return n.dueAt;
    if (!s || !eng_isDate(c.scheduled)) return null;
    var sch = eng_nextScheduled(task, c.scheduled, s);
    return sch ? eng_cycleTimes(task, sch, s).dueAt : null;
  };
  var timing = function (c) {
    if (!eng_isDate(c.dueAt)) return '';
    if (eng_isDone(c)) {
      return eng_isDate(c.completedAt) && c.completedAt > c.dueAt ? eng_shortSpan(c.completedAt - c.dueAt) + ' late' : 'on time';
    }
    return now > c.dueAt ? eng_shortSpan(now - c.dueAt) + ' late' : 'in ' + eng_shortSpan(c.dueAt - now);
  };
  var row = function (task, c, status) {
    var st = status || eng_displayStatus(c, now);
    if (st === 'Upcoming') st = ENGINE_TEAM_FUTURE;
    return {
      cycleId: c.cycleId, taskId: task.id, employee: c.employee || task.employee, task: c.task || task.name,
      frequency: eng_freqShort(task), status: st, rank: ENGINE_TEAM_RANK[st] === undefined ? 4 : ENGINE_TEAM_RANK[st],
      dueAt: c.dueAt || null, timing: timing(c),
      completedAt: eng_isDone(c) && eng_isDate(c.completedAt) ? c.completedAt : null,
      proofType: c.proofType || task.proofType || '',
      // Proof: at most ~2 lines in the cell (80 chars + "…"); the full text goes in a hover note.
      proof: eng_isDone(c) ? eng_clip(String(c.proof || '').replace(/\s+/g, ' '), 80) : '',
      proofFull: eng_isDone(c) && String(c.proof || '').replace(/\s+/g, ' ').length > 80 ? String(c.proof) : '',
      // Manager action: what the manager recorded; "None yet" once alerted without one; else blank.
      managerAction: c.managerAction ? c.managerAction : (eng_isDate(c.managerAlertedAt) ? 'None yet' : ''),
      // Hover note for the Manager action cell: the reason + when/how it was recorded.
      actionInfo: c.managerAction ? [c.actionNote ? 'Reason: ' + c.actionNote : 'No reason given',
        'Recorded ' + (eng_isDate(c.actionAt) ? eng_fmtDateTime(c.actionAt) : '?') + (c.actionVia ? ' via ' + c.actionVia : '')].join('\n') : '',
      nextDue: st === ENGINE_TEAM_FUTURE ? null : nextDue(task, c)
    };
  };

  var out = [];
  state.tasks.forEach(function (task) {
    if (!task.id || !eng_parseActive(task.active)) return;
    var mine = state.cycles.filter(function (c) { return c.taskId === task.id; });
    var open = mine.filter(function (c) { return c.state === ENGINE_STATES.OPEN && visible(c); });
    if (open.length) {
      open.forEach(function (c) { out.push(row(task, c)); });
      return;
    }
    var doneToday = mine.filter(function (c) {
      return eng_isDone(c) && eng_isDate(c.completedAt) && eng_ymd(c.completedAt) === today;
    }).sort(function (a, b) { return b.completedAt - a.completedAt; })[0];
    if (doneToday) {
      out.push(row(task, doneToday));
      return;
    }
    var next = mine.filter(function (c) { return c.state === ENGINE_STATES.OPEN; })
      .sort(function (a, b) { return a.dueAt - b.dueAt; })[0];
    if (next) out.push(row(task, next, ENGINE_TEAM_FUTURE));
  });
  return out.sort(function (a, b) {
    return a.rank - b.rank || (a.dueAt ? a.dueAt.getTime() : Infinity) - (b.dueAt ? b.dueAt.getTime() : Infinity) ||
      order(a.employee) - order(b.employee) || String(a.task).localeCompare(String(b.task));
  });
}

// ---------------------------------------------------------------- Node export

if (typeof module !== 'undefined') {
  module.exports = {
    ENGINE_STATES: ENGINE_STATES,
    ENGINE_ACTIONS: ENGINE_ACTIONS,
    ENGINE_PROOF: ENGINE_PROOF,
    ENGINE_CYCLE_FIELDS: ENGINE_CYCLE_FIELDS,
    ENGINE_CYCLE_DATE_KEYS: ENGINE_CYCLE_DATE_KEYS,
    ENGINE_SETTING_LABELS: ENGINE_SETTING_LABELS,
    ENGINE_DEFAULTS: ENGINE_DEFAULTS,
    eng_isDate: eng_isDate,
    eng_dateOnly: eng_dateOnly,
    eng_addDays: eng_addDays,
    eng_daysBetween: eng_daysBetween,
    eng_ymd: eng_ymd,
    eng_atTime: eng_atTime,
    eng_parseDate: eng_parseDate,
    eng_isWorkingDay: eng_isWorkingDay,
    eng_nextWorkingDayOnOrAfter: eng_nextWorkingDayOnOrAfter,
    eng_addWorkingDays: eng_addWorkingDays,
    eng_nextWorkingDay: eng_nextWorkingDayOnOrAfter,
    eng_fmtDate: eng_fmtDate,
    eng_fmtTime: eng_fmtTime,
    eng_fmtDateTime: eng_fmtDateTime,
    eng_fmtDuration: eng_fmtDuration,
    eng_parseValue: eng_parseValue,
    eng_parseTime: eng_parseTime,
    eng_parseBool: eng_parseBool,
    eng_parseActive: eng_parseActive,
    eng_parseDays: eng_parseDays,
    eng_parseFrequency: eng_parseFrequency,
    eng_isTicket: eng_isTicket,
    eng_normProofType: eng_normProofType,
    eng_parseSettings: eng_parseSettings,
    eng_parseHolidays: eng_parseHolidays,
    eng_parseTeam: eng_parseTeam,
    eng_makeTask: eng_makeTask,
    eng_joinPastedLines: eng_joinPastedLines,
    eng_randomToken: eng_randomToken,
    eng_schedule: eng_schedule,
    eng_cycleTimes: eng_cycleTimes,
    eng_deadlinesFromDue: eng_deadlinesFromDue,
    eng_deadlines: eng_deadlines,
    eng_cycleDeadlines: eng_cycleDeadlines,
    eng_currentAndNext: eng_currentAndNext,
    eng_nextScheduled: eng_nextScheduled,
    eng_cycleId: eng_cycleId,
    eng_findCycle: eng_findCycle,
    eng_findTask: eng_findTask,
    eng_taskUsable: eng_taskUsable,
    eng_rowsToObject: eng_rowsToObject,
    eng_isDone: eng_isDone,
    eng_isUnresolved: eng_isUnresolved,
    eng_newCycle: eng_newCycle,
    eng_addCycle: eng_addCycle,
    eng_planCycles: eng_planCycles,
    eng_closeExpired: eng_closeExpired,
    eng_proofFlag: eng_proofFlag,
    eng_nextCycleOf: eng_nextCycleOf,
    eng_doneMessage: eng_doneMessage,
    eng_applyProof: eng_applyProof,
    eng_applyAction: eng_applyAction,
    eng_collectEmails: eng_collectEmails,
    eng_claimEmpItem: eng_claimEmpItem,
    eng_actionKey: eng_actionKey,
    eng_baselineEmpClaims: eng_baselineEmpClaims,
    ENGINE_EMP_KINDS: ENGINE_EMP_KINDS,
    ENGINE_EMP_WINDOW_DAYS: ENGINE_EMP_WINDOW_DAYS,
    eng_revertClaim: eng_revertClaim,
    eng_runEngine: eng_runEngine,
    eng_displayStatus: eng_displayStatus,
    eng_onTimeRate: eng_onTimeRate,
    eng_viewModels: eng_viewModels,
    eng_parseIdList: eng_parseIdList,
    eng_personalState: eng_personalState,
    eng_personStats: eng_personStats,
    eng_upcomingRows: eng_upcomingRows,
    eng_historyRows: eng_historyRows,
    eng_shortSpan: eng_shortSpan,
    eng_teamTaskRows: eng_teamTaskRows,
    ENGINE_TEAM_FUTURE: ENGINE_TEAM_FUTURE
  };
}

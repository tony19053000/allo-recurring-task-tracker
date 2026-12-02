/**
 * Core.gs — shared config, Settings loader, table I/O, Log buffer, lock, format helpers.
 * Please don't edit — use the Start Here checkboxes.
 *
 * Working-day maths lives in Engine.gs (eng_isWorkingDay, eng_addWorkingDays, ...) so the
 * pure Engine and the tests share one copy.
 */

var CONFIG = {
  TZ: 'Asia/Kolkata',

  TABS: {
    START: 'Start Here',
    MY: 'All Tasks',          // was "My Tasks" (renamed in place by setup)
    MGR: 'Action Overview',    // was "Manager View"; owner's READ-ONLY copy of the manager's Action Center
    TASKS: 'Task Master',
    SETTINGS: 'Settings',
    LOG: 'Log',
    CYCLES: 'Cycle History'
  },

  // Old tab names that setup renames in place (data and protections kept).
  TABS_OLD: { MY: 'My Tasks', MGR: ['Manager View', 'Action Center'] },

  // Start Here cell map (§4.1). Setup and Sync must use these, never literal cells.
  SH: {
    TITLE: 'B2',          // title B2:I2 (merged); logo = over-grid image on B2
    INTRO: 'B3',
    LIVE: 'B5',
    LINKS: 'B6',
    EMAIL: 'C9',          // email box C9:D9 (merged); B9 empty
    RUN_TESTS: 'B11',
    RUN_CHECK: 'B13',
    MSG: 'C15',
    TABS_ROW: 'B19',      // Owner tab list B19:B25 (Employee E, Manager G alongside)
    TABS_END: 'B25',
    TEST_HDR: 'B28',      // test table header B28:I28, rows from 29 (gap rows 16 + 26)
    TEST_FIRST_ROW: 29,
    TEST_FIRST_COL: 2
  },

  // Header rows (1-based) and first data rows per tab.
  ROWS: {
    MY_HEADER: 9, MY_DATA: 10,   // All Tasks (owner, read-only): logo/title 1-2, At a Glance 4-6, Pending Tasks title 8
    MGR_TILES_LABELS: 3, MGR_TILES_VALUES: 4, MGR_SUMMARY_HEADER: 6, MGR_SUMMARY_DATA: 7,
    TASKS_HEADER: 3, TASKS_DATA: 4, TASKS_COL0: 2, // rows 1-2 = logo + title; column A = "#"; Task ID in B
    SETTINGS_HEADER: 5, SETTINGS_DATA: 6,   // rows 1-2 logo/title, 4 box titles, 5 green headers
    LOG_HEADER: 3, LOG_DATA: 4,        // rows 1-2 = Allo logo + title
    CYCLES_HEADER: 3, CYCLES_DATA: 4,
    SYS_COL0: 2                        // Log + Cycle History: column A = "#" (formula), data from column B
  },

  // Settings tab blocks (1-based columns).
  SETTINGS_COLS: { KV: 2, KV_WIDTH: 3, TEAM: 6, TEAM_WIDTH: 4, HOLIDAYS: 11, HOLIDAYS_WIDTH: 2 }, // A = margin

  HEADERS: {
    START_TESTS: ['#', 'Test', 'Brief ref', 'What it does', 'Expected', 'Result', 'Evidence', 'Last run'],
    MY: ['Cycle ID', 'Employee', 'Task', 'Cycle', 'Due', 'Status', 'What to enter', 'Proof', 'Result'],
    MGR_TILES: ['Open', 'Due later today', 'Overdue', 'Awaiting action', 'Escalated (open)', 'On-time % (all time)'],
    MGR_SUMMARY: ['Employee', 'Pending', 'Overdue', 'Awaiting action', 'Escalated', 'Excused (all time)',
      'On-time % (all time)', 'Last completed'],
    MGR_ATTENTION: ['Cycle ID', 'Employee', 'Task', 'Due', 'How late', 'Status', 'Flag', 'Alerted at',
      'Action ▾', 'Note', 'Action recorded', 'Task outcome', 'Escalation'],
    MGR_DAILY: ['Date', 'Posted at', 'First 60 chars', 'State', 'Flag'],
    TASKS: ['Task ID', 'Task name', 'Assigned to', 'Frequency', 'Proof type', 'Start date',
      'How to complete', 'Active', 'Next due', 'Last completed'],
    SETTINGS: ['Label', 'Value', 'Note'],
    TEAM: ['Name', 'Role', 'Email', 'Active'],
    HOLIDAYS: ['Date', 'Name'],
    LOG: ['Time', 'Simulated time', 'Event', 'Cycle ID', 'Employee', 'Details'],
    // Engine.gs loads after this file, so read its list lazily.
    get CYCLES() { return ENGINE_CYCLE_FIELDS.map(function (f) { return f[0]; }); }
  },

  // Task Master header → engine task key.
  TASK_KEYS: {
    'Task ID': 'id', 'Task name': 'name', 'Assigned to': 'employee', 'Frequency': 'frequency',
    'Proof type': 'proofType', 'Start date': 'startDate', 'How to complete': 'hint', 'Active': 'active'
  },

  MANAGER_ACTIONS: ['Chased', 'Excused', 'Blocker'],
  FREQUENCIES: ['Daily', 'Every 7 days', 'Every 15 days', 'Every 30 days'],
  PROOF_TYPES: ['Ticket ID', 'WhatsApp text'],
  ROLES: ['Employee', 'Manager', 'Leadership']
};

// ---------------------------------------------------------------- spreadsheet access

// Script Properties shared with Personal.gs.
var CORE_PROPS = { MAIN_ID: 'MAIN_SS_ID', PERSONAL: 'PERSONAL_SHEETS' };

var CORE_MAIN_SS = null; // cached for one execution

/** The main spreadsheet's ID (stored by setup), or ''. */
function core_mainId() {
  try {
    return PropertiesService.getScriptProperties().getProperty(CORE_PROPS.MAIN_ID) || '';
  } catch (err) {
    return '';
  }
}

/** True when the ID belongs to a personal Sheet in the registry. */
function core_isPersonalId(id) {
  var raw = '';
  try { raw = PropertiesService.getScriptProperties().getProperty(CORE_PROPS.PERSONAL) || ''; } catch (err) { raw = ''; }
  if (!raw || !id) return false;
  try {
    var reg = JSON.parse(raw);
    return Object.keys(reg).some(function (k) { return reg[k] && reg[k].id === id; });
  } catch (err2) {
    return false;
  }
}

/**
 * The MAIN spreadsheet. An edit trigger installed on a personal Sheet makes that personal file
 * the "active" spreadsheet, so every read/write of the 7 tabs must come through here.
 */
function core_mainSs() {
  if (CORE_MAIN_SS) return CORE_MAIN_SS;
  var mainId = core_mainId();
  var active = null;
  try { active = SpreadsheetApp.getActiveSpreadsheet(); } catch (err) { active = null; }
  var ss = active;
  if (mainId && (!active || (active.getId() !== mainId && core_isPersonalId(active.getId())))) {
    ss = SpreadsheetApp.openById(mainId);
  }
  CORE_MAIN_SS = ss;
  return ss;
}

function getSS() {
  return core_mainSs();
}

/**
 * Renames tabs that still carry an old name (e.g. "My Tasks" → "All Tasks") in place, so data,
 * formatting and protections are kept and no second tab is ever created.
 */
function core_renameOldTabs(ss) {
  Object.keys(CONFIG.TABS_OLD).forEach(function (k) {
    if (ss.getSheetByName(CONFIG.TABS[k])) return;
    [].concat(CONFIG.TABS_OLD[k]).some(function (name) {
      var old = ss.getSheetByName(name);
      if (old) old.setName(CONFIG.TABS[k]);
      return !!old;
    });
  });
}

/** Sheet by CONFIG.TABS name; throws a readable error if it is missing. */
var CORE_TOP_CHECKED = {};

function getSheet(name, ss) {
  var sh = (ss || getSS()).getSheetByName(name);
  if (!sh) throw new Error('Tab "' + name + '" is missing — run Setup from the Recurring Tasks menu.');
  var firstHead = { };
  firstHead[CONFIG.TABS.LOG] = 'Time';
  firstHead[CONFIG.TABS.CYCLES] = 'Cycle ID';
  firstHead[CONFIG.TABS.TASKS] = 'Task ID';
  if (name === CONFIG.TABS.SETTINGS && !CORE_TOP_CHECKED[name]) {
    CORE_TOP_CHECKED[name] = true;
    core_ensureSettingsLayout(sh);
  }
  if (firstHead[name] && !CORE_TOP_CHECKED[name]) {
    CORE_TOP_CHECKED[name] = true;
    core_ensureTopRows(sh, firstHead[name]);
  }
  return sh;
}

/** Old Settings layout (headers on row 1, labels in A): add 4 rows on top and a margin column A. */
function core_ensureSettingsLayout(sh) {
  if (String(sh.getRange(1, 1).getValue()) !== 'Label') return;
  sh.setFrozenRows(0);
  sh.setFrozenColumns(0);
  sh.insertRowsBefore(1, 4);
  sh.insertColumnBefore(1);
  sh.getRange(1, 1, 4, sh.getMaxColumns()).clearContent().clearFormat().clearDataValidations();
  PropertiesService.getScriptProperties().deleteProperty('STYLE_LOGHIST'); // redraw the Allo look
}

/** Old layout had the header on row 1: add the 2 Allo title rows above it (data moves down with it). */
function core_ensureTopRows(sh, firstHeader) {
  var moved = false;
  if (String(sh.getRange(1, 1).getValue()) === firstHeader) {
    sh.setFrozenColumns(0);
    sh.setFrozenRows(0);
    sh.insertRowsBefore(1, 2);
    sh.getRange(1, 1, 2, sh.getMaxColumns()).clearContent().clearFormat();
    moved = true;
  }
  // Column A = "#" (serial number formula); older layouts had the data from column A.
  if (String(sh.getRange(CONFIG.ROWS.LOG_HEADER, 1).getValue()) === firstHeader) {
    sh.getRange(1, 1, 2, sh.getMaxColumns()).breakApart();
    sh.setFrozenColumns(0);
    sh.insertColumnBefore(1);
    moved = true;
  }
  if (moved) PropertiesService.getScriptProperties().deleteProperty('STYLE_LOGHIST'); // redraw the Allo look
}

// ---------------------------------------------------------------- Settings

/**
 * Reads Settings A:C (by label), Team E:H and Holidays J:K in one read each and parses
 * them with the Engine. Returns {settings, team, rows} (rows = Settings A:C as displayed).
 */
function loadSettings(ss) {
  var sh = getSheet(CONFIG.TABS.SETTINGS, ss);
  var range = sh.getDataRange();
  var values = range.getValues();
  var display = range.getDisplayValues(); // times as typed ('11:00'), avoids time-cell drift
  var C = CONFIG.SETTINGS_COLS;
  var first = CONFIG.ROWS.SETTINGS_DATA - 1;

  var raw = {}, team = [], holidays = [], rows = [];
  for (var r = first; r < values.length; r++) {
    var label = String(display[r][C.KV - 1] || '').trim();
    if (label) {
      raw[label] = display[r][C.KV];
      rows.push([label, display[r][C.KV], display[r][C.KV + 1]]);
    }
    var name = values[r][C.TEAM - 1];
    if (name !== '' && name !== null && name !== undefined) {
      team.push(values[r].slice(C.TEAM - 1, C.TEAM - 1 + C.TEAM_WIDTH));
    }
    var hol = values[r][C.HOLIDAYS - 1];
    if (hol !== '' && hol !== null && hol !== undefined) holidays.push(hol);
  }
  var settings = eng_parseSettings(raw, team, holidays);
  return { settings: settings, team: settings.team, rows: rows };
}

// ---------------------------------------------------------------- generic tables

/**
 * Reads a table whose header is on headerRow. Returns {headers, rows, values}, where rows are
 * objects keyed by header text and each carries `_row` (its sheet row number).
 */
function readTable(sheet, headerRow) {
  var lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
  if (lastRow < headerRow || lastCol < 1) return { headers: [], rows: [], values: [] };
  var values = sheet.getRange(headerRow, 1, lastRow - headerRow + 1, lastCol).getValues();
  var headers = values[0].map(function (h) { return String(h).trim(); });
  var rows = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    if (row.every(function (v) { return v === '' || v === null; })) continue;
    var o = { _row: headerRow + i };
    headers.forEach(function (h, j) { if (h) o[h] = row[j]; });
    rows.push(o);
  }
  return { headers: headers, rows: rows, values: values.slice(1) };
}

/** Text that Sheets would treat as a formula is stored as plain text (for non-plain-text cells). */
function core_safeCell(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'string' && /^[=+\-@]/.test(v)) return "'" + v;
  return v;
}

/**
 * For cells formatted as plain text (@): only a leading '=' still gets the apostrophe, so
 * "+91…" or "-done" are stored exactly as typed. Readers strip it again with core_unquote.
 */
function core_safeText(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'string' && v.charAt(0) === '=') return "'" + v;
  return v;
}

/** Removes an apostrophe this script added in front of = + - @ (if the cell kept it literally). */
function core_unquote(v) {
  return typeof v === 'string' && /^'[=+\-@]/.test(v) ? v.slice(1) : v;
}

/**
 * Overwrites the data area under headerRow with rows2D in one setValues. Rows left over
 * from a longer previous table are blanked in the same write.
 */
function writeTable(sheet, headerRow, width, rows2D, col0) {
  col0 = col0 || 1;
  var first = headerRow + 1;
  var oldCount = Math.max(0, sheet.getLastRow() - headerRow);
  var count = Math.max(rows2D.length, oldCount);
  if (!count) return;
  var blank = [];
  for (var c = 0; c < width; c++) blank.push('');
  var out = [];
  for (var i = 0; i < count; i++) {
    out.push(i < rows2D.length ? rows2D[i].slice(0, width).map(function (v) { return core_safeText(v); }) : blank.slice());
  }
  var need = first + count - 1;
  if (sheet.getMaxRows() < need) sheet.insertRowsAfter(sheet.getMaxRows(), need - sheet.getMaxRows());
  sheet.getRange(first, col0, count, width).setValues(out);
}

// ---------------------------------------------------------------- Cycle History

/** All cycles as engine objects (empty date cells → null, text cells → strings). */
function readCycles(ss) {
  var sh = getSheet(CONFIG.TABS.CYCLES, ss);
  var t = readTable(sh, CONFIG.ROWS.CYCLES_HEADER);
  return t.rows.map(function (r) {
    var c = {};
    ENGINE_CYCLE_FIELDS.forEach(function (f) {
      var v = r[f[0]];
      if (ENGINE_CYCLE_DATE_KEYS.indexOf(f[1]) !== -1) c[f[1]] = eng_isDate(v) ? v : null;
      else c[f[1]] = v === null || v === undefined ? '' : core_unquote(String(v));
    });
    return c;
  }).filter(function (c) { return c.cycleId; });
}

/**
 * Columns added to ENGINE_CYCLE_FIELDS later (always at the end) get their header written
 * before any data goes there, so older columns never shift and nothing is lost.
 */
function core_ensureCycleColumns(sh) {
  var W = ENGINE_CYCLE_FIELDS.length, C0 = CONFIG.ROWS.SYS_COL0, have = sh.getMaxColumns();
  if (have < W + C0 - 1) sh.insertColumnsAfter(have, W + C0 - 1 - have);
  var head = sh.getRange(CONFIG.ROWS.CYCLES_HEADER, C0, 1, W).getValues()[0];
  var missing = [];
  ENGINE_CYCLE_FIELDS.forEach(function (f, i) { if (String(head[i]).trim() !== f[0]) missing.push(i); });
  if (!missing.length) return;
  missing.forEach(function (i) {
    // Only empty header cells are filled: a different header text means the layout is not ours.
    if (String(head[i]).trim() !== '') throw new Error('Cycle History column ' + (i + 1) + ' should be "' +
      ENGINE_CYCLE_FIELDS[i][0] + '" — run Setup to repair it.');
    var col = sh.getRange(CONFIG.ROWS.CYCLES_HEADER, i + C0);
    col.setValue(ENGINE_CYCLE_FIELDS[i][0]);
    if (ENGINE_CYCLE_DATE_KEYS.indexOf(ENGINE_CYCLE_FIELDS[i][1]) !== -1) {
      sh.getRange(CONFIG.ROWS.CYCLES_DATA, i + C0, sh.getMaxRows() - CONFIG.ROWS.CYCLES_DATA + 1, 1).setNumberFormat('ddd d mmm, HH:mm');
    }
  });
  // Same look as the other header cells.
  sh.getRange(CONFIG.ROWS.CYCLES_HEADER, C0, 1, W).setBackground(ALLO.GREEN).setFontColor(ALLO.DARK)
    .setFontWeight('bold').setFontFamily(ALLO.FONT);
}

/** Rewrites Cycle History, newest scheduled date first. */
function writeCycles(cycles, ss) {
  var sh = getSheet(CONFIG.TABS.CYCLES, ss);
  core_ensureCycleColumns(sh);
  var sorted = cycles.slice().sort(function (a, b) {
    return (b.scheduled - a.scheduled) || String(a.taskId).localeCompare(String(b.taskId));
  });
  var rows = sorted.map(function (c) {
    return ENGINE_CYCLE_FIELDS.map(function (f) {
      var v = c[f[1]];
      return v === null || v === undefined ? '' : v;
    });
  });
  writeTable(sh, CONFIG.ROWS.CYCLES_HEADER, ENGINE_CYCLE_FIELDS.length, rows, CONFIG.ROWS.SYS_COL0);
}

// ---------------------------------------------------------------- Task Master

/** Tasks as engine objects; each also carries `row` (sheet row) for the read-out columns. */
function readTasks(ss) {
  var sh = getSheet(CONFIG.TABS.TASKS, ss);
  var t = readTable(sh, CONFIG.ROWS.TASKS_HEADER);
  return t.rows.map(function (r) {
    var raw = {};
    Object.keys(CONFIG.TASK_KEYS).forEach(function (h) { raw[CONFIG.TASK_KEYS[h]] = r[h]; });
    var task = eng_makeTask(raw);
    task.row = r._row;
    return task;
  }).filter(function (task) { return task.id || task.name; });
}

// ---------------------------------------------------------------- Log buffer

var CORE_LOG_BUFFER = [];

/** Queues one Log line (written by log_flush). simTime is for test runs only. */
function log_add(event, cycleId, employee, details, simTime) {
  CORE_LOG_BUFFER.push([new Date(), simTime || '', event, cycleId || '', employee || '', details || '']);
}

/** Queues Engine events ({event, cycleId, employee, details}). */
function log_addEvents(events, simTime) {
  (events || []).forEach(function (e) { log_add(e.event, e.cycleId, e.employee, e.details, simTime); });
}

/** Writes queued lines newest-first right under the header, in one insert + one write. */
function log_flush(ss) {
  if (!CORE_LOG_BUFFER.length) return 0;
  var rows = CORE_LOG_BUFFER.slice().reverse().map(function (r) { return r.map(function (v) { return core_safeText(v); }); });
  CORE_LOG_BUFFER = [];
  var sh = getSheet(CONFIG.TABS.LOG, ss);
  var at = CONFIG.ROWS.LOG_HEADER;
  sh.insertRowsAfter(at, rows.length);
  var range = sh.getRange(at + 1, CONFIG.ROWS.SYS_COL0, rows.length, rows[0].length);
  // Rows inserted under the header inherit its dark style; reset them to plain data rows.
  var fmt = rows.map(function () { return ['ddd d mmm yyyy, HH:mm:ss', 'ddd d mmm, HH:mm', '@', '@', '@', '@']; });
  range.setBackground(null).setFontColor('#333333').setFontWeight('normal').setFontFamily('Montserrat').setFontSize(10)
    .setBorder(false, false, false, false, false, false).setNumberFormats(fmt);
  range.setValues(rows);
  sh.getRange(at + 1, 1, rows.length, 1).setBackground(null).setFontColor('#777777').setFontWeight('normal') // "#" column
    .setFontFamily('Montserrat').setFontSize(10).setHorizontalAlignment('center').setBorder(false, false, false, false, false, false);
  return rows.length;
}

// ---------------------------------------------------------------- lock

/**
 * Runs fn under the script lock. Returns {ran: true, result} or {ran: false} when busy
 * (the caller shows "Queued" and the sweeper finishes the work later).
 */
function withLock(fn, waitMs) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(waitMs || 10000)) return { ran: false };
  try {
    return { ran: true, result: fn() };
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- format helpers

/** 'Tue 1 Dec' */
function fmtDate(d) {
  return eng_isDate(d) ? Utilities.formatDate(d, CONFIG.TZ, 'EEE d MMM') : '';
}

/** '17:00' */
function fmtTime(d) {
  return eng_isDate(d) ? Utilities.formatDate(d, CONFIG.TZ, 'HH:mm') : '';
}

/** 'Tue 1 Dec, 17:00' */
function fmtDateTime(d) {
  return eng_isDate(d) ? Utilities.formatDate(d, CONFIG.TZ, 'EEE d MMM, HH:mm') : '';
}

/** 'yyyy-MM-dd' in the script time zone. */
function fmtYmd(d) {
  return eng_isDate(d) ? Utilities.formatDate(d, CONFIG.TZ, 'yyyy-MM-dd') : '';
}

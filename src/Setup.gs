/**
 * Setup.gs — builds the 7 tabs, formatting, protections, seed data, triggers and the owner menu.
 * Please don't edit — use the Start Here checkboxes.
 *
 * setup() is idempotent: re-running it re-applies layout and formatting but keeps data
 * (Settings values, Team, Task Master rows, Cycle History, Log, the reviewer email).
 */

var SET_NOTES = {
  'Daily due time': 'The daily task must be done by this time (24 h, HH:mm).',
  'Daily manager alert time': 'Manager email if the daily task is still not done.',
  'Daily cycle closes at': 'After this, an unfinished daily cycle is marked Missed.',
  'Portal due time': 'Ticket tasks are due at this time on their due date.',
  'Portal manager alert time': 'Manager email if a ticket task is still not done.',
  'Show portal tasks days before due': 'Ticket tasks appear on All Tasks and in the personal Sheets this many days early.',
  'Employee reminder time': 'Morning reminder to employees with tasks due today.',
  'Remind for daily task': 'Yes / No — also send the reminder for the daily task.',
  'Leadership escalation time': 'Escalation goes at this time on the next working day after the manager alert.',
  'Extra grace days (7-day)': 'Extra working days before leadership hears about a 7-day task.',
  'Extra grace days (15-day)': 'Extra working days before leadership hears about a 15-day task.',
  'Extra grace days (30-day)': 'Extra working days before leadership hears about a 30-day task.',
  'Escalate if manager did not act but task done': 'No (default) = a task done before the leadership time is resolved, ' +
    'no escalation ("did not act" is still recorded). Yes = leadership still hears once.',
  'Working days': 'Days that count (Sunday off). Holidays: see the Holidays box.',
  'Min ticket length': 'Shorter Ticket IDs are rejected.',
  'Min WhatsApp text length': 'Shorter messages are rejected (stops "ok", "done").',
  'Max catch-up days': 'After downtime, missed cycles are rebuilt this many days back.',
  'Email mode': 'Live = send emails · Log only = write them to the Log instead.',
  'Email quota reserve': 'Keep this many daily emails spare; below that, sending waits for the next run.',
  'Sender name': 'Name shown on the alert emails.',
  'Web app URL': 'Filled in after the web app is deployed (used by the "Record action" button).',
  'Time zone': 'Read-only. All times are India time.',
  'Main-Sheet-only tasks': 'Task IDs (comma-separated) shown only in this main Sheet, never in the personal Sheets. ' +
    'Type "none" to show every task there.'
};

// ---------------------------------------------------------------- one-time migrations

var SET_MIGRATE_ESC_KEY = 'MIGRATED_ESC_NO_V4';
var SET_ESC_LABEL = 'Escalate if manager did not act but task done';

/**
 * One-time changes to live data, guarded by a Script Property (runCheck calls this; cheap after
 * the first run). v4: the live "Escalate if manager did not act but task done" value becomes No.
 */
function set_migrateOnce() {
  var props = syn_props();
  if (props.getProperty(SET_MIGRATE_ESC_KEY)) return;
  try {
    var sh = getSS().getSheetByName(CONFIG.TABS.SETTINGS), done = false;
    if (sh) {
      var C = CONFIG.SETTINGS_COLS.KV, first = CONFIG.ROWS.SETTINGS_DATA;
      var n = sh.getLastRow() - first + 1;
      var labels = n > 0 ? sh.getRange(first, C, n, 1).getValues() : [];
      for (var i = 0; i < labels.length; i++) {
        if (syn_str(labels[i][0]) !== SET_ESC_LABEL) continue;
        sh.getRange(first + i, C + 1, 1, 2).setValues([['No', SET_NOTES[SET_ESC_LABEL]]]);
        done = true;
        break;
      }
    }
    if (done) {
      props.setProperty(SET_MIGRATE_ESC_KEY, String(Date.now()));
      return;
    }
    // Not found: try again next run; warn in the Log at most once a day.
    var today = fmtYmd(new Date());
    if (props.getProperty(SET_MIGRATE_ESC_KEY + '_WARNED') !== today) {
      log_add('WARN', '', '', 'Settings: row "' + SET_ESC_LABEL + '" not found — run Setup to add it (default No). Will retry.');
      props.setProperty(SET_MIGRATE_ESC_KEY + '_WARNED', today);
    }
  } catch (err) {
    log_add('ERROR', '', '', 'Settings migration failed: ' + syn_errText(err));
  }
}

// ---------------------------------------------------------------- entry points

function setup() {
  set_requireOwner();
  var ss = getSS();
  var props = syn_props();
  var owner = props.getProperty(SYN_PROPS.OWNER) || set_fileOwner(ss) || Session.getEffectiveUser().getEmail();
  props.setProperty(SYN_PROPS.OWNER, owner);
  props.setProperty(CORE_PROPS.MAIN_ID, ss.getId()); // edits in personal Sheets find the main file by this
  ss.setSpreadsheetTimeZone(CONFIG.TZ);

  var T = CONFIG.TABS;
  var sheets = set_buildTabs(ss);
  set_buildSettings(sheets[T.SETTINGS], owner);
  set_buildStartHere(sheets[T.START], ss);
  set_buildMyTasks(sheets[T.MY]);
  set_buildManagerView(sheets[T.MGR]);
  set_buildTaskMaster(sheets[T.TASKS], ss);
  set_buildLog(sheets[T.LOG]);
  set_buildCycleHistory(sheets[T.CYCLES]);
  set_protectAll(sheets, owner);
  props.deleteProperty(SYN_PROPS.MGR_INPUT); // let the next render re-open the Manager View inputs
  SpreadsheetApp.flush();

  installTriggers();
  try {
    createFilterViews();
  } catch (err) {
    syn_logError('Filter views', err, ss);
  }
  var r = withLock(function () { return runCheck(new Date(), { source: 'setup' }); }, 30000);
  ss.setActiveSheet(sheets[T.START]);
  var msg = 'Setup complete. Automation runs every 10 minutes.' +
    (r.ran ? ' ' + syn_plural(r.result.created, 'cycle') + ' created.' : '');
  ss.toast(msg, 'Recurring Tasks', 8);
  return msg;
}

/**
 * Deletes this project's triggers, then adds the 10-minute timer, the main Sheet's edit trigger
 * and one edit trigger per personal Sheet in the registry (so re-running never duplicates).
 */
function installTriggers() {
  set_requireOwner();
  var ss = getSS();
  var props = syn_props();
  props.setProperty(CORE_PROPS.MAIN_ID, ss.getId());
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('heartbeat').timeBased().everyMinutes(10).create();
  ScriptApp.newTrigger('handleEdit').forSpreadsheet(ss).onEdit().create();
  var reg = per_registry();
  per_syncTriggers(reg);
  if (!props.getProperty(SYN_PROPS.RUNNING_SINCE)) props.setProperty(SYN_PROPS.RUNNING_SINCE, String(Date.now()));
  var n = Object.keys(reg).length;
  return 'Triggers installed: automatic check every 10 min + edit handler' +
    (n ? ' + ' + syn_plural(n, 'personal Sheet') : '') + '.';
}

/**
 * One filter view per employee on All Tasks (only the viewer's screen changes), plus
 * "Show only" link chips in row 2.
 */
function createFilterViews() {
  return 'All Tasks is a read-only overview now; no filter views needed.';
  var ss = getSS();
  var sh = getSheet(CONFIG.TABS.MY, ss);
  var gid = sh.getSheetId(), id = ss.getId();
  var names = loadSettings(ss).team
    .filter(function (p) { return p.role === 'Employee' && p.active; })
    .map(function (p) { return p.name; });

  var chips = [];
  var build = function (useSpecs) {
    var meta = Sheets.Spreadsheets.get(id, { fields: 'sheets(properties(sheetId),filterViews(filterViewId))' });
    var reqs = [];
    (meta.sheets || []).forEach(function (s) {
      if (s.properties.sheetId !== gid) return;
      (s.filterViews || []).forEach(function (fv) { reqs.push({ deleteFilterView: { filterId: fv.filterViewId } }); });
    });
    names.forEach(function (name) {
      var cond = { condition: { type: 'TEXT_EQ', values: [{ userEnteredValue: name }] } };
      var filter = {
        title: 'Only ' + name,
        range: { sheetId: gid, startRowIndex: CONFIG.ROWS.MY_HEADER - 1, startColumnIndex: 0, endColumnIndex: 9 }
      };
      if (useSpecs) filter.filterSpecs = [{ columnIndex: 1, filterCriteria: cond }];
      else filter.criteria = { '1': cond };
      reqs.push({ addFilterView: { filter: filter } });
    });
    if (!reqs.length) return [];
    var res = Sheets.Spreadsheets.batchUpdate({ requests: reqs }, id);
    var out = [], k = 0;
    (res.replies || []).forEach(function (r) {
      if (r && r.addFilterView) out.push([names[k++], r.addFilterView.filter.filterViewId]);
    });
    return out;
  };
  try {
    chips = build(true);
  } catch (err) {
    chips = build(false); // older API shape
  }

  var q = function (s) { return String(s).replace(/"/g, '""'); };
  var row = ['', 'Show only:'];
  chips.slice(0, 6).forEach(function (c) {
    row.push('=HYPERLINK("#gid=' + gid + '&fvid=' + c[1] + '","' + q(c[0]) + '")');
  });
  row.push('=HYPERLINK("#gid=' + gid + '","Show all")');
  while (row.length < 9) row.push('');
  sh.getRange(2, 1, 1, 9).clearContent().setBackground(null);
  sh.getRange(2, 1, 1, 9).setValues([row.slice(0, 9)]);
  sh.getRange('B2').setFontWeight('bold').setFontColor(SYN_STYLE.MUTED).setHorizontalAlignment('right');
  var n = Math.min(row.length, 9) - 2;
  if (n > 0) {
    sh.getRange(2, 3, 1, n).setFontColor('#1A73E8').setFontWeight('bold').setBackground('#E8F0FE')
      .setHorizontalAlignment('center').setFontLine('underline')
      .setBorder(true, true, true, true, true, false, '#FFFFFF', SpreadsheetApp.BorderStyle.SOLID_THICK);
  }
  return 'Filter views rebuilt for ' + syn_plural(chips.length, 'employee') + '.';
}

/** Owner-only menu (a simple trigger: it runs as whoever opens the Sheet). */
function onOpen() {
  var owner = '', me = '';
  try { owner = PropertiesService.getScriptProperties().getProperty(SYN_PROPS.OWNER) || ''; } catch (err) { owner = ''; }
  try { me = Session.getActiveUser().getEmail() || ''; } catch (err) { me = ''; }
  if (owner && me.toLowerCase() !== owner.toLowerCase()) return;
  SpreadsheetApp.getUi().createMenu('Recurring Tasks')
    .addItem('Setup (first time / repair)', 'set_menuSetup')
    .addItem('Install triggers', 'set_menuInstallTriggers')
    .addItem('Run check now', 'set_menuRunCheck')
    .addItem('Rebuild views', 'set_menuRebuildViews')
    .addToUi();
}

function set_menuSetup() { set_runMenu(setup); }
function set_menuInstallTriggers() { set_runMenu(installTriggers); }

function set_menuRunCheck() {
  set_runMenu(function () {
    var r = withLock(function () { return runCheck(new Date(), { source: 'menu' }); }, 30000);
    return r.ran ? edt_checkMessage(r.result) : 'Busy with an automatic check — try again in a minute.';
  });
}

function set_menuRebuildViews() {
  set_runMenu(function () {
    var msg = createFilterViews();
    set_taskValidations(getSheet(CONFIG.TABS.TASKS), getSS());
    syn_props().deleteProperty(SYN_PROPS.MGR_INPUT);
    var r = withLock(function () {
      var L = syn_loadState();
      syn_renderAll(L.state, new Date(), L.ctx, { force: true }); // full redraw, ignores stored digests
      return true;
    }, 30000);
    return msg + (r.ran ? ' Views redrawn.' : ' Views will refresh on the next automatic check.');
  });
}

function set_runMenu(fn) {
  try {
    set_requireOwner();
    var msg = fn();
    getSS().toast(msg || 'Done.', 'Recurring Tasks', 8);
  } catch (err) {
    try { SpreadsheetApp.getUi().alert(syn_errText(err)); } catch (e2) { throw err; }
  }
}

// ---------------------------------------------------------------- owner

function set_fileOwner(ss) {
  try {
    var o = ss.getOwner();
    return o ? o.getEmail() : '';
  } catch (err) {
    return '';
  }
}

/** Throws unless the person running this is the Sheet owner. */
function set_requireOwner() {
  var me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  var owner = String(syn_props().getProperty(SYN_PROPS.OWNER) || set_fileOwner(getSS()) || '').toLowerCase();
  if (owner && me !== owner) {
    throw new Error('Only the Sheet owner can do this. Please use the checkboxes on the Start Here tab instead.');
  }
}

function set_alias(owner, tag) {
  var p = String(owner || '').split('@');
  if (p.length !== 2) return '';
  return p[0].split('+')[0] + '+' + tag + '@' + p[1];
}

// ---------------------------------------------------------------- shared formatting helpers

function set_buildTabs(ss) {
  var T = CONFIG.TABS;
  var names = [T.START, T.MY, T.MGR, T.TASKS, T.SETTINGS, T.LOG, T.CYCLES];
  var out = {};
  core_renameOldTabs(ss); // an older Sheet's "My Tasks" becomes "All Tasks" (never a second tab)
  names.forEach(function (name, i) { out[name] = ss.getSheetByName(name) || ss.insertSheet(name, i); });
  names.forEach(function (name, i) {
    ss.setActiveSheet(out[name]);
    ss.moveActiveSheet(i + 1);
  });
  ss.getSheets().forEach(function (sh) {
    if (names.indexOf(sh.getName()) === -1 && sh.getLastRow() === 0 && sh.getLastColumn() === 0) ss.deleteSheet(sh);
  });
  return out;
}

/** Exactly `cols` columns, at least `rows` rows, Arial 10. */
function set_shape(sh, rows, cols) {
  if (sh.getMaxRows() < rows) sh.insertRowsAfter(sh.getMaxRows(), rows - sh.getMaxRows());
  if (sh.getMaxColumns() > cols) sh.deleteColumns(cols + 1, sh.getMaxColumns() - cols);
  if (sh.getMaxColumns() < cols) sh.insertColumnsAfter(sh.getMaxColumns(), cols - sh.getMaxColumns());
  sh.getRange(1, 1, sh.getMaxRows(), cols).setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle');
}

function set_widths(sh, widths) {
  if (sh.getMaxColumns() < widths.length) sh.insertColumnsAfter(sh.getMaxColumns(), widths.length - sh.getMaxColumns());
  widths.forEach(function (w, i) { if (w) sh.setColumnWidth(i + 1, w); });
}

function set_headerStyle(range) {
  return range.setBackground(SYN_STYLE.HEADER_BG).setFontColor(SYN_STYLE.HEADER_FG).setFontWeight('bold')
    .setVerticalAlignment('middle').setWrap(true);
}

/** Status colours as conditional-format rules on the given ranges, keyed on column `col` of `firstRow`. */
function set_statusRules(ranges, col, firstRow, onlyDone) {
  return Object.keys(SYN_STATUS_STYLES).filter(function (status) {
    return !onlyDone || /^Done/.test(status);
  }).map(function (status) {
    var st = SYN_STATUS_STYLES[status];
    var b = SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$' + col + firstRow + '="' + status + '"')
      .setBackground(st.bg)
      .setRanges(ranges);
    if (st.fg) b.setFontColor(st.fg);
    if (st.bold) b.setBold(true);
    if (st.italic) b.setItalic(true);
    return b.build();
  });
}

function set_colLetter(n) {
  var s = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s;
  return s;
}

// ---------------------------------------------------------------- Start Here

var SET_EMAIL_BOX = 'C9:D9'; // merged email input; the value lives in CONFIG.SH.EMAIL (C9)
var SET_START_WIDTHS = [14, 52, 298, 90, 300, 260, 90, 340, 130, 14]; // A..J (A and J = equal side margins); B = checkbox column

/** Rich text of `text` with each of `words` bold; links = [[substring, url], ...] are bold + linked. */
function set_boldRich(text, words, links) {
  var bold = SpreadsheetApp.newTextStyle().setBold(true).build();
  var b = SpreadsheetApp.newRichTextValue().setText(text);
  words.forEach(function (w) {
    var i = text.indexOf(w);
    if (i >= 0) b.setTextStyle(i, i + w.length, bold);
  });
  (links || []).forEach(function (l) {
    var i = text.indexOf(l[0]);
    if (i >= 0) b.setLinkUrl(i, i + l[0].length, l[1]).setTextStyle(i, i + l[0].length, bold);
  });
  return b.build();
}

function set_buildStartHere(sh, ss) {
  var SH = CONFIG.SH;
  set_shape(sh, 60, 9);
  sh.setHiddenGridlines(true);
  set_widths(sh, SET_START_WIDTHS);

  // Static texts go into B2:I25 in one write; live cells (status, links, email, checkboxes,
  // message) keep what they hold.
  // One-time move: add white gap rows 16 and 26 between the boxes (old 16-24 -> 17-25, old 25+ -> 27+).
  var gp = PropertiesService.getScriptProperties();
  if (gp.getProperty('SH_GAPS') !== '1') {
    if (String(sh.getRange('B16').getValue()).toLowerCase().indexOf('what each tab') === 0) {
      sh.insertRowsBefore(16, 1);
      sh.insertRowsBefore(26, 1);
    }
    gp.setProperty('SH_GAPS', '1');
  }
  var block = sh.getRange('B2:I27');
  block.breakApart();
  sh.getRange('B2').clearContent(); // the logo (re-added by set_styleStart)
  var v = block.getValues();
  // One-time move: the email briefly lived in B9 (box B9:D9); it is back in C9 (box C9:D9), B9 stays empty.
  var oldEmail = String(v[7][0] || '').trim();
  if ((v[7][1] === '' || v[7][1] === null) && edt_isEmail(oldEmail)) v[7][1] = oldEmail;
  v[7][0] = '';
  var put = function (a1, text) {
    var r = sh.getRange(a1);
    v[r.getRow() - 2][r.getColumn() - 2] = text;
  };
  var keep = function (a1, fallback) {
    var r = sh.getRange(a1), cur = v[r.getRow() - 2][r.getColumn() - 2];
    if (cur === '' || cur === null) put(a1, fallback);
  };
  put('C2', ''); // C2 is the right half of the logo box B2:C2
  put(SH.TITLE, 'Allo Recurring Task Tracker');
  put(SH.INTRO, 'Employees type the proof once in their own Sheet. The system opens each new cycle, alerts the ' +
    'manager the same day, and tells leadership only if it stays unresolved.');
  keep(SH.LIVE, 'Automation starting — first check within 10 min');
  put(SH.LINKS, ''); // row 6 stays empty: status and test result share row 5
  put('B7', 'How to test it ⓘ');
  put('B8', ''); // row 8 = thin white gap between the header and the email box
  put('D9', ''); // D9 is the right part of the email box C9:D9
  put('B12', '');
  put('B15', 'Status');
  keep(SH.MSG, 'Ready');
  put('B17', 'WHAT EACH TAB IS FOR');
  put('B27', 'TEST CASES (Working Demonstration)');
  block.setValues(v);

  ['B3:I3', 'B5:I5', 'B7:I7', SET_EMAIL_BOX, 'E9:I9', 'C11:I11', 'C12:I12', 'C13:I13', 'C15:I15', 'B17:I17',
    'B27:I27'].forEach(function (a1) { sh.getRange(a1).merge(); });
  // Three boxes side by side in rows 17-24: Owner B:D, Employee E:F, Manager G:I.
  for (var r = 18; r <= 25; r++) {
    ['B', 'E', 'G'].forEach(function (c, i) { sh.getRange(c + r + ':' + ['D', 'F', 'I'][i] + r).merge(); });
  }

  // Links to the tabs.
  var gid = function (name) { return '#gid=' + ss.getSheetByName(name).getSheetId(); };
  var bold = SpreadsheetApp.newTextStyle().setBold(true).build();
  var linked = function (name, rest) {
    return SpreadsheetApp.newRichTextValue().setText(name + rest)
      .setLinkUrl(0, name.length, gid(name)).setTextStyle(0, name.length, bold).build();
  };
  var plain = function (text) { return SpreadsheetApp.newRichTextValue().setText(text).build(); };
  var named = function (name, rest) { // tab in another Sheet: bold, no link
    return SpreadsheetApp.newRichTextValue().setText(name + rest).setTextStyle(0, name.length, bold).build();
  };
  var T = CONFIG.TABS, E = plain('');
  var owner = [linked(T.START, ' — guide and tests'), linked(T.MY, ' — every pending task'),
    linked(T.MGR, ' — the manager\'s actions'), linked(T.TASKS, ' — add or edit tasks'),
    linked(T.SETTINGS, ' — times, team, holidays'), linked(T.LOG, ' — every event'),
    linked(T.CYCLES, ' — every cycle')];
  var emp = [named('My Tasks', ' — pending tasks, type the proof once'), named('My History', ' — past tasks, on-time %')];
  var mgr = [named('Action Center', ' — late items: Chased / Excused / Blocker'),
    named('Team Overview', ' — everyone\'s tasks'), named('Completion Log', ' — every finished task'),
    named('Team Performance', ' — on-time % per person')];
  var grid = [[plain('Owner — this Sheet'), E, E, plain('Employee — own Sheet'), E, plain('Manager — own Sheet'), E, E]];
  for (var i = 0; i < 7; i++) grid.push([owner[i], E, E, emp[i] || E, E, mgr[i] || E, E, E]);
  sh.getRange('B18:I25').setRichTextValues(grid);
  // Step texts with key words in bold (rows 9, 11-13).
  sh.getRange('E9').setRichTextValue(set_boldRich('1.  ← Type your email here — the 2 test emails go to it. ' +
    'They come from a free Gmail script, so they can take up to 15 min and may land in Spam: check Spam too.',
    ['←', 'Type your email here', 'check Spam too']));
  sh.getRange('C11').setRichTextValue(set_boldRich('2.  Run all tests — the 16 test cases run on fake tasks with a ' +
    'fake date (e.g. Mon 7 Dec); your real tasks are not touched. In about 20 s the table below fills with PASS/FAIL ' +
    'and 2 real [TEST] emails are sent now. ⓘ',
    ['Run all tests', 'fake tasks with a fake date', 'your real tasks are not touched', 'PASS/FAIL', '2 real [TEST] emails']));
  sh.getRange('C12').setRichTextValue(set_boldRich('3.  In the [TEST] manager email press "Record action", pick an ' +
    'action and Confirm — the T5 row shows "Live click ✓". Real data: ' + T.MY + ' and Action Overview (read-only).',
    ['Record action', 'Live click ✓'], [[T.MY, gid(T.MY)]]));
  sh.getRange('C13').setRichTextValue(set_boldRich('4.  Run a live check — runs the real automatic check now (normally ' +
    'every 10 min): opens new cycles, picks up proofs, sends due emails. Tick it twice: the second run should send ' +
    '0 emails (nothing is ever sent twice). ⓘ',
    ['Run a live check', 'real automatic check', 'Tick it twice', '0 emails']));

  // Look
  sh.getRange(SH.TITLE).setFontSize(18).setFontWeight('bold').setFontColor(SYN_STYLE.HEADER_BG);
  sh.getRange('B3:I3').setWrap(true).setFontSize(11).setFontColor('#3C4043');
  sh.getRange('B5:I6').setFontWeight('bold').setWrap(true);
  sh.getRange('B6:I6').setFontWeight('normal').setFontColor(SYN_STYLE.MUTED);
  sh.getRangeList(['B7:I7', 'B17:I17', 'B27:I27']).setFontWeight('bold').setFontSize(11)
    .setFontColor(SYN_STYLE.HEADER_BG)
    .setBorder(null, null, true, null, null, null, SYN_STYLE.HEADER_BG, SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange('B15').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(SH.EMAIL).setNumberFormat('@');
  sh.getRangeList(['E9:I9', 'C11:I13']).setWrap(true).setFontColor('#202124').setFontSize(10).setFontFamily(ALLO.FONT);
  // Bigger arrow in step 1 (after the size-10 reset above, which would undo it).
  sh.getRange('E9').setRichTextValue(sh.getRange('E9').getRichTextValue().copy()
    .setTextStyle(4, 5, SpreadsheetApp.newTextStyle().setBold(true).setFontSize(18).build()).build());
  sh.getRangeList([SH.RUN_TESTS, SH.RUN_CHECK]).insertCheckboxes().setHorizontalAlignment('center');
  sh.getRange('C15:I15').setBackground(SYN_STYLE.READOUT_BG).setFontWeight('bold').setWrap(true)
    .setBorder(true, true, true, true, null, null, SYN_STYLE.GRID, SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(3, 36); // rows 9-15 are sized in set_styleStart
  sh.setRowHeight(2, 34);

  // Test table header + a pre-formatted body (Tests.gs writes the rows).
  set_headerStyle(sh.getRange(SH.TEST_HDR + ':I28').setValues([CONFIG.HEADERS.START_TESTS]));
  sh.setRowHeight(28, 28);
  sh.getRange(SH.TEST_FIRST_ROW, 2, 20, 8).setWrap(true).setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, SYN_STYLE.GRID, SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(SH.TEST_FIRST_ROW, 2, 20, 1).setHorizontalAlignment('center').setFontWeight('bold');
  sh.getRange(SH.TEST_FIRST_ROW, 7, 20, 1).setHorizontalAlignment('center');
  tst_refreshStartTable(sh); // short What/Expected texts reach the live Sheet without a test run
  sh.setFrozenRows(0);
  set_styleStart(sh);
}

/**
 * Start Here in the Allo look (same as the other tabs). Cell positions unchanged (CONFIG.SH):
 * logo B2:C2 + title D2:I2, grey intro line, then boxes with a bold title band and black border:
 * "Try it in 5 minutes" (8-15), "What each tab is for" (16-24), "Test cases" (25 + green header 26).
 */
function set_styleStart(sh) {
  var BS = SpreadsheetApp.BorderStyle, FONT = ALLO.FONT, INK = ALLO.INK, MUTED = ALLO.MUTED, W = 10; // A and J = side margins inside the thick frame
  var testLast = CONFIG.SH.TEST_FIRST_ROW + 15;
  if (sh.getMaxColumns() < W) sh.insertColumnsAfter(sh.getMaxColumns(), W - sh.getMaxColumns());
  set_widths(sh, SET_START_WIDTHS);
  // Column J is the right margin: a new column copies column I's colours, so wipe it (the frame is redrawn below).
  sh.getRange(1, W, sh.getMaxRows(), 1).breakApart().clearFormat().setBackground('#FFFFFF');
  // Re-open the typing cells (email box C9:D9) — protection is otherwise only set by setup().
  try { set_protect(sh, [SET_EMAIL_BOX, CONFIG.SH.RUN_TESTS, CONFIG.SH.RUN_CHECK], sh.getParent().getOwner() && sh.getParent().getOwner().getEmail()); } catch (err) { /* keep styling even if protection fails */ }
  sh.getRange(1, 1, sh.getMaxRows(), W).setFontFamily(FONT).setBorder(false, false, false, false, false, false);
  // Title B2:I2 centred over the whole page; logo floats over B2 (over-grid image), so it doesn't push the title right.
  sh.getRange('B2:I2').breakApart();
  sh.getRange('B2:I2').merge().setValue('Allo Recurring Task Tracker').setFontSize(18).setFontWeight('bold').setFontColor(INK)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  if (!sh.getImages().length) try { // keep the logo (and any size the owner gave it) if it is already there
    var blob = Utilities.newBlob(Utilities.base64Decode(ALLO_LOGO_B64), 'image/png', 'allo-logo.png');
    sh.insertImage(blob, 2, 2, 8, 5).setHeight(46).setWidth(108).setAltTextTitle('Allo Innoware'); // 300x128 scaled
  } catch (err) { /* title still shows without the logo */ }
  sh.setRowHeight(2, 56);
  sh.getRange('B3:I3').setFontSize(10).setFontColor(MUTED).setBackground('#F7F8FA').setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sh.getRange('B6:I6').setFontColor(MUTED);
  // Box titles (bold band) + black box borders.
  var title = function (a1) {
    sh.getRange(a1).setFontSize(13).setFontWeight('bold').setFontColor(INK).setHorizontalAlignment('center')
      .setVerticalAlignment('middle').setBackground('#FFFFFF').setFontStyle('normal');
  };
  var box = function (r1, r2) {
    sh.getRange(r1, 2, r2 - r1 + 1, W - 2).setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_MEDIUM);
    sh.getRange(r1, 2, 1, W - 2).setBorder(null, null, true, null, null, null, '#000000', BS.SOLID);
    sh.setRowHeight(r1, 32);
  };
  sh.getRange('B8:I8').clearFormat().clearNote();
  sh.getRange('B7:I7').setValue('How to test it ⓘ').setFontColor(INK);
  set_startHowNotes(sh);
  sh.getRange('B17:I17').setValue('What each tab is for');
  sh.getRange('B27:I27').setValue('Test cases (working demonstration)');
  ['B7:I7', 'B17:I17', 'B27:I27'].forEach(title);
  // White gap rows between the boxes (16 and 26): cleared BEFORE the boxes are drawn, so their black borders stay.
  [16, 26].forEach(function (r) { sh.getRange(r, 1, 1, W).breakApart().clearContent().clearNote().setBackground('#FFFFFF').setBorder(false, false, false, false, false, false); sh.setRowHeight(r, 14); });
  box(7, 15);
  box(17, 25);
  // Tab boxes: green header row 17, items 18-24, light dividers between Owner / Employee / Manager.
  sh.getRange('B18:I18').setBackground(ALLO.GREEN).setFontColor(ALLO.DARK).setFontWeight('bold').setFontSize(10)
    .setFontStyle('normal').setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(null, null, true, null, null, null, '#000000', BS.SOLID);
  sh.getRange('B19:I25').setBackground('#FFFFFF').setFontColor(INK).setFontSize(10).setFontStyle('normal')
    .setHorizontalAlignment('left').setVerticalAlignment('middle').setWrap(false);
  sh.setRowHeight(18, 26);
  sh.setRowHeightsForced(19, 7, 21); // forced: row 25 kept growing on its own
  // Test table: green header, grey grid, black border.
  sh.getRange(CONFIG.SH.TEST_HDR + ':I28').setBackground(ALLO.GREEN).setFontColor(ALLO.DARK).setFontWeight('bold')
    .setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(28, 30);
  sh.getRange(CONFIG.SH.TEST_FIRST_ROW, 2, 16, W - 2).setFontSize(10).setFontColor(INK)
    .setBorder(true, true, true, true, true, true, ALLO.BORDER, BS.SOLID);
  sh.getRange(28, 2, 1, W - 2).setBorder(true, null, true, null, null, null, '#000000', BS.SOLID);
  box(27, testLast);
  sh.setRowHeights(CONFIG.SH.TEST_FIRST_ROW, 16, 26); // test rows a little taller, room to breathe
  set_startTestTitle(sh, INK, MUTED);
  // "Try it" box: all white, compact rows (10 and 14 are thin gaps); the email cell keeps a light underline.
  sh.getRange('B8:I14').setBackground('#FFFFFF').setVerticalAlignment('middle');
  sh.getRange('B15:I15').setVerticalAlignment('middle');
  // Email = a proper input box (C9:D9 merged, C9 holds the value), left edge in line with the step texts.
  sh.getRange(SET_EMAIL_BOX).setBackground('#F8F9FA').setHorizontalAlignment('left').setVerticalAlignment('middle')
    .setFontSize(10).setFontWeight('normal').setFontColor('#202124').setBorder(true, true, true, true, null, null, '#5F6368', BS.SOLID);
  [12, 15].forEach(function (r) { sh.setRowHeight(r, 28); });
  sh.setRowHeight(9, 30); // the email box fills row 9
  [11, 13].forEach(function (r) { sh.setRowHeight(r, 36); }); // longer step texts may wrap to 2 lines
  [10, 14].forEach(function (r) { sh.setRowHeight(r, 4); });
  [6, 8].forEach(function (r) { sh.setRowHeight(r, 6); }); // row 8 = gap under the header // no gap between the status row and the "Try it" box
  // The old "Personal Sheets" list below the tests is gone: clear everything under the frame.
  var below = testLast + 2;
  if (sh.getMaxRows() >= below) {
    sh.getRange(below, 1, sh.getMaxRows() - below + 1, W).breakApart().clearContent().clearNote()
      .setBackground(null).setFontWeight('normal');
    sh.setRowHeights(below, sh.getMaxRows() - below + 1, 21);
  }
  syn_props().deleteProperty(PER_PROPS.START_HASH);
  // Thick frame round the whole page, ending one row after the test table.
  sh.getRange(1, 1, testLast + 1, W).setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_THICK);
  // Last border step: thin black dividers between the Owner / Employee / Manager boxes (both sides of each line).
  sh.getRangeList(['D18:D25', 'F18:F25']).setBorder(null, null, null, true, null, null, '#000000', BS.SOLID);
  sh.getRangeList(['E18:E25', 'G18:G25']).setBorder(null, true, null, null, null, null, '#000000', BS.SOLID);
}

/** Hover notes on the ⓘ texts of the "How to test it" box (B8, C11, C13). */
function set_startHowNotes(sh) {
  sh.getRange('B7').setNote([
    'Two ticks, two different things:',
    '• Tick 2 — Run all tests: 16 tests on a PRETEND team and clock. Live data is not touched; only the results table and 2 [TEST] emails change.',
    '• Tick 4 — Run a live check: the REAL automatic check (it normally runs every 10 min). It works on the real tasks and sends real emails only if something is due.',
    'Tick 4 twice: the second run must say 0 emails — that proves nothing is ever sent twice (Test 8).'
  ].join('\n'));
  sh.getRange('C11').setNote([
    'What happens when you tick it:',
    '1. The tracker logic is copied into a test sandbox with a pretend team (Amit, Bina, Chetan, Divya).',
    '2. The clock is faked — e.g. \'Mon 7 Dec, 18:00, Amit has not done his task\'.',
    '3. The normal checking code runs and the result is compared with what the brief expects.',
    '4. Each row below turns PASS (green) or FAIL (red), with the time in \'Last run\'.',
    '5. Two real [TEST] emails (manager alert + leadership escalation) go to the email above.',
    'Takes about 20 seconds; all 16 results appear together.'
  ].join('\n'));
  sh.getRange('C13').setNote([
    'What the live check does, now instead of waiting for the 10-minute timer:',
    '1. Opens new cycles whose due date has started.',
    '2. Picks up proofs typed in the employees\' own Sheets.',
    '3. Sends any emails that are due (overdue, manager alert, escalation, resolved).',
    '4. Redraws All Tasks, Action Overview and the personal Sheets.',
    'The Status line then reports what it did. Tick it twice: the second run should find nothing new — 0 emails.'
  ].join('\n'));
}

/** Row 25: two-line title (bold title + ⓘ, then a small grey line) and a hover note on the ⓘ. */
function set_startTestTitle(sh, ink, muted) {
  var line1 = 'Test cases (working demonstration) ⓘ';
  var line2 = 'Each row runs one rule on a pretend team and clock: T1–T8 are the 8 tests from the brief, ' +
    'E1–E8 are extra edge cases. Hover ⓘ for how it works; hover a PASS cell (small corner mark) for its evidence.';
  var text = line1 + '\n' + line2;
  var big = SpreadsheetApp.newTextStyle().setBold(true).setFontSize(13).setForegroundColor(ink).build();
  var small = SpreadsheetApp.newTextStyle().setBold(false).setFontSize(9).setForegroundColor(muted).build();
  sh.getRange('B27').setRichTextValue(SpreadsheetApp.newRichTextValue().setText(text)
    .setTextStyle(0, line1.length, big).setTextStyle(line1.length + 1, text.length, small).build());
  sh.getRange('B27:I27').setWrap(true).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(27, 40); // test title row (2 lines)
  sh.getRange('B27').setNote([
    'How the test table works',
    '• "Run all tests" copies the tracker logic into a test sandbox and fakes the dates (e.g. Mon 7 Dec).',
    '• Nothing touches live data; the only real output is 2 [TEST] emails to the address above.',
    '• PASS = the rule behaved as the brief says; FAIL = it did not.',
    '• "Evidence ✓ n/n checks": each test checks several facts; n/n means all of them held.',
    '• "Last run" = the time of the last real run.',
    '• T5 updates to "Live click ✓" when the manager presses "Record action" in the [TEST] email.'
  ].join('\n'));
}

// ---------------------------------------------------------------- All Tasks (main Sheet's task table)

function set_buildMyTasks(sh) {
  var R = CONFIG.ROWS, rows = 300, first = R.MY_DATA;
  set_shape(sh, rows, 9);
  set_widths(sh, [120, 100, 200, 100, 130, 125, 280, 280, 290]);
  sh.getRange('B1').setFontSize(16).setFontWeight('bold').setFontColor(SYN_STYLE.HEADER_BG);
  if (!syn_str(sh.getRange('B1').getValue())) sh.getRange('B1').setValue(CONFIG.TABS.MY);
  sh.getRange('B3:I3').breakApart().merge()
    .setValue('Put your proof in the yellow cell: the Ticket ID for portal tasks, or the exact message you posted in ' +
      'WhatsApp for the daily update (double-click the cell, then paste). That\'s it — the row turns green and the ' +
      'next due date appears.')
    .setWrap(true).setBackground('#E8F0FE').setFontColor('#174EA6').setFontSize(10);
  sh.getRange('B4').setFontColor(SYN_STYLE.MUTED).setFontWeight('bold');
  sh.setRowHeight(1, 34);
  sh.setRowHeight(3, 40);

  var head = sh.getRange(R.MY_HEADER, 1, 1, 9).setValues([CONFIG.HEADERS.MY]);
  set_headerStyle(head);
  sh.getRange(R.MY_HEADER, 8).setBackground('#F9AB00').setFontColor(SYN_STYLE.HEADER_BG);
  head.setNotes([['', '', '', 'The scheduled date of this cycle', '', 'Worked out live: Upcoming, Due today, Overdue, ' +
    'Manager alerted, Escalated, Done ✓ …', '', 'Type the Ticket ID, or paste the WhatsApp message (double-click the cell first).',
    'What the system did with your entry']]);
  sh.setRowHeight(R.MY_HEADER, 30);

  var n = rows - first + 1;
  sh.getRange(first, 1, n, 9).setNumberFormat('@').setWrap(true);
  sh.getRange(first, 8, n, 1).setBackground(SYN_STYLE.INPUT_BG);
  sh.getRange(first, 9, n, 1).setFontColor(SYN_STYLE.MUTED);
  sh.getRange(first, 6, n, 1).setHorizontalAlignment('center');

  var tail = ':' + rows;
  sh.setConditionalFormatRules(
    set_statusRules([sh.getRange('B' + first + ':G' + rows), sh.getRange('I' + first + ':I' + rows)], 'F', first)
      .concat(set_statusRules([sh.getRange('H' + first + ':H' + rows)], 'F', first, true))
      // Open rows: the Proof cell is a strong yellow so it stands out from the pale row tint.
      .concat([SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=AND($B' + first + '<>"",$F' + first + '<>"",NOT(REGEXMATCH($F' + first +
          ',"^(Done|Missed|Excused)")))')
        .setBackground('#FFD966').setRanges([sh.getRange('H' + first + ':H' + rows)]).build()])
      .concat([SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('✗').setFontColor(SYN_STYLE.RED)
        .setBold(true).setRanges([sh.getRange('I' + first + tail)]).build()]));
  sh.hideColumns(1);
  sh.setFrozenRows(R.MY_HEADER);
}

// ---------------------------------------------------------------- Manager View

function set_buildManagerView(sh) {
  var R = CONFIG.ROWS;
  set_shape(sh, 200, 13);
  set_widths(sh, [120, 110, 190, 130, 95, 120, 180, 130, 110, 200, 170, 160, 270]);
  sh.getRange('B1').setFontSize(16).setFontWeight('bold').setFontColor(SYN_STYLE.HEADER_BG);
  if (!syn_str(sh.getRange('B1').getValue())) sh.getRange('B1').setValue('Action Overview');
  sh.getRange('B2:M2').breakApart().merge()
    .setValue('Everything that is late or was alerted to you is listed under "Needs attention". For each item, pick an ' +
      'Action ▾ by 12:00 the next working day (or press "Record action" in the email). Leadership hears automatically ' +
      'if a task is still not done, or if no action was recorded.')
    .setWrap(true).setBackground('#E8F0FE').setFontColor('#174EA6');
  sh.setRowHeight(1, 34);
  sh.setRowHeight(2, 40);

  var labels = sh.getRange(R.MGR_TILES_LABELS, 2, 1, 6).setValues([CONFIG.HEADERS.MGR_TILES]);
  labels.setBackground(SYN_STYLE.TILE_BG).setFontColor(SYN_STYLE.MUTED).setFontWeight('bold').setFontSize(9)
    .setHorizontalAlignment('center');
  sh.getRange(R.MGR_TILES_VALUES, 2, 1, 6).setBackground(SYN_STYLE.TILE_BG).setFontSize(20).setFontWeight('bold')
    .setHorizontalAlignment('center').setNumberFormat('@');
  sh.getRange(R.MGR_TILES_LABELS, 2, 2, 6)
    .setBorder(true, true, true, true, true, null, '#FFFFFF', SpreadsheetApp.BorderStyle.SOLID_THICK);
  sh.setRowHeight(R.MGR_TILES_LABELS, 24);
  sh.setRowHeight(R.MGR_TILES_VALUES, 46);
  sh.hideColumns(1);
  sh.setFrozenRows(R.MGR_TILES_VALUES);
}

// ---------------------------------------------------------------- Task Master

function set_taskSeed() {
  var d = function (m, day) { return new Date(2026, m, day); };
  return [
    ['T-001', 'Daily Operations Update', 'Amit', 'Daily', 'WhatsApp text', d(11, 1),
      'Post the daily update in the team WhatsApp group, then paste the same message here (double-click the cell first).', true],
    ['T-002', 'Portal Task A', 'Bina', 'Every 7 days', 'Ticket ID', d(11, 1),
      'Do the task on the portal, update the ticket, then type the Ticket ID here.', true],
    ['T-003', 'Portal Task B', 'Chetan', 'Every 15 days', 'Ticket ID', d(11, 1),
      'Do the task on the portal, update the ticket, then type the Ticket ID here.', true],
    ['T-004', 'Portal Task C', 'Divya', 'Every 30 days', 'Ticket ID', d(10, 30),
      'Do the task on the portal, update the ticket, then type the Ticket ID here.', true],
    ['T-005', 'Reviewer practice ticket', 'Chetan', 'Every 30 days', 'Ticket ID', d(11, 1),
      'Practice row for reviewers: type any ticket ID (e.g. TKT-1234).', true]
  ];
}

function set_buildTaskMaster(sh, ss) {
  var rows = 100, first = CONFIG.ROWS.TASKS_DATA, H = CONFIG.ROWS.TASKS_HEADER, C0 = CONFIG.ROWS.TASKS_COL0, n = rows - first + 1;
  set_shape(sh, rows, C0 + 9);
  sh.getRange(H, C0, 1, 10).setValues([CONFIG.HEADERS.TASKS]);
  sh.getRange(first, C0, n, 1).setNumberFormat('@');
  sh.getRange(first, C0 + 5, n, 1).setNumberFormat('ddd d mmm yyyy');
  sh.getRange(first, C0 + 8, n, 2).setNumberFormat('@');
  if (sh.getLastRow() < first) {
    var seed = set_taskSeed();
    sh.getRange(first, C0, seed.length, 8).setValues(seed);
  }
  set_taskValidations(sh, ss);
  set_styleTasks(sh);
}

/** Dropdowns for Assigned to / Frequency / Proof type, date check and the Active checkbox. */
function set_taskValidations(sh, ss) {
  var first = CONFIG.ROWS.TASKS_DATA, C0 = CONFIG.ROWS.TASKS_COL0, n = sh.getMaxRows() - first + 1;
  var employees = loadSettings(ss).team.filter(function (p) { return p.role === 'Employee'; })
    .map(function (p) { return p.name; });
  var list = function (values, strict, help) {
    return SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(!strict)
      .setHelpText(help).build();
  };
  if (employees.length) {
    sh.getRange(first, C0 + 2, n, 1).setDataValidation(list(employees, true, 'An employee from Settings → Team'));
  }
  sh.getRange(first, C0 + 3, n, 1).setDataValidation(list(CONFIG.FREQUENCIES, false,
    'Daily, Every 7 / 15 / 30 days — or type "Every N days"'));
  sh.getRange(first, C0 + 4, n, 1).setDataValidation(list(CONFIG.PROOF_TYPES, true, 'Ticket ID or WhatsApp text'));
  sh.getRange(first, C0 + 5, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireDate()
    .setAllowInvalid(false).setHelpText('A date, e.g. 1 Dec 2026').build());
  sh.getRange(first, C0 + 7, n, 1).insertCheckboxes();
}

/** Task Master in the Allo look: logo + title, green header (row 3), "#" in A, inputs yellow, read-outs grey. */
function set_styleTasks(sh) {
  var H = CONFIG.ROWS.TASKS_HEADER, first = CONFIG.ROWS.TASKS_DATA, C0 = CONFIG.ROWS.TASKS_COL0;
  var W = C0 + 9, max = sh.getMaxRows(), n = max - first + 1;
  sh.setFrozenColumns(0);
  set_widths(sh, [50, 80, 220, 120, 140, 140, 150, 360, 80, 170, 170]);
  sh.getRange(H, C0, 1, 10).setNotes([['Added automatically when you type a task name', '', 'Pick from Settings → Team',
    'Daily, or Every N days (counted from the start date)', 'Ticket ID or WhatsApp text', 'First cycle date',
    'Shown to the employee next to the Proof cell', 'Untick to pause the task', 'Written by the script', 'Written by the script']]);
  sh.getRange(first, 1, n, W).setFontFamily(ALLO.FONT).setFontSize(10).setFontColor(ALLO.INK).setVerticalAlignment('middle')
    .setBorder(false, false, false, false, false, false);
  sh.getRange(first, 1, n, 1).setNumberFormat('0').setBackground('#FFFFFF').setFontColor(ALLO.MUTED).setHorizontalAlignment('center');
  sh.getRange(first, C0, n, 1).setBackground('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(first, C0 + 1, n, 7).setBackground('#FFFFFF');
  sh.getRange(first, C0 + 2, n, 5).setHorizontalAlignment('center');
  sh.getRange(first, C0 + 6, n, 1).setWrap(true).setHorizontalAlignment('left');
  sh.getRange(first, C0 + 7, n, 1).setHorizontalAlignment('center');
  sh.getRange(first, C0 + 8, n, 2).setBackground('#FFFFFF').setFontColor(ALLO.MUTED).setHorizontalAlignment('center');
  set_serialCol(sh, H);
  set_alloTop(sh, W, 'Task Master', 'Updated —');
  sh.getRange('A1').setNote('Add a task in the first empty row: type the name, pick who, how often and the proof type. ' +
    'The Task ID is added automatically. Untick Active to pause a task.');
  set_alloHeader(sh, H, W);
  var colL = function (c) { return set_colLetter(c); };
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($' + colL(C0 + 1) + first + '<>"",$' + colL(C0 + 7) + first + '=FALSE)')
      .setBackground('#EFEFEF').setFontColor('#9E9E9E').setItalic(true)
      .setRanges([sh.getRange(first, C0, n, 10)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('Needs:').setFontColor('#DA3F3F').setBold(true)
      .setRanges([sh.getRange(first, C0 + 8, n, 1)]).build()
  ]);
}

// ---------------------------------------------------------------- Settings

function set_buildSettings(sh, owner) {
  var C = CONFIG.SETTINGS_COLS, first = CONFIG.ROWS.SETTINGS_DATA;
  var H = CONFIG.ROWS.SETTINGS_HEADER;
  set_shape(sh, 64, 13);
  sh.getRange(H, C.KV, 1, 3).setValues([CONFIG.HEADERS.SETTINGS]);
  sh.getRange(H, C.TEAM, 1, 4).setValues([CONFIG.HEADERS.TEAM]);
  sh.getRange(H, C.HOLIDAYS, 1, 2).setValues([CONFIG.HEADERS.HOLIDAYS]);

  // Key/value list: keep what is there, append any missing label with its default.
  sh.getRange(first, C.KV + 1, 40, 1).setNumberFormat('@');
  var kv = sh.getRange(first, C.KV, 40, 3).getValues();
  var have = {}, lastUsed = -1;
  kv.forEach(function (r, i) {
    var label = syn_str(r[0]);
    if (label) { have[label] = true; lastUsed = i; }
  });
  var add = ENGINE_SETTING_LABELS.filter(function (row) { return !have[row[0]]; }).map(function (row) {
    return [row[0], row[0] === 'Time zone' ? CONFIG.TZ : String(row[3]), SET_NOTES[row[0]] || ''];
  });
  if (add.length) sh.getRange(first + lastUsed + 1, C.KV, add.length, 3).setValues(add);
  var count = lastUsed + 1 + add.length;

  // Yes/No and Live/Log only dropdowns, found by label (one call).
  var labels = sh.getRange(first, C.KV, count, 1).getValues();
  var types = {};
  ENGINE_SETTING_LABELS.forEach(function (row) { types[row[0]] = row[2]; });
  var dv = function (values) {
    return SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(false).build();
  };
  sh.getRange(first, C.KV + 1, count, 1).setDataValidations(labels.map(function (r) {
    var t = types[syn_str(r[0])];
    return [t === 'bool' ? dv(['Yes', 'No']) : t === 'mode' ? dv(['Live', 'Log only']) : null];
  }));

  // Team
  if (!syn_str(sh.getRange(first, C.TEAM).getValue())) {
    var people = [['Rahul', 'Manager'], ['Leadership Team', 'Leadership'], ['Amit', 'Employee'], ['Bina', 'Employee'],
      ['Chetan', 'Employee'], ['Divya', 'Employee']];
    sh.getRange(first, C.TEAM, people.length, 4).setValues(people.map(function (p) {
      return [p[0], p[1], set_alias(owner, p[0].split(' ')[0].toLowerCase()), true];
    }));
  }
  sh.getRange(first, C.TEAM + 1, 30, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(CONFIG.ROLES, true).setAllowInvalid(false).build());
  sh.getRange(first, C.TEAM + 2, 30, 1).setNumberFormat('@');

  // Holidays
  if (!syn_str(sh.getRange(first, C.HOLIDAYS).getValue())) {
    sh.getRange(first, C.HOLIDAYS, 1, 2).setValues([[new Date(2026, 11, 25), 'Christmas']]);
  }
  sh.getRange(first, C.HOLIDAYS, 30, 1).setNumberFormat('ddd d mmm yyyy');
  set_styleSettings(sh);
}

/**
 * Settings in the Allo look (same as the manager's Action Center): logo + title, "Updated" line,
 * three boxes side by side — General Settings (B:D) · Team (F:I) · Holidays (K:L) — each with a bold
 * title band, green header, grey grid, black border; margins A and M; thick frame round everything.
 */
function set_styleSettings(sh) {
  var C = CONFIG.SETTINGS_COLS, H = CONFIG.ROWS.SETTINGS_HEADER, first = CONFIG.ROWS.SETTINGS_DATA;
  var BS = SpreadsheetApp.BorderStyle, W = 13, FONT = ALLO.FONT, INK = ALLO.INK, MUTED = ALLO.MUTED;
  var SPARE = 12; // input rows in the Team and Holidays boxes
  if (sh.getMaxColumns() < W) sh.insertColumnsAfter(sh.getMaxColumns(), W - sh.getMaxColumns());
  sh.setFrozenRows(0);
  sh.setFrozenColumns(0);
  set_widths(sh, [24, 330, 190, 380, 24, 130, 110, 230, 70, 24, 130, 160, 24]);
  var labels = sh.getRange(first, C.KV, 40, 1).getValues().map(function (r) { return syn_str(r[0]); });
  var count = 0;
  labels.forEach(function (l, i) { if (l) count = i + 1; });
  var lastKV = first + count - 1, lastBox = first + SPARE - 1, last = Math.max(lastKV, lastBox), max = sh.getMaxRows();
  // Clean slate for the whole area (values stay).
  sh.getRange(1, 1, max, W).breakApart().setBorder(false, false, false, false, false, false).setBackground('#FFFFFF')
    .setFontFamily(FONT).setFontSize(10).setFontColor(INK).setFontWeight('normal').setFontStyle('normal').setVerticalAlignment('middle');
  sh.getRange(1, 1, 4, W).clearContent().clearNote();
  // Row 1: logo A1:B1 + title, row 2: grey line.
  sh.getRange(1, 1, 1, 2).merge();
  try {
    sh.getRange('A1').setValue(SpreadsheetApp.newCellImage().setSourceUrl(ALLO.LOGO).setAltTextTitle('Allo Innoware').build());
  } catch (err) { sh.getRange('A1').setValue('ALLO'); }
  sh.getRange('A1').setHorizontalAlignment('center').setNote('Values, Team and Holidays can be changed by the owner. Times are 24 h (HH:mm), India time; changes apply at the next check.');
  sh.getRange(1, 3, 1, W - 3).merge().setValue('Settings').setFontSize(18).setFontWeight('bold').setHorizontalAlignment('center');
  sh.setRowHeight(1, 64);
  sh.getRange(2, 1, 1, W).merge().setValue('Updated —')
    .setFontColor(MUTED).setHorizontalAlignment('center').setBackground('#F7F8FA')
    .setBorder(null, null, true, null, null, null, '#BDBDBD', BS.SOLID_THICK);
  sh.setRowHeight(2, 26);
  sh.setRowHeight(3, 16);
  var box = function (col, n, lastRow, title) {
    sh.getRange(H - 1, col, 1, n).merge().setValue(title).setFontSize(13).setFontWeight('bold').setHorizontalAlignment('center');
    sh.getRange(H, col, 1, n).setBackground(ALLO.GREEN).setFontColor(ALLO.DARK).setFontWeight('bold').setFontSize(11)
      .setHorizontalAlignment('center').setWrap(true);
    sh.getRange(H - 1, col, lastRow - H + 2, n).setBorder(true, true, true, true, true, true, ALLO.BORDER, BS.SOLID)
      .setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_MEDIUM);
    sh.getRange(H - 1, col, 1, n).setBorder(null, null, true, null, null, null, '#000000', BS.SOLID);
    sh.getRange(H, col, 1, n).setBorder(null, null, true, null, null, null, '#000000', BS.SOLID);
  };
  sh.setRowHeight(H - 1, 32);
  sh.setRowHeight(H, 30);
  // Box 1: General Settings — label bold, value yellow (Time zone grey), note muted.
  sh.getRange(first, C.KV, count, 1).setFontWeight('bold');
  sh.getRange(first, C.KV + 1, count, 1).setBackground('#FFFFFF').setHorizontalAlignment('center');
  sh.getRange(first, C.KV + 2, count, 1).setFontColor(MUTED).setWrap(true);
  var notes = sh.getRange(first, C.KV + 2, count, 1).getValues();
  var fixed = notes.map(function (r) { return [String(r[0]).replace('Holidays are listed in columns J:K.', 'Holidays: see the Holidays box.')]; });
  if (JSON.stringify(fixed) !== JSON.stringify(notes)) sh.getRange(first, C.KV + 2, count, 1).setValues(fixed);
  var tz = labels.indexOf('Time zone');
  if (tz !== -1) sh.getRange(first + tz, C.KV + 1).setFontColor(MUTED);
  box(C.KV, 3, lastKV, 'General Settings');
  // Box 2: Team (SPARE rows, yellow inputs, Active checkbox).
  sh.getRange(first, C.TEAM, SPARE, 4).setBackground('#FFFFFF');
  sh.getRange(first, C.TEAM, SPARE, 2).setHorizontalAlignment('center');
  sh.getRange(first, C.TEAM, SPARE, 1).setFontWeight('bold');
  sh.getRange(first, C.TEAM + 3, SPARE, 1).insertCheckboxes().setHorizontalAlignment('center');
  if (max > lastBox) {
    var below = sh.getRange(lastBox + 1, C.TEAM, max - lastBox, 4);
    var vals = below.getValues();
    if (vals.every(function (r) { return r.every(function (v) { return v === '' || v === false; }); })) {
      below.clearContent().clearDataValidations().removeCheckboxes();
    }
  }
  box(C.TEAM, 4, lastBox, 'Team');
  // Box 3: Holidays.
  sh.getRange(first, C.HOLIDAYS, SPARE, 2).setBackground('#FFFFFF').setHorizontalAlignment('center');
  box(C.HOLIDAYS, 2, lastBox, 'Holidays');
  // Thick frame round everything.
  sh.getRange(1, 1, last + 2, W).setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_THICK);
}

// ---------------------------------------------------------------- Log

function set_buildLog(sh) {
  set_shape(sh, Math.max(200, sh.getMaxRows()), 7);
  var H = CONFIG.ROWS.LOG_HEADER;
  sh.getRange(H, 2, 1, 6).setValues([CONFIG.HEADERS.LOG]).setNumberFormat('@');
  set_styleLog(sh);
}

// ---------------------------------------------------------------- Cycle History

function set_buildCycleHistory(sh) {
  var fields = ENGINE_CYCLE_FIELDS, W = fields.length;
  set_shape(sh, Math.max(1000, sh.getMaxRows()), W + 1);
  var max = sh.getMaxRows();
  var H = CONFIG.ROWS.CYCLES_HEADER;
  sh.getRange(H, 2, 1, W).setValues([CONFIG.HEADERS.CYCLES]);

  var dateCols = [], dayCols = [], textCols = [];
  fields.forEach(function (f, i) {
    var L = set_colLetter(i + 2) + (H + 1) + ':' + set_colLetter(i + 2) + max;
    if (f[1] === 'scheduled') dayCols.push(L);
    else if (ENGINE_CYCLE_DATE_KEYS.indexOf(f[1]) !== -1) dateCols.push(L);
    else textCols.push(L);
  });
  sh.getRangeList(textCols).setNumberFormat('@');
  sh.getRangeList(dateCols).setNumberFormat('ddd d mmm, HH:mm');
  sh.getRangeList(dayCols).setNumberFormat('ddd d mmm yyyy');

  set_styleCycles(sh);

  sh.setFrozenRows(H);
}

// ---------------------------------------------------------------- Allo look for Log + Cycle History
// Rows 1-2 = logo + title (like the personal files); header on row 3; data from row 4.

var SET_STYLE_LOGHIST_VER = '42';

/** Applies the Allo look to Log and Cycle History once per style version (called from every refresh). */
function set_styleSystemTabsOnce(ss) {
  var props = PropertiesService.getScriptProperties();
  var log = getSheet(CONFIG.TABS.LOG, ss), cyc = getSheet(CONFIG.TABS.CYCLES, ss); // moves old layouts down first
  if (props.getProperty('STYLE_LOGHIST') === SET_STYLE_LOGHIST_VER) return;
  var tasks = getSheet(CONFIG.TABS.TASKS, ss), settingsSh = getSheet(CONFIG.TABS.SETTINGS, ss);
  set_styleLog(log);
  set_styleCycles(cyc);
  set_styleTasks(tasks);
  set_styleSettings(settingsSh);
  set_buildStartHere(getSheet(CONFIG.TABS.START, ss), ss); // texts + Allo look
  props.setProperty('STYLE_LOGHIST', SET_STYLE_LOGHIST_VER);
}

/** Row 1: logo A1:B1 + title over C1..lastCol. Row 2: grey sub-line. Thick frame round rows 1..header. */
function set_alloTop(sh, lastCol, title, sub, visCol) {
  var BS = SpreadsheetApp.BorderStyle;
  visCol = Math.min(visCol || lastCol, lastCol); // title + sub-line centred over the columns seen without scrolling
  sh.getRange(1, 1, 2, sh.getMaxColumns()).breakApart();
  sh.getRange(1, 1, 2, lastCol).clearContent().setBackground('#FFFFFF').setBorder(false, false, false, false, false, false);
  sh.getRange(1, 1, 1, 2).merge().setHorizontalAlignment('center').setVerticalAlignment('middle');
  try {
    sh.getRange('A1').setValue(SpreadsheetApp.newCellImage().setSourceUrl(ALLO.LOGO).setAltTextTitle('Allo Innoware').build());
  } catch (err) { sh.getRange('A1').setValue('ALLO'); }
  sh.getRange(1, 3, 1, visCol - 2).merge().setValue(title).setFontFamily(ALLO.FONT).setFontSize(18).setFontWeight('bold')
    .setFontColor(ALLO.INK).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange(2, 1, 1, lastCol).setBackground('#F7F8FA');
  sh.getRange(2, 1, 1, visCol).merge().setValue(sub).setFontFamily(ALLO.FONT).setFontSize(10).setFontWeight('normal')
    .setFontColor(ALLO.MUTED).setBackground('#F7F8FA').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(1, 50);
  sh.setRowHeight(2, 24);
  sh.getRange(1, 1, 2, lastCol).setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_MEDIUM);
}

/** Column A: "#" header + a running number for every filled row (INDIRECT, so inserted rows never shift it). */
function set_serialCol(sh, H) {
  sh.getRange(H + 1, 1, sh.getMaxRows() - H, 1).setNumberFormat('0');
  sh.getRange(H, 1).setFormula('={"#";ARRAYFORMULA(IF(LEN(INDIRECT("B' + (H + 1) + ':B")),ROW(INDIRECT("B' + (H + 1) +
    ':B"))-' + H + ',""))}');
}

/** Green Allo header band on row H, black lines round it. */
function set_alloHeader(sh, H, W) {
  sh.getRange(H, 1, 1, W).setBackground(ALLO.GREEN).setFontColor(ALLO.DARK).setFontFamily(ALLO.FONT).setFontSize(10)
    .setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true)
    .setBorder(true, true, true, true, true, false, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeight(H, 32);
  sh.setFrozenRows(H);
}

function set_styleLog(sh) {
  var W = 7, H = CONFIG.ROWS.LOG_HEADER, max = sh.getMaxRows();
  set_widths(sh, [50, 180, 130, 160, 170, 100, 560]);
  sh.getRange(H + 1, 1, max - H, W).setFontFamily(ALLO.FONT).setFontSize(10).setFontColor(ALLO.INK)
    .setBorder(false, false, false, false, false, false);
  sh.getRange(H + 1, 1, max - H, 6).setHorizontalAlignment('center');
  sh.getRange(H + 1, 1, max - H, 1).setFontColor(ALLO.MUTED);
  sh.getRange(H + 1, 7, max - H, 1).setHorizontalAlignment('left');
  set_serialCol(sh, H);
  set_alloTop(sh, W, 'Log', 'Updated —');
  sh.getRange('A1').setNote('Every meaningful event, newest first: completions, alerts, escalations, actions, errors. Read-only.');
  set_alloHeader(sh, H, W);
  // Event colours = the Allo status colours used everywhere else (red = problem, pink = alert, green = done).
  var col = sh.getRange('D' + H + ':D' + max); // from the header row, so rows inserted under it stay inside
  var rule = function (text, bg, fg) {
    return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(text).setBackground(bg).setFontColor(fg)
      .setBold(true).setRanges([col]).build();
  };
  sh.setConditionalFormatRules([
    rule('ERROR', '#DA3F3F', '#FFFFFF'),
    rule('WARN', '#FAECD7', '#D2861A'),
    rule('LEAD_ESC_SENT', '#DA3F3F', '#FFFFFF'),
    rule('MGR_ALERT_SENT', '#FBEAEA', '#DA3F3F'),
    rule('MGR_RESOLVED_SENT', '#D1ECCF', '#3A8735'),
    rule('LEAD_RESOLVED_SENT', '#D1ECCF', '#3A8735'),
    rule('REMINDER_SENT', '#FAECD7', '#D2861A'),
    rule('UPCOMING_SENT', '#EEF5DC', '#5E7F12'),
    rule('OVERDUE_SENT', '#FBEAEA', '#DA3F3F'),
    rule('NEW_TASK_SENT', '#EEF5DC', '#5E7F12'),
    rule('ACTION_NOTICE_SENT', '#EEF1F6', '#5F6B7A'),
    rule('COMPLETED', '#D1ECCF', '#3A8735'),
    rule('ACTION', '#EEF1F6', '#5F6B7A'),
    rule('EXCUSED', '#EEF1F6', '#5F6B7A'),
    rule('MISSED', '#FBEAEA', '#DA3F3F'),
    rule('REJECTED', '#FFFFFF', '#DA3F3F'),
    rule('FLAGGED', '#FAECD7', '#D2861A'),
    rule('TEST_RESULT', '#EEF5DC', '#5E7F12'),
    rule('DAILY_OK', '#FFFFFF', '#3A8735')
  ]);
}

function set_styleCycles(sh) {
  var fields = ENGINE_CYCLE_FIELDS, F = fields.length, W = F + 1, H = CONFIG.ROWS.CYCLES_HEADER, max = sh.getMaxRows();
  var keys = fields.map(function (f) { return f[1]; });
  sh.setFrozenColumns(0); // the logo merge spans A:B
  // Roomy columns so dates never touch (column A = "#").
  var widths = { cycleId: 170, taskId: 90, task: 220, employee: 110, frequency: 130, proofType: 130, scheduled: 150,
    proof: 260, flag: 220, actionNote: 240, escalationReason: 280, account: 220, state: 110 };
  sh.setColumnWidth(1, 50);
  fields.forEach(function (f, i) {
    var w = widths[f[1]] || (ENGINE_CYCLE_DATE_KEYS.indexOf(f[1]) !== -1 ? 160 : 150);
    sh.setColumnWidth(i + 2, w);
  });
  sh.getRange(H + 1, 1, max - H, W).setFontFamily(ALLO.FONT).setFontSize(10).setFontColor(ALLO.INK)
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setBorder(false, false, false, false, false, false);
  sh.getRange(H + 1, 1, max - H, 1).setFontColor(ALLO.MUTED);
  set_serialCol(sh, H);
  var stateIdx = keys.indexOf('state') + 2;
  sh.hideColumns(keys.indexOf('token') + 2);
  var filter = sh.getFilter();
  if (filter && (filter.getRange().getRow() !== H || filter.getRange().getColumn() !== 1 ||
      filter.getRange().getNumColumns() !== W)) { filter.remove(); filter = null; }
  if (!filter) sh.getRange(H, 1, max - H + 1, W).createFilter();
  set_alloTop(sh, W, 'Cycle History', 'Updated —', stateIdx);
  sh.getRange('A1').setNote('One row per task per cycle, newest first: the system\'s own record. Read-only.');
  set_alloHeader(sh, H, W);
  // Colour only in the State cell (same rule as the manager file).
  var stateCol = set_colLetter(stateIdx);
  var rng = sh.getRange(stateCol + (H + 1) + ':' + stateCol + max);
  var rule = function (state, bg, fg) {
    return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(state).setBackground(bg).setFontColor(fg)
      .setBold(true).setRanges([rng]).build();
  };
  sh.setConditionalFormatRules([
    rule('Done', '#D1ECCF', '#3A8735'), rule('Done late', '#EEF5DC', '#5E7F12'),
    rule('Missed', '#FBEAEA', '#DA3F3F'), rule('Excused', '#EEF1F6', '#5F6B7A'), rule('Open', '#F4F4F4', '#777777')
  ]);
}

/** Grey "Updated …" line (row 2) on Task Master, Settings, Log and Cycle History, every refresh. */
function set_stampUpdated(ss, now) {
  var text = 'Updated ' + fmtDateTime(now);
  [CONFIG.TABS.TASKS, CONFIG.TABS.SETTINGS, CONFIG.TABS.LOG, CONFIG.TABS.CYCLES].forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (sh && /^Updated/.test(String(sh.getRange('A2').getValue()))) sh.getRange('A2').setValue(text);
  });
}

// ---------------------------------------------------------------- protections

/** Everything protected (owner-only) except the yellow input cells. */
function set_protectAll(sheets, owner) {
  var T = CONFIG.TABS, SH = CONFIG.SH;
  var spec = {};
  spec[T.START] = [SET_EMAIL_BOX, SH.RUN_TESTS, SH.RUN_CHECK];
  spec[T.MY] = []; // read-only overview
  spec[T.MGR] = []; // the renderer opens the Action/Note cells of the Needs-attention rows
  spec[T.TASKS] = ['C' + CONFIG.ROWS.TASKS_DATA + ':I' + sheets[T.TASKS].getMaxRows()]; // C..I = inputs (A = #, B = Task ID)
  var SC = CONFIG.SETTINGS_COLS, SF = CONFIG.ROWS.SETTINGS_DATA, L = set_colLetter;
  spec[T.SETTINGS] = [L(SC.KV + 1) + SF + ':' + L(SC.KV + 1) + (SF + 39), L(SC.TEAM) + SF + ':' + L(SC.TEAM + 3) + (SF + 29),
    L(SC.HOLIDAYS) + SF + ':' + L(SC.HOLIDAYS + 1) + (SF + 29)];
  spec[T.LOG] = [];
  spec[T.CYCLES] = [];
  Object.keys(spec).forEach(function (name) { set_protect(sheets[name], spec[name], owner); });
}

function set_protect(sh, a1s, owner) {
  sh.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (p) { p.remove(); });
  var list = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
  var p = list[0] || sh.protect();
  list.slice(1).forEach(function (x) { x.remove(); });
  p.setDescription('Recurring Tasks: managed by the script — only the yellow cells are for typing');
  p.setWarningOnly(false);
  p.setUnprotectedRanges(a1s.map(function (a1) { return sh.getRange(a1); }));
  // Google's documented pattern: add the owner, then remove EVERY editor (the owner can't be removed).
  // Without an explicit removeEditors call the protection stays open to every file editor.
  p.addEditor(Session.getEffectiveUser());
  p.removeEditors(p.getEditors());
  if (p.canDomainEdit()) p.setDomainEdit(false);
}

/**
 * One-off cleanup before recording the demo video (run once from the editor, owner only).
 * Keeps only the brief's four tasks (T-001..T-004) and deletes every other Task Master row.
 * Empties Cycle History (the Log is kept), and restarts the kept tasks on CLEANUP_START so no
 * catch-up alerts fire. Version history (File > Version history) can restore the old data.
 */
var CLEANUP_KEEP = ['T-001', 'T-002', 'T-003', 'T-004'];
var CLEANUP_START = new Date(2026, 11, 3); // Thu 3 Dec 2026
function cleanupForRecording() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) throw new Error('A check is running - try again in a minute.');
  try {
    var ss = getSS();
    var tm = getSheet(CONFIG.TABS.TASKS, ss);
    var first = CONFIG.ROWS.TASKS_DATA, C0 = CONFIG.ROWS.TASKS_COL0, last = tm.getLastRow();
    var ids = tm.getRange(first, C0, last - first + 1, 1).getValues().map(function (r) { return String(r[0]).trim(); });
    var k = CLEANUP_KEEP.length;
    if (ids.slice(0, k).join() !== CLEANUP_KEEP.join()) throw new Error('First rows are not ' + CLEANUP_KEEP.join(', ') + ' - stopped, nothing changed.');
    // Kept tasks restart on CLEANUP_START; every row below them is deleted in one call.
    tm.getRange(first, C0 + 5, k, 1).setValues(CLEANUP_KEEP.map(function () { return [CLEANUP_START]; }));
    var extra = last - (first + k) + 1;
    if (extra > 0) { tm.showRows(first + k, extra); tm.deleteRows(first + k, extra); }
    // Rebuild the empty input rows below (100-row shape, dropdowns, checkboxes, typeable cells).
    set_buildTaskMaster(tm, ss);
    set_protect(tm, ['C' + first + ':I' + tm.getMaxRows()], ss.getOwner() && ss.getOwner().getEmail());
    // Cycle History: remove all test rounds (the Log is kept as the record of real runs).
    writeCycles([], ss);
    var props = syn_props();
    props.setProperty(SYN_PROPS.NEW_TASK_KNOWN, JSON.stringify(CLEANUP_KEEP)); // no "New task" emails for the kept four
    props.deleteProperty(SYN_PROPS.RENDER_HASH); // redraw every Sheet at the next check
    Logger.log('Kept ' + CLEANUP_KEEP.join(', ') + '. Deleted ' + extra + ' rows: ' + ids.slice(k).join(', '));
  } finally { lock.releaseLock(); }
}


/** Demo data for the recording: six realistic portal tasks for Bina, Chetan and Divya (Amit is kept clean). */
var DEMO_TASKS = [
  ['T-005', 'DEMO - Weekly GST upload', 'Bina', 'Every 7 days', 'Ticket ID', new Date(2026, 11, 3)],
  ['T-006', 'DEMO - Vendor payment ticket', 'Bina', 'Every 15 days', 'Ticket ID', new Date(2026, 11, 4)],
  ['T-007', 'DEMO - Stock reconciliation', 'Chetan', 'Every 7 days', 'Ticket ID', new Date(2026, 11, 4)],
  ['T-008', 'DEMO - Customer complaint review', 'Chetan', 'Every 30 days', 'Ticket ID', new Date(2026, 11, 5)],
  ['T-009', 'DEMO - Dispatch report update', 'Divya', 'Every 7 days', 'Ticket ID', new Date(2026, 11, 3)],
  ['T-010', 'DEMO - Monthly expense claims', 'Divya', 'Every 30 days', 'Ticket ID', new Date(2026, 11, 5)]
];
function seedDemoTasks() {
  var r = withLock(function () {
    var ss = getSS(), tm = getSheet(CONFIG.TABS.TASKS, ss), first = CONFIG.ROWS.TASKS_DATA, C0 = CONFIG.ROWS.TASKS_COL0;
    var ids = tm.getRange(first, C0, 30, 2).getValues();
    var row = first; while (row < first + 30 && String(ids[row - first][0] || ids[row - first][1]).trim()) row++;
    var hint = 'Do the task on the portal, update the ticket, then type the Ticket ID here.';
    tm.getRange(row, C0, DEMO_TASKS.length, 8).setValues(DEMO_TASKS.map(function (t) { return t.concat([hint, true]); }));
    SpreadsheetApp.flush();
    return runCheck(new Date(), { source: 'menu' });
  }, 60000);
  Logger.log(r.ran ? JSON.stringify(r.result).slice(0, 600) : 'Busy - try again in a minute.');
}

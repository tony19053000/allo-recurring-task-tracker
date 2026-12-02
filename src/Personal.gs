/**
 * Personal.gs — one small Google Sheet per active employee and one for the manager
 * (ARCHITECTURE.md §12). Please don't edit — use the Start Here checkboxes.
 *
 * The main Sheet stays the only "brain": personal Sheets hold no code and no formulas. The
 * script writes values into them and an installable edit trigger on each file sends the
 * typed proofs / actions back through the same handlers as the main Sheet.
 * Registry: Script Property PERSONAL_SHEETS = {"<email>|<role>": {id, role, name, email, gids}}.
 */

// Manager tabs renamed 1 Dec (old name → key): renamed in place on the next refresh.
var PER_TABS_OLD = { MGR: 'Manager View', TEAM: 'Team Tasks', TEAM_HIST: 'Team History', STATS: 'Team Stats' };

var PER_PROPS = { OPEN_PREFIX: 'PER_OPEN_', MGR_PREFIX: 'PER_MGR_INPUT_', START_HASH: 'PER_START_HASH',
  TEAM_FV_PREFIX: 'PER_TEAM_FV_' };

var PER_TABS = {
  MY: 'My Tasks', HIST: 'My History',
  MGR: 'Action Center', TEAM: 'Team Overview', TEAM_HIST: 'Completion Log', STATS: 'Team Performance'
};

// Employee My Tasks: title row 1, Updated row 2, box "At a Glance" rows 4-6, box "My Pending Tasks" title row 8, header row 9, data from 10, then box "Coming Next".
// Read-only tabs: title row 1, note row 2, header row 3, data from 4.
var PER_ROWS = { TILE_TITLE: 4, TILE_LABELS: 5, TILE_VALUES: 6, NOTE: 8, MY_HEADER: 9, MY_DATA: 10, RO_HEADER: 3, RO_DATA: 4 };

var PER_HEADERS = {
  MY: ['Cycle ID', 'Task', 'Cycle', 'Due', 'Status', 'What to enter', 'Proof', 'Result'],
  TILES: ['Pending', 'Overdue', 'On time %', 'On-time streak', 'Done (all time)'],
  HIST: ['Cycle', 'Task', 'Due', 'Status', 'Done at', 'Proof', 'Manager action · note', 'Escalated'],
  TEAM_HIST: ['Cycle', 'Employee', 'Task', 'Due', 'Status', 'Done at', 'Proof', 'Flag', 'Manager action · note', 'Escalated'],
  STATS: ['Employee', 'Cycles (all time)', 'Done on time', 'Done late', 'Missed', 'Excused', 'On-time %',
    'Current streak', 'Overdue now', 'Pending now']
};

var PER_TEAM_NOTE = 'One row per task, most urgent first. Read-only: employees enter proofs in their own Sheets.';

// Team Tasks (manager file): A..K, starting at column A (no hidden ID column; nothing reads it).
var PER_TEAM_HEADERS = ['#', 'Employee', 'Task', 'How often', 'Status', 'Due', 'Late by / Time left',
  'Done at', 'Proof type', 'Proof', 'Manager action', 'Next due'];
// Column numbers (1-based) used below.
var PT = { NUM: 1, EMP: 2, TASK: 3, STATUS: 5, PTYPE: 9, PROOF: 10, ACTION: 11, NEXT: 12 };

// Only the Status cell gets a strong colour: [background, text].
var PER_TEAM_STATUS = {
  'Escalated': ['#DA3F3F', '#FFFFFF'], 'Overdue': ['#FBEAEA', '#DA3F3F'], 'Manager alerted': ['#FBEAEA', '#DA3F3F'],
  'Due today': ['#FAECD7', '#D2861A'],
  'Done ✓': ['#D1ECCF', '#3A8735'], 'Done late': ['#EEF5DC', '#5E7F12']
};
// The future label (ENGINE_TEAM_FUTURE, e.g. "Pending"): light grey, muted text.
var PER_TEAM_FUTURE_COLOR = ['#F4F4F4', '#777777'];

// Allo Innoware brand (alloinnoware.com, docs/ALLO_UI_STYLE_REPORT.md).
var ALLO = { GREEN: '#A6CE39', INK: '#333333', DARK: '#222222', MUTED: '#777777', TINT: '#F7F8FA',
  BORDER: '#DEDEDE', FONT: 'Montserrat',
  LOGO: 'https://alloinnoware.com/cdn/shop/files/allo-logo_d87af41a-0c19-4c9b-b68a-b1ac0b8b4643.png?v=1780302795&width=300' };

var PER_OPENED = {}; // spreadsheets opened in this execution, by ID

// ---------------------------------------------------------------- registry

function per_registry() {
  var raw = syn_props().getProperty(CORE_PROPS.PERSONAL);
  if (!raw) return {};
  try { return JSON.parse(raw) || {}; } catch (err) { return {}; }
}

function per_saveRegistry(reg) {
  syn_props().setProperty(CORE_PROPS.PERSONAL, JSON.stringify(reg));
}

function per_key(email, role) {
  return String(email || '').trim().toLowerCase() + '|' + role;
}

/** Registry entry for a file ID (or null). */
function per_entryById(id) {
  var reg = per_registry();
  for (var k in reg) {
    if (Object.prototype.hasOwnProperty.call(reg, k) && reg[k] && reg[k].id === id) return reg[k];
  }
  return null;
}

/** Who gets a personal Sheet: every active Employee with an email, and the first active Manager. */
function per_people(team) {
  var out = [], mgr = null;
  (team || []).forEach(function (p) {
    if (!p.active || !p.email) return;
    if (p.role === 'Employee') out.push({ name: p.name, email: p.email, role: 'Employee' });
    else if (p.role === 'Manager' && !mgr) mgr = { name: p.name, email: p.email, role: 'Manager' };
  });
  if (mgr) out.push(mgr);
  return out;
}

/**
 * True while this person still gets updates (active, same role; for Manager: the first one).
 * Matched by email + role, so a renamed person is not locked out.
 */
function per_isCurrent(team, email, role) {
  var key = per_key(email, role);
  return per_people(team).some(function (p) { return per_key(p.email, p.role) === key; });
}

/** The current Team name for a registry entry (it may have been renamed since). */
function per_currentName(team, entry) {
  var key = per_key(entry.email, entry.role);
  var p = per_people(team).filter(function (x) { return per_key(x.email, x.role) === key; })[0];
  return p ? p.name : entry.name;
}

function per_open(id) {
  if (!PER_OPENED[id]) PER_OPENED[id] = SpreadsheetApp.openById(id);
  return PER_OPENED[id];
}

function per_fileUrl(entry, tab) {
  var gid = entry.gids && entry.gids[tab] !== undefined ? '#gid=' + entry.gids[tab] : '';
  return 'https://docs.google.com/spreadsheets/d/' + entry.id + '/edit' + gid;
}

/** {manager: url or '', employees: {name: url}} for the people who currently get updates. */
function per_urls(team) {
  var reg = per_registry(), out = { manager: '', employees: {} };
  per_people(team).forEach(function (p) {
    var e = reg[per_key(p.email, p.role)];
    if (!e) return;
    if (p.role === 'Manager') out.manager = per_fileUrl(e, PER_TABS.MGR);
    else out.employees[p.name] = per_fileUrl(e, PER_TABS.MY);
  });
  return out;
}

// ---------------------------------------------------------------- creating files

/**
 * Creates a missing personal Sheet for each current person, shares it with them, installs its
 * edit trigger and lists it on Start Here. Re-running never duplicates a file.
 * opts.rebuild: re-apply layout, formatting and protections to existing files too (setup).
 */
function per_ensureFiles(state, opts) {
  opts = opts || {};
  var props = syn_props();
  var main = getSS();
  if (!props.getProperty(CORE_PROPS.MAIN_ID)) props.setProperty(CORE_PROPS.MAIN_ID, main.getId());
  var reg = per_registry();
  var people = per_people(state.team);
  var owner = syn_ownerEmail(main);

  people.forEach(function (p) {
    var key = per_key(p.email, p.role), e = reg[key], ss = null, created = false;
    try {
      if (e) {
        var got = per_tryOpen(e.id);
        if (got.error) {
          // A temporary Google error: keep the registry as it is and try again next run.
          log_add('ERROR', '', p.name, 'Could not open ' + p.name + '\'s personal Sheet (will retry): ' + got.error);
          return;
        }
        ss = got.ss; // null = really gone → a new file below
      }
      if (!ss) {
        ss = SpreadsheetApp.create(per_fileTitle(p));
        PER_OPENED[ss.getId()] = ss;
        e = { id: ss.getId(), role: p.role, name: p.name, email: p.email, gids: {} };
        reg[key] = e;
        created = true;
        per_saveRegistry(reg); // saved at once so a later failure can't orphan the file
        log_add('ACTION', '', p.name, 'Personal Sheet created for ' + p.name + ' (' + p.role + ')');
      }
      if (created || opts.rebuild || e.name !== p.name || !e.gids || !Object.keys(e.gids).length) {
        if (e.name !== p.name) ss.rename(per_fileTitle(p));
        e.name = p.name;
        e.gids = p.role === 'Manager' ? per_buildManagerFile(ss, p, owner) : per_buildEmployeeFile(ss, p, owner);
        props.deleteProperty(PER_PROPS.OPEN_PREFIX + e.id);
        props.deleteProperty(PER_PROPS.MGR_PREFIX + e.id);
        per_saveRegistry(reg);
      }
      if (created) per_share(ss, p.email, owner);
    } catch (err) {
      log_add('ERROR', '', p.name, 'Personal Sheet for ' + p.name + ' failed: ' + syn_errText(err));
    }
  });
  per_syncTriggers(reg);
}

/**
 * {ss} when the file opens; {ss: null} when it is really gone (not found / trashed, twice);
 * {error} for any other failure (treated as temporary).
 */
function per_tryOpen(id) {
  var gone = /not found|does not exist|trashed|no item/i;
  for (var i = 0; i < 2; i++) {
    try {
      return { ss: per_open(id) };
    } catch (err) {
      var msg = syn_errText(err);
      if (!gone.test(msg)) return { error: msg };
      if (i === 0) Utilities.sleep(1000);
    }
  }
  return { ss: null };
}

function per_fileTitle(p) {
  return p.role === 'Manager' ? 'Allo Tasks – Manager (' + p.name + ')' : 'Allo Tasks – ' + p.name;
}

/** Editor access for that person only (needed to type in the yellow cells). */
function per_share(ss, email, owner) {
  if (!email || String(email).toLowerCase() === String(owner || '').toLowerCase()) return;
  var have = ss.getEditors().map(function (u) { return String(u.getEmail() || '').toLowerCase(); });
  if (have.indexOf(String(email).toLowerCase()) !== -1) return;
  try {
    ss.addEditor(email);
  } catch (err) {
    // e.g. a "+" alias of the owner's own address: Google treats it as the owner.
    log_add('ERROR', '', '', 'Could not share a personal Sheet with ' + email + ': ' + syn_errText(err));
  }
}

/** One handleEdit trigger per registered file; removes ones whose file is no longer registered. */
function per_syncTriggers(reg) {
  var mainId = core_mainId();
  var ids = Object.keys(reg).map(function (k) { return reg[k].id; });
  var have = {};
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() !== 'handleEdit') return;
    var src = '';
    try { src = t.getTriggerSourceId(); } catch (err) { src = ''; }
    if (!src || src === mainId) return;
    if (ids.indexOf(src) === -1 || have[src]) ScriptApp.deleteTrigger(t);
    else have[src] = true;
  });
  ids.forEach(function (id) {
    if (!have[id]) ScriptApp.newTrigger('handleEdit').forSpreadsheet(id).onEdit().create();
  });
}

/** A tab by name; the new file's default "Sheet1" is reused for the first one. */
function per_tab(ss, name, index) {
  var sh = ss.getSheetByName(name);
  if (sh) return sh;
  var sheets = ss.getSheets();
  var known = Object.keys(PER_TABS).map(function (k) { return PER_TABS[k]; });
  var spare = sheets.filter(function (x) {
    return known.indexOf(x.getName()) === -1 && x.getLastRow() === 0 && x.getLastColumn() === 0;
  })[0];
  if (spare) return spare.setName(name);
  return ss.insertSheet(name, Math.min(index, sheets.length));
}

/** Title in row 1 and a note in row 2, from column `col` (2 when column A is hidden). */
function per_title(sh, text, note, width, col) {
  col = col || 1;
  if (col > 1) sh.getRange(1, 1, 2, col - 1).clearContent();
  sh.getRange(1, col).setValue(text).setFontSize(16).setFontWeight('bold').setFontColor(SYN_STYLE.HEADER_BG);
  sh.setRowHeight(1, 34);
  if (note) {
    sh.getRange(2, 1, 1, width).breakApart();
    sh.getRange(2, col, 1, width - col + 1).merge().setValue(note).setWrap(true)
      .setBackground('#E8F0FE').setFontColor('#174EA6');
  }
}

/** A read-only table tab: title, note, header on row 3, plain-text body, status colours. */
function per_buildReadOnly(sh, title, note, headers, widths, statusCol, rows, owner, titleCol) {
  var W = headers.length, first = PER_ROWS.RO_DATA;
  set_shape(sh, Math.max(rows, sh.getMaxRows()), W);
  set_widths(sh, widths);
  per_title(sh, title, note, W, titleCol);
  set_headerStyle(sh.getRange(PER_ROWS.RO_HEADER, 1, 1, W).setValues([headers]));
  sh.setRowHeight(PER_ROWS.RO_HEADER, 30);
  var n = sh.getMaxRows() - first + 1;
  sh.getRange(first, 1, n, W).setNumberFormat('@').setWrap(true).setVerticalAlignment('middle');
  if (statusCol) {
    var colIdx = headers.indexOf('Status') + 1;
    sh.getRange(first, colIdx, n, 1).setHorizontalAlignment('center');
    sh.setConditionalFormatRules(set_statusRules([sh.getRange(first, 1, n, W)], statusCol, first));
  }
  sh.setFrozenRows(PER_ROWS.RO_HEADER);
  set_protect(sh, [], owner);
}

/** Employee file: My Tasks (tiles + table + coming next) and My History. Returns {tab: gid}. */
function per_buildEmployeeFile(ss, p, owner) {
  ss.setSpreadsheetTimeZone(CONFIG.TZ);
  var my = per_tab(ss, PER_TABS.MY, 0);
  var hist = per_tab(ss, PER_TABS.HIST, 1);

  var R = PER_ROWS, rows = 200, first = R.MY_DATA, W = 8;
  set_shape(my, Math.max(rows, my.getMaxRows()), W);
  set_widths(my, [110, 200, 100, 130, 125, 260, 280, 290]);
  my.getRange('B1').setValue('My Tasks').setFontSize(16).setFontWeight('bold').setFontColor(SYN_STYLE.HEADER_BG);
  my.getRange('H1').setFontColor(SYN_STYLE.MUTED).setHorizontalAlignment('right');
  my.setRowHeight(1, 34);
  my.getRange(R.TILE_LABELS, 2, 1, 5).setValues([PER_HEADERS.TILES])
    .setBackground(SYN_STYLE.TILE_BG).setFontColor(SYN_STYLE.MUTED).setFontWeight('bold').setFontSize(9)
    .setHorizontalAlignment('center').setWrap(true);
  my.getRange(R.TILE_VALUES, 2, 1, 5).setBackground(SYN_STYLE.TILE_BG).setFontSize(20).setFontWeight('bold')
    .setHorizontalAlignment('center').setNumberFormat('@');
  my.getRange(R.TILE_LABELS, 2, 2, 5)
    .setBorder(true, true, true, true, true, null, '#FFFFFF', SpreadsheetApp.BorderStyle.SOLID_THICK);
  my.setRowHeight(R.TILE_LABELS, 28);
  my.setRowHeight(R.TILE_VALUES, 46);
  my.getRange(R.NOTE, 2, 1, W - 1).breakApart().merge()
    .setValue('Put your proof in the yellow cell: the Ticket ID for portal tasks, or the exact message you posted in ' +
      'WhatsApp for the daily update (double-click the cell, then paste). The row turns green and the next due ' +
      'date appears. Only your own tasks are listed here.')
    .setWrap(true).setBackground('#E8F0FE').setFontColor('#174EA6');
  my.setRowHeight(R.NOTE, 40);

  var head = my.getRange(R.MY_HEADER, 1, 1, W).setValues([PER_HEADERS.MY]);
  set_headerStyle(head);
  my.getRange(R.MY_HEADER, 7).setBackground('#F9AB00').setFontColor(SYN_STYLE.HEADER_BG);
  my.setRowHeight(R.MY_HEADER, 30);
  var n = my.getMaxRows() - first + 1, last = my.getMaxRows();
  my.getRange(first, 1, n, W).setNumberFormat('@').setWrap(true).setFontWeight('normal').setBackground(null);
  my.getRange(first, 8, n, 1).setFontColor(SYN_STYLE.MUTED);
  my.getRange(first, 5, n, 1).setHorizontalAlignment('center');
  my.setConditionalFormatRules(
    set_statusRules([my.getRange('B' + first + ':F' + last), my.getRange('H' + first + ':H' + last)], 'E', first)
      .concat(set_statusRules([my.getRange('G' + first + ':G' + last)], 'E', first, true))
      // Open rows of the table (Cycle ID in A): the Proof cell is a strong yellow.
      .concat([SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=AND($A' + first + '<>"",$E' + first + '<>"",NOT(REGEXMATCH($E' + first +
          ',"^(Done|Missed|Excused)")))')
        .setBackground('#FFD966').setRanges([my.getRange('G' + first + ':G' + last)]).build()])
      .concat([SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('✗').setFontColor(SYN_STYLE.RED)
        .setBold(true).setRanges([my.getRange('H' + first + ':H' + last)]).build()]));
  my.hideColumns(1);
  my.setFrozenRows(R.MY_HEADER);
  set_protect(my, [], owner); // the renderer opens the Proof cells of the table rows

  per_buildReadOnly(hist, p.name + ' — My History', 'Every finished cycle, all time, newest first. Read-only.',
    PER_HEADERS.HIST, [100, 200, 130, 110, 130, 260, 240, 260], 'D', 300, owner);

  return per_gids(ss, [PER_TABS.MY, PER_TABS.HIST]);
}

/** Manager file: Manager View (same as the main tab), Team Tasks, Team History, Team Stats. */
function per_buildManagerFile(ss, p, owner) {
  ss.setSpreadsheetTimeZone(CONFIG.TZ);
  var names = [PER_TABS.MGR, PER_TABS.TEAM, PER_TABS.TEAM_HIST, PER_TABS.STATS];
  var tabs = names.map(function (name, i) { return per_tab(ss, name, i); });

  set_buildManagerView(tabs[0]);
  set_protect(tabs[0], [], owner); // the renderer opens the Action/Note cells

  per_buildTeamTasks(tabs[1], owner);
  per_buildReadOnly(tabs[2], 'Task Completion Log', 'Every cycle of every employee, all time, newest first. Read-only.',
    PER_HEADERS.TEAM_HIST, [100, 100, 190, 130, 110, 130, 220, 180, 220, 240], 'E', 500, owner);
  per_buildReadOnly(tabs[3], 'Team Performance Stats', 'All time, per employee. On-time % leaves out excused cycles and cycles ' +
    'not due yet (finishing early counts as on time). Streak = latest cycles done on time in a row.',
    PER_HEADERS.STATS, [130, 110, 100, 90, 80, 80, 90, 110, 100, 100], null, 50, owner);
  tabs[3].getRange(PER_ROWS.RO_DATA, 2, tabs[3].getMaxRows() - PER_ROWS.RO_DATA + 1, 9).setHorizontalAlignment('center');

  return per_gids(ss, names);
}

/**
 * Team Tasks tab of the manager file. Row 1: title, live counts, "Updated …". Row 2: note.
 * Row 3: headings. Fully locked, read-only; rewritten from the main Sheet on every run.
 * (Filters were tried and removed on 1 Dec — maybe later.)
 */
function per_renderTeamTasks(ss, e, ps, now) {
  var teamSh = ss.getSheetByName(PER_TABS.TEAM), W = PER_TEAM_HEADERS.length, first = PER_ROWS.RO_DATA;
  if (teamSh.getRange(PER_ROWS.RO_HEADER, 1).getValue() !== '#' ||
      teamSh.getRange(PER_ROWS.RO_HEADER, W).getValue() !== 'Next due') per_buildTeamTasks(teamSh, syn_ownerEmail());
  var trows = eng_teamTaskRows(ps, now);
  var f = teamSh.getFilter();
  if (f) f.remove(); // earlier Google-filter version

  var tasks = trows.map(function (r, i) {
    return [String(i + 1), r.employee, r.task, r.frequency, r.status, r.dueAt ? fmtDateTime(r.dueAt) : '', r.timing,
      r.completedAt ? fmtDateTime(r.completedAt) : '', r.proofType, r.proof,
      r.actionInfo ? r.managerAction + ' ⓘ' : r.managerAction,
      r.nextDue ? fmtDateTime(r.nextDue) : '—'];
  });
  per_writeBlock(teamSh, first, W, tasks, ['', 'No active tasks.']);
  // Task rows + 40 empty grid rows (keeps Google's "Add more rows" box off-screen).
  var n = Math.max(1, trows.length), need = first + n - 1, maxR = teamSh.getMaxRows(), want = need + 40;
  if (maxR > want) teamSh.deleteRows(want + 1, maxR - want);
  else if (maxR < want) teamSh.insertRowsAfter(maxR, want - maxR);
  teamSh.getRange(need + 1, 1, want - need, W).setBackground(null).clearNote().setFontSize(11)
    .setBorder(false, false, false, false, false, false);

  // Body: white, Status cell tinted, Employee/Task/Proof left, the rest centred.
  var bgs = [], fgs = [], notes = [], pnotes = [];
  for (var i = 0; i < n; i++) {
    var r = i < trows.length ? trows[i] : null, stt = r ? r.status : '';
    var col = PER_TEAM_STATUS[stt] || (stt && stt === ENGINE_TEAM_FUTURE ? PER_TEAM_FUTURE_COLOR : [null, ALLO.INK]);
    var rb = [], rf = [];
    for (var c = 1; c <= W; c++) {
      rb.push(c === PT.STATUS && col[0] ? col[0] : '#FFFFFF');
      rf.push(c === PT.STATUS ? col[1] : ALLO.INK);
    }
    bgs.push(rb);
    fgs.push(rf);
    notes.push([r ? r.actionInfo || '' : '']); // Manager action: reason on hover
    pnotes.push([r ? r.proofFull || '' : '']); // Proof: full text on hover
  }
  teamSh.getRange(first, 1, n, W).setBackgrounds(bgs).setFontColors(fgs).setFontFamily(ALLO.FONT).setFontSize(11)
    .setVerticalAlignment('middle').setFontWeight('normal').setHorizontalAlignment('center');
  [PT.EMP, PT.TASK, PT.PROOF].forEach(function (c) { teamSh.getRange(first, c, n, 1).setHorizontalAlignment('left'); });
  teamSh.getRange(first, PT.EMP, n, 1).setFontWeight('bold');
  teamSh.getRange(first, PT.STATUS, n, 1).setFontWeight('bold');
  teamSh.getRange(first, PT.NUM, n, 1).setFontColor(ALLO.MUTED);
  teamSh.getRange(first, PT.ACTION, n, 1).setNotes(notes);
  teamSh.getRange(first, PT.PROOF, n, 1).setWrap(true).setNotes(pnotes);
  set_widths(teamSh, [40, 115, 215, 105, 145, 155, 150, 150, 125, 245, 150, 155]); // fits a 1920px screen
  teamSh.setRowHeights(first, n, 24);
  if (trows.length) teamSh.autoResizeRows(first, trows.length);

  // Row 1: Allo logo (A1:B1, in-cell picture) · "Team Tasks" centred across C1:L1.
  teamSh.getRange(1, 1, 2, W).breakApart(); // whole top area at once (merges span rows 1-2)
  var r1 = teamSh.getRange(1, 1, 1, W);
  r1.clearContent().setBackground('#FFFFFF').setBorder(false, false, false, false, false, false);
  teamSh.getRange('A1').setNote(PER_TEAM_NOTE).setHorizontalAlignment('center').setVerticalAlignment('middle');
  teamSh.getRange(1, 3, 1, W - 2).merge().setValue('Team Overview').setFontFamily(ALLO.FONT).setFontSize(18)
    .setFontWeight('bold').setFontColor(ALLO.INK).setHorizontalAlignment('center').setVerticalAlignment('middle');
  teamSh.setRowHeight(1, 46);

  // Row 2: one clear summary line, centred, dark text, numbers bold.
  var bits = [[String(trows.length), true], [trows.length === 1 ? ' task' : ' tasks', false], ['     |     ', false]];
  per_teamSummaryParts(trows).forEach(function (p, i) {
    var m = p[0].match(/^(\d+)(.*)$/);
    if (i) bits.push(['   ·   ', false]);
    if (m) { bits.push([m[1], true]); bits.push([m[2], false]); } else bits.push([p[0], false]);
  });
  bits.push(['     |     Updated ' + fmtDateTime(now), false]);
  var full = bits.map(function (b) { return b[0]; }).join('');
  var rtb = SpreadsheetApp.newRichTextValue().setText(full), at = 0;
  bits.forEach(function (b) {
    if (b[0]) rtb.setTextStyle(at, at + b[0].length, SpreadsheetApp.newTextStyle().setBold(b[1])
      .setForegroundColor(ALLO.INK).setFontSize(11).setFontFamily(ALLO.FONT).build());
    at += b[0].length;
  });
  var r2 = teamSh.getRange(2, 3, 1, W - 2);
  r2.clearDataValidations().clearContent().setBackground('#FFFFFF').setBorder(false, false, false, false, false, false);
  teamSh.getRange(2, 3, 1, W - 2).merge().setHorizontalAlignment('center').setVerticalAlignment('middle');
  teamSh.getRange('C2').setRichTextValue(rtb.build());
  teamSh.setRowHeight(2, 28);
  // Logo: in-cell picture in A1:B1 (merged); A2:B2 merged as a plain block below it.
  teamSh.getImages().forEach(function (im) { im.remove(); }); // old floating-logo attempts
  teamSh.getRange(1, 1, 1, 2).merge().setHorizontalAlignment('center').setVerticalAlignment('middle');
  try {
    teamSh.getRange('A1').setValue(SpreadsheetApp.newCellImage().setSourceUrl(ALLO.LOGO).setAltTextTitle('Allo Innoware').build());
  } catch (err) { teamSh.getRange('A1').setValue('ALLO'); }
  teamSh.getRange('A1').setNote(PER_TEAM_NOTE);
  teamSh.getRange(2, 1, 1, 2).merge();

  // Row 3: Allo-green heading band, dark bold centred text.
  teamSh.getRange(PER_ROWS.RO_HEADER, 1, 1, W).setValues([PER_TEAM_HEADERS]).clearDataValidations().clearNote()
    .setBackground(ALLO.GREEN).setFontColor(ALLO.DARK).setFontSize(11).setFontFamily(ALLO.FONT)
    .setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
  teamSh.setRowHeight(PER_ROWS.RO_HEADER, 32);
  if (teamSh.getMaxRows() >= first) teamSh.showRows(first, teamSh.getMaxRows() - first + 1); // rows hidden by the old filter

  // Borders LAST: light grid on the table, then ONE black frame round everything visible.
  teamSh.getRange(PER_ROWS.RO_HEADER, 1, n + 1, W)
    .setBorder(true, true, true, true, true, true, ALLO.BORDER, SpreadsheetApp.BorderStyle.SOLID);
  teamSh.getRange(PER_ROWS.RO_HEADER, 1, 1, W)
    .setBorder(true, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID); // heading band edges
  teamSh.getRange(1, 1, need, W).setBorder(true, true, true, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // Fully locked, read-only (nothing open).
  var tps = teamSh.getProtections(SpreadsheetApp.ProtectionType.SHEET), tp = tps[0];
  if (!tp || tp.isWarningOnly() || tp.getUnprotectedRanges().length) set_protect(teamSh, [], syn_ownerEmail());
  // One-time clean-ups of earlier filter styles.
  if (syn_props().getProperty(PER_PROPS.TEAM_FV_PREFIX + e.id)) {
    try { per_dropFilterViews(ss, teamSh); } catch (err) { log_add('ERROR', '', '', 'Team Tasks filter views: ' + syn_errText(err)); }
    syn_props().deleteProperty(PER_PROPS.TEAM_FV_PREFIX + e.id);
  }
  syn_props().deleteProperty('PER_TEAM_PICKS_' + e.id);
}

// Team History (manager file): every cycle, all time, newest first. Starts at column A.
var PER_TH_HEADERS = ['#', 'Employee', 'Task', 'Cycle', 'Due', 'Status', 'Done at', 'Late by',
  'Proof type', 'Proof', 'Manager action', 'Escalated'];
var TH = { NUM: 1, EMP: 2, TASK: 3, STATUS: 6, PROOF: 10, ACTION: 11, ESC: 12 };
// History-only status colours (the rest come from PER_TEAM_STATUS).
var PER_TH_STATUS = { 'Missed': ['#FBEAEA', '#DA3F3F'], 'Excused': ['#EEF1F6', '#5F6B7A'] };

/** Shared Allo top: logo A1:B1 (in-cell), title C1:L1, summary line C2 (rich text), A2:B2 merged. */
function per_brandTop(sh, W, title, bits) {
  sh.getRange(1, 1, 2, W).breakApart();
  sh.getRange(1, 1, 2, W).clearContent().clearNote().setBackground('#FFFFFF').setBorder(false, false, false, false, false, false);
  sh.getImages().forEach(function (im) { im.remove(); });
  sh.getRange(1, 1, 1, 2).merge().setHorizontalAlignment('center').setVerticalAlignment('middle');
  try {
    sh.getRange('A1').setValue(SpreadsheetApp.newCellImage().setSourceUrl(ALLO.LOGO).setAltTextTitle('Allo Innoware').build());
  } catch (err) { sh.getRange('A1').setValue('ALLO'); }
  sh.getRange(2, 1, 1, 2).merge();
  sh.getRange(1, 3, 1, W - 2).merge().setValue(title).setFontFamily(ALLO.FONT).setFontSize(18)
    .setFontWeight('bold').setFontColor(ALLO.INK).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(1, 46);
  var full = bits.map(function (b) { return b[0]; }).join('');
  var rtb = SpreadsheetApp.newRichTextValue().setText(full), at = 0;
  bits.forEach(function (b) {
    if (b[0]) rtb.setTextStyle(at, at + b[0].length, SpreadsheetApp.newTextStyle().setBold(b[1])
      .setForegroundColor(ALLO.INK).setFontSize(11).setFontFamily(ALLO.FONT).build());
    at += b[0].length;
  });
  sh.getRange(2, 3, 1, W - 2).merge().setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange('C2').setRichTextValue(rtb.build());
  sh.setRowHeight(2, 28);
}

/** Summary bits: [[text, bold]] from "N label" pairs, joined with " · ", plus "| Updated …". */
function per_brandBits(lead, parts, now) {
  var bits = [[String(lead[0]), true], [' ' + lead[1], false], ['     |     ', false]];
  parts.forEach(function (p, i) {
    if (i) bits.push(['   ·   ', false]);
    bits.push([String(p[0]), true]);
    bits.push([' ' + p[1], false]);
  });
  bits.push(['     |     Updated ' + fmtDateTime(now), false]);
  return bits;
}

/** Shared Allo heading band (row 3) + light grid + black frame round rows 1..need, columns A..W. */
function per_brandHeadAndFrame(sh, headers, n, need, hr) {
  var W = headers.length;
  hr = hr || PER_ROWS.RO_HEADER;
  sh.getRange(hr, 1, 1, W).setValues([headers]).clearDataValidations().clearNote()
    .setBackground(ALLO.GREEN).setFontColor(ALLO.DARK).setFontSize(11).setFontFamily(ALLO.FONT)
    .setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(hr, 32);
  sh.getRange(hr, 1, n + 1, W)
    .setBorder(true, true, true, true, true, true, ALLO.BORDER, SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(hr, 1, 1, W)
    .setBorder(true, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(1, 1, need, W).setBorder(true, true, true, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
}

/** Prepares a manager tab for the Allo layout once (old layouts had other columns / colours). */
function per_brandShape(sh, headers, hr) {
  var W = headers.length;
  hr = hr || PER_ROWS.RO_HEADER;
  if (String(sh.getRange(hr, 1).getValue()) === '#' &&
      String(sh.getRange(hr, W).getValue()) === headers[W - 1]) return;
  if (sh.getFilter()) sh.getFilter().remove();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.setConditionalFormatRules([]);
  set_shape(sh, Math.max(60, sh.getMaxRows()), W);
  sh.showColumns(1, sh.getMaxColumns());
  sh.getRange(1, 1, sh.getMaxRows(), W).clearContent().clearNote().setBackground(null).setFontWeight('normal')
    .setBorder(false, false, false, false, false, false);
  sh.getRange(hr + 1, 1, sh.getMaxRows() - hr, W).setNumberFormat('@')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sh.setFrozenRows(hr);
}

function per_renderTeamHistory(ss, ps, now) {
  var sh = ss.getSheetByName(PER_TABS.TEAM_HIST), W = PER_TH_HEADERS.length, first = PER_ROWS.RO_DATA;
  per_brandShape(sh, PER_TH_HEADERS);
  var hps = ps.histPs || ps;
  var rows = eng_historyRows(hps, now, {});
  var cnt = { ontime: 0, late: 0, missed: 0, esc: 0, excused: 0 };
  var data = [], meta = [];
  rows.forEach(function (r, i) {
    var c = eng_findCycle(hps, r.cycleId) || {};
    var st = r.status === 'Upcoming' ? ENGINE_TEAM_FUTURE : r.status;
    if (st === 'Done ✓') cnt.ontime++;
    if (st === 'Done late') cnt.late++;
    if (st === 'Missed') cnt.missed++;
    if (st === 'Excused') cnt.excused++;
    if (eng_isDate(c.escalatedAt)) cnt.esc++;
    var late = per_lateText(r, st, now);
    var proof = String(r.proof || '').replace(/\s+/g, ' ');
    var flagged = !!c.flag;
    var proofCell = (flagged ? '⚠ ' : '') + eng_clip(proof, 80);
    var proofNote = flagged ? 'Flag: ' + c.flag + (proof ? '\n\nProof: ' + proof : '') : (proof.length > 80 ? proof : '');
    var actInfo = c.managerAction ? [c.actionNote ? 'Reason: ' + c.actionNote : 'No reason given',
      'Recorded ' + (eng_isDate(c.actionAt) ? eng_fmtDateTime(c.actionAt) : '?') + (c.actionVia ? ' via ' + c.actionVia : '')].join('\n') : '';
    var escInfo = eng_isDate(c.escalatedAt) ? 'Sent to leadership ' + eng_fmtDateTime(c.escalatedAt) +
      (c.escalationReason ? '\nReason: ' + c.escalationReason : '') : '';
    data.push([String(i + 1), r.employee, r.task, fmtDate(r.scheduled), fmtDateTime(r.dueAt), st,
      r.completedAt ? fmtDateTime(r.completedAt) : '', late, c.proofType || '', proofCell,
      c.managerAction ? c.managerAction + ' ⓘ' : (eng_isDate(c.managerAlertedAt) ? 'None yet' : ''),
      eng_isDate(c.escalatedAt) ? fmtDateTime(c.escalatedAt) + ' ⓘ' : '']);
    meta.push({ st: st, proofNote: proofNote, actInfo: actInfo, escInfo: escInfo });
  });
  per_writeBlock(sh, first, W, data, ['', 'No cycles yet.']);
  var n = Math.max(1, data.length), need = first + n - 1, maxR = sh.getMaxRows(), want = need + 40;
  if (maxR > want) sh.deleteRows(want + 1, maxR - want);
  else if (maxR < want) sh.insertRowsAfter(maxR, want - maxR);
  sh.getRange(need + 1, 1, want - need, W).setBackground(null).clearNote().setFontSize(11).setFontWeight('normal')
    .setBorder(false, false, false, false, false, false);

  var bgs = [], fgs = [], pn = [], an = [], en = [];
  for (var i = 0; i < n; i++) {
    var m = meta[i] || { st: '' };
    var col = PER_TH_STATUS[m.st] || PER_TEAM_STATUS[m.st] ||
      (m.st && m.st === ENGINE_TEAM_FUTURE ? PER_TEAM_FUTURE_COLOR : [null, ALLO.INK]);
    var rb = [], rf = [];
    for (var cI = 1; cI <= W; cI++) {
      rb.push(cI === TH.STATUS && col[0] ? col[0] : '#FFFFFF');
      rf.push(cI === TH.STATUS ? col[1] : (cI === TH.NUM ? ALLO.MUTED : ALLO.INK));
    }
    bgs.push(rb); fgs.push(rf);
    pn.push([m.proofNote || '']); an.push([m.actInfo || '']); en.push([m.escInfo || '']);
  }
  sh.getRange(first, 1, n, W).setBackgrounds(bgs).setFontColors(fgs).setFontFamily(ALLO.FONT).setFontSize(11)
    .setVerticalAlignment('middle').setFontWeight('normal').setHorizontalAlignment('center');
  [TH.EMP, TH.TASK, TH.PROOF].forEach(function (cc) { sh.getRange(first, cc, n, 1).setHorizontalAlignment('left'); });
  sh.getRange(first, TH.EMP, n, 1).setFontWeight('bold');
  sh.getRange(first, TH.STATUS, n, 1).setFontWeight('bold');
  sh.getRange(first, TH.PROOF, n, 1).setWrap(true).setNotes(pn);
  sh.getRange(first, TH.ACTION, n, 1).setNotes(an);
  sh.getRange(first, TH.ESC, n, 1).setNotes(en);
  set_widths(sh, [40, 110, 200, 95, 145, 135, 145, 100, 115, 230, 140, 160]);
  sh.setRowHeights(first, n, 24);
  if (data.length) sh.autoResizeRows(first, data.length);

  var parts = [[cnt.ontime, 'on time'], [cnt.late, 'done late'], [cnt.missed, 'missed'], [cnt.esc, 'escalated']];
  if (cnt.excused) parts.push([cnt.excused, 'excused']);
  per_brandTop(sh, W, 'Task Completion Log', per_brandBits([data.length, data.length === 1 ? 'cycle' : 'cycles'], parts, now));
  sh.getRange('A1').setNote('Every cycle of every employee, all time, newest first. Read-only.');
  per_brandHeadAndFrame(sh, PER_TH_HEADERS, n, need);
  var tps = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET), tp = tps[0];
  if (!tp || tp.isWarningOnly() || tp.getUnprotectedRanges().length) set_protect(sh, [], syn_ownerEmail());
}

// Team Stats (manager file): most useful numbers first, then all-time counts. Starts at column A.
var PER_TS_HEADERS = ['#', 'Employee', 'On-time %', 'Current streak', 'Overdue now', 'Pending now',
  'Done on time', 'Done late', 'Missed', 'Excused', 'Total cycles'];
var TS = { NUM: 1, EMP: 2, PCT: 3, OVER: 5 };

/** On-time % tint in the Allo palette: green from 90 %, amber 70–89 %, red below 70 %, grey if none. */
function per_pctTint(p) {
  if (p === null || p === undefined) return ['#F4F4F4', '#777777'];
  if (p >= 0.9) return ['#D1ECCF', '#3A8735'];
  if (p >= 0.7) return ['#FAECD7', '#D2861A'];
  return ['#FBEAEA', '#DA3F3F'];
}

function per_renderTeamStats(ss, ps, team, now) {
  var sh = ss.getSheetByName(PER_TABS.STATS), W = PER_TS_HEADERS.length, first = PER_ROWS.RO_DATA;
  per_brandShape(sh, PER_TS_HEADERS);
  sh.getRange(PER_ROWS.RO_HEADER, 1, 1, sh.getMaxColumns()).breakApart(); // undo the old merged "On-time %" heading
  var people = team.filter(function (p) { return p.role === 'Employee' && p.active; });
  var all = [], tot = { overdue: 0, pending: 0 };
  var data = people.map(function (p, i) {
    var mine = ps.cycles.filter(function (c) { return c.employee === p.name; });
    all = all.concat(mine);
    var st = eng_personStats(mine, now);
    tot.overdue += st.overdue;
    tot.pending += st.pending;
    return { row: [String(i + 1), p.name, st.onTimePct === null ? '—' : per_pct(st.onTimePct),
      st.streak + ' in a row', String(st.overdue), String(st.pending), String(st.onTime), String(st.late),
      String(st.missed), String(st.excused), String(st.cycles)], st: st };
  });
  per_writeBlock(sh, first, W, data.map(function (d) { return d.row; }), ['', 'No active employees.']);
  var n = Math.max(1, data.length), need = first + n - 1, maxR = sh.getMaxRows(), want = need + 40;
  if (maxR > want) sh.deleteRows(want + 1, maxR - want);
  else if (maxR < want) sh.insertRowsAfter(maxR, want - maxR);
  sh.getRange(need + 1, 1, want - need, W).setBackground(null).clearNote().setFontSize(11).setFontWeight('normal')
    .setBorder(false, false, false, false, false, false);

  var bgs = [], fgs = [], notes = [];
  for (var i = 0; i < n; i++) {
    var d = data[i], tint = d ? per_pctTint(d.st.onTimePct) : [null, ALLO.INK], rb = [], rf = [];
    for (var c = 1; c <= W; c++) {
      rb.push(c === TS.PCT && d ? tint[0] : '#FFFFFF');
      rf.push(c === TS.PCT && d ? tint[1] : c === TS.NUM ? ALLO.MUTED :
        (c === TS.OVER && d && d.st.overdue > 0 ? '#DA3F3F' : ALLO.INK));
    }
    bgs.push(rb); fgs.push(rf);
    var counted = d ? d.st.onTime + d.st.late + d.st.missed + d.st.overdue : 0;
    notes.push([d ? (d.st.onTimePct === null ? 'Nothing due yet.' : d.st.onTime + ' of ' + counted +
      ' due cycles done on time (excused cycles left out; finishing early counts as on time).') : '']);
  }
  sh.getRange(first, 1, n, W).setBackgrounds(bgs).setFontColors(fgs).setFontFamily(ALLO.FONT).setFontSize(11)
    .setVerticalAlignment('middle').setFontWeight('normal').setHorizontalAlignment('center');
  sh.getRange(first, TS.EMP, n, 1).setHorizontalAlignment('left').setFontWeight('bold');
  sh.getRange(first, TS.PCT, n, 1).setFontWeight('bold').setNotes(notes);
  var ow = [];
  for (var j = 0; j < n; j++) ow.push([data[j] && data[j].st.overdue > 0 ? 'bold' : 'normal']);
  sh.getRange(first, TS.OVER, n, 1).setFontWeights(ow);
  set_widths(sh, [40, 130, 120, 130, 120, 120, 125, 110, 95, 95, 120]);
  sh.setRowHeights(first, n, 26);

  var teamSt = eng_personStats(all, now);
  var parts = [[teamSt.onTimePct === null ? '—' : per_pct(teamSt.onTimePct), 'team on-time'],
    [tot.overdue, 'overdue now'], [tot.pending, 'pending']];
  per_brandTop(sh, W, 'Team Performance Stats', per_brandBits([people.length, people.length === 1 ? 'employee' : 'employees'], parts, now));
  sh.getRange('A1').setNote('All time, per employee. On-time % leaves out excused cycles and cycles not due yet ' +
    '(finishing early counts as on time). Streak = latest cycles done on time in a row.');
  per_brandHeadAndFrame(sh, PER_TS_HEADERS, n, need);
  // Table only (a chart was tried and removed 1 Dec): drop any chart and the extra columns it used.
  per_dropCharts(ss, sh);
  if (sh.getMaxColumns() > W) sh.deleteColumns(W + 1, sh.getMaxColumns() - W);
  var tps = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET), tp = tps[0];
  if (!tp || tp.isWarningOnly() || tp.getUnprotectedRanges().length) set_protect(sh, [], syn_ownerEmail());
}

/**
 * Removes every chart on a tab. getCharts() fails on a chart whose data columns were deleted,
 * so fall back to the Sheets API (deleteEmbeddedObject), which still sees it.
 */
function per_dropCharts(ss, sh) {
  try {
    sh.getCharts().forEach(function (ch) { sh.removeChart(ch); });
    return;
  } catch (err) { /* broken chart: use the API below */ }
  var gid = sh.getSheetId(), id = ss.getId(), reqs = [];
  var meta = Sheets.Spreadsheets.get(id, { fields: 'sheets(properties(sheetId),charts(chartId))' });
  (meta.sheets || []).forEach(function (s) {
    if (s.properties.sheetId !== gid) return;
    (s.charts || []).forEach(function (c) { reqs.push({ deleteEmbeddedObject: { objectId: c.chartId } }); });
  });
  if (reqs.length) Sheets.Spreadsheets.batchUpdate({ requests: reqs }, id);
}

/** Manager View top in the Allo look: logo B1, title "Manager View" C1:M1, short note row 2 (hover = full). */
function per_mgrTop(sh, now) {
  // Title box: logo A1:B1, "Manager View" over C1:L1, "Updated …" under it (A2:N2).
  var W = 13;
  // Logo over A1:B1 (margin column A + B), with a taller row 1, so it shows bigger.
  sh.getRange(1, 1, 1, 2).merge();
  try {
    sh.getRange('A1').setValue(SpreadsheetApp.newCellImage().setSourceUrl(ALLO.LOGO).setAltTextTitle('Allo Innoware').build());
  } catch (err) { sh.getRange('A1').setValue('ALLO').setFontSize(14).setFontColor(ALLO.GREEN); }
  sh.getRange('A1').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange(1, 3, 1, W - 3).merge().setValue('Manager Action Center').setFontFamily(ALLO.FONT).setFontSize(18)
    .setFontWeight('bold').setFontColor(ALLO.INK).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(1, 64);
  // "Updated …" across the whole width A..N.
  sh.getRange(2, 1, 1, W + 1).merge().setValue('Updated ' + fmtDateTime(now)).setFontFamily(ALLO.FONT).setFontSize(10)
    .setFontColor(ALLO.MUTED).setFontWeight('normal').setFontStyle('normal').setHorizontalAlignment('center')
    .setVerticalAlignment('middle').setBackground('#F7F8FA').clearNote();
  // How-to note on the logo (like Team Overview).
  sh.getRange('A1').setNote('Pending Manager Actions = tasks that are late and not resolved yet (done or excused items drop ' +
    'off at the next check, and so do Missed items you already actioned; others 14 days after the alert). For each item pick an ' +
    'Action ▾ by 12:00 the next working day (or press "Record action" in the email): Chased = spoken to them · ' +
    'Excused = not needed this time (reason in Note; closes the cycle) · Blocker = needs leadership. Leadership hears ' +
    'automatically if a task is still not done by then (once); the employee is told about every action.');
  sh.setRowHeight(2, 26);
}

/** Summary box heading (same style as the other section headings), row r, columns c..c+5. */
function per_mgrSummaryHead(sh, r, c) {
  sh.getRange(r, c, 1, 6).merge().setValue('Summary').setFontFamily(ALLO.FONT).setFontSize(14).setFontWeight('bold')
    .setFontColor(ALLO.INK).setFontStyle('normal').setBackground('#FFFFFF').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(r, 38);
}

// ---------------------------------------------------------------- employee file (Allo look)

/**
 * My Tasks in the Allo look. Positions are unchanged (A Cycle ID, header row 6, rows from 7,
 * G Proof = the only typeable cells, H Result), so proof entry keeps working.
 * Row 1 logo A1:B1 + title; row 2 "Updated"; rows 3-4 the 5 stat tiles (C..G, boxed);
 * row 5 a short hint; row 6 green header; table boxed; "Coming next" boxed; thick frame A..I.
 */
function per_brandMyTasks(sh, p, info, nRows, tailLen, st, now) {
  var W = 8, R = PER_ROWS, first = R.MY_DATA, BS = SpreadsheetApp.BorderStyle, maxR = sh.getMaxRows();
  if (sh.getMaxColumns() < W + 1) sh.insertColumnsAfter(sh.getMaxColumns(), W + 1 - sh.getMaxColumns());
  sh.setFrozenRows(0);
  sh.getRange(1, 1, R.MY_HEADER - 1, W + 1).breakApart().clearContent().clearNote().setBackground('#FFFFFF')
    .setBorder(false, false, false, false, false, false).setFontFamily(ALLO.FONT);
  sh.getRange(1, 1, maxR, W + 1).setBorder(false, false, false, false, false, false);
  // Margins: A (Cycle IDs, invisible) and I.
  sh.showColumns(1);
  set_widths(sh, [24, 230, 110, 150, 140, 230, 260, 230, 24]); // B = H so the boxes sit centred
  sh.getRange(R.MY_HEADER, 1, maxR - R.MY_HEADER + 1, 1).setFontColor('#FFFFFF').setFontSize(1).setBackground('#FFFFFF');
  sh.getRange(1, W + 1, maxR, 1).clearContent().setBackground('#FFFFFF');
  // Row 1: logo + title. Row 2: Updated.
  sh.getRange(1, 1, 1, 2).merge();
  try {
    sh.getRange('A1').setValue(SpreadsheetApp.newCellImage().setSourceUrl(ALLO.LOGO).setAltTextTitle('Allo Innoware').build());
  } catch (err) { sh.getRange('A1').setValue('ALLO'); }
  sh.getRange('A1').setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setNote('Your own tasks only. Put your proof in the Proof column (Ticket ID for portal tasks, or the exact WhatsApp ' +
      'message for the daily update). The row turns green and the next due date appears.');
  sh.getRange(1, 3, 1, W - 2).merge().setValue('My Tasks').setFontSize(18).setFontWeight('bold')
    .setFontColor(ALLO.INK).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(1, 64);
  sh.getRange(2, 1, 1, W + 1).merge().setValue('Updated ' + fmtDateTime(now)).setFontSize(10).setFontColor(ALLO.MUTED)
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setBackground('#F7F8FA')
    .setBorder(null, null, true, null, null, null, '#BDBDBD', BS.SOLID_THICK);
  sh.setRowHeight(2, 26);
  // Each table is a box like the manager's Action Center: bold title band, green header, grey grid, black edge.
  function box(top, col, nCols, last, title, note) {
    sh.getRange(top, col, 1, nCols).merge().setValue(title).setFontSize(13).setFontWeight('bold').setFontColor(ALLO.INK)
      .setFontFamily(ALLO.FONT).setHorizontalAlignment('center').setVerticalAlignment('middle').setBackground('#FFFFFF');
    if (note) sh.getRange(top, col).setNote(note);
    sh.setRowHeight(top, 32);
    sh.getRange(top, col, 2, nCols).setFontStyle('normal');
    sh.getRange(top + 1, col, 1, nCols).setBackground(ALLO.GREEN).setFontColor(ALLO.DARK).setFontWeight('bold').setFontSize(11)
      .setFontFamily(ALLO.FONT).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    sh.setRowHeight(top + 1, 30);
    sh.getRange(top, col, last - top + 1, nCols).setBorder(true, true, true, true, true, true, ALLO.BORDER, BS.SOLID)
      .setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_MEDIUM);
    sh.getRange(top, col, 1, nCols).setBorder(null, null, true, null, null, null, '#000000', BS.SOLID);
    sh.getRange(top + 1, col, 1, nCols).setBorder(null, null, true, null, null, null, '#000000', BS.SOLID);
  }
  sh.setRowHeight(3, 16);
  sh.setRowHeight(R.NOTE - 1, 16);
  // Box 1 "At a Glance": 5 tiles C..G (centred: B and H are the same width).
  var pct = st.onTimePct;
  var vals = [String(st.pending), String(st.overdue), per_pct(pct), st.streak + ' in a row', String(st.done)];
  var cols = [ALLO.INK, st.overdue ? '#DA3F3F' : ALLO.INK,
    pct === null || pct === undefined ? ALLO.MUTED : pct >= 0.9 ? '#3A8735' : pct >= 0.7 ? '#D2861A' : '#DA3F3F', ALLO.INK, ALLO.INK];
  sh.getRange(R.TILE_LABELS, 3, 1, 5).setValues([PER_HEADERS.TILES]);
  sh.getRange(R.TILE_VALUES, 3, 1, 5).setNumberFormat('@').setValues([vals]).setFontColors([cols]).setFontSize(20)
    .setFontFamily(ALLO.FONT).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setBackground('#FFFFFF');
  box(R.TILE_TITLE, 3, 5, R.TILE_VALUES, 'At a Glance', '');
  sh.setRowHeight(R.TILE_VALUES, 44);
  // Box 2 "My Pending Tasks": title row 8, header row 9, rows from 10 (B..H).
  sh.getRange(R.MY_HEADER, 1, 1, W + 1).breakApart(); // an old merge here would hide the column names
  sh.getRange(R.MY_HEADER, 2, 1, W - 1).setValues([PER_HEADERS.MY.slice(1)]);
  var n = Math.max(1, nRows), lastT = first + n - 1;
  sh.getRange(first, 2, Math.max(1, info.total), W - 1).setFontFamily(ALLO.FONT).setFontSize(10).setFontWeight('normal')
    .setFontColor(ALLO.INK).setBackground('#FFFFFF').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sh.getRange(first, 2, n, 1).setFontWeight('bold');
  sh.setRowHeights(first, Math.max(1, info.total), 28);
  if (info.total > 0) sh.autoResizeRows(first, info.total);
  box(R.NOTE, 2, W - 1, lastT, 'Pending Tasks', 'Type your proof in the Proof column: the Ticket ID for portal tasks, or the exact ' +
    'WhatsApp message for the daily update. The row turns green and the next due date appears.');
  // Box 3 "Coming Next": tailStart = blank, +1 title, +2 header, then rows; full width B..H, one column each (Shows from, Repeats, Opens in).
  var end = lastT;
  if (tailLen) {
    var t0 = info.tailStart + 1, rowsUp = tailLen - 3;
    sh.getRange(t0 + 1, 2, rowsUp + 1, 7).setHorizontalAlignment('center');
    sh.getRange(t0 + 2, 2, rowsUp, 7).setFontFamily(ALLO.FONT).setFontSize(10).setVerticalAlignment('middle');
    box(t0, 2, W - 1, t0 + 1 + rowsUp, 'Coming Next', 'You can enter the proof once a row moves up into the table above.');
    end = t0 + rowsUp + 1;
  }
  // Status colours (Status cell only) and Result messages. Proof cells stay white.
  var last = maxR, rules = [];
  var STATUS = { 'Escalated': ['#DA3F3F', '#FFFFFF'], 'Overdue': ['#FBEAEA', '#DA3F3F'], 'Manager alerted': ['#FBEAEA', '#DA3F3F'],
    'Due today': ['#FAECD7', '#D2861A'], 'Done ✓': ['#D1ECCF', '#3A8735'], 'Done late': ['#EEF5DC', '#5E7F12'],
    'Missed': ['#FBEAEA', '#DA3F3F'], 'Excused': ['#EEF1F6', '#5F6B7A'], 'Upcoming': ['#F4F4F4', '#777777'] };
  Object.keys(STATUS).forEach(function (k) {
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(k).setBackground(STATUS[k][0])
      .setFontColor(STATUS[k][1]).setBold(true).setRanges([sh.getRange('E' + first + ':E' + last)]).build());
  });
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('✗').setFontColor('#DA3F3F').setBold(true)
    .setRanges([sh.getRange('H' + first + ':H' + last)]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('Done').setFontColor('#3A8735').setBold(true)
    .setRanges([sh.getRange('H' + first + ':H' + last)]).build());
  sh.setConditionalFormatRules(rules);
  // One thick frame round everything (A1 .. I end+1).
  sh.getRange(1, 1, end + 1, W + 1).setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_THICK);
}

/** My History (employee file) in the Allo look: every finished cycle, newest first, like the Completion Log. */
var PER_MH_HEADERS = ['#', 'Task', 'Cycle', 'Due', 'Status', 'Done at', 'Late by', 'Proof', 'Manager action', 'Escalated'];
function per_renderMyHistory(sh, ps, p, now) {
  var W = PER_MH_HEADERS.length, HR = PER_ROWS.RO_HEADER + 1, first = HR + 1; // row 3 = title band, 4 = header
  per_brandShape(sh, PER_MH_HEADERS, HR);
  var rows = eng_historyRows(ps, now, { employee: p.name, closedOnly: true });
  var cnt = { ontime: 0, late: 0, missed: 0 }, data = [], meta = [];
  rows.forEach(function (r, i) {
    var c = eng_findCycle(ps, r.cycleId) || {};
    if (r.status === 'Done ✓') cnt.ontime++;
    if (r.status === 'Done late') cnt.late++;
    if (r.status === 'Missed') cnt.missed++;
    var late = r.completedAt && eng_isDate(r.dueAt) ? (r.completedAt > r.dueAt ? eng_shortSpan(r.completedAt - r.dueAt) + ' late' : 'on time')
      : r.status === 'Missed' ? 'not done' : '—';
    var proof = String(r.proof || '').replace(/\s+/g, ' ');
    var actInfo = c.managerAction ? (c.actionNote ? 'Reason: ' + c.actionNote : 'No reason given') : '';
    var escInfo = eng_isDate(c.escalatedAt) ? 'Sent to leadership ' + eng_fmtDateTime(c.escalatedAt) +
      (c.escalationReason ? '\nReason: ' + c.escalationReason : '') : '';
    data.push([String(i + 1), r.task, fmtDate(r.scheduled), fmtDateTime(r.dueAt), r.status,
      r.completedAt ? fmtDateTime(r.completedAt) : '', late, eng_clip(proof, 80),
      c.managerAction ? c.managerAction + ' ⓘ' : '', eng_isDate(c.escalatedAt) ? fmtDateTime(c.escalatedAt) + ' ⓘ' : '']);
    meta.push({ st: r.status, pn: proof.length > 80 ? proof : '', an: actInfo, en: escInfo });
  });
  per_writeBlock(sh, first, W, data, ['', 'No finished cycles yet.']);
  var n = Math.max(1, data.length), need = first + n - 1, maxR = sh.getMaxRows(), want = need + 40;
  if (maxR > want) sh.deleteRows(want + 1, maxR - want);
  else if (maxR < want) sh.insertRowsAfter(maxR, want - maxR);
  sh.getRange(need + 1, 1, want - need, W).setBackground(null).clearNote().setFontSize(11).setFontWeight('normal')
    .setBorder(false, false, false, false, false, false);
  var bgs = [], fgs = [], pn = [], an = [], en = [];
  for (var i = 0; i < n; i++) {
    var m = meta[i] || { st: '' };
    var col = PER_TH_STATUS[m.st] || PER_TEAM_STATUS[m.st] || [null, ALLO.INK], rb = [], rf = [];
    for (var cI = 1; cI <= W; cI++) {
      rb.push(cI === 5 && col[0] ? col[0] : '#FFFFFF');
      rf.push(cI === 5 ? col[1] : (cI === 1 ? ALLO.MUTED : ALLO.INK));
    }
    bgs.push(rb); fgs.push(rf); pn.push([m.pn || '']); an.push([m.an || '']); en.push([m.en || '']);
  }
  sh.getRange(first, 1, n, W).setBackgrounds(bgs).setFontColors(fgs).setFontFamily(ALLO.FONT).setFontSize(11)
    .setVerticalAlignment('middle').setFontWeight('normal').setHorizontalAlignment('center');
  sh.getRange(first, 2, n, 1).setFontWeight('bold').setHorizontalAlignment('left');
  sh.getRange(first, 5, n, 1).setFontWeight('bold');
  sh.getRange(first, 8, n, 1).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP).setNotes(pn);
  sh.getRange(first, 9, n, 1).setNotes(an);
  sh.getRange(first, 10, n, 1).setNotes(en);
  set_widths(sh, [40, 140, 100, 140, 110, 140, 100, 170, 140, 150]);
  sh.setRowHeights(first, n, 26);
  sh.getRange(first, 2, n, 1).setWrap(true); // long task names wrap instead of being cut off
  data.forEach(function (d, k) { if (String(d[1]).length > 16) sh.setRowHeight(first + k, 40); });
  var parts = [[cnt.ontime, 'on time'], [cnt.late, 'done late'], [cnt.missed, 'missed']];
  per_brandTop(sh, W, 'My History', per_brandBits([data.length, data.length === 1 ? 'finished cycle' : 'finished cycles'], parts, now));
  sh.setRowHeight(1, 44); // same top-row height as Team Performance, so the logo is the same size
  sh.getRange('A1').setNote('Every finished cycle of yours, all time, newest first. Read-only.');
  per_brandHeadAndFrame(sh, PER_MH_HEADERS, n, need, HR);
  // Title band (like the boxes on My Tasks).
  var BS = SpreadsheetApp.BorderStyle;
  sh.getRange(HR - 1, 1, 1, W).breakApart().merge().setValue('Task Completion History').setFontFamily(ALLO.FONT).setFontSize(13)
    .setFontWeight('bold').setFontStyle('normal').setFontColor(ALLO.INK).setBackground('#FFFFFF')
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, null, true, null, null, null, '#000000', BS.SOLID);
  sh.setRowHeight(HR - 1, 32);
  sh.getRange(1, 1, need, W).setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_MEDIUM);
  if (sh.getMaxColumns() > W) sh.deleteColumns(W + 1, sh.getMaxColumns() - W); // no grey columns after the table (like Team Performance)
  var tps = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET), tp = tps[0];
  if (!tp || tp.isWarningOnly() || tp.getUnprotectedRanges().length) set_protect(sh, [], syn_ownerEmail());
}

/** Removes every filter view on a tab (old Team Tasks "Show only" views). */
function per_dropFilterViews(ss, sh) {
  var gid = sh.getSheetId(), id = ss.getId(), reqs = [];
  var meta = Sheets.Spreadsheets.get(id, { fields: 'sheets(properties(sheetId),filterViews(filterViewId))' });
  (meta.sheets || []).forEach(function (s) {
    if (s.properties.sheetId !== gid) return;
    (s.filterViews || []).forEach(function (fv) { reqs.push({ deleteFilterView: { filterId: fv.filterViewId } }); });
  });
  if (reqs.length) Sheets.Spreadsheets.batchUpdate({ requests: reqs }, id);
}

/** [[text, colour], …] for the Team Tasks counts line (only the non-zero ones). */
function per_teamSummaryParts(trows) {
  var order = [['Escalated', '#DA3F3F'], ['Manager alerted', '#DA3F3F'], ['Overdue', '#DA3F3F'],
    ['Due today', '#D2861A'], ['Done', '#3A8735'], [ENGINE_TEAM_FUTURE, ALLO.MUTED]], n = {};
  trows.forEach(function (r) {
    var k = r.status === 'Done ✓' || r.status === 'Done late' ? 'Done' : r.status;
    n[k] = (n[k] || 0) + 1;
  });
  var out = order.filter(function (o) { return n[o[0]]; }).map(function (o) { return [n[o[0]] + ' ' + o[0].toLowerCase(), o[1]]; });
  return out.length ? out : [['No active tasks', '#5F6368']];
}

/** "1 escalated · 1 manager alerted · 3 done · 2 pending" (only the non-zero ones). */
function per_teamSummary(trows) {
  var order = ['Escalated', 'Manager alerted', 'Overdue', 'Due today', 'Done', ENGINE_TEAM_FUTURE], n = {};
  trows.forEach(function (r) {
    var k = r.status === 'Done ✓' || r.status === 'Done late' ? 'Done' : r.status;
    n[k] = (n[k] || 0) + 1;
  });
  var parts = order.filter(function (k) { return n[k]; }).map(function (k) { return n[k] + ' ' + k.toLowerCase(); });
  return parts.length ? parts.join('  ·  ') : 'No active tasks';
}

/** Team Tasks: (re)build the tab shape; the renderer does all the styling. */
function per_buildTeamTasks(sh, owner) {
  var W = PER_TEAM_HEADERS.length;
  if (sh.getFilter()) sh.getFilter().remove();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  // Old layout had a hidden "Cycle ID" column A: remove it so the table starts at A.
  if (String(sh.getRange(PER_ROWS.RO_HEADER, 1).getValue()) === 'Cycle ID') {
    sh.showColumns(1);
    sh.deleteColumn(1);
  }
  // Layout without the "#" column: add it in front.
  if (String(sh.getRange(PER_ROWS.RO_HEADER, 1).getValue()) === 'Employee') sh.insertColumnBefore(1);
  set_shape(sh, Math.max(60, sh.getMaxRows()), W);
  sh.showColumns(1, sh.getMaxColumns());
  sh.setConditionalFormatRules([]);
  sh.getRange(PER_ROWS.RO_DATA, 1, sh.getMaxRows() - PER_ROWS.RO_DATA + 1, W).setNumberFormat('@')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  sh.setFrozenRows(PER_ROWS.RO_HEADER);
  sh.getRange(PER_ROWS.RO_HEADER, 1, 1, W).setValues([PER_TEAM_HEADERS]);
}

function per_gids(ss, names) {
  var out = {};
  names.forEach(function (name) { out[name] = ss.getSheetByName(name).getSheetId(); });
  return out;
}

// ---------------------------------------------------------------- edits

/** Edit in a registered personal Sheet (called by handleEdit after routing by file ID). */
function per_onEdit(e, entry) {
  var tab = e.range.getSheet().getName();
  PER_OPENED[entry.id] = e.source || e.range.getSheet().getParent();
  if (entry.role === 'Employee' && tab === PER_TABS.MY) {
    edt_proofEdit(e, { first: PER_ROWS.MY_DATA, P: 7, R: 8,
      owner: { name: entry.name, email: entry.email, fileId: entry.id } });
  } else if (entry.role === 'Manager' && tab === PER_TABS.MGR) {
    edt_managerEdit(e, { name: entry.name, email: entry.email, fileId: entry.id });
  }
}

/**
 * Backup for skipped or queued edits in personal Sheets (runCheck): proofs typed in an
 * employee's file with no result yet (or "Queued…"), and manager inputs marked "Queued…".
 * Returns {results: {fileId: {cycleId: msg}}, mgrMessages: {fileId: {cycleId: msg}}}.
 */
function per_sweep(state, ctx, now) {
  var out = { results: {}, mgrMessages: {} };
  var reg = per_registry();
  per_people(state.team).forEach(function (p) {
    var e = reg[per_key(p.email, p.role)];
    if (!e) return;
    try {
      var ss = per_open(e.id);
      if (p.role === 'Employee') {
        var sh = ss.getSheetByName(PER_TABS.MY);
        if (!sh) return;
        var first = PER_ROWS.MY_DATA, last = sh.getLastRow();
        if (last < first) return;
        var res = {};
        sh.getRange(first, 1, last - first + 1, 8).getValues().forEach(function (row) {
          var id = syn_str(row[0]), text = syn_str(core_unquote(row[6])), msg = syn_str(row[7]);
          if (!id || !text) return;
          var queued = msg.indexOf('Queued') === 0;
          if (msg && !queued) return;
          var c = eng_findCycle(state, id);
          if (!c || (c.employee !== p.name && c.employee !== e.name) || (!queued && c.state !== ENGINE_STATES.OPEN)) return;
          res[id] = eng_applyProof(state, id, text, now, p.email, syn_token).message;
        });
        if (Object.keys(res).length) out.results[e.id] = res;
      } else {
        var mv = ss.getSheetByName(PER_TABS.MGR);
        if (!mv) return;
        var src = syn_readMgrSheet(mv), rows = [];
        src.rows.forEach(function (r, i) {
          if (syn_str(r[0]) && syn_str(r[10]).indexOf('Queued') === 0) rows.push(src.first + i);
        });
        if (rows.length) out.mgrMessages[e.id] = syn_sweepActions(state, ctx, now, rows, null, src, 'Manager Sheet');
      }
    } catch (err) {
      log_add('ERROR', '', p.name, 'Reading ' + p.name + '\'s personal Sheet failed: ' + syn_errText(err));
    }
  });
  return out;
}

// ---------------------------------------------------------------- render

/**
 * Redraws the personal Sheets. opts.personal = {employees: [names]} limits it to those
 * employees + the manager; omitted = all. One broken file never stops the others.
 * (syn_renderAll uses per_renderUnits directly, so the time budget and digests apply.)
 */
function per_renderAll(state, now, opts) {
  per_renderUnits(state, now, opts).forEach(function (u) {
    try { u.run(); } catch (err) { u.fail(err); }
  });
}

/**
 * One view per personal file, for syn_runViews: {key: file ID, sig, run, stamp, fail}.
 * sig = everything the file shows (statuses and "late by" texts already depend on the time).
 */
function per_renderUnits(state, now, opts) {
  opts = opts || {};
  var reg = per_registry();
  if (!Object.keys(reg).length) return [];
  var scope = opts.personal && opts.personal.employees ? opts.personal.employees : null;
  var ps = eng_personalState(state, state.settings && state.settings.mainOnlyTasks);
  // Team History keeps finished cycles of switched-off tasks (all-time record).
  ps.histPs = eng_personalState(state, state.settings && state.settings.mainOnlyTasks); // inactive (test) tasks left out, like Team Performance
  var vm = eng_viewModels(ps, now, { keepIds: opts.actionChanged });
  var units = [];
  per_people(state.team).forEach(function (p) {
    var e = reg[per_key(p.email, p.role)];
    if (!e) return;
    if (p.role === 'Employee' && scope && scope.indexOf(p.name) === -1) return;
    var mgr = p.role === 'Manager';
    var messages = (mgr ? (opts.perMgrMessages || {})[e.id] : (opts.perResults || {})[e.id]) || {};
    units.push({
      key: e.id,
      sig: function () {
        return [p, e.gids || {}, messages, state.settings || {}, mgr ? state.team || [] : null,
          mgr ? per_mgrSig(ps, vm, now, opts.actionChanged) : per_empSig(ps, vm, p, now)];
      },
      run: function () {
        var ss = per_open(e.id);
        var gids = JSON.stringify(e.gids || {});
        // The manager file always redraws all 4 tabs, so they never disagree.
        if (mgr) per_renderManager(ss, e, ps, vm, now, messages, opts.actionChanged);
        else per_renderEmployee(ss, e, p, ps, vm, now, messages);
        if (JSON.stringify(e.gids || {}) !== gids) per_saveRegistry(reg); // a tab was repaired
      },
      stamp: function () {
        per_open(e.id).getSheets().forEach(function (sh) { syn_stampUpdated(sh, now); });
      },
      fail: function (err) {
        log_add('ERROR', '', p.name, 'Refreshing ' + p.name + '\'s personal Sheet failed: ' + syn_errText(err));
      }
    });
  });
  return units;
}

/** Employee file content: My Tasks rows + tiles + Coming next, and the person's cycles (My History). */
function per_empSig(ps, vm, p, now) {
  var mine = ps.cycles.filter(function (c) { return c.employee === p.name; });
  return [vm.myTasks.rows.filter(function (r) { return r.employee === p.name; }), eng_upcomingRows(ps, now, p.name),
    eng_personStats(mine, now), mine];
}

/** Manager file content: Action Center, Team Overview, Completion Log ("late by" as drawn), Team Performance. */
function per_mgrSig(ps, vm, now, actionChanged) {
  var hps = ps.histPs || ps;
  var hist = eng_historyRows(hps, now, {}).map(function (r) {
    var st = r.status === 'Upcoming' ? ENGINE_TEAM_FUTURE : r.status;
    return [r.cycleId, st, per_lateText(r, st, now)];
  });
  var stats = (ps.team || []).filter(function (p) { return p.role === 'Employee' && p.active; }).map(function (p) {
    return [p.name, eng_personStats(ps.cycles.filter(function (c) { return c.employee === p.name; }), now)];
  });
  return [syn_mgrSig(vm, now), actionChanged || [], eng_teamTaskRows(ps, now), hist, hps.cycles, stats];
}

/** Completion Log "Late by": on time / X late / not done / in X. */
function per_lateText(r, st, now) {
  if (!eng_isDate(r.dueAt)) return '';
  if (r.completedAt) return r.completedAt > r.dueAt ? eng_shortSpan(r.completedAt - r.dueAt) + ' late' : 'on time';
  if (st === 'Missed') return 'not done';
  if (st === 'Excused') return '—';
  return now > r.dueAt ? eng_shortSpan(now - r.dueAt) + ' late' : 'in ' + eng_shortSpan(r.dueAt - now);
}

function per_pct(p) {
  return syn_pctText(p);
}

function per_renderEmployee(ss, e, p, ps, vm, now, results) {
  var sh = ss.getSheetByName(PER_TABS.MY), hist = ss.getSheetByName(PER_TABS.HIST);
  if (!sh || !hist) {
    e.gids = per_buildEmployeeFile(ss, p, syn_ownerEmail());
    syn_props().deleteProperty(PER_PROPS.OPEN_PREFIX + e.id);
    sh = ss.getSheetByName(PER_TABS.MY);
    hist = ss.getSheetByName(PER_TABS.HIST);
  }
  var W = 8, first = PER_ROWS.MY_DATA;
  var rows = vm.myTasks.rows.filter(function (r) { return r.employee === p.name; });

  // "Coming next": the next cycle of each task, read-only (no Cycle ID in A, so never an input).
  var up = eng_upcomingRows(ps, now, p.name);
  var tail = [];
  if (up.length) {
    tail.push([]);
    tail.push(['', 'Coming next — you can enter the proof once a row moves up into the table above']);
    tail.push(['', 'Task', 'Cycle', 'Due', 'Status', 'Moves to Pending Tasks on', 'How often it repeats', 'Time left until it moves up']);
    up.forEach(function (u) {
      tail.push(['', u.task, fmtDate(u.scheduled), fmtDateTime(u.dueAt), u.status, fmtDate(u.visibleFrom), u.repeats, u.opensIn]);
    });
  }
  sh.getRange(first, 1, sh.getMaxRows() - first + 1, sh.getMaxColumns()).breakApart(); // clears merges left by older layouts
  var info = syn_writeTaskTable(sh, first, rows, ps, results, {
    withEmployee: false,
    emptyText: 'Nothing is pending right now. New cycles appear here automatically when they are due.',
    tail: tail
  });

  // Only the Proof cells of the table rows are typeable.
  syn_openMgrInputs(sh, rows.length ? 'G' + first + ':G' + (first + rows.length - 1) : '', PER_PROPS.OPEN_PREFIX + e.id);
  var mine = ps.cycles.filter(function (c) { return c.employee === p.name; });
  per_brandMyTasks(sh, p, info, rows.length, tail.length, eng_personStats(mine, now), now);
  per_renderMyHistory(hist, ps, p, now);
}

function per_renderManager(ss, e, ps, vm, now, messages, actionChanged) {
  var names = [PER_TABS.MGR, PER_TABS.TEAM, PER_TABS.TEAM_HIST, PER_TABS.STATS];
  // Old tab names → new ones, in place (data, protections and links are kept).
  var renamed = false;
  Object.keys(PER_TABS_OLD).forEach(function (k) {
    if (ss.getSheetByName(PER_TABS[k])) return;
    var old = ss.getSheetByName(PER_TABS_OLD[k]);
    if (old) { old.setName(PER_TABS[k]); renamed = true; }
  });
  if (renamed) e.gids = per_gids(ss, names);
  if (names.some(function (n) { return !ss.getSheetByName(n); })) {
    e.gids = per_buildManagerFile(ss, { name: e.name }, syn_ownerEmail());
    syn_props().deleteProperty(PER_PROPS.MGR_PREFIX + e.id);
  }
  syn_drawManagerView(ss.getSheetByName(PER_TABS.MGR), vm, now, messages, PER_PROPS.MGR_PREFIX + e.id,
    'Action Center — ' + e.name, actionChanged, { brand: true, drawTop: per_mgrTop });

  var team = ps.team || [];

  // Team Tasks: one row per task, most urgent first (eng_teamTaskRows).
  per_renderTeamTasks(ss, e, ps, now);

  // Team History: every cycle, all time, newest first (same Allo look as Team Tasks).
  per_renderTeamHistory(ss, ps, now);

  // Team Stats: one row per active employee, all-time numbers (same Allo look).
  per_renderTeamStats(ss, ps, team, now);
}

/** Rewrites a read-only table body in one write; leftover rows from a longer table are cleared. */
function per_writeBlock(sh, first, width, rows, emptyRow) {
  var pad = function (r) {
    var o = r.slice(0, width);
    while (o.length < width) o.push('');
    return o.map(function (v) { return core_safeText(v === null || v === undefined ? '' : v); });
  };
  var out = (rows.length ? rows : [emptyRow || []]).map(pad);
  var last = sh.getLastRow(), old = Math.max(0, last - first + 1);
  var need = first + Math.max(out.length, old) - 1;
  if (sh.getMaxRows() < need) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());
  sh.getRange(first, 1, out.length, width).setValues(out);
  if (old > out.length) sh.getRange(first + out.length, 1, old - out.length, width).clearContent();
}

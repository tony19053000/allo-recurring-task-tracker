/**
 * Sync.gs — reads the sheets, runs the Engine, writes the sheets back (ARCHITECTURE.md §5).
 * Please don't edit — use the Start Here checkboxes.
 *
 * Callers take the lock (heartbeat, handleEdit, web app, menu); nothing in here locks.
 */

var SYN_PROPS = {
  OWNER: 'OWNER_EMAIL',
  LAST_TIMER: 'LAST_TIMER_CHECK',
  RUNNING_SINCE: 'RUNNING_SINCE',
  DAILY_OK: 'LAST_DAILY_OK',
  MGR_INPUT: 'MGR_INPUT_A1',
  NEW_TASK_KNOWN: 'NEW_TASK_KNOWN',   // JSON list of task IDs already active (no "new task" email for them)
  CODE_VERSION: 'CODE_VERSION',       // last SYN_CODE_VERSION seen
  ERRORS_SINCE: 'ERRORS_SINCE',       // ms: Start Here counts ERROR lines from here (the last code update)
  SEND_PENDING: 'SEND_PENDING',       // JSON claims of emails whose run has not ended yet (see syn_recoverCutSends)
  RENDER_HASH: 'RENDER_HASHES',       // JSON {h: {view: digest}, ms: {view: last render ms}}
  RENDER_NEXT: 'RENDER_NEXT',         // view to draw first next run (the run before ran out of time)
  RESEND_LOST: 'RESEND_LOST_2012_DONE' // one-time re-send of the "New task" notes lost at 20:38 on 1 Dec
};

// Change this text with every code update (clasp push): Start Here then counts errors from that moment.
var SYN_CODE_VERSION = '2026-12-01 v21 email box C9 + margin';

// Time budget per run (Apps Script stops a run at 6 min; mail of a stopped run is lost).
// Emails go out first; views are drawn one by one only while a view still fits before the deadline.
var SYN_RUN_BUDGET_MS = 270000;   // 4.5 min after the run started
var SYN_RENDER_EST_MS = 90000;    // assumed time for a view never timed before
var SYN_RENDER_MIN_MS = 20000;    // never assume less than this for a view
// Bump when a renderer's look changes: every view is then redrawn once (spread over runs by the budget).
var SYN_RENDER_VER = '2026-12-02 j'; // bumped: forces one full redraw (manager input cells white)
// Tasks whose "New task" note was lost when the 1 Dec 20:38 check timed out (re-sent once).
var SYN_RESEND_LOST_TASKS = ['T-021', 'T-022', 'T-023'];
// MailApp hands mail over only when the run ends (seen 1 Dec 20:38: sendEmail returned, the run was
// stopped while drawing, nothing arrived). true = the "send pending" note stays until the run ends,
// so a run stopped while drawing re-sends next run. false = each email leaves the note as soon as
// sendEmail returns and the note is cleared before drawing.
var SYN_MAIL_COMMITS_AT_END = false; // live test 1 Dec 21:30: mail from a killed run IS delivered (delayed ~15 min), so never resend it
var SYN_RENDER_MAX_MS = 150000;   // never assume more than this for a view

// Shared look (Setup uses the same values).
var SYN_STYLE = {
  HEADER_BG: '#263238',
  HEADER_FG: '#FFFFFF',
  INPUT_BG: '#FFF8E1',
  READOUT_BG: '#F1F3F4',
  TILE_BG: '#F8F9FA',
  INK: '#202124',
  MUTED: '#5F6368',
  RED: '#CC0000',
  ORANGE: '#E69138',
  GRID: '#DADCE0',
  DIVIDER: '#90A4AE'
};

// Displayed status → row colours (PLAN §5).
var SYN_STATUS_STYLES = {
  'Upcoming': { bg: '#E8F0FE' },
  'Due today': { bg: '#FFF2CC', bold: true },
  'Overdue': { bg: '#F4CCCC', bold: true },
  'Manager alerted': { bg: '#FCE5CD', bold: true },
  'Escalated': { bg: '#CC0000', fg: '#FFFFFF', bold: true },
  'Done ✓': { bg: '#D9EAD3' },
  'Done late': { bg: '#D9EAD3' },
  'Missed': { bg: '#EFEFEF', fg: '#757575', italic: true },
  'Excused': { bg: '#EFEFEF', fg: '#757575', italic: true }
};

var SYN_QUEUED = 'Queued — will be saved within 10 min';

// ---------------------------------------------------------------- small helpers

function syn_props() {
  return PropertiesService.getScriptProperties();
}

function syn_str(v) {
  return v === null || v === undefined ? '' : String(v).trim();
}

function syn_errText(err) {
  return err && err.message ? err.message : String(err);
}

/** Random 16-hex-char token for the email button links. */
function syn_token() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 16);
}

function syn_plural(n, word) {
  return n + ' ' + word + (n === 1 ? '' : 's');
}

function syn_ownerEmail(ss) {
  var p = syn_props().getProperty(SYN_PROPS.OWNER);
  if (p) return p;
  try {
    var o = (ss || getSS()).getOwner();
    if (o && o.getEmail()) return o.getEmail();
  } catch (err) { /* not available for every file type */ }
  return Session.getEffectiveUser().getEmail();
}

/** Link to a tab of this spreadsheet. */
function syn_sheetUrl(tabName, ss) {
  ss = ss || getSS();
  var sh = ss.getSheetByName(tabName);
  return ss.getUrl() + (sh ? '#gid=' + sh.getSheetId() : '');
}

/** Context without the heavy reads: spreadsheet, tabs by name, tab URLs. */
function syn_makeCtx(ss, settingsRows) {
  ss = ss || getSS();
  if (!ss.getSheetByName(CONFIG.TABS.MY) || !ss.getSheetByName(CONFIG.TABS.MGR)) core_renameOldTabs(ss); // first run after the rename
  var sheets = {}, urls = {}, base = ss.getUrl();
  Object.keys(CONFIG.TABS).forEach(function (k) {
    var name = CONFIG.TABS[k];
    var sh = ss.getSheetByName(name);
    sheets[name] = sh;
    urls[name] = base + (sh ? '#gid=' + sh.getSheetId() : '');
  });
  return { ss: ss, sheets: sheets, settingsRows: settingsRows || [], ownerEmail: syn_ownerEmail(ss), sheetUrls: urls, cache: {} };
}

// ---------------------------------------------------------------- state

/** Reads Settings, Task Master and Cycle History once. Returns {state, ctx}. */
function syn_loadState() {
  var ss = getSS();
  var loaded = loadSettings(ss);
  var state = {
    settings: loaded.settings,
    team: loaded.team,
    tasks: readTasks(ss),
    cycles: readCycles(ss),
    events: []
  };
  return { state: state, ctx: syn_makeCtx(ss, loaded.rows) };
}

/** Writes Cycle History (newest first) in one batch. */
function syn_saveCycles(state, ctx) {
  writeCycles(state.cycles, ctx ? ctx.ss : getSS());
}

/** Cycle IDs whose manager action changed (ACTION / EXCUSED events of this run). */
function syn_actionChanged(events) {
  var out = [];
  (events || []).forEach(function (e) {
    if ((e.event === 'ACTION' || e.event === 'EXCUSED') && e.cycleId && out.indexOf(e.cycleId) === -1) out.push(e.cycleId);
  });
  return out;
}

/** Edit-path finish: save, log, redraw. */
function syn_commit(state, ctx, now, opts) {
  syn_saveCycles(state, ctx);
  log_addEvents(state.events);
  state.events = [];
  log_flush(ctx.ss);
  syn_renderAll(state, now, ctx, opts);
}

/** Gives every Task Master row that has a name but no ID the next T-00N, and ticks Active. */
function syn_assignTaskIds(ss) {
  var sh = getSheet(CONFIG.TABS.TASKS, ss);
  var first = CONFIG.ROWS.TASKS_DATA, last = sh.getLastRow();
  if (last < first) return 0;
  var n = last - first + 1;
  var C0 = CONFIG.ROWS.TASKS_COL0;
  var vals = sh.getRange(first, C0, n, 8).getValues();
  var max = 0;
  vals.forEach(function (r) {
    var m = /^T-(\d+)$/i.exec(syn_str(r[0]));
    if (m) max = Math.max(max, Number(m[1]));
  });
  var made = 0;
  var ids = vals.map(function (r) { return [r[0]]; });
  var active = vals.map(function (r) { return [r[7]]; });
  vals.forEach(function (r, i) {
    if (syn_str(r[0]) || !syn_str(r[1])) return;
    max++;
    ids[i][0] = 'T-' + ('00' + max).slice(-Math.max(3, String(max).length));
    if (r[7] === '' || r[7] === false) active[i][0] = true; // a new task starts active
    made++;
  });
  if (made) {
    sh.getRange(first, C0, n, 1).setValues(ids);
    sh.getRange(first, C0 + 7, n, 1).setValues(active);
    SpreadsheetApp.flush();
  }
  return made;
}

// ---------------------------------------------------------------- sheet reads (cached per run)

/** All Tasks rows A:I from the first data row. */
function syn_readMy(ctx) {
  if (ctx.cache.my) return ctx.cache.my;
  var sh = ctx.sheets[CONFIG.TABS.MY];
  var first = CONFIG.ROWS.MY_DATA, last = sh.getLastRow();
  var rows = last >= first ? sh.getRange(first, 1, last - first + 1, 9).getValues() : [];
  rows.forEach(function (r) { r[7] = core_unquote(r[7]); });
  ctx.cache.my = { first: first, rows: rows };
  return ctx.cache.my;
}

/** Manager View rows A:M from the team summary header down. */
function syn_readMgr(ctx) {
  if (ctx.cache.mgr) return ctx.cache.mgr;
  ctx.cache.mgr = syn_readMgrSheet(ctx.sheets[CONFIG.TABS.MGR]);
  return ctx.cache.mgr;
}

/** Any Manager View layout (main tab or the manager's personal Sheet): rows A:M. */
function syn_readMgrSheet(sh) {
  var first = CONFIG.ROWS.MGR_SUMMARY_HEADER, last = sh.getLastRow();
  var rows = last >= first ? sh.getRange(first, 1, last - first + 1, 13).getValues() : [];
  return { first: first, rows: rows };
}

// ---------------------------------------------------------------- sweeper

/**
 * Backup for skipped or queued edits: proof cells that hold text for a still-Open cycle and
 * have no result yet, or any row marked "Queued…" (also corrections on done rows).
 * Rejected rows keep their ✗ message and are not retried. Returns {cycleId: result message}.
 */
function syn_sweepProofs(state, ctx, now) {
  var results = {};
  if (CONFIG.ROWS.MY_DATA) return results; // All Tasks is read-only: proofs come from the employees' own Sheets
  syn_readMy(ctx).rows.forEach(function (row) {
    var id = syn_str(row[0]), text = syn_str(row[7]), res = syn_str(row[8]);
    if (!id || !text) return;
    var queued = res.indexOf('Queued') === 0;
    if (res && !queued) return;
    var c = eng_findCycle(state, id);
    if (!c || (!queued && c.state !== ENGINE_STATES.OPEN)) return;
    results[id] = eng_applyProof(state, id, text, now, '', syn_token).message;
  });
  return results;
}

/**
 * Applies Manager View Action/Note inputs that differ from what Cycle History holds.
 * onlyRows: sheet rows to look at (null = all). overrides: {row: {action?, note?}} for values
 * taken from the edit event. src: rows from syn_readMgrSheet (default: the main tab).
 * via: recorded as "Action Via" (default 'Manager View'). skipIds: cycles whose action was just
 * recorded from the manager's personal Sheet (an older input here must not replace it).
 * Returns {cycleId: message}.
 */
function syn_sweepActions(state, ctx, now, onlyRows, overrides, src, via, skipIds) {
  var mg = src || syn_readMgr(ctx), messages = {};
  var has = function (o, k) { return o && Object.prototype.hasOwnProperty.call(o, k); };
  mg.rows.forEach(function (row, i) {
    var r = mg.first + i;
    if (onlyRows && onlyRows.indexOf(r) === -1) return;
    var id = syn_str(row[0]);
    var c = id ? eng_findCycle(state, id) : null;
    if (!c || (skipIds && skipIds.indexOf(id) !== -1)) return;
    var o = overrides ? overrides[r] : null;
    var action = syn_str(has(o, 'action') ? o.action : row[8]);
    var note = syn_str(has(o, 'note') ? o.note : row[9]);
    var stored = c.managerAction || '';
    if (!action) {
      if (onlyRows && stored) messages[id] = '✗ An action can\'t be removed — pick another one if things changed';
      else if (onlyRows && note) messages[id] = 'Now pick an Action ▾ (Chased · Excused · Blocker)';
      return;
    }
    if (action === stored && (!note || note === (c.actionNote || ''))) return;
    if (action.toLowerCase() === 'excused' && !note) {
      messages[id] = '✗ Excused needs a note — type the reason in Note';
      return;
    }
    messages[id] = eng_applyAction(state, id, action, note, via || 'Manager View', now).message;
  });
  return messages;
}

// ---------------------------------------------------------------- runCheck / heartbeat

/**
 * One full check (ARCHITECTURE §5): sweep → plan → close → collect/claim → save → send →
 * log → redraw (only while the time budget lasts) → status line. Returns {created, completed, emails, events}.
 * opts.source: 'timer' | 'edit' | 'manual' | 'menu' | 'setup'. opts.startedAt: ms when the run began
 * (heartbeat passes it, so waiting for the lock counts too).
 */
function runCheck(now, opts) {
  now = now || new Date();
  opts = opts || {};
  var source = opts.source || 'manual';
  var deadline = (opts.startedAt || Date.now()) + SYN_RUN_BUDGET_MS;

  syn_assignTaskIds();
  set_migrateOnce();
  var L = syn_loadState(), state = L.state, ctx = L.ctx;
  state.newTaskKnown = syn_loadKnownTasks();
  syn_recoverCutSends(state);
  // One-time re-send only on a live timer run, so it goes out (and its flag is set) exactly once.
  var resend = source === 'timer' && state.settings && state.settings.emailMode !== 'Log only' &&
    syn_resendLostOnce(state);

  // Personal Sheets: create missing ones (not on edits) and pick up their queued inputs.
  // On setup the sweep runs first, because the rebuild re-lays out the files.
  var per = { results: {}, mgrMessages: {} };
  var sweepPersonal = function () {
    try {
      per = per_sweep(state, ctx, now);
    } catch (err) {
      log_add('ERROR', '', '', 'Reading the personal Sheets failed: ' + syn_errText(err));
    }
  };
  if (source === 'setup') sweepPersonal();
  if (source !== 'edit') {
    try {
      per_ensureFiles(state, { rebuild: source === 'setup' });
    } catch (err) {
      log_add('ERROR', '', '', 'Personal Sheets setup failed: ' + syn_errText(err));
    }
  }
  if (source !== 'setup') sweepPersonal();
  var personalActions = syn_actionChanged(state.events); // before the main sweep

  var results = syn_sweepProofs(state, ctx, now);
  // The main Action Center is read-only for the owner: actions come from the manager's file or the email button.
  var mgrMessages = {};
  var run = eng_runEngine(state, now, syn_token);

  // Claims are saved before any email goes out (at most once per run), together with a
  // "send pending" note: if this run is cut off before it ends, the next run re-opens these claims.
  syn_saveCycles(state, ctx);
  syn_saveKnownTasks(state);
  var pending = syn_markSendPending(state, run.emails);
  if (resend) syn_props().setProperty(SYN_PROPS.RESEND_LOST, String(Date.now()));
  SpreadsheetApp.flush();
  var events = state.events.slice();
  log_addEvents(events);
  state.events = [];

  var mail = { sent: 0, logged: 0, deferred: 0, failed: 0 };
  try {
    if (run.emails.length) {
      try {
        var restamped = false;
        var r = alr_sendEmails(state, run.emails, { test: false, toOverride: null, now: now, ctx: ctx,
          onDone: function (email, how) {
            syn_sendDone(pending, run.emails.indexOf(email), how);
            if (how === 'sent') restamped = syn_stampSent(email) || restamped;
          } }) || {};
        Object.keys(mail).forEach(function (k) { mail[k] = r[k] || 0; });
        if (r.reverted || restamped) {
          syn_saveCycles(state, ctx);
          syn_saveKnownTasks(state);
        }
      } catch (err) {
        log_add('ERROR', '', '', 'Sending emails failed: ' + syn_errText(err));
      }
    }
    if (state.events.length) {
      log_addEvents(state.events);
      events = events.concat(state.events);
      state.events = [];
    }
    if (source === 'timer') syn_markTimerRun(state, now);
    log_flush(ctx.ss); // the Log is written right after sending, before any drawing
    if (!SYN_MAIL_COMMITS_AT_END) syn_clearSendPending();

    // Views last, one at a time, only while time is left (the rest is drawn by the next run).
    syn_renderAll(state, now, ctx, { results: results, mgrMessages: mgrMessages,
      perResults: per.results, perMgrMessages: per.mgrMessages, actionChanged: personalActions,
      deadline: deadline, force: source === 'setup' });
  } finally {
    // The run ends normally (even with an error): its mail is delivered, so the claims stay.
    // Only a run stopped by the 6-minute limit leaves the note behind for the next run.
    syn_clearSendPending();
  }

  var count = function (name) { return events.filter(function (e) { return e.event === name; }).length; };
  return {
    created: count('CYCLE_CREATED'),
    completed: count('COMPLETED'),
    emails: mail,
    events: events
  };
}

/**
 * The claim stamped the check's start time; once a manager / leadership email has really gone out,
 * its cycles show the actual send time instead. Returns true if any cycle changed.
 */
function syn_stampSent(email) {
  var field = email.level === 'MGR' ? 'managerAlertedAt' : email.level === 'LEAD' ? 'escalatedAt' : '';
  if (!field || !email.cycles || !email.cycles.length) return false;
  var sentAt = new Date();
  email.cycles.forEach(function (c) { c[field] = sentAt; });
  return true;
}

// ---------------------------------------------------------------- cut-off runs

/**
 * Notes the claims of the emails this run is about to send (live mode only). MailApp hands
 * mail over only when the run ends: a run stopped at the 6-minute limit loses it even though
 * sendEmail returned. Overwrites (or clears) the note of an earlier cut-off run, whose claims
 * were re-opened and re-claimed in memory and are saved by now.
 */
function syn_markSendPending(state, emails) {
  var props = syn_props();
  var live = state.settings && state.settings.emailMode !== 'Log only';
  if (!emails || !emails.length || !live) {
    props.deleteProperty(SYN_PROPS.SEND_PENDING);
    return null;
  }
  var list = emails.map(function (m) {
    return {
      level: m.level,
      cycles: (m.cycles || []).map(function (c) { return c.cycleId; }),
      items: m.items ? m.items.map(function (it) {
        return { kind: it.kind, taskId: it.taskId || '', cycleId: it.cycle ? it.cycle.cycleId : '', prev: it.prev || '' };
      }) : null
    };
  });
  var note = { at: Date.now(), emails: list };
  props.setProperty(SYN_PROPS.SEND_PENDING, JSON.stringify(note));
  return note;
}

/**
 * One email of this run is handled: a reverted claim (failed / deferred) leaves the note at once;
 * a sent one leaves it now only when MailApp is trusted to deliver on return (SYN_MAIL_COMMITS_AT_END false).
 */
function syn_sendDone(note, idx, how) {
  if (!note || idx < 0 || !note.emails[idx]) return;
  if (how === 'sent' && SYN_MAIL_COMMITS_AT_END) return;
  note.emails[idx] = null;
  try {
    var left = note.emails.filter(function (m) { return m; });
    if (left.length) syn_props().setProperty(SYN_PROPS.SEND_PENDING, JSON.stringify({ at: note.at, emails: left }));
    else syn_clearSendPending();
  } catch (err) {
    console.error('Send note: ' + syn_errText(err));
  }
}

function syn_clearSendPending() {
  try {
    syn_props().deleteProperty(SYN_PROPS.SEND_PENDING);
  } catch (err) {
    console.error('Could not clear ' + SYN_PROPS.SEND_PENDING + ': ' + syn_errText(err));
  }
}

/**
 * A "send pending" note left by an earlier run means that run was stopped before it ended, so
 * its emails never went out: re-open those claims (in memory) so this run sends them again.
 * The note itself is replaced or cleared once this run has saved its own claims.
 */
function syn_recoverCutSends(state) {
  var raw = syn_props().getProperty(SYN_PROPS.SEND_PENDING);
  if (!raw) return;
  var note;
  try {
    note = JSON.parse(raw);
  } catch (err) {
    syn_clearSendPending();
    return;
  }
  // A claim is re-opened only if the email would still be sent: alerts / reminders of a cycle
  // that is done or excused by now keep their timestamps (history stays true), and are not re-sent.
  var still = function (id, openOnly) {
    var c = eng_findCycle(state, id);
    return !!c && (openOnly ? c.state === ENGINE_STATES.OPEN : eng_isUnresolved(c));
  };
  var redo = [], kept = [];
  (note.emails || []).forEach(function (m) {
    if (!m) return;
    var email = { level: m.level, cycles: [], items: m.items ? [] : null };
    if (m.items) {
      m.items.forEach(function (it) {
        var ok = it.kind === 'NEW_TASK' || it.kind === 'ACTED' || still(it.cycleId, true);
        (ok ? redo : kept).push(it.kind === 'NEW_TASK' ? it.taskId : it.cycleId);
        if (ok) email.items.push({ kind: it.kind, taskId: it.taskId, cycle: { cycleId: it.cycleId }, prev: it.prev });
      });
    } else {
      // Resolved notes are about finished cycles by design; alerts / escalations only while unresolved.
      var resolvedNote = m.level === 'MGR_RESOLVED' || m.level === 'LEAD_RESOLVED';
      (m.cycles || []).forEach(function (id) {
        var ok = resolvedNote ? !!eng_findCycle(state, id) : still(id, m.level === 'EMP');
        (ok ? redo : kept).push(id);
        if (ok) email.cycles.push({ cycleId: id });
      });
    }
    eng_revertClaim(state, email);
  });
  log_add('EMAIL_RETRY', '', '', 'The check of ' + fmtDateTime(new Date(Number(note.at) || Date.now())) +
    ' was stopped before its emails went out. Sending again: ' + (redo.filter(function (x) { return x; }).join(', ') || 'none') +
    (kept.length ? ' · not re-sent (done or excused by now): ' + kept.join(', ') : '') + '.');
}

/**
 * One time only: the 1 Dec 20:38 check timed out after claiming the "New task" notes of
 * T-021/T-022/T-023, so they were never delivered. Forgets those tasks as "known" once; the
 * normal digest then sends the notes again. runCheck stores the done-flag after saving.
 */
function syn_resendLostOnce(state) {
  var props = syn_props();
  if (props.getProperty(SYN_PROPS.RESEND_LOST) || !Array.isArray(state.newTaskKnown)) return false;
  var lost = state.newTaskKnown.filter(function (id) { return SYN_RESEND_LOST_TASKS.indexOf(id) !== -1; });
  state.newTaskKnown = state.newTaskKnown.filter(function (id) { return SYN_RESEND_LOST_TASKS.indexOf(id) === -1; });
  if (lost.length) {
    log_add('EMAIL_RETRY', '', '', 'One-time re-send of the "New task" notes lost when the 20:38 check timed out: ' +
      lost.join(', ') + ' (only those still active are sent).');
  }
  return true;
}

/** Task IDs already known to be active (null before the first run of the new-task email). */
function syn_loadKnownTasks() {
  var raw = syn_props().getProperty(SYN_PROPS.NEW_TASK_KNOWN);
  if (!raw) return null;
  try {
    var list = JSON.parse(raw);
    return Array.isArray(list) ? list : null;
  } catch (err) {
    return null;
  }
}

function syn_saveKnownTasks(state) {
  if (!Array.isArray(state.newTaskKnown)) return;
  var json = JSON.stringify(state.newTaskKnown);
  var props = syn_props();
  if (props.getProperty(SYN_PROPS.NEW_TASK_KNOWN) !== json) props.setProperty(SYN_PROPS.NEW_TASK_KNOWN, json);
}

/** Records the timer run and writes one DAILY_OK line per day (proof of life). */
function syn_markTimerRun(state, now) {
  var props = syn_props();
  var today = fmtYmd(now);
  var set = {};
  set[SYN_PROPS.LAST_TIMER] = String(new Date().getTime());
  if (props.getProperty(SYN_PROPS.DAILY_OK) !== today) {
    var open = eng_personalState(state, []).cycles.filter(function (c) { return c.state === ENGINE_STATES.OPEN; }).length; // active tasks only
    var active = state.tasks.filter(function (t) { return eng_taskUsable(t); }).length;
    log_add('DAILY_OK', '', '', 'Automation alive · ' + syn_plural(active, 'active task') + ' · ' +
      syn_plural(open, 'open cycle'));
    set[SYN_PROPS.DAILY_OK] = today;
  }
  props.setProperties(set);
}

/** Time-trigger entry point (every 10 min). */
function heartbeat() {
  try {
    var startedAt = Date.now(); // the time budget includes waiting for the lock
    var r = withLock(function () { return runCheck(new Date(), { source: 'timer', startedAt: startedAt }); }, 30000);
    if (!r.ran) console.log('heartbeat: another run holds the lock; skipped');
  } catch (err) {
    syn_logError('Automatic check failed', err);
  }
}

/** Logs an ERROR line straight away (used by catch blocks). */
function syn_logError(where, err, ss) {
  console.error(where + ': ' + syn_errText(err) + (err && err.stack ? '\n' + err.stack : ''));
  try {
    log_add('ERROR', '', '', where + ': ' + syn_errText(err));
    log_flush(ss);
  } catch (e2) {
    console.error('Could not write to the Log: ' + syn_errText(e2));
  }
}

// ---------------------------------------------------------------- render

/**
 * Redraws All Tasks, the Action Overview, the Task Master read-outs, the Start Here status line and
 * the personal Sheets. ctx and opts are optional. opts.results = {cycleId: All Tasks result text};
 * opts.mgrMessages = {cycleId: Manager View message}; opts.perResults / opts.perMgrMessages =
 * {fileId: {cycleId: message}} for personal Sheets; opts.personal = {employees: [names]} limits
 * the personal redraw to those employees + the manager (omitted = every personal Sheet).
 * opts.deadline (ms): no view is started that would not finish by then (default: 4.5 min from now).
 * opts.force: forget every stored view digest, so every view is drawn in full again.
 * A view whose content did not change since its last drawing is not redrawn (only its "Updated" line).
 */
function syn_renderAll(state, now, ctx, opts) {
  now = now || new Date();
  ctx = ctx || syn_makeCtx(getSS());
  if (!ctx.cache) ctx.cache = {};
  opts = opts || {};
  var deadline = opts.deadline || Date.now() + SYN_RUN_BUDGET_MS;
  var vm = eng_viewModels(state, now, { keepIds: opts.actionChanged });
  // The owner's Action Overview = the manager's Action Center: same task filter (main-only and
  // inactive tasks out, as in per_renderUnits), so both show the same rows and tiles.
  var vmMgr = eng_viewModels(eng_personalState(state, state.settings && state.settings.mainOnlyTasks), now,
    { keepIds: opts.actionChanged });
  // Task Master read-outs: one small write, every run.
  try {
    syn_renderTaskMaster(state, vm, now, ctx);
  } catch (err) {
    log_add('ERROR', '', '', 'Refreshing Task Master failed: ' + syn_errText(err));
  }
  var stampMain = function (name) {
    return function () { syn_stampUpdated(ctx.sheets[name], now); };
  };
  var units = [
    { key: 'MY', sig: function () { return syn_mySig(state, vm, now); },
      run: function () { syn_renderMyTasks(state, vm, now, ctx, opts); }, stamp: stampMain(CONFIG.TABS.MY),
      fail: function (err) { log_add('ERROR', '', '', 'Refreshing ' + CONFIG.TABS.MY + ' failed: ' + syn_errText(err)); } },
    { key: 'MGR', sig: function () { return [state.settings || {}, state.team || [], syn_mgrSig(vmMgr, now), opts.mgrMessages || {}, opts.actionChanged || []]; },
      run: function () { syn_renderManagerView(state, vmMgr, now, ctx, opts); }, stamp: stampMain(CONFIG.TABS.MGR),
      fail: function (err) { log_add('ERROR', '', '', 'Refreshing ' + CONFIG.TABS.MGR + ' failed: ' + syn_errText(err)); } }
  ];
  try {
    units = units.concat(per_renderUnits(state, now, opts));
  } catch (err) {
    log_add('ERROR', '', '', 'Refreshing the personal Sheets failed: ' + syn_errText(err));
  }
  syn_runViews(units, deadline, opts);
  // Log / Cycle History / Task Master / Settings / Start Here look: only when its style version changed.
  if (Date.now() + SYN_RENDER_EST_MS <= deadline) {
    try {
      set_styleSystemTabsOnce(ctx.ss);
    } catch (err) {
      log_add('ERROR', '', '', 'Styling Log / Cycle History failed: ' + syn_errText(err));
    }
  }
  try {
    set_stampUpdated(ctx.ss, now);
  } catch (err) {
    console.error('Updated stamps: ' + syn_errText(err));
  }
  log_flush(ctx.ss);
  try {
    syn_renderStatus(ctx);
  } catch (err) {
    console.error('Status line: ' + syn_errText(err));
  }
}

/**
 * Draws views one at a time: {key, sig(), run(), stamp(), fail(err)}. A view is skipped (only
 * its "Updated" line refreshed) when the digest of its content equals the one stored after its
 * last drawing. A view is started only if its last drawing time still fits before the deadline;
 * when time runs out, the next run starts with the first view left (RENDER_NEXT), and the views
 * left keep their old digest, so they are drawn then.
 */
function syn_runViews(units, deadline, opts) {
  var props = syn_props();
  var store = { h: {}, ms: {} };
  try {
    var raw = props.getProperty(SYN_PROPS.RENDER_HASH);
    if (raw) store = JSON.parse(raw);
  } catch (err) { store = { h: {}, ms: {} }; }
  store.h = store.h || {};
  store.ms = store.ms || {};
  if (opts.force) store.h = {};
  var save = function () { props.setProperty(SYN_PROPS.RENDER_HASH, JSON.stringify(store)); };
  // Start with the view the last run had to leave.
  var next = props.getProperty(SYN_PROPS.RENDER_NEXT);
  var at = next ? units.map(function (u) { return u.key; }).indexOf(next) : -1;
  if (at > 0) units = units.slice(at).concat(units.slice(0, at));

  var left = '';
  for (var i = 0; i < units.length; i++) {
    var u = units[i];
    var sig = null;
    try {
      sig = syn_digest([SYN_RENDER_VER, u.key, u.sig()]);
    } catch (err) {
      console.error('View digest ' + u.key + ': ' + syn_errText(err));
    }
    if (sig && store.h[u.key] === sig) {
      if (Date.now() + SYN_RENDER_MIN_MS > deadline) { left = u.key; break; }
      try { u.stamp(); } catch (err) { console.error('Updated line ' + u.key + ': ' + syn_errText(err)); }
      continue;
    }
    var need = Math.min(SYN_RENDER_MAX_MS, Math.max(SYN_RENDER_MIN_MS, Math.round((store.ms[u.key] || SYN_RENDER_EST_MS) * 1.2)));
    if (u.key === next) need = SYN_RENDER_MIN_MS; // left last time: draw it now, so it can never be stuck
    if (Date.now() + need > deadline) { left = u.key; break; }
    var t0 = Date.now();
    // Forget the digest before drawing: if Apps Script stops the run mid-draw (merges undone,
    // values half written), the next run must redraw this view, not skip it as "unchanged".
    if (store.h[u.key]) { delete store.h[u.key]; save(); }
    try {
      u.run();
      if (sig) store.h[u.key] = sig;
    } catch (err) {
      delete store.h[u.key];
      u.fail(err);
    }
    store.ms[u.key] = Date.now() - t0;
    save();
  }
  if (opts.force) save();
  if (left) {
    props.setProperty(SYN_PROPS.RENDER_NEXT, left);
    console.log('Time budget reached: views from ' + left + ' are drawn by the next run.');
  } else if (next && !(opts.personal && opts.personal.employees)) {
    props.deleteProperty(SYN_PROPS.RENDER_NEXT);
  }
}

/** Short digest of any JSON-able value (dates become ISO text). */
function syn_digest(obj) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(obj), Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}

/** Everything All Tasks shows (statuses already depend on the time). */
function syn_mySig(state, vm, now) {
  var st = eng_personStats(eng_personalState(state, []).cycles, now);
  return [state.settings || {}, state.team || [], vm.myTasks.rows, vm.myTasks.counts, eng_upcomingRows(state, now, null), st.onTimePct];
}

/** Everything the Allo Action Center / Action Overview shows ("late" in whole hours, as drawn). */
function syn_mgrSig(vm, now) {
  var att = vm.attention.map(function (a) {
    var o = {};
    Object.keys(a).forEach(function (k) { o[k] = a[k]; });
    o.howLate = eng_isDate(a.dueAt) && now > a.dueAt ? eng_shortSpan(now - a.dueAt) : a.howLate;
    return o;
  });
  return [vm.tiles, att, vm.daily];
}

/**
 * "Updated …" line of a tab whose content did not change: A2 ("[Read-only  ·  ]Updated …") or the
 * summary line in C2 ("… | Updated …", rich text: the bold numbers are kept).
 */
function syn_stampUpdated(sh, now) {
  if (!sh) return;
  var text = 'Updated ' + fmtDateTime(now);
  var v = sh.getRange(2, 1, 1, 3).getValues()[0];
  var a2 = String(v[0]);
  if (/^(Read-only\s+·\s+)?Updated /.test(a2)) {
    var nextA2 = a2.replace(/Updated .*$/, text);
    if (nextA2 !== a2) sh.getRange(2, 1).setValue(nextA2);
    return;
  }
  var c2 = String(v[2]), i = c2.lastIndexOf('Updated ');
  if (i === -1) return;
  var cell = sh.getRange(2, 3), rt = cell.getRichTextValue();
  if (!rt) return;
  var full = rt.getText(), at = full.lastIndexOf('Updated ');
  if (at === -1) return;
  var out = full.slice(0, at) + text;
  if (out === full) return;
  var b = SpreadsheetApp.newRichTextValue().setText(out);
  rt.getRuns().forEach(function (run) {
    var s0 = run.getStartIndex(), e0 = run.getEndIndex() >= full.length ? out.length : Math.min(run.getEndIndex(), at);
    if (e0 > s0) b.setTextStyle(s0, e0, run.getTextStyle());
  });
  cell.setRichTextValue(b.build());
}

function syn_defaultHint(proofType) {
  return eng_isTicket(proofType) ? 'Ticket ID from the portal' : 'The exact WhatsApp message you posted';
}

/** All Tasks tab of the main Sheet (every employee; CONFIG.TABS.MY). */
function syn_renderMyTasks(state, vm, now, ctx, opts) {
  var sh = ctx.sheets[CONFIG.TABS.MY];
  var first = CONFIG.ROWS.MY_DATA;
  ctx.cache.my = null;
  sh.getRange(first, 1, sh.getMaxRows() - first + 1, sh.getMaxColumns()).breakApart(); // clears merges left by older layouts
  var up = eng_upcomingRows(state, now, null);
  var tail = [];
  if (up.length) {
    tail.push([]);
    tail.push(['', 'Coming Next']);
    tail.push(['', 'Employee', 'Task', 'Cycle', 'Due', 'Status', 'Moves to Pending Tasks on', 'How often it repeats', 'Time left until it moves up']);
    up.forEach(function (u) {
      tail.push(['', u.employee, u.task, fmtDate(u.scheduled), fmtDateTime(u.dueAt), u.status, fmtDate(u.visibleFrom), u.repeats, u.opensIn]);
    });
  }
  var info = syn_writeTaskTable(sh, first, vm.myTasks.rows, state, {}, {
    withEmployee: true,
    emptyText: 'Nothing is pending right now. New cycles appear here automatically when they are due.',
    tail: tail
  });
  ctx.cache.my = null;
  syn_brandAllTasks(sh, vm, state, info, vm.myTasks.rows.length, tail.length, now);
}

/**
 * All Tasks (owner, READ-ONLY) = the employee's My Tasks layout for the whole team, plus an Employee column:
 * logo + title, box "At a Glance", box "Pending Tasks" (header row 9, rows from 10), box "Coming Next".
 */
function syn_brandAllTasks(sh, vm, state, info, nRows, tailLen, now) {
  var W = 9, R = CONFIG.ROWS, first = R.MY_DATA, BS = SpreadsheetApp.BorderStyle, maxR = sh.getMaxRows();
  var FONT = 'Montserrat', GREEN = '#A6CE39', INK = '#333333', MUTED = '#777777', DARK = '#222222';
  if (sh.getMaxColumns() < W + 1) sh.insertColumnsAfter(sh.getMaxColumns(), W + 1 - sh.getMaxColumns());
  sh.setFrozenRows(0);
  sh.getRange(1, 1, R.MY_HEADER - 1, W + 1).breakApart().clearContent().clearNote().clearDataValidations()
    .setBackground('#FFFFFF').setBorder(false, false, false, false, false, false).setFontFamily(FONT);
  sh.getRange(1, 1, maxR, W + 1).setBorder(false, false, false, false, false, false);
  sh.showColumns(1);
  set_widths(sh, [24, 130, 210, 110, 150, 140, 230, 230, 260, 24]); // A = Cycle IDs (invisible), J = margin
  sh.getRange(R.MY_HEADER, 1, maxR - R.MY_HEADER + 1, 1).setFontColor('#FFFFFF').setFontSize(1).setBackground('#FFFFFF');
  sh.getRange(1, W + 1, maxR, 1).clearContent().setBackground('#FFFFFF');
  // Row 1 logo + title, row 2 Updated.
  sh.getRange(1, 1, 1, 2).merge();
  try {
    sh.getRange('A1').setValue(SpreadsheetApp.newCellImage().setSourceUrl(ALLO.LOGO).setAltTextTitle('Allo Innoware').build());
  } catch (err) { sh.getRange('A1').setValue('ALLO'); }
  sh.getRange('A1').setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setNote('Every employee\'s pending tasks in one place. Read-only: employees enter proofs in their own Sheets.');
  sh.getRange(1, 3, 1, W - 2).merge().setValue('All Tasks').setFontSize(18).setFontWeight('bold')
    .setFontColor(INK).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(1, 64);
  sh.getRange(2, 1, 1, W + 1).merge().setValue('Read-only  ·  Updated ' + fmtDateTime(now))
    .setFontSize(10).setFontColor(MUTED).setFontWeight('normal').setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBackground('#F7F8FA').setBorder(null, null, true, null, null, null, '#BDBDBD', BS.SOLID_THICK);
  sh.setRowHeight(2, 26);
  sh.setRowHeight(3, 16);
  sh.setRowHeight(7, 16);

  function box(top, col, nCols, last, title, note) {
    sh.getRange(top, col, 1, nCols).merge().setValue(title).setFontSize(13).setFontWeight('bold').setFontStyle('normal')
      .setFontColor(INK).setFontFamily(FONT).setHorizontalAlignment('center').setVerticalAlignment('middle').setBackground('#FFFFFF');
    if (note) sh.getRange(top, col).setNote(note);
    sh.setRowHeight(top, 32);
    sh.getRange(top + 1, col, 1, nCols).setBackground(GREEN).setFontColor(DARK).setFontWeight('bold').setFontSize(11)
      .setFontStyle('normal').setFontFamily(FONT).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    sh.setRowHeight(top + 1, 30);
    sh.getRange(top, col, last - top + 1, nCols).setBorder(true, true, true, true, true, true, '#DEDEDE', BS.SOLID)
      .setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_MEDIUM);
    sh.getRange(top, col, 1, nCols).setBorder(null, null, true, null, null, null, '#000000', BS.SOLID);
    sh.getRange(top + 1, col, 1, nCols).setBorder(null, null, true, null, null, null, '#000000', BS.SOLID);
  }
  // Box 1 "At a Glance" (team), tiles D..H.
  // Same cycles as the Action Overview: inactive tasks and the reviewer practice task are left out.
  var k = vm.myTasks.counts, st = eng_personStats(eng_personalState(state, state.settings && state.settings.mainOnlyTasks).cycles, now), pct = st.onTimePct;
  var labels = ['Open now', 'Due later today', 'Overdue', 'Done today', 'On time % (team)'];
  var vals = [String(k.open), String(k.dueToday), String(k.overdue), String(k.doneToday), syn_pctText(pct)];
  var cols = [INK, k.dueToday ? '#D2861A' : INK, k.overdue ? '#DA3F3F' : INK, '#3A8735',
    pct === null || pct === undefined ? MUTED : pct >= 0.9 ? '#3A8735' : pct >= 0.7 ? '#D2861A' : '#DA3F3F'];
  sh.getRange(5, 4, 1, 5).setValues([labels]);
  sh.getRange(6, 4, 1, 5).setNumberFormat('@').setValues([vals]).setFontColors([cols]).setFontSize(20).setFontFamily(FONT)
    .setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setBackground('#FFFFFF');
  box(4, 4, 5, 6, 'At a Glance', '');
  sh.setRowHeight(6, 44);
  // Box 2 "Pending Tasks": title row 8, header row 9, rows from 10 (B..I).
  sh.getRange(R.MY_HEADER, 2, 1, W - 1).setValues([CONFIG.HEADERS.MY.slice(1)]);
  var n = Math.max(1, nRows), lastT = first + n - 1;
  sh.getRange(first, 2, Math.max(1, info.total), W - 1).setFontFamily(FONT).setFontSize(10).setFontWeight('normal')
    .setFontColor(INK).setBackground('#FFFFFF').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sh.getRange(first, 2, n, 1).setFontWeight('bold');
  sh.setRowHeights(first, Math.max(1, info.total), 28);
  if (info.total > 0) sh.autoResizeRows(first, info.total);
  box(R.MY_HEADER - 1, 2, W - 1, lastT, 'Pending Tasks', 'Read-only. Employees type their proof in their own Sheet; it shows here at the next check.');
  // Box 3 "Coming Next": full width B..I, one column each (Shows from, Repeats, Opens in).
  var end = lastT;
  if (tailLen) {
    var t0 = info.tailStart + 1, rowsUp = tailLen - 3;
    sh.getRange(t0 + 2, 2, rowsUp, 8).setFontFamily(FONT).setFontSize(10).setVerticalAlignment('middle').setHorizontalAlignment('center')
      .setFontColor(INK).setFontWeight('normal').setBackground('#FFFFFF');
    box(t0, 2, W - 1, t0 + 1 + rowsUp, 'Coming Next', 'Next cycle of each task; it moves up into Pending Tasks on the date shown.');
    end = t0 + rowsUp + 1;
  }
  // Status colour only in the Status cell (F); Result ✗ red / Done green. No yellow: read-only.
  var STATUS = { 'Escalated': ['#DA3F3F', '#FFFFFF'], 'Overdue': ['#FBEAEA', '#DA3F3F'], 'Manager alerted': ['#FBEAEA', '#DA3F3F'],
    'Due today': ['#FAECD7', '#D2861A'], 'Done ✓': ['#D1ECCF', '#3A8735'], 'Done late': ['#EEF5DC', '#5E7F12'],
    'Missed': ['#FBEAEA', '#DA3F3F'], 'Excused': ['#EEF1F6', '#5F6B7A'], 'Upcoming': ['#F4F4F4', '#777777'] };
  var rules = [];
  Object.keys(STATUS).forEach(function (s0) {
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(s0).setBackground(STATUS[s0][0])
      .setFontColor(STATUS[s0][1]).setBold(true).setRanges([sh.getRange('F' + first + ':F' + maxR)]).build());
  });
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('✗').setFontColor('#DA3F3F').setBold(true)
    .setRanges([sh.getRange('I' + first + ':I' + maxR)]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('Done').setFontColor('#3A8735').setBold(true)
    .setRanges([sh.getRange('I' + first + ':I' + maxR)]).build());
  sh.setConditionalFormatRules(rules);
  // Below the boxes: plain white (no leftover yellow from the old Proof column).
  sh.getRange(end + 1, 1, 1, W + 1).setBackground('#FFFFFF').clearDataValidations(); // frame's last row
  if (maxR > end + 1) sh.getRange(end + 2, 1, maxR - end - 1, W + 1).clearContent().clearDataValidations()
    .setBackground('#FFFFFF').setBorder(false, false, false, false, false, false);
  // One thick frame round everything (A1 .. J end+1).
  sh.getRange(1, 1, end + 1, W + 1).setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_THICK);
}

/**
 * A task table in the My Tasks layout, from row `first` down: A Cycle ID · [Employee] · Task ·
 * Cycle · Due · Status · What to enter · Proof · Result (the Employee column only when
 * L.withEmployee). Used by the main All Tasks tab and each employee's personal My Tasks tab.
 * Same rows as before → update cells in place and never touch an open row's proof.
 * Different rows → full rewrite that keeps typed proofs and results by Cycle ID.
 * L: {withEmployee, dividers, emptyText, tail: extra read-only rows written under the table,
 * onGrow: called after rows were added}. Returns {count, total, tailStart}.
 */
function syn_writeTaskTable(sh, first, rows, state, results, L) {
  L = L || {};
  var lead = L.withEmployee ? 1 : 0;
  var W = 8 + lead, P = W - 2, R = W - 1; // 0-based Proof / Result columns
  var tail = L.tail || [];
  // Fresh read: an edit may have typed or queued a proof since this run started.
  var last = sh.getLastRow();
  var all = last >= first ? sh.getRange(first, 1, last - first + 1, W).getValues() : [];
  all.forEach(function (r) { r[P] = core_unquote(r[P]); });
  var table = [];
  for (var t = 0; t < all.length && syn_str(all[t][0]); t++) table.push(all[t]);

  var old = {};
  all.forEach(function (r) {
    var id = syn_str(r[0]);
    if (id) old[id] = r;
  });
  var same = rows.length > 0 && rows.length === table.length && rows.every(function (r, i) {
    return syn_str(table[i][0]) === r.cycleId;
  });

  var mid = [], res = [], proofs = [], full = [], restore = false;
  rows.forEach(function (r) {
    var prev = old[r.cycleId];
    var c = eng_findCycle(state, r.cycleId);
    var done = !!r.result;
    var prevProof = prev ? prev[P] : '';
    var hasResult = Object.prototype.hasOwnProperty.call(results, r.cycleId);
    // A "Queued…" cell this run did not process stays as it is, with its typed proof.
    var queued = !hasResult && prev && syn_str(prev[R]).indexOf('Queued') === 0;
    if (done && !queued && syn_str(prevProof) === '') restore = true;
    var result = hasResult ? results[r.cycleId]
      : queued ? prev[R] : done ? r.result : (prev ? prev[R] : '');
    var m = [r.task, fmtDate(r.scheduled), fmtDateTime(r.dueAt), r.status, r.hint || syn_defaultHint(c ? c.proofType : '')];
    if (lead) m.unshift(r.employee);
    mid.push(m);
    res.push([result]);
    // In place, only blank proof cells of done rows are refilled (e.g. someone cleared one).
    proofs.push([done && !queued && syn_str(prevProof) === '' ? r.proof : prevProof]);
    full.push(done && !queued ? r.proof : prevProof);
  });

  var safe = function (v) { return core_safeText(v); };
  var pad = function (r) {
    var o = r.slice(0, W);
    while (o.length < W) o.push('');
    return o.map(safe);
  };
  var grow = function (need) {
    if (sh.getMaxRows() < need) {
      sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());
      if (L.onGrow) L.onGrow();
    }
  };
  var count = rows.length, tailStart, total;
  if (same) {
    sh.getRange(first, 2, count, 5 + lead).setValues(mid.map(function (r) { return r.map(safe); }));
    sh.getRange(first, W, count, 1).setValues(res.map(function (r) { return [safe(r[0])]; }));
    if (restore) sh.getRange(first, W - 1, count, 1).setValues(proofs.map(function (r) { return [safe(r[0])]; }));
    tailStart = first + count;
    total = Math.max(count + tail.length, all.length);
    if (tail.length) {
      grow(tailStart + tail.length - 1);
      sh.getRange(tailStart, 1, tail.length, W).setValues(tail.map(pad));
    }
    var extra = all.length - count - tail.length;
    if (extra > 0) sh.getRange(tailStart + tail.length, 1, extra, W).clearContent();
  } else {
    var out = rows.map(function (r, i) {
      return [r.cycleId].concat(mid[i], [full[i], res[i][0]]).map(safe);
    });
    if (!out.length) out.push(pad(['', L.emptyText || '']));
    tailStart = first + out.length;
    out = out.concat(tail.map(pad));
    total = Math.max(out.length, all.length);
    grow(first + total - 1);
    sh.getRange(first, 1, total, W).setBorder(false, false, false, false, false, false);
    sh.getRange(first, 1, out.length, W).setValues(out);
    if (all.length > out.length) sh.getRange(first + out.length, 1, all.length - out.length, W).clearContent();
    if (L.dividers) {
      // A divider line where the employee changes.
      var lines = [], lastCol = set_colLetter(W);
      for (var i = 1; i < rows.length; i++) {
        if (rows[i].employee !== rows[i - 1].employee) lines.push('A' + (first + i) + ':' + lastCol + (first + i));
      }
      if (lines.length) {
        sh.getRangeList(lines).setBorder(true, null, null, null, null, null, SYN_STYLE.DIVIDER,
          SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
      }
    }
  }
  return { count: count, total: total, tailStart: tailStart };
}

/** Keeps the whole Proof column (H) typeable after rows were added at the bottom. */
function syn_openProofCells(sh, first) {
  var p = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0];
  if (p) p.setUnprotectedRanges([sh.getRange('H' + first + ':H' + sh.getMaxRows())]);
}

function syn_pctText(p) {
  return p === null || p === undefined ? '—' : Math.round(p * 100) + '%';
}

/** Red (0%) → amber (50%) → green (100%). */
function syn_pctColor(p) {
  if (p === null || p === undefined) return '#FFFFFF';
  var stops = [[244, 204, 204], [255, 242, 204], [217, 234, 211]];
  var x = Math.max(0, Math.min(1, p)) * 2, i = Math.min(1, Math.floor(x)), t = x - i;
  var c = stops[i].map(function (v, j) { return Math.round(v + (stops[i + 1][j] - v) * t); });
  return '#' + c.map(function (v) { return ('0' + v.toString(16)).slice(-2); }).join('');
}

/**
 * Manager View: tiles, Team summary, Needs attention (with the yellow Action/Note inputs) and
 * the Daily Task Completion Tracking block. Everything below row 5 is rewritten in one batch.
 * Action/Note always show what Cycle History holds, except inputs this run rejected (✗) or that
 * an edit queued and no run has applied yet.
 */
function syn_renderManagerView(state, vm, now, ctx, opts) {
  ctx.cache.mgr = null; // fresh read: an edit may have queued an input since this run started
  // Same Allo dashboard as the manager's file, but read-only (no yellow cells, no dropdown).
  syn_drawManagerView(ctx.sheets[CONFIG.TABS.MGR], vm, now, opts.mgrMessages || {}, SYN_PROPS.MGR_INPUT, 'Action Overview',
    opts.actionChanged, { brand: true, readOnly: true, drawTop: syn_ownerMgrTop });
  ctx.cache.mgr = null;
}

/**
 * Draws a Manager View layout on any sheet (the main tab or the manager's personal Sheet).
 * inputKey: Script Property that remembers which Action/Note cells are open on this sheet.
 */
function syn_drawManagerView(sh, vm, now, messages, inputKey, title, actionChanged, opts) {
  opts = opts || {};
  if (opts.brand) return syn_drawMgrBrand(sh, vm, now, messages || {}, inputKey, actionChanged || [], opts);
  var W = 13, first = CONFIG.ROWS.MGR_SUMMARY_HEADER;
  // brand = the manager's personal file: Allo look, no team summary (Team Performance tab has it),
  // long cells shortened to "date ⓘ" with the detail in a hover note. Columns stay where they are
  // (A Cycle ID, I Action, J Note, K recorded/queued message) so edits keep working.
  var brand = !!opts.brand;
  messages = messages || {};
  actionChanged = actionChanged || [];
  var mg = syn_readMgrSheet(sh);
  var typed = {};
  mg.rows.forEach(function (r) { var id = syn_str(r[0]); if (id) typed[id] = [r[8], r[9], r[10]]; });

  var B = { values: [], bg: [], fg: [], fw: [], fs: [], sz: [], al: [], wrap: [], notes: [] };
  var WRAP = SpreadsheetApp.WrapStrategy.WRAP, OVER = SpreadsheetApp.WrapStrategy.OVERFLOW;
  var HEAD = brand ? { bg: '#A6CE39', fg: '#222222', bold: true, align: 'center' } : { bg: SYN_STYLE.HEADER_BG, fg: SYN_STYLE.HEADER_FG, bold: true };
  var TITLE = { fg: SYN_STYLE.HEADER_BG, bold: true, size: 12, overflow: true };
  var NOTE = { fg: SYN_STYLE.MUTED, italic: true, overflow: true };
  var INPUT = { bg: '#FFFFFF' };

  // One sheet row; `style` covers columns from..to (0-based), `per` overrides single columns.
  var push = function (values, style, from, to, per, notes) {
    var v = [], b = [], f = [], w = [], s = [], z = [], a = [], wr = [], nt = [];
    for (var c = 0; c < W; c++) {
      var st = (per && per[c]) || (c >= from && c <= to ? style : null) || {};
      var val = values[c];
      v.push(core_safeText(val === null || val === undefined ? '' : val));
      b.push(st.bg || '#FFFFFF');
      f.push(st.fg || SYN_STYLE.INK);
      w.push(st.bold ? 'bold' : 'normal');
      s.push(st.italic ? 'italic' : 'normal');
      z.push(st.size || 10);
      a.push(st.align || 'left');
      wr.push(st.overflow ? OVER : WRAP);
      nt.push((notes && notes[c]) || '');
    }
    B.values.push(v); B.bg.push(b); B.fg.push(f); B.fw.push(w); B.fs.push(s); B.sz.push(z); B.al.push(a); B.wrap.push(wr);
    B.notes.push(nt);
    return first + B.values.length - 1;
  };
  var statusStyle = function (status) { return SYN_STATUS_STYLES[status] || {}; };
  // Brand: white rows; only the Status cell is tinted (same colours as the other manager tabs).
  var BRAND_STATUS = {
    'Escalated': ['#DA3F3F', '#FFFFFF'], 'Overdue': ['#FBEAEA', '#DA3F3F'], 'Manager alerted': ['#FBEAEA', '#DA3F3F'],
    'Due today': ['#FAECD7', '#D2861A'], 'Done ✓': ['#D1ECCF', '#3A8735'], 'Done late': ['#EEF5DC', '#5E7F12'],
    'Missed': ['#FBEAEA', '#DA3F3F'], 'Excused': ['#EEF1F6', '#5F6B7A'], 'Upcoming': ['#F4F4F4', '#777777']
  };
  var statusCell = function (status) {
    var c = BRAND_STATUS[status] || ['#FFFFFF', '#333333'];
    return { bg: c[0], fg: c[1], bold: true, align: 'center' };
  };
  // "date · detail" → ["date ⓘ", "detail"] (empty stays empty).
  var splitInfo = function (text, lead) {
    text = syn_str(text);
    if (!text) return ['', ''];
    var i = text.indexOf(' · ');
    return i === -1 ? [text, ''] : [text.slice(0, i) + ' ⓘ', (lead || '') + text.slice(i + 3)];
  };
  var boxes = [];

  // Team summary (B..I) — not in the manager's own file (its Team Performance tab has these numbers).
  if (!brand) {
  var sumHead = push([''].concat(CONFIG.HEADERS.MGR_SUMMARY), HEAD, 1, 8);
  var sumLast = sumHead;
  vm.summary.forEach(function (s, i) {
    var zebra = { bg: i % 2 ? SYN_STYLE.TILE_BG : '#FFFFFF' };
    var num = function (n, color) {
      return n ? { bg: zebra.bg, fg: color, bold: true, align: 'center' } : { bg: zebra.bg, align: 'center', fg: SYN_STYLE.MUTED };
    };
    sumLast = push(['', s.employee, s.pending, s.overdue, s.awaiting, s.escalated, s.excusedAll,
      syn_pctText(s.onTimeAll), s.lastCompleted ? fmtDateTime(s.lastCompleted) : '—'], zebra, 1, 8, {
      1: { bg: zebra.bg, bold: true },
      2: num(s.pending, SYN_STYLE.INK),
      3: num(s.overdue, SYN_STYLE.RED),
      4: num(s.awaiting, SYN_STYLE.ORANGE),
      5: num(s.escalated, SYN_STYLE.RED),
      6: num(s.excusedAll, SYN_STYLE.MUTED),
      7: { bg: syn_pctColor(s.onTimeAll), bold: true, align: 'center' }
    });
  });
  if (!vm.summary.length) sumLast = push(['', 'No active employees in Settings → Team.'], NOTE, 1, 1);
  boxes.push('B' + sumHead + ':I' + sumLast);
  }

  // Brand section heading + hint rows are merged across B..M and centred (see the brand block below).
  var SECTION = { fg: '#333333', bold: true, size: 14, align: 'center' };
  var HINT = { fg: '#777777', italic: true, align: 'center' };
  var EMPTY = { fg: '#777777', italic: true, align: 'center' };
  var mergeRows = [], gapRows = [], headRows = [], hintRows = [];

  // Needs attention (B..M; I/J are inputs)
  if (!brand) push([], {}, 0, -1);
  var attTitle = push(['', brand ? 'Needs attention' : 'Needs attention — late and not resolved (drops off when done or excused, or 14 days after the alert)'],
    brand ? SECTION : TITLE, 1, brand ? 12 : 1, null, brand ? { 1: 'Late and not resolved yet. Done or Excused items drop off at the next check; others 14 days after the alert.' } : null);
  var howTo = 'Pick an Action ▾ by 12:00 the next working day: Chased = spoken to them · Excused = not needed this time ' +
    '(write the reason in Note; closes the cycle) · Blocker = needs leadership (escalates at the next check on a working day).';
  if (brand) {
    B.notes[B.notes.length - 1][1] = 'Late and not resolved yet. Done or Excused items drop off at the next check; others 14 days after the alert.\n\n' + howTo;
    headRows.push('B' + attTitle + ':M' + attTitle);
    mergeRows.push('B' + attTitle + ':M' + attTitle);
  } else push(['', howTo], NOTE, 1, 1);
  var attHead = push([''].concat(CONFIG.HEADERS.MGR_ATTENTION.slice(1)), HEAD, 1, 12);
  var attFirst = attHead + 1, attLast = attHead;
  vm.attention.forEach(function (a) {
    var t = typed[a.cycleId];
    var action = a.action, note = a.note;
    var msg = messages[a.cycleId] || '';
    // Stored values win (e.g. an action saved from the email button). Typed values are kept only
    // when this run rejected them (Excused without a note) or an edit queued them.
    // An action recorded elsewhere in this run (other Sheet, email) replaces an older queued input.
    var queued = t && !msg && actionChanged.indexOf(a.cycleId) === -1 && syn_str(t[2]).indexOf('Queued') === 0 &&
      (syn_str(t[0]) !== (a.action || '') || syn_str(t[1]) !== (a.note || ''));
    if (t && syn_str(t[0]) && (/^✗/.test(msg) || queued)) { action = t[0]; note = t[1]; }
    else if (t && !a.action && syn_str(t[1])) note = t[1];
    var recorded = queued ? t[2] : msg && (/^✗|^Now /.test(msg) || !a.actionRecorded) ? msg : a.actionRecorded;
    var st = statusStyle(a.status);
    var msgStyle = /^✗/.test(msg) ? { bg: st.bg, fg: SYN_STYLE.RED, bold: true } : null;
    if (!brand) {
      attLast = push([a.cycleId, a.employee, a.task, fmtDateTime(a.dueAt), a.howLate, a.status, a.flag,
        a.alertedAt ? fmtDateTime(a.alertedAt) : '', action, note, recorded, a.outcome, a.escalation], st, 1, 12, {
        8: INPUT, 9: INPUT, 10: msgStyle
      });
      return;
    }
    // Brand row: short cells, detail on hover. Messages (✗ / Queued / Now …) stay as full text.
    var late = eng_isDate(a.dueAt) && now > a.dueAt ? eng_shortSpan(now - a.dueAt) + ' late' : a.howLate;
    var isMsg = /^✗|^Queued|^Now /.test(syn_str(recorded));
    var rec = isMsg ? [recorded, ''] : splitInfo(recorded, 'Recorded via ');
    var esc = splitInfo(a.escalation, 'Reason: ');
    var outcome = syn_str(a.outcome) === 'Still open' ? '—' : a.outcome;
    var W0 = { bg: '#FFFFFF', align: 'center' };
    attLast = push([a.cycleId, a.employee, a.task, fmtDateTime(a.dueAt), late, a.status, a.flag ? '⚠' : '',
      a.alertedAt ? fmtDateTime(a.alertedAt) : '', action, note, rec[0], outcome, esc[0]], W0, 1, 12, {
      1: { bg: '#FFFFFF', bold: true, align: 'center' }, 2: { bg: '#FFFFFF', align: 'center' }, 5: statusCell(a.status),
      8: { bg: '#FFFFFF', align: 'center' }, 9: { bg: '#FFFFFF', align: 'center' },
      10: msgStyle ? { bg: '#FFFFFF', fg: SYN_STYLE.RED, bold: true } : { bg: '#FFFFFF', align: 'center' }
    }, { 6: a.flag ? 'Flag: ' + a.flag : '', 10: rec[1], 12: esc[1] });
  });
  if (brand) {
    // Empty: one centred line inside the framed table, so the section never looks bare.
    var attEnd = attLast;
    if (!vm.attention.length) {
      attEnd = push(['', 'Nothing needs attention right now.'], EMPTY, 1, 12);
      mergeRows.push('B' + attEnd + ':M' + attEnd);
    }
    boxes.push('B' + attTitle + ':M' + attEnd); // heading row inside the box
  } else if (!vm.attention.length) push(['', 'Nothing needs attention right now.'], NOTE, 1, 1);
  else boxes.push('B' + attHead + ':M' + attLast);

  // Daily Task Completion Tracking (B..F; brand: E..J, centred under the tiles, preview merged G:H)
  if (brand) gapRows.push(push([], {}, 0, -1));
  else push([], {}, 0, -1);
  var names = [];
  vm.daily.forEach(function (d) {
    var label = d.task + ' (' + d.employee + ')';
    if (names.indexOf(label) === -1) names.push(label);
  });
  var dayTitle = push(['', 'Daily Task Completion Tracking' + (brand ? '' : (names.length ? ' — ' + names.join(', ') : '') + ' · last 10 working days')],
    brand ? SECTION : TITLE, 1, brand ? 12 : 1, null, brand ? { 1: (names.length ? names.join(', ') + ' · ' : '') + 'last 10 working days' } : null);
  var dayHead, dayLast;
  if (brand) {
    // Heading spans only the table's width (E..J); details on hover. Simple list, one row per day per daily task.
    B.values[B.values.length - 1][1] = '';
    B.values[B.values.length - 1][4] = 'Daily Task Completion Tracking';
    B.notes[B.notes.length - 1][1] = '';
    B.notes[B.notes.length - 1][4] = (names.length ? names.join(', ') + ' · ' : '') + 'last 10 working days.';
    headRows.push('E' + dayTitle + ':J' + dayTitle);
    mergeRows.push('E' + dayTitle + ':J' + dayTitle);
    dayHead = dayLast = push(['', '', '', '', 'Date', 'Employee', 'Posted at', 'What they posted', 'State', 'Flag'], HEAD, 4, 9);
    vm.daily.forEach(function (d) {
      dayLast = push(['', '', '', '', fmtDate(d.date), d.employee, d.postedAt ? fmtTime(d.postedAt) : '—', d.preview || '—', d.state,
        d.flag ? '⚠' : ''], { bg: '#FFFFFF', align: 'center' }, 4, 9, { 5: { bg: '#FFFFFF', bold: true, align: 'center' }, 8: statusCell(d.state) },
        { 5: d.task, 9: d.flag ? 'Flag: ' + d.flag : '' });
    });
    if (!vm.daily.length) {
      dayLast = push(['', '', '', '', 'No daily task yet.'], EMPTY, 4, 9);
      mergeRows.push('E' + dayLast + ':J' + dayLast);
    }
    boxes.push('E' + dayTitle + ':J' + dayLast); // heading row inside the box
  } else {
    dayHead = push([''].concat(CONFIG.HEADERS.MGR_DAILY), HEAD, 1, 5);
    dayLast = dayHead;
    vm.daily.forEach(function (d) {
      dayLast = push(['', fmtDate(d.date), d.postedAt ? fmtTime(d.postedAt) : '—', d.preview || '—', d.state, d.flag],
        statusStyle(d.state), 1, 5);
    });
    if (!vm.daily.length) push(['', 'No daily task yet.'], NOTE, 1, 1);
    else boxes.push('B' + dayHead + ':F' + dayLast);
  }

  // One batch write for the whole area.
  var n = B.values.length, total = Math.max(n, mg.rows.length);
  if (sh.getMaxRows() < first + total - 1) sh.insertRowsAfter(sh.getMaxRows(), first + total - 1 - sh.getMaxRows());
  var area = sh.getRange(first, 1, total, W);
  // Brand merges headings/daily cells; undo last run's merges before writing (setValues into a merge fails).
  if (brand) sh.getRange(first, 1, sh.getMaxRows() - first + 1, W).breakApart();
  area.clearDataValidations();
  area.setBorder(false, false, false, false, false, false);
  if (total > n) sh.getRange(first + n, 1, total - n, W).clear();
  sh.getRange(first, 1, n, W)
    .setNumberFormat('@')
    .setValues(B.values)
    .setBackgrounds(B.bg)
    .setFontColors(B.fg)
    .setFontWeights(B.fw)
    .setFontStyles(B.fs)
    .setFontSizes(B.sz)
    .setHorizontalAlignments(B.al)
    .setWrapStrategies(B.wrap)
    .setVerticalAlignment('middle');
  sh.getRange(first, 1, n, W).setNotes(B.notes);
  if (total > n) sh.getRange(first + n, 1, total - n, W).clearNote();
  if (boxes.length) {
    sh.getRangeList(boxes).setBorder(true, true, true, true, true, true, brand ? '#DEDEDE' : SYN_STYLE.GRID, SpreadsheetApp.BorderStyle.SOLID);
    if (brand) sh.getRangeList(boxes).setBorder(true, true, true, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  }
  if (brand) {
    sh.getRange(first, 2, n, W - 1).setFontFamily('Montserrat');
    // Section heading + hint rows span B..M (centred); daily preview spans G:H; empty lines span the table.
    mergeRows.forEach(function (a1) { sh.getRange(a1).mergeAcross(); });
    // Section headings: an Allo-green line under each, across the whole page width.
    // Section heading rows sit inside their (complete) black box, on white, like the Summary box.
    sh.getRangeList(headRows).setBackground('#FFFFFF');
    sh.setFrozenRows(0); // no frozen-rows divider line across the dashboard
    // Every visible column the same width (12 x 135 = 1620 px): the tiles (E..J), the daily table
    // (E..J) and the title (C..L) all sit exactly in the middle of the B..M tables.
    sh.setColumnWidths(2, W - 1, 135);
    // Row heights: table rows 34 (two wrapped lines fit), headings 38, hints 24, section gaps 28
    // (same as row 5 above "Needs attention"), anything below the content back to normal.
    sh.setRowHeights(first, n, 34);
    if (total > n) sh.setRowHeights(first + n, total - n, 21);
    headRows.forEach(function (a1) { sh.setRowHeight(sh.getRange(a1).getRow(), 38); });
    hintRows.forEach(function (r) { sh.setRowHeight(r, 24); });
    gapRows.forEach(function (r) { sh.setRowHeight(r, 28); });
  }
  var count = attLast - attFirst + 1;
  var inputA1 = '';
  if (count > 0) {
    var rule = SpreadsheetApp.newDataValidation().requireValueInList(CONFIG.MANAGER_ACTIONS, true)
      .setAllowInvalid(false).setHelpText('Chased · Excused (needs a note) · Blocker').build();
    sh.getRange(attFirst, 9, count, 1).setDataValidation(rule);
    inputA1 = 'I' + attFirst + ':J' + attLast;
  }
  syn_openMgrInputs(sh, inputA1, inputKey);

  // Header + tiles
  var t = vm.tiles;
  if (brand && opts.drawTop) opts.drawTop(sh, now);
  else sh.getRange('B1').setValue((title || 'Action Overview') + '  ·  as of ' + fmtDateTime(now));
  var tileVals = [t.open, t.dueToday, t.overdue, t.awaiting, t.escalated, syn_pctText(t.onTimeAll)];
  var tileFg = [SYN_STYLE.INK, SYN_STYLE.INK, t.overdue ? SYN_STYLE.RED : SYN_STYLE.INK,
    t.awaiting ? SYN_STYLE.ORANGE : SYN_STYLE.INK, t.escalated ? SYN_STYLE.RED : SYN_STYLE.INK, SYN_STYLE.INK];
  if (!brand) {
    // Labels too, so a Sheet built before a label change shows the current text without a re-setup.
    sh.getRange(CONFIG.ROWS.MGR_TILES_LABELS, 2, 1, 6).setValues([CONFIG.HEADERS.MGR_TILES]);
    sh.getRange(CONFIG.ROWS.MGR_TILES_VALUES, 2, 1, 6).setValues([tileVals]).setFontColors([tileFg]);
    return;
  }
  // Brand: the compact 6-tile block (one equal-width column per tile) in the middle of the page (E..J):
  // light-grey card fill, Allo-green accent on top, light dividers, dark frame like the tables below.
  var R1 = CONFIG.ROWS.MGR_TILES_LABELS, R2 = CONFIG.ROWS.MGR_TILES_VALUES, T0 = 5;
  var BS = SpreadsheetApp.BorderStyle;
  // Reset only the tile rows (R1..R2): row 5's bottom edge is the top of the Needs-attention box.
  sh.getRange(R1, 2, 3, 12).breakApart();
  sh.getRange(R1, 2, 2, 12).clearContent().setBackground('#FFFFFF').setBorder(false, false, false, false, false, false);
  sh.getRange(R1 + 2, 2, 1, 12).clearContent().setBackground('#FFFFFF');
  if (opts.drawSummaryHead) opts.drawSummaryHead(sh, R1 - 1, T0);
  tileFg = ['#333333', t.dueToday ? '#D2861A' : '#333333', t.overdue ? '#DA3F3F' : '#333333',
    t.awaiting ? '#D2861A' : '#333333', t.escalated ? '#DA3F3F' : '#333333',
    t.onTimeAll === null || t.onTimeAll === undefined ? '#777777' :
      t.onTimeAll >= 0.9 ? '#3A8735' : t.onTimeAll >= 0.7 ? '#D2861A' : '#DA3F3F'];
  var tiles = sh.getRange(R1, T0, 2, 6);
  tiles.setNumberFormat('@').setBackground('#F7F8FA').setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setFontFamily('Montserrat').setWrap(true);
  sh.getRange(R1, T0, 1, 6).setValues([CONFIG.HEADERS.MGR_TILES]).setFontColor('#777777').setFontSize(9)
    .setFontWeight('bold');
  sh.getRange(R2, T0, 1, 6).setValues([tileVals.map(function (v) { return v === null || v === undefined ? '' : String(v); })]).setFontColors([tileFg]).setFontSize(22).setFontWeight('bold');
  tiles.setBorder(true, true, true, true, true, false, '#DEDEDE', BS.SOLID);
  // Summary box = heading (row 2, drawn by drawTop) + tiles, one complete black frame like the other boxes.
  sh.getRange(R1 - 1, T0, 3, 6).setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_MEDIUM);
  sh.setRowHeight(R1, 34);
  sh.setRowHeight(R2, 54);
  sh.setRowHeight(5, 28);
  // One big black frame round the whole dashboard (title to the last table row + a bottom margin row).
  var lastRow = first + n;
  sh.getRange(1, 2, lastRow, W - 1).setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_THICK);
}

/**
 * Manager View in the manager's own file (Allo dashboard). Layout, all columns B..M = 135 px:
 *   rows 1-2  title box: logo B1, "Manager View" C1:L1, "Updated …" B2:M2 (boxed like the tables)
 *   rows 3-5  small gap
 *   row 6..   "Needs attention" box (heading row + green header + one row per item), full width B..M.
 *             Columns stay A Cycle ID / I Action (dropdown) / J Note / K recorded-or-queued, so edits work.
 *   gap row
 *   then side by side, same style: "Summary" box B..G (heading, green labels, big numbers) and
 *   "Daily Task Completion Tracking" box I..M (heading, green header, one row per day per daily task).
 *   One thick black frame round everything. Every box: heading row, green header band, white rows,
 *   light inner lines, black outer border.
 */
function syn_drawMgrBrand(sh, vm, now, messages, inputKey, actionChanged, opts) {
  // Starts two rows higher than the main layout: heading row 4, header row 5, items from row 6
  // (edt_managerEdit reads the manager's own file from row 6 = CONFIG.ROWS.MGR_SUMMARY_HEADER).
  var W = 13, first = CONFIG.ROWS.MGR_SUMMARY_HEADER - 2, BS = SpreadsheetApp.BorderStyle;
  var GREEN = '#A6CE39', DARK = '#222222', INK = '#333333', MUTED = '#777777', GRID = '#DEDEDE', FONT = 'Montserrat';
  var STATUS = {
    'Escalated': ['#DA3F3F', '#FFFFFF'], 'Overdue': ['#FBEAEA', '#DA3F3F'], 'Manager alerted': ['#FBEAEA', '#DA3F3F'],
    'Due today': ['#FAECD7', '#D2861A'], 'Done ✓': ['#D1ECCF', '#3A8735'], 'Done late': ['#EEF5DC', '#5E7F12'],
    'Missed': ['#FBEAEA', '#DA3F3F'], 'Excused': ['#EEF1F6', '#5F6B7A'], 'Upcoming': ['#F4F4F4', '#777777']
  };
  var RO = !!(opts && opts.readOnly);
  var mg = syn_readMgrSheet(sh), typed = {};
  if (!RO) mg.rows.forEach(function (r) { var id = syn_str(r[0]); if (id) typed[id] = [r[8], r[9], r[10]]; });

  // Grid model for the batch area (from row `first`): values + per-cell style.
  var R = [];
  var row = function () {
    var o = { v: [], bg: [], fg: [], fw: [], sz: [], al: [], it: [], nt: [] };
    for (var c = 0; c < W; c++) { o.v.push(''); o.bg.push('#FFFFFF'); o.fg.push(INK); o.fw.push('normal'); o.sz.push(10); o.al.push('center'); o.it.push('normal'); o.nt.push(''); }
    R.push(o);
    return R.length - 1;
  };
  var set = function (r, c, v, st, note) {
    st = st || {};
    R[r].v[c] = core_safeText(v === null || v === undefined ? '' : v);
    if (st.bg) R[r].bg[c] = st.bg;
    if (st.fg) R[r].fg[c] = st.fg;
    if (st.bold) R[r].fw[c] = 'bold';
    if (st.size) R[r].sz[c] = st.size;
    if (st.italic) R[r].it[c] = 'italic';
    if (note) R[r].nt[c] = note;
  };
  var head = function (r, c0, c1) { for (var c = c0; c <= c1; c++) { R[r].bg[c] = GREEN; R[r].fg[c] = DARK; R[r].fw[c] = 'bold'; R[r].sz[c] = 11; } };
  var split = function (text, lead) {
    text = syn_str(text);
    if (!text) return ['', ''];
    var i = text.indexOf(' · ');
    return i === -1 ? [text, ''] : [text.slice(0, i) + ' ⓘ', (lead || '') + text.slice(i + 3)];
  };
  var merges = [], boxes = [], headings = [];
  var HEAD_NOTE = 'Late and not resolved yet. Done or Excused items drop off at the next check; others 14 days after the alert.\n\nPick an Action ▾ by 12:00 the next working day: ' +
    'Chased = spoken to them · Excused = not needed this time (write the reason in Note; closes the cycle) · ' +
    'Blocker = needs leadership (escalates at the next check on a working day).';

  // ---- Needs attention (full width B..M)
  var aT = row();
  set(aT, 1, 'Pending Manager Actions', { bold: true, size: 14 });
  merges.push([aT, 1, 12]); headings.push(aT);
  var aH = row();
  CONFIG.HEADERS.MGR_ATTENTION.slice(1).forEach(function (h, i) { set(aH, i + 1, RO && h === 'Action ▾' ? 'Action' : h); });
  head(aH, 1, 12);
  var aFirst = aH + 1, aLast = aH;
  vm.attention.forEach(function (a) {
    var t = typed[a.cycleId], action = a.action, note = a.note, msg = messages[a.cycleId] || '';
    var queued = t && !msg && actionChanged.indexOf(a.cycleId) === -1 && syn_str(t[2]).indexOf('Queued') === 0 &&
      (syn_str(t[0]) !== (a.action || '') || syn_str(t[1]) !== (a.note || ''));
    if (t && syn_str(t[0]) && (/^✗/.test(msg) || queued)) { action = t[0]; note = t[1]; }
    else if (t && !a.action && syn_str(t[1])) note = t[1];
    var recorded = queued ? t[2] : msg && (/^✗|^Now /.test(msg) || !a.actionRecorded) ? msg : a.actionRecorded;
    var isMsg = /^✗|^Queued|^Now /.test(syn_str(recorded));
    var rec = isMsg ? [recorded, ''] : split(recorded, 'Recorded via ');
    var esc = split(a.escalation, 'Reason: ');
    var late = eng_isDate(a.dueAt) && now > a.dueAt ? eng_shortSpan(now - a.dueAt) + ' late' : a.howLate;
    var sc = STATUS[a.status] || ['#FFFFFF', INK];
    var r = row();
    set(r, 0, a.cycleId);
    set(r, 1, a.employee, { bold: true });
    set(r, 2, a.task);
    set(r, 3, fmtDateTime(a.dueAt));
    set(r, 4, late);
    set(r, 5, a.status, { bg: sc[0], fg: sc[1], bold: true });
    set(r, 6, a.flag ? '⚠' : '', null, a.flag ? 'Flag: ' + a.flag : '');
    set(r, 7, a.alertedAt ? fmtDateTime(a.alertedAt) : '');
    set(r, 8, action, RO ? null : { bg: '#FFFFFF' });
    set(r, 9, note, RO ? null : { bg: '#FFFFFF' });
    set(r, 10, rec[0], /^✗/.test(msg) ? { fg: SYN_STYLE.RED, bold: true } : null, rec[1]);
    set(r, 11, syn_str(a.outcome) === 'Still open' ? '—' : a.outcome);
    set(r, 12, esc[0], null, esc[1]);
    aLast = r;
  });
  var aEnd = aLast;
  if (!vm.attention.length) {
    aEnd = row();
    set(aEnd, 1, 'Nothing needs attention right now.', { fg: MUTED, italic: true });
    merges.push([aEnd, 1, 12]);
  }
  boxes.push([aT, 1, aEnd, 12]);

  // ---- gap, then Summary (B..G) and Daily (I..M) side by side
  var gap = row();
  var daily = vm.daily;
  var height = Math.max(3, 2 + Math.max(1, daily.length));
  var top = R.length;
  for (var k = 0; k < height; k++) row();
  // Summary
  var t = vm.tiles;
  set(top, 1, 'Today at a Glance', { bold: true, size: 14 });
  merges.push([top, 1, 6]); headings.push(top);
  CONFIG.HEADERS.MGR_TILES.forEach(function (h, i) { set(top + 1, i + 1, h); });
  head(top + 1, 1, 6);
  var pct = t.onTimeAll;
  var vals = [t.open, t.dueToday, t.overdue, t.awaiting, t.escalated, syn_pctText(pct)];
  var cols = [INK, t.dueToday ? '#D2861A' : INK, t.overdue ? '#DA3F3F' : INK, t.awaiting ? '#D2861A' : INK,
    t.escalated ? '#DA3F3F' : INK, pct === null || pct === undefined ? MUTED : pct >= 0.9 ? '#3A8735' : pct >= 0.7 ? '#D2861A' : '#DA3F3F'];
  vals.forEach(function (v, i) { set(top + 2, i + 1, String(v), { fg: cols[i], bold: true, size: 22 }); });
  boxes.push([top, 1, top + 2, 6]);
  // Daily (5 columns: Date · Employee · Posted at · What they posted · State; ⚠ flag in State + hover)
  var names = [];
  daily.forEach(function (d) { var l = d.task + ' (' + d.employee + ')'; if (names.indexOf(l) === -1) names.push(l); });
  set(top, 8, 'Daily Task Completion Tracking', { bold: true, size: 14 });
  merges.push([top, 8, 12]); headings.push(top);
  ['Date', 'Employee', 'Posted at', 'What they posted', 'State'].forEach(function (h, i) { set(top + 1, 8 + i, h); });
  head(top + 1, 8, 12);
  var dEnd = top + 1;
  daily.forEach(function (d, i) {
    var r = top + 2 + i, sc = STATUS[d.state] || ['#FFFFFF', INK];
    set(r, 8, fmtDate(d.date));
    set(r, 9, d.employee, { bold: true }, d.task);
    set(r, 10, d.postedAt ? fmtTime(d.postedAt) : '—');
    set(r, 11, d.preview || '—');
    set(r, 12, d.state + (d.flag ? '  ⚠' : ''), { bg: sc[0], fg: sc[1], bold: true }, d.flag ? 'Flag: ' + d.flag : '');
    dEnd = r;
  });
  if (!daily.length) {
    dEnd = top + 2;
    set(dEnd, 8, 'No daily task yet.', { fg: MUTED, italic: true });
    merges.push([dEnd, 8, 12]);
  }
  boxes.push([top, 8, dEnd, 12]);
  var margin = row(); // bottom margin inside the big frame

  // ---- write everything in one batch
  var n = R.length, total = Math.max(n, mg.rows.length, sh.getMaxRows() - first + 1);
  var maxR = sh.getMaxRows();
  sh.getRange(1, 1, maxR, sh.getMaxColumns()).breakApart(); // all columns: rows 2-3 are merged A..N
  sh.setFrozenRows(0);
  var area = sh.getRange(first, 1, maxR - first + 1, W);
  area.clearDataValidations().clearNote().setBorder(false, false, false, false, false, false);
  sh.getRange(first, 1, maxR - first + 1, W).clearContent().setBackground(null);
  var pick = function (k) { return R.map(function (o) { return o[k]; }); };
  sh.getRange(first, 1, n, W).setNumberFormat('@').setValues(pick('v')).setBackgrounds(pick('bg')).setFontColors(pick('fg'))
    .setFontWeights(pick('fw')).setFontSizes(pick('sz')).setHorizontalAlignments(pick('al')).setFontStyles(pick('it'))
    .setNotes(pick('nt')).setFontFamily(FONT).setVerticalAlignment('middle').setWrap(true);
  merges.forEach(function (m) { sh.getRange(first + m[0], m[1] + 1, 1, m[2] - m[1] + 1).merge(); });
  var A1 = function (b) { return sh.getRange(first + b[0], b[1] + 1, b[2] - b[0] + 1, b[3] - b[1] + 1); };
  boxes.forEach(function (b) {
    A1(b).setBorder(true, true, true, true, true, true, GRID, BS.SOLID);
    A1(b).setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_MEDIUM);
  });
  // Row heights: headings 38, table rows 34, gaps 24.
  sh.setRowHeights(first, n, 26);
  headings.forEach(function (r) { sh.setRowHeight(first + r, 34); });
  [aH, top + 1].forEach(function (r) { sh.setRowHeight(first + r, 30); }); // green header bands
  sh.setRowHeight(first + gap, 24);
  sh.setRowHeight(first + margin, 16);
  sh.getRange(first + top + 2, 2, 1, 6).getRow(); // (summary numbers row keeps 34 px; size 22 fits)
  sh.setRowHeight(first + top + 2, 44); // Summary numbers
  if (maxR > first + n) sh.setRowHeights(first + n, maxR - first - n + 1, 21);

  // Action dropdown + only Action/Note of the item rows open for typing.
  var inputA1 = '';
  var count = aLast - aFirst + 1;
  if (!RO && vm.attention.length && count > 0) {
    var rule = SpreadsheetApp.newDataValidation().requireValueInList(CONFIG.MANAGER_ACTIONS, true)
      .setAllowInvalid(false).setHelpText('Chased · Excused (needs a note) · Blocker').build();
    sh.getRange(first + aFirst, 9, count, 1).setDataValidation(rule);
    inputA1 = 'I' + (first + aFirst) + ':J' + (first + aLast);
  }
  syn_openMgrInputs(sh, inputA1, inputKey);

  // ---- margins: column A (holds the Cycle IDs, so text is invisible) and a new column N, both narrow.
  if (sh.getMaxColumns() < W + 1) sh.insertColumnsAfter(sh.getMaxColumns(), W + 1 - sh.getMaxColumns());
  sh.showColumns(1);
  sh.setColumnWidth(1, 24);
  sh.setColumnWidth(W + 1, 24);
  sh.getRange(1, 1, 3, W + 1).breakApart(); // logo A1:B1, Updated A2:N2, gap A3:N3 are redone below
  sh.getRange(1, 1, sh.getMaxRows(), 1).setFontColor('#FFFFFF').setFontSize(1).setBackground('#FFFFFF')
    .setBorder(false, false, false, false, false, false);
  sh.getRange(1, W + 1, sh.getMaxRows(), 1).clearContent().setBackground('#FFFFFF').setBorder(false, false, false, false, false, false);
  // ---- top: title box (rows 1-2), one gap row (3); rows 4-5 hidden
  // Clear rows 1-3 fully, rows 4-5 (hidden) content only: row 5's bottom edge is the top of the Needs-attention box.
  // Rows 1-2 fully reset; row 3 content only (its bottom edge is the top of the Needs-attention box).
  sh.getRange(1, 2, 2, W - 1).clearContent().clearNote().setBackground('#FFFFFF').setBorder(false, false, false, false, false, false);
  sh.getRange(3, 1, 1, W + 1).clearContent().clearNote().setBackground('#FFFFFF');
  if (opts.drawTop) opts.drawTop(sh, now);
  sh.getRange(3, 1, 1, W + 1).merge(); // one spacing row across the whole width
  sh.getRange(2, 1, 1, W + 1).setBorder(null, null, true, null, null, null, '#BDBDBD', BS.SOLID_THICK); // grey line under the heading
  sh.showRows(1, sh.getMaxRows()); // nothing hidden
  sh.setRowHeight(3, 18);
  sh.setColumnWidths(2, W - 1, 135);
  // Boxes touching column A / N edges would merge into the frame: they sit in B..M, margins A and N stay blank.
  // One thick black frame round the whole dashboard (A..N).
  sh.getRange(1, 1, first + n - 1, W + 1).setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_THICK);
  boxes.forEach(function (b) { A1(b).setBorder(true, true, true, true, null, null, '#000000', BS.SOLID_MEDIUM); }); // keep every box closed
  // Thin black line under every green header band (like the line under Team Overview's header).
  sh.getRange(first + aH, 2, 1, 12).setBorder(null, null, true, null, null, null, '#000000', BS.SOLID);
  sh.getRange(first + top + 1, 2, 1, 6).setBorder(null, null, true, null, null, null, '#000000', BS.SOLID);
  sh.getRange(first + top + 1, 9, 1, 5).setBorder(null, null, true, null, null, null, '#000000', BS.SOLID);
}

/**
 * Only the given cells stay editable for non-owners (Action/Note on a Manager View, Proof on a
 * personal My Tasks). key: Script Property remembering the last range, so nothing is rewritten
 * when it did not change.
 */
function syn_openMgrInputs(sh, a1, key) {
  key = key || SYN_PROPS.MGR_INPUT;
  var props = syn_props();
  if ((props.getProperty(key) || '') === a1) return;
  var p = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0];
  if (!p) return;
  p.setUnprotectedRanges(a1 ? [sh.getRange(a1)] : []);
  props.setProperty(key, a1);
}

/** Task Master I:J read-outs (Next due, Last completed), one write. */
function syn_renderTaskMaster(state, vm, now, ctx) {
  var sh = ctx.sheets[CONFIG.TABS.TASKS];
  var first = CONFIG.ROWS.TASKS_DATA, last = sh.getLastRow();
  if (last < first) return;
  var employees = (state.team || []).filter(function (p) { return p.role === 'Employee'; })
    .map(function (p) { return p.name; });
  var out = [];
  for (var i = first; i <= last; i++) out.push(['', '']);
  state.tasks.forEach(function (t) {
    if (!t.row || t.row < first || t.row > last) return;
    var m = vm.taskMaster[t.id] || {};
    out[t.row - first] = [syn_taskNextDue(t, m, employees), m.lastCompleted ? fmtDateTime(m.lastCompleted) : '—'];
  });
  sh.getRange(first, CONFIG.ROWS.TASKS_COL0 + 8, out.length, 2).setValues(out);
}

/** "Tue 8 Dec, 17:00", or what is missing / "Inactive". */
function syn_taskNextDue(t, m, employees) {
  var missing = [];
  if (!t.id) missing.push('Task ID (added automatically)');
  if (!t.employee) missing.push('Assigned to');
  else if (employees.indexOf(t.employee) === -1) missing.push('Assigned to (not in Settings → Team)');
  if (!eng_parseFrequency(t.frequency)) missing.push('Frequency');
  if (!t.startDate) missing.push('Start date');
  if (missing.length) return 'Needs: ' + missing.join(', ');
  if (!eng_parseActive(t.active)) return 'Inactive';
  return m.nextDue ? fmtDateTime(m.nextDue) : '—';
}

/** Owner's Action Center top: same as the manager's, plus "owner view · read-only". */
function syn_ownerMgrTop(sh, now) {
  per_mgrTop(sh, now);
  sh.getRange(1, 3).setValue('Action Overview');
  sh.getRange(2, 1).setValue('Read-only  ·  Updated ' + fmtDateTime(now));
  sh.getRange('A1').setNote('Owner view of the manager\'s Action Center. Read-only: the manager picks Chased / Excused / ' +
    'Blocker in his own file or from the "Record action" email button; it shows here at the next check.');
}

/** Start Here live status line, one short line in B5 (real clock, not the simulated one). */
function syn_renderStatus(ctx) {
  var now = new Date();
  var p = syn_props().getProperties();
  var last = Number(p[SYN_PROPS.LAST_TIMER]) || 0;
  var errors = syn_countErrors(ctx, now);
  var running = last && now.getTime() - last < 25 * 60000;
  var parts = [];
  if (!last) parts.push('Automation starting — first check within 10 min');
  else parts.push(running ? '✓ Automation running · last check ' + syn_when(new Date(last), now)
    : '⚠ Automation paused · last check ' + syn_when(new Date(last), now));
  parts.push(syn_testsSummary(ctx.sheets[CONFIG.TABS.START]));
  if (errors) parts.push(errors + (errors === 1 ? ' error' : ' errors') + ' (see Log)');
  var good = running && !errors;
  ctx.sheets[CONFIG.TABS.START].getRange(CONFIG.SH.LIVE)
    .setValue(parts.join(' · '))
    .setBackground(good ? '#D1ECCF' : '#FAECD7')
    .setFontColor(good ? '#3A8735' : '#D2861A');
}

/** "Tests 16/16 PASS" from the Result column of the Start Here test table, or "Tests: not run yet". */
function syn_testsSummary(sh) {
  var col = CONFIG.SH.TEST_FIRST_COL + CONFIG.HEADERS.START_TESTS.indexOf('Result');
  var vals = sh.getRange(CONFIG.SH.TEST_FIRST_ROW, col, 20, 1).getValues();
  var pass = 0, total = 0;
  vals.forEach(function (r) {
    if (r[0] === 'PASS' || r[0] === 'FAIL') total++;
    if (r[0] === 'PASS') pass++;
  });
  return total ? 'Tests ' + pass + '/' + total + ' PASS' : 'Tests: not run yet';
}

function syn_when(d, now) {
  return fmtYmd(d) === fmtYmd(now) ? fmtTime(d) + ' today' : fmtDateTime(d);
}

/** When the code changed (SYN_CODE_VERSION differs from the stored one), store now as the error cutoff. */
function syn_errorsSince(now) {
  var props = syn_props();
  var since = Number(props.getProperty(SYN_PROPS.ERRORS_SINCE)) || 0;
  if (props.getProperty(SYN_PROPS.CODE_VERSION) !== SYN_CODE_VERSION || !since) {
    since = now.getTime();
    var set = {};
    set[SYN_PROPS.CODE_VERSION] = SYN_CODE_VERSION;
    set[SYN_PROPS.ERRORS_SINCE] = String(since);
    props.setProperties(set);
  }
  return since;
}

/** ERROR lines in the Log since the last code update (the Log is newest-first). */
function syn_countErrors(ctx, now) {
  var sh = ctx.sheets[CONFIG.TABS.LOG];
  var from = syn_errorsSince(now), count = 0;
  var first = CONFIG.ROWS.LOG_DATA, n = Math.min(500, sh.getLastRow() - first + 1);
  if (n <= 0) return 0;
  var vals = sh.getRange(first, CONFIG.ROWS.SYS_COL0, n, 3).getValues();
  for (var i = 0; i < vals.length; i++) {
    var t = vals[i][0];
    if (eng_isDate(t) && t.getTime() < from) break;
    if (vals[i][2] === 'ERROR') count++;
  }
  return count;
}

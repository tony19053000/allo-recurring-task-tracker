/**
 * Tests.gs — the 16 built-in tests (ARCHITECTURE.md §9). Please don't edit — use the
 * Start Here checkboxes.
 *
 * Every test builds its own in-memory state on a fixed calendar (Mon 7 Dec 2026 onwards,
 * Fri 25 Dec a holiday, Mon–Sat working), steps a simulated clock and calls the same Engine
 * functions the live system uses. Live tasks and Cycle History are never read or written.
 * Mirrors tests/run.js (the offline harness) scenario by scenario.
 */

// ---------------------------------------------------------------- entry point

/**
 * Runs all tests, writes the table to Start Here (one write), logs one TEST_RESULT line and
 * sends the two [TEST] digests (T4 manager, T6 leadership) to reviewerEmail (or the owner).
 * Returns {passed, total, rows, message}.
 */
function tst_runAllTests(reviewerEmail) {
  var started = Date.now();
  var to = String(reviewerEmail || '').trim() || tst_ownerEmail();
  var live = null;
  try { live = loadSettings().settings; } catch (err) { live = null; }

  // Show the run is happening: every Result cell says "Running…" until the fresh results are written.
  try {
    var shR = getSheet(CONFIG.TABS.START), H0 = CONFIG.HEADERS.START_TESTS;
    shR.getRange(CONFIG.SH.TEST_FIRST_ROW, CONFIG.SH.TEST_FIRST_COL + H0.indexOf('Result'), TST_DEFS.length, 1)
      .setValues(TST_DEFS.map(function () { return ['Running…']; })).setBackground('#F1F3F4');
    SpreadsheetApp.flush();
  } catch (err) { /* cosmetic only */ }
  var results = TST_DEFS.map(function (def) { return tst_runOne(def, to, live); });
  var mail = tst_sendTestEmails(results, to, live);

  var passed = results.filter(function (r) { return r.pass; }).length;
  var stamp = tst_stamp(new Date());
  // Evidence cell stays short; the full evidence goes in a note on the Result cell.
  var rows = results.map(function (r) {
    var short = (r.pass ? '✓ ' : '✗ ') + r.counts + ' checks' + (r.mail ? ' · ' + r.mail : '');
    return [r.id, r.name, r.ref, r.what, r.expected, r.pass ? 'PASS' : 'FAIL', short, stamp];
  });
  tst_writeTable(rows, results.map(function (r) { return r.evidence; }));
  // Refresh the one-line status (it carries the test result); the next check redraws it anyway.
  try {
    var shSheets = {};
    shSheets[CONFIG.TABS.START] = getSheet(CONFIG.TABS.START);
    shSheets[CONFIG.TABS.LOG] = getSheet(CONFIG.TABS.LOG);
    syn_renderStatus({ sheets: shSheets });
  } catch (err) { /* status line waits for the next check */ }

  var secs = ((Date.now() - started) / 1000).toFixed(1);
  var message = 'Tests: ' + passed + '/' + results.length + ' PASS in ' + secs + ' s · ' + mail.summary;
  var failed = results.filter(function (r) { return !r.pass; }).map(function (r) { return r.id; });
  log_add('TEST_RESULT', '', '', message + (failed.length ? ' · failed: ' + failed.join(', ') : ''));
  log_flush();
  return { passed: passed, total: results.length, rows: rows, message: message };
}

/** Runs one test definition with its own checker; never throws. */
function tst_runOne(def, to, live) {
  var t = tst_checker();
  var extra = null;
  try {
    extra = def.fn(t, { to: to, live: live }) || null;
  } catch (err) {
    t.error = err;
  }
  var failed = t.checks.filter(function (c) { return !c.pass; });
  var pass = !t.error && t.checks.length > 0 && failed.length === 0;
  var evidence = t.notes.join(' · ');
  if (t.error) evidence = '✗ Error: ' + String(t.error && t.error.message || t.error) + (evidence ? ' · ' + evidence : '');
  if (failed.length) {
    evidence = failed.slice(0, 3).map(function (c) {
      return '✗ ' + c.label + ' (expected ' + c.exp + ', got ' + c.act + ')';
    }).join(' · ') + (evidence ? ' · ' + evidence : '');
  }
  var counts = (t.checks.length - failed.length) + '/' + t.checks.length;
  evidence += ' [' + counts + ' checks]';
  return {
    id: def.id, name: def.name, ref: def.ref, what: def.what, expected: def.expected,
    pass: pass, counts: counts, evidence: evidence, email: extra && extra.email ? extra.email : null
  };
}

// ---------------------------------------------------------------- test emails

/**
 * Sends T4's manager digest and T6's leadership digest as [TEST] emails and saves their
 * cycles to TEST_SNAPSHOT so the button works. Adds a line to each test's evidence.
 */
function tst_sendTestEmails(results, to, live) {
  var withMail = results.filter(function (r) { return r.email; });
  if (!withMail.length) return { summary: 'no test emails (T4/T6 produced none)' };
  var add = function (line) { withMail.forEach(function (r) { r.evidence = line + ' · ' + r.evidence; }); };
  if (!to) {
    add('Email skipped: no reviewer email and owner unknown');
    return { summary: 'test emails skipped (no address)' };
  }

  var opts0 = live || withMail[0].email.state.settings;
  var reserve = Number(opts0.quotaReserve) || 0;
  var quota = null;
  try { quota = MailApp.getRemainingDailyQuota(); } catch (err) { quota = null; }
  if (quota !== null && quota < withMail.length + reserve) {
    add('Email skipped: Google daily email allowance too low (' + quota + ' left)');
    return { summary: 'test emails skipped — daily email allowance low (' + quota + ' left)' };
  }

  // Save first, so the button works the moment the email lands.
  var cycles = [];
  withMail.forEach(function (r) {
    r.email.email.cycles.forEach(function (c) {
      if (!cycles.some(function (x) { return x.cycleId === c.cycleId; })) cycles.push(tst_plainCycle(c));
    });
  });
  web_saveSnapshot(cycles, { simNow: withMail[withMail.length - 1].email.now, reviewer: to });

  var sent = 0, logged = 0;
  withMail.forEach(function (r) {
    var e = r.email;
    var settings = live || e.state.settings;
    var res = alr_sendEmails(e.state, [e.email], { test: true, toOverride: to, now: e.now, settings: settings });
    var noButton = alr_webAppUrl(settings) ? '' : ' (no Web app URL in Settings yet, so no button)';
    var line;
    if (res.sent) { sent++; r.mail = 'email sent'; line = 'Real [TEST] email sent to ' + to + noButton; }
    else if (res.logged) { logged++; r.mail = 'email in Log'; line = 'Email mode is "Log only" — test email written to the Log'; }
    else if (res.deferred) line = 'Email deferred: daily allowance low';
    else line = 'Email failed: ' + ((res.results[0] || {}).error || 'unknown error');
    r.evidence = line + ' · ' + r.evidence;
  });
  var summary = sent ? sent + ' test email' + (sent === 1 ? '' : 's') + ' sent to ' + to
    : logged ? 'test emails written to the Log (Email mode = Log only)' : 'test emails not sent (see T4/T6)';
  return { summary: summary };
}

/** A cycle with only the stored fields (no references), for the snapshot. */
function tst_plainCycle(c) {
  var o = {};
  ENGINE_CYCLE_FIELDS.forEach(function (f) { o[f[1]] = c[f[1]] === undefined ? '' : c[f[1]]; });
  return o;
}

function tst_ownerEmail() {
  var e = '';
  try { e = PropertiesService.getScriptProperties().getProperty('OWNER_EMAIL') || ''; } catch (err) { e = ''; }
  if (!e) {
    try { e = Session.getEffectiveUser().getEmail() || ''; } catch (err2) { e = ''; }
  }
  return e;
}

// ---------------------------------------------------------------- Start Here table

/**
 * One write for the values, one for the notes (full evidence on the Result cell, shown on
 * hover), plus one call each for the PASS/FAIL colours.
 */
function tst_writeTable(rows, notes) {
  var sh = getSheet(CONFIG.TABS.START);
  var r0 = CONFIG.SH.TEST_FIRST_ROW, c0 = CONFIG.SH.TEST_FIRST_COL;
  var width = CONFIG.HEADERS.START_TESTS.length;
  sh.getRange(r0, c0, rows.length, width).setValues(rows.map(function (r) { return r.map(core_safeCell); }));
  var resCol = c0 + CONFIG.HEADERS.START_TESTS.indexOf('Result');
  var res = sh.getRange(r0, resCol, rows.length, 1);
  res.setNotes(rows.map(function (r, i) { return [notes && notes[i] ? 'Evidence: ' + notes[i] : '']; }));
  var passes = rows.map(function (r) { return r[5] === 'PASS'; });
  res.setBackgrounds(passes.map(function (p) { return [p ? '#D1ECCF' : '#FBEAEA']; }));
  res.setFontColors(passes.map(function (p) { return [p ? '#3A8735' : '#DA3F3F']; }));
  res.setFontWeights(passes.map(function () { return ['bold']; }));
  sh.autoResizeRows(r0, rows.length);
}

/**
 * Style pass (set_buildStartHere): rewrites the fixed columns (# .. Expected) from TST_DEFS
 * so new texts show before anyone reruns the tests, and shortens an old long Evidence cell
 * (its full text moves to a note on the Result cell). One read, one write, one notes write.
 */
function tst_refreshStartTable(sh) {
  var r0 = CONFIG.SH.TEST_FIRST_ROW, c0 = CONFIG.SH.TEST_FIRST_COL, n = TST_DEFS.length;
  var H = CONFIG.HEADERS.START_TESTS, resI = H.indexOf('Result'), evI = H.indexOf('Evidence');
  var range = sh.getRange(r0, c0, n, H.length);
  var v = range.getValues();
  var resRange = sh.getRange(r0, c0 + resI, n, 1), notes = resRange.getNotes();
  TST_DEFS.forEach(function (d, i) {
    v[i][0] = d.id; v[i][1] = d.name; v[i][2] = d.ref; v[i][3] = d.what; v[i][4] = d.expected;
    var ev = String(v[i][evI] || '');
    if (!ev || /^(✓|✗)/.test(ev) || (/^Live click ✓/.test(ev) && ev.length <= 60)) return; // already short
    var live = ev.match(/^Live click ✓[^·]*·\s*/);
    var m = ev.match(/\[(\d+\/\d+) checks\]\s*$/);
    var res = String(v[i][resI] || '');
    v[i][evI] = (live ? live[0] : '') + (res === 'PASS' ? '✓ ' : res === 'FAIL' ? '✗ ' : '') + (m ? m[1] + ' checks' : '');
    if (!notes[i][0]) notes[i][0] = 'Evidence: ' + ev.replace(/^Live click ✓[^·]*·\s*/, '');
  });
  range.setValues(v.map(function (r) { return r.map(core_safeCell); }));
  resRange.setNotes(notes);
  sh.getRange(r0, c0, n, H.length).setWrap(true).setVerticalAlignment('middle');
  sh.autoResizeRows(r0, n);
}

function tst_stamp(d) {
  return Utilities.formatDate(d, CONFIG.TZ, 'EEE d MMM, HH:mm');
}

// ---------------------------------------------------------------- checker + helpers

function tst_checker() {
  return {
    checks: [], notes: [], error: null,
    ok: function (label, cond, exp, act) {
      this.checks.push({ label: label, pass: !!cond, exp: String(exp), act: tst_short(act) });
    },
    eq: function (label, act, exp) {
      this.checks.push({ label: label, pass: tst_same(act, exp), exp: tst_fmt(exp), act: tst_fmt(act) });
    },
    has: function (label, arr, s) {
      var hit = (arr || []).some(function (x) { return String(x).toLowerCase().indexOf(String(s).toLowerCase()) !== -1; });
      this.checks.push({ label: label, pass: hit, exp: 'contains "' + s + '"', act: tst_short(arr) });
    },
    note: function (s) { this.notes.push(s); }
  };
}

function tst_same(a, b) {
  if (eng_isDate(a) && eng_isDate(b)) return a.getTime() === b.getTime();
  return String(a) === String(b);
}

/** 'Mon 7 Dec 17:00' for dates, plain text otherwise. */
function tst_fmt(d) {
  if (d === null || d === undefined) return 'null';
  return eng_isDate(d) ? eng_fmtDate(d) + ' ' + eng_fmtTime(d) : String(d);
}

function tst_short(v) {
  var s;
  try { s = typeof v === 'string' ? v : JSON.stringify(v); } catch (err) { s = String(v); }
  s = String(s);
  return s.length > 80 ? s.slice(0, 77) + '…' : s;
}

/** Local date (script time zone). Month is 1-based. */
function tst_D(m, d, h, mi, y) {
  return new Date(y || 2026, m - 1, d, h || 0, mi || 0, 0, 0);
}

function tst_cid(taskId, m, d) {
  return taskId + '_' + eng_ymd(tst_D(m, d));
}

function tst_cyc(st, id) {
  return eng_findCycle(st, id);
}

function tst_cycsOf(st, taskId) {
  return st.cycles.filter(function (c) { return c.taskId === taskId; });
}

function tst_evs(st, name, cycleId) {
  return st.events.filter(function (e) { return e.event === name && (!cycleId || e.cycleId === cycleId); });
}

function tst_ids(email) {
  return (email.cycles || []).map(function (c) { return c.cycleId; });
}

function tst_lvl(emails, level) {
  return (emails || []).filter(function (e) { return e.level === level; });
}

/** Employee-digest items of one kind (NEW_TASK, ACTED, OVERDUE, DUE, UPCOMING). */
function tst_items(emails, kind) {
  var out = [];
  tst_lvl(emails, 'EMP').forEach(function (e) {
    (e.items || []).forEach(function (i) { if (i.kind === kind && !i.quiet) out.push(i); });
  });
  return out;
}

function tst_token() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 16);
}

/** One timer run: plan → close → collect (no sending). */
function tst_tick(st, now) {
  eng_planCycles(st, now, tst_token);
  eng_closeExpired(st, now);
  return eng_collectEmails(st, now) || [];
}

function tst_proof(st, id, text, now) {
  return eng_applyProof(st, id, text, now, 'test@example.com', tst_token);
}

function tst_act(st, id, action, note, via, now) {
  return eng_applyAction(st, id, action, note, via, now);
}

/** Test team: everyone's email is the test recipient (the [TEST] emails are redirected anyway). */
function tst_team(to) {
  var e = to || 'test@example.com';
  return [['Rahul', 'Manager', e, true], ['Leadership Team', 'Leadership', e, true],
    ['Amit', 'Employee', e, true], ['Bina', 'Employee', e, true],
    ['Chetan', 'Employee', e, true], ['Divya', 'Employee', e, true]];
}

/** Fresh in-memory state: default settings, Mon–Sat, holiday Fri 25 Dec 2026. */
function tst_fresh(tasks, to, over) {
  var s = eng_parseSettings({}, tst_team(to), ['2026-12-25']);
  s.workingDays = [1, 2, 3, 4, 5, 6];
  if (over) Object.keys(over).forEach(function (k) { s[k] = over[k]; });
  return { settings: s, team: s.team, tasks: tasks, cycles: [], events: [] };
}

function tst_task(id, name, employee, freq, proofType, start, extra) {
  var raw = { id: id, name: name, employee: employee, frequency: freq, proofType: proofType, startDate: start,
    hint: eng_isTicket(proofType) ? 'Enter the portal Ticket ID' : 'Paste the WhatsApp update you posted', active: true };
  if (extra) Object.keys(extra).forEach(function (k) { raw[k] = extra[k]; });
  return eng_makeTask(raw);
}

function tst_X7() { return tst_task('X-7', 'Portal Task A (test)', 'Bina', 'Every 7 days', 'Ticket ID', tst_D(12, 7)); }
function tst_X15() { return tst_task('X-15', 'Portal Task B (test)', 'Chetan', 'Every 15 days', 'Ticket ID', tst_D(12, 7)); }
function tst_X30() { return tst_task('X-30', 'Portal Task C (test)', 'Divya', 'Every 30 days', 'Ticket ID', tst_D(12, 7)); }
function tst_XD() { return tst_task('X-DAILY', 'Daily Operations Update (test)', 'Amit', 'Daily', 'WhatsApp text', tst_D(12, 7)); }

// ---------------------------------------------------------------- the 16 tests

var TST_DEFS = [

  { id: 'T1', name: 'Recurring cycle', ref: 'Test 1',
    what: 'Bina finishes her 7-day task',
    expected: 'Cycle closes, next one opens',
    fn: function (t, o) {
      var st = tst_fresh([tst_X7()], o.to);
      tst_tick(st, tst_D(12, 7, 9, 0));
      t.eq('first cycle Open', (tst_cyc(st, 'X-7_2026-12-07') || {}).state, 'Open');
      var r = tst_proof(st, 'X-7_2026-12-07', '12345', tst_D(12, 7, 10, 0));
      t.ok('proof accepted', r && r.ok, 'ok', r);
      var c = tst_cyc(st, 'X-7_2026-12-07') || {};
      t.eq('cycle 7 Dec = Done', c.state, 'Done');
      var n = tst_cyc(st, 'X-7_2026-12-14');
      t.ok('next cycle X-7_2026-12-14 exists', n, 'exists', 'missing');
      if (n) {
        t.eq('next cycle Open', n.state, 'Open');
        t.eq('next cycle due', n.dueAt, tst_D(12, 14, 17, 0));
      }
      t.ok('message', r && /Done ✓ 10:00 · next due Mon 14 Dec/.test(r.message), 'Done ✓ 10:00 · next due Mon 14 Dec', r && r.message);
      var vm = eng_viewModels(st, tst_D(12, 7, 10, 1));
      var tm = vm.taskMaster['X-7'] || {};
      t.eq('Task Master "Next due"', tm.nextDue, tst_D(12, 14, 17, 0));
      t.note('X-7_2026-12-07 → ' + c.state + ' ' + tst_fmt(c.completedAt));
      if (n) t.note('next X-7_2026-12-14 ' + n.state + ', due ' + tst_fmt(n.dueAt));
      t.note('message "' + (r && r.message) + '"');
    } },

  { id: 'T2', name: 'Single-point completion', ref: 'Test 2',
    what: 'Proof typed once, in her own Sheet',
    expected: 'Saved everywhere, no retyping',
    fn: function (t, o) {
      var st = tst_fresh([tst_X7()], o.to);
      tst_tick(st, tst_D(12, 7, 9, 0));
      tst_proof(st, 'X-7_2026-12-07', '12345', tst_D(12, 7, 10, 0));
      var c = tst_cyc(st, 'X-7_2026-12-07') || {};
      t.eq('proof stored', c.proof, '12345');
      t.eq('completed at', c.completedAt, tst_D(12, 7, 10, 0));
      t.eq('completed by = row employee', c.completedBy, 'Bina');
      t.eq('exactly one COMPLETED', tst_evs(st, 'COMPLETED', 'X-7_2026-12-07').length, 1);
      var nx = tst_cyc(st, 'X-7_2026-12-14') || {};
      t.eq('next cycle untouched', nx.state + '|' + (nx.proof || ''), 'Open|');
      var vm = eng_viewModels(st, tst_D(12, 7, 10, 1));
      var sum = vm.summary.filter(function (x) { return x.employee === 'Bina'; })[0] || {};
      t.eq('Manager View "Last completed"', sum.lastCompleted, tst_D(12, 7, 10, 0));
      t.eq('Task Master "Last completed"', (vm.taskMaster['X-7'] || {}).lastCompleted, tst_D(12, 7, 10, 0));
      var my = vm.myTasks.rows.filter(function (x) { return x.cycleId === 'X-7_2026-12-07'; })[0] || {};
      t.eq('All Tasks row shows Done', my.status, 'Done ✓');
      t.note('Cycle History: proof 12345, by Bina, ' + tst_fmt(c.completedAt));
      t.note('Manager View last completed ' + tst_fmt(sum.lastCompleted) + ', Task Master same');
      t.note('COMPLETED entries: ' + tst_evs(st, 'COMPLETED', 'X-7_2026-12-07').length);
    } },

  { id: 'T3', name: 'Daily task (WhatsApp update)', ref: 'Test 3',
    what: 'WhatsApp update pasted as proof',
    expected: 'Counted as done, with time',
    fn: function (t, o) {
      var st = tst_fresh([tst_XD()], o.to);
      var id7 = tst_cid('X-DAILY', 12, 7), id8 = tst_cid('X-DAILY', 12, 8);
      tst_tick(st, tst_D(12, 7, 10, 0));
      var lines = ['Daily update 7 Dec', 'Orders processed: 42', 'No blockers'];
      var joined = eng_joinPastedLines(lines);
      t.ok('3 lines joined into one', lines.every(function (l) { return joined.indexOf(l) !== -1; }) && !/[\r\n]/.test(joined), 'one line', joined);
      var rej = tst_proof(st, id7, 'ok', tst_D(12, 7, 10, 20));
      t.ok('"ok" rejected with a reason', rej && rej.ok === false && rej.message, 'rejected', rej);
      t.eq('still Open after reject', tst_cyc(st, id7).state, 'Open');
      t.eq('REJECTED logged', tst_evs(st, 'REJECTED').length, 1);
      var r = tst_proof(st, id7, joined, tst_D(12, 7, 10, 30));
      t.ok('joined text accepted', r && r.ok, 'ok', r);
      var c = tst_cyc(st, id7);
      t.eq('Done at 10:30', c.state + ' ' + tst_fmt(c.completedAt), 'Done Mon 7 Dec 10:30');
      t.eq('text stored', c.proof, joined);
      tst_tick(st, tst_D(12, 8, 10, 0));
      var r2 = tst_proof(st, id8, joined, tst_D(12, 8, 10, 30));
      t.ok('same text next day accepted', r2 && r2.ok, 'ok', r2);
      var c2 = tst_cyc(st, id8) || {};
      t.ok('flagged as same text', c2.flag && /same/i.test(c2.flag), 'flag', c2.flag);
      t.eq('FLAGGED logged once', tst_evs(st, 'FLAGGED').length, 1);
      t.note('stored "' + joined + '"');
      t.note('"ok" → ' + (rej && rej.message));
      t.note('8 Dec flag: ' + c2.flag);
    } },

  { id: 'T4', name: 'Same-day manager alert', ref: 'Test 4',
    what: 'Task missed by the deadline',
    expected: 'Manager emailed the same day',
    fn: function (t, o) {
      var st = tst_fresh([tst_X15()], o.to);
      tst_tick(st, tst_D(12, 7, 9, 30));
      t.eq('17:59 no manager alert', tst_lvl(tst_tick(st, tst_D(12, 7, 17, 59)), 'MGR').length, 0);
      var at = tst_D(12, 7, 18, 0);
      var m = tst_lvl(tst_tick(st, at), 'MGR');
      t.eq('18:00 exactly one digest', m.length, 1);
      if (m[0]) {
        t.has('digest lists the cycle', tst_ids(m[0]), 'X-15_2026-12-07');
        t.has('digest goes to the manager', m[0].to, o.to || 'test@example.com');
      }
      var c = tst_cyc(st, 'X-15_2026-12-07');
      t.eq('alerted at 18:00 (same day as due)', c.managerAlertedAt, at);
      t.eq('due 17:00', c.dueAt, tst_D(12, 7, 17, 0));
      t.eq('18:10 no second alert', tst_lvl(tst_tick(st, tst_D(12, 7, 18, 10)), 'MGR').length, 0);
      t.note('17:59 none · 18:00 one digest (' + (m[0] ? tst_ids(m[0]).join(', ') : '-') + ') · 18:10 none');
      t.note('Manager Alerted At ' + tst_fmt(c.managerAlertedAt) + ', due ' + tst_fmt(c.dueAt));
      return m[0] ? { email: { state: st, email: m[0], now: at } } : null;
    } },

  { id: 'T5', name: 'Manager action / acknowledgement', ref: 'Test 5',
    what: 'Manager clicks Chased in the email',
    expected: 'Action and task status recorded',
    fn: function (t, o) {
      var st = tst_fresh([tst_X7(), tst_X15()], o.to);
      tst_tick(st, tst_D(12, 7, 9, 30));
      tst_tick(st, tst_D(12, 7, 18, 0));
      var c15 = 'X-15_2026-12-07', c7 = 'X-7_2026-12-07';
      var ra = tst_act(st, c15, 'Chased', 'Spoke to Chetan', 'Email button', tst_D(12, 7, 18, 40));
      t.ok('Chased accepted', ra && ra.ok, 'ok', ra);
      var c = tst_cyc(st, c15);
      t.eq('action = Chased', c.managerAction, 'Chased');
      t.eq('action at 18:40', c.actionAt, tst_D(12, 7, 18, 40));
      t.eq('via', c.actionVia, 'Email button');
      t.eq('note', c.actionNote, 'Spoke to Chetan');
      var rp = tst_proof(st, c15, 'TKT-5001', tst_D(12, 7, 19, 10));
      t.ok('late proof accepted', rp && rp.ok, 'ok', rp);
      t.eq('state Done late', tst_cyc(st, c15).state, 'Done late');
      var e = tst_tick(st, tst_D(12, 8, 12, 0));
      t.ok('no leadership email for chased + done', !tst_lvl(e, 'LEAD').some(function (x) { return tst_ids(x).indexOf(c15) !== -1; }), 'none', tst_lvl(e, 'LEAD').map(tst_ids));
      t.eq('not escalated', tst_cyc(st, c15).escalatedAt || null, null);
      // (b) token check, the same function the web app uses
      var good = tst_cyc(st, c7).token;
      t.ok('wrong token refused (web_verify)', !web_verify(tst_cyc(st, c7), 'wrongtoken000000'), 'refused', 'accepted');
      t.ok('right token accepted (web_verify)', web_verify(tst_cyc(st, c7), good), 'accepted', 'refused');
      t.ok('token of another cycle refused', !web_verify(tst_cyc(st, c7), tst_cyc(st, c15).token), 'refused', 'accepted');
      t.ok('tokens unique', st.cycles.every(function (x, i) {
        return st.cycles.every(function (y, j) { return i === j || x.token !== y.token; });
      }), 'unique', 'duplicate');
      // (c) Excused
      var noNote = tst_act(st, c7, 'Excused', '', 'Manager View', tst_D(12, 8, 9, 0));
      t.ok('Excused without a note refused', noNote && noNote.ok === false, 'refused', noNote);
      t.eq('still Open', tst_cyc(st, c7).state, 'Open');
      var rx = tst_act(st, c7, 'Excused', 'Bina on leave', 'Manager View', tst_D(12, 8, 9, 5));
      t.ok('Excused with a note accepted', rx && rx.ok, 'ok', rx);
      t.eq('state Excused', tst_cyc(st, c7).state, 'Excused');
      e = tst_tick(st, tst_D(12, 8, 12, 0));
      t.ok('no escalation for Excused', !tst_lvl(e, 'LEAD').some(function (x) { return tst_ids(x).indexOf(c7) !== -1; }), 'none', tst_lvl(e, 'LEAD').map(tst_ids));
      t.note('(a) Chased 18:40 via Email button → Done late 19:10 → no leadership email');
      t.note('(b) wrong token refused');
      t.note('(c) Excused "Bina on leave" → Excused, no escalation');
    } },

  { id: 'T6', name: 'Leadership escalation', ref: 'Test 6',
    what: 'Still not done next working day',
    expected: 'Leadership emailed once',
    fn: function (t, o) {
      var st = tst_fresh([tst_XD(), tst_X7(), tst_X15(), tst_X30()], o.to);
      var a = 'X-30_2026-12-07', b = 'X-DAILY_2026-12-07', c_ = 'X-7_2026-12-07', d = 'X-15_2026-12-07';
      tst_tick(st, tst_D(12, 7, 9, 30));
      tst_tick(st, tst_D(12, 7, 12, 0));
      tst_tick(st, tst_D(12, 7, 18, 0));
      tst_act(st, a, 'Chased', 'Will finish tonight', 'Email button', tst_D(12, 7, 18, 40));
      tst_act(st, d, 'Blocker', 'Portal access broken', 'Email button', tst_D(12, 7, 18, 40));
      var bl = tst_lvl(tst_tick(st, tst_D(12, 7, 18, 45)), 'LEAD');
      t.eq('(d) Blocker escalates at the next run', bl.length, 1);
      if (bl[0]) {
        t.eq('(d) only the blocker item', tst_ids(bl[0]).join(','), d);
        t.eq('(d) reason', (bl[0].reasons || {})[d], 'Blocker raised by manager');
        t.ok('(d) manager in cc', bl[0].cc && bl[0].cc.length > 0, 'cc manager', bl[0].cc);
      }
      tst_proof(st, c_, 'TKT-7001', tst_D(12, 7, 19, 0));
      tst_tick(st, tst_D(12, 7, 23, 59));
      t.eq('(b) daily missed at 23:59', tst_cyc(st, b).state, 'Missed');
      t.eq('11:59 next working day: none', tst_lvl(tst_tick(st, tst_D(12, 8, 11, 59)), 'LEAD').length, 0);
      var at = tst_D(12, 8, 12, 0);
      var L = tst_lvl(tst_tick(st, at), 'LEAD');
      t.eq('12:00: exactly ONE digest', L.length, 1);
      var r = L[0] ? (L[0].reasons || {}) : {};
      if (L[0]) {
        t.eq('digest = a, b', tst_ids(L[0]).sort().join(','), [a, b].sort().join(','));
        t.eq('(a) reason', r[a], 'Not done — manager chased');
        t.eq('(b) reason', r[b], 'Manager did not act — task still not done');
      }
      t.eq('(c) done before 12:00 → not escalated', tst_cyc(st, c_).escalatedAt || null, null);
      t.eq('nothing more afterwards', tst_lvl(tst_tick(st, tst_D(12, 8, 12, 10)), 'LEAD').length, 0);
      t.ok('a, b, d escalated once', [a, b, d].every(function (i) { return tst_cyc(st, i).escalatedAt; }), 'all set', 'missing');
      t.note('(d) Blocker → escalated 18:45 same day');
      t.note('12:00 Tue 8 Dec one digest: (a) ' + r[a] + '; (b) ' + r[b] + '; (c) done 19:00 the day before → resolved, no escalation');
      return L[0] ? { email: { state: st, email: L[0], now: at } } : null;
    } },

  { id: 'T7', name: 'Escalation timing (SLA)', ref: 'Test 7',
    what: 'Alert and escalation times checked',
    expected: 'Sent at the right times only',
    fn: function (t, o) {
      var s = tst_fresh([], o.to).settings;
      var D = tst_D, XD = tst_XD(), X7 = tst_X7();
      var rows = [
        ['Daily Mon 7', XD, D(12, 7), D(12, 7, 11), D(12, 7, 12), D(12, 8, 12)],
        ['Daily Sat 12', XD, D(12, 12), D(12, 12, 11), D(12, 12, 12), D(12, 14, 12)],
        ['Portal Mon 7', X7, D(12, 7), D(12, 7, 17), D(12, 7, 18), D(12, 8, 12)],
        ['Portal Fri 11', X7, D(12, 11), D(12, 11, 17), D(12, 11, 18), D(12, 12, 12)],
        ['Portal Sat 12', X7, D(12, 12), D(12, 12, 17), D(12, 12, 18), D(12, 14, 12)],
        ['Portal Thu 24', X7, D(12, 24), D(12, 24, 17), D(12, 24, 18), D(12, 26, 12)],
        ['Portal on holiday Fri 25', X7, D(12, 25), D(12, 26, 17), D(12, 26, 18), D(12, 28, 12)],
        ['Portal on Sun 13', X7, D(12, 13), D(12, 14, 17), D(12, 14, 18), D(12, 15, 12)]
      ];
      rows.forEach(function (row) {
        var r = eng_deadlines(row[1], row[2], s) || {};
        t.eq(row[0] + ': due', r.dueAt, row[3]);
        t.eq(row[0] + ': manager', r.alertAt, row[4]);
        t.eq(row[0] + ': leadership', r.l2At, row[5]);
      });
      [0, 3, 4, 6].forEach(function (i) {
        var r = eng_deadlines(rows[i][1], rows[i][2], s);
        t.note(rows[i][0] + ': ' + tst_fmt(r.dueAt) + ' → ' + tst_fmt(r.alertAt) + ' → ' + tst_fmt(r.l2At));
      });
      var st = tst_fresh([tst_task('X-7S', 'Saturday task (test)', 'Bina', 'Every 7 days', 'Ticket ID', D(12, 12))], o.to);
      tst_tick(st, D(12, 12, 9, 0));
      tst_tick(st, D(12, 12, 18, 0));
      t.ok('Saturday alert fired', (tst_cyc(st, 'X-7S_2026-12-12') || {}).managerAlertedAt, 'alerted', 'not alerted');
      t.eq('Mon 11:59: no escalation', tst_lvl(tst_tick(st, D(12, 14, 11, 59)), 'LEAD').length, 0);
      t.eq('Mon 12:00: escalation', tst_lvl(tst_tick(st, D(12, 14, 12, 0)), 'LEAD').length, 1);
      t.note('Sat alert: Mon 11:59 none, 12:00 escalated');
      if (o.live) {
        var dl = eng_deadlines(XD, D(12, 7), o.live), pl = eng_deadlines(X7, D(12, 7), o.live);
        t.note('Your Settings now: daily due ' + eng_fmtTime(dl.dueAt) + ' → manager ' + eng_fmtTime(dl.alertAt) +
          ' → leadership ' + eng_fmtTime(dl.l2At) + ' next working day; portal ' + eng_fmtTime(pl.dueAt) + ' → ' +
          eng_fmtTime(pl.alertAt) + ' → ' + eng_fmtTime(pl.l2At) + ' next working day');
      }
    } },

  { id: 'T8', name: 'No duplicate alerts or work', ref: 'Test 8',
    what: 'Check run several times',
    expected: 'Nothing created or sent twice',
    fn: function (t, o) {
      var st = tst_fresh([tst_XD(), tst_X7(), tst_X15()], o.to);
      var seen = [];
      var run = function (now) { seen = seen.concat(tst_tick(st, now)); };
      run(tst_D(12, 7, 9, 30)); run(tst_D(12, 7, 9, 30)); run(tst_D(12, 7, 9, 30));
      var n1 = st.cycles.length;
      run(tst_D(12, 7, 9, 30));
      t.eq('cycle count stable', st.cycles.length, n1);
      var ids = st.cycles.map(function (c) { return c.cycleId; });
      t.ok('cycle IDs unique', ids.every(function (x, i) { return ids.indexOf(x) === i; }), 'unique', ids);
      var emp = tst_items(seen, 'DUE').length;
      [1, 2, 3].forEach(function () { run(tst_D(12, 7, 12, 0)); });
      [1, 2, 3].forEach(function () { run(tst_D(12, 7, 18, 5)); });
      var mgr = [];
      tst_lvl(seen, 'MGR').forEach(function (e) { mgr = mgr.concat(tst_ids(e)); });
      t.ok('each cycle alerted exactly once', mgr.every(function (x, i) { return mgr.indexOf(x) === i; }), 'no repeats', mgr);
      t.ok('daily and portal alerts present', ['X-DAILY_2026-12-07', 'X-7_2026-12-07', 'X-15_2026-12-07'].every(function (x) { return mgr.indexOf(x) !== -1; }), '3 alerted', mgr);
      t.eq('employee due-day reminders not repeated', tst_items(seen, 'DUE').length, emp);
      var od = tst_items(seen, 'OVERDUE').map(function (i) { return i.cycle.cycleId; });
      t.ok('overdue notes once per cycle', od.every(function (x, i) { return od.indexOf(x) === i; }) && od.length === 3, '3, no repeats', od);
      t.eq('no leadership email same day', tst_lvl(seen, 'LEAD').length, 0);
      tst_proof(st, 'X-7_2026-12-07', '12345', tst_D(12, 7, 19, 0));
      var doneAt = tst_cyc(st, 'X-7_2026-12-07').completedAt;
      var r2 = tst_proof(st, 'X-7_2026-12-07', '12345', tst_D(12, 7, 19, 30));
      t.ok('re-entry accepted as a correction', r2 && r2.ok, 'ok', r2);
      tst_proof(st, 'X-7_2026-12-07', '67890', tst_D(12, 7, 19, 40));
      t.eq('COMPLETED logged once', tst_evs(st, 'COMPLETED', 'X-7_2026-12-07').length, 1);
      t.eq('completion time unchanged', tst_cyc(st, 'X-7_2026-12-07').completedAt, doneAt);
      t.eq('corrected proof stored', tst_cyc(st, 'X-7_2026-12-07').proof, '67890');
      t.ok('PROOF_CORRECTED logged', tst_evs(st, 'PROOF_CORRECTED', 'X-7_2026-12-07').length >= 1, '>= 1', tst_evs(st, 'PROOF_CORRECTED').length);
      t.eq('still one 14 Dec cycle', st.cycles.filter(function (c) { return c.cycleId === 'X-7_2026-12-14'; }).length, 1);
      tst_act(st, 'X-15_2026-12-07', 'Chased', 'n1', 'Email button', tst_D(12, 7, 19, 0));
      var at = tst_cyc(st, 'X-15_2026-12-07').actionAt;
      var r3 = tst_act(st, 'X-15_2026-12-07', 'Chased', 'n1', 'Email button', tst_D(12, 7, 19, 5));
      t.ok('second identical action is a no-op', r3 && r3.ok, 'ok', r3);
      t.eq('action time unchanged', tst_cyc(st, 'X-15_2026-12-07').actionAt, at);
      t.eq('one ACTION event', tst_evs(st, 'ACTION', 'X-15_2026-12-07').length, 1);
      t.note('16 runs: ' + st.cycles.length + ' cycles, ' + mgr.length + ' alerts (all distinct), ' + emp + ' reminder(s), 0 leadership');
      t.note('3 entries → 1 COMPLETED + corrections; 2× Chased → 1 ACTION');
    } },

  { id: 'E1', name: 'Weekends and holidays', ref: 'Edge',
    what: 'Daily task over a holiday and a Sunday',
    expected: 'Nothing due on off days',
    fn: function (t, o) {
      var s = tst_fresh([], o.to).settings;
      var dt = tst_task('X-D', 'Daily (test)', 'Amit', 'Daily', 'WhatsApp text', tst_D(12, 24));
      var days = eng_schedule(dt, tst_D(12, 24), tst_D(12, 28), s).map(eng_ymd).join(',');
      t.eq('daily 24–28 Dec', days, '2026-12-24,2026-12-26,2026-12-28');
      var st = tst_fresh([dt], o.to);
      tst_tick(st, tst_D(12, 24, 10, 0));
      t.ok('Thu 24 cycle exists', tst_cyc(st, 'X-D_2026-12-24'), 'exists', 'missing');
      t.ok('next is Sat 26 (not Fri 25)', tst_cyc(st, 'X-D_2026-12-26') && !tst_cyc(st, 'X-D_2026-12-25'), '26 yes, 25 no', st.cycles.map(function (c) { return c.cycleId; }));
      tst_tick(st, tst_D(12, 26, 10, 0));
      tst_tick(st, tst_D(12, 26, 10, 0));
      t.ok('after Sat comes Mon 28 (Sun skipped)', tst_cyc(st, 'X-D_2026-12-28') && !tst_cyc(st, 'X-D_2026-12-27'), '28 yes, 27 no', st.cycles.map(function (c) { return c.cycleId; }));
      var p = tst_task('X-15H', 'Portal 15-day (test)', 'Chetan', 'Every 15 days', 'Ticket ID', tst_D(12, 10));
      t.eq('15-day schedule from 10 Dec', eng_schedule(p, tst_D(12, 10), tst_D(12, 31), s).map(eng_ymd).join(','), '2026-12-10,2026-12-25');
      t.eq('due moves to Sat 26 Dec 17:00', eng_cycleTimes(p, tst_D(12, 25), s).dueAt, tst_D(12, 26, 17, 0));
      var st2 = tst_fresh([p], o.to);
      tst_tick(st2, tst_D(12, 24, 10, 0));
      t.ok('cycle ID keeps 25 Dec', tst_cyc(st2, 'X-15H_2026-12-25'), 'X-15H_2026-12-25', st2.cycles.map(function (c) { return c.cycleId; }));
      t.eq('that cycle due Sat 26 Dec 17:00', (tst_cyc(st2, 'X-15H_2026-12-25') || {}).dueAt, tst_D(12, 26, 17, 0));
      t.note('daily cycles: 24, 26, 28 Dec');
      t.note('X-15H_2026-12-25 due ' + tst_fmt((tst_cyc(st2, 'X-15H_2026-12-25') || {}).dueAt));
    } },

  { id: 'E2', name: 'Weekend due-date shift', ref: 'Edge',
    what: '7-day task starts on a Sunday',
    expected: 'Due moves to Monday, schedule kept',
    fn: function (t, o) {
      var s = tst_fresh([], o.to).settings;
      var p = tst_task('X-7W', 'Weekly from Sunday (test)', 'Bina', 'Every 7 days', 'Ticket ID', tst_D(12, 6));
      t.eq('schedule keeps Sundays', eng_schedule(p, tst_D(12, 6), tst_D(12, 20), s).map(eng_ymd).join(','), '2026-12-06,2026-12-13,2026-12-20');
      var ct = eng_cycleTimes(p, tst_D(12, 13), s);
      t.eq('Sun 13 → due Mon 14 17:00', ct.dueAt, tst_D(12, 14, 17, 0));
      t.eq('shown from Fri 11 Dec', ct.visibleFrom, tst_D(12, 11, 0, 0));
      var st = tst_fresh([p], o.to);
      tst_tick(st, tst_D(12, 12, 10, 0));
      var c = tst_cyc(st, 'X-7W_2026-12-13');
      t.ok('cycle ID keeps Sunday', c, 'X-7W_2026-12-13', st.cycles.map(function (x) { return x.cycleId; }));
      t.eq('cycle due Mon 14 17:00', (c || {}).dueAt, tst_D(12, 14, 17, 0));
      t.eq('timetable fixed (next = 20 Dec)', ct.closesAt, eng_cycleTimes(p, tst_D(12, 20), s).dueAt);
      t.note('X-7W_2026-12-13 due ' + tst_fmt(ct.dueAt) + ', shown from ' + eng_fmtDate(ct.visibleFrom));
    } },

  { id: 'E3', name: 'Late finish keeps the schedule', ref: 'Edge',
    what: 'Bina finishes 3 days late',
    expected: 'Next due date stays the same',
    fn: function (t, o) {
      var st = tst_fresh([tst_X7()], o.to);
      tst_tick(st, tst_D(12, 7, 9, 0));
      var r = tst_proof(st, 'X-7_2026-12-07', 'TKT-3001', tst_D(12, 10, 10, 0));
      t.ok('late proof accepted', r && r.ok, 'ok', r);
      t.eq('Done late', tst_cyc(st, 'X-7_2026-12-07').state, 'Done late');
      t.eq('next still Mon 14 17:00', (tst_cyc(st, 'X-7_2026-12-14') || {}).dueAt, tst_D(12, 14, 17, 0));
      t.ok('no cycle on 17 Dec', !tst_cyc(st, 'X-7_2026-12-17'), 'absent', 'present');
      t.ok('message says next due Mon 14 Dec', r && /next due Mon 14 Dec/.test(r.message), 'next due Mon 14 Dec', r && r.message);
      t.note('"' + (r && r.message) + '"');
    } },

  { id: 'E4', name: 'Proof input rules', ref: 'Edge',
    what: 'Wrong or empty proof typed',
    expected: 'Rejected with a reason',
    fn: function (t, o) {
      var st = tst_fresh([tst_X7(), tst_X15()], o.to);
      tst_tick(st, tst_D(12, 7, 9, 0));
      var c7 = 'X-7_2026-12-07', c15 = 'X-15_2026-12-07';
      [['blank', ''], ['spaces', '   '], ['"ab"', 'ab']].forEach(function (x) {
        var r = tst_proof(st, c7, x[1], tst_D(12, 7, 10, 0));
        t.ok(x[0] + ' rejected with a reason', r && r.ok === false && r.message, 'rejected', r);
      });
      t.eq('still Open', tst_cyc(st, c7).state, 'Open');
      var r1 = tst_proof(st, c7, ' 12345 ', tst_D(12, 7, 10, 5));
      t.ok('"12345" accepted', r1 && r1.ok, 'ok', r1);
      t.eq('trimmed', tst_cyc(st, c7).proof, '12345');
      var r2 = tst_proof(st, c15, 'TKT001', tst_D(12, 7, 10, 6));
      t.ok('"TKT001" accepted', r2 && r2.ok, 'ok', r2);
      t.eq('no flag on first use', tst_cyc(st, c7).flag || '', '');
      var early = tst_proof(st, 'X-7_2026-12-14', '99999', tst_D(12, 7, 11, 0));
      t.ok('early entry: "Not due yet"', early && early.ok === false && /not due yet/i.test(early.message || ''), 'Not due yet', early);
      tst_tick(st, tst_D(12, 14, 9, 0));
      var reuse = tst_proof(st, 'X-7_2026-12-14', '12345', tst_D(12, 14, 10, 0));
      t.ok('reused ticket accepted', reuse && reuse.ok, 'ok', reuse);
      t.ok('reused ticket flagged', tst_cyc(st, 'X-7_2026-12-14').flag, 'flag', 'no flag');
      t.eq('FLAGGED logged', tst_evs(st, 'FLAGGED', 'X-7_2026-12-14').length, 1);
      var sx = tst_fresh([tst_XD()], o.to);
      tst_tick(sx, tst_D(12, 7, 10, 0));
      tst_tick(sx, tst_D(12, 8, 0, 0));
      t.eq('7 Dec daily Missed', tst_cyc(sx, 'X-DAILY_2026-12-07').state, 'Missed');
      var cl = tst_proof(sx, 'X-DAILY_2026-12-07', 'a long enough update', tst_D(12, 8, 9, 0));
      t.ok('Missed cycle refused', cl && cl.ok === false && /closed/i.test(cl.message || ''), 'This cycle is closed', cl);
      t.note('"ab" → ' + tst_proof(st, c15, 'ab', tst_D(12, 7, 10, 7)).message);
      t.note('reuse flag: ' + tst_cyc(st, 'X-7_2026-12-14').flag);
      t.note('Missed → ' + (cl && cl.message));
    } },

  { id: 'E5', name: 'Missed, then next cycle', ref: 'Edge',
    what: 'Amit skips one daily update',
    expected: 'Marked Missed; next day opens',
    fn: function (t, o) {
      var st = tst_fresh([tst_XD()], o.to);
      var id8 = 'X-DAILY_2026-12-08';
      tst_tick(st, tst_D(12, 7, 10, 0));
      tst_proof(st, 'X-DAILY_2026-12-07', 'Done everything today ok', tst_D(12, 7, 10, 30));
      tst_tick(st, tst_D(12, 8, 0, 0));
      tst_tick(st, tst_D(12, 8, 12, 0));
      t.ok('8 Dec manager alerted at 12:00', tst_cyc(st, id8).managerAlertedAt, 'alerted', 'no');
      tst_tick(st, tst_D(12, 8, 23, 58));
      t.eq('Open at 23:58', tst_cyc(st, id8).state, 'Open');
      tst_tick(st, tst_D(12, 8, 23, 59));
      t.eq('Missed at 23:59', tst_cyc(st, id8).state, 'Missed');
      t.eq('one MISSED event', tst_evs(st, 'MISSED', id8).length, 1);
      tst_tick(st, tst_D(12, 9, 0, 0));
      t.eq('9 Dec cycle Open', (tst_cyc(st, 'X-DAILY_2026-12-09') || {}).state, 'Open');
      t.eq('11:59 9 Dec: none', tst_lvl(tst_tick(st, tst_D(12, 9, 11, 59)), 'LEAD').length, 0);
      var L = tst_lvl(tst_tick(st, tst_D(12, 9, 12, 0)), 'LEAD');
      t.eq('12:00 9 Dec: one leadership email', L.length, 1);
      t.eq('lists 8 Dec only', L[0] ? tst_ids(L[0]).join(',') : '', id8);
      t.eq('reason', L[0] ? (L[0].reasons || {})[id8] : '', 'Manager did not act — task still not done');
      t.note('8 Dec: alerted 12:00 → Missed 23:59 → escalated Wed 9 Dec 12:00; 9 Dec cycle Open');
    } },

  { id: 'E6', name: 'Repeated WhatsApp text flagged', ref: 'Edge',
    what: 'Same update pasted two days running',
    expected: 'Repeat flagged for the manager',
    fn: function (t, o) {
      var st = tst_fresh([tst_XD()], o.to);
      var A = 'Daily update: all orders processed', B = 'Different update: stock counted today';
      var day = function (d, text) {
        tst_tick(st, tst_D(12, d, 10, 0));
        return tst_proof(st, tst_cid('X-DAILY', 12, d), text, tst_D(12, d, 10, 30));
      };
      var flag = function (d) { return (tst_cyc(st, tst_cid('X-DAILY', 12, d)) || {}).flag || ''; };
      day(7, A);
      t.eq('day 1: no flag', flag(7), '');
      var r8 = day(8, A);
      t.ok('day 2 same text accepted', r8 && r8.ok, 'ok', r8);
      t.ok('day 2 flagged', flag(8), 'flag', 'none');
      day(9, B);
      t.eq('day 3 different: no flag', flag(9), '');
      day(10, B);
      t.ok('day 4 repeat flagged', flag(10), 'flag', 'none');
      day(11, A);
      t.eq('day 5 older text: no flag', flag(11), '');
      t.eq('FLAGGED events = 2', tst_evs(st, 'FLAGGED').length, 2);
      t.note('flags: 8 Dec "' + flag(8) + '", 10 Dec "' + flag(10) + '"; 7, 9, 11 Dec none');
    } },

  { id: 'E7', name: 'Inactive task', ref: 'Edge',
    what: 'Task switched off (inactive)',
    expected: 'Creates nothing, sends nothing',
    fn: function (t, o) {
      var off = tst_task('X-OFF', 'Inactive (test)', 'Divya', 'Every 7 days', 'Ticket ID', tst_D(12, 7), { active: false });
      var st = tst_fresh([off, tst_X7()], o.to);
      var e = tst_tick(st, tst_D(12, 7, 9, 30))
        .concat(tst_tick(st, tst_D(12, 7, 18, 0)), tst_tick(st, tst_D(12, 8, 12, 0)));
      t.eq('no cycles for the inactive task', tst_cycsOf(st, 'X-OFF').length, 0);
      t.ok('active task has cycles', tst_cycsOf(st, 'X-7').length >= 1, '>= 1', tst_cycsOf(st, 'X-7').length);
      t.ok('no emails mention it', !e.some(function (x) { return tst_ids(x).some(function (i) { return i.indexOf('X-OFF') === 0; }); }), 'none', 'found');
      t.eq('no events for it', st.events.filter(function (x) { return String(x.cycleId).indexOf('X-OFF') === 0; }).length, 0);
      t.note('X-OFF: 0 cycles, 0 events, 0 emails · X-7: ' + tst_cycsOf(st, 'X-7').length + ' cycles');
    } },

  { id: 'E8', name: 'Catch-up after downtime', ref: 'Edge',
    what: 'System off for days, then back',
    expected: 'Missed cycles once, one digest',
    fn: function (t, o) {
      var st = tst_fresh([tst_XD()], o.to);
      tst_tick(st, tst_D(12, 7, 10, 0));
      var emails = tst_tick(st, tst_D(12, 11, 13, 0));
      [8, 9, 10].forEach(function (d) {
        t.eq('gap ' + d + ' Dec Missed', (tst_cyc(st, tst_cid('X-DAILY', 12, d)) || {}).state, 'Missed');
      });
      t.ok('11 Dec cycle exists', tst_cyc(st, tst_cid('X-DAILY', 12, 11)), 'exists', 'missing');
      t.eq('one CATCH_UP event', tst_evs(st, 'CATCH_UP').length, 1);
      t.eq('one manager digest', tst_lvl(emails, 'MGR').length, 1);
      t.ok('at most one leadership digest', tst_lvl(emails, 'LEAD').length <= 1, '<= 1', tst_lvl(emails, 'LEAD').length);
      var ids = st.cycles.map(function (c) { return c.cycleId; });
      t.ok('cycle IDs unique', ids.every(function (x, i) { return ids.indexOf(x) === i; }), 'unique', ids);
      t.eq('re-run sends nothing new', tst_tick(st, tst_D(12, 11, 13, 10)).filter(function (e) { return e.level !== 'EMP'; }).length, 0);
      var st2 = tst_fresh([tst_XD()], o.to);
      tst_tick(st2, tst_D(12, 7, 10, 0));
      tst_tick(st2, tst_D(1, 5, 10, 0, 2027));
      t.ok('capped at 14 days', tst_cycsOf(st2, 'X-DAILY').length <= 18, '<= 18 cycles', tst_cycsOf(st2, 'X-DAILY').length);
      var mg = tst_lvl(emails, 'MGR')[0];
      t.note('8–10 Dec created as Missed; 1 CATCH_UP; 1 manager digest with ' + (mg ? mg.cycles.length : 0) + ' items');
      t.note('4-week outage → ' + tst_cycsOf(st2, 'X-DAILY').length + ' cycles (cap 14 days)');
    } }
];

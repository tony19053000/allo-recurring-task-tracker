/**
 * Edits.gs — the installable on-edit handler (runs as the owner for everyone's edits).
 * Please don't edit — use the Start Here checkboxes.
 *
 * Named handleEdit on purpose: a function called onEdit would also run as a simple trigger
 * and process every edit twice.
 */

function handleEdit(e) {
  if (!e || !e.range) return;
  var name = e.range.getSheet().getName();
  try {
    // Route by FILE first: personal Sheets use the tab names "My Tasks" / "Manager View" too.
    var route = edt_route(e);
    if (route.personal) {
      if (route.entry) per_onEdit(e, route.entry);
      return;
    }
    if (name === CONFIG.TABS.MY) return; // All Tasks is read-only for the owner (employees use their own Sheets)
    else if (name === CONFIG.TABS.MGR) return; // read-only for the owner (the next refresh redraws it)
    else if (name === CONFIG.TABS.TASKS) edt_onTaskMasterEdit(e);
    else if (name === CONFIG.TABS.START) edt_onStartHereEdit(e);
  } catch (err) {
    syn_logError('Edit on ' + name + ' ' + e.range.getA1Notation(), err);
  }
}

/**
 * {personal: false} for the main Sheet (or before setup stored its ID);
 * {personal: true, entry} for a registered personal Sheet; {personal: true, entry: null} for an
 * unknown file (ignored).
 */
function edt_route(e) {
  var mainId = core_mainId();
  if (!mainId) return { personal: false };
  var id = '';
  try {
    id = e.source && e.source.getId ? e.source.getId() : e.range.getSheet().getParent().getId();
  } catch (err) {
    id = '';
  }
  if (!id || id === mainId) return { personal: false };
  return { personal: true, entry: per_entryById(id) };
}

/** Rows/columns of the edited range inside [firstRow.., c1..c2], or null. */
function edt_clip(range, firstRow, c1, c2) {
  var r1 = Math.max(range.getRow(), firstRow), r2 = range.getLastRow();
  var a = Math.max(range.getColumn(), c1), b = Math.min(range.getLastColumn(), c2);
  if (r1 > r2 || a > b) return null;
  return { r1: r1, r2: r2, c1: a, c2: b, n: r2 - r1 + 1 };
}

function edt_isSingle(range) {
  return range.getNumRows() === 1 && range.getNumColumns() === 1;
}

/** The editor's Google account, only when Google provides it (often blank on personal Gmail). */
function edt_account(e) {
  try {
    return e.user && e.user.getEmail ? e.user.getEmail() || '' : '';
  } catch (err) {
    return '';
  }
}

// ---------------------------------------------------------------- All Tasks: proof (column H)

function edt_onProofEdit(e) {
  edt_proofEdit(e, { first: CONFIG.ROWS.MY_DATA, P: 8, R: 9, owner: null });
}

/**
 * Proof entry, shared by the main All Tasks tab and each employee's personal My Tasks tab.
 * L: {first, P, R (1-based Proof / Result columns), owner: null | {name, email, fileId}}.
 * With an owner, only that employee's cycles are accepted and the completer's account is
 * their Team email (Google often hides the editor's address on personal Gmail).
 */
function edt_proofEdit(e, L) {
  var range = e.range, sh = range.getSheet();
  var P = L.P, R = L.R, owner = L.owner;
  var b = edt_clip(range, L.first, P, P);
  if (!b) return;
  var single = edt_isSingle(range);
  var now = new Date();
  var account = owner ? owner.email : edt_account(e);

  // A multi-line paste may wait longer for the lock: queuing it would leave spilled lines behind.
  var got = withLock(function () {
    var Ld = syn_loadState(), state = Ld.state, ctx = Ld.ctx;
    if (owner && !per_isCurrent(state.team, owner.email, 'Employee')) {
      sh.getRange(b.r1, R, b.n, 1).setValue('✗ This Sheet is no longer updated — ask your manager');
      return true;
    }
    // A rename in Team: rows may carry the old name (registry) or the new one (Team).
    var ownNames = owner ? [owner.name, per_currentName(state.team, owner)] : [];
    var block = sh.getRange(b.r1, 1, b.n, R).getValues();
    var ids = block.map(function (r) { return syn_str(r[0]); });
    var texts = block.map(function (r) { return core_unquote(r[P - 1]); });
    if (single && e.value !== undefined) texts[0] = e.value;

    var head = eng_findCycle(state, ids[0]);
    var results = {};
    var anyText = texts.some(function (t) { return syn_str(t) !== ''; }); // a multi-cell clear is not a paste
    if (b.n > 1 && anyText && head && !eng_isTicket(head.proofType)) {
      // A multi-line WhatsApp message spilled one line per row: join it back into the first
      // row and put the other rows back as Cycle History has them.
      var joined = eng_joinPastedLines(texts);
      var col = [[joined]];
      for (var i = 1; i < b.n; i++) {
        var c = eng_findCycle(state, ids[i]);
        col.push([c && eng_isDone(c) ? c.proof : '']);
        if (c && !eng_isDone(c)) results[ids[i]] = ''; // its cell was reset, so reset its message too
      }
      sh.getRange(b.r1, P, b.n, 1).setValues(col.map(function (r) { return [core_safeText(r[0])]; }));
      ids = [ids[0]];
      texts = [joined];
    }

    var employees = [], reset = [];
    ids.forEach(function (id, i) {
      if (!id) return;
      var c = eng_findCycle(state, id);
      var text = syn_str(texts[i]);
      if (!c) return; // stale row; the redraw below replaces it
      if (employees.indexOf(c.employee) === -1) employees.push(c.employee);
      if (owner && ownNames.indexOf(c.employee) === -1) {
        results[id] = '✗ Not your task';
        reset.push(i);
        return;
      }
      if (!text) {
        // Clearing an open row just clears its message; a done row gets its stored proof back.
        if (!eng_isDone(c)) results[id] = '';
        return;
      }
      results[id] = eng_applyProof(state, id, text, now, account, syn_token).message;
    });
    if (reset.length) {
      // Put someone else's cell back as Cycle History has it.
      var cells = sh.getRange(b.r1, P, ids.length, 1).getValues();
      reset.forEach(function (i) {
        var c = eng_findCycle(state, ids[i]);
        cells[i][0] = core_safeText(c && eng_isDone(c) ? c.proof : '');
      });
      sh.getRange(b.r1, P, ids.length, 1).setValues(cells);
    }
    var opts = { personal: { employees: owner ? ownNames : employees } };
    if (owner) {
      opts.perResults = {};
      opts.perResults[owner.fileId] = results;
    } else {
      opts.results = results;
    }
    syn_commit(state, ctx, now, opts);
    return true;
  }, b.n > 1 ? 60000 : 25000); // a single proof waits up to 25 s before it is queued

  if (!got.ran) {
    var cur = sh.getRange(b.r1, P, b.n, 1).getValues();
    var msg = b.n > 1 ? '✗ Busy — please paste again in a minute' : SYN_QUEUED;
    sh.getRange(b.r1, R, b.n, 1).setValues(cur.map(function (r, i) {
      return [syn_str(r[0]) && (i === 0 || b.n === 1) ? msg : ''];
    }));
  }
}

// ---------------------------------------------------------------- Manager View: Action / Note (I, J)

function edt_onManagerEdit(e) {
  edt_managerEdit(e, null);
}

/**
 * Action / Note entry, shared by the main Manager View tab and the manager's personal Sheet
 * (same layout). owner: null | {name, fileId} for the personal Sheet (recorded via "Manager Sheet").
 */
function edt_managerEdit(e, owner) {
  var range = e.range, sh = range.getSheet();
  // The manager's own file (Allo layout) starts its item rows one row higher (row 6) than the main tab (row 7).
  var b = edt_clip(range, owner ? CONFIG.ROWS.MGR_SUMMARY_HEADER : CONFIG.ROWS.MGR_SUMMARY_DATA, 9, 10);
  if (!b) return;
  var rows = [];
  for (var r = b.r1; r <= b.r2; r++) rows.push(r);
  var overrides = null;
  if (edt_isSingle(range) && e.value !== undefined) {
    overrides = {};
    overrides[b.r1] = range.getColumn() === 9 ? { action: e.value } : { note: e.value };
  }
  var now = new Date();
  var got = withLock(function () {
    var Ld = syn_loadState();
    if (owner && !per_isCurrent(Ld.state.team, owner.email, 'Manager')) {
      sh.getRange(b.r1, 11, b.n, 1).setValue('✗ This Sheet is no longer updated');
      return true;
    }
    var src = owner ? syn_readMgrSheet(sh) : null;
    var messages = syn_sweepActions(Ld.state, Ld.ctx, now, rows, overrides, src, owner ? 'Manager Sheet' : 'Manager View');
    var employees = [];
    Object.keys(messages).forEach(function (id) {
      var c = eng_findCycle(Ld.state, id);
      if (c && employees.indexOf(c.employee) === -1) employees.push(c.employee);
    });
    var opts = { personal: { employees: employees }, actionChanged: syn_actionChanged(Ld.state.events) };
    if (owner) {
      opts.perMgrMessages = {};
      opts.perMgrMessages[owner.fileId] = messages;
    } else {
      opts.mgrMessages = messages;
    }
    syn_commit(Ld.state, Ld.ctx, now, opts);
    return true;
  }, 10000);

  if (!got.ran) {
    var ids = sh.getRange(b.r1, 1, b.n, 1).getValues();
    sh.getRange(b.r1, 11, b.n, 1).setValues(ids.map(function (r) { return [syn_str(r[0]) ? SYN_QUEUED : '']; }));
  }
}

// ---------------------------------------------------------------- Task Master

/** Any input edit: give new rows a Task ID and create their cycles straight away. */
function edt_onTaskMasterEdit(e) {
  var range = e.range, sh = range.getSheet();
  var C0 = CONFIG.ROWS.TASKS_COL0;
  var b = edt_clip(range, CONFIG.ROWS.TASKS_DATA, C0, C0 + 7);
  if (!b) return;
  var got = withLock(function () {
    return runCheck(new Date(), { source: 'edit' }); // runCheck assigns the IDs first
  }, 10000);
  if (!got.ran) {
    var names = sh.getRange(b.r1, C0 + 1, b.n, 1).getValues();
    sh.getRange(b.r1, C0 + 8, b.n, 1).setValues(names.map(function (r) { return [syn_str(r[0]) ? SYN_QUEUED : '']; }));
  }
}

// ---------------------------------------------------------------- Start Here checkboxes

function edt_isEmail(v) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v);
}

function edt_onStartHereEdit(e) {
  var range = e.range, sh = range.getSheet();
  // The email box is merged (C9:D9): an edit there may report the whole merge, so use its top-left cell.
  if (range.getNumRows() === 1 && range.getCell(1, 1).getA1Notation() === CONFIG.SH.EMAIL) range = range.getCell(1, 1);
  if (!edt_isSingle(range)) return;
  var a1 = range.getA1Notation();
  var msg = sh.getRange(CONFIG.SH.MSG);

  if (a1 === CONFIG.SH.EMAIL) {
    var typed = syn_str(range.getValue());
    msg.setValue(!typed ? 'Ready — test emails will go to the Sheet owner.'
      : edt_isEmail(typed) ? 'Ready — test emails will go to ' + typed + '.'
        : '✗ "' + typed + '" doesn\'t look like an email address — please check cell ' + CONFIG.SH.EMAIL + '.');
    return;
  }
  if (a1 !== CONFIG.SH.RUN_TESTS && a1 !== CONFIG.SH.RUN_CHECK) return;
  if (range.getValue() !== true) return;

  try {
    if (a1 === CONFIG.SH.RUN_TESTS) {
      var email = syn_str(sh.getRange(CONFIG.SH.EMAIL).getValue());
      if (email && !edt_isEmail(email)) {
        msg.setValue('✗ "' + email + '" doesn\'t look like an email address — fix cell ' + CONFIG.SH.EMAIL + ' and tick again.');
        return;
      }
      msg.setValue('Running all tests… (about 20 s)');
      SpreadsheetApp.flush();
      // Longer wait than other edits: a timer run may be finishing.
      var t = withLock(function () { return tst_runAllTests(email); }, 30000);
      if (!t.ran) msg.setValue('Busy with an automatic check — please tick again in a minute.');
      else {
        var r = t.result || {};
        msg.setValue(r.message || ('Tests finished ' + fmtTime(new Date()) + ': ' + r.passed + '/' + r.total + ' PASS.'));
      }
    } else {
      msg.setValue('Running the live check…');
      SpreadsheetApp.flush();
      var c = withLock(function () { return runCheck(new Date(), { source: 'manual' }); }, 30000);
      msg.setValue(c.ran ? edt_checkMessage(c.result) : 'Busy with an automatic check — please tick again in a minute.');
    }
  } catch (err) {
    msg.setValue('✗ Something went wrong: ' + syn_errText(err) + ' (details in the Log).');
    syn_logError('Start Here ' + a1, err);
  } finally {
    range.setValue(false);
  }
}

/** "Live check at 14:22: 0 new cycles · 0 completions · 0 emails sent — nothing new, nothing sent twice ✓" */
function edt_checkMessage(r) {
  r = r || {};
  var m = r.emails || {};
  var parts = [syn_plural(r.created || 0, 'new cycle'), syn_plural(r.completed || 0, 'completion'),
    syn_plural(m.sent || 0, 'email') + ' sent'];
  if (m.logged) parts.push(m.logged + ' written to the Log (Email mode = Log only)');
  if (m.deferred) parts.push(m.deferred + ' deferred (daily email quota)');
  if (m.failed) parts.push(m.failed + ' failed (see the Log)');
  var idle = !r.created && !r.completed && !m.sent && !m.logged && !m.deferred && !m.failed;
  return 'Live check at ' + fmtTime(new Date()) + ': ' + parts.join(' · ') +
    (idle ? ' — nothing new, nothing sent twice ✓' : ' — tick again: a second run finds nothing new.');
}

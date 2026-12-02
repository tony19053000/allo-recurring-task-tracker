/**
 * WebApp.gs — the "Record action" page behind the email button (ARCHITECTURE.md §8).
 * Please don't edit — use the Start Here checkboxes.
 *
 * Link format: <web app URL>?items=<cycleId>.<token>,<cycleId>.<token>
 * Two steps on purpose (open → Confirm): email scanners that pre-open links can't record
 * a fake acknowledgement. Test items (IDs starting "X-") live in Script Properties
 * TEST_SNAPSHOT, never in Cycle History.
 */

var WEB_SNAPSHOT_KEY = 'TEST_SNAPSHOT';
var WEB_MAX_ITEMS = 60;

var WEB_STATUS_STYLE = {
  'Upcoming': ['#e8f0fe', '#1a56b8'],
  'Due today': ['#fff2cc', '#7a5900'],
  'Overdue': ['#f4cccc', '#a50e0e'],
  'Manager alerted': ['#fce5cd', '#8a4b00'],
  'Escalated': ['#cc0000', '#ffffff'],
  'Done ✓': ['#d9ead3', '#1e5b24'],
  'Done late': ['#d9ead3', '#1e5b24'],
  'Missed': ['#efefef', '#5f6368'],
  'Excused': ['#efefef', '#5f6368']
};

// ---------------------------------------------------------------- entry points

function doGet(e) {
  try {
    var items = web_parseItems(e && e.parameter && e.parameter.items);
    if (!items.length) return web_render('invalid', {});
    var now = new Date();
    var found = web_lookup(items, now);
    if (!found.valid.length) return web_render('invalid', {});
    var postUrl = web_selfUrl();
    if (!postUrl) return web_render('invalid', { setup: true });
    return web_render('form', {
      items: found.valid.map(function (v) { return web_itemView(v.cycle, v.key, v.now); }),
      skipped: items.length - found.valid.length,
      isTest: found.valid.some(function (v) { return v.test; }),
      fromLead: e.parameter.src === 'lead',
      postUrl: postUrl,
      managerUrl: found.managerUrl
    });
  } catch (err) {
    web_logError('doGet', err);
    return web_render('error', { message: String(err && err.message || err) });
  }
}

function doPost(e) {
  try {
    var p = (e && e.parameter) || {};
    var count = Math.min(Number(p.n) || 0, WEB_MAX_ITEMS);
    var fromLead = p.src === 'lead';
    var reqs = [];
    for (var i = 0; i < count; i++) {
      var parsed = web_parseItems(p['k' + i]);
      if (!parsed.length) continue;
      reqs.push({ id: parsed[0].id, token: parsed[0].token, action: String(p['a' + i] || '').trim(),
        note: String(p['n' + i] || '').trim(), lead: fromLead });
    }
    if (!reqs.length) return web_render('invalid', {});

    var now = new Date();
    var live = reqs.filter(function (r) { return !web_isTestId(r.id); });
    var test = reqs.filter(function (r) { return web_isTestId(r.id); });
    var results = [];
    var managerUrl = '';

    var locked = withLock(function () {
      if (live.length) {
        var res = web_applyLive(live, now);
        results = results.concat(res.results);
        managerUrl = res.managerUrl;
      }
      if (test.length) results = results.concat(web_applyTest(test, now));
      return true;
    }, 20000);
    if (!locked.ran) return web_render('busy', {});

    if (!results.some(function (r) { return r.verified; })) return web_render('invalid', {});
    return web_render('done', {
      results: results,
      isTest: !live.length,
      managerUrl: managerUrl
    });
  } catch (err) {
    web_logError('doPost', err);
    return web_render('error', { message: String(err && err.message || err) });
  }
}

/** True only when the link's token matches the cycle's stored token. */
function web_verify(cycle, token) {
  if (!cycle || !cycle.token || token === null || token === undefined) return false;
  var a = String(cycle.token), b = String(token);
  if (a.length < 8 || a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

// ---------------------------------------------------------------- items

/** 'A.tok,B.tok' → [{id, token}] (bad pieces dropped, max WEB_MAX_ITEMS). */
function web_parseItems(raw) {
  var out = [];
  String(raw || '').split(',').forEach(function (piece) {
    var s = piece.trim();
    try { s = decodeURIComponent(s); } catch (err) { /* keep as is */ }
    var dot = s.lastIndexOf('.');
    if (dot <= 0 || dot === s.length - 1) return;
    var id = s.slice(0, dot), token = s.slice(dot + 1);
    if (!/^[A-Za-z0-9_\-]{3,80}$/.test(id) || !/^[A-Za-z0-9]{8,64}$/.test(token)) return;
    if (out.length < WEB_MAX_ITEMS && !out.some(function (x) { return x.id === id; })) out.push({ id: id, token: token });
  });
  return out;
}

function web_isTestId(id) {
  return /^X-/.test(String(id));
}

/** Finds and verifies items. Returns {valid:[{cycle, key, test, now}], managerUrl}. */
function web_lookup(items, now) {
  var valid = [], managerUrl = '';
  var live = items.filter(function (it) { return !web_isTestId(it.id); });
  var test = items.filter(function (it) { return web_isTestId(it.id); });
  if (live.length) {
    var loaded = syn_loadState();
    live.forEach(function (it) {
      var c = eng_findCycle(loaded.state, it.id);
      if (web_verify(c, it.token)) valid.push({ cycle: c, key: it.id + '.' + it.token, test: false, now: now });
    });
    managerUrl = web_managerUrl(loaded.state, valid.map(function (v) { return v.cycle; }));
  }
  if (test.length) {
    var snap = web_loadSnapshot();
    if (snap) {
      var simNow = snap.simNow || now;
      test.forEach(function (it) {
        var c = eng_findCycle(snap, it.id);
        if (web_verify(c, it.token)) valid.push({ cycle: c, key: it.id + '.' + it.token, test: true, now: simNow });
      });
    }
  }
  return { valid: valid, managerUrl: managerUrl };
}

/** Plain object for one card on the page. */
function web_itemView(c, key, now) {
  var status = eng_displayStatus(c, now);
  var style = WEB_STATUS_STYLE[status] || ['#efefef', '#3c4043'];
  var lateEnd = eng_isDone(c) && eng_isDate(c.completedAt) ? c.completedAt : now;
  var late = eng_isDate(c.dueAt) && lateEnd > c.dueAt ? eng_fmtDuration(lateEnd - c.dueAt) + ' late' : '';
  var outcome = eng_isDone(c)
    ? c.state + (eng_isDate(c.completedAt) ? ' · ' + eng_fmtDateTime(c.completedAt) : '')
    : c.state === ENGINE_STATES.OPEN ? 'Not done yet' : c.state;
  return {
    key: key,
    employee: c.employee,
    task: c.task,
    due: eng_isDate(c.dueAt) ? eng_fmtDateTime(c.dueAt) : '',
    late: late,
    status: status,
    statusBg: style[0],
    statusFg: style[1],
    outcome: outcome,
    action: c.managerAction || '',
    actionAt: eng_isDate(c.actionAt) ? eng_fmtDateTime(c.actionAt) : '',
    actionVia: c.actionVia || '',
    note: c.actionNote || '',
    escalation: c.escalationReason || '',
    proofType: c.proofType || ''
  };
}

// ---------------------------------------------------------------- applying actions

/** Live items: load, verify, apply, save, re-render, log. Runs inside the lock. */
function web_applyLive(reqs, now) {
  var loaded = syn_loadState();
  var state = loaded.state;
  if (!state.events) state.events = [];
  var start = state.events.length;
  var results = [], changed = false;

  reqs.forEach(function (r) {
    var c = eng_findCycle(state, r.id);
    if (!web_verify(c, r.token)) {
      results.push({ verified: false, ok: false, label: r.id, message: 'Link not valid for this task — skipped' });
      return;
    }
    var label = c.employee + ' · ' + c.task;
    if (!r.action) {
      results.push({ verified: true, ok: true, skipped: true, label: label, message: 'No change' });
      return;
    }
    var kept = web_keepManagerAction(c, r, label);
    if (kept) { results.push(kept); return; }
    var res = eng_applyAction(state, r.id, r.action, r.note, r.lead ? 'Leadership email' : 'Email button', now);
    if (res.ok) changed = true;
    results.push({ verified: true, ok: res.ok, label: label, message: res.message });
  });

  log_addEvents(state.events.slice(start));
  if (changed) {
    syn_saveCycles(state);
    // Personal Sheets: the manager's file + the employees whose items changed.
    var employees = [];
    reqs.forEach(function (r) {
      var c = eng_findCycle(state, r.id);
      if (c && employees.indexOf(c.employee) === -1) employees.push(c.employee);
    });
    syn_renderAll(state, now, loaded.ctx, { personal: { employees: employees },
      actionChanged: syn_actionChanged(state.events.slice(start)) });
  }
  log_flush(loaded.ctx && loaded.ctx.ss);
  var mine = reqs.map(function (r) { return eng_findCycle(state, r.id); }).filter(function (c) { return c; });
  return { results: results, managerUrl: web_managerUrl(state, mine) };
}

/** From the leadership email, an action the manager already recorded is never replaced. */
function web_keepManagerAction(c, r, label) {
  if (!r.lead || !c.managerAction) return null;
  return { verified: true, ok: true, skipped: true, label: label,
    message: 'Kept the manager\'s action: ' + c.managerAction + ' (not changed from the leadership email)' };
}

/** Test items: apply to TEST_SNAPSHOT and note the live click on the T5 row. */
function web_applyTest(reqs, now) {
  var snap = web_loadSnapshot();
  var results = [];
  if (!snap) {
    return reqs.map(function (r) {
      return { verified: false, ok: false, label: r.id, message: 'Test data expired — run the tests again' };
    });
  }
  var done = [];
  reqs.forEach(function (r) {
    var c = eng_findCycle(snap, r.id);
    if (!web_verify(c, r.token)) {
      results.push({ verified: false, ok: false, label: r.id, message: 'Link not valid for this task — skipped' });
      return;
    }
    var label = c.employee + ' · ' + c.task + ' (test)';
    if (!r.action) {
      results.push({ verified: true, ok: true, skipped: true, label: label, message: 'No change' });
      return;
    }
    // Real click time, so the evidence shows when the reviewer pressed it.
    var kept = web_keepManagerAction(c, r, label);
    if (kept) { results.push(kept); return; }
    var res = eng_applyAction(snap, r.id, r.action, r.note, r.lead ? 'Leadership email' : 'Email button', now);
    if (res.ok) done.push(r.action.charAt(0).toUpperCase() + r.action.slice(1).toLowerCase());
    results.push({ verified: true, ok: res.ok, label: label, message: res.message });
  });

  if (done.length) {
    snap.events = [];
    web_saveSnapshot(snap.cycles, { simNow: snap.simNow, reviewer: snap.reviewer, savedAt: snap.savedAt });
    var text = 'Live click ✓ ' + done.join(', ') + ' at ' + fmtTime(now) + ' via email';
    web_markT5(text);
    log_add('TEST_RESULT', reqs.map(function (r) { return r.id; }).join(', '), '', 'T5 ' + text + ' (test copy only)');
    log_flush();
  }
  return results;
}

/** Puts the live-click line at the start of the T5 Evidence cell on Start Here. */
function web_markT5(text) {
  var sh = getSheet(CONFIG.TABS.START);
  var row0 = CONFIG.SH.TEST_FIRST_ROW, col0 = CONFIG.SH.TEST_FIRST_COL;
  var width = CONFIG.HEADERS.START_TESTS.length;
  var values = sh.getRange(row0, col0, 20, width).getValues();
  var evCol = CONFIG.HEADERS.START_TESTS.indexOf('Evidence');
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][0]).trim() !== 'T5') continue;
    var old = String(values[i][evCol] || '').replace(/^Live click ✓[^·]*·\s*/, '');
    sh.getRange(row0 + i, col0 + evCol).setValue(text + ' · ' + old);
    return true;
  }
  return false;
}

// ---------------------------------------------------------------- test snapshot

/**
 * Saves test cycles to Script Properties. meta: {simNow, reviewer, savedAt}.
 * Dates are stored as ISO text and restored by web_loadSnapshot.
 */
function web_saveSnapshot(cycles, meta) {
  meta = meta || {};
  var data = {
    savedAt: (meta.savedAt ? new Date(meta.savedAt) : new Date()).toISOString(),
    simNow: meta.simNow ? new Date(meta.simNow).toISOString() : null,
    reviewer: meta.reviewer || '',
    cycles: cycles
  };
  PropertiesService.getScriptProperties().setProperty(WEB_SNAPSHOT_KEY, JSON.stringify(data));
}

/** {cycles, simNow, reviewer, savedAt, events:[]} with Dates restored, or null. */
function web_loadSnapshot() {
  var raw = PropertiesService.getScriptProperties().getProperty(WEB_SNAPSHOT_KEY);
  if (!raw) return null;
  var data;
  try { data = JSON.parse(raw); } catch (err) { return null; }
  var toDate = function (v) { return v ? new Date(v) : null; };
  (data.cycles || []).forEach(function (c) {
    ENGINE_CYCLE_DATE_KEYS.forEach(function (k) { c[k] = toDate(c[k]); });
  });
  return {
    cycles: data.cycles || [],
    simNow: toDate(data.simNow),
    reviewer: data.reviewer || '',
    savedAt: toDate(data.savedAt),
    events: []
  };
}

// ---------------------------------------------------------------- rendering

/** page: 'form' | 'done' | 'invalid' | 'busy' | 'error'. */
function web_render(page, data) {
  var t = HtmlService.createTemplateFromFile('AckPage');
  t.page = page;
  t.data = data || {};
  var titles = { form: 'Record action', done: 'Action recorded', invalid: 'Link not valid', busy: 'Busy — try again', error: 'Something went wrong' };
  return t.evaluate()
    .setTitle('Allo Tasks · ' + (titles[page] || 'Record action'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/** The URL the form posts back to. */
function web_selfUrl() {
  var u = '';
  try { u = String(loadSettings().settings.webAppUrl || '').trim(); } catch (err) { u = ''; }
  if (!u) {
    try { u = ScriptApp.getService().getUrl() || ''; } catch (err2) { u = ''; }
  }
  return u.split('?')[0];
}

function web_tabUrl(tab) {
  try {
    if (typeof syn_sheetUrl === 'function') return syn_sheetUrl(tab) || '';
  } catch (err) { /* ignore */ }
  try { return getSS().getUrl(); } catch (err2) { return ''; }
}

/**
 * The manager's personal Sheet (Manager View tab) when it exists, else the main tab. Also the
 * main tab when every item is a "Main-Sheet-only" task (personal Sheets don't show those).
 */
function web_managerUrl(state, cycles) {
  try {
    var skip = ((state.settings && state.settings.mainOnlyTasks) || []).map(function (x) { return String(x).toUpperCase(); });
    var mainOnly = skip.length && cycles && cycles.length && cycles.every(function (c) {
      return skip.indexOf(String(c.taskId).toUpperCase()) !== -1;
    });
    var u = !mainOnly && typeof per_urls === 'function' ? per_urls(state.team).manager : '';
    if (u) return u;
  } catch (err) { /* fall back */ }
  return web_tabUrl(CONFIG.TABS.MGR);
}

function web_logError(where, err) {
  try {
    log_add('ERROR', '', '', 'Web app ' + where + ': ' + String(err && err.message || err));
    log_flush();
  } catch (ignore) { /* the page still renders */ }
}

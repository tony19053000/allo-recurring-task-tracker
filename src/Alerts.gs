/**
 * Alerts.gs — sends the digests the Engine has claimed (ARCHITECTURE.md §7) and builds
 * their HTML. Please don't edit — use the Start Here checkboxes.
 *
 * Emails are inline-styled tables (max 640px) so they look right in Gmail on desktop and
 * mobile. All user text goes through alr_esc.
 */

var ALR_LOG_EVENT = { EMP: 'REMINDER_SENT', MGR: 'MGR_ALERT_SENT', LEAD: 'LEAD_ESC_SENT', MGR_RESOLVED: 'MGR_RESOLVED_SENT',
  LEAD_RESOLVED: 'LEAD_RESOLVED_SENT' };

// Employee digest: one Log line per item, by kind (Engine ENGINE_EMP_KINDS).
var ALR_EMP_EVENT = { NEW_TASK: 'NEW_TASK_SENT', ACTED: 'ACTION_NOTICE_SENT', OVERDUE: 'OVERDUE_SENT',
  DUE: 'REMINDER_SENT', UPCOMING: 'UPCOMING_SENT' };

// Employee digest sections: subject word, heading, short explanation.
var ALR_EMP_SECTIONS = {
  NEW_TASK: { subject: 'New task', title: 'New task assigned to you', color: '#1a73e8',
    note: 'The owner added this recurring task for you. Each cycle appears in your Sheet before it is due.' },
  ACTED: { subject: 'Manager update', title: 'Your manager recorded an action', color: '#e37400',
    note: 'Your manager looked at a late task and recorded what happens next.' },
  OVERDUE: { subject: 'Overdue', title: 'Overdue — not done by the due time', color: '#c5221f',
    note: 'Please finish it and enter the proof as soon as you can.' },
  DUE: { subject: 'Due today', title: 'Due today', color: '#f9ab00',
    note: 'Enter the proof in the Proof column when you finish.' },
  UPCOMING: { subject: 'Upcoming', title: 'Coming up', color: '#188038',
    note: 'This task is now in your Sheet. You can do it any time before the due date.' }
};

// Allo palette (same as the Sheet tabs; ALLO in Personal.gs).
var ALR_COLORS = {
  ink: '#333333', dark: '#222222', muted: '#777777', faint: '#888888', line: '#dedede', bg: '#f4f4f4',
  brand: '#A6CE39', cream: '#FBE6BF', blue: '#1a73e8', red: '#DA3F3F', redTint: '#FBEAEA', amber: '#D2861A',
  green: '#3A8735', grey: '#777777'
};

var ALR_FONT = 'Montserrat,Arial,Helvetica,sans-serif';
var ALR_LOGO = 'https://alloinnoware.com/cdn/shop/files/allo-logo_d87af41a-0c19-4c9b-b68a-b1ac0b8b4643.png?v=1780302795&width=300';

// Label pill [background, text] by the label colour a template passes.
var ALR_PILLS = {
  amber: ['#FAECD7', '#D2861A'], red: ['#FBEAEA', '#DA3F3F'], green: ['#D1ECCF', '#3A8735'], grey: ['#EEEEEE', '#555555']
};
var ALR_PILL_OF = { '#D2861A': 'amber', '#e37400': 'amber', '#f9ab00': 'amber', '#DA3F3F': 'red', '#c5221f': 'red',
  '#3A8735': 'green', '#188038': 'green' };

// The four escalation groups, in display order. `match` tests the stored reason text.
var ALR_LEAD_GROUPS = [
  { key: 'blocker', title: 'Blocker raised by manager', color: '#c5221f',
    note: 'The manager says this needs leadership help to unblock.',
    match: function (r) { return /^blocker/i.test(r); } },
  { key: 'chased', title: 'Not done — manager chased', color: '#e37400',
    note: 'The manager followed up, but the task is still not done.',
    match: function (r) { return /manager chased/i.test(r); } },
  { key: 'noActOpen', title: 'Manager did not act — task still not done', color: '#c5221f',
    note: 'No manager action was recorded by the deadline and the task is still open.',
    match: function (r) { return /did not act — task still not done/i.test(r); } },
  { key: 'noActDone', title: 'Manager did not act — task done late', color: '#5f6368',
    note: 'The employee finished late, but no manager action was recorded by the deadline.',
    match: function (r) { return /did not act \(task done/i.test(r); } }
];

// ---------------------------------------------------------------- sending

/**
 * Sends (or logs) each claimed email. opts: {test, toOverride, now, settings, onDone(email, 'sent'|'reverted')}.
 * Live mode logs REMINDER_SENT / MGR_ALERT_SENT / LEAD_ESC_SENT per cycle; on a deferral or
 * failure it reverts the claim so the next run retries (the caller saves again if reverted > 0).
 * Test mode: '[TEST] ' subject, every recipient replaced by toOverride, claims never touched.
 * Returns {sent, logged, deferred, failed, reverted, results:[{level, subject, to, status, error}]}.
 */
function alr_sendEmails(state, emails, opts) {
  opts = opts || {};
  var out = { sent: 0, logged: 0, deferred: 0, failed: 0, reverted: 0, results: [] };
  if (!emails || !emails.length) return out;

  var test = !!opts.test;
  var s = opts.settings || state.settings;
  var ctx = alr_context(state, opts);
  var quota = null;
  try { quota = MailApp.getRemainingDailyQuota(); } catch (err) { quota = null; }

  emails.forEach(function (email) {
    var msg = alr_buildMessage(email, ctx);
    var to = test ? [opts.toOverride] : alr_unique(email.to);
    var cc = test ? [] : alr_unique(email.cc).filter(function (x) { return to.indexOf(x) === -1; });
    to = to.filter(function (x) { return x; });
    var result = { level: email.level, subject: msg.subject, to: to.join(', '), status: '', error: '' };
    out.results.push(result);
    var ids = email.cycles.map(function (c) { return c.cycleId; }).join(', ') ||
      (email.items || []).map(function (i) { return i.taskId || ''; }).join(', ');

    var fail = function (event, details) {
      if (!test) {
        eng_revertClaim(state, email);
        out.reverted++;
      }
      log_add(event, email.cycles && email.cycles.length === 1 ? email.cycles[0].cycleId : '', email.employee || '', details);
      if (opts.onDone) opts.onDone(email, 'reverted');
    };

    if (!to.length) {
      result.status = 'failed';
      result.error = 'No recipient';
      out.failed++;
      fail('ERROR', 'No recipient for "' + msg.subject + '" — check the Team list on Settings');
      return;
    }

    if (s.emailMode === 'Log only') {
      result.status = 'logged';
      out.logged++;
      log_add('EMAIL_LOGGED_ONLY', '', email.employee || '',
        msg.subject + ' → ' + to.concat(cc).join(', ') + ' · items: ' + ids);
      return;
    }

    var need = to.length + cc.length;
    var reserve = test ? 0 : (Number(s.quotaReserve) || 0);
    if (quota !== null && quota < need + reserve) {
      result.status = 'deferred';
      out.deferred++;
      fail('EMAIL_DEFERRED', 'Daily email allowance low (' + quota + ' left, need ' + need +
        ' + reserve ' + reserve + '). Will retry next run: ' + msg.subject);
      return;
    }

    try {
      var mail = { to: to.join(','), subject: msg.subject, htmlBody: msg.html, body: msg.text,
        name: s.senderName || 'Allo Task Tracker' };
      if (cc.length) mail.cc = cc.join(',');
      MailApp.sendEmail(mail);
      if (opts.onDone) opts.onDone(email, 'sent');
      if (quota !== null) quota -= need;
      result.status = 'sent';
      out.sent++;
    } catch (err) {
      result.status = 'failed';
      result.error = String(err && err.message || err);
      out.failed++;
      fail('ERROR', 'Email failed (' + result.error + '): ' + msg.subject + ' · will retry next run');
      return;
    }

    if (test) return;
    var who = to.concat(cc).join(', ');
    if (email.level === 'EMP' && email.items) {
      alr_shown(email).forEach(function (it) {
        log_add(ALR_EMP_EVENT[it.kind] || 'REMINDER_SENT', it.cycle ? it.cycle.cycleId : '', email.employee || '',
          'To ' + who + ' · ' + (it.reason || it.kind));
      });
      return;
    }
    email.cycles.forEach(function (c) {
      var reason = (email.reasons || {})[c.cycleId] || '';
      log_add(ALR_LOG_EVENT[email.level], c.cycleId, c.employee, 'To ' + who + (reason ? ' · ' + reason : ''));
    });
  });
  return out;
}

/** Everything the templates need besides the email itself. */
function alr_context(state, opts) {
  var s = opts.settings || state.settings;
  var team = state.team || state.settings.team || [];
  var url = function (tab) {
    try {
      if (typeof syn_sheetUrl === 'function') return syn_sheetUrl(tab) || '';
    } catch (err) { /* fall through */ }
    try { return getSS().getUrl(); } catch (err2) { return ''; }
  };
  // Personal Sheets (when they exist): the manager's file and each employee's own file.
  var personal = { manager: '', employees: {} };
  try {
    if (typeof per_urls === 'function') personal = per_urls(team);
  } catch (err3) { /* fall back to the main Sheet's tabs */ }
  return {
    now: opts.now || new Date(),
    test: !!opts.test,
    settings: state.settings,                 // the rules the cycles were built with
    webAppUrl: alr_webAppUrl(s),
    myTasksUrl: url(CONFIG.TABS.MY),
    managerUrl: personal.manager || url(CONFIG.TABS.MGR),
    mainManagerUrl: url(CONFIG.TABS.MGR),
    employeeUrls: personal.employees || {},
    mainOnlyTasks: (state.settings && state.settings.mainOnlyTasks) || [],
    team: team,
    tasks: state.tasks || []
  };
}

/** Settings "Web app URL", else the current deployment's URL. */
function alr_webAppUrl(s) {
  var u = s && s.webAppUrl ? String(s.webAppUrl).trim() : '';
  if (u) return u;
  try { return ScriptApp.getService().getUrl() || ''; } catch (err) { return ''; }
}

/** True when every item is a "Main-Sheet-only" task: personal Sheets don't show those. */
function alr_mainOnly(email, ctx) {
  var skip = (ctx.mainOnlyTasks || []).map(function (x) { return String(x).toUpperCase(); });
  return !!skip.length && email.cycles.length > 0 && email.cycles.every(function (c) {
    return skip.indexOf(String(c.taskId).toUpperCase()) !== -1;
  });
}

/** The employee's personal Sheet when it exists and shows these tasks, else the main All Tasks tab. */
function alr_myTasksUrl(email, ctx) {
  var own = email.employee && ctx.employeeUrls ? ctx.employeeUrls[email.employee] : '';
  return (own && !alr_mainOnly(email, ctx) ? own : '') || ctx.myTasksUrl;
}

/** Name of the tab the reminder links to: "My Tasks" (personal Sheet) or "All Tasks" (main). */
function alr_myTasksName(email, ctx) {
  return alr_myTasksUrl(email, ctx) === ctx.myTasksUrl ? CONFIG.TABS.MY : 'My Tasks';
}

/** Manager's personal Sheet, or the main Action Overview when the items are main-only tasks. */
function alr_managerUrl(email, ctx) {
  return alr_mainOnly(email, ctx) ? (ctx.mainManagerUrl || ctx.managerUrl) : ctx.managerUrl;
}

/** Name of the tab that link opens: "Action Center" (manager's own file) or "Action Overview" (main Sheet). */
function alr_managerTab(email, ctx) {
  var u = alr_managerUrl(email, ctx);
  return u && u !== ctx.mainManagerUrl ? 'Action Center' : CONFIG.TABS.MGR;
}

/** True when an employee digest holds only due-day reminders (the original reminder email). */
function alr_onlyDue(email) {
  return !email.items || alr_shown(email).every(function (i) { return i.kind === 'DUE'; });
}

/** Employee-digest items that are shown (a "quiet" item is claimed but not shown). */
function alr_shown(email) {
  return (email.items || []).filter(function (i) { return !i.quiet; });
}

/** [{kind, n}] for an employee digest, in display order. */
function alr_empCounts(email) {
  var n = {};
  alr_shown(email).forEach(function (i) { n[i.kind] = (n[i.kind] || 0) + 1; });
  return ENGINE_EMP_KINDS.filter(function (k) { return n[k]; }).map(function (k) { return { kind: k, n: n[k] }; });
}

/** {subject, html, text} for one claimed email. */
function alr_buildMessage(email, ctx) {
  var n = email.cycles.length;
  var day = eng_fmtDate(ctx.now);
  var subject, html;
  var tasks = function (word) { return n + ' ' + word + (n === 1 ? '' : 's'); };
  var only = '';
  if (n === 1) only = String(email.cycles[0].task || '');
  else if (email.level === 'EMP' && email.items && email.items.length === 1) {
    var it0 = email.items[0];
    only = String(it0.cycle ? it0.cycle.task : (it0.task ? it0.task.name : ''));
  }
  var what = function (word) { return only ? only : tasks(word); };
  if (email.level === 'EMP' && alr_onlyDue(email)) {
    subject = 'Allo · Due today: ' + what('task') + ' — ' + day;
    html = alr_reminderHtml(email, ctx);
  } else if (email.level === 'EMP') {
    var counts = alr_empCounts(email);
    subject = 'Allo · ' + (counts.length === 1 && only
      ? ALR_EMP_SECTIONS[counts[0].kind].subject + ': ' + only
      : counts.map(function (k) { return ALR_EMP_SECTIONS[k.kind].subject + ': ' + k.n; }).join(' · ')) + ' — ' + day;
    html = alr_employeeHtml(email, ctx);
  } else if (email.level === 'LEAD_RESOLVED') {
    subject = 'Allo · Resolved after escalation: ' + what('task') + ' closed — ' + day;
    html = alr_leadResolvedHtml(email, ctx);
  } else if (email.level === 'MGR') {
    subject = 'Allo · Manager alert: ' + tasks('task') + ' pending — ' + day;
    html = alr_managerHtml(email, ctx);
  } else if (email.level === 'MGR_RESOLVED') {
    subject = 'Allo · Resolved: ' + what('task') + ' done — ' + day;
    html = alr_resolvedHtml(email, ctx);
  } else {
    subject = 'Allo · ESCALATION: ' + tasks('task') + ' need' + (n === 1 ? 's' : '') + ' leadership — ' + day;
    html = alr_leadershipHtml(email, ctx);
  }
  if (ctx.test) subject = '[TEST] ' + subject;
  return { subject: subject, html: html, text: alr_plainText(email, ctx, subject) };
}

/** Plain-text twin of the HTML (for clients that can't show HTML). */
function alr_plainText(email, ctx, subject) {
  var lines = [subject, ''];
  if (email.level === 'EMP' && email.items) {
    alr_shown(email).forEach(function (it) {
      var name = it.cycle ? it.cycle.task : (it.task ? it.task.name : it.taskId);
      lines.push('- ' + ALR_EMP_SECTIONS[it.kind].subject + ' · ' + name + (it.reason ? ' · ' + it.reason : ''));
    });
  } else {
    email.cycles.forEach(function (c) {
      var reason = (email.reasons || {})[c.cycleId] || '';
      lines.push('- ' + c.employee + ' · ' + c.task + ' · due ' + eng_fmtDateTime(c.dueAt) + (reason ? ' · ' + reason : ''));
    });
  }
  lines.push('');
  if (email.level === 'EMP') {
    lines.push('Enter the proof on ' + alr_myTasksName(email, ctx) + ': ' + alr_myTasksUrl(email, ctx));
  } else if (email.level === 'MGR_RESOLVED' || email.level === 'LEAD_RESOLVED') {
    lines.push('No action needed. Full history: ' + alr_managerUrl(email, ctx));
  } else {
    if (ctx.webAppUrl && email.level !== 'LEAD') lines.push('Record action: ' + alr_actionUrl(email, ctx));
    lines.push(alr_managerTab(email, ctx) + ': ' + alr_managerUrl(email, ctx));
  }
  return lines.join('\n');
}

// ---------------------------------------------------------------- templates

/** Employee reminder: their tasks due today + a link to their personal Sheet (or All Tasks). */
function alr_reminderHtml(email, ctx) {
  var C = ALR_COLORS;
  var name = email.employee || alr_namesFor(email.to, ctx.team, 'Employee') || 'there';
  var tab = alr_myTasksName(email, ctx);
  var n = email.cycles.length;
  var rows = email.cycles.map(function (c) {
    var task = alr_taskOf(ctx, c.taskId);
    var hint = task && task.hint ? task.hint : (eng_isTicket(c.proofType) ? 'Enter the Ticket ID' : 'Paste the message you posted');
    return [
      alr_cellMain(c.task, c.frequency),
      alr_cell('<b>' + alr_esc(eng_fmtTime(c.dueAt)) + '</b>', 'nowrap'),
      alr_cell(alr_esc(c.proofType) + '<div style="color:' + C.muted + ';font-size:12px;margin-top:2px;">' + alr_esc(hint) + '</div>')
    ];
  });
  var body =
    alr_p('Hi ' + alr_esc(name) + ',') +
    alr_p('You have <b>' + n + ' task' + (n === 1 ? '' : 's') + '</b> due today. When you finish, enter the proof in the ' +
      '<b>Proof</b> cell on <b>' + alr_esc(tab) + '</b>. That one entry completes the task — no other sheet to update.') +
    alr_table(['Task', 'Due', 'Proof needed'], rows) +
    alr_button('Open ' + tab, alr_myTasksUrl(email, ctx), C.blue) + alr_syncNote() +
    alr_p('<span style="color:' + C.muted + ';font-size:13px;">If a task is not done by its due time, your manager is told automatically within the hour.</span>');
  return alr_shell({
    ctx: ctx, preheader: n + ' task' + (n === 1 ? '' : 's') + ' due today — enter the proof on ' + tab + '.',
    label: 'Reminder', labelColor: C.blue, title: 'Due today: ' + n + ' task' + (n === 1 ? '' : 's'),
    subtitle: eng_fmtDate(ctx.now), body: body
  });
}

/** Manager digest (L1): what's late, one button, and what to do by the deadline. */
function alr_managerHtml(email, ctx) {
  var C = ALR_COLORS;
  var n = email.cycles.length;
  var rows = email.cycles.map(function (c) {
    var late = eng_fmtDuration(ctx.now - c.dueAt);
    var missed = c.state === ENGINE_STATES.MISSED;
    return [
      alr_cell('<b>' + alr_esc(c.employee) + '</b>'),
      alr_cellMain(c.task, c.frequency + (c.flag ? ' · ⚑ ' + c.flag : '')),
      alr_cell(alr_esc(eng_fmtDate(c.dueAt)) + '<br><b>' + alr_esc(eng_fmtTime(c.dueAt)) + '</b>', 'nowrap'),
      alr_cell('<span style="color:' + C.red + ';font-weight:800;">' + alr_esc(late) + '</span>' +
        (missed ? '<div style="color:' + C.muted + ';font-size:12px;">missed</div>' : ''), 'nowrap', C.redTint),
      alr_cell(alr_esc(c.proofType))
    ];
  });
  var deadline = alr_earliestL2(email.cycles, ctx.settings);
  var by = deadline ? eng_fmtTime(deadline) + ' ' + eng_fmtDate(deadline) : '12:00 next working day';
  var managerName = alr_namesFor(email.to, ctx.team, 'Manager');

  var body =
    alr_p('Hi ' + alr_esc(managerName || 'there') + ',') +
    alr_p('<b>' + n + ' task' + (n === 1 ? ' was' : 's were') + '</b> not completed on time. Please look at each one and record what you did.') +
    alr_table(['Employee', 'Task', 'Due', 'How late', 'Proof needed'], rows) +
    (ctx.webAppUrl ? alr_button('Record action', alr_actionUrl(email, ctx), C.blue) +
      alr_center('<span style="color:' + C.muted + ';font-size:12px;">Opens a short form: pick an action per task, then press Confirm.</span>') : '') +
    alr_actionBox(by) +
    alr_p('<span style="font-size:13px;color:' + C.muted + ';">' + (alr_managerTab(email, ctx) === 'Action Center'
      ? 'Prefer the Sheet? Use the <b>Action</b> column on ' + alr_link('Action Center', alr_managerUrl(email, ctx)) + ' — same result.'
      : 'Current state: ' + alr_link('Action Overview', alr_managerUrl(email, ctx)) + '.') + '</span>');
  return alr_shell({
    ctx: ctx, preheader: n + ' overdue — record Chased, Excused or Blocker by ' + by + '.',
    label: 'Manager alert', labelColor: C.amber, title: n + ' task' + (n === 1 ? '' : 's') + ' pending',
    subtitle: eng_fmtDate(ctx.now) + ' · action needed by ' + by, body: body
  });
}

/** Leadership digest (L2): grouped by reason, with the manager's action state. */
function alr_leadershipHtml(email, ctx) {
  var C = ALR_COLORS;
  var n = email.cycles.length;
  var reasons = email.reasons || {};
  var groups = ALR_LEAD_GROUPS.map(function (g) { return { g: g, cycles: [] }; });
  var other = { g: { title: 'Other', color: C.grey, note: '' }, cycles: [] };
  email.cycles.forEach(function (c) {
    var r = String(reasons[c.cycleId] || c.escalationReason || '');
    var hit = groups.filter(function (x) { return x.g.match(r); })[0];
    (hit || other).cycles.push(c);
  });
  groups.push(other);

  var sections = groups.filter(function (x) { return x.cycles.length; }).map(function (x) {
    var rows = x.cycles.map(function (c) {
      return [
        alr_cell('<b>' + alr_esc(c.employee) + '</b>'),
        alr_cellMain(c.task, c.frequency),
        alr_cell(alr_esc(eng_fmtDate(c.dueAt)) + '<br><b>' + alr_esc(eng_fmtTime(c.dueAt)) + '</b>', 'nowrap'),
        alr_cell(alr_managerState(c)),
        alr_cell(alr_taskState(c))
      ];
    });
    return '<div style="margin:22px 0 8px 0;border-left:4px solid ' + x.g.color + ';padding:2px 0 2px 10px;">' +
      '<div style="font-size:15px;font-weight:bold;color:' + C.ink + ';">' + alr_esc(x.g.title) +
      ' <span style="color:' + C.muted + ';font-weight:normal;">(' + x.cycles.length + ')</span></div>' +
      (x.g.note ? '<div style="font-size:13px;color:' + C.muted + ';margin-top:2px;">' + alr_esc(x.g.note) + '</div>' : '') +
      '</div>' + alr_table(['Employee', 'Task', 'Due', 'Manager action', 'Task now'], rows);
  }).join('');

  var leaderName = alr_namesFor(email.to, ctx.team, 'Leadership');
  var body =
    alr_p('Hi ' + alr_esc(leaderName || 'there') + ',') +
    alr_p('<b>' + n + ' task' + (n === 1 ? '' : 's') + '</b> reached leadership because the manager deadline passed without a resolution, ' +
      'or the manager asked for help. The manager is copied.') +
    sections +
    // Info-only for leadership (user decision 1 Dec 21:45): no Record action button.
    alr_box('#f1f3f4', C.grey,
      '<b>This is the final step.</b> No further emails will be sent for these tasks. ' +
      'Their current state is always live on ' + alr_link(alr_managerTab(email, ctx), alr_managerUrl(email, ctx)) + '.');
  return alr_shell({
    ctx: ctx, preheader: n + ' escalated task' + (n === 1 ? '' : 's') + ' need leadership attention.',
    label: 'Escalation', labelColor: C.red, title: n + ' task' + (n === 1 ? '' : 's') + ' escalated',
    subtitle: eng_fmtDate(ctx.now), body: body
  });
}

/**
 * Employee digest (one per employee per run): one section per kind — new task, manager action,
 * overdue, due today, coming up. Same frame and tables as the other emails.
 */
function alr_employeeHtml(email, ctx) {
  var C = ALR_COLORS;
  var name = email.employee || alr_namesFor(email.to, ctx.team, 'Employee') || 'there';
  var tab = alr_myTasksName(email, ctx);
  var counts = alr_empCounts(email);
  var total = alr_shown(email).length;
  var sub = function (t) { return '<div style="color:' + C.muted + ';font-size:12px;margin-top:2px;">' + alr_esc(t) + '</div>'; };
  var proofCell = function (c, task) {
    var hint = task && task.hint ? task.hint : (eng_isTicket(c ? c.proofType : task && task.proofType) ? 'Enter the Ticket ID' : 'Paste the message you posted');
    return alr_cell(alr_esc(c ? c.proofType : (task ? task.proofType : '')) + sub(hint));
  };
  var when = function (d) { return alr_cell(alr_esc(eng_fmtDate(d)) + '<br><b>' + alr_esc(eng_fmtTime(d)) + '</b>', 'nowrap'); };
  var meaning = { Chased: 'Please finish it and enter the proof.', Excused: 'No need to do this one — it is closed.',
    Blocker: 'Raised with leadership as a blocker; you will hear what to do next.' };

  var sections = counts.map(function (k) {
    var sec = ALR_EMP_SECTIONS[k.kind];
    var items = alr_shown(email).filter(function (i) { return i.kind === k.kind; });
    var head, rows;
    if (k.kind === 'NEW_TASK') {
      head = ['Task', 'First due', 'Proof needed'];
      rows = items.map(function (i) {
        var t = i.task || alr_taskOf(ctx, i.taskId) || {}, c = i.cycle;
        return [alr_cellMain(t.name || (c && c.task) || i.taskId, t.frequency || (c && c.frequency) || ''),
          c ? when(c.dueAt) : alr_cell('—'), proofCell(c, t)];
      });
    } else if (k.kind === 'ACTED') {
      head = ['Task', 'Was due', 'Manager action', 'What it means'];
      rows = items.map(function (i) {
        var c = i.cycle;
        return [alr_cellMain(c.task, c.frequency), when(c.dueAt),
          alr_cell('<b>' + alr_esc(c.managerAction) + '</b>' + (c.actionNote ? sub('“' + c.actionNote + '”') : '')),
          alr_cell(alr_esc(meaning[c.managerAction] || ''))];
      });
    } else if (k.kind === 'OVERDUE') {
      head = ['Task', 'Was due', 'Manager'];
      rows = items.map(function (i) {
        var c = i.cycle, told = eng_isDate(c.managerAlertedAt) || !eng_isDate(i.alertAt) || ctx.now >= i.alertAt;
        return [alr_cellMain(c.task, c.frequency), when(c.dueAt),
          alr_cell(told ? 'Has been told' : 'Told at <b>' + alr_esc(eng_fmtTime(i.alertAt)) + '</b> if still not done', 'nowrap')];
      });
    } else {
      head = ['Task', 'Due', 'Proof needed'];
      rows = items.map(function (i) {
        var c = i.cycle;
        return [alr_cellMain(c.task, c.frequency), when(c.dueAt), proofCell(c, alr_taskOf(ctx, c.taskId))];
      });
    }
    return '<div style="margin:22px 0 8px 0;border-left:4px solid ' + sec.color + ';padding:2px 0 2px 10px;">' +
      '<div style="font-size:15px;font-weight:bold;color:' + C.ink + ';">' + alr_esc(sec.title) +
      ' <span style="color:' + C.muted + ';font-weight:normal;">(' + k.n + ')</span></div>' +
      '<div style="font-size:13px;color:' + C.muted + ';margin-top:2px;">' + alr_esc(sec.note) + '</div>' +
      '</div>' + alr_table(head, rows);
  }).join('');

  var one = counts.length === 1 ? ALR_EMP_SECTIONS[counts[0].kind] : null;
  var title = one ? one.title.split(' — ')[0] : total + ' updates for you';
  var body =
    alr_p('Hi ' + alr_esc(name) + ',') +
    alr_p('Here is what changed for your tasks. Proofs are entered in the <b>Proof</b> column on <b>' + alr_esc(tab) + '</b>.') +
    sections +
    alr_button('Open ' + tab, alr_myTasksUrl(email, ctx), C.blue) + alr_syncNote();
  return alr_shell({
    ctx: ctx, preheader: counts.map(function (k) { return ALR_EMP_SECTIONS[k.kind].subject + ': ' + k.n; }).join(' · '),
    label: one ? one.subject : 'Update', labelColor: one ? one.color : C.blue, title: title,
    subtitle: eng_fmtDate(ctx.now), body: body
  });
}

/** Leadership "resolved": items that were escalated to leadership are now done. No action needed. */
function alr_leadResolvedHtml(email, ctx) {
  var C = ALR_COLORS;
  var n = email.cycles.length;
  var rows = email.cycles.map(function (c) {
    var late = eng_isDate(c.completedAt) && eng_isDate(c.dueAt) && c.completedAt > c.dueAt
      ? 'late by ' + eng_fmtDuration(c.completedAt - c.dueAt) : 'on time';
    return [
      alr_cell('<b>' + alr_esc(c.employee) + '</b>'),
      alr_cellMain(c.task, c.escalationReason || ''),
      alr_cell(alr_esc(eng_fmtDateTime(c.escalatedAt)), 'nowrap'),
      alr_cell('<span style="color:' + C.green + ';font-weight:bold;">' + alr_esc(eng_fmtDateTime(c.completedAt)) + '</span>' +
        '<div style="color:' + C.muted + ';font-size:12px;">' + alr_esc(late) + '</div>', 'nowrap'),
      alr_cell(alr_managerState(c))
    ];
  });
  var leaderName = alr_namesFor(email.to, ctx.team, 'Leadership');
  var body =
    alr_p('Hi ' + alr_esc(leaderName || 'there') + ',') +
    alr_p('<b>' + n + ' task' + (n === 1 ? '' : 's') + '</b> escalated to you earlier ' + (n === 1 ? 'has' : 'have') +
      ' now been completed.') +
    alr_table(['Employee', 'Task', 'Escalated', 'Done at', 'Manager action'], rows) +
    alr_p('<span style="font-size:13px;color:' + C.muted + ';">No action needed. Current state: ' +
      alr_link(alr_managerTab(email, ctx), alr_managerUrl(email, ctx)) + '.</span>');
  return alr_shell({
    ctx: ctx, preheader: n + ' escalated task' + (n === 1 ? '' : 's') + ' now done — no action needed.',
    label: 'Resolved', labelColor: C.green, title: 'Resolved after escalation: ' + n + ' task' + (n === 1 ? '' : 's'),
    subtitle: eng_fmtDate(ctx.now), body: body
  });
}

// ---------------------------------------------------------------- template pieces

/** Manager "resolved": items the manager was alerted about are now done. No action needed. */
function alr_resolvedHtml(email, ctx) {
  var C = ALR_COLORS;
  var n = email.cycles.length;
  var at = function (d) {
    if (!eng_isDate(d)) return '';
    return eng_ymd(d) === eng_ymd(ctx.now) ? eng_fmtTime(d) : eng_fmtDateTime(d);
  };
  var rows = email.cycles.map(function (c) {
    var late = eng_isDate(c.completedAt) && eng_isDate(c.dueAt) && c.completedAt > c.dueAt
      ? 'late by ' + eng_fmtDuration(c.completedAt - c.dueAt) : 'on time';
    var esc = eng_isDate(c.escalatedAt)
      ? '<div style="color:' + C.muted + ';font-size:12px;margin-top:4px;">Was escalated to leadership at ' +
        alr_esc(eng_fmtDateTime(c.escalatedAt)) + '</div>' : '';
    var proof = String(c.proof || '').replace(/\s+/g, ' ');
    return [
      alr_cell('<b>' + alr_esc(c.employee) + '</b>'),
      alr_cell('<b>' + alr_esc(c.task) + '</b>' + esc),
      alr_cell(alr_esc(eng_fmtDate(c.dueAt)) + '<br>' + alr_esc(eng_fmtTime(c.dueAt)), 'nowrap'),
      alr_cell(alr_esc(at(c.managerAlertedAt)), 'nowrap'),
      alr_cell('<span style="color:' + C.green + ';font-weight:bold;">' + alr_esc(at(c.completedAt)) + '</span>' +
        '<div style="color:' + C.muted + ';font-size:12px;">' + alr_esc(late) + '</div>', 'nowrap'),
      alr_cell(alr_esc(proof.length > 60 ? proof.slice(0, 60) + '…' : proof)),
      alr_cell(c.managerAction ? alr_esc(c.managerAction + ' ' + at(c.actionAt)) : '—', 'nowrap')
    ];
  });
  var managerName = alr_namesFor(email.to, ctx.team, 'Manager');
  var body =
    alr_p('Hi ' + alr_esc(managerName || 'there') + ',') +
    alr_p('Good news: <b>' + n + ' task' + (n === 1 ? '' : 's') + '</b> you were alerted about ' +
      (n === 1 ? 'has' : 'have') + ' now been completed.') +
    alr_table(['Employee', 'Task', 'Due', 'Alerted at', 'Done at', 'Proof', 'Your action'], rows) +
    alr_p('<span style="font-size:13px;color:' + C.muted + ';">No action needed. Full history is in ' +
      alr_link('your ' + alr_managerTab(email, ctx), alr_managerUrl(email, ctx)) + '.</span>');
  return alr_shell({
    ctx: ctx, preheader: n + ' alerted task' + (n === 1 ? '' : 's') + ' now done — no action needed.',
    label: 'Resolved', labelColor: C.green, title: 'Resolved: ' + n + ' task' + (n === 1 ? '' : 's'),
    subtitle: eng_fmtDate(ctx.now), body: body
  });
}

/** Outer frame: grey canvas, white card with a black frame, logo + label pill, title, green stripe. */
function alr_shell(o) {
  var C = ALR_COLORS;
  var pill = ALR_PILLS[ALR_PILL_OF[o.labelColor] || 'grey'];
  // o.preheader is accepted but not rendered: hidden preview text is a spam signal.
  var test = o.ctx.test
    ? '<tr><td style="background:#FAECD7;border-bottom:1px solid #D2861A;padding:12px 24px;font-size:13px;line-height:1.5;color:#7a4a00;">' +
      '<b>TEST EMAIL</b> from the built-in test suite (simulated time ' + alr_esc(eng_fmtDateTime(o.ctx.now)) + '). ' +
      'The button works: it records against the test copy only — live data is not touched.</td></tr>'
    : '';
  return '<!DOCTYPE html><html><head><meta charset="utf-8">' +
    '<meta name="viewport" content="width=device-width, initial-scale=1"></head>' +
    '<body style="margin:0;padding:0;background:' + C.bg + ';">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:' + C.bg + ';">' +
    '<tr><td align="center" style="padding:24px 10px;">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" ' +
    'style="max-width:640px;background:#ffffff;border:2px solid ' + C.dark + ';font-family:' + ALR_FONT + ';color:' + C.ink + ';">' +
    '<tr><td style="padding:18px 24px 10px 24px;">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>' +
    '<td width="120" valign="middle"><img src="' + ALR_LOGO + '" width="110" alt="allo" style="display:block;border:0;"></td>' +
    '<td valign="middle" align="right"><span style="display:inline-block;padding:4px 10px;background:' + pill[0] + ';color:' + pill[1] +
    ';font-size:11px;font-weight:800;letter-spacing:1px;">' + alr_esc(o.label.toUpperCase()) + '</span></td>' +
    '</tr></table></td></tr>' +
    '<tr><td style="padding:0 24px 4px 24px;font-size:24px;line-height:1.3;font-weight:800;color:' + C.dark + ';">' + alr_esc(o.title) + '</td></tr>' +
    '<tr><td style="padding:0 24px 16px 24px;font-size:13px;color:' + C.muted + ';">' + alr_esc(o.subtitle || '') + '</td></tr>' +
    '<tr><td style="height:4px;background:' + C.brand + ';font-size:0;line-height:0;">&nbsp;</td></tr>' + test +
    '<tr><td style="padding:20px 24px 6px 24px;font-size:14px;line-height:1.6;">' + o.body + '</td></tr>' +
    '<tr><td style="padding:12px 24px;border-top:1px solid ' + C.line + ';font-size:11px;line-height:1.5;color:' + C.faint + ';">' +
    'Allo Innoware · Recurring Task Tracker<br>Sent automatically. Each task is emailed at most once per level, so you will not get repeats.' +
    '</td></tr></table></td></tr></table></body></html>';
}

function alr_p(html) {
  return '<p style="margin:0 0 14px 0;">' + html + '</p>';
}

function alr_center(html) {
  return '<div style="text-align:center;margin:-12px 0 18px 0;">' + html + '</div>';
}

function alr_link(text, url) {
  if (!url) return alr_esc(text);
  return '<a href="' + alr_esc(url) + '" style="color:' + ALR_COLORS.green + ';text-decoration:none;font-weight:800;">' + alr_esc(text) + '</a>';
}

/** A data table: header labels + rows of pre-built <td> strings. */
function alr_table(headers, rows) {
  var C = ALR_COLORS;
  var head = headers.map(function (h) {
    return '<th align="left" bgcolor="' + C.brand + '" style="padding:8px;font-size:13px;font-weight:800;color:' + C.dark +
      ';border:1px solid ' + C.dark + ';background:' + C.brand + ';">' + alr_esc(h) + '</th>';
  }).join('');
  var body = rows.map(function (cells) { return '<tr>' + cells.join('') + '</tr>'; }).join('');
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" ' +
    'style="border-collapse:collapse;border:1px solid ' + C.dark + ';font-size:13px;line-height:1.4;margin:6px 0 4px 0;">' +
    '<tr>' + head + '</tr>' + body + '</table>';
}

function alr_cell(html, nowrap, bg) {
  return '<td valign="top" style="padding:9px 8px;border:1px solid ' + ALR_COLORS.line + ';' +
    (nowrap ? 'white-space:nowrap;' : '') + (bg ? 'background:' + bg + ';' : '') + '">' + html + '</td>';
}

/** Bold main line + small grey second line. */
function alr_cellMain(main, sub) {
  return alr_cell('<b>' + alr_esc(main) + '</b>' +
    (sub ? '<div style="color:' + ALR_COLORS.muted + ';font-size:12px;margin-top:2px;">' + alr_esc(sub) + '</div>' : ''));
}

/** Small line under the My Tasks button: emails go out first, the Sheet follows within one check. */
function alr_syncNote() {
  return '<div style="text-align:center;color:' + ALR_COLORS.muted + ';font-size:12px;margin:-10px 0 14px 0;">' +
    'Your Sheet updates within a few minutes. If you don\'t see this yet, refresh the page shortly.</div>';
}

/** A big tappable button that survives Gmail (table cell with bgcolor). Always Allo green; `color` is ignored. */
function alr_button(text, url, color) {
  if (!url) return '';
  var C = ALR_COLORS;
  return '<table role="presentation" cellpadding="0" cellspacing="0" border="0" align="center" style="margin:22px auto 18px auto;">' +
    '<tr><td align="center" bgcolor="' + C.brand + '" style="background:' + C.brand + ';">' +
    '<a href="' + alr_esc(url) + '" target="_blank" style="display:inline-block;padding:14px 40px;font-family:' + ALR_FONT + ';' +
    'font-size:15px;font-weight:800;letter-spacing:1px;color:' + C.dark + ';text-decoration:none;">' + alr_esc(text.toUpperCase()) + '</a>' +
    '</td></tr></table>';
}

/** Cream note box (the Allo footer colour). `bg` and `edge` are kept for callers but ignored. */
function alr_box(bg, edge, html) {
  return '<div style="background:' + ALR_COLORS.cream + ';padding:14px 16px;margin:8px 0 18px 0;' +
    'font-size:13px;line-height:1.55;">' + html + '</div>';
}

/** "What you need to do by …" with the three actions explained. */
function alr_actionBox(by) {
  var row = function (name, color, text) {
    return '<tr><td valign="top" style="padding:6px 10px 6px 0;white-space:nowrap;">' +
      '<span style="display:inline-block;min-width:70px;font-weight:800;color:' + color + ';">' + name + '</span></td>' +
      '<td valign="top" style="padding:6px 0;font-size:13px;line-height:1.45;">' + text + '</td></tr>';
  };
  return alr_box('#fef7e0', ALR_COLORS.amber,
    '<div style="font-size:13px;font-weight:800;letter-spacing:1px;color:' + ALR_COLORS.dark + ';margin-bottom:6px;">WHAT YOU NEED TO DO BY ' +
      alr_esc(String(by).toUpperCase()) + '</div>' +
    '<div style="margin-bottom:6px;">Record <b>one</b> action for each task:</div>' +
    '<table role="presentation" cellpadding="0" cellspacing="0" border="0">' +
    row('Chased', ALR_COLORS.green, 'You have spoken to them and it will be done. Leadership hears only if it is still not done by the deadline.') +
    row('Excused', ALR_COLORS.grey, 'Leave, portal down or not needed. Add a short reason. The cycle closes with no escalation.') +
    row('Blocker', ALR_COLORS.red, 'It needs leadership help. Escalates at the next check on a working day.') +
    '</table>' +
    '<div style="margin-top:8px;color:' + ALR_COLORS.muted + ';">No action by the deadline, or still not done → the task goes to leadership once.</div>');
}

/** "Chased · 18:40 via Email button" + note, or a red "No action recorded". */
function alr_managerState(c) {
  if (!c.managerAction) return '<span style="color:' + ALR_COLORS.red + ';font-weight:bold;">No action recorded</span>';
  var when = eng_isDate(c.actionAt) ? eng_fmtDateTime(c.actionAt) : '';
  return '<b>' + alr_esc(c.managerAction) + '</b>' +
    '<div style="color:' + ALR_COLORS.muted + ';font-size:12px;margin-top:2px;">' + alr_esc(when) +
    (c.actionVia ? ' · ' + alr_esc(c.actionVia) : '') + '</div>' +
    (c.actionNote ? '<div style="font-size:12px;margin-top:2px;">“' + alr_esc(c.actionNote) + '”</div>' : '');
}

function alr_taskState(c) {
  if (eng_isDone(c)) {
    return '<span style="color:' + ALR_COLORS.green + ';font-weight:bold;">' + alr_esc(c.state) + '</span>' +
      (eng_isDate(c.completedAt) ? '<div style="color:' + ALR_COLORS.muted + ';font-size:12px;">' + alr_esc(eng_fmtDateTime(c.completedAt)) + '</div>' : '');
  }
  var text = c.state === ENGINE_STATES.OPEN ? 'Still open' : c.state;
  return '<span style="color:' + ALR_COLORS.red + ';font-weight:bold;">' + alr_esc(text) + '</span>';
}

// ---------------------------------------------------------------- small helpers

/** webAppUrl?items=<cycleId>.<token>,… */
function alr_actionUrl(email, ctx) {
  if (!ctx.webAppUrl) return '';
  var items = email.cycles.map(function (c) {
    return encodeURIComponent(c.cycleId) + '.' + encodeURIComponent(c.token);
  }).join(',');
  // Leadership links are marked so the page records them as "Leadership email" and never
  // replaces an action the manager already recorded.
  return ctx.webAppUrl + (ctx.webAppUrl.indexOf('?') === -1 ? '?' : '&') + 'items=' + items +
    (email.level === 'LEAD' ? '&src=lead' : '');
}

/** Earliest leadership deadline among the cycles (or null). */
function alr_earliestL2(cycles, s) {
  var best = null;
  cycles.forEach(function (c) {
    if (!eng_isDate(c.dueAt)) return;
    var l2 = eng_cycleDeadlines(c, s).l2At;
    if (!best || l2 < best) best = l2;
  });
  return best;
}

/** Names of active team members in this role with these emails ("Rahul", "Rahul and Meera"). */
function alr_namesFor(emails, team, role) {
  var names = [];
  (team || []).forEach(function (p) {
    if (p.role !== role || p.active === false) return;
    if ((emails || []).indexOf(p.email) !== -1 && names.indexOf(p.name) === -1) names.push(p.name);
  });
  if (names.length > 2) return '';
  return names.join(' and ');
}

function alr_taskOf(ctx, taskId) {
  for (var i = 0; i < ctx.tasks.length; i++) if (ctx.tasks[i].id === taskId) return ctx.tasks[i];
  return null;
}

function alr_unique(list) {
  var out = [];
  (list || []).forEach(function (x) {
    x = String(x || '').trim();
    if (x && out.indexOf(x) === -1) out.push(x);
  });
  return out;
}

function alr_esc(v) {
  return String(v === null || v === undefined ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

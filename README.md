<h1 align="center">Recurring Task Tracking &amp; Escalation System</h1>

<p align="center">Recurring tasks, single-point completion, same-day manager alerts and leadership escalation, built on Google Sheets and Apps Script.</p>

<p align="center">
  <a href="#demo">Demo video</a> ·
  <a href="#quick-check-2-minutes">Try it</a> ·
  <a href="#how-it-works">How it works</a> ·
  <a href="#testing">Tests</a> ·
  <a href="#project-layout">Code</a> ·
  <a href="mailto:aayush19053000@gmail.com">Contact</a>
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Google%20Sheets-main%20interface-34A853.svg" alt="Google Sheets">
  <img src="https://img.shields.io/badge/Apps%20Script-V8-4285F4.svg" alt="Apps Script V8">
  <img src="https://img.shields.io/badge/tests-16%2F16%20passing-A6CE39.svg" alt="16 of 16 tests passing">
  <img src="https://img.shields.io/badge/status-live%20prototype-orange.svg" alt="Status: live prototype">
</p>

---

**Each employee sees only their own tasks and types the proof once. The system opens every new cycle by itself, emails the manager the same day when a deadline is missed, records what the manager did about it, and tells leadership once if the task is still unresolved at noon the next working day. It never creates a cycle or sends an email twice.**

Built by Aayush Kumar as the Allo Innoware AI Operations assignment.

```
Task assigned ─► Employee emailed ─► Deadline missed ─► Manager alerted (same day)
      ─► Manager acts: Chased / Excused / Blocker ─► Leadership told once ─► Resolved
```

## Contents

- [Demo](#demo)
- [Why this design](#why-this-design)
- [How it works](#how-it-works)
- [Three separate Sheets](#three-separate-sheets)
- [Daily task completion](#daily-task-completion)
- [Alert and escalation timing (SLA)](#alert-and-escalation-timing-sla)
- [Never twice](#never-twice)
- [Reliability](#reliability)
- [Testing](#testing)
- [Quick check (2 minutes)](#quick-check-2-minutes)
- [Project layout](#project-layout)
- [Deploy your own copy](#deploy-your-own-copy)
- [Limits and next steps](#limits-and-next-steps)
- [About](#about)

## Demo

- **Demo video (3 min):** https://drive.google.com/file/d/19HBFyXkILtD7uLDRQ6uJEgOmgPn1cxRf/view
- **Design note, Sheets and code (Drive folder):** https://drive.google.com/drive/folders/1U8gCWS5if55geu3_OW6zt9YT28JE_Caz

The video was recorded live on the real system with deadlines set minutes apart. Normal times are in the Settings tab.

## Why this design

A small team has recurring work on different cycles: a daily WhatsApp update and portal tickets every 7, 15 and 30 days. The goal is a system where the employee works from one place, nobody calculates dates, the manager hears about misses the same day, and leadership hears only about what management did not resolve.

| Principle | What it means here |
|---|---|
| One place for the employee | The only thing an employee types is the proof, in one cell of their own Sheet. |
| Nothing manual | Cycles, due dates, alerts, escalation and the views are all done by the script. |
| Each person sees only their data | Admin, employee and manager each have their own Sheet. |
| Decisions, not just acknowledgements | The manager records Chased, Excused or Blocker, which tells the system what to do next. |
| Never twice | Every cycle and every email has a key, so repeated runs change nothing. |

## How it works

| Step | What happens | Who |
|---|---|---|
| 1. **Assign** | The admin adds a row in Task Master: task, employee, frequency, proof type, start date. | Admin |
| 2. **Notify** | The task appears in the employee's own Sheet, and they get a "New task" email with a link. | Script |
| 3. **Miss** | The due time passes with no proof. The employee gets an "Overdue" email and the row turns red. | Script |
| 4. **Alert** | One hour later, the manager gets one alert email for all their late tasks. | Script |
| 5. **Act** | The manager presses **Record action** in the email (a small web page that works on a phone) or uses the Action Center, and picks Chased, Excused or Blocker with a note. | Manager |
| 6. **Escalate** | If the task is still not done or excused at 12:00 the next working day, leadership gets one email. A Blocker goes at the next check. | Script |
| 7. **Resolve** | The employee types the proof. The row turns green, the manager and leadership each get one short closing note, and the next cycle is already in place. | Employee, script |

A time-driven check runs every 10 minutes. Edits are picked up immediately by an on-edit trigger.

## Three separate Sheets

| Sheet | Who | What they see and do |
|---|---|---|
| **Main Sheet (Admin)** | Operations admin | Start Here (guide and tests), All Tasks, Action Overview, Task Master, Settings, Log, Cycle History |
| **Employee Sheet** (one per person) | Each employee | My Tasks (pending tasks, the Proof cell) and My History |
| **Manager Sheet** | The manager | Action Center, Daily Task Completion Tracking, Team Overview, Completion Log, Team Performance |

- All three run on **one central Apps Script project**, so there is a single copy of the code. The personal Sheets contain no code and no formulas.
- Every tab is protected except the input cells. An employee cannot open the manager's Sheet.
- Adding an employee in Settings creates, shares and protects their Sheet automatically.

## Daily task completion

A daily task such as "share the operations update in the WhatsApp group" produces no Ticket ID. The method: after posting in WhatsApp, the employee **pastes the same message into the Proof cell**. That one paste completes the task. The script stores the text and the time, and the manager sees it in the Daily Task Completion Tracking box.

| Option | Effort | What it proves |
|---|---|---|
| Tick a "Done" box | 1 click | Nothing; anyone can tick it |
| **Paste the message text (chosen)** | 1 paste | The real words that were posted, with a time |
| Paste a message link | Not possible | WhatsApp group messages have no shareable link |
| Screenshot | 4 to 5 steps | Stronger, but slow every day |
| WhatsApp bot | None | Needs a WhatsApp Business API setup; a future step |

Text shorter than 10 characters ("ok", "done") is rejected, and text identical to the previous day's is accepted but flagged for the manager.

## Alert and escalation timing (SLA)

| | Daily task | Portal tasks (7 / 15 / 30 days) |
|---|---|---|
| Shows in My Tasks | That working day | 3 days before it is due |
| Due | 11:00 | 17:00 |
| Manager alert, same day | 12:00 | 18:00 |
| Manager records an action by | 12:00 the next working day | 12:00 the next working day |
| Leadership, once | 12:00 the next working day if still not done or excused; a Blocker goes at the next check on a working day | same |
| Never done | Missed at 23:59 | Missed when the next cycle falls due |

- **Chased:** the manager spoke to the employee. Leadership hears only if it is still not done at the leadership deadline.
- **Excused:** leave, portal down or not needed; a reason is required and the cycle closes with no escalation.
- **Blocker:** the manager needs leadership's help; it escalates at the next check.
- If the manager records nothing, the leadership email says the manager did not act and copies the manager.
- Working days are Monday to Saturday; holidays are listed in Settings. Every time above is editable in Settings.

## Never twice

- Each cycle's ID is the task ID plus its scheduled date, checked before every insert.
- Each email has a sent-once key per cycle and level, saved before it is sent. If a send fails, the key is released and the next run retries.
- One script lock covers every writer: the timer, edits, the web page and the tests.
- Ticking **Run a live check** twice on Start Here shows it: the second run reports `0 emails sent`.

## Reliability

- **Missed timer runs:** each rule asks "is it time, and has this not been done yet?", so the next run catches up. After a longer outage, missing cycles are rebuilt (up to 14 days back) and reported in one digest.
- **Google time limits:** each check sends its emails first and redraws the Sheets only while time remains; a view that did not fit is drawn on the next run.
- **Wrong input:** proof cells are plain text, short proofs are rejected with a reason, and a multi-line WhatsApp paste is joined back into one cell.
- **Everything leaves a trace:** the Log lists every event, including errors, and Cycle History keeps one row per cycle.

## Testing

One checkbox on Start Here runs **16 scenarios** on a test team and a simulated clock, using the same rules engine as the live system, in about 20 seconds. It never touches real tasks.

| From the brief | | Edge cases | |
|---|---|---|---|
| T1 | A finished cycle closes; the next one opens | E1 | Nothing is due on a Sunday or holiday |
| T2 | Proof typed once, saved everywhere | E2 | A Sunday due date moves to Monday |
| T3 | Pasted WhatsApp text counts as done, with time | E3 | Finishing late keeps the next due date |
| T4 | Manager emailed the same day | E4 | Wrong or empty proof rejected, with a reason |
| T5 | Manager action and task status recorded | E5 | Skipped daily update: Missed, next day opens |
| T6 | Leadership emailed once if still not done | E6 | Same WhatsApp text two days running is flagged |
| T7 | Alerts and escalation go at the right times only | E7 | An inactive task creates and sends nothing |
| T8 | Repeated runs create and send nothing twice | E8 | After downtime: missed cycles once, one digest |

The rules engine (`Engine.gs`) has no Google calls inside, so the same code also runs in an offline Node harness during development.

## Quick check (2 minutes)

With Editor access to the main Sheet:

1. Open the Sheet. It opens on **Start Here**.
2. Type your email in the box at the top of **How to test it**.
3. Tick **Run all tests**. The table fills with `16/16 PASS`, and two [TEST] emails are sent to you (they can take a few minutes and may land in Spam).
4. In the [TEST] manager email, press **Record action**, pick an action and confirm. The T5 row shows `Live click ✓`.
5. Tick **Run a live check**, wait for the status line, then tick it again. The second run sends `0 emails`.

## Project layout

```
src/
├── Engine.gs        Rules: cycles, due dates, alerts, escalation (no Google calls)
├── Sync.gs          The 10-minute check: read, apply rules, send, redraw
├── Alerts.gs        Builds and sends every email
├── Edits.gs         Handles typing: proofs, manager actions, Task Master edits
├── Personal.gs      Creates, shares and draws each person's own Sheet
├── WebApp.gs        The Record action web page (server side)
├── AckPage.html     The Record action web page (what the manager sees)
├── Core.gs          Shared settings, helpers and the Log
├── Setup.gs         Builds the tabs, protections and triggers
├── Tests.gs         The 16 in-Sheet test scenarios
├── Logo.gs          The logo used on Start Here
└── appsscript.json  Time zone, web app access, permissions
```

| Trigger | Function | When |
|---|---|---|
| Time-driven | `heartbeat` | Every 10 minutes |
| On edit (installable) | `handleEdit` | When anyone edits the main Sheet or a personal Sheet |
| Web app | `doGet` / `doPost` | When a manager opens and confirms the Record action page |

## Deploy your own copy

1. Create a Google Sheet and open **Extensions → Apps Script**.
2. Copy the files from `src/` into the project (or push them with [clasp](https://github.com/google/clasp): `clasp push`).
3. Run `setup()` once from the editor and approve the permissions. It builds the tabs, protections and triggers.
4. Deploy as a web app (**Execute as: me**, **Who has access: anyone**) for the Record action page.
5. Fill in **Settings** (team, times, holidays) and add tasks in **Task Master**.

## Limits and next steps

- **Email from a free Gmail account:** about 100 recipients a day, and first emails to new addresses can land in Spam. Running the same script from a Google Workspace account gives higher limits and better delivery.
- **Timing:** checks run every 10 minutes, so an email can go up to 10 minutes after its rule time.
- **Scope:** the daily proof is self-declared (a WhatsApp Business bot could confirm it), and Ticket IDs are checked for length and reuse only, not against the portal. "Every 30 days" means 30 calendar days.

## About

Built by **Aayush Kumar** (B.Tech CSE, NIT Agartala).

- Email: [aayush19053000@gmail.com](mailto:aayush19053000@gmail.com)
- GitHub: [github.com/tony19053000](https://github.com/tony19053000)

# Design notes – daily task method, SLA timing and duplicate control

This document explains the reasoning behind the main design choices. It covers the two written
deliverables in the assignment: **Daily Task Completion Tracking** and **Manager Alerts & Leadership
Escalation (SLA)**.

---

## 1. Daily task completion (Test 3)

**The problem:** the daily task ("share the operations update in the WhatsApp group") produces no
Ticket ID, and Google Sheets cannot read a WhatsApp group.

**The method, from the employee's side (one place, three steps):**

1. Open their row on `Task_Board` (or "My Tasks" in the App) and type today's update in the proof box.
2. Click **Post to WhatsApp**. WhatsApp opens with the same text already filled in, so they choose the
   Ops group and press Send. They don't type the update twice.
3. Tick **Done** (or click **Mark Done** in the App).

**What the system records:** the update text is the proof. `Completion_Log` stores who, when, the full
text, and whether it was on time. The next daily cycle (the next working day) is created automatically.

**Checks the system applies:**
- The update must be at least 15 characters, so "done" or "ok" is rejected.
- If nothing is recorded by the end of the day, `runMonitor` closes that day as **MISSED**, logs it,
  alerts the manager and opens the next day's cycle. A missed day can't be filled in later.

**Why this method:** it adds no work. The employee writes the update once, and the same text goes to
WhatsApp and to the log. The manager also sees the actual content of each day's update in one place,
not just a "yes".

**Known limitation, stated honestly:** the system can't prove the message reached the WhatsApp group.
It only records what the employee says they posted. To cover this:
- the logged text and the WhatsApp message are the same text, so the manager can compare them with
  the group at a glance, and a weekly spot-check of a few days is enough;
- if stronger proof is needed later, the proof box can take a link to a screenshot of the posted
  message, or the team can switch to the WhatsApp Business API. That needs a paid account, so it's out
  of scope for this prototype.

---

## 2. Manager alert and leadership escalation timing (Tests 4–7)

All timings are settings on the `Config` sheet, so they can be changed without editing code.

| Step | When | Who gets it | Why |
|---|---|---|---|
| Task becomes overdue | At its due time (e.g. 18:00 for portal tasks, 11:00 for the daily update) | – | The due time is the agreed deadline. |
| **Manager alert** | At the first monitor run after the due time, i.e. **within 30 min** (`ALERT_GRACE_MIN` = 0) | Manager (and the employee, if their email is filled in on `Task_Master`) | The brief asks for a *same-day* email. A 30-minute check is frequent enough for that, and stays well within Apps Script's daily trigger quota. |
| **Manager must acknowledge** | Within **4 h** of the alert (`ACK_SLA_HOURS`) | Manager acts on `Manager_Console` / App | 4 hours is half a working day. An alert sent at 18:30 can be handled first thing the next morning, but one ignored all day can't hide until the next week. |
| **Escalation – no acknowledgement** | Alert + 4 h, if not acknowledged | Leadership | If the manager hasn't even looked at it, the follow-up process has failed, and leadership should know the same day. |
| **Escalation – still not done** | Alert + **24 h** (`RESOLVE_SLA_HOURS`), even if acknowledged | Leadership | Acknowledging isn't the same as fixing. 24 hours gives one full working day after the alert to finish a portal task. Longer than that, and a 7-day task is losing a significant part of its cycle. |
| **Escalation – manager asks** | Next monitor run after the manager picks "Escalate to leadership now" | Leadership | The manager can escalate early when they know the issue is serious. |

**What the manager is expected to do (Test 5):** follow up with the employee. Then, on
`Manager_Console` (or in the App), choose a **Manager Action** (Followed up / Deadline extended /
Reassigned / Escalate now), optionally add a remark, and tick **Acknowledged**. The system stamps who
acknowledged and when, so ticking without choosing an action is rejected. When the employee later
completes the task, the same row shows "Task Completed At" and the status becomes "Resolved", so the
manager doesn't need to update anything again.

**Avoiding unnecessary repeated emails:**
- **One consolidated manager email per run**, listing every newly overdue task, not one email per
  task. A bad day produces one email, not ten.
- **Each task cycle is alerted at most once and escalated at most once.** The alert and escalation
  times are stored on the cycle's row in `Manager_Console`, and a row that already has a time is never
  emailed again.
- **No repeated reminders after an escalation.** Once leadership has been told, the issue is tracked
  on `Manager_Console`. Repeating the email every 30 minutes would only teach people to ignore it.
- **Completed tasks are never escalated.** Every escalation check first confirms the task is still
  open.
- **The monitor checks on every run whether it has already done each step**, so running it again at
  the same moment changes nothing (Test 8).

---

## 3. No duplicate work or records (Tests 2 and 8)

- **One row per task** on `Task_Board`. A completed cycle is replaced in place by the next cycle, so
  the employee never sees two rows for the same task.
- **One `Completion_Log` entry per cycle.** The cycle ID (Task ID + due date) is checked before
  writing, so a double click or a double trigger writes only once.
- **Each Ticket ID can be used only once.** Reusing an old ticket for a new cycle is rejected.
- **One `Manager_Console` row per overdue cycle,** looked up by its cycle ID.
- **Only one run at a time.** The edit trigger, the 30-minute monitor and the App all use a shared
  lock, so two runs can't write at the same time.

---

## 4. Who completed the task

| Where it was completed | What is recorded as "Completed By" |
|---|---|
| `Task_Board` in the Sheet, signed-in user | The editor's Google email (from the edit event) |
| App, signed-in user | Their Google email |
| App, not signed in | The name selected in the App's employee filter, marked "(selected in App UI)" |
| Neither available | The assigned employee, clearly marked "(assignee …)" so it's not mistaken for a verified identity |

To get a verified email every time, deploy the web app with **Execute as: User accessing the web app**
and **Who has access: Anyone within the organisation**.

---

## 5. Working days

- **Daily tasks** are due only on the days listed in `WORKING_DAYS` (Mon–Sat by default).
- **7/15/30-day tasks** with "Working days only = Yes" follow a fixed schedule (first due date + N,
  + 2N, …). A date that falls on a non-working day moves to the next working day. The schedule itself
  doesn't shift, so dates don't drift one day later each cycle.

---

## 6. Prototype limits

- **Access:** the web app link has no login of its own. Anyone with the link can mark tasks done or
  change settings. For real use, restrict access to the organisation (see section 4).
- **Timing:** Apps Script time triggers run "about every 30 minutes", not at an exact minute. An alert
  can therefore arrive up to about 30–45 minutes after the due time.
- **Late due times:** a task due very late at night (after about 23:30) could be alerted just after
  midnight. The example tasks are due at 11:00 and 18:00.

---

## 7. How the tests prove it

Run **⚙️ Task System → Run self-check (Tests 1–8)** in the Sheet, or **App → History → Run
Self-Check**. The self-check:
- creates temporary tasks X1–X5;
- moves a simulated clock through each scenario (before due, after due, +3.5 h, +4.25 h, +23.5 h,
  +24.25 h, and repeated runs);
- counts the emails it *would* send, without sending any;
- deletes the temporary rows when it finishes.

The full result for each test (scenario, expected, actual, PASS/FAIL) is written to the
**`Test_Results`** tab of the Sheet and shown in App → History.

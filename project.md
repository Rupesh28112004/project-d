# Recurring Task Tracking & Escalation System

**Built for:** Allo Innoware, AI Operations / Founder's Office assignment
**Built with:** Google Sheets + Google Apps Script (no paid tools)

- **Google Sheet:** https://docs.google.com/spreadsheets/d/1idZYdV8ZhTXgH2XupbF1gMb7IBwV6EswLZI7d-fVLdg/edit
- **Code (GitHub):** https://github.com/Rupesh28112004/project-d

---

## 1. The problem
An e-commerce company has workers who must do repeating tasks (daily, every 7, 15 or 30 days).
People forget, the manager has to chase everyone by hand, and the bosses never know about delays.

## 2. The solution: one Google Sheet that watches everything

**Example team**

| Task | Who | How often | Proof |
|---|---|---|---|
| Daily Operations Update – post in WhatsApp Ops group | Ravi Sharma (Employee A) | Every day by 11:00 | The update text |
| Amazon Seller Central – stock & price sync | Sonu Patel (Employee B) | Every 7 days | Ticket ID |
| Flipkart returns & claims reconciliation | Amit Verma (Employee C) | Every 15 days | Ticket ID |
| Monthly payment settlement check (Amazon + Flipkart) | Neha Gupta (Employee D) | Every 30 days | Ticket ID |
| Myntra listing quality audit | Amit Verma (Employee C) | Every 7 days | Ticket ID |

- **Manager:** Priya Mehta
- **Leadership:** the founder's office

## 3. How it works (step by step)
1. **The owner adds a task** in `Task_Master` by filling only 3 fields: *Task name*, *Who*, *How often*. The task appears on the worker's `Task_Board` immediately.
2. **The worker** opens `Task_Board` and sees the task. 🟢 green = not due yet, 🟡 yellow = due today, 🔴 red = late. They type the Ticket ID (or the daily update text) and tick **Done**. That is the only thing they do.
3. **The sheet** then records **who** did it, **when**, and the **proof**, marks it *On time* or *Late*, and creates the **next cycle** with the next due date by itself.
4. **Daily WhatsApp task (no ticket ID):** the worker types the update once in the sheet, taps the 📲 button to post the same text in the group, and ticks Done. The text is the proof. If nothing is done all day, the sheet marks that day **MISSED** and opens a new task for the next working day.
5. **Every 30 minutes** the sheet checks itself automatically.

## 4. Alert & escalation rules (SLA)

| When | What happens |
|---|---|
| Deadline passes | Within 30 min, **ONE email to the manager** (same day) |
| Manager action | Within **4 h**: choose an action (e.g. "Followed up with employee") and tick **Acknowledged** in `Manager_Console`. The sheet records who acknowledged and when |
| Manager silent for 4 h | **Email to leadership** |
| Task still not done 24 h after the alert | **Email to leadership** |
| Task gets done | Alert becomes ✅ *Resolved* and all emails stop |

**Why these times:** 4 h means the manager reacts on the same working day, and 24 h gives the worker one full working day to finish.

## 5. No duplicates, no spam
- Maximum **1 manager email and 1 leadership email per task cycle**.
- The same Ticket ID cannot be used twice, and wrong or empty proof is rejected with a message.
- Clicking Done twice saves only 1 record.
- Running the check many times creates nothing new.

## 6. Sheets in the file

| Sheet | For | Purpose |
|---|---|---|
| Start Here | Everyone | Simple guide |
| Task_Board | Workers | The only place they work |
| Manager_Dashboard | Manager | Everyone at a glance |
| Manager_Console | Manager | Alerts and acknowledgement |
| Task_Master | Owner | Add or stop tasks |
| Completion_Log | System | History: who, when, proof, on time or late |
| Email_Log | System | Every email sent |
| Run_Log | System | Every automatic check |
| Test_Results | Reviewers | Proof that the tests passed |
| Config | Owner | Emails, time limits, working days |

## 7. Proof it works: all 8 required tests passed
1. The next cycle is created automatically after completion ✅
2. The worker updates in one place only ✅
3. A daily task without a ticket ID is recorded, and a missed day is detected ✅
4. The manager gets an email the same day ✅
5. Manager acknowledgement is recorded, and so is later completion ✅
6. The escalation email reaches leadership ✅
7. Nothing escalates before its time limit ✅
8. Running it many times creates no duplicate cycles, entries or emails ✅

**Real run:**
- Ravi was late, and the manager was emailed at 17:21.
- Ravi completed at 17:22 (*Late by 6.4 h*), the alert was resolved, and tomorrow's task was created.
- Sonu closed the Amazon task with ticket `AMZ-CASE-18562934`, on time.

## 8. In one line
> Workers tick their task once. The sheet remembers everything, reminds the manager, and tells the bosses only when something is really wrong.

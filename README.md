# project-d – Recurring Task Tracking & Escalation (Google Sheets + Apps Script)

A Google Sheets system for recurring team tasks (Daily, 7, 15 and 30 days). It tells each employee what is pending, records each completion from one place, emails the manager the same day when a task is missed, and escalates to leadership when the deadlines below are missed.

## Example data (an e-commerce operations team)
| ID | Task | Who | How often | Proof |
|---|---|---|---|---|
| T01 | Daily Operations Update – post in WhatsApp Ops group | Ravi Sharma (Employee A) | Daily, by 11:00 | The update text itself |
| T02 | Amazon Seller Central – stock & price sync | Sonu Patel (Employee B) | Every 7 days | Ticket ID, e.g. `AMZ-CASE-18562934` |
| T03 | Flipkart returns & claims reconciliation | Amit Verma (Employee C) | Every 15 days | Ticket ID |
| T04 | Monthly payment settlement check (Amazon + Flipkart) | Neha Gupta (Employee D) | Every 30 days | Ticket ID |
| T05 | Myntra listing quality audit | Amit Verma (Employee C) | Every 7 days | Ticket ID |

Manager: **Priya Mehta (Ops Manager)**. Leadership: the founder's office.

**Real run recorded in the sheet:** Ravi missed the 11:00 deadline, so Priya got the same-day alert at 17:21. Ravi then posted the update at 17:22 (logged as "Late by 6.4 h"), the alert became ✅ Resolved, and tomorrow's cycle was created. Sonu closed the Amazon sync with ticket `AMZ-CASE-18562934` (on time), and the next cycle is due 14-Dec.

## How to add a task
Open **Task_Master** and fill only the orange columns: *Task name*, *Who will do it*, *How often* (and optionally *Due time*). The Task ID, cycle days, proof type, instructions and start date fill themselves, and the task appears on **Task_Board** immediately. Set *Active* to `No` to stop a task.

## Files
- `Code.gs` – the full Apps Script. Paste it into the sheet's Apps Script editor and run `setupSystem()` once.

## Main functions
| Function | What it does |
|---|---|
| `setupSystem()` | Builds every sheet, formula, dropdown, trigger and per-employee view. Safe to run again |
| `handleEdit(e)` | On-edit trigger. It records an employee's **Done** tick (Ticket ID or daily update) and a manager's **Acknowledged** tick |
| `runMonitor()` | Runs every 30 min. Finds overdue tasks, closes missed daily cycles, sends the manager alert and the leadership escalation |
| `runAllTests()` | Runs Tests 1–8 on separate test tasks with a simulated clock and writes the results to `Test_Results` |

## How it works
1. **Employee**: in `Task_Board`, types the Ticket ID (or the daily update) in column J and ticks Done in column K. The system records who, when and the proof, then creates the next cycle automatically.
2. **Daily task**: the employee writes the update once. A one-tap WhatsApp link posts the same text to the group, and the text itself is stored as the proof.
3. **Deadlines (SLA)**:
   - **Manager alert**: ≤30 min after the due time, the manager gets ONE combined email, on the same day.
   - **Manager acknowledgement**: due within 4 h of the alert.
   - **Leadership escalation**: if there is no acknowledgement within 4 h, or the task is still not done 24 h after the alert.
   - **Limit**: each task cycle gets at most one manager email and one leadership email.
4. **No duplicates**: one board row per task, one console row and one log row per cycle, a Ticket ID can't be used twice, and a document lock stops two runs or edits from overlapping.

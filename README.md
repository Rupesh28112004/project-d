# project-d – Recurring Task Tracking & Escalation (Google Sheets + Apps Script UI)

A simple Google Sheets + Apps Script UI system for recurring team tasks (Daily, 7, 15 and 30 days). Employees and managers can work either from the live **Web App UI** (or Popup/Sidebar inside Google Sheets) or directly inside the Google Sheet.

## Live Links
- **Web App UI:** https://script.google.com/macros/s/AKfycbz5fem53kngQ7wnQAxPhRVWO4NAogbLWLkuClu0uT1VcZmzHmJEDdqMDeSvZN4A2flQCQ/exec
- **Google Sheet:** https://docs.google.com/spreadsheets/d/1idZYdV8ZhTXgH2XupbF1gMb7IBwV6EswLZI7d-fVLdg/edit
- **Apps Script Project:** https://script.google.com/u/0/home/projects/1dsolnBfWTBuJIfJTxfQkD85EnhdiP5QqfvDAnSbM6wf62A1zOhC8t6Q2/edit

## Files
- `Code.gs` – Backend logic, triggers, SLA alerts/escalations, test suite (`Tests 1–8`), and UI APIs.
- `UI.html` – Clean 4-tab Apps Script UI (`My Tasks`, `Manager`, `Tasks & Settings`, `History`).
- `DESIGN.md` – Daily-task completion method, SLA / escalation timing with reasoning, duplicate control, known limits.

## Sheets (5 + How_It_Works guide + Test_Results)
`How_It_Works` (guide with worked examples) · `Task_Board` (employees) · `Manager_Console` (manager) · `Task_Master` (owner) · `Completion_Log` (history) · `Config` (settings) · `Team` (people, managers, permissions) · `Test_Results` (self-check evidence for reviewers)

## Team, managers & permissions
Open the App → **👥 Team** (or edit the `Team` tab) to add people. Each person has:
- **Role** – decides *whose* tasks they see: **Admin** = everyone · **Manager** = own tasks + tasks of everyone who reports to them · **Doer** = own tasks only.
- **Reports to** – the manager a doer belongs to (e.g. Manager A → doers 1, 2, 3, 4). That manager's email gets the overdue alerts for those doers; people without a manager go to `MANAGER_EMAIL` in Config.
- **Permissions** (ticks): View tasks · Create tasks · Mark done · Edit / pause tasks · Acknowledge alerts · Manage team · Settings. Picking a role fills sensible defaults; change any tick.
- **PIN** – people sign in to the Web App with their email (or Emp ID, e.g. `E03`) + PIN. The sheet owner is always Admin and needs no PIN.

Every App action is checked on the server (`need_()` + team scope), so a doer cannot open or complete another person's task even by calling the API directly.
**Do not share the Google Sheet itself with employees** – a sheet cannot hide rows per person; give them only the Web App link (deployed as *Execute as: Me*, *Who has access: Anyone*).

## Setup (2 minutes)
1. Open the Apps Script project (either **Extensions → Apps Script** inside your Google Sheet, or your standalone project at `script.google.com`).
2. Replace `Code.gs` with the contents of `Code.gs`.
3. Click **+ (Add a file) → HTML**, name it **`UI`** (so it becomes `UI.html`), and paste the contents of `UI.html`.
4. Run **`setupSystem()`** once and authorize permissions.
5. Use the UI in whichever way you prefer:
   - **Inside Google Sheets**: click **⚙️ Task System → 🚀 Open Task App (Popup UI)** (or **📌 Open Task App (Sidebar)**).
   - **As a Web App link** (works from standalone Apps Script too): click **Deploy → New deployment → Web app**, set *Execute as: Me*, copy the Web App URL.

## Main functions
| Function | What it does |
|---|---|
| `doGet()` | Serves `UI.html` as a standalone Web App |
| `openAppDialog()` / `openSidebar()` | Opens `UI.html` inside Google Sheets |
| `setupSystem()` | Builds the 5 sheets, formulas, dropdowns, triggers and per-employee filter views; deletes old extra tabs and all test rows |
| `handleEdit(e)` | On-edit trigger for direct Google Sheet edits (`Task_Board`, `Manager_Console`, `Task_Master`) |
| `runMonitor()` | Runs every 30 min: overdue detection, daily rollover, manager alert, leadership escalation |
| `runAllTests()` | Self-check: runs Tests 1–8 on temporary rows with a simulated clock (no real emails), deletes them, and writes scenario / expected / actual / PASS-FAIL for each test to the `Test_Results` tab (also shown in App UI → History) |

## Example data (e-commerce operations team)
| ID | Task | Who | How often | Proof |
|---|---|---|---|---|
| T01 | Daily Operations Update – post in WhatsApp Ops group | Ravi Sharma (Employee A) | Daily, by 11:00 | The update text itself |
| T02 | Amazon Seller Central – stock & price sync | Sonu Patel (Employee B) | Every 7 days | Ticket ID, e.g. `AMZ-CASE-18562934` |
| T03 | Flipkart returns & claims reconciliation | Amit Verma (Employee C) | Every 15 days | Ticket ID |
| T04 | Monthly payment settlement check (Amazon + Flipkart) | Neha Gupta (Employee D) | Every 30 days | Ticket ID |
| T05 | Myntra listing quality audit | Amit Verma (Employee C) | Every 7 days | Ticket ID |

## SLA & Anti-Duplicate Rules
- **Manager alert**: ≤30 min after due time, **one consolidated email** on the same day. The employee also gets one reminder if their email is filled in on `Task_Master`.
- **Manager acknowledgement**: due within **4 h** of the alert (`Manager Action` + `Acknowledged`).
- **Leadership escalation**: if not acknowledged within **4 h**, or still not done **24 h** after the alert.
- Reasoning for these timings: see [`DESIGN.md`](DESIGN.md).
- **No duplicates**: document lock (`LockService`), 1 row per task on `Task_Board`, 1 row per overdue cycle on `Manager_Console`, unique `Ticket ID` enforcement, max 1 manager email + 1 leadership email per cycle.

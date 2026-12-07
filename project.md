# Recurring Task Tracking & Escalation System

**Built for:** Allo Innoware, AI Operations / Founder's Office assignment  
**Built with:** Google Sheets + Google Apps Script (`Code.gs` + `UI.html`)

- **Web App UI (Live):** https://script.google.com/macros/s/AKfycbz5fem53kngQ7wnQAxPhRVWO4NAogbLWLkuClu0uT1VcZmzHmJEDdqMDeSvZN4A2flQCQ/exec
- **Google Sheet:** https://docs.google.com/spreadsheets/d/1idZYdV8ZhTXgH2XupbF1gMb7IBwV6EswLZI7d-fVLdg/edit
- **Apps Script Project:** https://script.google.com/u/0/home/projects/1dsolnBfWTBuJIfJTxfQkD85EnhdiP5QqfvDAnSbM6wf62A1zOhC8t6Q2/edit
- **Code (GitHub):** https://github.com/Rupesh28112004/project-d

---

## 1. Simple Apps Script UI (`UI.html`)
Instead of hunting across 10 spreadsheet tabs and wide columns, everyone can use the 4-tab **Task Tracker UI** (available as a **Popup / Sidebar inside Google Sheets** or as a **Web App link** via `doGet()`):

1. **👷 My Tasks (Employee View)**
   - One-click filter by employee name (remembered automatically).
   - Overdue (`🔴`), Due Today (`🟡`), and Upcoming (`🟢`) cards sorted by urgency.
   - **Portal task:** enter Ticket ID → click **✅ Mark Done**.
   - **Daily WhatsApp task:** type the update once → click **📲 Post to WhatsApp** → click **✅ Mark Done**.
2. **👩‍💼 Manager View**
   - Live KPI cards + Team Overview table.
   - Overdue alerts with Action dropdown, Remark field, and **☑️ Acknowledge** button.
   - **⚡ Run Monitor Check Now** button.
3. **🧑‍💼 Tasks & Settings (Owner View)**
   - Simple 4-field form to add new recurring tasks (`Task Name`, `Assigned To`, `Frequency`, `Due Time`).
   - Pause/Resume existing tasks + edit SLA/Email settings (`ACK_SLA_HOURS`, `RESOLVE_SLA_HOURS`, `EMAIL_MODE`).
4. **📜 History & Tests**
   - One-click **▶ Run All 8 Tests** and **🧹 Remove 🧪 Test Rows**, plus recent completion and email audit tables.

---

## 2. How the Google Sheet + Automation Works
- **Google Sheet (`Task_Board`)** still works 100% directly if someone prefers editing cells (technical columns are hidden so the sheet fits cleanly on one screen).
- **Automatic next cycle:** anchored to `due + N days` (or next working day for Daily tasks).
- **Every 30 minutes:** `runMonitor()` checks overdue tasks, rolls missed daily cycles to `MISSED`, sends **1 consolidated manager email**, and escalates to leadership after **4 h** (no ack) or **24 h** (still unfinished).
- **Tests 1–8:** `runAllTests()` exercises all 8 scenarios on isolated `🧪` test tasks (`X1`–`X5`) with simulated timestamps and writes pass/fail results to `Test_Results`.

# Recurring Task Tracker – Submission Notes
Allo Innoware · AI Operations / Founder's Office assignment

## 1. Setting it up (about 3 minutes)
1. Create a blank Google Sheet and open **Extensions ▸ Apps Script**.
2. Paste `Code.gs` into the editor. Then open **Project Settings**, turn on "Show appsscript.json" and paste `appsscript.json` (this sets the IST time zone).
3. Run `setup()` once and approve the permissions. Setup builds all 10 tabs, loads the demo tasks, and installs the hourly check and edit triggers.
4. Reload the sheet and use the **Allo Tasks** menu.
5. Optional: run **📱 Create daily-update phone form**. Also optional: deploy as a Web app and paste its URL into Config ▸ *Web App URL* to turn on 1-click Acknowledge links in emails.
6. Share the sheet with **Editor** access to hr.ops.allo@gmail.com.

## 2. Sheet structure
| Tab | Who uses it | Purpose |
|---|---|---|
| **My_Tasks** | Employee | The employee's only working screen. They pick their name and see open, overdue and upcoming tasks. They enter a Ticket ID or the update text and tick **Mark Done**. |
| **Manager_View** | Manager | Team summary (open, overdue, awaiting ack, escalated). Open items each have an Acknowledge tick and an Action dropdown. The 14-day alert history shows the ack and the task outcome. |
| Task_Master | Admin | Defines each task's frequency, first due date, due time, proof type and per-task SLA hours. It also shows the current cycle (auto). |
| Cycles | System | One row per task cycle. The unique Cycle ID `T002-C003` stops duplicates. It holds who, when, proof, alert, ack and escalation timestamps. |
| Completion_Log / Email_Log / Run_Log | Audit | Evidence for Test 8 (no duplicates). |
| Config, README, Test_Cases | — | Emails and working days, design notes, and step-by-step tests. |

## 3. Recurrence logic
- The schedule is a fixed calendar: **Due(n) = First Due + (n−1) × Frequency**. If that date is not a working day, it moves to the next working day. A late completion does not push the schedule back, and an early one does not pull it forward.
- When a cycle is completed, the next cycle is created straight away. It shows as *Upcoming* until it opens.
- If a cycle's due date passes and it is still incomplete, the next cycle is created anyway. The missed cycle stays *Overdue* and keeps escalating, so nothing gets silently overwritten.
- Daily tasks get one cycle per working day. The employee never calculates a date.

## 4. Daily task method: "Post, then paste"
1. The employee posts the daily update in the WhatsApp group as usual.
2. They copy that same message and paste it in **My_Tasks** (column G, then tick). Alternatively, they paste it into a one-screen Google Form, which can be pinned in the WhatsApp group description.
3. The system records who did it, when (against the 11:00 cut-off), the exact text, and whether it came from the sheet or the form. It then closes today's cycle and opens tomorrow's.

**Why this method:** it adds no extra writing, because it is a copy-paste of work already done. The stored text is real proof that the manager can match against the group. The form collects the employee's Google login, so identity is verified. A duplicate submission is ignored.

**Alternatives I rejected:** screenshots are heavy and not searchable, and a plain "Done" tick proves nothing. Reading the WhatsApp group automatically would need the paid WhatsApp Business API, so I've left it as a possible phase 2.

## 5. Escalation SLA (configurable per task)
| Stage | Daily task (due 11:00) | 7/15/30-day portal task (due 18:00) |
|---|---|---|
| Employee window | Until 11:00 | Whole due day, until 18:00 |
| **Manager alert (same day)** | 11:30 or later (deadline + 30 min grace, next hourly run) | 18:30 or later the same evening |
| Manager must acknowledge within | 3 h (by about 14:30) | 16 h (by about 10:30 the next morning) |
| **Leadership escalation: no ack** | Ack window over | Ack window over |
| **Leadership escalation: acked, still open** | Due + 6 h (17:00) | Due + 24 h, or the end of the ack window, whichever is later |

**Reasoning:** the employee gets the whole working window, and the manager hears about a miss the same day. The manager gets one working morning to act before leadership is involved. Leadership only hears about it when the manager loop has failed or the task is a full day late.

**Avoiding repeated emails:**
- Each cycle gets at most **one** manager alert and **one** escalation, stamped in Cycles.
- Each run sends one digest email, not one email per task.
- Nothing is sent on non-working days; those alerts wait for the next working day.
- Completed or waived cycles drop out of the checks immediately.
- A script lock stops two runs from overlapping.

## 6. Manager's expected action
After the alert email arrives, the manager:
1. Speaks to the employee.
2. Picks *Action taken* in Manager_View: Followed up, Reassigned/helped, or Waive this cycle.
3. Ticks **Acknowledge**, or clicks the Acknowledge link in the email.

The system records who acknowledged and when. The alert history then shows whether the task was completed afterwards (*Completed Late at …*) or is still open. An item that is acknowledged but still unresolved escalates under the second rule in the SLA table.

## 7. Test cases (also in the Test_Cases tab)
The demo data is set relative to the day you run setup.

- T003 (15-day) and T004 (30-day) are already past due.
- T002 (7-day) is due tomorrow.
- T005 is an extra 7-day task for Employee B.

| # | How to run it | Expected result |
|---|---|---|
| 1 | In My_Tasks, choose Employee B. On T002-C001, enter `TKT-1001` and tick Mark Done. | C001 is Completed. C002 is created automatically, due 7 days later. |
| 2 | Same as test 1; only one edit is made. Then reuse `TKT-1001` on another task. | No other sheet needs updating. The reused ticket is rejected. |
| 3 | Choose Employee A, paste the update text and tick. Or use the phone form, and submit it twice. | Today is closed and tomorrow is Upcoming. The second submission is ignored. |
| 4 | Run **Run check now**. | One digest email goes to the manager, with the employees on cc. The alert is stamped in Cycles. |
| 5 | In Manager_View, choose an action and tick Acknowledge on T003. Then complete T003. | Ack by/at is recorded, and the history shows the task outcome. |
| 6 | Leave T004 alone and run **⏩ +1 day**. | A leadership escalation goes out with the reason "no ack within 16h". |
| 7 | — | See section 5. |
| 8 | Run the check 3 times and tick Done twice. | Run_Log shows 0/0/0, Email_Log is unchanged, and there is one completion row per cycle. |

The **⏩ clock** menu items simulate time passing, so you can see tests 4–6 without waiting a day. **⏹ / ♻** reset the demo. All demo employee and leadership emails go to +aliases of the owner's Gmail, so every message arrives in one inbox.

## 8. Known limits
- On consumer Gmail accounts, Google may hide other editors' emails from triggers. When that happens, "Completed By" uses the selected employee name. The form always captures the verified email.
- Free Gmail accounts can send about 100 emails a day.

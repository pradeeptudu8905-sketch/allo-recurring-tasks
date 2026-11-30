# Testing guide

There are three ways to test, from fastest to most realistic.

| Level | Needs | Time | Proves |
|---|---|---|---|
| A. Offline (Node) | Node 18+ | 5 s | All logic, no Google account |
| B. One-click suite in the sheet | Installed script | 1 min | Same 29 checks against real Sheets + real emails |
| C. Manual walkthrough | Installed script | 10 min | What a reviewer will actually see and click |

---

## A. Offline test (no Google needed)

```bash
npm test          # or: node tests/harness.js
```

Expected last line: `ALL CHECKS PASSED` (exit code 0). It prints each check, the emails that would be sent,
the final `Cycles` table and the rendered dashboard. This mocks `SpreadsheetApp`, `MailApp`, `Utilities`, etc.

## B. One-click suite in the real sheet

1. Install the script and run `setup` (see README).
2. Menu **Allo Ops → Run test suite (Tests 1–8)** (or run `runAllTests` from the Apps Script editor).
3. Open the **Test_Results** tab: header must read **29/29 checks passed**; every row green.
4. Your inbox receives 2–3 emails (manager digests + one `[ESCALATION]`). Set **Config → Dry Run = TRUE**
   first if you do not want real emails.
5. Return to live mode: **Allo Ops → Clear simulated time**.

The suite wipes `Cycles`, `Alert_Log`, `Activity_Log`, then drives the *real* code paths (the same edit
handler and scheduled check) with a simulated clock.

| Test | What it checks |
|---|---|
| Test 1 Recurring cycle | 7-day task completed → cycle closed → next cycle exists, due = schedule + 7 days, exactly one open cycle |
| Test 2 Single-point | Ticket ID typed once in the employee tab is saved in `Cycles` with who/when |
| Test 3 Daily task | "done" rejected; real update accepted; on-time flag; next cycle = next working day |
| Test 4 Same-day alert | No mail before due+30 min; at 18:45 only the late tasks are alerted, same date |
| Test 5 Manager ack | Ack, timestamp and note captured; later completion detected and flagged late |
| Test 6 Escalation | Pending + unacknowledged item escalated; resolved + acknowledged item is not |
| Test 7 Timing | Nothing escalates before the 11:00 next-working-day checkpoint |
| Test 8 No duplicates | 3 extra runs + re-entered ticket: same cycle count, same alert count, one completion |

## C. Manual walkthrough (what to demo)

Prereq: `setup` done, **Config → Simulated Now** blank, **Allo Ops → Reset all cycles & logs**.

### 1. Test 2 and Test 1 – single-point completion and recurring cycle
1. Open tab **My Tasks - Employee B**. You see `T02-C001` (Portal Task A) and `T02-C002` (upcoming).
2. Type `PT-1001` in the yellow cell of `T02-C001`.
3. Expect: row turns green with *Completed At* and *Recorded By* filled; Cycle 2 stays tracked; `Cycles`
   shows `Completed By`, `Completed At`, `On Time?`; a new cycle is created for the following period.

### 2. Test 3 – daily task
1. Open **My Tasks - Employee A**. Type `done` → rejected with a toast (too short).
2. Paste a real update (e.g. `Ops update: 42 orders dispatched, 3 pending QC`) → completed.
3. Next working day's cycle appears; `On Time?` says *On time* if before 11:00.

### 3. Test 4 – same-day manager alert
1. **Allo Ops → Set simulated time…** enter the due date at `18:15` → no alert.
2. Set `18:45` → one digest email to the manager listing every pending item. `Alert_Log` gets one row each.

### 4. Test 5 – manager acknowledgement
1. Open **Manager Dashboard**. Write an action note in *Manager Action / Note*, tick **✅ Ack**.
2. `Cycles` records `Manager Ack`, `Ack At`, `Ack By`, `Manager Note`.
3. Have the employee complete the task later: dashboard shows *Completed* with late hours and ack still true.

### 5. Test 7 and Test 6 – timing and escalation
1. Set simulated time to next working day `10:55` → no escalation email.
2. Set `11:05` → `[ESCALATION]` email for items still pending or unacknowledged, with the reason.
   Items completed **and** acknowledged are not escalated.

### 6. Test 8 – no duplicates
1. **Allo Ops → Run checks now** five times.
2. Row counts in `Cycles` and `Alert_Log` do not change; inbox has no extra emails.
3. Re-type the same Ticket ID: `Activity_Log` has one `COMPLETED` row for that cycle.

### Return to live mode
**Allo Ops → Clear simulated time (go live)**.

## Troubleshooting

| Symptom | Fix |
|---|---|
| No **Allo Ops** menu | Reload the sheet; or run `onOpen` once from the editor |
| `Missing sheet "Config"` on setup | Create the `Config`, `Team`, `Task_Master` tabs first (see `seed/`) |
| Test suite says *expects one active task each for Employee A–D* | `Task_Master` must have active tasks for Employee A, B, C, D |
| No emails arrive | Check `Alert_Log → Result` (`FAILED: …` shows the reason), `Dry Run` must be `FALSE`, check spam |
| "Another run is in progress" | Wait a few seconds and retry (lock prevents duplicate runs) |
| Typing in a tab does nothing | Run `setup` again to reinstall the edit trigger (Apps Script → Triggers should list `handleEdit` and `runChecks`) |
| Times look wrong | File → Settings → Time zone must be `(GMT+05:30) India Standard Time` |

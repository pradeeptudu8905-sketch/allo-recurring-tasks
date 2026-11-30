# Design notes

## Problem
3–4 people own recurring tasks (daily / 7 / 15 / 30 days). Some need a portal ticket, the daily one needs a
WhatsApp update. Need: pending view per employee, one-place completion, manager alert, leadership escalation,
no duplicate work or emails.

## Architecture

```
Task_Master (rules) ──► ensureCycles_() ──► Cycles (one row per task-cycle, source of truth)
                                              ▲   │
 Employee tab  ── onEdit ► completeCycle_() ──┘   ├─► renderEmployeeTab_()  (views are derived, never edited)
 Manager Dashboard ─ onEdit ► ack + note ─────────┤─► renderDashboard_()
 15-min trigger ─► runChecks() ► alerts/escalation┘─► Alert_Log + Activity_Log
```

Views (employee tabs, dashboard) are **projections of `Cycles`**: they are re-rendered after every change,
so there is one write location and no duplicated state.

## Recurring cycle logic
- Cycle ID = `TaskID-C###`, deterministic, checked before insert → idempotent.
- Next cycle is created when the latest is completed **or** its due time has passed.
- Due date = `First Due Date + (n-1) × frequency`, anchored to the schedule (no drift). Daily tasks advance
  one *working* day. Non-working days/holidays roll forward.
- A missed cycle stays open and overdue while the next one starts, so work is never silently lost.

## Daily task method
Employee posts in WhatsApp, then pastes the same text into the yellow cell (~10 s). Why:
- It is auditable: the manager can compare to the group message.
- No new tool or integration to maintain.
- Input validation (>= 10 chars) blocks "done".
- Timestamp and user come from the system, not the employee.
Alternatives considered: checkbox only (no evidence, easy to tick falsely); WhatsApp Business API / export parsing
(real automation but needs approval and infra, out of scope for a Sheets prototype).

## SLA timing and reasoning

| When | What | Why |
|---|---|---|
| Due time (11:00 daily, 18:00 portal) | Task becomes Overdue | Defined deadline per task |
| Due + 30 min | One digest email to manager (same day) | Grace for near-misses; same-day requirement; batching avoids one email per task |
| Manager acts | Follow-up, ✅ Ack, action note | Creates accountability and evidence |
| Next working day 11:00 | Escalate to leadership if task pending **or** not acknowledged | Gives manager the evening plus a working morning; leadership sees it before lunch; covers both employee and manager failure |
| After escalation | No more emails; row stays red on dashboard | Avoids alert fatigue |

Dedup rule: unique key `CycleID|Type` in `Alert_Log`; checked before sending and written after. Max one manager
alert and one escalation per cycle.

## Concurrency and safety
- `LockService` serialises edits and trigger runs, so a trigger and an edit cannot race.
- Acknowledgement cannot be withdrawn (un-ticking is restored on render).
- Completed cycles allow proof correction but never a second completion.
- `Dry Run` and `Simulated Now` enable safe demos and tests.

## Testing approach
`runAllTests` exercises the real handlers with a simulated clock; `tests/harness.js` runs the same suite offline
against mocks. 29 checks cover Tests 1–8.

## Trade-offs
- Sheets has no real user auth per tab → protection is warning-only; use sharing/protected ranges for production.
- 15-minute trigger granularity (Apps Script minimum practical interval).
- Tasks in `Task_Master` take effect on the next run; renaming an employee requires matching `Team`.

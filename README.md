# Allo Recurring Task Tracker

A Google Sheets + Apps Script system that tracks recurring operational tasks (daily, 7-, 15-, 30-day),
lets employees record completion from **one cell**, emails the manager the **same day** when work is
late, and **escalates to leadership** if the item is still unresolved or unacknowledged.

```
task due → employee enters Ticket ID / update → cycle closes, next cycle auto-created
        → overdue detected → same-day manager email → manager acknowledges → leadership escalation
```

## Repo layout

| Path | What it is |
|---|---|
| `src/Code.gs` | The entire Apps Script (paste into Extensions → Apps Script) |
| `seed/*.csv` | Starting data for the `Config`, `Team`, `Task_Master` tabs |
| `tests/harness.js` | Offline Node test runner that mocks Google services and runs Tests 1–8 |
| `TESTING.md` | Step-by-step: how to run every test (offline and in the real sheet) |
| `docs/DESIGN.md` | Design decisions, SLA timing and reasoning |

## Quick start (about 10 minutes)

1. **Create a blank Google Sheet.** Set the timezone to `Asia/Kolkata` (File → Settings).
2. **Create three tabs** named exactly `Config`, `Team`, `Task_Master` and import the matching file from
   `seed/` into each (File → Import → *Replace current sheet*, or paste the cells).
   Replace `YOUR` in the email columns with your Gmail username (aliases such as `you+manager@gmail.com`
   all land in your inbox).
   - In `Task_Master`, make sure **Due Time** is plain text like `11:00` and **First Due Date** is a date.
3. **Install the script:** Extensions → Apps Script → delete the placeholder → paste `src/Code.gs` → Save.
4. **Run `setup`:** pick `setup` in the function dropdown → Run → Allow permissions
   (Advanced → *Go to project (unsafe)* is expected for your own script).
5. **Reload the sheet.** An **Allo Ops** menu appears. Everything else is created for you.
6. **Test it:** follow [`TESTING.md`](TESTING.md).

> Permissions requested: view/edit this spreadsheet, send email as you (`MailApp`), run triggers.
> No data leaves your Google account.

## Sheets created

| Tab | Audience | Purpose |
|---|---|---|
| `My Tasks - Employee X` | Employee | The **only** place they work. Yellow column = Ticket ID / update |
| `Manager Dashboard` | Manager | Per-person summary, items needing attention, ✅ Ack + action note |
| `Task_Master`, `Team`, `Config` | Admin | Definitions and settings |
| `Cycles` | System | One row per task-cycle: single source of truth |
| `Alert_Log` | System | Every email, keyed `CycleID\|Type` (guarantees no duplicates) |
| `Activity_Log` | System | Audit trail of every event |
| `Test_Results` | Reviewer | Output of the test suite |

## Key behaviours

- **Recurring cycles:** `Cycles` holds one row per `TaskID-C###`. The next cycle is generated the moment
  the current one is completed (or its due time passes). Next due = `First Due + n × frequency`
  (anchored to schedule, so late completion does not shift future dates). Non-working days roll forward.
- **Single-point update:** the employee types once in their tab; an installable `onEdit` trigger stamps
  who/when, closes the cycle, creates the next one and refreshes all views.
- **Daily task (no ticket):** post in WhatsApp as usual, then paste the same text in the yellow cell
  (min. 10 characters; "done" is rejected). Time and user are stamped automatically.
- **SLA:** manager email at *due time + 30 min* (same day), one digest per run; leadership at
  *11:00 next working day* if the task is still pending **or** the manager has not acknowledged.
  At most one email per level per cycle.
- **Idempotent:** re-running checks creates no duplicate cycles, completions or emails.

See [`docs/DESIGN.md`](docs/DESIGN.md) for reasoning and trade-offs.

## Configuration (`Config` tab)

| Setting | Meaning |
|---|---|
| Manager Email / Leadership Email | Recipients (comma-separate several) |
| Working Days / Holidays | Due dates roll forward past non-working days |
| Manager Alert Delay (min) | Grace after due time before alerting (default 30) |
| Escalation Time | Checkpoint time on the next working day (default 11:00) |
| Dry Run | `TRUE` = log emails but do not send |
| Simulated Now | Fake "current time" for demos; blank = live |
| Ack Web App URL | Optional one-click acknowledge links (deploy as Web App, *Execute as me, access: Anyone*) |

## Known limitations

- WhatsApp is not auto-detected (that needs the WhatsApp Business API); proof is the pasted update.
- Employee identity is by tab, not by login: the tab protection is "warning only". Use per-employee
  sharing or protected ranges in production.
- Trigger granularity is 15 minutes, so emails arrive up to 15 minutes after the threshold.
- Gmail's free quota is about 100 script emails/day (more than enough: alerts are batched).

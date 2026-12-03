# Changelog

## 2026-12-03 — Prevent duplicate monitor windows

- Run background checks with a worker-only entry point. Background processes receive only the worker functions and request over standard input, so they cannot reopen the WinForms monitor.
- Allow one QC02 monitor window per Windows session. A duplicate manual or scheduled launch exits immediately.

## 2026-12-02 — Original status and CSV logging

- Restore the blinking status indicator and countdown. Last checked shows the time of the last successful query.
- Remove Alert delivery, the on-disk alert queue, detailed audit logging and heartbeat markers.
- Append directly to the original monthly `Error_log_YYYY-MM.csv` and `AppEvent_log_YYYY-MM.csv` files in their existing settings folders. Retry failed error CSV writes in memory while QC02 is open.
- Keep catch-up scanning, query timeout recovery and cross-month History searches.

## 2026-12-02 — Routine logging and temporary diagnostics

- Keep routine logs focused on application and monitoring lifecycle, repeated-failure transitions and recovery, settings changes, alert acknowledgement, copies, and one outcome per History search.
- Move individual clicks, scrolls, focus changes and routine query details to **Detailed diagnostic logging** in Settings. The option applies to the current session and is off at the next launch.
- Keep the 30-second heartbeat in the existing marker file under App Event Log Folder. Heartbeats do not add routine audit rows.

## 2026-12-02 — Catch-up scanning and durable alert delivery

- Scan retained errors oldest first after an outage without the previous recent-row window. The configured limit now caps new alerts staged per scan.
- Run MDB checks in a separate PowerShell process. On timeout, stop the timed-out worker before retrying. Database tests and History reads also run outside the UI.
- Stage alerts in a Windows-user-encrypted local queue before showing them. After an interruption, retry delivery to each alert's original CSV folder and skip UIDs already written there. New alerts use the receive month when available.
- Write audit records, app event CSVs and heartbeat markers off the UI thread, directly in the existing App Event Log Folder. Report audit drops when the writer recovers.
- Search legacy monthly CSVs across month boundaries and prefer a valid recorded receive time over a date inferred from a UID.

## 2026-12-02 — Monitoring recovery and audit logging

- Retry failed database queries with backoff and display the time of the last successful scan. Request cancellation for overdue queries and wait for the previous worker to finish before starting another.
- Keep failed CSV writes pending for retry and deduplicate persisted alerts by UID after writing.
- Audit application actions, including button clicks, tab views, history searches, the monitor and history grids, settings interactions, row copies, alerts, and monitoring outcomes. Each session writes a UTC timestamped JSONL log directly to the existing App Event Log Folder selected at startup. Session files include the workstation name so shared folders can distinguish interrupted sessions by workstation. The audit stream excludes patient identifiers, clipboard contents, passwords, and entered field values.
- Save a heartbeat every 30 seconds. Record graceful shutdowns when Windows gives the application time to close. On the next launch, report an interrupted prior session and its last recorded heartbeat when available.

## 2026-12-02 — Initial GitHub import

- Imported the DICOM Watchdog PowerShell script from the latest Drive copy.
- Monitors the RA600 `Receive` table for new records with `Status = 1` and displays them in a Windows Forms dashboard with an audible alert.
- Deduplicates alerts by UID using the current and previous month's error logs. Supports clearing acknowledged rows from the dashboard and searching historical logs by date.
- Includes configurable polling and alert settings, a database connection test, and separate monthly error and application event logs.

# Changelog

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

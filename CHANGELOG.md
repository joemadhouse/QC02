# Changelog

## 2026-12-02 — Initial GitHub import

- Imported the DICOM Watchdog PowerShell script from the latest Drive copy.
- Monitors the RA600 `Receive` table for new records with `Status = 1` and displays them in a Windows Forms dashboard with an audible alert.
- Deduplicates alerts by UID using the current and previous month's error logs. Supports clearing acknowledged rows from the dashboard and searching historical logs by date.
- Includes configurable polling and alert settings, a database connection test, and separate monthly error and application event logs.

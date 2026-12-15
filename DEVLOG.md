## 2026-12-15 · work · portable acceptance build
Base main a00c520b4e141e70a27594ab93303c6af65f90b6. Original script retained.
- Split the original WinForms dashboard and read-only Receive query into two PowerShell processes.
- Added a native supervisor, local bidirectional heartbeat, shutdown acknowledgement, single instance per session and bounded paired recovery.
- Added elevated machine settings, password change/reset and audit, optional logon startup, timed mute and quiet database retries.
- Linux cross-build, static parity checks and simulated host lifecycle tests. Windows/ACE workstation acceptance outstanding. See README for limits and rollback.

### Windows validation
Hosted Windows PowerShell smoke passed on 5d644e3. Added an isolated GitHub-hosted executable integration test covering launch, a missing synthetic database, duplicate launch and password prompts. No QC02 data or production machine involved.

### UI automation timing
Packaged EXE started both roles and logged a failed synthetic MDB read on Windows. UI Automation saw the dialog before it could locate the password field. Wait for the masked edit control before driving the prompt.

### Hosted desktop input
The hosted session denied keyboard focus on the masked field. Use the standard Windows edit and button messages on the synthetic test dialog after verifying its process ID. No change to the EXE or verifier.

### Rejection prompt
Confirmed a wrong password displays Access Denied. The hosted alert does not expose InvokePattern for OK. Dismiss only that test process's alert with a standard close message before the valid password trial.

### 2026-12-15 · Monitor and Settings layout
Removed the Monitor mute button and moved Errors Found beside Clear UI List. Timed mute and countdown remain in the tray menu. Shortened Test DB to keep a 20-unit gutter before the Settings column, labelled password confirmation separately and enabled scrolling. Rebuilt the EXE and added Windows layout checks.

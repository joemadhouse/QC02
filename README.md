# QC02 · Windows 10 Pro x64 · RA600 v8.0

## 下載（work 分支測試版）

- **[QC02.exe](https://github.com/joemadhouse/QC02/raw/refs/heads/work/dist/QC02.exe)**　只需執行程式，下載此檔即可。
- [work.zip](https://github.com/joemadhouse/QC02/archive/refs/heads/work.zip)　包含完整源碼、測試及執行檔。解壓後開啟 `dist/QC02.exe`。
- [SHA256SUMS](dist/SHA256SUMS)　核對 EXE 的 SHA-256 雜湊值。

首次使用請先參閱下方的環境要求及測試步驟。

This branch ships **dist/QC02.exe** for offline acceptance testing on QC02.
The original qc02.ps1 is preserved for comparison only. Do not launch both versions.
A portable executable still requires Windows PowerShell 5.1, WinForms, local script execution
permitted by hospital policy, and an existing Microsoft.ACE.OLEDB.12.0 provider.
The unsigned x64 supervisor selects x86 Windows PowerShell if only x86 ACE is registered.
It extracts its BOM-marked script to a unique temporary file, locks and verifies it,
and deletes it on normal shutdown. There is no installer, service, remote heartbeat,
policy override, network client or scheduled task.

## 首次測試
1. 在 IT 認可、普通使用者不能覆寫的固定目錄放置 EXE。先用去識別化的測試 MDB 和獨立的空白日誌目錄測試。不要同時啟動原本的排程或監測程式。
2. 雙擊開啟。首次設定需 UAC。選擇本機 local.mdb 及兩個日誌路徑，確認日常登入帳戶有讀取資料庫和寫入日誌的權限。使用 Test DB 驗證。舊版 MonitorSettings.json 不會自動匯入。
3. 在 Settings 更換初始退出密碼。輸入舊密碼、新密碼、再輸入新密碼後按 Change password。忘記密碼可由提升權限的管理員輸入兩次新密碼並按 Administrator reset。重設會記錄身分和時間。
4. Save Settings 後關閉設定視窗。日常 Dashboard 以普通權限運行。日後從系統匣選 Administrator Settings。新設定約 3 秒內或本次掃描完成後生效。
5. 同一 Windows 工作階段再次開啟會喚醒 Dashboard。最小化保留工作列圖示。Stop App、退出、Alt+F4、系統匣 Exit 均需密碼，包括管理員。退出設定視窗不會停止監測。無設定、無驗證資料的空白設定介面可取消。登出或關機會停止監測。
6. 右鍵點擊系統匣圖示，選擇 Mute（預設 5 分鐘）或從 Mute for 選擇 1、5、10、15、30 分鐘。設定可更改預設值及新 UID 是否恢復提示音。System Health 顯示心跳及最後成功查詢。
7. Start with Windows 預設關閉。勾選並儲存會登記 HKLM 的 Run 值 QC02，所有登入者適用。限單一互動工作階段使用。搬移 EXE 前先取消勾選並儲存。

## 運作及限制
- Dashboard ↔ Engine 透過每次啟動獨有的 32 MiB 本機共享記憶體傳送心跳及單一查詢。每 5 秒心跳，超過 30 秒或單次查詢逾 90 秒會要求啟動器重開整對程序。5 分鐘內最多重啟 3 次。超限時停止並通知。若整個啟動器亦失效，需人工重開。
- Stop 立即停止後續排程，進行中的唯讀查詢可完成，其結果會丟棄。主動退出會要求 Engine 清理並等待確認。恢復會保留已停止狀態，未確認的畫面清單及靜音計時不會保留，請核對 History。
- MDB 讀取失敗後相隔 5、5、30、30… 秒重試，僅更新狀態及日誌。請定期查核最後成功時間。過大 IPC 資料亦會導致重試。程式不修改 RA600 記錄。
- 64 位元 HKLM\\SOFTWARE\\QC02 儲存設定、上次設定備份、PBKDF2 驗證值及最近 500 項管理操作。權限繼承自 HKLM。應用程式密碼不防止 Windows 強制終止。請保護含病人資料的 Error CSV。每月分檔，預設不刪除。保留月份只影響 AppEvent_log，不會清除 Error CSV。
- 回退時取消自啟、正常退出、核對日誌後再恢復原有版本及排程。保留登錄設定供日後復用。舊版密碼與設定互相獨立。

## Build and validation
Run `python3 build.py` on x86-64 Linux with Python 3, GCC and GNU binutils supporting i386pep.
The build creates import libraries from Win32 declarations. Only the real system DLLs are imported.
Run `gcc tests/host.c -o /tmp/qc02-test && /tmp/qc02-test` and `python3 tests/check.py`.
On a test Windows host run `tests/windows.ps1` in Windows PowerShell 5.1 STA. It uses synthetic
data, an isolated HKCU subkey and a temporary directory. No live database is needed.

Before deployment check both token levels, UAC cancellation, denied password then correct exit,
duplicate launch, tray/minimise, heartbeat loss and restart limit, logon, sign-out, mute timeout,
new UID breakthrough, MDB disconnect/restore, and History after recovery. Compare identical
synthetic Receive data against Main for Status 0/1, duplicate UID, both OB and NB rooms and Other.
Do not deploy until the intended machine passes the checks and local approval.

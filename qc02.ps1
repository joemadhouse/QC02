# ==============================================================================
# ERROR UID MONITOR - GUI VERSION
# ==============================================================================
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Data

# --- Global Variables ---
$global:processedUIDSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
$global:isMonitoring  = $false
$global:isMuted       = $false
$global:isCheckingDb   = $false
$global:isBeeping      = $false
$global:dbPowerShell   = $null
$global:dbAsyncResult  = $null
$global:beepPowerShell = $null
$global:beepAsyncResult = $null
$global:dbPollTimer    = $null
$global:beepPollTimer  = $null
$global:pollSeconds   = 5
$global:countdown     = $global:pollSeconds
$global:loopCount     = 0
$global:errorCount    = 0
$global:appClosePassword = "1001"  
$script:lastSuccess = $null
$script:dbState = 'Stopped'
$script:dbFailures = 0
$script:dbStopRequested = $false
$script:dbStopResult = $null
$script:dbStarted = $null
$script:dbTimeoutSeconds = 30
$script:pendingErrors = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([StringComparer]::OrdinalIgnoreCase)
$script:closeOutcome = 'WindowClosed'
$global:hasShutdownCleanup = $false
$global:isClosePromptOpen = $false
$global:isCloseApproved = $false

# ==============================================================================
# 1. UI SETUP: Main Form
# ==============================================================================
$form = New-Object System.Windows.Forms.Form
$form.Text = "DICOM Watchdog"
$form.Size = New-Object System.Drawing.Size(1000, 700)
$form.StartPosition = "CenterScreen"

$tabControl = New-Object System.Windows.Forms.TabControl
$tabControl.Dock = "Fill"
$form.Controls.Add($tabControl)

$tabMonitor = New-Object System.Windows.Forms.TabPage
$tabMonitor.Text = "Monitor"
$tabMonitor.BackColor = "White"
$tabControl.TabPages.Add($tabMonitor)

$tabHistory = New-Object System.Windows.Forms.TabPage
$tabHistory.Text = "History"
$tabHistory.BackColor = "White"
$tabControl.TabPages.Add($tabHistory)

$tabSettings = New-Object System.Windows.Forms.TabPage
$tabSettings.Text = "Settings"
$tabSettings.BackColor = "White"
$tabControl.TabPages.Add($tabSettings)

# ==============================================================================
# 2. UI SETUP: Monitor Tab
# ==============================================================================
$panelTop = New-Object System.Windows.Forms.Panel
$panelTop.Height = 50
$panelTop.Dock = "Top"
$tabMonitor.Controls.Add($panelTop)

$btnStart = New-Object System.Windows.Forms.Button
$btnStart.Text = "Run App"
$btnStart.Location = New-Object System.Drawing.Point(10, 10)
$btnStart.Size = New-Object System.Drawing.Size(100, 30)
$btnStart.BackColor = "LightGreen"
$panelTop.Controls.Add($btnStart)

$btnStop = New-Object System.Windows.Forms.Button
$btnStop.Text = "Stop App"
$btnStop.Location = New-Object System.Drawing.Point(120, 10)
$btnStop.Size = New-Object System.Drawing.Size(100, 30)
$btnStop.BackColor = "LightCoral"
$btnStop.Enabled = $false
$panelTop.Controls.Add($btnStop)

$btnClear = New-Object System.Windows.Forms.Button
$btnClear.Text = "Clear UI List"
$btnClear.Location = New-Object System.Drawing.Point(230, 10)
$btnClear.Size = New-Object System.Drawing.Size(100, 30)
$panelTop.Controls.Add($btnClear)

$btnMute = New-Object System.Windows.Forms.Button
$btnMute.Text = "Mute"
$btnMute.Location = New-Object System.Drawing.Point(340, 10)
$btnMute.Size = New-Object System.Drawing.Size(80, 30)
$btnMute.BackColor = "LightYellow"
$panelTop.Controls.Add($btnMute)
$btnMute.Visible = $false

$lblErrorCount = New-Object System.Windows.Forms.Label
$lblErrorCount.Text = "Errors Found: 0"
$lblErrorCount.Location = New-Object System.Drawing.Point(435, 15)
$lblErrorCount.AutoSize = $true
$lblErrorCount.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)
$panelTop.Controls.Add($lblErrorCount)

# Data Grid
$gridErrors = New-Object System.Windows.Forms.DataGridView
$gridErrors.Dock = "Fill"
$gridErrors.AllowUserToAddRows = $false
$gridErrors.ReadOnly = $true
$gridErrors.AutoSizeColumnsMode = "Fill"
$gridErrors.SelectionMode = "FullRowSelect"
$gridErrors.ColumnCount = 6
$gridErrors.Columns[0].Name = "Time"
$gridErrors.Columns[1].Name = "UID"
$gridErrors.Columns[2].Name = "Patient Name"
$gridErrors.Columns[3].Name = "Patient ID"
$gridErrors.Columns[4].Name = "Location"
$gridErrors.Columns[5].Name = "Error Info"
$gridErrors.Columns[0].ValueType = [datetime]
$gridErrors.Columns[0].DefaultCellStyle.Format = "dd/MM/yyyy HH:mm:ss"

# [新增] 建立一個可點擊的按鈕欄位
$btnColumn = New-Object System.Windows.Forms.DataGridViewButtonColumn
$btnColumn.Name = "Action"
$btnColumn.HeaderText = "Action"
$btnColumn.Text = "Checked"
$btnColumn.UseColumnTextForButtonValue = $true # 讓按鈕固定顯示 "Checked"
$gridErrors.Columns.Add($btnColumn) | Out-Null

$tabMonitor.Controls.Add($gridErrors)
$gridErrors.BringToFront()

# Right-click context menu on monitor grid
$contextMenu = New-Object System.Windows.Forms.ContextMenuStrip
$menuItemCopy = New-Object System.Windows.Forms.ToolStripMenuItem
$menuItemCopy.Text = "Copy Row"
$contextMenu.Items.Add($menuItemCopy) | Out-Null
$gridErrors.ContextMenuStrip = $contextMenu

# ==============================================================================
# 3. UI SETUP: History Tab
# ==============================================================================
$panelHistoryTop = New-Object System.Windows.Forms.Panel
$panelHistoryTop.Height = 55
$panelHistoryTop.Dock = "Top"
$tabHistory.Controls.Add($panelHistoryTop)

$btnHistoryToday = New-Object System.Windows.Forms.Button
$btnHistoryToday.Text = "Today"
$btnHistoryToday.Location = New-Object System.Drawing.Point(10, 12)
$btnHistoryToday.Size = New-Object System.Drawing.Size(90, 30)
$btnHistoryToday.BackColor = "LightBlue"
$panelHistoryTop.Controls.Add($btnHistoryToday)

$txtHistoryDate = New-Object System.Windows.Forms.TextBox
$txtHistoryDate.Location = New-Object System.Drawing.Point(110, 16)
$txtHistoryDate.Size = New-Object System.Drawing.Size(120, 20)
$txtHistoryDate.Text = "dd/mm/yyyy"
$panelHistoryTop.Controls.Add($txtHistoryDate)

$btnHistorySearch = New-Object System.Windows.Forms.Button
$btnHistorySearch.Text = "Search"
$btnHistorySearch.Location = New-Object System.Drawing.Point(240, 12)
$btnHistorySearch.Size = New-Object System.Drawing.Size(90, 30)
$btnHistorySearch.BackColor = "LightGreen"
$panelHistoryTop.Controls.Add($btnHistorySearch)

$lblHistoryStatus = New-Object System.Windows.Forms.Label
$lblHistoryStatus.Text = "Format: dd/mm/yyyy (use 00/mm/yyyy for whole month)"
$lblHistoryStatus.Location = New-Object System.Drawing.Point(350, 18)
$lblHistoryStatus.AutoSize = $true
$lblHistoryStatus.Font = New-Object System.Drawing.Font("Arial", 8, [System.Drawing.FontStyle]::Italic)
$panelHistoryTop.Controls.Add($lblHistoryStatus)

$gridHistory = New-Object System.Windows.Forms.DataGridView
$gridHistory.Dock = "Fill"
$gridHistory.AllowUserToAddRows = $false
$gridHistory.ReadOnly = $true
$gridHistory.AutoSizeColumnsMode = "Fill"
$gridHistory.SelectionMode = "FullRowSelect"
$gridHistory.ColumnCount = 6
$gridHistory.Columns[0].Name = "Time"
$gridHistory.Columns[1].Name = "UID"
$gridHistory.Columns[2].Name = "Patient Name"
$gridHistory.Columns[3].Name = "Patient ID"
$gridHistory.Columns[4].Name = "Location"
$gridHistory.Columns[5].Name = "Error Info"
$gridHistory.Columns[0].ValueType = [datetime]
$gridHistory.Columns[0].DefaultCellStyle.Format = "dd/MM/yyyy HH:mm:ss"
$tabHistory.Controls.Add($gridHistory)
$gridHistory.BringToFront()

# Right-click context menu on history grid
$contextMenuHistory = New-Object System.Windows.Forms.ContextMenuStrip
$menuItemHistoryCopy = New-Object System.Windows.Forms.ToolStripMenuItem
$menuItemHistoryCopy.Text = "Copy Row"
$contextMenuHistory.Items.Add($menuItemHistoryCopy) | Out-Null
$gridHistory.ContextMenuStrip = $contextMenuHistory

# ==============================================================================
# 4. UI SETUP: Settings Tab
# ==============================================================================
$defaultDesktop = [Environment]::GetFolderPath("Desktop")
$defaultDbPath = Join-Path $defaultDesktop "connect.mdb"

function Add-SettingRow([string]$labelTxt, [int]$yPos, $control) {
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = $labelTxt
    $lbl.Location = New-Object System.Drawing.Point(20, $yPos)
    $lbl.AutoSize = $true
    $tabSettings.Controls.Add($lbl)

    $control.Location = New-Object System.Drawing.Point(200, ($yPos - 3))
    $tabSettings.Controls.Add($control)
}

# --- Database Path ---
$txtDbPath = New-Object System.Windows.Forms.TextBox
$txtDbPath.Size = New-Object System.Drawing.Size(290, 20)
$txtDbPath.Text = $defaultDbPath
Add-SettingRow "Database Path (.mdb):" 20 $txtDbPath

$btnBrowseDb = New-Object System.Windows.Forms.Button
$btnBrowseDb.Text = "..."
$btnBrowseDb.Location = New-Object System.Drawing.Point(495, 17)
$btnBrowseDb.Size = New-Object System.Drawing.Size(30, 25)
$tabSettings.Controls.Add($btnBrowseDb)

$btnTestDb = New-Object System.Windows.Forms.Button
$btnTestDb.Text = "Test DB Connection"
$btnTestDb.Location = New-Object System.Drawing.Point(530, 17)
$btnTestDb.Size = New-Object System.Drawing.Size(130, 25)
$tabSettings.Controls.Add($btnTestDb)

# --- Error Log Folder ---
$txtLogPath = New-Object System.Windows.Forms.TextBox
$txtLogPath.Size = New-Object System.Drawing.Size(290, 20)
$txtLogPath.Text = $defaultDesktop
Add-SettingRow "Error Log Folder:" 58 $txtLogPath

$btnBrowseLog = New-Object System.Windows.Forms.Button
$btnBrowseLog.Text = "..."
$btnBrowseLog.Location = New-Object System.Drawing.Point(495, 55)
$btnBrowseLog.Size = New-Object System.Drawing.Size(30, 25)
$tabSettings.Controls.Add($btnBrowseLog)

# --- App Event Log Folder ---
$txtAppLogPath = New-Object System.Windows.Forms.TextBox
$txtAppLogPath.Size = New-Object System.Drawing.Size(290, 20)
$txtAppLogPath.Text = $defaultDesktop
Add-SettingRow "App Event Log Folder:" 93 $txtAppLogPath

$btnBrowseAppLog = New-Object System.Windows.Forms.Button
$btnBrowseAppLog.Text = "..."
$btnBrowseAppLog.Location = New-Object System.Drawing.Point(495, 90)
$btnBrowseAppLog.Size = New-Object System.Drawing.Size(30, 25)
$tabSettings.Controls.Add($btnBrowseAppLog)

# --- Beep Settings ---
$numPitch = New-Object System.Windows.Forms.NumericUpDown
$numPitch.Minimum = 37; $numPitch.Maximum = 32767; $numPitch.Value = 1000
Add-SettingRow "Beep Pitch (Hz):" 133 $numPitch

$numDuration = New-Object System.Windows.Forms.NumericUpDown
$numDuration.Minimum = 10; $numDuration.Maximum = 5000; $numDuration.Value = 300
Add-SettingRow "Beep Duration (ms):" 173 $numDuration

$numRepeats = New-Object System.Windows.Forms.NumericUpDown
$numRepeats.Minimum = 1; $numRepeats.Maximum = 100; $numRepeats.Value = 2
Add-SettingRow "Beep Repeat Count:" 213 $numRepeats

$numInterval = New-Object System.Windows.Forms.NumericUpDown
$numInterval.Minimum = 0; $numInterval.Maximum = 5000; $numInterval.Value = 100
Add-SettingRow "Interval Between Beeps (ms):" 253 $numInterval

$btnTestBeep = New-Object System.Windows.Forms.Button
$btnTestBeep.Text = "Test Beep Settings"
$btnTestBeep.Location = New-Object System.Drawing.Point(200, 293)
$btnTestBeep.Size = New-Object System.Drawing.Size(120, 30)
$tabSettings.Controls.Add($btnTestBeep)

# --- Scan Settings ---
$numPollInterval = New-Object System.Windows.Forms.NumericUpDown
$numPollInterval.Minimum = 1; $numPollInterval.Maximum = 30000; $numPollInterval.Value = 5
Add-SettingRow "Scan Interval (seconds):" 343 $numPollInterval

$numScanLimit = New-Object System.Windows.Forms.NumericUpDown
$numScanLimit.Minimum = 10; $numScanLimit.Maximum = 50000; $numScanLimit.Value = 5000
Add-SettingRow "Scan Limit (records):" 383 $numScanLimit

# Tooltips
$toolTip = New-Object System.Windows.Forms.ToolTip
$toolTip.SetToolTip($numScanLimit,    "Warning: Scanning too many records may slow down each query.`nRecommended: 500-2000 for most environments.")
$toolTip.SetToolTip($numRepeats,      "Warning: High repeat counts combined with long Duration/Interval`nwill freeze the UI until all beeps finish.`nKeep total beep time well under your Scan Interval.")
$toolTip.SetToolTip($numDuration,     "Total freeze time = Duration x Repeats + Interval x (Repeats-1).`nMake sure this is less than your Scan Interval.")
$toolTip.SetToolTip($numPollInterval, "How often (in seconds) the database is queried for new errors.")
$toolTip.SetToolTip($txtLogPath,      "Monthly error CSV files are saved here.`nFilename format: Error_log_YYYY-MM.csv")
$toolTip.SetToolTip($txtAppLogPath,   "App event CSVs and QC02 audit files are saved here.`nThe audit folder is selected at app startup.")

# --- Save / Load Settings ---
$btnSaveSettings = New-Object System.Windows.Forms.Button
$btnSaveSettings.Text = "Save Settings"
$btnSaveSettings.Location = New-Object System.Drawing.Point(200, 433)
$btnSaveSettings.Size = New-Object System.Drawing.Size(120, 30)
$tabSettings.Controls.Add($btnSaveSettings)

$btnLoadSettings = New-Object System.Windows.Forms.Button
$btnLoadSettings.Text = "Load Settings"
$btnLoadSettings.Location = New-Object System.Drawing.Point(330, 433)
$btnLoadSettings.Size = New-Object System.Drawing.Size(120, 30)
$tabSettings.Controls.Add($btnLoadSettings)

# ==============================================================================
# 5. UI SETUP: Status Bar
# ==============================================================================
$statusBar = New-Object System.Windows.Forms.StatusStrip
$statusBar.ShowItemToolTips = $true
$statusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
$statusLabel.Text = "Ready. Click 'Run App' to start monitoring."
$statusBar.Items.Add($statusLabel) | Out-Null
$form.Controls.Add($statusBar)

# ==============================================================================
# 6. CORE LOGIC & FUNCTIONS
# ==============================================================================

# Audit records intentionally contain action names and outcomes, never field values.
function Write-AuditEvent([string]$eventName, [hashtable]$details = @{}) {
    if (-not $script:auditLogPath) {
        $script:auditWriteFailed = $true
        return $false
    }

    try {
        $entry = [ordered]@{
            TimestampUtc = [DateTime]::UtcNow.ToString('o')
            Session      = $script:auditSessionId
            Event        = $eventName
            Details      = $details
        }
        $line = $entry | ConvertTo-Json -Compress -Depth 4 -ErrorAction Stop
        [IO.File]::AppendAllText($script:auditLogPath, $line + [Environment]::NewLine)
        $script:auditWriteFailed = $false
        return $true
    } catch {
        $script:auditWriteFailed = $true
        [Diagnostics.Debug]::WriteLine('QC02 audit write failed: ' + $_.Exception.GetType().Name)
        return $false
    }
}

function Update-AuditHeartbeat {
    if (-not $script:auditLease) { return }
    try {
        $bytes = [Text.Encoding]::ASCII.GetBytes([DateTime]::UtcNow.ToString('o'))
        $script:auditLease.Position = 0
        $script:auditLease.Write($bytes, 0, $bytes.Length)
        $script:auditLease.Flush($true)
        $script:auditHeartbeatFailed = $false
    } catch {
        if (-not $script:auditHeartbeatFailed) {
            [void](Write-AuditEvent 'HeartbeatWriteFailed' @{ ErrorType = $_.Exception.GetType().Name })
        }
        $script:auditHeartbeatFailed = $true
    }
}

function Start-AuditSession {
    try {
        $auditRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($txtAppLogPath.Text)
        [void][IO.Directory]::CreateDirectory($auditRoot)
        $auditPrefix = 'QC02_Session_' + [Environment]::MachineName + '_'
        $script:auditSessionId = [Guid]::NewGuid().ToString('N')
        $sessionFile = $auditPrefix + $script:auditSessionId
        $script:auditLogPath = Join-Path $auditRoot ($sessionFile + '.jsonl')
        $script:auditLeasePath = Join-Path $auditRoot ($sessionFile + '.active')
        $statusLabel.ToolTipText = "Audit logs: $auditRoot"
        $script:auditLease = [IO.File]::Open($script:auditLeasePath, 'CreateNew', 'ReadWrite', 'Read')
        Update-AuditHeartbeat
        [void](Write-AuditEvent 'SessionStarted' @{ ProcessId = $PID; Version = '2026-12-02' })

        foreach ($marker in [IO.Directory]::EnumerateFiles($auditRoot, ($auditPrefix + '*.active'))) {
            if ($marker -eq $script:auditLeasePath) { continue }
            $priorFile = [IO.Path]::GetFileNameWithoutExtension($marker)
            $priorId = $priorFile.Substring($auditPrefix.Length)
            if ($priorId -notmatch '^[0-9a-f]{32}$') { continue }
            try {
                $prior = [IO.File]::Open($marker, 'Open', 'ReadWrite', 'None')
            } catch [IO.IOException] {
                # A running instance holds its marker open.
                continue
            }

            $reported = $false
            try {
                $reader = [IO.StreamReader]::new($prior)
                $lastHeartbeat = $reader.ReadToEnd()
                $priorLog = Join-Path $auditRoot ($priorFile + '.jsonl')
                if ([IO.File]::Exists($priorLog)) {
                    $reported = Get-Content -LiteralPath $priorLog -Tail 3 -ErrorAction Stop |
                        Select-String -SimpleMatch -Quiet '"Event":"SessionEnded"'
                }
                if (-not $reported) {
                    $reported = Write-AuditEvent 'PreviousSessionInterrupted' @{
                        PreviousSession = $priorId
                        LastHeartbeatUtc = $lastHeartbeat
                    }
                }
            } finally {
                $prior.Dispose()
            }
            if ($reported) { [IO.File]::Delete($marker) }
        }
    } catch {
        $script:auditHeartbeatFailed = $true
        [void](Write-AuditEvent 'AuditInitializationFailed' @{ ErrorType = $_.Exception.GetType().Name })
        [Diagnostics.Debug]::WriteLine('QC02 audit initialization failed: ' + $_.Exception.GetType().Name)
    }
}

function Complete-AuditSession([string]$outcome) {
    $recorded = Write-AuditEvent 'SessionEnded' @{ Outcome = $outcome }
    if ($script:auditLease) {
        try {
            $script:auditLease.Dispose()
            if ($recorded) { [IO.File]::Delete($script:auditLeasePath) }
        } catch {
            [void](Write-AuditEvent 'AuditMarkerCleanupFailed' @{ ErrorType = $_.Exception.GetType().Name })
        }
    }
}

function Register-AuditButtons([System.Collections.IDictionary]$buttons) {
    foreach ($entry in $buttons.GetEnumerator()) {
        $entry.Value.Name = $entry.Key
        $entry.Value.Add_Click({
            param($sender, $eventArgs)
            [void](Write-AuditEvent 'ControlClicked' @{ Control = $sender.Name })
        })
    }
}

function Start-CustomBeepAsync {
    if ($global:isMuted -or $global:isBeeping) { return }

    $global:isBeeping = $true
    $beepSettings = @{
        Pitch    = [int]$numPitch.Value
        Duration = [int]$numDuration.Value
        Repeats  = [int]$numRepeats.Value
        Interval = [int]$numInterval.Value
    }

    $script = {
        param($settings)
        $ErrorActionPreference = 'Stop'
        for ($i = 0; $i -lt $settings.Repeats; $i++) {
            [console]::Beep($settings.Pitch, $settings.Duration)
            if ($i -lt ($settings.Repeats - 1)) {
                Start-Sleep -Milliseconds $settings.Interval
            }
        }
    }.ToString()

    try {
        $global:beepPowerShell = [PowerShell]::Create()
        $global:beepAsyncResult = $global:beepPowerShell.AddScript($script).AddArgument($beepSettings).BeginInvoke()
        [void](Write-AuditEvent 'AlertStarted')
    } catch {
        [void](Write-AuditEvent 'AlertFailed' @{ Stage = 'Start'; ErrorType = $_.Exception.GetType().Name })
        if ($global:beepPowerShell) { $global:beepPowerShell.Dispose() }
        $global:beepPowerShell = $null
        $global:beepAsyncResult = $null
        $global:isBeeping = $false
        return
    }

    if (-not $global:beepPollTimer) {
        $global:beepPollTimer = New-Object System.Windows.Forms.Timer
        $global:beepPollTimer.Interval = 500
        $global:beepPollTimer.Add_Tick({
            if ($global:beepAsyncResult -and $global:beepAsyncResult.IsCompleted) {
                try {
                    $global:beepPowerShell.EndInvoke($global:beepAsyncResult) | Out-Null
                    [void](Write-AuditEvent 'AlertCompleted')
                } catch {
                    [void](Write-AuditEvent 'AlertFailed' @{ Stage = 'Complete'; ErrorType = $_.Exception.GetType().Name })
                } finally {
                    if ($global:beepPowerShell) { $global:beepPowerShell.Dispose() }
                    $global:beepPowerShell = $null
                    $global:beepAsyncResult = $null
                    $global:isBeeping = $false
                    $global:beepPollTimer.Stop()
                }
            }
        })
    }
    $global:beepPollTimer.Start()
}



# Writes a timestamped entry to the monthly App Event log CSV
function Write-AppEventLog([string]$message) {
    $log_path   = $txtAppLogPath.Text
    $monthStamp = (Get-Date).ToString("yyyy-MM")
    $log_file   = Join-Path $log_path "AppEvent_log_$monthStamp.csv"

    if (-not (Test-Path $log_path)) {
        try {
            New-Item -ItemType Directory -Path $log_path -Force | Out-Null
        } catch {
            [System.Diagnostics.Debug]::WriteLine("Failed to create app log folder: $($_.Exception.Message)")
            if ($statusLabel) { $statusLabel.Text = "Failed to create app log folder." }
            return
        }
    }

    $entry = [PSCustomObject]@{
        Timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        Event     = $message
    }

    $maxRetry = 3
    for ($i = 1; $i -le $maxRetry; $i++) {
        try {
            $entry | Export-Csv -Path $log_file -Append -NoTypeInformation -ErrorAction Stop
            return
        } catch {
            if ($i -eq $maxRetry) {
                [System.Diagnostics.Debug]::WriteLine("Failed to write app event log: $($_.Exception.Message)")
                if ($statusLabel) { $statusLabel.Text = "Failed to write app event log." }
                return
            }

            Start-Sleep -Milliseconds 300
        }
    }
}

function Get-UidReceiveDateTime {
    param(
        [string]$uid
    )

    if ([string]::IsNullOrWhiteSpace($uid)) { return $null }

    $lastSegment = ($uid.Trim() -split '\.')[-1]
    $dateTimeFragments = New-Object 'System.Collections.Generic.List[string]'
    $dateFragments = New-Object 'System.Collections.Generic.List[string]'

    if ($lastSegment -match '^(20\d{12})') {
        [void]$dateTimeFragments.Add($matches[1])
    }

    foreach ($match in [regex]::Matches($uid, '20\d{12}')) {
        if (-not $dateTimeFragments.Contains($match.Value)) {
            [void]$dateTimeFragments.Add($match.Value)
        }
    }

    foreach ($fragment in $dateTimeFragments) {
        try {
            $utcTime = [datetime]::ParseExact(
                $fragment,
                "yyyyMMddHHmmss",
                [System.Globalization.CultureInfo]::InvariantCulture,
                [System.Globalization.DateTimeStyles]::None
            )
            return [datetime]::SpecifyKind($utcTime, [System.DateTimeKind]::Utc).ToLocalTime()
        } catch {
            # Try the next UID datetime-like fragment.
        }
    }

    if ($lastSegment -match '^(20\d{6})') {
        [void]$dateFragments.Add($matches[1])
    }

    foreach ($match in [regex]::Matches($uid, '20\d{6}')) {
        if (-not $dateFragments.Contains($match.Value)) {
            [void]$dateFragments.Add($match.Value)
        }
    }

    foreach ($fragment in $dateFragments) {
        try {
            return [datetime]::ParseExact(
                $fragment,
                "yyyyMMdd",
                [System.Globalization.CultureInfo]::InvariantCulture,
                [System.Globalization.DateTimeStyles]::None
            )
        } catch {
            # Try the next UID date-like fragment.
        }
    }

    return $null
}

function Get-UidReceiveDate {
    param(
        [string]$uid
    )

    $receiveTime = Get-UidReceiveDateTime -uid $uid
    if ($receiveTime) {
        return $receiveTime.Date
    }

    return $null
}

function Convert-LogReceiveTime {
    param(
        [string]$value,
        [string]$uid = $null
    )

    $uidDateTime = Get-UidReceiveDateTime -uid $uid
    $uidDate = $null
    if ($uidDateTime) { $uidDate = $uidDateTime.Date }

    if ([string]::IsNullOrWhiteSpace($value)) { return $uidDateTime }

    $text             = $value.Trim()
    $dateStyles       = [System.Globalization.DateTimeStyles]::AllowWhiteSpaces
    $invariantCulture = [System.Globalization.CultureInfo]::InvariantCulture
    $usCulture        = [System.Globalization.CultureInfo]::GetCultureInfo("en-US")
    $hkCulture        = [System.Globalization.CultureInfo]::GetCultureInfo("zh-HK")
    $candidates       = New-Object 'System.Collections.Generic.List[datetime]'

    $formatGroups = @(
        @{
            Culture = $invariantCulture
            Formats = @("yyyy-MM-dd HH:mm:ss", "yyyy-MM-dd H:mm:ss", "yyyy/M/d HH:mm:ss", "yyyy/M/d H:mm:ss")
        },
        @{
            Culture = $hkCulture
            Formats = @(
                "yyyy/M/d tt hh:mm:ss",
                "yyyy/M/d tt h:mm:ss",
                "yyyy/MM/dd tt hh:mm:ss",
                "yyyy/MM/dd tt h:mm:ss"
            )
        },
        @{
            Culture = $usCulture
            Formats = @(
                "M/d/yyyy h:mm:ss tt",
                "MM/dd/yyyy h:mm:ss tt",
                "M/d/yyyy hh:mm:ss tt",
                "MM/dd/yyyy hh:mm:ss tt",
                "M/d/yyyy H:mm:ss",
                "MM/dd/yyyy HH:mm:ss"
            )
        }
    )

    foreach ($group in $formatGroups) {
        foreach ($format in $group["Formats"]) {
            try {
                $candidate = [datetime]::ParseExact($text, $format, $group["Culture"], $dateStyles)
                $exists = $false
                foreach ($existing in $candidates) {
                    if ($existing.Ticks -eq $candidate.Ticks) {
                        $exists = $true
                        break
                    }
                }
                if (-not $exists) {
                    [void]$candidates.Add($candidate)
                }
            } catch {
                # Try the next explicit format.
            }
        }
    }

    if (-not $uidDate) {
        return $null
    }

    foreach ($candidate in $candidates) {
        if ($candidate.Date -eq $uidDate.Date) {
            return $candidate
        }
    }

    return $uidDateTime
}

function ConvertTo-LogReceiveTimeText {
    param(
        $value,
        [string]$uid = $null
    )

    if ($null -eq $value -or $value -eq [DBNull]::Value) { return "" }

    $invariantCulture = [System.Globalization.CultureInfo]::InvariantCulture
    if ($value -is [datetime]) {
        return ([datetime]$value).ToString("yyyy-MM-dd HH:mm:ss", $invariantCulture)
    }

    $parsed = Convert-LogReceiveTime -value $value.ToString() -uid $uid
    if ($parsed) {
        return $parsed.ToString("yyyy-MM-dd HH:mm:ss", $invariantCulture)
    }

    return $value.ToString()
}

function Assert-ErrorLogSchema {
    param([object[]]$records)

    if ($records.Count -eq 0 -or $null -eq $records[0]) { return }

    $requiredColumns = @("ReceiveTime", "UID", "PatientName", "PatientID", "Location", "ErrorInfo")
    $columns = @($records[0].PSObject.Properties.Name)

    foreach ($column in $requiredColumns) {
        if ($columns -notcontains $column) {
            throw "CSV missing required column: $column"
        }
    }
}

# On monitoring start: reads current + previous month CSV to pre-fill processedUIDs
# This prevents re-alerting on already-known errors after app restarts
function Initialize-ProcessedUIDs {
    $log_path     = $txtLogPath.Text
    $currentMonth = (Get-Date).ToString("yyyy-MM")
    $prevMonth    = (Get-Date).AddMonths(-1).ToString("yyyy-MM")

    $global:processedUIDSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($month in @($prevMonth, $currentMonth)) {
        $log_file = Join-Path $log_path "Error_log_$month.csv"
        if (Test-Path $log_file) {
            try {
                $existing = Import-Csv $log_file
                $uids = $existing | ForEach-Object { $_.UID } | Where-Object { $_ -ne $null -and $_ -ne "" }
                foreach ($uid in $uids) {
                    [void]$global:processedUIDSet.Add($uid.ToString().Trim())
                }
            } catch {
                Write-AppEventLog "Failed to read existing UID log '$log_file'. Error: $($_.Exception.Message)"
            }
        }
    }

    Write-AppEventLog "Monitoring started. Loaded $($global:processedUIDSet.Count) existing UIDs from logs (current + previous month)."
}

# Appends new error record to the current month's error CSV
function Write-ErrorLogGui([PSCustomObject]$record) {
    if ($null -eq $record -or [string]::IsNullOrWhiteSpace($record.UID)) {
        throw "Cannot write error log: record UID is empty."
    }

    $log_path   = $txtLogPath.Text
    $monthStamp = (Get-Date).ToString("yyyy-MM")
    $log_file   = Join-Path $log_path "Error_log_$monthStamp.csv"

    if (-not (Test-Path $log_path)) {
        New-Item -ItemType Directory -Path $log_path -Force -ErrorAction Stop | Out-Null
    }

    $recordToWrite = [PSCustomObject]@{
        UID         = $record.UID
        PatientID   = $record.PatientID
        PatientName = $record.PatientName
        ReceiveTime = ConvertTo-LogReceiveTimeText -value $record.ReceiveTime -uid $record.UID
        Location    = $record.Location
        ErrorInfo   = $record.ErrorInfo
    }

    $maxRetry = 3
    for ($i = 1; $i -le $maxRetry; $i++) {
        try {
            $recordToWrite | Export-Csv -Path $log_file -Append -NoTypeInformation -ErrorAction Stop
            return
        } catch {
            if ($i -eq $maxRetry) {
                throw
            }
            Start-Sleep -Milliseconds 300
        }
    }
}

function Update-ErrorCountDisplay {
    $global:errorCount = $gridErrors.Rows.Count
    $lblErrorCount.Text = "Errors Found: $($global:errorCount)"
}

function Load-HistoryLogs([datetime]$selectedDate, [bool]$wholeMonth = $false) {
    $period = $selectedDate.ToString('yyyy-MM-dd')
    if ($wholeMonth) { $period = $selectedDate.ToString('yyyy-MM') }
    [void](Write-AuditEvent 'HistoryViewRequested' @{ Period = $period })
    $btnHistorySearch.Enabled = $false
    $btnHistoryToday.Enabled  = $false

    try {
        $gridHistory.Rows.Clear()
        $lblHistoryStatus.Text = "Loading..."
        $gridHistory.Refresh()

        $logPath = $txtLogPath.Text
        $monthKey = $selectedDate.ToString("yyyy-MM")
        $logFile = Join-Path $logPath "Error_log_$monthKey.csv"

        if (-not (Test-Path $logFile)) {
            $lblHistoryStatus.Text = "No log file for $monthKey"
            [void](Write-AuditEvent 'HistoryViewCompleted' @{ Outcome = 'NoLog'; Count = 0 })
            return
        }

        $records = @(Import-Csv $logFile)
        Assert-ErrorLogSchema -records $records

        $filteredRecords = New-Object 'System.Collections.Generic.List[object]'
        $invalidDateCount = 0

        foreach ($record in $records) {
            if ([string]::IsNullOrWhiteSpace($record.UID)) {
                continue
            }

            $recordDate = Convert-LogReceiveTime -value $record.ReceiveTime -uid $record.UID

            if ($null -eq $recordDate) {
                $invalidDateCount++
                continue
            }

            if ($wholeMonth) {
                if ($recordDate.Year -ne $selectedDate.Year -or $recordDate.Month -ne $selectedDate.Month) {
                    continue
                }
            } else {
                if ($recordDate.Date -ne $selectedDate.Date) {
                    continue
                }
            }

            [void]$filteredRecords.Add([PSCustomObject]@{
                ReceiveDateTime = $recordDate
                UID             = $record.UID
                PatientName     = $record.PatientName
                PatientID       = $record.PatientID
                Location        = $record.Location
                ErrorInfo       = $record.ErrorInfo
            })
        }

        $sortedRecords = $filteredRecords | Sort-Object ReceiveDateTime -Descending

        foreach ($rec in $sortedRecords) {
            $gridHistory.Rows.Add($rec.ReceiveDateTime, $rec.UID, $rec.PatientName, $rec.PatientID, $rec.Location, $rec.ErrorInfo) | Out-Null
        }

        $count = $filteredRecords.Count
        [void](Write-AuditEvent 'HistoryViewCompleted' @{ Outcome = 'Loaded'; Count = $count; InvalidDates = $invalidDateCount })
        if ($wholeMonth) {
            $lblHistoryStatus.Text = "Found: $count record(s) in $($selectedDate.ToString('MM/yyyy'))"
        } else {
            $lblHistoryStatus.Text = "Found: $count record(s) on $($selectedDate.ToString('dd/MM/yyyy'))"
        }

        if ($invalidDateCount -gt 0) {
            $lblHistoryStatus.Text += " | Skipped invalid dates: $invalidDateCount"
        }
    } catch {
        $lblHistoryStatus.Text = "Error loading logs"
        [void](Write-AuditEvent 'HistoryViewFailed' @{ ErrorType = $_.Exception.GetType().Name })
        [System.Windows.Forms.MessageBox]::Show(
            "Error loading history logs:`n`n$($_.Exception.Message)",
            "Error",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
    } finally {
        $btnHistorySearch.Enabled = $true
        $btnHistoryToday.Enabled  = $true
    }
}

function Search-HistoryByInput {
    $inputText = $txtHistoryDate.Text.Trim()

    # [優化 1] 放寬正則表達式，容許 "dd/mm/yyyy" 或 "d/m/yyyy" (如 5/4/2026)
    if ($inputText -notmatch '^(\d{1,2})\/(\d{1,2})\/(\d{4})$') {
        [System.Windows.Forms.MessageBox]::Show(
            "Please use format dd/mm/yyyy.`nExample: 27/04/2026 or 00/04/2026",
            "Invalid Date Format",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        return
    }

    $dd = [int]$matches[1]
    $mm = [int]$matches[2]
    $yyyy = [int]$matches[3]

    if ($mm -lt 1 -or $mm -gt 12 -or $yyyy -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("Use a month from 01 to 12 and a year from 0001 to 9999.", "Invalid Month", 0, 48)
        return
    }

    if ($dd -eq 0) {
        $selectedDate = [datetime]::new($yyyy, $mm, 1)
        Load-HistoryLogs -selectedDate $selectedDate -wholeMonth $true
        return
    }

    if ($dd -lt 1 -or $dd -gt 31) {
        [System.Windows.Forms.MessageBox]::Show("Day must be between 01 and 31, or 00 for whole month.", "Invalid Day", 0, 48)
        return
    }

    # [優化 2] 避開 TryParseExact 與 [ref] 的崩潰陷阱，直接透過年月日建立 Date 物件
    try {
        $selectedDate = [datetime]::new($yyyy, $mm, $dd)
    } catch {
        # 捕捉像 "31/02/2026" 這種日曆上不存在的無效日期
        [System.Windows.Forms.MessageBox]::Show("The date does not exist in the calendar (e.g., 31/02/2026).", "Invalid Date", 0, 48)
        return
    }

    # 執行搜尋
    Load-HistoryLogs -selectedDate $selectedDate -wholeMonth $false
}

# [新增] 專屬的 Clear List 確認視窗
function Show-ClearPrompt {
    $promptForm = New-Object System.Windows.Forms.Form
    $promptForm.Text = "Clear Confirmation"
    $promptForm.Size = New-Object System.Drawing.Size(420, 150)
    $promptForm.StartPosition = "CenterScreen"
    $promptForm.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $promptForm.MaximizeBox = $false
    $promptForm.MinimizeBox = $false

    $lblPrompt = New-Object System.Windows.Forms.Label
    $lblPrompt.Text = "Clear the List only when you have checked all the records."
    $lblPrompt.Location = New-Object System.Drawing.Point(20, 20)
    $lblPrompt.AutoSize = $true
    $lblPrompt.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)
    $promptForm.Controls.Add($lblPrompt)

    $btnConfirm = New-Object System.Windows.Forms.Button
    $btnConfirm.Text = "Checked"
    $btnConfirm.Location = New-Object System.Drawing.Point(90, 65)
    $btnConfirm.Size = New-Object System.Drawing.Size(100, 30)
    $btnConfirm.BackColor = "LightGreen"
    $btnConfirm.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $promptForm.Controls.Add($btnConfirm)

    $btnBack = New-Object System.Windows.Forms.Button
    $btnBack.Text = "Back"
    $btnBack.Location = New-Object System.Drawing.Point(210, 65)
    $btnBack.Size = New-Object System.Drawing.Size(100, 30)
    $btnBack.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $promptForm.Controls.Add($btnBack)
    Register-AuditButtons @{ ClearConfirmed = $btnConfirm; ClearCancelled = $btnBack }

    $result = $promptForm.ShowDialog($form)
    [void](Write-AuditEvent 'ClearPromptClosed' @{ Outcome = $result.ToString() })
    $promptForm.Dispose()

    return ($result -eq [System.Windows.Forms.DialogResult]::OK)
}

function Show-ClosePrompt {
    $promptForm = New-Object System.Windows.Forms.Form
    $promptForm.Text = "Confirm Close"
    $promptForm.Size = New-Object System.Drawing.Size(420, 190)
    $promptForm.StartPosition = "CenterScreen"
    $promptForm.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $promptForm.MaximizeBox = $false
    $promptForm.MinimizeBox = $false

    $lblPrompt = New-Object System.Windows.Forms.Label
    $lblPrompt.Text = "Please do not close this app"
    $lblPrompt.Location = New-Object System.Drawing.Point(20, 20)
    $lblPrompt.AutoSize = $true
    $lblPrompt.Font = New-Object System.Drawing.Font("Arial", 11, [System.Drawing.FontStyle]::Bold)
    $promptForm.Controls.Add($lblPrompt)

    $txtClosePassword = New-Object System.Windows.Forms.TextBox
    $txtClosePassword.Location = New-Object System.Drawing.Point(20, 60)
    $txtClosePassword.Size = New-Object System.Drawing.Size(360, 22)
    $txtClosePassword.UseSystemPasswordChar = $true
    $promptForm.Controls.Add($txtClosePassword)

    $btnCloseAnyway = New-Object System.Windows.Forms.Button
    $btnCloseAnyway.Text = "Close Anyway"
    $btnCloseAnyway.Location = New-Object System.Drawing.Point(280, 100)
    $btnCloseAnyway.Size = New-Object System.Drawing.Size(100, 30)
    $promptForm.Controls.Add($btnCloseAnyway)

    Register-AuditButtons @{ CloseAnyway = $btnCloseAnyway }
    $txtClosePassword.Name = 'ClosePassword'
    $txtClosePassword.Add_MouseClick({
        param($sender, $eventArgs)
        [void](Write-AuditEvent 'ControlClicked' @{ Control = $sender.Name })
    })
    $btnCloseAnyway.Add_Click({
        if ($txtClosePassword.Text -eq $global:appClosePassword) {
            [void](Write-AuditEvent 'CloseApproved')
            $promptForm.DialogResult = [System.Windows.Forms.DialogResult]::OK
        } else {
            [void](Write-AuditEvent 'CloseDenied')
            [System.Windows.Forms.MessageBox]::Show(
                "Incorrect password.", 
                "Access Denied", 
                [System.Windows.Forms.MessageBoxButtons]::OK, 
                [System.Windows.Forms.MessageBoxIcon]::Warning
            )
            $txtClosePassword.Clear()
            $txtClosePassword.Focus()
        }
    })

    $promptForm.AcceptButton = $btnCloseAnyway
    
    $result = $promptForm.ShowDialog($form)
    [void](Write-AuditEvent 'ClosePromptClosed' @{ Outcome = $result.ToString() })
    $promptForm.Dispose()

    return ($result -eq [System.Windows.Forms.DialogResult]::OK)
}

function Invoke-AppShutdownCleanup {
    if ($global:hasShutdownCleanup) { return }
    $global:hasShutdownCleanup = $true

    if ($global:isMonitoring) {
        Write-AppEventLog 'App closed while monitoring was active.'
    }
    $global:isMonitoring = $false
    $timer.Stop()
    $auditHeartbeatTimer.Stop()
    if ($global:dbPollTimer) { $global:dbPollTimer.Stop() }
    if ($global:dbAsyncResult -and -not $global:dbAsyncResult.IsCompleted) {
        Request-DatabaseCancellation
    } elseif (-not $script:dbStopResult -or $script:dbStopResult.IsCompleted) {
        Clear-DatabaseInvocation
    }

    if ($global:beepPollTimer) { $global:beepPollTimer.Stop() }
    if ($global:beepPowerShell) {
        try {
            if ($global:beepAsyncResult -and -not $global:beepAsyncResult.IsCompleted) {
                [void]$global:beepPowerShell.BeginStop($null, $null)
            } else {
                $global:beepPowerShell.Dispose()
            }
        } catch {
            [void](Write-AuditEvent 'AlertCleanupFailed' @{ ErrorType = $_.Exception.GetType().Name })
        }
    }
    if ($script:pendingErrors.Count -gt 0) {
        [void](Write-AuditEvent 'ErrorRecordsStillPending' @{ Count = $script:pendingErrors.Count })
    }
}

function Set-DatabaseRetry([string]$stage, [System.Exception]$failure) {
    $script:dbFailures = [Math]::Min(5, $script:dbFailures + 1)
    $global:countdown = [int][Math]::Min(60, 5 * [Math]::Pow(2, $script:dbFailures - 1))
    $script:dbState = 'Retrying after database error'
    $cause = $failure.GetBaseException()
    [void](Write-AuditEvent 'DatabaseQueryFailed' @{
        Stage = $stage
        ErrorType = $cause.GetType().FullName
        ErrorCode = $cause.HResult
        RetrySeconds = $global:countdown
    })
}

function Request-DatabaseCancellation {
    if (-not $global:dbAsyncResult -or $global:dbAsyncResult.IsCompleted) { return }
    if ($script:dbStopRequested) { return }

    $script:dbStopRequested = $true
    try {
        $script:dbStopResult = $global:dbPowerShell.BeginStop($null, $null)
    } catch {
        [void](Write-AuditEvent 'DatabaseCancellationFailed' @{ ErrorType = $_.Exception.GetType().Name })
    }
}

function Clear-DatabaseInvocation {
    try {
        if ($script:dbStopResult) {
            $global:dbPowerShell.EndStop($script:dbStopResult)
        }
    } catch {
        [void](Write-AuditEvent 'DatabaseCancellationFailed' @{ ErrorType = $_.Exception.GetType().Name })
    } finally {
        try {
            if ($global:dbPowerShell) { $global:dbPowerShell.Dispose() }
        } catch {
            [void](Write-AuditEvent 'DatabaseCleanupFailed' @{ ErrorType = $_.Exception.GetType().Name })
        }
        $global:dbPowerShell = $null
        $global:dbAsyncResult = $null
        $global:isCheckingDb = $false
        $script:dbStopResult = $null
        $script:dbStopRequested = $false
    }
}

function Publish-DatabaseResults($records) {
    $newErrorCount = 0
    foreach ($record in $records) {
        if ($null -eq $record -or [string]::IsNullOrWhiteSpace($record.UID)) { continue }
        $record.UID = $record.UID.ToString().Trim()
        if ($global:processedUIDSet.Contains($record.UID) -or $script:pendingErrors.ContainsKey($record.UID)) { continue }

        $script:pendingErrors.Add($record.UID, $record)
        $gridErrors.Rows.Insert(0, $record.ReceiveTime, $record.UID, $record.PatientName, $record.PatientID, $record.Location, $record.ErrorInfo) | Out-Null
        $newErrorCount++
    }

    if ($newErrorCount -gt 0) {
        Update-ErrorCountDisplay
        [void](Write-AuditEvent 'NewErrorsDisplayed' @{ Count = $newErrorCount })
        Start-CustomBeepAsync
    }
}

function Save-PendingErrors {
    if ($script:pendingErrors.Count -eq 0) { return }

    $written = 0
    foreach ($record in @($script:pendingErrors.Values | Select-Object -First 50)) {
        if ($global:processedUIDSet.Contains($record.UID)) {
            [void]$script:pendingErrors.Remove($record.UID)
            continue
        }

        try {
            Write-ErrorLogGui -record $record
        } catch {
            [void](Write-AuditEvent 'ErrorLogWriteFailed' @{
                ErrorType = $_.Exception.GetType().Name
                Pending = $script:pendingErrors.Count
            })
            break
        }
        [void]$global:processedUIDSet.Add($record.UID)
        [void]$script:pendingErrors.Remove($record.UID)
        $written++
    }
    if ($written -gt 0) {
        [void](Write-AuditEvent 'ErrorRecordsSaved' @{ Count = $written })
    }
}

function Start-DatabaseCheckAsync {
    if ($global:isCheckingDb) {
        $statusLabel.Text = "Previous database query still running; skipped this cycle."
        return
    }

    $global:isCheckingDb = $true
    $script:dbStarted = [Diagnostics.Stopwatch]::StartNew()
    $script:dbState = 'Querying database'
    [void](Write-AuditEvent 'DatabaseQueryStarted' @{ Cycle = $global:loopCount })
    $scanLimit = [int]$numScanLimit.Value
    $scanLimit = [Math]::Max(10, [Math]::Min($scanLimit, 50000))

    $args = @{
        MdbPath       = $txtDbPath.Text
        Limit         = $scanLimit
        ProcessedUIDs = @($global:processedUIDSet)
    }

    $script = {
        param($settings)
        $ErrorActionPreference = 'Stop'

        $processed = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($uid in $settings.ProcessedUIDs) {
            if ($null -ne $uid -and $uid.ToString().Trim() -ne "") {
                [void]$processed.Add($uid.ToString().Trim())
            }
        }

        function Convert-DbValue($value) {
            if ($null -eq $value -or $value -eq [DBNull]::Value) { return "" }
            return $value
        }

        $records = New-Object System.Collections.ArrayList
        $adapter = $null
        $table   = $null

        try {
            $connString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$($settings.MdbPath);OLE DB Services=-2;"
            $query      = "SELECT TOP $($settings.Limit) UID, Status, ErrorInformation, ReceiveTime, PatientName, PatientID, Name FROM Receive ORDER BY ReceiveTime DESC"
            $adapter    = New-Object System.Data.OleDb.OleDbDataAdapter($query, $connString)
            $adapter.SelectCommand.CommandTimeout = 20
            $table      = New-Object System.Data.DataTable
            $adapter.Fill($table) | Out-Null

            foreach ($row in $table.Rows) {
                if ($null -eq $row.UID -or $row.UID.ToString().Trim() -eq "") { continue }
                $uid = $row.UID.ToString().Trim()
                $status = 0

                if ($null -eq $row.Status -or $row.Status -eq [DBNull]::Value -or -not [int]::TryParse($row.Status.ToString(), [ref]$status)) {
                    continue
                }

                if ($status -eq 1 -and -not $processed.Contains($uid)) {
                    [void]$processed.Add($uid)
                    $location = switch ((Convert-DbValue $row.Name).ToString().Trim()) {
                        "DRXEVP04703" { "OB RM1" }
                        "DRXEVP04704" { "OB RM2" }
                        "DR1"         { "NB RM1" }
                        "DR2"         { "NB RM2" }
                        default       { "Other"  }
                    }

                    $receiveTime = $null
                    if ($null -ne $row.ReceiveTime -and $row.ReceiveTime -ne [DBNull]::Value) {
                        try {
                            $receiveTime = [datetime]$row.ReceiveTime
                        } catch {
                            $receiveTime = $row.ReceiveTime.ToString()
                        }
                    }

                    $record = [PSCustomObject]@{
                        UID         = $uid
                        PatientID   = Convert-DbValue $row.PatientID
                        PatientName = Convert-DbValue $row.PatientName
                        ReceiveTime = $receiveTime
                        Location    = $location
                        ErrorInfo   = Convert-DbValue $row.ErrorInformation
                    }
                    [void]$records.Add($record)
                }
            }
        } finally {
            if ($table) { $table.Dispose() }
            if ($adapter) { $adapter.Dispose() }
        }

        $records
    }.ToString()

    try {
        $global:dbPowerShell = [PowerShell]::Create()
        $global:dbPollTimer.Start()
        $global:dbAsyncResult = $global:dbPowerShell.AddScript($script).AddArgument($args).BeginInvoke()
    } catch {
        $global:dbPollTimer.Stop()
        Clear-DatabaseInvocation
        Set-DatabaseRetry 'Start' $_.Exception
    }
}

function Receive-DatabaseResult {
    if (-not $global:dbAsyncResult) { return }
    if (-not $global:dbAsyncResult.IsCompleted) {
        if (-not $script:dbStopRequested -and $script:dbStarted.Elapsed.TotalSeconds -ge $script:dbTimeoutSeconds) {
            $script:dbState = 'Database query timed out; waiting for cancellation'
            [void](Write-AuditEvent 'DatabaseQueryTimedOut' @{ Seconds = $script:dbTimeoutSeconds })
            Request-DatabaseCancellation
        }
        return
    }
    if ($script:dbStopResult -and -not $script:dbStopResult.IsCompleted) { return }

    $global:dbPollTimer.Stop()
    $cancelled = $script:dbStopRequested
    $records = @()
    $failure = $null
    try {
        $records = @($global:dbPowerShell.EndInvoke($global:dbAsyncResult))
    } catch {
        $failure = $_.Exception
    } finally {
        Clear-DatabaseInvocation
    }

    if ($cancelled) {
        [void](Write-AuditEvent 'DatabaseQueryCancelled' @{ Cycle = $global:loopCount })
        if ($global:isMonitoring) {
            $script:dbState = 'Retrying after database cancellation'
            $global:countdown = 5
        }
        return
    }
    if (-not $global:isMonitoring) { return }
    if ($failure) {
        Set-DatabaseRetry 'Complete' $failure
        return
    }

    $script:lastSuccess = Get-Date
    $script:dbFailures = 0
    $script:dbState = 'Monitoring'
    [void](Write-AuditEvent 'DatabaseQueryCompleted' @{ Cycle = $global:loopCount; NewCandidates = $records.Count })
    Publish-DatabaseResults $records
}

function Invoke-MonitorTick {
    if (-not $global:isMonitoring) { return }

    $global:countdown--
    if ($global:countdown -le 0 -and -not $global:isCheckingDb) {
        Save-PendingErrors
        $global:loopCount++
        $global:countdown = $global:pollSeconds
        Start-DatabaseCheckAsync
    }

    $lastChecked = 'Never'
    if ($script:lastSuccess) { $lastChecked = $script:lastSuccess.ToString('yyyy-MM-dd HH:mm:ss') }
    $auditWarning = ''
    if ($script:auditWriteFailed -or $script:auditHeartbeatFailed) { $auditWarning = ' | Audit write problem' }
    $statusLabel.Text = "$($script:dbState) | Last successful check: $lastChecked | Query: $($global:loopCount) | Pending log writes: $($script:pendingErrors.Count)$auditWarning"
}

function Save-Settings {
    $settingsPath = Join-Path $PSScriptRoot "MonitorSettings.json"
    $settings = @{
        DbPath       = $txtDbPath.Text
        LogPath      = $txtLogPath.Text
        AppLogPath   = $txtAppLogPath.Text
        Pitch        = [int]$numPitch.Value
        Duration     = [int]$numDuration.Value
        Repeats      = [int]$numRepeats.Value
        BeepInterval = [int]$numInterval.Value
        PollInterval = [int]$numPollInterval.Value
        ScanLimit    = [int]$numScanLimit.Value
    }
    $settings | ConvertTo-Json | Set-Content -Path $settingsPath -Encoding UTF8 -ErrorAction Stop
    [void](Write-AuditEvent 'SettingsSaved')
    [System.Windows.Forms.MessageBox]::Show("Settings saved to:`n$settingsPath", "Saved", 0, 64)
}

function Set-NumericControlValue($control, $value) {
    if ($null -eq $value) { return }

    $numericValue = [decimal]$value
    if ($numericValue -lt $control.Minimum) { $numericValue = $control.Minimum }
    if ($numericValue -gt $control.Maximum) { $numericValue = $control.Maximum }
    $control.Value = $numericValue
}

function Apply-Settings($s) {
    if ($s.DbPath) { $txtDbPath.Text = $s.DbPath }
    if ($s.LogPath) { $txtLogPath.Text = $s.LogPath }
    if ($s.AppLogPath) { $txtAppLogPath.Text = $s.AppLogPath }
    Set-NumericControlValue $numPitch $s.Pitch
    Set-NumericControlValue $numDuration $s.Duration
    Set-NumericControlValue $numRepeats $s.Repeats
    Set-NumericControlValue $numInterval $s.BeepInterval
    Set-NumericControlValue $numPollInterval $s.PollInterval
    Set-NumericControlValue $numScanLimit $s.ScanLimit
}

function Load-Settings {
    $settingsPath = Join-Path $PSScriptRoot "MonitorSettings.json"
    if (-not (Test-Path $settingsPath)) {
        [System.Windows.Forms.MessageBox]::Show("No saved settings file found at:`n$settingsPath", "Not Found", 0, 48)
        return
    }
    try {
        $s = Get-Content $settingsPath -Raw | ConvertFrom-Json
        Apply-Settings $s
        [void](Write-AuditEvent 'SettingsLoaded')
        [System.Windows.Forms.MessageBox]::Show("Settings loaded successfully.", "Loaded", 0, 64)
    } catch {
        [System.Windows.Forms.MessageBox]::Show("Failed to load settings.`n`n$($_.Exception.Message)", "Error", 0, 16)
    }
}

function Select-FolderWithOpenFileDialog([string]$title, [string]$currentPath) {
    $dialog                 = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title           = $title
    $dialog.Filter          = "Folders|*.folder"
    $dialog.CheckFileExists = $false
    $dialog.CheckPathExists = $true
    $dialog.ValidateNames   = $false
    $dialog.FileName        = "Select this folder"

    if (-not [string]::IsNullOrWhiteSpace($currentPath)) {
        if (Test-Path -LiteralPath $currentPath -PathType Container) {
            $dialog.InitialDirectory = $currentPath
        } else {
            $parentPath = Split-Path -Parent $currentPath
            if (-not [string]::IsNullOrWhiteSpace($parentPath) -and (Test-Path -LiteralPath $parentPath -PathType Container)) {
                $dialog.InitialDirectory = $parentPath
            }
        }
    }

    if ([string]::IsNullOrWhiteSpace($dialog.InitialDirectory)) {
        $dialog.InitialDirectory = $defaultDesktop
    }

    try {
        $result = $dialog.ShowDialog($form)
        [void](Write-AuditEvent 'FolderPickerClosed' @{ Outcome = $result.ToString() })
        if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
            if (Test-Path -LiteralPath $dialog.FileName -PathType Container) {
                return $dialog.FileName
            }

            $selectedPath = Split-Path -Parent $dialog.FileName
            if (-not [string]::IsNullOrWhiteSpace($selectedPath)) {
                return $selectedPath
            }

            return $dialog.InitialDirectory
        }

        return $null
    } finally {
        $dialog.Dispose()
    }
}

# ==============================================================================
# 7. TIMER LOGIC
# ==============================================================================
$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 1000

$timer.Add_Tick({
    try {
        Invoke-MonitorTick
    } catch {
        [void](Write-AuditEvent 'MonitorTickFailed' @{ ErrorType = $_.Exception.GetType().Name })
        $global:countdown = 5
        $statusLabel.Text = 'Monitor error; retrying. See the QC02 audit log.'
    }
})

$global:dbPollTimer = New-Object System.Windows.Forms.Timer
$global:dbPollTimer.Interval = 200
$global:dbPollTimer.Add_Tick({
    try {
        Receive-DatabaseResult
    } catch {
        [void](Write-AuditEvent 'DatabaseResultHandlingFailed' @{ ErrorType = $_.Exception.GetType().Name })
    }
})

$auditHeartbeatTimer = New-Object System.Windows.Forms.Timer
$auditHeartbeatTimer.Interval = 30000
$auditHeartbeatTimer.Add_Tick({ Update-AuditHeartbeat })

Register-AuditButtons ([ordered]@{
    StartMonitoring = $btnStart
    StopMonitoring = $btnStop
    ClearMonitor = $btnClear
    ToggleMute = $btnMute
    HistoryToday = $btnHistoryToday
    HistorySearch = $btnHistorySearch
    BrowseDatabase = $btnBrowseDb
    BrowseErrorLog = $btnBrowseLog
    BrowseAppLog = $btnBrowseAppLog
    TestDatabase = $btnTestDb
    TestAlert = $btnTestBeep
    SaveSettings = $btnSaveSettings
    LoadSettings = $btnLoadSettings
    CopyMonitorRow = $menuItemCopy
    CopyHistoryRow = $menuItemHistoryCopy
})

$tabControl.Add_SelectedIndexChanged({
    [void](Write-AuditEvent 'TabViewed' @{ Tab = $tabControl.SelectedTab.Text })
})
$tabControl.Add_MouseClick({
    param($sender, $eventArgs)
    for ($index = 0; $index -lt $sender.TabCount; $index++) {
        if ($sender.GetTabRect($index).Contains($eventArgs.Location)) {
            [void](Write-AuditEvent 'TabClicked' @{ Tab = $sender.TabPages[$index].Text })
            break
        }
    }
})

$gridErrors.Name = 'MonitorGrid'
$gridHistory.Name = 'HistoryGrid'
foreach ($grid in @($gridErrors, $gridHistory)) {
    $grid.Add_CellMouseClick({
        param($sender, $eventArgs)
        [void](Write-AuditEvent 'GridClicked' @{
            Grid = $sender.Name
            Row = $eventArgs.RowIndex
            Column = $eventArgs.ColumnIndex
            Button = $eventArgs.Button.ToString()
        })
    })
    $grid.Add_CellEnter({
        param($sender, $eventArgs)
        [void](Write-AuditEvent 'GridCellEntered' @{
            Grid = $sender.Name
            Row = $eventArgs.RowIndex
            Column = $eventArgs.ColumnIndex
        })
    })
    $grid.Add_Scroll({
        param($sender, $eventArgs)
        [void](Write-AuditEvent 'GridScrolled' @{ Grid = $sender.Name; Orientation = $eventArgs.ScrollOrientation.ToString() })
    })
}

$inputFields = [ordered]@{
    HistoryDate = $txtHistoryDate
    DatabasePath = $txtDbPath
    ErrorLogPath = $txtLogPath
    AppEventLogPath = $txtAppLogPath
    BeepPitch = $numPitch
    BeepDuration = $numDuration
    BeepRepeats = $numRepeats
    BeepInterval = $numInterval
    PollInterval = $numPollInterval
    ScanLimit = $numScanLimit
}
foreach ($field in $inputFields.GetEnumerator()) {
    $field.Value.Name = $field.Key
    $field.Value.Add_Enter({
        param($sender, $eventArgs)
        [void](Write-AuditEvent 'InputFocused' @{ Control = $sender.Name })
    })
    $field.Value.Add_MouseClick({
        param($sender, $eventArgs)
        [void](Write-AuditEvent 'ControlClicked' @{ Control = $sender.Name })
    })
    if ($field.Value -is [System.Windows.Forms.NumericUpDown]) {
        $field.Value.Add_ValueChanged({
            param($sender, $eventArgs)
            [void](Write-AuditEvent 'InputChanged' @{ Control = $sender.Name })
        })
    } else {
        $field.Value.Add_TextChanged({
            param($sender, $eventArgs)
            [void](Write-AuditEvent 'InputChanged' @{ Control = $sender.Name })
        })
    }
}

# [新增] 點擊 DataGrid 內的 "Checked" 按鈕時的觸發事件
$gridErrors.Add_CellContentClick({
    param($sender, $e)
    
    if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0) {
        return
    }

    if ($gridErrors.Columns[$e.ColumnIndex].Name -eq "Action") {
        # 移除該列資料
        $gridErrors.Rows.RemoveAt($e.RowIndex)
        [void](Write-AuditEvent 'MonitorRowAcknowledged' @{ Row = $e.RowIndex })
        Update-ErrorCountDisplay
    }
})

$btnStart.Add_Click({
    if (-not (Test-Path -LiteralPath $txtDbPath.Text -PathType Leaf)) {
        [System.Windows.Forms.MessageBox]::Show(
            "Database file not found at:`n$($txtDbPath.Text)",
            "Path Error",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
        $statusLabel.Text = "Database file not found. Check Settings."
        [void](Write-AuditEvent 'MonitoringStartRejected' @{ Reason = 'MissingDatabase' })
        return
    }

    $global:isMonitoring     = $true
    $global:pollSeconds      = $numPollInterval.Value
    $global:countdown        = 0
    $global:loopCount        = 0
    $script:lastSuccess = $null
    $script:dbFailures = 0
    $script:dbState = 'Starting'
    if ($global:isCheckingDb) { $script:dbState = 'Waiting for the previous database query' }
    Update-ErrorCountDisplay

    $btnStart.Enabled        = $false
    $btnStop.Enabled         = $true
    $txtDbPath.Enabled       = $false
    $txtLogPath.Enabled      = $false
    $txtAppLogPath.Enabled   = $false
    $btnBrowseDb.Enabled    = $false
    $btnBrowseLog.Enabled   = $false
    $btnBrowseAppLog.Enabled = $false
    $btnLoadSettings.Enabled = $false
    $numPollInterval.Enabled = $false
    $numScanLimit.Enabled    = $false

    Initialize-ProcessedUIDs
    $timer.Start()
    [void](Write-AuditEvent 'MonitoringStarted' @{ IntervalSeconds = $global:pollSeconds; ScanLimit = [int]$numScanLimit.Value })
})

$btnStop.Add_Click({
    $global:isMonitoring     = $false
    $timer.Stop()
    Request-DatabaseCancellation
    Save-PendingErrors
    [void](Write-AuditEvent 'MonitoringStopped' @{ PendingLogWrites = $script:pendingErrors.Count })
    Write-AppEventLog "Monitoring stopped by user."

    $btnStart.Enabled        = $true
    $btnStop.Enabled         = $false
    $txtDbPath.Enabled       = $true
    $txtLogPath.Enabled      = $true
    $txtAppLogPath.Enabled   = $true
    $btnBrowseDb.Enabled    = $true
    $btnBrowseLog.Enabled   = $true
    $btnBrowseAppLog.Enabled = $true
    $btnLoadSettings.Enabled = $true
    $numPollInterval.Enabled = $true
    $numScanLimit.Enabled    = $true

    $statusLabel.Text = "Monitoring stopped. Ready."
})

$btnClear.Add_Click({
    if (Show-ClearPrompt) {
        # 使用者點擊了 "Checked"
        $cleared = $gridErrors.Rows.Count
        $gridErrors.Rows.Clear()
        [void](Write-AuditEvent 'MonitorCleared' @{ Count = $cleared })
        Update-ErrorCountDisplay
    }
    # 如果使用者點擊 "Back" 或關閉視窗，什麼事都不會發生
})

$btnMute.Add_Click({
    $global:isMuted = -not $global:isMuted
    [void](Write-AuditEvent 'MuteChanged' @{ Muted = $global:isMuted })
    if ($global:isMuted) {
        $btnMute.Text      = "Unmute"
        $btnMute.BackColor = "LightGray"
    } else {
        $btnMute.Text      = "Mute"
        $btnMute.BackColor = "LightYellow"
    }
})

# History Tab Handlers
$btnHistoryToday.Add_Click({
    $txtHistoryDate.Text = (Get-Date).ToString("dd/MM/yyyy")
    Load-HistoryLogs -selectedDate (Get-Date) -wholeMonth $false
})

$btnHistorySearch.Add_Click({
    Search-HistoryByInput
})

$txtHistoryDate.Add_GotFocus({
    if ($txtHistoryDate.Text -eq "dd/mm/yyyy") {
        $txtHistoryDate.Text = ""
    }
})

$menuItemHistoryCopy.Add_Click({
    if ($gridHistory.SelectedRows.Count -gt 0) {
        $row     = $gridHistory.SelectedRows[0]
        $rowText = ($row.Cells | ForEach-Object { $_.Value }) -join "`t"
        try {
            [System.Windows.Forms.Clipboard]::SetText($rowText)
            [void](Write-AuditEvent 'RowCopied' @{ Grid = $row.DataGridView.Name; Row = $row.Index })
        } catch {
            [void](Write-AuditEvent 'RowCopyFailed' @{ ErrorType = $_.Exception.GetType().Name })
            $statusLabel.Text = 'Could not copy the selected row.'
        }
    }
})

$btnTestBeep.Add_Click({ Start-CustomBeepAsync })

$btnBrowseDb.Add_Click({
    $dialog        = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Filter = "Access Database (*.mdb)|*.mdb|All Files (*.*)|*.*"
    $dialog.Title  = "Select Database File"
    try {
        $result = $dialog.ShowDialog($form)
        [void](Write-AuditEvent 'FilePickerClosed' @{ Control = 'BrowseDatabase'; Outcome = $result.ToString() })
        if ($result -eq [System.Windows.Forms.DialogResult]::OK) { $txtDbPath.Text = $dialog.FileName }
    } finally {
        $dialog.Dispose()
    }
})

$btnBrowseLog.Add_Click({
    $selectedPath = Select-FolderWithOpenFileDialog "Select Error Log Output Folder" $txtLogPath.Text
    if ($selectedPath) { $txtLogPath.Text = $selectedPath }
})

$btnBrowseAppLog.Add_Click({
    $selectedPath = Select-FolderWithOpenFileDialog "Select App Event Log Folder" $txtAppLogPath.Text
    if ($selectedPath) { $txtAppLogPath.Text = $selectedPath }
})

$btnTestDb.Add_Click({
    $mdbPath = $txtDbPath.Text
    if (-not (Test-Path $mdbPath)) {
        [System.Windows.Forms.MessageBox]::Show("Database file not found at:`n$mdbPath", "Path Error", 0, 16)
        return
    }

    $testAdapter = $null
    $testTable   = $null

    try {
        $testConn    = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$mdbPath;OLE DB Services=-2;"
        $testAdapter = New-Object System.Data.OleDb.OleDbDataAdapter("SELECT TOP 1 UID FROM Receive", $testConn)
        $testAdapter.SelectCommand.CommandTimeout = 20
        $testTable   = New-Object System.Data.DataTable
        $testAdapter.Fill($testTable) | Out-Null
        [void](Write-AuditEvent 'DatabaseTestCompleted')
        [System.Windows.Forms.MessageBox]::Show("Database connection successful!", "Success", 0, 64)
    } catch {
        [void](Write-AuditEvent 'DatabaseTestFailed' @{ ErrorType = $_.Exception.GetType().Name; ErrorCode = $_.Exception.HResult })
        [System.Windows.Forms.MessageBox]::Show("Cannot connect to database.`n`nDetails: $($_.Exception.Message)", "Connection Failed", 0, 16)
    } finally {
        if ($testTable) { $testTable.Dispose() }
        if ($testAdapter) { $testAdapter.Dispose() }
    }
})

$menuItemCopy.Add_Click({
    if ($gridErrors.SelectedRows.Count -gt 0) {
        $row     = $gridErrors.SelectedRows[0]
        $rowText = ($row.Cells | ForEach-Object { $_.Value }) -join "`t"
        try {
            [System.Windows.Forms.Clipboard]::SetText($rowText)
            [void](Write-AuditEvent 'RowCopied' @{ Grid = $row.DataGridView.Name; Row = $row.Index })
        } catch {
            [void](Write-AuditEvent 'RowCopyFailed' @{ ErrorType = $_.Exception.GetType().Name })
            $statusLabel.Text = 'Could not copy the selected row.'
        }
    }
})

$btnSaveSettings.Add_Click({
    try { Save-Settings } catch {
        [void](Write-AuditEvent 'SettingsSaveFailed' @{ ErrorType = $_.Exception.GetType().Name })
        $statusLabel.Text = 'Could not save settings.'
    }
})
$btnLoadSettings.Add_Click({ Load-Settings })

# 建立一個專門用來延遲跳出彈窗的計時器
$global:delayedCloseTimer = New-Object System.Windows.Forms.Timer
$global:delayedCloseTimer.Interval = 50 # 延遲 50 毫秒
$global:delayedCloseTimer.Add_Tick({
    # 觸發後立刻停止，避免重複執行
    $global:delayedCloseTimer.Stop()

    # 安全地跳出彈窗
    if (Show-ClosePrompt) {
        $global:isCloseApproved = $true
        $script:closeOutcome = 'UserConfirmed'
        $form.Close()
    } else {
        # 密碼錯誤或按了 X，重置狀態，主程式維持開啟
        $global:isClosePromptOpen = $false
    }
})

$form.Add_FormClosing({
    param($sender, $e)

    [void](Write-AuditEvent 'CloseRequested' @{ Reason = $e.CloseReason.ToString() })
    if ($e.CloseReason -eq [System.Windows.Forms.CloseReason]::WindowsShutDown) {
        $script:closeOutcome = 'WindowsShutdown'
        return
    }
    if ($global:isCloseApproved) { return }

    # 2. 任何情況下，第一時間無條件「攔截」關閉動作，把控制權還給主視窗
    $e.Cancel = $true

    # 3. 防止狂點叉叉導致重複觸發
    if ($global:isClosePromptOpen) { return }
    $global:isClosePromptOpen = $true

    # 4. 啟動計時器，讓彈窗在 FormClosing 事件完全結束後才跳出來
    $global:delayedCloseTimer.Start()
})

# ==============================================================================
# 9. START APP — Auto-load settings silently if file exists
# ==============================================================================
$autoSettingsPath = Join-Path $PSScriptRoot "MonitorSettings.json"
if (Test-Path $autoSettingsPath) {
    try {
        $s = Get-Content $autoSettingsPath -Raw | ConvertFrom-Json
        Apply-Settings $s
    } catch {
        [System.Diagnostics.Debug]::WriteLine("Failed to auto-load settings: $($_.Exception.Message)")
        $statusLabel.Text = "Failed to auto-load settings."
    }
}

$script:previousWindowState = $form.WindowState
$form.Add_Resize({
    if ($form.WindowState -ne $script:previousWindowState) {
        $script:previousWindowState = $form.WindowState
        [void](Write-AuditEvent 'WindowStateChanged' @{ State = $form.WindowState.ToString() })
    }
})

$form.Add_Shown({
    [void](Write-AuditEvent 'WindowShown')
    [void](Write-AuditEvent 'TabViewed' @{ Tab = $tabControl.SelectedTab.Text })
    [void](Write-AuditEvent 'AutoStartRequested')
    $btnStart.PerformClick()
})

Start-AuditSession
$auditHeartbeatTimer.Start()
try {
    $form.ShowDialog() | Out-Null
} catch {
    $script:closeOutcome = 'UnhandledError'
    [void](Write-AuditEvent 'UnhandledError' @{ ErrorType = $_.Exception.GetType().FullName; ErrorCode = $_.Exception.HResult })
    throw
} finally {
    try {
        Invoke-AppShutdownCleanup
    } finally {
        Complete-AuditSession $script:closeOutcome
    }
}



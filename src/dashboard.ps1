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
$btnMute.Visible = $true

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
$defaultDbPath = Join-Path $defaultDesktop "local.mdb"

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
$toolTip.SetToolTip($txtAppLogPath,   "App start/stop and connection events are logged here.`nFilename format: AppEvent_log_YYYY-MM.csv")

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
$statusLabel = New-Object System.Windows.Forms.ToolStripStatusLabel
$statusLabel.Text = "Ready. Click 'Run App' to start monitoring."
$statusBar.Items.Add($statusLabel) | Out-Null
$form.Controls.Add($statusBar)

# ==============================================================================
# 6. CORE LOGIC & FUNCTIONS
# ==============================================================================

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

    $global:beepPowerShell = [PowerShell]::Create()
    $global:beepAsyncResult = $global:beepPowerShell.AddScript($script).AddArgument($beepSettings).BeginInvoke()

    if (-not $global:beepPollTimer) {
        $global:beepPollTimer = New-Object System.Windows.Forms.Timer
        $global:beepPollTimer.Interval = 500
        $global:beepPollTimer.Add_Tick({
            if ($global:beepAsyncResult -and $global:beepAsyncResult.IsCompleted) {
                try {
                    $global:beepPowerShell.EndInvoke($global:beepAsyncResult) | Out-Null
                } catch {
                    [System.Diagnostics.Debug]::WriteLine("Async beep failed: $($_.Exception.Message)")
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

function Play-CustomBeep {
    if ($global:isMuted) { return }
    $pitch    = [int]$numPitch.Value
    $duration = [int]$numDuration.Value
    $repeats  = [int]$numRepeats.Value
    $interval = [int]$numInterval.Value
    for ($i = 0; $i -lt $repeats; $i++) {
        [console]::Beep($pitch, $duration)
        if ($i -lt ($repeats - 1)) { Start-Sleep -Milliseconds $interval }
    }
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
            $entry | Export-Csv -Path $log_file -Append -NoTypeInformation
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
        New-Item -ItemType Directory -Path $log_path -Force | Out-Null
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
            $recordToWrite | Export-Csv -Path $log_file -Append -NoTypeInformation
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

    if ($mm -lt 1 -or $mm -gt 12) {
        [System.Windows.Forms.MessageBox]::Show("Month must be between 01 and 12.", "Invalid Month", 0, 48)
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

    $result = $promptForm.ShowDialog($form)
    $promptForm.Dispose()

    return ($result -eq [System.Windows.Forms.DialogResult]::OK)
}

function Show-ClosePrompt([string]$action='Exit') {
    if(!$script:configured -and !(Read-Key 'Verifier')){return $true} # empty setup only
    if(!(Read-Key 'Verifier')){
        [void][Windows.Forms.MessageBox]::Show('Administrator setup or password reset required.')
        Open-Admin
        return $false
    }
    $promptForm = New-Object System.Windows.Forms.Form
    $promptForm.Text = "QC02 - $action"
    $promptForm.Size = New-Object System.Drawing.Size(420, 190)
    $promptForm.StartPosition = "CenterScreen"
    $promptForm.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $promptForm.MaximizeBox = $false
    $promptForm.MinimizeBox = $false

    $lblPrompt = New-Object System.Windows.Forms.Label
    $lblPrompt.Text = "Enter password to confirm: $action"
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
    $btnCloseAnyway.Text = $action
    $btnCloseAnyway.Location = New-Object System.Drawing.Point(280, 100)
    $btnCloseAnyway.Size = New-Object System.Drawing.Size(100, 30)
    $promptForm.Controls.Add($btnCloseAnyway)

    $btnCloseAnyway.Add_Click({
        if (Test-Secret $txtClosePassword.Text) {
            $promptForm.DialogResult = [System.Windows.Forms.DialogResult]::OK
        } else {
            [void][System.Windows.Forms.MessageBox]::Show(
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
    $promptForm.Dispose()

    return ($result -eq [System.Windows.Forms.DialogResult]::OK)
}

function Invoke-AppShutdownCleanup {
    if ($global:hasShutdownCleanup) { return }
    $health.Stop()
    $ipc.Write(0,[int]1)
    $deadline=$watch.ElapsedMilliseconds+2500
    while($ipc.ReadInt32(0) -eq 1 -and $watch.ElapsedMilliseconds -lt $deadline){Start-Sleep -Milliseconds 50}

    if ($global:isMonitoring) {
        Write-AppEventLog "App closed while monitoring was active."
    }

    $timer.Stop()
    if ($global:dbPollTimer) { $global:dbPollTimer.Stop() }
    if ($global:beepPollTimer) { $global:beepPollTimer.Stop() }
    if ($global:dbPowerShell) {
        try { $global:dbPowerShell.Stop() } catch { [System.Diagnostics.Debug]::WriteLine("Failed to stop DB runspace: $($_.Exception.Message)") }
        $global:dbPowerShell.Dispose()
        $global:dbPowerShell = $null
        $global:dbAsyncResult = $null
    }
    if ($global:beepPowerShell) {
        try { $global:beepPowerShell.Stop() } catch { [System.Diagnostics.Debug]::WriteLine("Failed to stop beep runspace: $($_.Exception.Message)") }
        $global:beepPowerShell.Dispose()
        $global:beepPowerShell = $null
        $global:beepAsyncResult = $null
    }
    $global:isMonitoring = $false
    $global:isCheckingDb = $false
    $global:isBeeping = $false
    $global:hasShutdownCleanup = $true
}

$script:failures=0
$script:lastOK='--'
$script:discard=$false
function Report-DbFailure {
    $script:failures++
    if($script:failures -eq 1){Write-AppEventLog 'Database unavailable. Reconnecting.'}
    $global:countdown=if($script:failures -ge 3){30}else{5}
    $statusLabel.Text="Reconnecting in $($global:countdown)s"
}
function Check-Database {
    if($global:isCheckingDb -or $ipc.ReadInt32(32) -ne 0){return}
    try {
        $request=@{MdbPath=$txtDbPath.Text;Limit=[int]$numScanLimit.Value;ProcessedUIDs=@($global:processedUIDSet)}
        Send-Frame $request 1
        $global:isCheckingDb=$true
        $script:discard=$false
        $statusLabel.Text='Querying database...'
    } catch {Report-DbFailure}
}
function Complete-Query {
    $phase=$ipc.ReadInt32(32)
    if($phase -notin 2,3){return}
    try{
        if(!$global:isMonitoring -or $script:discard){return}
        if($phase -eq 3){Report-DbFailure;return}
        try{$records=(Read-Frame).Rows}catch{Report-DbFailure;return}
        if($script:failures){Write-AppEventLog 'Database connection restored.'}
        $script:failures=0
        $script:lastOK=(Get-Date).ToString('HH:mm:ss')
        $global:countdown=$global:pollSeconds
        $global:loopCount++
        $newErrorFound=$false
        foreach($record in $records){
            if(!$record -or [string]::IsNullOrWhiteSpace($record.UID)){continue}
            $record.UID=$record.UID.Trim()
            if($global:processedUIDSet.Add($record.UID)){
                try{
                    Write-ErrorLogGui -record $record
                    Write-AppEventLog "New receive error at $($record.Location)"
                } catch {
                    [void]$global:processedUIDSet.Remove($record.UID)
                    Write-AppEventLog 'Error CSV append failed. Will retry.'
                    $statusLabel.Text='Error CSV write failed.'
                }
                [void]$gridErrors.Rows.Insert(0,$record.ReceiveTime,$record.UID,$record.PatientName,$record.PatientID,$record.Location,$record.ErrorInfo)
                $newErrorFound=$true
            }
        }
        if($newErrorFound){
            Update-ErrorCountDisplay
            if($breakMute.Checked){Set-Mute 0}
            Start-CustomBeepAsync
        }
    } finally {
        $ipc.Write(32,[int]0)
        $global:isCheckingDb=$false
    }
}

# Extra controls occupy the unused right side of Main's Settings page.
$minutes=New-Object Windows.Forms.ComboBox
$minutes.DropDownStyle='DropDownList'
$minutes.Items.AddRange([object[]]@('1','5','10','15','30'))
$minutes.SelectedIndex=1
$breakMute=New-Object Windows.Forms.CheckBox
$breakMute.Text='New UID breaks mute'
$breakMute.Checked=$true
$auto=New-Object Windows.Forms.CheckBox
$auto.Text='Start with Windows (all users)'
$retain=New-Object Windows.Forms.NumericUpDown
$retain.Maximum=120
$retain.Value=0
function Place($control,$y){
    $control.Location=[Drawing.Point]::new(640,$y)
    $control.Width=280
    $tabSettings.Controls.Add($control)
}
function Caption($text,$y){
    $label=New-Object Windows.Forms.Label
    $label.Text=$text
    Place $label $y
}
Caption 'Default mute (minutes)' 20
Place $minutes 43
Place $breakMute 73
Place $auto 102
Caption 'App event log months (0 = keep all)' 136
Place $retain 158
Caption 'Current password (not required for reset)' 202
$old=New-Object Windows.Forms.TextBox
$newPass=New-Object Windows.Forms.TextBox
$confirmPass=New-Object Windows.Forms.TextBox
foreach($box in $old,$newPass,$confirmPass){$box.UseSystemPasswordChar=$true}
Place $old 225
Caption 'New password / confirm' 259
Place $newPass 282
Place $confirmPass 312
$change=New-Object Windows.Forms.Button
$change.Text='Change password'
Place $change 349
$reset=New-Object Windows.Forms.Button
$reset.Text='Administrator reset'
Place $reset 382
function Update-Secret([bool]$resetMode){
    try{
        if(!$admin){throw 'Administrator required'}
        if(!$resetMode -and !(Test-Secret $old.Text)){throw 'Incorrect current password.'}
        if($newPass.Text.Length -lt 4 -or $newPass.Text -cne $confirmPass.Text){throw 'Enter matching passwords of at least four characters.'}
        if($resetMode -and [Windows.Forms.MessageBox]::Show('Reset the exit password? This action will be logged.','QC02',4,48) -ne 'Yes'){return}
        $action=if($resetMode){'Administrator password reset'}else{'Password change'}
        Write-Audit "$action requested"
        Set-Secret $newPass.Text
        Write-Audit "$action completed"
        [void][Windows.Forms.MessageBox]::Show('Password updated.')
    }catch{[void][Windows.Forms.MessageBox]::Show($_.Exception.Message)}
    finally{foreach($box in $old,$newPass,$confirmPass){$box.Clear()}}
}
$change.Add_Click({Update-Secret $false})
$reset.Add_Click({Update-Secret $true})
if(!$admin){$tabControl.TabPages.Remove($tabSettings)}
if($configOnly){
    $tabControl.TabPages.Remove($tabMonitor)
    $tabControl.TabPages.Remove($tabHistory)
    $form.Text='QC02 - Administrator Settings'
}
function Save-Settings {
    if(!$admin){return}
    try {
        foreach($path in $txtDbPath.Text,$txtLogPath.Text,$txtAppLogPath.Text){
            if($path -notmatch '^[a-zA-Z]:\\' -or $path.Contains(';')){throw 'Use absolute local paths without semicolons.'}
        }
        if($txtDbPath.Text -notmatch '\.mdb$'){throw 'Select the RA600 MDB file.'}
        $s=@{
            DbPath=$txtDbPath.Text;LogPath=$txtLogPath.Text;AppLogPath=$txtAppLogPath.Text
            Pitch=[int]$numPitch.Value;Duration=[int]$numDuration.Value;Repeats=[int]$numRepeats.Value
            BeepInterval=[int]$numInterval.Value;PollInterval=[int]$numPollInterval.Value
            ScanLimit=[int]$numScanLimit.Value;MuteMinutes=[int]$minutes.SelectedItem
            BreakMute=$breakMute.Checked;AutoStart=$auto.Checked;KeepMonths=[int]$retain.Value
            Revision=[guid]::NewGuid().ToString()
        }
        $run=$machine.CreateSubKey($runPath)
        try{
            if($auto.Checked){$run.SetValue('QC02','"'+$env:QC02_EXE+'"')}
            else{$run.DeleteValue('QC02',$false)}
        }finally{$run.Dispose()}
        $previous=Read-Config
        $json=$s|ConvertTo-Json -Compress
        if($previous){Save-Key Backup ($previous|ConvertTo-Json -Compress)}else{Save-Key Backup $json}
        Save-Key Settings $json
        Write-Audit "Settings saved $($s.Revision), auto-start $($s.AutoStart)"
        [void][Windows.Forms.MessageBox]::Show('Settings saved. Monitoring will apply them after the current scan.')
    } catch {[void][Windows.Forms.MessageBox]::Show($_.Exception.Message,'Settings error')}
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

    if([string]$s.MuteMinutes -in '1','5','10','15','30'){$minutes.SelectedItem=[string]$s.MuteMinutes}
    $breakMute.Checked=$s.BreakMute -ne $false
    $auto.Checked=[bool]$s.AutoStart
    Set-NumericControlValue $retain $s.KeepMonths
}
function Load-Settings {
    $saved=Read-Config
    if($saved){Apply-Settings $saved}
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
        if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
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
    if(!$global:isMonitoring -or $global:isCheckingDb){return}
    if($script:failures){$statusLabel.Text="Reconnecting in $($global:countdown)s"}
    else{$statusLabel.Text="Last checked: $script:lastOK  |  Next check in $($global:countdown)s  |  Loop: $global:loopCount"}
    $global:countdown--
    if($global:countdown -le 0){Check-Database}
})
# 8. EVENT HANDLERS
# ==============================================================================

# [新增] 點擊 DataGrid 內的 "Checked" 按鈕時的觸發事件
$gridErrors.Add_CellContentClick({
    param($sender, $e)
    
    if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0) {
        return
    }

    if ($gridErrors.Columns[$e.ColumnIndex].Name -eq "Action") {
        # 移除該列資料
        $gridErrors.Rows.RemoveAt($e.RowIndex)
        Update-ErrorCountDisplay
    }
})

function Start-Monitoring {

    if(!$script:configured -or $global:isMonitoring){return}
    $ipc.Write(16,[int]0)
    $script:failures=0
    $global:isMonitoring     = $true
    $global:pollSeconds      = [int]$numPollInterval.Value
    $global:countdown        = 0
    $global:loopCount        = 0
    Update-ErrorCountDisplay

    $btnStart.Enabled        = $false
    $btnStop.Enabled         = $true
    $txtDbPath.Enabled       = $false
    $txtLogPath.Enabled      = $false
    $txtAppLogPath.Enabled   = $false
    $numPollInterval.Enabled = $false
    $numScanLimit.Enabled    = $false

    foreach($control in $btnBrowseDb,$btnBrowseLog,$btnBrowseAppLog,$btnLoadSettings){$control.Enabled=$false}
    Initialize-ProcessedUIDs
    $timer.Start()
}
$btnStart.Add_Click({Start-Monitoring})

function Stop-Monitoring {

    if(!(Show-ClosePrompt 'Stop')){return}
    $ipc.Write(16,[int]1)
    $script:discard=$true
    $global:isMonitoring     = $false
    $timer.Stop()
    # Discard the pending read, never accept its result after Stop.
    Write-AppEventLog "Monitoring stopped by user."

    $btnStart.Enabled        = $true
    $btnStop.Enabled         = $false
    $txtDbPath.Enabled       = $true
    $txtLogPath.Enabled      = $true
    $txtAppLogPath.Enabled   = $true
    $numPollInterval.Enabled = $true
    $numScanLimit.Enabled    = $true

    foreach($control in $btnBrowseDb,$btnBrowseLog,$btnBrowseAppLog,$btnLoadSettings){$control.Enabled=$true}
    $statusLabel.Text = "Monitoring stopped. Ready."
}
$btnStop.Add_Click({Stop-Monitoring})

$btnClear.Add_Click({
    if (Show-ClearPrompt) {
        # 使用者點擊了 "Checked"
        $gridErrors.Rows.Clear()
        Update-ErrorCountDisplay
    }
    # 如果使用者點擊 "Back" 或關閉視窗，什麼事都不會發生
})

$script:muteEnd=0
function Set-Mute([int]$duration){
    $global:isMuted=$duration -gt 0
    $script:muteEnd=$watch.ElapsedMilliseconds+60000*$duration
    if($global:isMuted){
        $btnMute.BackColor='LightGray'
        if($global:beepPowerShell -and $global:beepPowerShell.InvocationStateInfo.State -eq 'Running'){[void]$global:beepPowerShell.BeginStop($null,$null)}
    }else{
        $btnMute.Text='Mute'
        $btnMute.BackColor='LightYellow'
    }
}
$btnMute.Visible=$true
function Switch-Mute {
    if($global:isMuted){Set-Mute 0}else{Set-Mute ([int]$minutes.SelectedItem)}
}
$btnMute.Add_Click({Switch-Mute})
$muteMenu=New-Object Windows.Forms.ContextMenuStrip
foreach($duration in 1,5,10,15,30){
    $item=$muteMenu.Items.Add("Mute $duration min")
    $item.Tag=$duration
    $item.Add_Click({param($sender,$e) Set-Mute ([int]$sender.Tag)})
}
$btnMute.ContextMenuStrip=$muteMenu
$toolTip.SetToolTip($btnMute,'Click for default duration. Right-click to choose minutes.')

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
        [System.Windows.Forms.Clipboard]::SetText($rowText)
    }
})

$btnTestBeep.Add_Click({ Play-CustomBeep })

$btnBrowseDb.Add_Click({
    $dialog        = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Filter = "Access Database (*.mdb)|*.mdb|All Files (*.*)|*.*"
    $dialog.Title  = "Select Database File"
    try {
        if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $txtDbPath.Text = $dialog.FileName }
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
        $testConn    = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$mdbPath;Mode=Read;OLE DB Services=-2;"
        $testAdapter = New-Object System.Data.OleDb.OleDbDataAdapter("SELECT TOP 1 UID FROM Receive", $testConn)
        $testTable   = New-Object System.Data.DataTable
        $testAdapter.Fill($testTable) | Out-Null
        [System.Windows.Forms.MessageBox]::Show("Database connection successful!", "Success", 0, 64)
    } catch {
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
        [System.Windows.Forms.Clipboard]::SetText($rowText)
    }
})

$btnSaveSettings.Add_Click({ Save-Settings })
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
        # 密碼正確，真正呼叫關閉主程式
        $form.Close()
    } else {
        # 密碼錯誤或按了 X，重置狀態，主程式維持開啟
        $global:isClosePromptOpen = $false
    }
})

$form.Add_FormClosing({
    param($sender, $e)

    if($configOnly){$ipc.Write(0,[int]1);return}
    if($e.CloseReason -eq 'WindowsShutDown'){
        $global:isCloseApproved=$true
    }

    # 1. 如果已經授權關閉，執行清理並放行
    if ($global:isCloseApproved) {
        Invoke-AppShutdownCleanup
        return
    }

    # 2. 任何情況下，第一時間無條件「攔截」關閉動作，把控制權還給主視窗
    $e.Cancel = $true

    # 3. 防止狂點叉叉導致重複觸發
    if ($global:isClosePromptOpen) { return }
    $global:isClosePromptOpen = $true

    # 4. 啟動計時器，讓彈窗在 FormClosing 事件完全結束後才跳出來
    $global:delayedCloseTimer.Start()
})
function Show-Dashboard {
    if(!$form.Visible){$form.Show()}
    $form.WindowState='Normal'
    $form.Activate()
}
function Sync-Config {
    if($global:isCheckingDb){return}
    $s=Read-Config
    if(!$s){return}
    if($script:revision -eq $s.Revision -and $script:configured){return}
    $reload=$script:configured -and ($script:logFolder -ne $s.LogPath)
    Apply-Settings $s
    $script:logFolder=$s.LogPath
    $script:revision=$s.Revision
    $global:pollSeconds=[int]$numPollInterval.Value
    $global:countdown=0
    $script:failures=0
    if($script:usingBackup){Write-AppEventLog 'Invalid configuration. Using backup.'}
    if($reload -and $global:isMonitoring){Initialize-ProcessedUIDs}
    if(!$script:configured){
        $script:configured=$true
        $btnStart.Enabled=$true
        if($ipc.ReadInt32(16) -eq 0){Start-Monitoring}
        else{$statusLabel.Text='Monitoring stopped by user.'}
        if($ipc.ReadInt32(20)){Write-AppEventLog "Automatic recovery #$($ipc.ReadInt32(20))"}
    }
}
function Trim-EventLogs {
    if($retain.Value -lt 1 -or !$script:configured){return}
    $cutoff=(Get-Date).AddMonths(1-[int]$retain.Value).ToString('yyyy-MM')
    Get-ChildItem -LiteralPath $txtAppLogPath.Text -Filter 'AppEvent_log_????-??.csv' -File -ErrorAction SilentlyContinue |
        Where-Object {$_.Name -match '^AppEvent_log_(\d{4}-\d{2})\.csv$' -and $Matches[1] -lt $cutoff} |
        Remove-Item -ErrorAction SilentlyContinue
}
if($configOnly){
    $saved=Read-Config
    if($saved){Apply-Settings $saved}
    $statusLabel.Text='Administrator Settings. Closing this window does not stop QC02.'
    [void]$form.ShowDialog()
    $ipc.Write(0,[int]1)
    exit 0
}
$tray=New-Object Windows.Forms.NotifyIcon
$tray.Icon=[Drawing.SystemIcons]::Application
$tray.Text='QC02'
$trayMenu=New-Object Windows.Forms.ContextMenuStrip
$trayMenu.Items.Add('Open Dashboard').Add_Click({Show-Dashboard})
$trayMenu.Items.Add('Mute / Unmute').Add_Click({Switch-Mute})
$trayMenu.Items.Add('Run Check Now').Add_Click({if($global:isMonitoring){Check-Database}})
$trayMenu.Items.Add('Stop / Resume').Add_Click({
    if($global:isMonitoring){Stop-Monitoring}else{Start-Monitoring}
})
$trayMenu.Items.Add('System Health').Add_Click({
    $age=[math]::Round(($watch.ElapsedMilliseconds-$script:peerTime)/1000,1)
    $msg="Engine heartbeat age: $age s`nLast successful query: $script:lastOK`nConsecutive failures: $script:failures`nRecoveries: $($ipc.ReadInt32(20))`nMonitoring: $global:isMonitoring`nACE host: $([IntPtr]::Size*8) bit"
    [void][Windows.Forms.MessageBox]::Show($msg,'QC02 Health')
})
$trayMenu.Items.Add('Administrator Settings').Add_Click({Open-Admin})
$trayMenu.Items.Add('Exit').Add_Click({$form.Close()})
$tray.ContextMenuStrip=$trayMenu
$tray.Add_DoubleClick({Show-Dashboard})
$tray.Visible=$true
$script:configured=$false
$btnStart.Enabled=$false
$script:nextConfig=0
$script:nextTrim=0
$health=New-Object Windows.Forms.Timer
$health.Interval=250
$script:busy=$false
$health.Add_Tick({
    if($script:busy){return}
    $script:busy=$true
    try{
        if($ipc.ReadInt32(0)){
            $global:isCloseApproved=$true
            $form.Close()
            return
        }
        Pulse 4 8
        if($ipc.ReadInt32(28)){$ipc.Write(28,[int]0);Show-Dashboard}
        Complete-Query
        $now=$watch.ElapsedMilliseconds
        if($now -ge $script:nextConfig){
            $script:nextConfig=$now+3000
            Sync-Config
        }
        if($now -ge $script:nextTrim -and $script:configured){
            $script:nextTrim=$now+86400000
            Trim-EventLogs
        }
        if($global:isMuted){
            $left=$script:muteEnd-$now
            if($left -le 0){Set-Mute 0}
            else{$btnMute.Text=([timespan]::FromMilliseconds($left)).ToString('mm\:ss')}
        }
        $tray.Text=if(!$global:isMonitoring){'QC02 - stopped'}elseif($script:failures){'QC02 - reconnecting'}else{'QC02 - monitoring'}
    }catch{
        $statusLabel.Text="Monitor error: $($_.Exception.Message)"
        if($_.Exception.Message -eq 'Supervisor disconnected'){
            $health.Stop()
            [void][Windows.Forms.MessageBox]::Show('Monitoring interrupted. Relaunch QC02.')
            $global:isCloseApproved=$true
            $form.Close()
        }
    }finally{$script:busy=$false}
})
$form.Add_Shown({
    $statusLabel.Text='Setup required. Open Administrator Settings from the tray and save the local MDB and log paths.'
    $ipc.Write(24,[int]1)
    $health.Start()
    if(!(Read-Config)){
        if($admin){$tabControl.SelectedTab=$tabSettings}else{
            Open-Admin
        }
    }
})
try{[void]$form.ShowDialog()}finally{
    $tray.Dispose()
    $health.Dispose()
    $form.Dispose()
}


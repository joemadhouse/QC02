param([ValidateSet('Scan', 'Test', 'Baseline', 'History')][string]$QcWorker)

$script:qcWorkerFunctions = {
    function Get-LoggedAlertUids([string]$folder) {
        if (-not [IO.Directory]::Exists($folder)) { return }
        foreach ($path in [IO.Directory]::EnumerateFiles($folder, 'Error_log_????-??.csv')) {
            Import-Csv -LiteralPath $path -ErrorAction Stop | ForEach-Object {
                if (-not [string]::IsNullOrWhiteSpace($_.UID)) { $_.UID.Trim() }
            }
        }
    }

    function Invoke-ScanWorker($settings, [bool]$testOnly = $false) {
        if (-not [IO.File]::Exists($settings.Database)) {
            throw [IO.FileNotFoundException]::new('The configured MDB could not be opened.')
        }
        $processed = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
        foreach ($uid in $settings.KnownUids) { [void]$processed.Add([string]$uid) }
        $builder = New-Object System.Data.OleDb.OleDbConnectionStringBuilder
        $builder['Provider'] = 'Microsoft.ACE.OLEDB.12.0'
        $builder['Data Source'] = [string]$settings.Database
        $builder['OLE DB Services'] = -2
        $connection = New-Object System.Data.OleDb.OleDbConnection($builder.ConnectionString)
        $command = $null
        $reader = $null
        $records = New-Object 'System.Collections.Generic.List[object]'
        try {
            $connection.Open()
            $command = $connection.CreateCommand()
            $command.CommandTimeout = 20
            if ($testOnly) {
                $command.CommandText = 'SELECT TOP 1 UID FROM Receive'
                [void]$command.ExecuteScalar()
                return @{ Records = @() }
            }

            $command.CommandText = 'SELECT [Status] FROM [Receive] WHERE 1 = 0'
            $reader = $command.ExecuteReader()
            $textStatus = $reader.GetFieldType(0) -eq [string]
            $reader.Dispose()
            $reader = $null

            # No row window or receive-time cursor. Older rows can become errors later.
            # Filter text status in PowerShell so older MDBs keep their existing status parsing.
            $query = 'SELECT [UID], [Status], [ErrorInformation], [ReceiveTime], [PatientName], [PatientID], [Name] FROM [Receive]'
            if (-not $textStatus) { $query += ' WHERE [Status] = 1' }
            $command.CommandText = $query + ' ORDER BY [ReceiveTime]'
            $reader = $command.ExecuteReader()
            while ($records.Count -lt [int]$settings.Limit -and $reader.Read()) {
                $status = 0
                if (-not [int]::TryParse([string]$reader['Status'], [ref]$status) -or $status -ne 1) { continue }
                $uid = [string]$reader['UID']
                if ([string]::IsNullOrWhiteSpace($uid)) { continue }
                $uid = $uid.Trim()
                if (-not $processed.Add($uid)) { continue }

                $location = switch (([string]$reader['Name']).Trim()) {
                    'DRXEVP04703' { 'OB RM1' }
                    'DRXEVP04704' { 'OB RM2' }
                    'DR1'         { 'NB RM1' }
                    'DR2'         { 'NB RM2' }
                    default       { 'Other' }
                }
                $receiveTime = $reader['ReceiveTime']
                if ($receiveTime -is [datetime]) {
                    $receiveTime = $receiveTime.ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture)
                }
                $records.Add([pscustomobject][ordered]@{
                    UID         = $uid
                    PatientID   = [string]$reader['PatientID']
                    PatientName = [string]$reader['PatientName']
                    ReceiveTime = [string]$receiveTime
                    Location    = $location
                    ErrorInfo   = [string]$reader['ErrorInformation']
                })
            }
        } finally {
            if ($reader) { $reader.Dispose() }
            if ($command) { $command.Dispose() }
            $connection.Dispose()
        }

        return @{ Records = @($records.ToArray()) }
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

    function Convert-LogReceiveTime {
        param(
            [string]$value,
            [string]$uid = $null
        )

        if (-not [string]::IsNullOrWhiteSpace($value)) {
            $canonical = [datetime]::MinValue
            if ([datetime]::TryParseExact($value.Trim(), 'yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$canonical)) {
                return $canonical
            }
        }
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

        if ($candidates.Count -eq 1) { return $candidates[0] }
        if ($uidDate) {
            foreach ($candidate in $candidates) {
                if ($candidate.Date -eq $uidDate.Date) { return $candidate }
            }
        }
        if ($candidates.Count -gt 0) { return $candidates[0] }
        return $uidDateTime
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

    function Find-AlertHistory($settings) {
        $selectedDate = [datetime]::ParseExact($settings.Date, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
        $matching = New-Object 'System.Collections.Generic.List[object]'
        $invalid = 0
        $unreadable = 0
        if ([IO.Directory]::Exists($settings.LogFolder)) {
            foreach ($path in [IO.Directory]::EnumerateFiles($settings.LogFolder, 'Error_log_????-??.csv')) {
                try {
                    $records = @(Import-Csv -LiteralPath $path -ErrorAction Stop)
                    Assert-ErrorLogSchema -records $records
                } catch {
                    $unreadable++
                    continue
                }
                foreach ($record in $records) {
                    if ([string]::IsNullOrWhiteSpace($record.UID)) { continue }
                    $received = Convert-LogReceiveTime $record.ReceiveTime $record.UID
                    if ($null -eq $received) { $invalid++; continue }
                    if ($settings.WholeMonth) {
                        if ($received.Year -ne $selectedDate.Year -or $received.Month -ne $selectedDate.Month) { continue }
                    } elseif ($received.Date -ne $selectedDate.Date) { continue }
                    $matching.Add([pscustomobject]@{
                        ReceiveTime = $received.ToString('yyyy-MM-dd HH:mm:ss')
                        UID = $record.UID; PatientName = $record.PatientName; PatientID = $record.PatientID
                        Location = $record.Location; ErrorInfo = $record.ErrorInfo
                    })
                }
            }
        }
        return @{ Records = @($matching | Sort-Object ReceiveTime -Descending); InvalidDates = $invalid; UnreadableFiles = $unreadable }
    }

    function Invoke-QcWorkerRequest([string]$mode, $settings) {
        if ($mode -in @('Scan', 'Test')) { Add-Type -AssemblyName System.Data }
        switch ($mode) {
            'Baseline' { @{ Uids = @(Get-LoggedAlertUids $settings.LogFolder) } }
            'History' { Find-AlertHistory $settings }
            'Test' { Invoke-ScanWorker $settings $true }
            'Scan' { Invoke-ScanWorker $settings }
            default { throw 'Unknown QC02 worker mode.' }
        }
    }
}

# This bootstrap receives only worker functions, never the GUI script.
$script:qcWorkerBootstrap = {
    $ErrorActionPreference = 'Stop'
    try {
        $request = [Console]::ReadLine().TrimStart([char]0xFEFF)
        $payload = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($request)) | ConvertFrom-Json
        . ([scriptblock]::Create($payload.Functions))
        $result = Invoke-QcWorkerRequest $payload.Mode $payload.Settings
        $reply = @{ Ok = $true; Result = $result }
    } catch {
        $cause = $_.Exception.GetBaseException()
        $reply = @{ Ok = $false; ErrorType = $cause.GetType().FullName; ErrorCode = $cause.HResult }
    }
    $encoded = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $reply -Depth 8 -Compress)))
    [Console]::WriteLine($encoded)
}

. $script:qcWorkerFunctions

# Accept in-flight launches from the previous QC02 build during an update.
if ($QcWorker) {
    $ErrorActionPreference = 'Stop'
    try {
        $request = [Console]::ReadLine().TrimStart([char]0xFEFF)
        $settings = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($request)) | ConvertFrom-Json
        $result = Invoke-QcWorkerRequest $QcWorker $settings
        $reply = @{ Ok = $true; Result = $result }
    } catch {
        $cause = $_.Exception.GetBaseException()
        $reply = @{ Ok = $false; ErrorType = $cause.GetType().FullName; ErrorCode = $cause.HResult }
    }
    $encoded = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes((ConvertTo-Json -InputObject $reply -Depth 8 -Compress)))
    [Console]::WriteLine($encoded)
    return
}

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
$global:isBeeping      = $false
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
$script:jobs = @{}
$script:pendingErrors = New-Object 'System.Collections.Generic.Queue[object]'
$script:pendingErrorKeys = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
$script:nextCsvWrite = [datetime]::MinValue
$script:displayQueue = New-Object 'System.Collections.Generic.Queue[object]'
$script:failedCsvFolders = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
$script:blinkOn = $false
$script:historyRows = New-Object 'System.Collections.Generic.Queue[object]'
$script:generation = 0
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
Add-SettingRow "New Alerts Per Scan:" 383 $numScanLimit

# Tooltips
$toolTip = New-Object System.Windows.Forms.ToolTip
$toolTip.SetToolTip($numScanLimit, 'Maximum new alerts returned per scan. Unprocessed errors remain eligible for the next scan.')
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
$statusBar.ShowItemToolTips = $true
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

    try {
        $global:beepPowerShell = [PowerShell]::Create()
        $global:beepAsyncResult = $global:beepPowerShell.AddScript($script).AddArgument($beepSettings).BeginInvoke()
    } catch {
        [void](Write-OperationalEvent 'AlertFailed' @{ Stage = 'Start'; ErrorType = $_.Exception.GetType().Name })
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
                } catch {
                    [void](Write-OperationalEvent 'AlertFailed' @{ Stage = 'Complete'; ErrorType = $_.Exception.GetType().Name })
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



function Write-AppEventLog([string]$message) {
    $log_path = $txtAppLogPath.Text
    if ([string]::IsNullOrWhiteSpace($log_path)) { return }
    $monthStamp = (Get-Date).ToString("yyyy-MM")
    $log_file   = Join-Path $log_path "AppEvent_log_$monthStamp.csv"

    if (-not (Test-Path -LiteralPath $log_path)) {
        try {
            New-Item -ItemType Directory -Path $log_path -Force -ErrorAction Stop | Out-Null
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
            $entry | Export-Csv -LiteralPath $log_file -Append -NoTypeInformation -ErrorAction Stop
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

function Write-ErrorLogGui([PSCustomObject]$record, [string]$log_path) {
    if ($null -eq $record -or [string]::IsNullOrWhiteSpace($record.UID)) {
        throw "Cannot write error log: record UID is empty."
    }

    $monthStamp = (Get-Date).ToString("yyyy-MM")
    $log_file   = Join-Path $log_path "Error_log_$monthStamp.csv"

    if (-not (Test-Path -LiteralPath $log_path)) {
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

    $recordToWrite | Export-Csv -LiteralPath $log_file -Append -NoTypeInformation -ErrorAction Stop
}

function Write-OperationalEvent([string]$eventName, [hashtable]$details = @{}) {
    $fields = foreach ($key in ($details.Keys | Sort-Object)) {
        "$key=$($details[$key])"
    }
    $message = (@($eventName) + @($fields)) -join ' | '
    Write-AppEventLog $message
}

function Update-ErrorCountDisplay {
    $global:errorCount = $gridErrors.Rows.Count
    $lblErrorCount.Text = "Errors Found: $($global:errorCount)"
}

function Load-HistoryLogs([datetime]$selectedDate, [bool]$wholeMonth = $false) {
    $period = $selectedDate.ToString('yyyy-MM-dd')
    if ($wholeMonth) { $period = $selectedDate.ToString('yyyy-MM') }
    $script:historyPeriod = $period
    $gridHistory.Rows.Clear()
    $lblHistoryStatus.Text = 'Loading...'
    $btnHistorySearch.Enabled = $false
    $btnHistoryToday.Enabled = $false
    try {
        $script:jobs.History = Start-QcWorker 'History' @{
            LogFolder = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($txtLogPath.Text)
            Date = $selectedDate.ToString('yyyy-MM-dd')
            WholeMonth = $wholeMonth
        }
    } catch {
        Show-HistoryResult @{ Ok = $false; ErrorType = $_.Exception.GetType().Name }
    }
}

function Show-HistoryResult($reply) {
    if (-not $reply.Ok) {
        $lblHistoryStatus.Text = "History unavailable ($($reply.ErrorType))."
        [void](Write-OperationalEvent 'HistoryViewFailed' @{ Period = $script:historyPeriod; ErrorType = $reply.ErrorType })
        $btnHistorySearch.Enabled = $true
        $btnHistoryToday.Enabled = $true
        return
    }
    foreach ($record in $reply.Result.Records) { $script:historyRows.Enqueue($record) }
    $script:historySummary = $reply.Result
    Add-HistoryRows
}

function Add-HistoryRows {
    if (-not $script:historySummary) { return }
    for ($index = 0; $index -lt 100 -and $script:historyRows.Count -gt 0; $index++) {
        $record = $script:historyRows.Dequeue()
        $gridHistory.Rows.Add($record.ReceiveTime, $record.UID, $record.PatientName, $record.PatientID, $record.Location, $record.ErrorInfo) | Out-Null
    }
    if ($script:historyRows.Count -gt 0) { return }

    $summary = $script:historySummary
    $script:historySummary = $null
    $count = @($summary.Records).Count
    $lblHistoryStatus.Text = "Found: $count | Invalid dates: $($summary.InvalidDates) | Unreadable files: $($summary.UnreadableFiles)"
    [void](Write-OperationalEvent 'HistoryViewCompleted' @{ Period = $script:historyPeriod; Count = $count; InvalidDates = $summary.InvalidDates; UnreadableFiles = $summary.UnreadableFiles })
    $btnHistorySearch.Enabled = $true
    $btnHistoryToday.Enabled = $true
}

function Search-HistoryByInput {
    $inputText = $txtHistoryDate.Text.Trim()

    # [優化 1] 放寬正則表達式，容許 "dd/mm/yyyy" 或 "d/m/yyyy" (如 5/4/2026)
    if ($inputText -notmatch '^(\d{1,2})\/(\d{1,2})\/(\d{4})$') {
        Write-OperationalEvent 'HistoryViewRejected' @{ Reason = 'InvalidFormat' }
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
        Write-OperationalEvent 'HistoryViewRejected' @{ Reason = 'InvalidMonthOrYear' }
        [System.Windows.Forms.MessageBox]::Show("Use a month from 01 to 12 and a year from 0001 to 9999.", "Invalid Month", 0, 48)
        return
    }

    if ($dd -eq 0) {
        $selectedDate = [datetime]::new($yyyy, $mm, 1)
        Load-HistoryLogs -selectedDate $selectedDate -wholeMonth $true
        return
    }

    if ($dd -lt 1 -or $dd -gt 31) {
        Write-OperationalEvent 'HistoryViewRejected' @{ Reason = 'InvalidDay' }
        [System.Windows.Forms.MessageBox]::Show("Day must be between 01 and 31, or 00 for whole month.", "Invalid Day", 0, 48)
        return
    }

    # [優化 2] 避開 TryParseExact 與 [ref] 的崩潰陷阱，直接透過年月日建立 Date 物件
    try {
        $selectedDate = [datetime]::new($yyyy, $mm, $dd)
    } catch {
        # 捕捉像 "31/02/2026" 這種日曆上不存在的無效日期
        Write-OperationalEvent 'HistoryViewRejected' @{ Reason = 'InvalidCalendarDate' }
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

    $btnCloseAnyway.Add_Click({
        if ($txtClosePassword.Text -eq $global:appClosePassword) {
            $promptForm.DialogResult = [System.Windows.Forms.DialogResult]::OK
        } else {
            [void](Write-OperationalEvent 'CloseDenied')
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
    $promptForm.Dispose()

    return ($result -eq [System.Windows.Forms.DialogResult]::OK)
}

function Invoke-AppShutdownCleanup {
    if ($global:hasShutdownCleanup) { return }
    $global:hasShutdownCleanup = $true
    if ($global:isMonitoring) { Write-AppEventLog 'App closed while monitoring was active.' }
    Save-PendingErrorCsv
    if ($script:pendingErrors.Count -gt 0) {
        Write-OperationalEvent 'ErrorCsvRecordsNotWritten' @{ Count = $script:pendingErrors.Count }
    }
    $global:isMonitoring = $false
    $timer.Stop()
    $global:dbPollTimer.Stop()
    foreach ($mode in @($script:jobs.Keys)) {
        try { Stop-QcWorker $script:jobs[$mode] }
        catch { Write-OperationalEvent 'WorkerTerminationFailed' @{ Worker = $mode; ErrorType = $_.Exception.GetType().Name } }
        finally { $script:jobs[$mode].Process.Dispose() }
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
            Write-OperationalEvent 'AlertCleanupFailed' @{ ErrorType = $_.Exception.GetType().Name }
        }
    }
}

function Start-QcWorker([string]$mode, [hashtable]$settings = @{}) {
    $info = New-Object Diagnostics.ProcessStartInfo
    $info.FileName = Join-Path $PSHOME 'powershell.exe'
    if (-not [IO.File]::Exists($info.FileName)) { $info.FileName = Join-Path $PSHOME 'pwsh.exe' }
    $bootstrap = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($script:qcWorkerBootstrap.ToString()))
    $info.Arguments = '-NoProfile -NonInteractive -EncodedCommand ' + $bootstrap
    $info.UseShellExecute = $false
    $info.CreateNoWindow = $true
    $info.RedirectStandardInput = $true
    $info.RedirectStandardOutput = $true
    $info.RedirectStandardError = $true
    $process = [Diagnostics.Process]::Start($info)
    try {
        $reply = $process.StandardOutput.ReadToEndAsync()
        $diagnostics = $process.StandardError.ReadToEndAsync()
        $request = ConvertTo-Json -Depth 6 -Compress -InputObject @{
            Mode = $mode
            Settings = $settings
            Functions = $script:qcWorkerFunctions.ToString()
        }
        $line = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($request))
        $process.StandardInput.AutoFlush = $true
        $process.StandardInput.NewLine = [Environment]::NewLine
        $send = $process.StandardInput.WriteLineAsync($line)
        return @{
            Process = $process
            Reply = $reply
            Diagnostics = $diagnostics
            Send = $send
            Clock = [Diagnostics.Stopwatch]::StartNew()
            TimedOut = $false
            Cancelled = $false
        }
    } catch {
        try { if (-not $process.HasExited) { $process.Kill() } }
        finally { $process.Dispose() }
        throw
    }
}

function Stop-QcWorker($job) {
    if (-not $job) { return }
    $job.Cancelled = $true
    if (-not $job.Process.HasExited) { $job.Process.Kill() }
}

function Read-QcWorker([string]$mode, $job, [int]$timeout) {
    if (-not $job.Process.HasExited -and ($job.Cancelled -or $job.Clock.Elapsed.TotalSeconds -ge $timeout)) {
        if (-not $job.Cancelled) {
            $job.TimedOut = $true
        }
        try { Stop-QcWorker $job }
        catch {
            if (-not $job.KillFailureReported) {
                [void](Write-OperationalEvent 'WorkerTerminationFailed' @{ Worker = $mode; ErrorType = $_.Exception.GetType().Name })
                $job.KillFailureReported = $true
            }
        }
    }

    if (-not $job.Process.HasExited) { return $null }
    if (-not $job.Reply.IsCompleted -or -not $job.Diagnostics.IsCompleted) {
        if ($job.Clock.Elapsed.TotalSeconds -lt ($timeout + 5)) { return $null }
        $job.Process.Dispose()
        return @{ Ok = $false; ErrorType = 'WorkerPipeTimeout'; ErrorCode = 0 }
    }
    try {
        if ($job.TimedOut) { return @{ Ok = $false; ErrorType = 'WorkerTimeout'; ErrorCode = 0 } }
        if ($job.Cancelled) { return @{ Ok = $false; ErrorType = 'Cancelled'; ErrorCode = 0 } }
        if ($job.Process.ExitCode -ne 0 -or $job.Reply.IsFaulted -or $job.Send.IsFaulted) {
            return @{ Ok = $false; ErrorType = 'WorkerProcessFailed'; ErrorCode = $job.Process.ExitCode }
        }
        $line = $job.Reply.Result.Trim()
        return ([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($line)) | ConvertFrom-Json -ErrorAction Stop)
    } catch {
        return @{ Ok = $false; ErrorType = 'WorkerReplyInvalid'; ErrorCode = $_.Exception.HResult }
    } finally { $job.Process.Dispose() }
}

function Set-DatabaseRetry([string]$stage, [string]$errorType, [int]$errorCode) {
    $script:dbFailures++
    $exponent = [Math]::Min(4, $script:dbFailures - 1)
    $global:countdown = [int][Math]::Min(60, 5 * [Math]::Pow(2, $exponent))
    $script:dbState = 'Retrying after database error'
    $failureKey = "$stage/$errorType/$errorCode"
    $details = @{ Stage = $stage; ErrorType = $errorType; ErrorCode = $errorCode; RetrySeconds = $global:countdown }
    if ($script:dbFailureKey -ne $failureKey) {
        $script:dbFailureKey = $failureKey
        Write-OperationalEvent 'Database query failed. Retrying' $details
    }
}

function Start-DatabaseCheckAsync {
    $script:dbState = 'Querying database'
    try {
        $knownUids = @($global:processedUIDSet) + @(foreach ($pending in $script:pendingErrors) {
            if ($pending.Folder -eq $script:monitorErrorLog) { $pending.Record.UID }
        })
        $script:jobs.Scan = Start-QcWorker 'Scan' @{
            Database = $script:monitorDatabase
            Limit = [int]$numScanLimit.Value
            KnownUids = $knownUids
        }
        $script:jobs.Scan.Generation = $script:generation
    } catch {
        Set-DatabaseRetry 'Start' ($_.Exception.GetType().FullName) $_.Exception.HResult
    }
}

function Publish-DatabaseResults($records) {
    foreach ($record in $records) {
        if ($null -eq $record -or [string]::IsNullOrWhiteSpace($record.UID)) { continue }
        $key = "$($script:monitorErrorLog)|$($record.UID)"
        if ($global:processedUIDSet.Contains($record.UID) -or -not $script:pendingErrorKeys.Add($key)) { continue }
        $script:pendingErrors.Enqueue(@{ Record = $record; Folder = $script:monitorErrorLog; Key = $key })
        $script:displayQueue.Enqueue($record)
    }
}

function Show-QueuedAlerts {
    $displayed = 0
    while ($global:isMonitoring -and $script:displayQueue.Count -gt 0 -and $displayed -lt 100) {
        $record = $script:displayQueue.Peek()
        $gridErrors.Rows.Insert(0, $record.ReceiveTime, $record.UID, $record.PatientName, $record.PatientID, $record.Location, $record.ErrorInfo) | Out-Null
        [void]$script:displayQueue.Dequeue()
        $displayed++
    }
    if ($displayed -gt 0) {
        Update-ErrorCountDisplay
        Start-CustomBeepAsync
    }
}

function Save-PendingErrorCsv {
    if ($script:pendingErrors.Count -eq 0) { return }

    $failedThisPass = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    $recordsThisPass = [Math]::Min(20, $script:pendingErrors.Count)
    $written = 0
    for ($index = 0; $index -lt $recordsThisPass; $index++) {
        $pending = $script:pendingErrors.Dequeue()
        if ($failedThisPass.Contains($pending.Folder)) {
            $script:pendingErrors.Enqueue($pending)
            continue
        }
        try {
            Write-ErrorLogGui $pending.Record $pending.Folder
        } catch {
            $script:pendingErrors.Enqueue($pending)
            [void]$failedThisPass.Add($pending.Folder)
            if ($script:failedCsvFolders.Add($pending.Folder)) {
                Write-OperationalEvent 'ErrorCsvWriteFailed' @{ ErrorType = $_.Exception.GetType().Name }
            }
            continue
        }
        [void]$script:pendingErrorKeys.Remove($pending.Key)
        if ($pending.Folder -eq $script:monitorErrorLog) {
            [void]$global:processedUIDSet.Add($pending.Record.UID)
        }
        if ($script:failedCsvFolders.Remove($pending.Folder)) { Write-OperationalEvent 'ErrorCsvWriteRecovered' }
        $written++
    }
    if ($written -gt 0) { Write-AppEventLog "New errors written: $written." }
}

function Complete-QcWorker([string]$mode, $reply) {
    switch ($mode) {
        'Scan' {
            if (-not $reply.Ok) {
                if ($global:isMonitoring -and $reply.ErrorType -ne 'Cancelled') {
                    Set-DatabaseRetry 'Complete' $reply.ErrorType $reply.ErrorCode
                }
                return
            }
            $script:lastSuccess = Get-Date
            if ($script:dbFailures -gt 0) {
                Write-OperationalEvent 'DatabaseRecovered' @{ FailedAttempts = $script:dbFailures }
            }
            $script:dbFailures = 0
            $script:dbFailureKey = $null
            $script:dbState = 'Monitoring'
            if ($global:isMonitoring) { Publish-DatabaseResults $reply.Result.Records }
        }
        'Baseline' {
            if ($reply.Ok -and $global:isMonitoring) {
                foreach ($uid in $reply.Result.Uids) { [void]$global:processedUIDSet.Add([string]$uid) }
            } elseif ($reply.ErrorType -ne 'Cancelled') {
                [void](Write-OperationalEvent 'AlertHistoryIndexFailed' @{ ErrorType = $reply.ErrorType; ErrorCode = $reply.ErrorCode })
            }
        }
        'History' { Show-HistoryResult $reply }
        'Test' {
            $btnTestDb.Enabled = $true
            if ($reply.Ok) {
                [void](Write-OperationalEvent 'DatabaseTestCompleted')
                $statusLabel.Text = 'Database connection successful.'
                [System.Windows.Forms.MessageBox]::Show($form, 'Database connection successful.', 'Success', 0, 64) | Out-Null
            } else {
                [void](Write-OperationalEvent 'DatabaseTestFailed' @{ ErrorType = $reply.ErrorType; ErrorCode = $reply.ErrorCode })
                [System.Windows.Forms.MessageBox]::Show($form, "Database test failed: $($reply.ErrorType) ($($reply.ErrorCode)).", 'Connection Failed', 0, 16) | Out-Null
            }
        }
    }
}

function Invoke-QcWorkerTick {
    foreach ($mode in @('Baseline', 'Scan', 'History', 'Test')) {
        $job = $script:jobs[$mode]
        if (-not $job) { continue }
        $timeout = 30
        if ($mode -eq 'History') { $timeout = 60 }
        $reply = Read-QcWorker $mode $job $timeout
        if ($null -eq $reply) { continue }
        $script:jobs.Remove($mode)
        if ($mode -in @('Scan', 'Baseline') -and $job.Generation -ne $script:generation) { continue }
        Complete-QcWorker $mode $reply
    }
    Show-QueuedAlerts
    Add-HistoryRows
    if ($script:pendingErrors.Count -gt 0 -and [datetime]::UtcNow -ge $script:nextCsvWrite) {
        Save-PendingErrorCsv
        $script:nextCsvWrite = [datetime]::UtcNow.AddSeconds(2)
    }
}

function Invoke-MonitorTick {
    if (-not $global:isMonitoring) { return }

    $global:countdown--
    if ($script:baselineNeeded -and -not $script:jobs.Baseline) {
        $script:baselineNeeded = $false
        try {
            $script:jobs.Baseline = Start-QcWorker 'Baseline' @{ LogFolder = $script:monitorErrorLog }
            $script:jobs.Baseline.Generation = $script:generation
        } catch {
            Write-OperationalEvent 'AlertHistoryIndexFailed' @{ ErrorType = $_.Exception.GetType().Name }
        }
    }
    if ($script:jobs.Baseline) {
        $script:dbState = 'Indexing existing alerts'
    } elseif ($global:countdown -le 0 -and -not $script:jobs.Scan) {
        $global:loopCount++
        $global:countdown = $global:pollSeconds
        Start-DatabaseCheckAsync
    }

    $script:blinkOn = -not $script:blinkOn
    $mark = if ($script:blinkOn) { '[*]' } else { '[ ]' }
    $lastChecked = 'Never'
    if ($script:lastSuccess) { $lastChecked = $script:lastSuccess.ToString('HH:mm:ss') }
    $nextCheck = [Math]::Max(0, $global:countdown)
    $state = $script:dbState
    if ($script:jobs.Scan -and $script:jobs.Scan.TimedOut) { $state = 'Database query timed out; waiting for worker to exit' }
    $statusLabel.Text = "$mark - $mark  Last checked: $lastChecked  |  Next check in ${nextCheck}s  |  Loop: $($global:loopCount)  |  $state"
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
    [void](Write-OperationalEvent 'SettingsSaved')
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
        [void](Write-OperationalEvent 'SettingsLoaded')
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
        [void](Write-OperationalEvent 'MonitorTickFailed' @{ ErrorType = $_.Exception.GetType().Name })
        $global:countdown = 5
        $statusLabel.Text = 'Monitor error; retrying. See the App Event Log CSV.'
    }
})

$global:dbPollTimer = New-Object System.Windows.Forms.Timer
$global:dbPollTimer.Interval = 200
$global:dbPollTimer.Add_Tick({
    try {
        Invoke-QcWorkerTick
    } catch {
        [void](Write-OperationalEvent 'DatabaseResultHandlingFailed' @{ ErrorType = $_.Exception.GetType().Name })
    }
})

# [新增] 點擊 DataGrid 內的 "Checked" 按鈕時的觸發事件
$gridErrors.Name = 'MonitorGrid'
$gridHistory.Name = 'HistoryGrid'
$gridErrors.Add_CellContentClick({
    param($sender, $e)
    
    if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0) {
        return
    }

    if ($gridErrors.Columns[$e.ColumnIndex].Name -eq "Action") {
        # 移除該列資料
        $gridErrors.Rows.RemoveAt($e.RowIndex)
        [void](Write-OperationalEvent 'MonitorRowAcknowledged' @{ Row = $e.RowIndex })
        Update-ErrorCountDisplay
    }
})

$btnStart.Add_Click({
    try {
        $script:monitorDatabase = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($txtDbPath.Text)
        $script:monitorErrorLog = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($txtLogPath.Text)
    } catch {
        $statusLabel.Text = 'Check the database and error log paths in Settings.'
        Write-OperationalEvent 'MonitoringStartRejected' @{ ErrorType = $_.Exception.GetType().Name }
        return
    }
    $script:generation++
    $global:processedUIDSet.Clear()
    $script:displayQueue.Clear()
    $script:baselineNeeded = $true

    $global:isMonitoring     = $true
    $global:pollSeconds      = $numPollInterval.Value
    $global:countdown        = 0
    $global:loopCount        = 0
    $script:lastSuccess = $null
    $script:dbFailures = 0
    $script:dbFailureKey = $null
    $script:dbState = 'Starting'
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

    Write-AppEventLog 'Monitoring started.'
    $timer.Start()
})

$btnStop.Add_Click({
    $global:isMonitoring     = $false
    $timer.Stop()
    $script:generation++
    foreach ($mode in @('Scan', 'Baseline')) {
        try { Stop-QcWorker $script:jobs[$mode] }
        catch { Write-OperationalEvent 'WorkerTerminationFailed' @{ Worker = $mode; ErrorType = $_.Exception.GetType().Name } }
    }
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
        [void](Write-OperationalEvent 'MonitorCleared' @{ Count = $cleared })
        Update-ErrorCountDisplay
    }
    # 如果使用者點擊 "Back" 或關閉視窗，什麼事都不會發生
})

$btnMute.Add_Click({
    $global:isMuted = -not $global:isMuted
    [void](Write-OperationalEvent 'MuteChanged' @{ Muted = $global:isMuted })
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
            [void](Write-OperationalEvent 'RowCopied' @{ Grid = $row.DataGridView.Name; Row = $row.Index })
        } catch {
            [void](Write-OperationalEvent 'RowCopyFailed' @{ ErrorType = $_.Exception.GetType().Name })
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
    if ($script:jobs.Test) { return }
    $btnTestDb.Enabled = $false
    try {
        $database = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($txtDbPath.Text)
        $script:jobs.Test = Start-QcWorker 'Test' @{ Database = $database }
    } catch {
        $btnTestDb.Enabled = $true
        Write-OperationalEvent 'DatabaseTestFailed' @{ ErrorType = $_.Exception.GetType().Name }
        $statusLabel.Text = 'Could not start the database test.'
    }
})

$menuItemCopy.Add_Click({
    if ($gridErrors.SelectedRows.Count -gt 0) {
        $row     = $gridErrors.SelectedRows[0]
        $rowText = ($row.Cells | ForEach-Object { $_.Value }) -join "`t"
        try {
            [System.Windows.Forms.Clipboard]::SetText($rowText)
            [void](Write-OperationalEvent 'RowCopied' @{ Grid = $row.DataGridView.Name; Row = $row.Index })
        } catch {
            [void](Write-OperationalEvent 'RowCopyFailed' @{ ErrorType = $_.Exception.GetType().Name })
            $statusLabel.Text = 'Could not copy the selected row.'
        }
    }
})

$btnSaveSettings.Add_Click({
    try { Save-Settings } catch {
        [void](Write-OperationalEvent 'SettingsSaveFailed' @{ ErrorType = $_.Exception.GetType().Name })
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
        $form.Close()
    } else {
        # 密碼錯誤或按了 X，重置狀態，主程式維持開啟
        $global:isClosePromptOpen = $false
    }
})

$form.Add_FormClosing({
    param($sender, $e)

    if ($e.CloseReason -eq [System.Windows.Forms.CloseReason]::WindowsShutDown) {
        Write-OperationalEvent 'CloseRequested' @{ Reason = $e.CloseReason.ToString() }
        return
    }
    if ($global:isCloseApproved) { return }

    # 2. 任何情況下，第一時間無條件「攔截」關閉動作，把控制權還給主視窗
    $e.Cancel = $true

    # 3. 防止狂點叉叉導致重複觸發
    if ($global:isClosePromptOpen) { return }
    Write-OperationalEvent 'CloseRequested' @{ Reason = $e.CloseReason.ToString() }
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

$form.Add_Shown({ $btnStart.PerformClick() })

$instance = [System.Threading.Mutex]::new($false, 'Local\QC02.DicomWatchdog.Main')
$ownsInstance = $false
try {
    try {
        $ownsInstance = $instance.WaitOne(0)
    } catch [System.Threading.AbandonedMutexException] {
        $ownsInstance = $true
    }
    if (-not $ownsInstance) { return }

    try {
        $global:dbPollTimer.Start()
        $form.ShowDialog() | Out-Null
    } catch {
        Write-OperationalEvent 'UnhandledError' @{ ErrorType = $_.Exception.GetType().FullName; ErrorCode = $_.Exception.HResult }
        throw
    } finally {
        Invoke-AppShutdownCleanup
    }
} finally {
    try {
        if ($ownsInstance) { $instance.ReleaseMutex() }
    } finally {
        $instance.Dispose()
        $form.Dispose()
    }
}

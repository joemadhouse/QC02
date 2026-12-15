param([ValidateSet('Dashboard','Engine','Config')]$Role,[string]$Channel)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Windows.Forms,System.Drawing,System.Data
$map=[IO.MemoryMappedFiles.MemoryMappedFile]::OpenExisting($Channel)
$ipc=$map.CreateViewAccessor()
$body=$map.CreateViewStream(64,0)
$watch=[Diagnostics.Stopwatch]::StartNew()
$script:peerTime=0
$script:hostTime=0
$script:nextBeat=0
$script:peerValue=0
$script:hostValue=0
# Shared header: stop/ack, UI heartbeat, engine heartbeat, recovery request,
# pause latch, recovery count, ready, restore, mailbox, length, reserved, host tick.
function Pulse([int]$mine,[int]$peer) {
    $now=$watch.ElapsedMilliseconds
    if($now -ge $script:nextBeat){
        $ipc.Write($mine,[int]($ipc.ReadInt32($mine)+1))
        $script:nextBeat=$now+5000
    }
    $v=$ipc.ReadInt32($peer)
    if($v -ne $script:peerValue){$script:peerTime=$now; $script:peerValue=$v}
    $h=$ipc.ReadInt32(44)
    if($h -ne $script:hostValue){$script:hostTime=$now; $script:hostValue=$h}
    if(($now-$script:hostTime) -gt 30000){throw 'Supervisor disconnected'}
    if(($now-$script:peerTime) -gt 30000){$ipc.Write(12,[int]1)}
}
# One writer per phase. 0 idle -> 1 request -> 2 success / 3 failure -> 0.
function Send-Frame($value,[int]$phase){
    $bytes=[Text.Encoding]::UTF8.GetBytes([Management.Automation.PSSerializer]::Serialize($value,6))
    if($bytes.Length -gt $body.Length){throw 'IPC payload too large'}
    $body.Position=0
    $body.Write($bytes,0,$bytes.Length)
    $ipc.Write(36,[int]$bytes.Length)
    [Threading.Thread]::MemoryBarrier()
    $ipc.Write(32,$phase)
}
function Read-Frame {
    [Threading.Thread]::MemoryBarrier()
    $n=$ipc.ReadInt32(36)
    if($n -lt 1 -or $n -gt $body.Length){throw 'Invalid IPC size'}
    $bytes=New-Object byte[] $n
    $body.Position=0
    if($body.Read($bytes,0,$n) -ne $n){throw 'Incomplete IPC frame'}
    [Management.Automation.PSSerializer]::Deserialize([Text.Encoding]::UTF8.GetString($bytes))
}
$scan={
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
            $builder=New-Object System.Data.OleDb.OleDbConnectionStringBuilder
            $builder.Provider='Microsoft.ACE.OLEDB.12.0'
            $builder['Data Source']=$settings.MdbPath
            $builder['Mode']='Read'
            $builder['OLE DB Services']=-2
            $connString=$builder.ConnectionString
            $query      = "SELECT TOP $($settings.Limit) UID, Status, ErrorInformation, ReceiveTime, PatientName, PatientID, Name FROM Receive ORDER BY ReceiveTime DESC"
            $adapter    = New-Object System.Data.OleDb.OleDbDataAdapter($query, $connString)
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
function Run-Engine {
    $job=$null
    try {
        while($ipc.ReadInt32(0) -eq 0){
            Pulse 8 4
            if($null -eq $job -and $ipc.ReadInt32(32) -eq 1){
                try {
                    $request=Read-Frame
                    $job=[PowerShell]::Create()
                    $pending=$job.AddScript($scan).AddArgument($request).BeginInvoke()
                    $started=$watch.ElapsedMilliseconds
                } catch {
                    if($job){$job.Dispose();$job=$null}
                    $ipc.Write(32,[int]3)
                }
            }
            if($job){
                if($pending.IsCompleted){
                    try {
                        $rows=@($job.EndInvoke($pending))
                        if($job.HadErrors){throw 'Query failed'}
                        Send-Frame @{Rows=$rows} 2
                    } catch {$ipc.Write(32,[int]3)}
                    finally {$job.Dispose();$job=$null}
                } elseif(($watch.ElapsedMilliseconds-$started) -gt 90000){
                    # A blocked ACE provider must not count as a successful heartbeat.
                    $ipc.Write(12,[int]2)
                }
            }
            Start-Sleep -Milliseconds 150
        }
    } finally {
        if($job){$job.Stop();$job.Dispose()}
        if($ipc.ReadInt32(0) -eq 1){$ipc.Write(0,[int]2)}
    }
}
if($Role -eq 'Engine'){Run-Engine;exit 0}
$admin=([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
$configOnly=$Role -eq 'Config'
$machine=[Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine','Registry64')
$keyPath='SOFTWARE\QC02'
$runPath='SOFTWARE\Microsoft\Windows\CurrentVersion\Run'
function Read-Key([string]$name){
    $key=$machine.OpenSubKey($keyPath)
    if($key){try{return $key.GetValue($name)} finally{$key.Dispose()}}
}
function Save-Key([string]$name,[string]$value){
    if(!$admin){throw 'Administrator required'}
    $key=$machine.CreateSubKey($keyPath)
    try{$key.SetValue($name,$value)}finally{$key.Dispose()}
}
function Write-Audit([string]$action){
    $who=[Security.Principal.WindowsIdentity]::GetCurrent().Name
    $lines=@((Read-Key 'Audit') -split "\r?\n" | Where-Object {$_} | Select-Object -Last 499)
    Save-Key 'Audit' (($lines+@("$(Get-Date -Format o) $who $action")) -join "`r`n")
}
function Make-Hash([string]$password,[byte[]]$salt){
    $k=[Security.Cryptography.Rfc2898DeriveBytes]::new($password,$salt,210000)
    try{[Convert]::ToBase64String($k.GetBytes(32))}finally{$k.Dispose()}
}
function Set-Secret([string]$password){
    $salt=New-Object byte[] 16
    $rng=[Security.Cryptography.RandomNumberGenerator]::Create()
    try{$rng.GetBytes($salt)}finally{$rng.Dispose()}
    Save-Key 'Verifier' ([Convert]::ToBase64String($salt)+'.'+(Make-Hash $password $salt))
}
function Test-Secret([string]$password){
    try{
        $parts=(Read-Key 'Verifier').Split('.')
        return (Make-Hash $password ([Convert]::FromBase64String($parts[0]))) -ceq $parts[1]
    }catch{return $false}
}
function Open-Admin {
    try {Start-Process -FilePath $env:QC02_EXE -ArgumentList '/config' -Verb RunAs}
    catch {[void][Windows.Forms.MessageBox]::Show('Administrator settings were not opened.')}
}
function Read-Config {
    foreach($name in 'Settings','Backup'){
        try{
            $raw=Read-Key $name
            if(!$raw){continue}
            $data=$raw | ConvertFrom-Json
            if($data.DbPath -and $data.LogPath -and $data.AppLogPath -and $data.ScanLimit -and $data.PollInterval){
                $script:usingBackup=$name -eq 'Backup'
                return $data
            }
        }catch{continue}
    }
}
if($configOnly -and !$admin){$ipc.Write(0,[int]1);exit 1}
if($admin -and $null -eq $machine.OpenSubKey($keyPath)){
    Save-Key 'Verifier' 'UUMwMi12Mi1maXJzdHVzZQ==.AoN6Bd0+9QQqwfBlBAB2LOGiXDuUj62o5bYm0ySchPg='
    Write-Audit 'Initial setup'
}

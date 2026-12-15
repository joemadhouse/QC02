# Windows PowerShell 5.1, STA. Synthetic data only, isolated HKCU and temp paths.
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$r=[IO.File]::ReadAllText("$root\src\runtime.ps1")
$d=[IO.File]::ReadAllText("$root\src\dashboard.ps1").Replace("`r","")
[void][scriptblock]::Create($r+"`n"+$d)
$testId='QC02-Test-'+[guid]::NewGuid().ToString()
$tmp=Join-Path ([IO.Path]::GetTempPath()) $testId
[void][IO.Directory]::CreateDirectory($tmp)
$owner=[IO.MemoryMappedFiles.MemoryMappedFile]::CreateNew($testId,33554432)
try {
    $r=$r.Replace("'LocalMachine','Registry64'","'CurrentUser','Registry64'").Replace('SOFTWARE\QC02',"SOFTWARE\$testId")
    $r=$r.Replace('SOFTWARE\Microsoft\Windows\CurrentVersion\Run',"SOFTWARE\$testId\Run")
    if($r.Contains("'LocalMachine'") -or $r.Contains('CurrentVersion\Run')){throw 'Unsafe test fixture'}
    $r=$r.Replace('if($admin -and $null -eq',"`$admin=`$true`nif(`$admin -and `$null -eq")
    $d=$d.Substring(0,$d.IndexOf('if($configOnly){'+[char]10+'    $saved=Read-Config'))
    $checks=@'
if(!(Test-Secret '0094') -or (Test-Secret '9999')){throw 'Default password'}
Set-Secret 'Test-a'
if(!(Test-Secret 'Test-a') -or (Test-Secret 'test-a') -or (Test-Secret '0094')){throw 'Password change'}
Write-Audit 'test'
if((Read-Key 'Audit') -notmatch 'test'){throw 'Audit'}
Send-Frame @{Rows=@([pscustomobject]@{UID='1.2.3';PatientName='Synthetic'})} 2
if((Read-Frame).Rows[0].UID -ne '1.2.3'){throw 'Mailbox'}
$ipc.Write(32,[int]0)
Pulse 4 8
if($ipc.ReadInt32(4) -ne 1){throw 'UI pulse'}
$script:peerTime=-31000
Pulse 4 8
if($ipc.ReadInt32(12) -ne 1){throw 'Stale peer'}
$txtAppLogPath.Text=$tmp
$txtLogPath.Text=$tmp
$txtDbPath.Text=Join-Path $tmp 'missing.mdb'
foreach($wait in 5,5,30,30){
    Report-DbFailure
    if($global:countdown -ne $wait){throw 'Retry schedule'}
}
Set-Mute 5
if(!$global:isMuted){throw 'Mute'}
Set-Mute 0
if($global:isMuted){throw 'Unmute'}
if($panelTop.Controls.Count -ne 4 -or $lblErrorCount.Left -ne ($btnClear.Right+15)){throw 'Monitor toolbar layout'}
if($btnTestDb.Right+12 -gt $minutes.Left){throw 'Database test button overlaps settings column'}
if(!$tabSettings.AutoScroll){throw 'Settings must remain accessible on smaller screens'}
if($form.Text -ne 'DICOM Watchdog' -or !$form.ShowInTaskbar){throw 'Form'}
$global:isMonitoring=$true
$ipc.Write(32,[int]0)
Check-Database
if((Read-Frame).MdbPath -ne $txtDbPath.Text){throw 'Scan request'}
$ipc.Write(32,[int]3)
Complete-Query
if($global:isCheckingDb -or $ipc.ReadInt32(32)){throw 'Scan completion'}
$global:isMuted=$true
$breakMute.Checked=$false
$fake=[pscustomobject]@{UID='1.2.3';PatientID='Test';PatientName='Synthetic';Location='Other';ReceiveTime=[datetime]::Now;ErrorInfo='Test'}
1..2 | ForEach-Object {Send-Frame @{Rows=@($fake)} 2;Complete-Query}
if($gridErrors.Rows.Count -ne 1 -or $script:failures){throw 'Dedup/reconnect'}
$form.Dispose()
$body.Dispose()
$ipc.Dispose()
$map.Dispose()
'@
    & ([scriptblock]::Create($r+"`n"+$d+"`n"+$checks)) Dashboard $testId
    'QC02 smoke checks passed'
} finally {
    $owner.Dispose()
    [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree("SOFTWARE\$testId",$false)
    Remove-Item -LiteralPath $tmp -Recurse -Force
}

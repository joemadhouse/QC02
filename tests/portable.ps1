# Run only on a disposable GitHub-hosted Windows runner, never on a workstation.
$ErrorActionPreference='Stop'
if($env:GITHUB_ACTIONS -ne 'true' -or $env:RUNNER_ENVIRONMENT -ne 'github-hosted' -or ![Environment]::Is64BitProcess){throw 'Requires disposable x64 hosted runner'}
if(Test-Path 'HKLM:\SOFTWARE\QC02'){throw 'QC02 already provisioned'}
$exe=(Resolve-Path "$PSScriptRoot\..\dist\QC02.exe").Path
$want=(Get-Content "$PSScriptRoot\..\dist\SHA256SUMS").Split(' ')[0]
if((Get-FileHash $exe).Hash -ne $want){throw 'Binary hash mismatch'}
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
function Wait-Until($label,$probe){
    for($i=0;$i -lt 60;$i++){
        $answer=& $probe
        if($answer){return $answer}
        Start-Sleep -Milliseconds 400
    }
    throw "Timed out: $label"
}
function Find-Ui($node,$property,$expected){
    $c=[System.Windows.Automation.PropertyCondition]::new($property,$expected)
    $node.FindFirst([System.Windows.Automation.TreeScope]::Descendants,$c)
}
function By-Name($node,$name){
    Find-Ui $node ([System.Windows.Automation.AutomationElement]::NameProperty) $name
}
function Invoke-Button($button){
    $button.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
}
function Enter-Password($dialog,$value){
    Start-Sleep -Milliseconds 700
    $box=Wait-Until 'password field' {
        $dialog.FindAll([System.Windows.Automation.TreeScope]::Descendants,[System.Windows.Automation.Condition]::TrueCondition) |
            Where-Object {$_.Current.IsPassword -or $_.Current.ClassName -match 'EDIT' -or $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Edit'} |
            Select-Object -First 1
    }
    try{
        $box.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).SetValue($value)
    }catch{
        Add-Type -AssemblyName System.Windows.Forms
        $box.SetFocus()
        [Windows.Forms.SendKeys]::SendWait('^a'+$value)
    }
    Invoke-Button (By-Name $dialog 'Exit')
}
$desktop=[System.Windows.Automation.AutomationElement]::RootElement
$tmp=Join-Path $env:RUNNER_TEMP ([guid]::NewGuid().ToString())
[void](New-Item -ItemType Directory $tmp)
$hostApp=$null
try{
    # The clean first launch provisions the stock verifier. Publish synthetic paths
    # only after the supervisor and both PowerShell roles have started.
    $hostApp=Start-Process $exe -PassThru
    $children=Wait-Until 'two children' {
        if($hostApp.HasExited){throw "Launcher exited $($hostApp.ExitCode)"}
        $p=@(Get-CimInstance Win32_Process -Filter "ParentProcessId=$($hostApp.Id) AND Name='powershell.exe'")
        if($p.Count -eq 2){$p}
    }
    if(!($children.CommandLine -match ' Dashboard ') -or !($children.CommandLine -match ' Engine ')){throw 'Missing role'}
    'Both roles launched'
    $cfg=@{DbPath="$tmp\missing.mdb";LogPath=$tmp;AppLogPath=$tmp;ScanLimit=10;PollInterval=1;MuteMinutes=5;BreakMute=$true;Revision='synthetic'}
    Set-ItemProperty -Path 'HKLM:\SOFTWARE\QC02' -Name Settings -Value ($cfg|ConvertTo-Json -Compress)
    $null=Wait-Until 'MDB failure logged' {
        Get-ChildItem $tmp -Filter 'AppEvent_log_*.csv' | Select-String 'Database unavailable'
    }
    'UI to Engine read and quiet reconnect passed'
    $duplicate=Start-Process $exe -PassThru
    if(!$duplicate.WaitForExit(5000) -or $hostApp.HasExited){throw 'Single instance'}
    $window=Wait-Until 'Dashboard' {By-Name $desktop 'DICOM Watchdog'}
    $window.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern).Close()
    $dialog=Wait-Until 'password dialog' {By-Name $desktop 'QC02 - Exit'}
    Enter-Password $dialog 'wrong'
    $denied=Wait-Until 'rejection' {By-Name $desktop 'Access Denied'}
    Start-Sleep -Milliseconds 500
    Invoke-Button (By-Name $denied 'OK')
    Start-Sleep -Milliseconds 500
    if($hostApp.HasExited){throw 'Wrong password closed dashboard'}
    Enter-Password $dialog '0094'
    if(!$hostApp.WaitForExit(15000) -or $hostApp.ExitCode -ne 0){throw 'Authorized shutdown'}
    'Duplicate activation, denied exit and authorized shutdown passed'
} finally {
    if($hostApp -and !$hostApp.HasExited){
        Get-CimInstance Win32_Process -Filter "ParentProcessId=$($hostApp.Id)" | ForEach-Object {Write-Host $_.Name $_.CommandLine}
        Get-Process | Where-Object MainWindowTitle | Select-Object ProcessName,MainWindowTitle | Out-Host
        taskkill.exe /PID $hostApp.Id /T /F | Out-Null
    }
    Remove-Item -LiteralPath $tmp -Recurse -Force
    if(Test-Path 'HKLM:\SOFTWARE\QC02'){Remove-Item -LiteralPath 'HKLM:\SOFTWARE\QC02' -Recurse -Force}
}

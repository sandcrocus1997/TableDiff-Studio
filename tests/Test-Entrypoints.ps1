#requires -Version 5.1
$ErrorActionPreference='Stop'
if($PSVersionTable.PSVersion.Major -ne 5){throw 'Requires Windows PowerShell 5.1'}
$root=Split-Path -Parent $PSScriptRoot
$entry=Join-Path $root 'Launch-TableDiff.ps1'
$cmd=Join-Path $root 'Launch-TableDiff.cmd'
$ps=Join-Path $PSHOME 'powershell.exe'
$dry = & $ps -NoProfile -ExecutionPolicy Bypass -File $entry -DryCheck
if($LASTEXITCODE -ne 0 -or !(($dry | ConvertFrom-Json).csv)){throw 'PowerShell dry check failed'}
$dry = & $cmd -DryCheck
if($LASTEXITCODE -ne 0 -or ($dry | ConvertFrom-Json).host -ne '127.0.0.1'){throw 'CMD dry check failed'}
$info=New-Object System.Diagnostics.ProcessStartInfo
$info.FileName=$ps
$info.Arguments='-NoProfile -ExecutionPolicy Bypass -File "'+$entry+'" -NoBrowser -Port 0'
$info.UseShellExecute=$false
$info.CreateNoWindow=$true
$info.RedirectStandardOutput=$true
$proc=[Diagnostics.Process]::Start($info)
try{
    $line=$proc.StandardOutput.ReadLineAsync()
    if(!$line.Wait(20000)){throw 'Startup timeout'}
    $url=$line.Result
    if($url -notmatch '^http://127\.0\.0\.1:\d+/$'){throw 'Expected an ephemeral loopback listener'}
    $session=Invoke-RestMethod -Uri ($url+'api/session') -TimeoutSec 8
    if(!$session.key){throw 'Session key missing'}
    Write-Output "PASS PowerShell $($PSVersionTable.PSVersion): PS1 and CMD dry checks, NoBrowser launch and loopback session."
}finally{
    if(!$proc.HasExited){ & taskkill.exe /PID $proc.Id /T /F | Out-Null }
    $proc.WaitForExit(5000) | Out-Null
    $proc.Dispose()
}

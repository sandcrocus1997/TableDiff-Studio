#requires -Version 5.1
param([ValidateRange(0,65535)][int]$Port = 8765, [switch]$NoBrowser, [switch]$DryCheck)
$ErrorActionPreference = 'Stop'
Push-Location -LiteralPath $PSScriptRoot
try {
    $localPython = Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
    $prefix = @()
    if (Test-Path -LiteralPath $localPython -PathType Leaf) { $exe = $localPython }
    elseif (Get-Command python.exe -ErrorAction SilentlyContinue) { $exe = 'python.exe' }
    elseif (Get-Command py.exe -ErrorAction SilentlyContinue) { $exe = 'py.exe'; $prefix = @('-3') }
    else { throw 'Install Python 3.10 or later, then launch again.' }
    $arguments = @('-B','-X','utf8','-m','tablediff_studio','--port',"$Port")
    if ($NoBrowser) { $arguments += '--no-browser' }
    if ($DryCheck) { $arguments += '--dry-check' }
    & $exe @prefix @arguments
    $code = $LASTEXITCODE
} finally { Pop-Location }
exit $code

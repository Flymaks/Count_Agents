$ErrorActionPreference = 'Stop'
$pythonExe = Get-Command python -ErrorAction SilentlyContinue
$pythonArgs = @()
if (-not $pythonExe) {
    $pythonExe = Get-Command py -ErrorAction SilentlyContinue
    $pythonArgs = @('-3')
}
if (-not $pythonExe) { throw 'Install Python 3.10+ and run setup.ps1 again.' }
& $pythonExe.Source @pythonArgs (Join-Path $PSScriptRoot 'tools/doctor.py')
if ($LASTEXITCODE -ne 0) { throw 'Python runtime check failed.' }
& $pythonExe.Source @pythonArgs (Join-Path $PSScriptRoot 'tools/check_package.py')
if ($LASTEXITCODE -ne 0) { throw 'Package verification failed.' }
Write-Output 'Package verified. Open START.md in Codex.'

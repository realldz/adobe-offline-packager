<#
.SYNOPSIS
    Launcher for Universal Adobe Offline Packager (supports interactive wizard or CLI arguments).
.EXAMPLE
    .\Run-Packager.ps1
    .\Run-Packager.ps1 list
    .\Run-Packager.ps1 list -s PHSP,ILST,PPRO,AEFT,AME
    .\Run-Packager.ps1 build -s PHSP -l en_US
    .\Run-Packager.ps1 build -s "AEFT=26.5.3.9,AME=26.5.3.4" -m both
#>
$ErrorActionPreference = 'Stop'
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$pyScript = Join-Path $scriptDir 'adobe_packager.py'

$pythonCmd = Get-Command python -ErrorAction SilentlyContinue
if (-not $pythonCmd) {
    $pythonCmd = Get-Command py -ErrorAction SilentlyContinue
}
if (-not $pythonCmd) {
    throw "Python 3.10+ is required. Install from https://www.python.org/downloads/"
}

[string[]]$normalizedArgs = @(
    foreach ($arg in $args) {
        if ($arg -is [System.Array]) {
            $arg -join ','
        } else {
            [string]$arg
        }
    }
)

& $pythonCmd.Source $pyScript @normalizedArgs
exit $LASTEXITCODE

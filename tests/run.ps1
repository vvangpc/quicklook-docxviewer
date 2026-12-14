# Keep each suite in its own process so loaded plugin assemblies never pin the next build.
param([switch]$Office)
$ErrorActionPreference = 'Stop'
$suites = @('core', 'routing', 'conversion', 'host', 'review-ui')
if ($Office) { $suites += 'office' }

foreach ($suite in $suites) {
    Write-Output "=== $suite ==="
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot "$suite.ps1")
    if ($LASTEXITCODE) { throw "Failed suite $suite" }
}

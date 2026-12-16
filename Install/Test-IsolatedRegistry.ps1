#Requires -Version 5.1
[CmdletBinding()]
param([Parameter(Mandatory)] [switch]$IsolatedTestMachine)
$ErrorActionPreference = 'Stop'
if (!$IsolatedTestMachine) { throw 'This opt-in test must run on an isolated Windows test machine.' }
$workspace = Split-Path $PSScriptRoot -Parent
$previous = $env:O365COMWRAPPER_ISOLATED_TEST
$previousWorkloadResolver = $env:MSBuildEnableWorkloadResolver
Push-Location $workspace
try {
    $env:MSBuildEnableWorkloadResolver = 'false'
    $env:O365COMWRAPPER_ISOLATED_TEST = '1'
    dotnet restore tests/o365ComWrapper.Tests --configfile Install/NuGet.Config --disable-parallel -m:1
    if ($LASTEXITCODE -ne 0) { throw 'Isolated test restore failed' }
    dotnet run --project tests/o365ComWrapper.Tests --no-restore -- --registry-integration
    if ($LASTEXITCODE -ne 0) { throw 'Isolated native registry test failed; inspect the reported private test GUID.' }
}
finally { $env:O365COMWRAPPER_ISOLATED_TEST = $previous; $env:MSBuildEnableWorkloadResolver = $previousWorkloadResolver; Pop-Location }

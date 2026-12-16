param([switch]$FrameworkDependent)
$ErrorActionPreference = 'Stop'
$previousWorkloadResolver = $env:MSBuildEnableWorkloadResolver
$env:MSBuildEnableWorkloadResolver = 'false'
Push-Location (Split-Path $PSScriptRoot -Parent)
try {
    dotnet build o365ComWrapper.slnx -m:1
    if ($LASTEXITCODE -ne 0) { throw 'Build failed' }
    dotnet run --project tests/o365ComWrapper.Tests --no-build
    if ($LASTEXITCODE -ne 0) { throw 'Tests failed' }
    $output = if ($FrameworkDependent) { 'artifacts/publish/win-x86-framework-dependent' } else { 'artifacts/publish/win-x86' }
    $contained = if ($FrameworkDependent) { 'false' } else { 'true' }
    dotnet publish o365ComWrapper/o365ComWrapper.csproj -c Release -r win-x86 --self-contained $contained -o $output
    if ($LASTEXITCODE -ne 0) { throw 'Publish failed; runtime packages may need an accessible NuGet feed' }
}
finally { $env:MSBuildEnableWorkloadResolver = $previousWorkloadResolver; Pop-Location }

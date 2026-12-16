#Requires -Version 5.1
[CmdletBinding()]
param(
    [ValidatePattern('^[0-9a-fA-F]{40}$')]
    [string]$Thumbprint = '880D15EC20A7084AEA80EF86ED47DEEEDC6B3F70',
    [ValidateSet('CurrentUser', 'LocalMachine')]
    [string]$CertificateStore = 'CurrentUser',
    [uri]$TimestampUrl = 'http://timestamp.digicert.com',
    [string]$SignToolPath,
    [ValidateRange(10, 600)] [int]$SigningTimeoutSeconds = 120,
    [ValidatePattern('^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?$')]
    [string]$Version,
    [switch]$FrameworkDependent,
    [switch]$SkipTests,
    [switch]$CheckPrerequisites
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$workspace = Split-Path $PSScriptRoot -Parent
$project = Join-Path $workspace 'o365ComWrapper/o365ComWrapper.csproj'
$solution = Join-Path $workspace 'o365ComWrapper.slnx'
$tests = Join-Path $workspace 'tests/o365ComWrapper.Tests/o365ComWrapper.Tests.csproj'
$nugetConfig = Join-Path $PSScriptRoot 'NuGet.Config'
. (Join-Path $PSScriptRoot 'ProcessTools.ps1')
$Thumbprint = $Thumbprint.ToUpperInvariant()

function Invoke-Checked {
    param([string]$Executable, [string[]]$Arguments)
    Write-Host ('> ' + $Executable + ' ' + ($Arguments -join ' '))
    & $Executable @Arguments | Out-Host
    if ($LASTEXITCODE -ne 0) { throw ('Command failed, exit code {0}: {1}' -f $LASTEXITCODE, $Executable) }
}

function Find-SignTool {
    if ($SignToolPath) {
        $resolved = (Resolve-Path -LiteralPath $SignToolPath).Path
        if (!(Test-Path -LiteralPath $resolved -PathType Leaf)) { throw 'SignToolPath must be a file.' }
        return $resolved
    }
    $toolCommand = Get-Command signtool.exe -ErrorAction SilentlyContinue
    if ($toolCommand) { return $toolCommand.Source }
    $sdkBin = Join-Path ${env:ProgramFiles(x86)} 'Windows Kits/10/bin'
    $architecture = if ([Environment]::Is64BitOperatingSystem) { 'x64' } else { 'x86' }
    if (Test-Path -LiteralPath $sdkBin) {
        $versions = Get-ChildItem -LiteralPath $sdkBin -Directory | Where-Object { $_.Name -match '^\d+\.\d+\.\d+\.\d+$' } | Sort-Object { [version]$_.Name } -Descending
        foreach ($sdkVersion in $versions) {
            $candidate = Join-Path $sdkVersion.FullName ($architecture + '/signtool.exe')
            if (Test-Path -LiteralPath $candidate -PathType Leaf) { return $candidate }
        }
    }
    throw 'signtool.exe not found. Install Windows SDK Signing Tools, or pass -SignToolPath.'
}

function Sign-And-Verify {
    param([Parameter(Mandatory)] [ValidateNotNullOrEmpty()] [string[]]$Paths)
    $signArguments = @('sign', '/sha1', $Thumbprint, '/s', 'My', '/fd', 'SHA256', '/tr', $TimestampUrl.AbsoluteUri, '/td', 'SHA256', '/v')
    if ($CertificateStore -eq 'LocalMachine') { $signArguments += '/sm' }
    # One signing process lets the provider reuse its login across the whole batch.
    $signArguments += $Paths
    Invoke-BoundedNative -Executable $script:signTool -Arguments $signArguments -TimeoutSeconds $SigningTimeoutSeconds
    Invoke-BoundedNative -Executable $script:signTool -Arguments (@('verify', '/pa', '/all', '/tw', '/v') + $Paths) -TimeoutSeconds $SigningTimeoutSeconds
    foreach ($path in $Paths) {
        $signature = Get-AuthenticodeSignature -LiteralPath $path
        if ($signature.Status -ne 'Valid' -or $signature.SignerCertificate.Thumbprint -ne $Thumbprint -or !$signature.TimeStamperCertificate) {
            throw ('Signature, signer or timestamp invalid: ' + $path + ' (' + $signature.Status + ')')
        }
    }
}

$staging = $null
$transcriptStarted = $false
$previousWorkloadResolver = $env:MSBuildEnableWorkloadResolver
$env:MSBuildEnableWorkloadResolver = 'false' # This Windows console application requires no mobile workloads.
Push-Location $workspace
try {
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) { throw 'Windows is required.' }
    if ($TimestampUrl.Scheme -notin @('http', 'https')) { throw 'TimestampUrl must be an HTTP(S) RFC3161 server.' }
    $dotnet = (Get-Command dotnet.exe -ErrorAction Stop).Source
    $sdkOutput = & $dotnet --version
    if ($LASTEXITCODE -ne 0) { throw 'The SDK selected by global.json is missing. Install .NET SDK 10.0.405 or a later 10.0.4xx patch.' }
    $sdk = ($sdkOutput | Out-String).Trim()
    $signTool = Find-SignTool
    $certificatePath = 'Cert:\' + $CertificateStore + '\My\' + $Thumbprint
    $certificate = Get-Item -LiteralPath $certificatePath -ErrorAction Stop
    if (!$certificate.HasPrivateKey) { throw 'The signing certificate has no accessible private key.' }
    if ($certificate.NotBefore -gt (Get-Date) -or $certificate.NotAfter -le (Get-Date)) { throw 'The signing certificate is not currently valid.' }
    if (@($certificate.EnhancedKeyUsageList | Where-Object { $_.ObjectId -eq '1.3.6.1.5.5.7.3.3' }).Count -eq 0) { throw 'The certificate has no Code Signing EKU.' }
    foreach ($requiredCommand in @('New-FileCatalog', 'Test-FileCatalog', 'Compress-Archive', 'Get-AuthenticodeSignature')) { Get-Command $requiredCommand -ErrorAction Stop | Out-Null }
    if (!$Version) { $projectXml = [xml](Get-Content -LiteralPath $project -Raw); $Version = [string]$projectXml.Project.PropertyGroup.Version }
    Write-Host ('SDK: ' + $sdk)
    Write-Host ('SignTool: ' + $signTool)
    Write-Host ('Certificate: ' + $certificate.Subject + ' / ' + $Thumbprint + ' / expires ' + $certificate.NotAfter.ToString('s'))
    Write-Host ('Mode: ' + $(if ($FrameworkDependent) { 'framework-dependent win-x86' } else { 'self-contained win-x86' }))
    if ($CheckPrerequisites) { Write-Host 'Prerequisites OK. No build, signing, installation or registry mutation performed.'; return }

    $buildId = (Get-Date).ToUniversalTime().ToString('yyyyMMddTHHmmssfffZ') + '-' + [guid]::NewGuid().ToString('N').Substring(0,8)
    $logDirectory = Join-Path $PSScriptRoot 'BuildLogs'
    New-Item -ItemType Directory -Path $logDirectory -Force | Out-Null
    Start-Transcript -LiteralPath (Join-Path $logDirectory ($buildId + '.log')) | Out-Null
    $transcriptStarted = $true
    $flavor = if ($FrameworkDependent) { 'framework-dependent' } else { 'self-contained' }
    $releaseName = 'o365ComWrapper-' + $Version + '-win-x86-' + $flavor + '-' + $buildId
    $releaseRoot = Join-Path $PSScriptRoot 'Releases'
    New-Item -ItemType Directory -Path $releaseRoot -Force | Out-Null
    $staging = Join-Path $releaseRoot ('.incomplete-' + $releaseName)
    $payload = Join-Path $staging 'app'
    New-Item -ItemType Directory -Path $payload | Out-Null
    $versionProperty = '-p:Version=' + $Version

    if (!$SkipTests) {
        Invoke-Checked $dotnet @('restore', $solution, '--configfile', $nugetConfig, '--disable-parallel', '-m:1')
        Invoke-Checked $dotnet @('build', $solution, '-c', 'Release', '--no-restore', '-m:1', $versionProperty)
        Invoke-Checked $dotnet @('run', '--project', $tests, '-c', 'Release', '--no-build')
    }
    $selfContained = if ($FrameworkDependent) { 'false' } else { 'true' }
    Invoke-Checked $dotnet @('restore', $project, '-r', 'win-x86', ('-p:SelfContained=' + $selfContained), '--configfile', $nugetConfig, '--disable-parallel', '-m:1', $versionProperty)
    Invoke-Checked $dotnet @('publish', $project, '-c', 'Release', '-r', 'win-x86', '--self-contained', $selfContained, '--no-restore', '-m:1', '-o', $payload, $versionProperty)
    if (!$FrameworkDependent -and !(Test-Path -LiteralPath (Join-Path $payload 'coreclr.dll'))) { throw 'Self-contained runtime missing from publish output.' }

    # Collect our binaries and scripts for a single signing batch.
    # Keep the vendor signatures of the .NET runtime untouched.
    $filesToSign = @()
    foreach ($name in @('o365ComWrapper.exe', 'o365ComWrapper.dll')) {
        $binary = Join-Path $payload $name
        if (!(Test-Path -LiteralPath $binary -PathType Leaf)) { throw ('Missing application binary: ' + $binary) }
        $filesToSign += $binary
    }
    Copy-Item -LiteralPath (Join-Path $workspace 'README.md') -Destination $staging
    Copy-Item -LiteralPath (Join-Path $workspace 'docs') -Destination $staging -Recurse
    $installationTools = Join-Path $staging 'Install'
    New-Item -ItemType Directory -Path $installationTools | Out-Null
    foreach ($name in @('Install-Release.ps1', 'Verify-Release.ps1', 'README.md')) {
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot $name) -Destination $installationTools
    }
    foreach ($name in @('Install-Release.ps1', 'Verify-Release.ps1')) { $filesToSign += Join-Path $installationTools $name }
    Write-Host 'Signing application and scripts together. PIN prompts depend on the smart-card driver and the signing key PIN policy.'
    Sign-And-Verify -Paths $filesToSign
    # Verify the signed app before packaging, without registry writes or installation.
    Invoke-Checked (Join-Path $payload 'o365ComWrapper.exe') @('--validate-settings')
    $inventory = @(Get-ChildItem -LiteralPath $payload -File -Recurse | Sort-Object FullName | ForEach-Object {
        [ordered]@{ path = $_.FullName.Substring($payload.Length + 1); sha256 = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash; bytes = $_.Length }
    })
    $manifest = [ordered]@{ version = $Version; builtUtc = [DateTime]::UtcNow.ToString('o'); sdk = $sdk; runtime = 'win-x86'; selfContained = !$FrameworkDependent; testsExecuted = !$SkipTests; signer = $Thumbprint; timestampServer = $TimestampUrl.AbsoluteUri; files = $inventory }
    $manifest | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $staging 'release-manifest.json') -Encoding UTF8
    # Signed catalog covers JSON, documentation and runtime files as well as our signed binaries.
    $catalog = Join-Path $releaseRoot ('.catalog-' + $buildId + '.cat')
    New-FileCatalog -Path $staging -CatalogFilePath $catalog -CatalogVersion 2.0 | Out-Null
    Sign-And-Verify -Paths @($catalog)
    if ((Test-FileCatalog -Path $staging -CatalogFilePath $catalog) -ne 'Valid') { throw 'Release catalog content verification failed.' }
    Move-Item -LiteralPath $catalog -Destination (Join-Path $staging 'o365ComWrapper.cat')
    & (Join-Path $PSScriptRoot 'Verify-Release.ps1') -ReleaseDirectory $staging -Thumbprint $Thumbprint
    $finalDirectory = Join-Path $releaseRoot $releaseName
    Move-Item -LiteralPath $staging -Destination $finalDirectory
    $staging = $null
    $archive = Join-Path $releaseRoot ($releaseName + '.zip')
    $temporaryArchive = $archive + '.partial.zip'
    Compress-Archive -LiteralPath $finalDirectory -DestinationPath $temporaryArchive -CompressionLevel Optimal
    Move-Item -LiteralPath $temporaryArchive -Destination $archive
    ((Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash + '  ' + [IO.Path]::GetFileName($archive)) | Set-Content -LiteralPath ($archive + '.sha256') -Encoding ASCII
    Write-Host ('Signed release: ' + $finalDirectory)
    Write-Host ('ZIP: ' + $archive)
}
catch {
    if ($staging) { Write-Warning ('Incomplete staging retained for diagnostics; this is not a release: ' + $staging) }
    throw
}
finally {
    if ($transcriptStarted) { Stop-Transcript | Out-Null }
    $env:MSBuildEnableWorkloadResolver = $previousWorkloadResolver
    Pop-Location
}

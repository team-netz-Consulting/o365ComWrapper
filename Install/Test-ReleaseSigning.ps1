#Requires -Version 5.1
# Exercise the actual signing function without accessing a private key or the network.
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$parseErrors = $null
$tokens = $null
$ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot 'Build-Release.ps1'), [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count) { throw ($parseErrors | Out-String) }
$function = $ast.Find({ param($node) $node -is [Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Sign-And-Verify' }, $true)
. ([scriptblock]::Create($function.Extent.Text))
$script:signTool = 'mock-signtool.exe'
$Thumbprint = '880D15EC20A7084AEA80EF86ED47DEEEDC6B3F70'
$CertificateStore = 'CurrentUser'
$TimestampUrl = [uri]'http://timestamp.example.test'
$SigningTimeoutSeconds = 120
$script:calls = [Collections.Generic.List[object]]::new()
$script:verified = [Collections.Generic.List[string]]::new()
$script:invalidPath = ''
$script:failSigning = $false
function Invoke-BoundedNative {
    param($Executable, $Arguments, $TimeoutSeconds)
    $script:calls.Add([pscustomobject]@{ Arguments = $Arguments; Timeout = $TimeoutSeconds })
    if ($script:failSigning -and $Arguments[0] -eq 'sign') { throw 'Signing failed' }
}
function Get-AuthenticodeSignature {
    param($LiteralPath)
    $script:verified.Add($LiteralPath)
    [pscustomobject]@{
        Status = 'Valid'
        SignerCertificate = [pscustomobject]@{ Thumbprint = $Thumbprint }
        TimeStamperCertificate = $(if ($LiteralPath -eq $script:invalidPath) { $null } else { [pscustomobject]@{} })
    }
}
$paths = @('C:\release with spaces\app.exe', 'C:\release\app.dll', 'C:\release\Install.ps1', 'C:\release\Verify.ps1')
Sign-And-Verify -Paths $paths
if ($script:calls.Count -ne 2) { throw 'Expected one signing and one verification process per batch.' }
foreach ($call in $script:calls) {
    if ($call.Timeout -ne 120) { throw 'Timeout changed.' }
    for ($i = 0; $i -lt $paths.Count; $i++) {
        if ($call.Arguments[$call.Arguments.Count - $paths.Count + $i] -cne $paths[$i]) { throw 'File argument changed.' }
    }
}
if (($script:verified -join '|') -cne ($paths -join '|')) { throw 'Not every file was checked.' }
$CertificateStore = 'LocalMachine'
Sign-And-Verify -Paths @('C:\release\catalog.cat')
if ($script:calls[2].Arguments -notcontains '/sm') { throw 'Machine certificate store was ignored.' }
$script:invalidPath = $paths[2]
$rejected = $false
try { Sign-And-Verify -Paths $paths }
catch { if ($_.Exception.Message -like 'Signature, signer or timestamp invalid:*') { $rejected = $true } else { throw } }
if (!$rejected) { throw 'A file without a timestamp was accepted.' }
$script:failSigning = $true
$callCount = $script:calls.Count
$rejected = $false
try { Sign-And-Verify -Paths $paths }
catch { if ($_.Exception.Message -eq 'Signing failed') { $rejected = $true } else { throw } }
if (!$rejected -or $script:calls.Count -ne $callCount + 1) { throw 'Signing failure did not stop the batch.' }
Write-Output 'PASS: batch signing, file arguments, per-file checks, catalog, machine store, missing timestamp and signing failure.'

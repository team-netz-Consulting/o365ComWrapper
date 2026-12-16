#Requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string]$ReleaseDirectory,
    [ValidatePattern('^[0-9a-fA-F]{40}$')]
    [string]$Thumbprint = '880D15EC20A7084AEA80EF86ED47DEEEDC6B3F70'
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$directory = (Resolve-Path -LiteralPath $ReleaseDirectory).Path
$catalog = Join-Path $directory 'o365ComWrapper.cat'
foreach ($file in @($catalog, (Join-Path $directory 'app/o365ComWrapper.exe'), (Join-Path $directory 'app/o365ComWrapper.dll'), (Join-Path $directory 'Install/Install-Release.ps1'), (Join-Path $directory 'Install/Verify-Release.ps1'))) {
    if (!(Test-Path -LiteralPath $file -PathType Leaf)) { throw ('Missing release file: ' + $file) }
    $signature = Get-AuthenticodeSignature -LiteralPath $file
    if ($signature.Status -ne 'Valid' -or $signature.SignerCertificate.Thumbprint -ne $Thumbprint -or !$signature.TimeStamperCertificate) {
        throw ('Invalid signature, signer or timestamp: ' + $file + ' (' + $signature.Status + ')')
    }
}
if ((Test-FileCatalog -Path $directory -CatalogFilePath $catalog -FilesToSkip 'o365ComWrapper.cat') -ne 'Valid') { throw 'Release content differs from signed catalog.' }
Write-Host ('Release signatures and contents verified: ' + $directory)

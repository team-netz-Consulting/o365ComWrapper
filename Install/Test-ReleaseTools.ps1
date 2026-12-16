#Requires -Version 5.1
param([string]$TestExecutable = 'tests/o365ComWrapper.Tests/bin/Debug/net10.0-windows/win-x86/o365ComWrapper.Tests.exe')
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
. (Join-Path $PSScriptRoot 'ProcessTools.ps1')
$workspace = Split-Path $PSScriptRoot -Parent
$executable = [IO.Path]::GetFullPath((Join-Path $workspace $TestExecutable))
$testRoot = Join-Path $workspace ('artifacts/release-tools-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $testRoot | Out-Null
$receipt = Join-Path $testRoot 'arguments.json'
$expected = @('', 'with spaces', 'with "quotes"', 'C:\directory with spaces\', '\\server\share\', 'backslash\"quote', ('Unicode ' + [char]0x00c4), ('line1' + "`n" + 'line2'))
Invoke-BoundedNative -Executable $executable -Arguments (@('--echo-arguments', $receipt) + $expected) -TimeoutSeconds 10
$actual = Get-Content -LiteralPath $receipt -Raw -Encoding UTF8 | ConvertFrom-Json
if ($actual.Count -ne $expected.Count) { throw 'Argument count changed' }
for ($i = 0; $i -lt $expected.Count; $i++) { if ($actual[$i] -cne $expected[$i]) { throw ('Argument changed at index ' + $i) } }
$pidReceipt = Join-Path $testRoot 'timed-out-pid.txt'
$timedOut = $false
try { Invoke-BoundedNative -Executable $executable -Arguments @('--timeout-test', $pidReceipt) -TimeoutSeconds 1 }
catch { if ($_.Exception.Message -like 'Process timeout*') { $timedOut = $true } else { throw } }
if (!$timedOut) { throw 'Timeout was not enforced' }
$testProcessId = [int](Get-Content -LiteralPath $pidReceipt -Raw)
if (Get-Process -Id $testProcessId -ErrorAction SilentlyContinue) { throw 'Timed out child is still running' }
$failedCommand = $false
try { Invoke-BoundedNative -Executable $executable -Arguments @('--exit-code', '7') -TimeoutSeconds 10 }
catch { if ($_.Exception.Message -like 'Process failed, exit code 7:*') { $failedCommand = $true } else { throw } }
if (!$failedCommand) { throw 'A failed command was treated as successful' }
Write-Output 'PASS: native argument roundtrip, bounded timeout, child cleanup and failed-command propagation.'

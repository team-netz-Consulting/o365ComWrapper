param([string]$PublishDirectory = 'artifacts/publish/win-x86-framework-dependent', [switch]$ManualElevatedDiagnostics)
$ErrorActionPreference = 'Stop'
$workspace = Split-Path $PSScriptRoot -Parent
$published = Join-Path $workspace $PublishDirectory
$smoke = Join-Path $workspace ('artifacts/cli-smoke/' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $smoke -Force | Out-Null
Copy-Item -Path (Join-Path $published '*') -Destination $smoke -Recurse
$exe = Join-Path $smoke 'o365ComWrapper.exe'
$settingsPath = Join-Path $smoke 'appsettings.json'
$config = Get-Content -LiteralPath $settingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
$config.Conversion.AllowedInputDirectory = 'fixtures'
$config.Conversion.OutputDirectory = 'exports'
$config.Logging.Directory = 'logs'
$config | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $settingsPath -Encoding UTF8
$fixtures = Join-Path $smoke 'fixtures'
New-Item -ItemType Directory -Path $fixtures | Out-Null
$inputFile = Join-Path $fixtures ('Arbeitsauftr' + [char]0x00e4 + 'ge ' + [char]0x00c4 + ' Test.html')
$header = (1..39 | ForEach-Object { 'Spalte ' + $_ }) -join '|'
$values = @('LS1192015','24-67152','060205*Laugen','00:00','15.12.2026','723,34','001','=1+1') + (9..39 | ForEach-Object { 'Wert ' + $_ })
[IO.File]::WriteAllText($inputFile, ($header + "|`r`n" + ($values -join '|') + "|`r`n"), [Text.UnicodeEncoding]::new($false,$true,$true))
$before = (Get-FileHash -LiteralPath $inputFile).Hash
& $exe --validate-settings | Out-Host
if ($LASTEXITCODE -ne 0) { throw 'validate-settings failed' }
& $exe --status | Set-Content -LiteralPath (Join-Path $smoke 'status.txt') -Encoding UTF8
if ($LASTEXITCODE -ne 0) { throw 'status failed' }
& $exe --resolve-registration | Out-Host
if ($LASTEXITCODE -ne 4) { throw 'Uninstalled copy should reject registry ownership without requesting UAC' }
& $exe --convert $inputFile --no-open | Out-Host
if ($LASTEXITCODE -ne 0) { throw 'conversion failed' }
if ((Get-FileHash -LiteralPath $inputFile).Hash -ne $before) { throw 'Source was modified' }
if (@(Get-ChildItem (Join-Path $smoke 'exports') -Filter '*.xlsx').Count -ne 1) { throw 'Missing XLSX' }
& $exe --diagnostic-package (Join-Path $smoke 'diagnose.zip') --include-logs | Out-Host
if ($LASTEXITCODE -ne 0) { throw 'diagnostic package failed' }
& $exe --invalid-option | Out-Host
if ($LASTEXITCODE -ne 2) { throw 'Invalid argument exitcode failed' }
& $exe -Embedding --allow-elevated-diagnostics | Out-Host
if ($LASTEXITCODE -ne 2) { throw 'Manual diagnostic opt-in must not be accepted for normal embedding' }
& $exe -Embedding --excel --diagnostic-excel-version 16.0 | Out-Host
if ($LASTEXITCODE -ne 2) { throw 'Version override must not be accepted for normal embedding' }
& $exe --diagnose --diagnostic-excel-version 16.0 | Out-Host
if ($LASTEXITCODE -ne 2) { throw 'Version override requires explicit Excel diagnostics' }
$config.Registration.RequireBackup = $false
$config | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $settingsPath -Encoding UTF8
& $exe --validate-settings | Out-Host
if ($LASTEXITCODE -ne 2) { throw 'Unsafe settings were accepted' }
$config.Registration.RequireBackup = $true
$config | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $settingsPath -Encoding UTF8
# Only the own diagnostic class is advertised, transiently; no COM registry writes.
$serverArguments = if ($ManualElevatedDiagnostics) { @('--diagnose','--allow-elevated-diagnostics','--idle-timeout-seconds','2') } else { @('/automation','-Embedding') }
$server = Start-Process -FilePath $exe -ArgumentList $serverArguments -PassThru -WindowStyle Hidden -RedirectStandardOutput (Join-Path $smoke 'com.stdout') -RedirectStandardError (Join-Path $smoke 'com.stderr')
$serverHandle = $server.Handle # Retain handle: Windows PowerShell otherwise may expose a null ExitCode.
try {
    $deadline = [DateTime]::UtcNow.AddSeconds(10)
    while ([DateTime]::UtcNow -lt $deadline) {
        if ($server.HasExited) { throw ('COM host exited: ' + (Get-Content (Join-Path $smoke 'com.stderr') -Raw)) }
        if ((Get-Content (Join-Path $smoke 'com.stdout') -Raw -ErrorAction SilentlyContinue) -match 'bereit') { break }
        Start-Sleep -Milliseconds 100
    }
    if ([DateTime]::UtcNow -ge $deadline) { throw 'COM host timeout' }
    & $exe --probe | Out-Host
    if ($LASTEXITCODE -ne 0) { throw 'Published COM probe failed' }
    if (!$server.WaitForExit(40000)) { throw 'Published COM server lifetime timeout' }
    $server.Refresh()
    if ($null -eq $server.ExitCode -or $server.ExitCode -ne 0) { throw ('Published COM server failed, exit code: ' + $server.ExitCode) }
}
finally { if (!$server.HasExited) { Stop-Process -Id $server.Id; $server.WaitForExit() } }
Write-Output ('PASS published CLI smoke, COM host (' + ($serverArguments -join ' ') + ') and x86 COM probe. Evidence: ' + $smoke)

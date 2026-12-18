param(
    [string]$PublishDirectory = 'artifacts/publish/win-x86',
    [string]$ProbeExecutable = 'tests/o365ComWrapper.Tests/bin/Debug/net10.0-windows/win-x86/o365ComWrapper.Tests.exe'
)
$ErrorActionPreference = 'Stop'
$workspace = Split-Path $PSScriptRoot -Parent
$published = Join-Path $workspace $PublishDirectory
$peer = (Resolve-Path -LiteralPath (Join-Path $workspace $ProbeExecutable)).Path
$identity = [Security.Principal.WindowsIdentity]::GetCurrent()
$elevated = [Security.Principal.WindowsPrincipal]::new($identity).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
$smoke = Join-Path $workspace ('artifacts/refresh-smoke/' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $smoke | Out-Null
Copy-Item -Path (Join-Path $published '*') -Destination $smoke -Recurse
$exe = Join-Path $smoke 'o365ComWrapper.exe'
$binary = [IO.File]::ReadAllBytes($exe)
$peOffset = [BitConverter]::ToInt32($binary, 0x3c)
if ([BitConverter]::ToUInt16($binary, $peOffset + 24 + 68) -ne 2) { throw 'Published apphost must use Windows GUI subsystem to prevent console flashes' }
$settingsPath = Join-Path $smoke 'appsettings.json'
$config = Get-Content -LiteralPath $settingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
$config.Conversion.AllowedInputDirectory = 'fixtures'
$config.Conversion.OutputDirectory = 'exports'
$config.Logging.Directory = 'logs'
$config.LibreOffice.ExecutablePath = $peer
$config.LibreOffice.OpenAfterConversion = $true
$config | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $settingsPath -Encoding UTF8
$fixtures = Join-Path $smoke 'fixtures'
New-Item -ItemType Directory -Path $fixtures | Out-Null
$inputFile = Join-Path $fixtures 'EMS-39.html'
$header = (1..39 | ForEach-Object { 'Spalte ' + $_ }) -join '|'
$values = @('00123','1.234,50','=1+1') + (4..39 | ForEach-Object { 'Wert ' + $_ })
[IO.File]::WriteAllText($inputFile, ($header + "|`r`n" + ($values -join '|') + "|`r`n"), [Text.UnicodeEncoding]::new($false,$true,$true))
$before = (Get-FileHash -LiteralPath $inputFile).Hash
# Own transient CLSID only. No Excel registration or installed application is touched.
$server = Start-Process -FilePath $exe -ArgumentList '-Embedding' -PassThru -WindowStyle Hidden -RedirectStandardOutput (Join-Path $smoke 'com.stdout') -RedirectStandardError (Join-Path $smoke 'com.stderr')
$serverHandle = $server.Handle
try {
    $deadline = [DateTime]::UtcNow.AddSeconds(10)
    while ([DateTime]::UtcNow -lt $deadline) {
        if ($server.HasExited) { throw ('Refresh host exited: ' + (Get-Content (Join-Path $smoke 'com.stderr') -Raw)) }
        if ((Get-Content (Join-Path $smoke 'com.stdout') -Raw -ErrorAction SilentlyContinue) -match 'bereit') { break }
        Start-Sleep -Milliseconds 100
    }
    if ([DateTime]::UtcNow -ge $deadline) { throw 'Refresh host startup timeout' }
    $start = [Diagnostics.ProcessStartInfo]::new($peer)
    $start.Arguments = '--com-client-export'
    $start.UseShellExecute = $false
    $start.CreateNoWindow = $true
    $start.RedirectStandardOutput = $true
    $start.RedirectStandardError = $true
    $start.EnvironmentVariables['O365COMWRAPPER_TEST_REFRESH_INPUT'] = $inputFile
    $client = [Diagnostics.Process]::Start($start)
    try {
        $stdout = $client.StandardOutput.ReadToEndAsync()
        $stderr = $client.StandardError.ReadToEndAsync()
        if (!$client.WaitForExit(30000)) { $client.Kill(); throw 'Refresh client timeout' }
        if ($client.ExitCode -ne 0) { throw ($stdout.Result + $stderr.Result) }
        $stdout.Result.Trim()
    } finally { $client.Dispose() }
    # The probe deliberately rejects a second Refresh. Its error stays visible even after COM Quit.
    & $peer --close-progress-error $server.Id
    if ($LASTEXITCODE -ne 0) { throw 'Published export error window missing or unresponsive' }
    if (!$server.WaitForExit(40000)) { throw 'Refresh host shutdown timeout' }
    $server.Refresh()
    if ($server.ExitCode -ne 0) { throw 'Refresh host failed' }
    $outputs = @(Get-ChildItem (Join-Path $smoke 'exports') -Filter '*.xlsx')
    if ($outputs.Count -ne 1) { throw 'Expected exactly one completed XLSX' }
    $receipt = Get-Content -LiteralPath ($outputs[0].FullName + '.receipt.json') -Raw | ConvertFrom-Json
    if ($receipt.sid -ne $identity.User.Value -or $receipt.session -ne [Diagnostics.Process]::GetCurrentProcess().SessionId) { throw 'Calc peer changed user or session' }
    if ($receipt.elevated -ne $elevated) { throw 'Calc peer changed elevation state' }
    if ((Get-FileHash -LiteralPath $inputFile).Hash -ne $before) { throw 'Source was modified' }
    $events = @(Get-ChildItem (Join-Path $smoke 'logs') -Filter '*.jsonl' | Get-Content | ForEach-Object { $_ | ConvertFrom-Json })
    $activation = @($events | Where-Object { $_.event -eq 'COM.Activation' })
    if ($activation.Count -ne 1 -or $activation[0].detail.consoleAttached -ne $false) { throw 'Automatic COM host attached a console' }
    if (@($events | Where-Object { $_.event -eq 'Calc.Start' }).Count -ne 1) { throw 'Calc was not started exactly once' }
    $complete = @($events | Where-Object { $_.event -eq 'COM.Refresh.Complete' })
    if ($complete.Count -ne 1 -or $complete[0].detail.Columns -ne 39 -or $complete[0].detail.Rows -ne 2) { throw 'Wrong exported dimensions' }
    Write-Output ('PASS published self-contained TEXT Refresh, 39 columns and same-user/session Calc peer. Evidence: ' + $smoke)
} finally {
    if (!$server.HasExited) { Stop-Process -Id $server.Id; $server.WaitForExit() }
    $server.Dispose()
}

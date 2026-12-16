#Requires -Version 5.1
# ProcessStartInfo.ArgumentList is unavailable in Windows PowerShell 5.1's .NET Framework.
function ConvertTo-WindowsCommandLine {
    param([string[]]$Arguments)
    $escaped = foreach ($argument in $Arguments) {
        $builder = [Text.StringBuilder]::new()
        [void]$builder.Append('"')
        $backslashes = 0
        foreach ($character in $argument.ToCharArray()) {
            if ($character -eq '\') { $backslashes++; continue }
            if ($character -eq '"') {
                [void]$builder.Append(('\' * ($backslashes * 2 + 1)))
                [void]$builder.Append('"')
            }
            else {
                [void]$builder.Append(('\' * $backslashes))
                [void]$builder.Append($character)
            }
            $backslashes = 0
        }
        [void]$builder.Append(('\' * ($backslashes * 2)))
        [void]$builder.Append('"')
        $builder.ToString()
    }
    return ($escaped -join ' ')
}

function Invoke-BoundedNative {
    param(
        [Parameter(Mandatory)] [string]$Executable,
        [string[]]$Arguments,
        [ValidateRange(1, 3600)] [int]$TimeoutSeconds = 120
    )
    $start = [Diagnostics.ProcessStartInfo]::new()
    $start.FileName = $Executable
    $start.Arguments = ConvertTo-WindowsCommandLine $Arguments
    $start.UseShellExecute = $false
    $start.CreateNoWindow = $true
    $start.RedirectStandardOutput = $true
    $start.RedirectStandardError = $true
    $process = [Diagnostics.Process]::new()
    $process.StartInfo = $start
    try {
        Write-Host ('> ' + $Executable + ' ' + $start.Arguments)
        if (!$process.Start()) { throw ('Process could not start: ' + $Executable) }
        $stdout = $process.StandardOutput.ReadToEndAsync()
        $stderr = $process.StandardError.ReadToEndAsync()
        $completed = $process.WaitForExit($TimeoutSeconds * 1000)
        if (!$completed) {
            $process.Kill()
            $process.WaitForExit()
        }
        $process.WaitForExit()
        $output = $stdout.GetAwaiter().GetResult()
        $errors = $stderr.GetAwaiter().GetResult()
        if ($output) { Write-Host $output.TrimEnd() }
        if ($errors) { Write-Host $errors.TrimEnd() -ForegroundColor DarkYellow }
        if (!$completed) { throw ('Process timeout after {0}s: {1}. Check token/PIN access and timestamp/certificate network access.' -f $TimeoutSeconds, $Executable) }
        if ($process.ExitCode -ne 0) { throw ('Process failed, exit code {0}: {1}' -f $process.ExitCode, $Executable) }
    }
    finally { $process.Dispose() }
}

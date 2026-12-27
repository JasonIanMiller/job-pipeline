# Health check for the capture host: launches it the way Firefox does (cmd /s /c
# on the .bat, with the manifest path and the add-on's ID as arguments), sends no
# capture, and reports whether a capture right now would work. Run it any time,
# e.g. after a Python upgrade:
#
#   powershell -ExecutionPolicy Bypass -File check_host.ps1
#
# It changes nothing - except that, exactly as a real capture would, the host
# repairs a missing Python package by itself if it has to (which can take a
# minute or two; it installs into its own folder, never into site-packages).
# Exit code: 0 healthy (also when a fallback Python serves - it then says so
# and why), 1 not. install_host.ps1 runs it last.
param([string]$Launcher)

$hostDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $Launcher) { $Launcher = Join-Path $hostDir "job_pipeline_host.bat" }
$manifestPath = Join-Path $hostDir "job_pipeline_host.json"
$extensionId = (Get-Content -LiteralPath (Join-Path $hostDir "extension\manifest.json") -Raw |
                ConvertFrom-Json).browser_specific_settings.gecko.id

if (-not (Test-Path -LiteralPath $Launcher)) {
    Write-Warning "Launcher not found: $Launcher - run install_host.ps1."
    exit 1
}

Write-Host "Checking the capture host (a minute or two if it has to repair Python packages)..."

# .NET process APIs rather than "cmd /c ..." from PowerShell: no quoting
# surprises for paths with spaces, '&' or parentheses, and stdout (the
# protocol channel) and stderr (where a degraded host states its reason) can
# be kept apart. Closing stdin at once = EOF = "no capture to process".
$psi = New-Object System.Diagnostics.ProcessStartInfo
$psi.FileName = $env:ComSpec
$psi.Arguments = '/s /c ""' + $Launcher + '" "' + $manifestPath + '" ' + $extensionId + '"'
$psi.UseShellExecute = $false
$psi.CreateNoWindow = $true
$psi.RedirectStandardInput = $true
$psi.RedirectStandardOutput = $true
$psi.RedirectStandardError = $true
$proc = [System.Diagnostics.Process]::Start($psi)
$proc.StandardInput.Close()
$outTask = $proc.StandardOutput.ReadToEndAsync()
$errTask = $proc.StandardError.ReadToEndAsync()
# Generous: in the worst case a host waits for another host's package repair,
# repairs itself, then lets another Python repair (each bounded in
# job_pipeline_host.py; together under 45 minutes). Normally: seconds.
if (-not $proc.WaitForExit(2700000)) {
    try { $proc.Kill() } catch {}
    Write-Warning "The host did not finish within 45 minutes and was stopped. See job_pipeline_host.log."
    exit 1
}
$proc.WaitForExit()
$code = $proc.ExitCode
$stdout = $outTask.Result
$errText = $errTask.Result.Trim()
$errLines = $errText -split "`r?`n"

# Exit codes the host chooses; Python never exits with these by itself (it uses
# 0, 1, 2, 3, 120 and Windows crash codes), so a crash cannot pose as a verdict.
$EXIT_DEGRADED = 19801

if ($code -eq 0 -and $stdout.Length -eq 0) {
    $fallback = $errLines | Where-Object { $_ -like 'FALLBACK:*' } | Select-Object -Last 1
    if ($fallback) {
        Write-Host "OK - captures work, but through a fallback Python:" -ForegroundColor Yellow
        Write-Warning ($fallback -replace '^FALLBACK:\s*', '')
    } else {
        Write-Host "OK - the host starts and its Python environment is healthy." -ForegroundColor Green
    }
    exit 0
}

switch ($code) {
    0 {
        Write-Warning "The host exited normally but printed stray output, which would corrupt the Firefox protocol:"
        Write-Warning $stdout.Substring(0, [Math]::Min(300, $stdout.Length))
    }
    $EXIT_DEGRADED {
        $reason = $errLines | Where-Object { $_ -like 'DEGRADED:*' } | Select-Object -Last 1
        # The host states its own kind of failure; the reason text also quotes
        # other Pythons' reasons, so it must not decide the headline.
        $kind = $errLines | Where-Object { $_ -like 'DEGRADED-KIND:*' } | Select-Object -Last 1
        if ($kind) {
            $project = $kind -like '*project*'
        } else {
            $own = ("$reason" -split ' No other Python on this computer can serve instead', 2)[0]
            $project = $own -like '*own code*'
        }
        if ($project) {
            Write-Warning "The host starts, but cannot load its own code files:"
        } else {
            Write-Warning "The host starts, but cannot load its Python packages and could not repair that itself:"
        }
        if ($reason) { Write-Warning ($reason -replace '^DEGRADED:\s*', '') }
        elseif ($errText) { Write-Warning $errText }
        else { Write-Warning "No reason was given - see job_pipeline_host.log." }
    }
    9009 {
        Write-Warning ("The launcher found no usable Python 3.11+ (it tries the py launcher, " +
                       "python.exe on PATH, C:\Python3xx, Python3xx under " +
                       "%LOCALAPPDATA%\Programs\Python and Program Files, then the Python " +
                       "install manager's runtimes). Install Python, then re-run this check.")
    }
    default {
        $hint = switch ($code) {
            1 {
                if ($errText -match 'Traceback \(most recent call last\)') {
                    "The host itself crashed (traceback below; also in job_pipeline_host.log)."
                } else {
                    ("Python stopped with an error before the host could explain it. A 'Fatal Python " +
                     "error' here usually means a damaged Python installation, or a PYTHONHOME/PYTHONPATH " +
                     "setting left over from an older Python.")
                }
            }
            2 { ("Exit code 2: Python could not open job_pipeline_host.py - it is missing, or " +
                 "locked by an antivirus scan or a OneDrive sync. Wait a moment and re-run this check.") }
            3 { "Exit code 3: Python or one of its extensions aborted (C runtime abort())." }
            default {
                if ($code -lt 0) { "Python crashed (Windows error code 0x{0:X8})." -f $code }
                else { "The host exited with unexpected code $code." }
            }
        }
        Write-Warning $hint
        if ($errText) { Write-Warning $errText } else { Write-Warning "No error output - see job_pipeline_host.log." }
    }
}
exit 1

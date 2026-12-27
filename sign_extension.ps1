# Lints, builds, and signs your copy of the add-on with Mozilla (unlisted channel),
# so Firefox keeps it after a restart. Optional: see the README.
#
# Your Mozilla API keys come from .env.local (AMO_JWT_ISSUER / AMO_JWT_SECRET) and
# are never printed — all tool output is scrubbed before display. On a successful
# sign, the manifest patch version is bumped so the next run submits a new
# version instead of colliding with this one.

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$srcDir = Join-Path $root "extension"
$artifactsDir = Join-Path $root "web-ext-artifacts"
$manifestPath = Join-Path $srcDir "manifest.json"
$envFile = Join-Path $root ".env.local"
$webExt = Join-Path $root "node_modules\.bin\web-ext.cmd"

if (-not (Test-Path (Join-Path $srcDir "vendor\Readability.js"))) { throw "extension\vendor is empty - run get_vendor_files.ps1 first" }
if (-not (Test-Path $webExt)) { throw "web-ext is not installed - run: npm install" }
if (-not (Test-Path $envFile)) { throw ".env.local not found - create it with AMO_JWT_ISSUER and AMO_JWT_SECRET" }
if ((Get-Content -LiteralPath $manifestPath -Raw | ConvertFrom-Json).browser_specific_settings.gecko.id -like '*@example.org') {
    throw "Give your copy its own add-on ID first: change the id in extension\manifest.json, then run install_host.ps1 again."
}

# --- load credentials (never echoed) -----------------------------------------
$envVars = @{}
foreach ($line in Get-Content $envFile) {
    if ($line -match '^\s*([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*?)\s*$') {
        $envVars[$Matches[1]] = $Matches[2]
    }
}
$issuer = $envVars['AMO_JWT_ISSUER']
$secret = $envVars['AMO_JWT_SECRET']
$placeholders = (-not $issuer) -or (-not $secret) -or
                ($issuer -like 'paste-your-*') -or ($secret -like 'paste-your-*')

function Hide-Secrets([string]$text) {
    foreach ($v in @($issuer, $secret)) {
        if ($v -and $v.Length -gt 3) {
            $text = $text -replace [regex]::Escape($v), '[REDACTED]'
        }
    }
    return $text
}

# --- 1. lint ------------------------------------------------------------------
Write-Host "== web-ext lint =="
$lintOut = & $webExt lint --source-dir $srcDir 2>&1 | Out-String
$lintCode = $LASTEXITCODE
Write-Host (Hide-Secrets $lintOut)
if ($lintCode -ne 0) {
    Write-Host "Lint FAILED - fix the errors above before building/signing." -ForegroundColor Red
    exit 1
}

# --- 2. build -------------------------------------------------------------------
Write-Host "== web-ext build =="
$buildOut = & $webExt build --source-dir $srcDir --artifacts-dir $artifactsDir --overwrite-dest 2>&1 | Out-String
$buildCode = $LASTEXITCODE
Write-Host (Hide-Secrets $buildOut)
if ($buildCode -ne 0) {
    Write-Host "Build FAILED." -ForegroundColor Red
    exit 1
}

# --- 3. sign --------------------------------------------------------------------
if ($placeholders) {
    Write-Host ""
    Write-Host "The keys in .env.local are missing or still placeholders - NOT signing." -ForegroundColor Yellow
    Write-Host "Put your own Mozilla API keys in .env.local"
    Write-Host "(https://addons.mozilla.org/developers/addon/api/key/), then re-run this script."
    exit 2
}

Write-Host "== web-ext sign (unlisted) - this can take a few minutes =="
$signOut = & $webExt sign --channel=unlisted --source-dir $srcDir --artifacts-dir $artifactsDir `
    --api-key $issuer --api-secret $secret 2>&1 | Out-String
$signCode = $LASTEXITCODE
Write-Host (Hide-Secrets $signOut)
if ($signCode -ne 0) {
    # The scrubbed Mozilla response above is the ground truth (validation
    # rejection, manual-review hold, version conflict, auth failure...).
    Write-Host "Sign FAILED or was held - see the response above for the actual reason." -ForegroundColor Red
    exit 1
}

# --- 4. report + version bump ---------------------------------------------------
$xpi = Get-ChildItem $artifactsDir -Filter *.xpi -ErrorAction SilentlyContinue |
       Sort-Object LastWriteTime -Descending | Select-Object -First 1
Write-Host ""
Write-Host "SIGNED OK" -ForegroundColor Green
if ($xpi) {
    Write-Host "Signed .xpi: $($xpi.FullName)"
} else {
    Write-Host "Signed, but no .xpi found in $artifactsDir - if Mozilla queued the build, download it from the developer hub."
}
Write-Host "Install: Firefox -> Add-ons and themes -> gear icon -> Install Add-on From File... -> select the .xpi -> Add"

# Bump the patch version so the NEXT run is treated as an update, not a
# resubmission of the same version (Mozilla rejects duplicate versions).
$manifest = Get-Content $manifestPath -Raw | ConvertFrom-Json
$old = $manifest.version
$parts = $old -split '\.'
$parts[-1] = [string]([int]$parts[-1] + 1)
$new = $parts -join '.'
$raw = Get-Content $manifestPath -Raw
$raw = $raw -replace ('"version":\s*"' + [regex]::Escape($old) + '"'), ('"version": "' + $new + '"')
Set-Content -Path $manifestPath -Value $raw -Encoding utf8 -NoNewline
Write-Host "manifest version bumped for next run: $old -> $new"

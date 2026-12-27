# Downloads the two open-source libraries the add-on uses, from the npm registry,
# into extension\vendor with their licenses:
#
#   Readability 0.6.0 (Mozilla, Apache License 2.0)
#   Turndown 7.2.0 (Dom Christie, MIT License)
#
# Each package must match the checksum below, which is the one npm publishes for
# that exact version. If one doesn't, nothing from it is copied. Runs no code from
# the packages.
#
#   powershell -ExecutionPolicy Bypass -File get_vendor_files.ps1

$ErrorActionPreference = "Stop"
$vendorDir = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) "extension\vendor"

$packages = @(
    @{
        Name   = "Readability 0.6.0"
        Url    = "https://registry.npmjs.org/@mozilla/readability/-/readability-0.6.0.tgz"
        Sha512 = "8EE1B9556878A808AFCD301E333BD8F71B3D1D8E6B01CAF613823BB624920A8911162ED7219080BBDD999124EC223D4E3DC78289F2F77297ED78FDE90D3F7F41"
        Files  = @{ "package/Readability.js" = "Readability.js"; "package/LICENSE.md" = "LICENSE-Readability.md" }
    },
    @{
        Name   = "Turndown 7.2.0"
        Url    = "https://registry.npmjs.org/turndown/-/turndown-7.2.0.tgz"
        Sha512 = "78264604DE2734DA8CF4EC24BFD1C0B564587CB03887DD3D13F586016581A66076EF97A136167293CEFF4E9BE36E9D238CD97D5F00AC6DEE9B9BA0AA16C803F8"
        Files  = @{ "package/dist/turndown.js" = "turndown.js"; "package/LICENSE" = "LICENSE-Turndown.txt" }
    }
)

# Windows' own tar, by full path: another tar on PATH can misread "C:\..." names.
$tar = Join-Path $env:SystemRoot "System32\tar.exe"
$work = Join-Path ([IO.Path]::GetTempPath()) ("job-pipeline-vendor-" + [Guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $work | Out-Null
try {
    # Windows PowerShell 5.1 may not offer TLS 1.2 by itself.
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $ProgressPreference = "SilentlyContinue"
    foreach ($package in $packages) {
        $archive = Join-Path $work "package.tgz"
        Invoke-WebRequest -Uri $package.Url -OutFile $archive -UseBasicParsing
        $hash = (Get-FileHash -LiteralPath $archive -Algorithm SHA512).Hash
        if ($hash -ne $package.Sha512) {
            throw "$($package.Name): the download doesn't match its published checksum. Nothing was copied from it."
        }
        $unpacked = Join-Path $work ([Guid]::NewGuid().ToString("N"))
        New-Item -ItemType Directory -Path $unpacked | Out-Null
        & $tar -xzf $archive -C $unpacked
        if ($LASTEXITCODE -ne 0) { throw "$($package.Name): could not unpack the download." }
        New-Item -ItemType Directory -Path $vendorDir -Force | Out-Null
        foreach ($entry in $package.Files.GetEnumerator()) {
            Copy-Item -LiteralPath (Join-Path $unpacked $entry.Key) -Destination (Join-Path $vendorDir $entry.Value) -Force
        }
        Write-Host "$($package.Name): checksum matches, files copied" -ForegroundColor Green
    }
} finally {
    Remove-Item -LiteralPath $work -Recurse -Force -Confirm:$false -ErrorAction SilentlyContinue
}
Write-Host "Ready: $vendorDir"

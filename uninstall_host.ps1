# Unregisters the capture host from Firefox (current user). Mirror of
# install_host.ps1: removes only the registry entry Firefox reads — no files are
# deleted, so re-running install_host.ps1 fully restores.

$ErrorActionPreference = "Stop"
$hostName = "job_pipeline_capture"
$key = "HKCU:\Software\Mozilla\NativeMessagingHosts\$hostName"

if (Test-Path $key) {
    Remove-Item -Path $key -Confirm:$false
    Write-Host "Unregistered '$hostName'"
    Write-Host "  removed: $key"
} else {
    Write-Host "'$hostName' was not registered (nothing to do)."
}
Write-Host "Your files are untouched; run install_host.ps1 to re-register."

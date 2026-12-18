param(
  [Parameter(Mandatory = $true)][int]$WordPid,
  [int]$TimeoutSeconds = 720,
  [Parameter(Mandatory = $true)][string]$DonePath
)
$ErrorActionPreference = 'Stop'

$deadline = (Get-Date).AddSeconds($TimeoutSeconds)
while ((Get-Date) -lt $deadline) {
  if (Test-Path -LiteralPath $DonePath) { return }
  $p = Get-Process -Id $WordPid -ErrorAction SilentlyContinue
  if (-not $p) { return }
  Start-Sleep -Seconds 2
}

$p = Get-Process -Id $WordPid -ErrorAction SilentlyContinue
if ($p) {
  try {
    Stop-Process -Id $WordPid -Force -ErrorAction Stop
    'watchdog: terminated Word process ' + $WordPid + ' after ' + $TimeoutSeconds + ' seconds'
  } catch {
    'watchdog: failed to terminate Word process ' + $WordPid + ': ' + $_.Exception.Message
  }
}

param(
  [string]$BackupPath = ''
)
$ErrorActionPreference = 'Stop'

if (-not $BackupPath) {
  $base = $env:LOCALAPPDATA
  if (-not $base) { $base = [Environment]::GetFolderPath('LocalApplicationData') }
  $BackupPath = Join-Path (Join-Path $base 'word-mathtype') 'mathtype-wordcommands-backup.json'
}
if (-not (Test-Path -LiteralPath $BackupPath)) {
  throw ('MathType registry backup not found: ' + $BackupPath)
}

$data = Get-Content -LiteralPath $BackupPath -Raw -Encoding UTF8 | ConvertFrom-Json
$keyPath = 'Software\Design Science\DSMT7\WordCommands'
$key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($keyPath, $true)
if ($null -eq $key) {
  throw ('MathType WordCommands registry key not found: HKCU\' + $keyPath)
}
try {
  foreach ($v in @($data.values)) {
    $name = [string]$v.name
    if ($v.exists) {
      $kind = [Microsoft.Win32.RegistryValueKind]([string]$v.kind)
      $key.SetValue($name, $v.value, $kind)
    } else {
      $key.DeleteValue($name, $false)
    }
  }
} finally {
  $key.Close()
}

Remove-Item -LiteralPath $BackupPath -Force
'MathType registry restored from: ' + $BackupPath

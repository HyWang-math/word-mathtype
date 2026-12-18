param(
  [Parameter(Mandatory = $true)][string]$In,
  [Parameter(Mandatory = $true)][string]$Out,
  [int]$MaxIterations = 500,
  [ValidateSet('omml', 'split', 'skip')][string]$CjkMode = 'omml',
  [string]$Python = '',
  [ValidateRange(1, 5000)][int]$MaxFormulas = 200,
  [ValidateRange(1, 10000)][int]$SaveEvery = 20,
  [ValidateRange(1, 500)][int]$MaxBatches = 100,
  [ValidateRange(30, 3600)][int]$DialogTimeoutSeconds = 600,
  [ValidateRange(5, 300)][int]$WordExitTimeoutSeconds = 30,
  [switch]$SingleBatch,
  [switch]$ConvertExistingOmml
)
$ErrorActionPreference = 'Stop'

Add-Type @'
using System;
using System.Runtime.InteropServices;
public class WordMathtypeProc {
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
  public static int GetPid(IntPtr h) {
    uint p; GetWindowThreadProcessId(h, out p); return (int)p;
  }
}
'@

function Resolve-Python([string]$value) {
  if ($value) {
    if (Test-Path -LiteralPath $value) { return (Resolve-Path -LiteralPath $value).Path }
    throw ('Python not found: ' + $value)
  }
  if ($env:WORD_MATHTYPE_PYTHON -and (Test-Path -LiteralPath $env:WORD_MATHTYPE_PYTHON)) {
    return (Resolve-Path -LiteralPath $env:WORD_MATHTYPE_PYTHON).Path
  }
  $candidates = @(
    (Join-Path $env:USERPROFILE '.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe')
  )
  foreach ($c in $candidates) {
    if (Test-Path -LiteralPath $c) { return (Resolve-Path -LiteralPath $c).Path }
  }
  $cmd = Get-Command python -ErrorAction SilentlyContinue
  if ($cmd) { return $cmd.Source }
  throw 'Python was not found. Pass -Python <python.exe> (it must have lxml installed).'
}

function Get-MathTypeBackupPath {
  $base = $env:LOCALAPPDATA
  if (-not $base) { $base = [Environment]::GetFolderPath('LocalApplicationData') }
  $dir = Join-Path $base 'word-mathtype'
  if (-not (Test-Path -LiteralPath $dir)) {
    New-Item -ItemType Directory -Force -Path $dir | Out-Null
  }
  return (Join-Path $dir 'mathtype-wordcommands-backup.json')
}

function Write-MathTypeRegistryBackup([hashtable]$backup, [string]$path) {
  $items = @()
  foreach ($n in $backup.Keys) {
    $b = $backup[$n]
    $kind = ''
    $value = $null
    if ($b.Exists) {
      $kind = $b.Kind.ToString()
      $value = $b.Value
    }
    $items += [pscustomobject]@{
      name = $n
      exists = [bool]$b.Exists
      kind = $kind
      value = $value
    }
  }
  $payload = [pscustomobject]@{
    created = (Get-Date).ToString('o')
    path = 'HKCU\Software\Design Science\DSMT7\WordCommands'
    values = $items
  }
  $payload | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $path -Encoding UTF8
}

function Restore-MathTypeRegistryBackup([string]$path) {
  if (-not (Test-Path -LiteralPath $path)) { throw ('backup file not found: ' + $path) }
  $data = Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json
  $keyPath = 'Software\Design Science\DSMT7\WordCommands'
  $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($keyPath, $true)
  if ($null -eq $key) { throw ('MathType WordCommands registry key not found: HKCU\' + $keyPath) }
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
}

function Invoke-OmmlToMathtype([object]$Word, [object]$Doc, [int]$ExistingOmml) {
  $keyPath = 'Software\Design Science\DSMT7\WordCommands'
  $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($keyPath, $true)
  if ($null -eq $key) {
    throw ('MathType WordCommands registry key not found: HKCU\' + $keyPath)
  }
  $names = @('ConvertFrom', 'ConvertTo', 'ConvertMisc', 'ConvertTranslator', 'OMML2MMLXSL_DIR', 'OMML2MMLXSL_FILE')
  $backup = @{}
  foreach ($n in $names) {
    if ($key.GetValueNames() -contains $n) {
      $backup[$n] = @{ Exists = $true; Value = $key.GetValue($n); Kind = $key.GetValueKind($n) }
    } else {
      $backup[$n] = @{ Exists = $false }
    }
  }
  $skillDir = Split-Path -Parent $PSScriptRoot
  $assetDir = Join-Path $skillDir 'assets'
  $assetPath = Join-Path $assetDir 'OMML2MML.XSL'
  if (-not (Test-Path -LiteralPath $assetPath)) {
    throw ('MathType OMML compatibility stylesheet not found: ' + $assetPath)
  }
  $backupFile = Get-MathTypeBackupPath
  Write-MathTypeRegistryBackup $backup $backupFile
  $restoreFailed = $false
  try {
    $key.SetValue('ConvertFrom', '8', [Microsoft.Win32.RegistryValueKind]::String)
    $key.SetValue('ConvertTo', '0', [Microsoft.Win32.RegistryValueKind]::String)
    $key.SetValue('ConvertMisc', '3', [Microsoft.Win32.RegistryValueKind]::String)
    $key.SetValue('ConvertTranslator', '0', [Microsoft.Win32.RegistryValueKind]::String)
    $key.SetValue('OMML2MMLXSL_DIR', $assetDir, [Microsoft.Win32.RegistryValueKind]::String)
    $key.SetValue('OMML2MMLXSL_FILE', 'OMML2MML.XSL', [Microsoft.Win32.RegistryValueKind]::String)
    if ($ExistingOmml -gt 0) {
      'WARNING: the document already had ' + $ExistingOmml + ' Word native (OMML) equation(s); the whole-document MathType conversion will also convert those to MathType.'
    } else {
      'omml-to-mathtype: existing OMML=0; the whole-document MathType conversion will only see the OMML inserted by this run'
    }

    try { $Word.Selection.Collapse(1) } catch { }
    try { $Doc.Activate() } catch { }
    $wpid = 0
    try {
      $h = [int64]$Word.ActiveWindow.Hwnd
      if ($h -ne 0) { $wpid = [WordMathtypeProc]::GetPid([IntPtr]$h) }
    } catch { }
    if ($wpid -le 0) {
      $p = Get-Process WINWORD -ErrorAction SilentlyContinue | Sort-Object StartTime -Descending | Select-Object -First 1
      if ($p) { $wpid = [int]$p.Id }
    }
    if ($wpid -le 0) { throw 'Could not determine the Word process id for the MathType dialog helper.' }

    $helper = Join-Path $PSScriptRoot 'dialog_convert.ps1'
    if (-not (Test-Path -LiteralPath $helper)) { throw ('Dialog helper not found: ' + $helper) }
    $docDir = Split-Path -Parent (Resolve-Path -LiteralPath $Out).Path
    $logPath = Join-Path $docDir ('.wordmathtype-dialog-' + [guid]::NewGuid().ToString('N') + '.json')
    Remove-Item -LiteralPath $logPath -ErrorAction SilentlyContinue
    $argList = @(
      '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ('"' + $helper + '"'),
      '-WordPid', [string]$wpid, '-TimeoutSeconds', [string]$DialogTimeoutSeconds, '-LogPath', ('"' + $logPath + '"')
    )
    $helperProc = Start-Process -FilePath 'powershell.exe' -ArgumentList $argList -PassThru -WindowStyle Hidden
    $watchdog = Join-Path $PSScriptRoot 'watchdog_word.ps1'
    $donePath = Join-Path $docDir ('.wordmathtype-watchdog-' + [guid]::NewGuid().ToString('N') + '.done')
    Remove-Item -LiteralPath $donePath -ErrorAction SilentlyContinue
    $watchdogProc = $null
    if (Test-Path -LiteralPath $watchdog) {
      $wdArgs = @(
        '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ('"' + $watchdog + '"'),
        '-WordPid', [string]$wpid, '-TimeoutSeconds', [string]($DialogTimeoutSeconds + 120), '-DonePath', ('"' + $donePath + '"')
      )
      $watchdogProc = Start-Process -FilePath 'powershell.exe' -ArgumentList $wdArgs -PassThru -WindowStyle Hidden
    }
    Start-Sleep -Milliseconds 500
    $runError = $null
    try {
      $Word.Run('MTCommand_ConvertEqns') | Out-Null
    } catch {
      $runError = $_.Exception.Message
    }
    # Tell the watchdog that Word.Run has returned, so any remaining work is
    # no longer able to block the caller.
    try { [System.IO.File]::WriteAllText($donePath, '') } catch { }
    if ($watchdogProc) {
      $wdUntil = (Get-Date).AddSeconds(4)
      while (-not $watchdogProc.HasExited -and (Get-Date) -lt $wdUntil) {
        Start-Sleep -Milliseconds 200
      }
      if (-not $watchdogProc.HasExited) {
        try { Stop-Process -Id $watchdogProc.Id -Force -ErrorAction SilentlyContinue } catch { }
      }
    }
    Remove-Item -LiteralPath $donePath -ErrorAction SilentlyContinue
    try { $Doc.Save() } catch { }
    $waitUntil = (Get-Date).AddSeconds(20)
    while (-not $helperProc.HasExited -and (Get-Date) -lt $waitUntil) {
      Start-Sleep -Milliseconds 200
    }
    if (-not $helperProc.HasExited) {
      try { Stop-Process -Id $helperProc.Id -Force -ErrorAction SilentlyContinue } catch { }
    }
    if (Test-Path -LiteralPath $logPath) {
      try {
        $helperLog = Get-Content -LiteralPath $logPath -Raw -Encoding UTF8
        'omml-dialog-helper: ' + ($helperLog -replace '\s+', ' ')
      } catch { }
      Remove-Item -LiteralPath $logPath -ErrorAction SilentlyContinue
    }
    if ($runError) {
      throw ('MathType Convert Equations failed: ' + $runError)
    }
    $remaining = 0
    try { $remaining = [int]$Doc.OMaths.Count } catch { }
    if ($remaining -gt 0) {
      throw ('MathType Convert Equations left ' + $remaining + ' OMML equation(s) as Word native equations. Open the document in Word, run MathType > Convert Equations (from OMML, to MathType OLE), then re-run check.')
    }
    'omml-to-mathtype: completed'
  } finally {
    foreach ($n in $names) {
      $b = $backup[$n]
      try {
        if ($b.Exists) {
          $key.SetValue($n, $b.Value, $b.Kind)
        } else {
          $key.DeleteValue($n, $false)
        }
      } catch {
        $restoreFailed = $true
      }
    }
    $key.Close()
    if (-not $restoreFailed) {
      Remove-Item -LiteralPath $backupFile -ErrorAction SilentlyContinue
    } else {
      'WARNING: failed to restore MathType registry values; backup kept at ' + $backupFile
    }
  }
}

function Find-Mml2OmmlXslPath {
  $envPath = [Environment]::GetEnvironmentVariable('WORD_MATHTYPE_MML2OMML_XSL')
  if ($envPath -and (Test-Path -LiteralPath $envPath -PathType Leaf)) { return $envPath }
  $roots = @()
  $pf = [Environment]::GetEnvironmentVariable('ProgramFiles')
  $pf86 = [Environment]::GetEnvironmentVariable('ProgramFiles(x86)')
  if ($pf) { $roots += $pf }
  if ($pf86) { $roots += $pf86 }
  foreach ($root in $roots) {
    foreach ($rel in @(
      'Microsoft Office\Root\Office16\MML2OMML.XSL',
      'Microsoft Office\Office16\MML2OMML.XSL',
      'Microsoft Office\Root\Office15\MML2OMML.XSL',
      'Microsoft Office\Office15\MML2OMML.XSL',
      'Microsoft Office\Root\Office14\MML2OMML.XSL',
      'Microsoft Office\Office14\MML2OMML.XSL'
    )) {
      $p = Join-Path $root $rel
      if (Test-Path -LiteralPath $p -PathType Leaf) { return $p }
    }
  }
  return ''
}

function Get-WordInstallInfo {
  $exe = ''
  foreach ($k in @(
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe',
    'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe'
  )) {
    if (-not (Test-Path -LiteralPath $k)) { continue }
    try {
      $key = Get-Item -LiteralPath $k -ErrorAction Stop
      $value = [string]$key.GetValue('')
      if ($value) {
        $value = [Environment]::ExpandEnvironmentVariables($value.Trim('"'))
        if (Test-Path -LiteralPath $value -PathType Leaf) { $exe = $value; break }
      }
    } catch { }
  }
  if (-not $exe) {
    $roots = @()
    $pf = [Environment]::GetEnvironmentVariable('ProgramFiles')
    $pf86 = [Environment]::GetEnvironmentVariable('ProgramFiles(x86)')
    if ($pf) { $roots += $pf }
    if ($pf86) { $roots += $pf86 }
    foreach ($root in $roots) {
      foreach ($rel in @(
        'Microsoft Office\Root\Office16\WINWORD.EXE',
        'Microsoft Office\Office16\WINWORD.EXE',
        'Microsoft Office\Root\Office15\WINWORD.EXE',
        'Microsoft Office\Office15\WINWORD.EXE'
      )) {
        $p = Join-Path $root $rel
        if (Test-Path -LiteralPath $p -PathType Leaf) { $exe = $p; break }
      }
      if ($exe) { break }
    }
  }
  if (-not $exe) { return $null }
  try {
    $vi = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($exe)
    return [pscustomobject]@{ Path = $exe; FileVersion = $vi.FileVersion; Major = $vi.FileMajorPart }
  } catch {
    return $null
  }
}

function Get-WordStartupDirectories {
  $dirs = New-Object System.Collections.ArrayList
  foreach ($ver in @('16.0', '15.0', '14.0')) {
    $optKey = 'HKCU:\Software\Microsoft\Office\' + $ver + '\Word\Options'
    if (-not (Test-Path -LiteralPath $optKey)) { continue }
    try {
      $opt = Get-ItemProperty -LiteralPath $optKey -ErrorAction Stop
      foreach ($name in @('STARTUP-PATH', 'Startup-Path', 'STARTUP')) {
        $prop = $opt.PSObject.Properties[$name]
        if ($prop -and $prop.Value) {
          $p = [Environment]::ExpandEnvironmentVariables([string]$prop.Value).Trim('"')
          if ($p -and -not $dirs.Contains($p)) { [void]$dirs.Add($p) }
        }
      }
    } catch { }
  }
  if ($env:APPDATA) {
    $defaultDir = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'
    if (-not $dirs.Contains($defaultDir)) { [void]$dirs.Add($defaultDir) }
  }
  return $dirs
}

function Invoke-Preflight([string]$CjkMode, [string]$PyExe, [string]$PreScript) {
  $problems = New-Object System.Collections.ArrayList
  $info = New-Object System.Collections.ArrayList

  if (Test-Path -LiteralPath 'HKCU:\Software\Design Science\DSMT7\WordCommands') {
    [void]$info.Add('MathType 7 registry key: OK')
  } else {
    [void]$problems.Add('MathType 7 registry key not found: HKCU\Software\Design Science\DSMT7\WordCommands. Install MathType 7 and ensure its Word add-in is available.')
  }

  if ($CjkMode -eq 'omml') {
    if ($PyExe -and $PreScript -and (Test-Path -LiteralPath $PreScript)) {
      $vendor = Join-Path $PSScriptRoot 'vendor'
      $pyCheck = 'import sys; assert sys.version_info >= (3, 10), "Python 3.10+ required"; sys.path.insert(0, sys.argv[1]); import lxml.etree; import latex2mathml.converter'
      & $PyExe -c $pyCheck $vendor
      if ($LASTEXITCODE -eq 0) {
        [void]$info.Add('Python/lxml/latex2mathml: OK')
      } else {
        [void]$problems.Add('Python dependency check failed (need Python 3.10+, lxml and the bundled latex2mathml). See the Python error above.')
      }
    } else {
      [void]$problems.Add('OMML preprocessor or Python path is unavailable.')
    }
    $xsl = Find-Mml2OmmlXslPath
    if ($xsl) {
      [void]$info.Add('Office MML2OMML.XSL: OK')
    } else {
      [void]$problems.Add('Word/Office MML2OMML.XSL was not found. It is installed with Microsoft Word; set WORD_MATHTYPE_MML2OMML_XSL if Office is in a custom location.')
    }
  }

  $wordInfo = $null
  try { $wordInfo = Get-WordInstallInfo } catch { }
  if ($null -eq $wordInfo) {
    [void]$problems.Add('Microsoft Word was not found. Install Microsoft Word 2016 or later (desktop) and make sure WINWORD.EXE is registered.')
  } elseif ([int]$wordInfo.Major -lt 16) {
    [void]$problems.Add('Microsoft Word 2016 or later (major version >= 16) is required; found: ' + $wordInfo.FileVersion)
  } else {
    [void]$info.Add('Word ' + $wordInfo.FileVersion)
  }

  $startupDirs = @()
  try { $startupDirs = @(Get-WordStartupDirectories) } catch { }
  $templateFound = $false
  foreach ($dir in $startupDirs) {
    if (-not $dir) { continue }
    $templatePath = Join-Path $dir 'MathType Commands 2016.dotm'
    if (Test-Path -LiteralPath $templatePath -PathType Leaf) { $templateFound = $true; break }
  }
  if ($templateFound) {
    [void]$info.Add('MathType Commands 2016.dotm: OK')
  } elseif ($startupDirs.Count -gt 0) {
    [void]$problems.Add('MathType Commands 2016.dotm was not found in the Word STARTUP folder(s): ' + ($startupDirs -join '; '))
  } else {
    [void]$problems.Add('Could not determine the Word STARTUP folder.')
  }

  if ($problems.Count -gt 0) {
    throw ('Preflight failed:' + [Environment]::NewLine + ' - ' + (($problems | ForEach-Object { [string]$_ }) -join ([Environment]::NewLine + ' - ')))
  }
  'preflight: ' + (($info | ForEach-Object { [string]$_ }) -join '; ')
}

function Get-FullPath([string]$p) { return [System.IO.Path]::GetFullPath($p) }
function Get-Short([string]$s) {
  $t = $s -replace '\s+', ' '
  if ($t.Length -gt 80) { return $t.Substring(0, 80) }
  return $t
}

$staleBackup = Get-MathTypeBackupPath
if (Test-Path -LiteralPath $staleBackup) {
  'WARNING: found leftover MathType registry backup from an interrupted run; restoring it first: ' + $staleBackup
  Restore-MathTypeRegistryBackup $staleBackup
  Remove-Item -LiteralPath $staleBackup -Force
  'MathType registry restored from backup.'
}

if (-not (Test-Path -LiteralPath $In -PathType Leaf)) {
  throw ('input not found: ' + $In)
}
$pyExe = $null
$preScript = $null
if ($CjkMode -eq 'omml') {
  $pyExe = Resolve-Python $Python
  $preScript = Join-Path $PSScriptRoot 'cjk_omml.py'
  if (-not (Test-Path -LiteralPath $preScript)) { throw ('OMML preprocessor not found: ' + $preScript) }
}
if ($ConvertExistingOmml -and $CjkMode -ne 'omml') {
  throw '-ConvertExistingOmml requires -CjkMode omml.'
}
Invoke-Preflight -CjkMode $CjkMode -PyExe $pyExe -PreScript $preScript

if ((Get-FullPath $In) -eq (Get-FullPath $Out)) {
  throw 'refusing to overwrite input; choose a different -Out'
}
Copy-Item -LiteralPath $In -Destination $Out -Force

# Candidates: $$...$$, \[...\], \(...\), $...$ (order keeps $$ from being taken as $...$)
$pattern = '\$\$[\s\S]+?\$\$|\\\[[\s\S]+?\\\]|\\\([\s\S]+?\\\)|\$(?!\$)[^$\r\n]+?\$'
# Note: OLE objects occupy a control char in Word paragraph text; skip candidates containing control chars.
$cjkRe = '[\u2E80-\u9FFF\uF900-\uFAFF\uFF00-\uFFEF]'
$textEnvRe = '\\text\{([^{}]*)\}'

function Test-Cjk([string]$s) {
  return [regex]::IsMatch($s, $cjkRe)
}

function Test-NonAscii([string]$s) {
  return [regex]::IsMatch($s, '[^\x00-\x7F]')
}

# Common Unicode math symbols -> LaTeX commands, applied outside \text{}/\mbox{}/\hbox{} blocks.
# MathType's TeX input stores non-ASCII bytes as 8-bit chars, so literal Greek/operators garble too.
$symbolPairs = @(
  @('03B1','\alpha '), @('03B2','\beta '), @('03B3','\gamma '), @('03B4','\delta '),
  @('03B5','\epsilon '), @('03B6','\zeta '), @('03B7','\eta '), @('03B8','\theta '),
  @('03B9','\iota '), @('03BA','\kappa '), @('03BB','\lambda '), @('03BC','\mu '),
  @('03BD','\nu '), @('03BE','\xi '), @('03BF','o'), @('03C0','\pi '),
  @('03C1','\rho '), @('03C2','\varsigma '), @('03C3','\sigma '), @('03C4','\tau '),
  @('03C5','\upsilon '), @('03C6','\phi '), @('03C7','\chi '), @('03C8','\psi '),
  @('03C9','\omega '), @('0393','\Gamma '), @('0394','\Delta '), @('0398','\Theta '),
  @('039B','\Lambda '), @('039E','\Xi '), @('03A0','\Pi '), @('03A3','\Sigma '),
  @('03A5','\Upsilon '), @('03A6','\Phi '), @('03A8','\Psi '), @('03A9','\Omega '),
  @('0391','A'), @('0392','B'), @('0395','E'), @('0396','Z'), @('0397','H'), @('0399','I'),
  @('039A','K'), @('039C','M'), @('039D','N'), @('039F','O'), @('03A1','P'), @('03A4','T'), @('03A7','X'),
  @('2264','\le '), @('2265','\ge '), @('2260','\ne '), @('2248','\approx '),
  @('2261','\equiv '), @('223C','\sim '), @('221D','\propto '), @('2192','\to '),
  @('2190','\leftarrow '), @('2194','\leftrightarrow '), @('21D2','\Rightarrow '),
  @('21D0','\Leftarrow '), @('21D4','\Leftrightarrow '), @('221E','\infty '),
  @('2211','\sum '), @('220F','\prod '), @('222B','\int '), @('222C','\iint '),
  @('222D','\iiint '), @('222E','\oint '), @('2202','\partial '), @('2207','\nabla '),
  @('2208','\in '), @('2209','\notin '), @('2286','\subseteq '), @('2282','\subset '),
  @('2287','\supseteq '), @('2283','\supset '), @('222A','\cup '), @('2229','\cap '),
  @('2227','\wedge '), @('2228','\vee '), @('2295','\oplus '), @('2297','\otimes '),
  @('2299','\odot '), @('22C5','\cdot '), @('00D7','\times '), @('00F7','\div '),
  @('00B1','\pm '), @('2213','\mp '), @('2212','-'), @('00B7','\cdot '),
  @('00B0','^{\circ}'), @('2032','^{\prime}'), @('2033','^{\prime\prime}'),
  @('2205','\emptyset '), @('2200','\forall '), @('2203','\exists '),
  @('2216','\setminus '), @('2225','\parallel '), @('22A5','\perp '),
  @('2218','\circ '), @('221A','\surd '), @('2113','\ell '), @('210E','h'),
  @('211D','\mathbb{R}'), @('2115','\mathbb{N}'), @('211A','\mathbb{Q}'),
  @('2124','\mathbb{Z}'), @('2102','\mathbb{C}'), @('00B5','\mu '),
  @('00B2','^2'), @('00B3','^3'), @('00B9','^1'),
  @('2070','^0'), @('2074','^4'), @('2075','^5'), @('2076','^6'), @('2077','^7'),
  @('2078','^8'), @('2079','^9'), @('2080','_0'), @('2081','_1'), @('2082','_2'),
  @('2083','_3'), @('2084','_4'), @('2085','_5'), @('2086','_6'), @('2087','_7'),
  @('2088','_8'), @('2089','_9'),
  @('226A','\ll '), @('226B','\gg '), @('2026','\ldots '), @('00A0',' '),
  @('FF08','('), @('FF09',')'), @('FF0C',','), @('FF1B',';'), @('FF1A',':'),
  @('FF01','!'), @('FF1F','?'), @('FF0E','.'), @('FF0B','+'), @('FF1D','='),
  @('FF1C','<'), @('FF1E','>')
)
$script:unicodeMap = New-Object System.Collections.Hashtable ([System.StringComparer]::Ordinal)
foreach ($pair in $symbolPairs) {
  $script:unicodeMap[[string][char][Convert]::ToInt32($pair[0], 16)] = $pair[1]
}

function Convert-MathSymbolsRaw([string]$s) {
  $sb = New-Object System.Text.StringBuilder
  foreach ($ch in $s.ToCharArray()) {
    $key = [string]$ch
    if ($script:unicodeMap.ContainsKey($key)) { [void]$sb.Append($script:unicodeMap[$key]) } else { [void]$sb.Append($ch) }
  }
  return $sb.ToString()
}

function Convert-MathSymbols([string]$s) {
  $sb = New-Object System.Text.StringBuilder
  $ms = [regex]::Matches($s, '\\(?:text|mbox|hbox)\{[^{}]*\}')
  $pos = 0
  foreach ($m in $ms) {
    [void]$sb.Append((Convert-MathSymbolsRaw $s.Substring($pos, $m.Index - $pos)))
    [void]$sb.Append($m.Value)
    $pos = $m.Index + $m.Length
  }
  [void]$sb.Append((Convert-MathSymbolsRaw $s.Substring($pos)))
  return $sb.ToString()
}

# Reject a math fragment that would be structurally incomplete after splitting CJK out.
function Test-MathSegment([string]$core) {
  if ($core.Length -eq 0) { return $true }
  $depth = 0
  $k = 0
  while ($k -lt $core.Length) {
    $ch = $core[$k]
    if ($ch -eq '\') { $k += 2; continue }
    if ($ch -eq '{') { $depth++ }
    elseif ($ch -eq '}') {
      $depth--
      if ($depth -lt 0) { return $false }
    }
    $k++
  }
  if ($depth -ne 0) { return $false }
  $beginCount = ([regex]::Matches($core, '\\begin\{')).Count
  $endCount = ([regex]::Matches($core, '\\end\{')).Count
  if ($beginCount -ne $endCount) { return $false }
  $leftCount = ([regex]::Matches($core, '\\left(?![A-Za-z])')).Count
  $rightCount = ([regex]::Matches($core, '\\right(?![A-Za-z])')).Count
  if ($leftCount -ne $rightCount) { return $false }
  if ($core -match '^\s*[_^]') { return $false }
  if ($core -match '[_^\\]\s*$') { return $false }
  return $true
}

function Add-MathPart([System.Text.StringBuilder]$sb, [string]$part) {
  $lead = $part.Substring(0, $part.Length - $part.TrimStart().Length)
  $trail = $part.Substring($part.TrimEnd().Length)
  $core = $part.Trim()
  if (-not (Test-MathSegment $core)) { return $false }
  # A lone closing delimiter is rejected by MathType Toggle TeX; wrap with an invisible left fence.
  if ($core -match '^[)\]]+$') { $core = '\left.\right' + $core }
  if ($lead.Length -gt 0) { [void]$sb.Append($lead) }
  [void]$sb.Append('$' + $core + '$')
  if ($trail.Length -gt 0) { [void]$sb.Append($trail) }
  return $true
}

# Turn an inline LaTeX body containing \text{Chinese} into "$math$CJK$math$".
# Returns $null when the CJK cannot be split safely (nested braces, CJK outside \text).
function Split-InlineCjk([string]$inner) {
  $ms = [regex]::Matches($inner, $textEnvRe)
  $sb = New-Object System.Text.StringBuilder
  $pos = 0
  $changed = $false
  foreach ($m in $ms) {
    $content = $m.Groups[1].Value
    if (-not [regex]::IsMatch($content, $cjkRe)) { continue }
    $math = $inner.Substring($pos, $m.Index - $pos)
    if ($math.Trim().Length -gt 0) {
      if (-not (Add-MathPart $sb $math)) { return $null }
    } elseif ($math.Length -gt 0) {
      [void]$sb.Append($math)
    }
    [void]$sb.Append($content)
    $pos = $m.Index + $m.Length
    $changed = $true
  }
  if (-not $changed) { return $null }
  $rest = $inner.Substring($pos)
  if ($rest.Trim().Length -gt 0) {
    if (-not (Add-MathPart $sb $rest)) { return $null }
  } elseif ($rest.Length -gt 0) {
    [void]$sb.Append($rest)
  }
  $withoutText = [regex]::Replace($inner, $textEnvRe, '')
  if ([regex]::IsMatch($withoutText, $cjkRe)) { return $null }
  # The result must actually contain a math candidate, otherwise there is nothing to convert.
  if (-not [regex]::IsMatch($sb.ToString(), '\$|\\\[|\\\(')) { return $null }
  return $sb.ToString()
}

$grandConverted = 0
$grandSplit = 0
$grandCjkSkipped = 0
$grandUnicodeSkipped = 0
$grandNormalized = 0
$grandSkipped = 0
$grandOmmlNew = 0
$grandOmmlConverted = 0
$grandOmmlFailures = 0
$grandFailureDetails = New-Object System.Collections.ArrayList
$finalBatch = 0
$lastFinalShapes = 0
$stoppedByBatchLimit = $false

for ($batch = 1; $batch -le $MaxBatches; $batch++) {
  $finalBatch = $batch
  $preOmml = 0
  $preExistingOmml = 0
  $preFailures = 0
  if ($CjkMode -eq 'omml') {
    $docDir = Split-Path -Parent (Resolve-Path -LiteralPath $Out).Path
    $reportFile = Join-Path $docDir ('.wordmathtype-omml-' + [guid]::NewGuid().ToString('N') + '.json')
    $errFile = Join-Path $docDir ('.wordmathtype-omml-' + [guid]::NewGuid().ToString('N') + '.err')
    Remove-Item -LiteralPath $reportFile, $errFile -ErrorAction SilentlyContinue
    & $pyExe $preScript '--in' $Out '--out' $Out '--max' ([string]$MaxFormulas) '--report' $reportFile 1>$null 2>$errFile
    $code = $LASTEXITCODE
    $errText = ''
    if (Test-Path -LiteralPath $errFile) { $errText = (Get-Content -LiteralPath $errFile -Raw -Encoding UTF8) }
    if ($code -ne 0) {
      throw ('cjk_omml.py failed (exit ' + $code + '): ' + $errText)
    }
    if (-not (Test-Path -LiteralPath $reportFile)) { throw 'cjk_omml.py did not write its report.' }
    $pre = Get-Content -LiteralPath $reportFile -Raw -Encoding UTF8 | ConvertFrom-Json
    $preOmml = [int]$pre.converted
    $preExistingOmml = [int]$pre.existing_omml
    $preFailures = @($pre.failures).Count
    'batch ' + $batch + ' omml-prepass: new=' + $preOmml + ' existing=' + $preExistingOmml + ' failures=' + $preFailures
    if ($preFailures -gt 0) {
      foreach ($f in @($pre.failures)) {
        '  omml failure: ' + $f.text + ' -- ' + $f.reason
        [void]$grandFailureDetails.Add('batch ' + $batch + ': ' + $f.text + ' -- ' + $f.reason)
      }
    }
    Remove-Item -LiteralPath $reportFile, $errFile -ErrorAction SilentlyContinue
  }

  $willConvertOmml = ($preOmml -gt 0) -or ($ConvertExistingOmml -and $preExistingOmml -gt 0)
  if ($CjkMode -ne 'omml') { $willConvertOmml = $false }
  $ommlConvertedCount = 0
  if ($willConvertOmml) {
    $ommlConvertedCount = $preExistingOmml + $preOmml
    if ($ommlConvertedCount -gt $MaxFormulas) {
      throw ('the document has ' + $ommlConvertedCount + ' OMML equations to convert, which exceeds -MaxFormulas ' + $MaxFormulas + '. Convert manually or raise -MaxFormulas.')
    }
  }
  $toggleBudget = $MaxFormulas - $ommlConvertedCount

  $preWordPids = @()
  try {
    $preWordPids = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object { [int]$_.Id })
  } catch { }
  $sessionWordPid = 0
  $word = New-Object -ComObject Word.Application
  $word.Visible = $true
  $word.DisplayAlerts = 0
  $converted = 0
  $skipped = 0
  $normalized = 0
  $split = 0
  $cjkSkipped = 0
  $nonAsciiSkipped = 0
  $blacklist = @{}
  $iterations = 0
  $stopSession = $false
  $toggleDirty = $false
  try {
    $doc = $word.Documents.Open((Get-FullPath $Out))
    try {
      $sessionWordPid = [WordMathtypeProc]::GetPid([IntPtr]$word.ActiveWindow.Hwnd)
    } catch { }
    if ($sessionWordPid -le 0) {
      $newWord = Get-Process WINWORD -ErrorAction SilentlyContinue |
        Where-Object { $preWordPids -notcontains [int]$_.Id } |
        Sort-Object StartTime -Descending | Select-Object -First 1
      if ($newWord) { $sessionWordPid = [int]$newWord.Id }
    }
    $origShapes = $doc.InlineShapes.Count
    'batch ' + $batch + ' start: paragraphs=' + $doc.Paragraphs.Count + ' inlineShapes=' + $origShapes + ' cjkMode=' + $CjkMode

    if ($toggleBudget -gt 0) {
      # Walk paragraphs from the end. Once a paragraph has no actionable
      # candidates left, move to the previous paragraph and never re-read the
      # already-finished paragraphs in this batch.
      $scanIndex = $doc.Paragraphs.Count
      while ($scanIndex -ge 1 -and -not $stopSession -and $iterations -lt $MaxIterations) {
        $i = $scanIndex
        $moveOn = $false
        while (-not $moveOn -and -not $stopSession -and $iterations -lt $MaxIterations) {
          $p = $doc.Paragraphs.Item($i)
          $pr = $p.Range
          $s = [string]$pr.Text
          $chars = $null
          $ms = [regex]::Matches($s, $pattern)
          if ($ms.Count -gt 0) {
            $chars = $pr.Characters
            if ($chars.Count -ne $s.Length) {
              # Rare paragraphs (fields, tables, special marks) can have a
              # different character indexing; fall back to the old exact
              # character-by-character text for this paragraph only.
              $sb = New-Object System.Text.StringBuilder
              for ($k = 1; $k -le $chars.Count; $k++) {
                [void]$sb.Append($chars.Item($k).Text)
              }
              $s = $sb.ToString()
              $ms = [regex]::Matches($s, $pattern)
            }
          }
          if ($ms.Count -eq 0) { $moveOn = $true; break }

          $pick = $null
          for ($mi = $ms.Count - 1; $mi -ge 0; $mi--) {
            $key = "$i|" + $ms[$mi].Value
            if (-not $blacklist.ContainsKey($key)) { $pick = $ms[$mi]; break }
          }
          if ($null -eq $pick) { $moveOn = $true; break }

          $m = $pick
          $matched = $m.Value
          # Any candidate we touch can change text or produce an equation;
          # only the final save is skipped when the last checkpoint already
          # captured every change (e.g. converted count is a multiple of SaveEvery).
          $toggleDirty = $true
          $startChar = $chars.Item($m.Index + 1).Start
          $endChar = $chars.Item($m.Index + $m.Length).End
          $rng = $doc.Range($startChar, $endChar)

          if ($matched -match '[\x00-\x08\x0b\x0c\x0e-\x1f]') {
            $blacklist["$i|$matched"] = $true
            'skip P' + $i + ': candidate contains an embedded object'
            continue
          }

          # \(...\) -> $...$ (MathType Toggle TeX does not recognize \(...\))
          if ($matched.StartsWith('\(')) {
            $iterations++
            $inner = $matched.Substring(2, $matched.Length - 4)
            $rng.Text = '$' + $inner + '$'
            $normalized++
            'normalize P' + $i + ': \(...\) -> $...$'
            continue
          }

          # Map common Unicode math symbols (outside \text{...}) to LaTeX commands.
          $mapped = Convert-MathSymbols $matched
          if ($mapped -ne $matched) {
            $iterations++
            $rng.Text = $mapped
            $normalized++
            'normalize P' + $i + ': unicode symbols -> LaTeX'
            continue
          }

          # CJK guard: MathType Toggle TeX stores non-ASCII bytes as 8-bit Text chars -> gibberish.
          if (Test-Cjk $matched) {
            $isDisplay = $matched.StartsWith('\[') -or $matched.StartsWith('$$')
            if ($CjkMode -eq 'skip' -or $isDisplay) {
              $blacklist["$i|$matched"] = $true
              $cjkSkipped++
              'cjk-skip P' + $i + ': ' + (Get-Short $matched)
              continue
            }
            $inner = $matched.Substring(1, $matched.Length - 2)
            $replacement = Split-InlineCjk $inner
            if ($null -eq $replacement) {
              $blacklist["$i|$matched"] = $true
              $cjkSkipped++
              'cjk-skip P' + $i + ': cannot split CJK safely'
              continue
            }
            $iterations++
            $rng.Text = $replacement
            $split++
            'split P' + $i + ': CJK text extracted as plain Word text'
            continue
          }

          # Any remaining non-ASCII (unmapped symbols, CJK outside \text, etc.) stays as text:
          # MathType's TeX input stores non-ASCII bytes as 8-bit chars and renders garbage.
          if (Test-NonAscii $matched) {
            $blacklist["$i|$matched"] = $true
            $nonAsciiSkipped++
            'unicode-skip P' + $i + ': ' + (Get-Short $matched)
            continue
          }

          # $$...$$ -> \[...\] (use the verified display path)
          if ($matched.StartsWith('$$')) {
            $iterations++
            $inner = $matched.Substring(2, $matched.Length - 4)
            $rng.Text = '\[' + $inner + '\]'
            $normalized++
            'normalize P' + $i + ': $$...$$ -> \[...\]'
            continue
          }

          # MathType mishandles aligned; change to align
          $fixed = $matched -replace '\\begin\{aligned\}', '\begin{align}' -replace '\\end\{aligned\}', '\end{align}'
          if ($fixed -ne $matched) {
            $iterations++
            $rng.Text = $fixed
            $normalized++
            'normalize P' + $i + ': aligned -> align'
            continue
          }

          $rng.Select()
          $before = $doc.InlineShapes.Count
          'try P' + $i + ' [' + (Get-Short $matched) + ']'
          $iterations++
          try {
            $word.Run('MTCommand_TeXToggle')
          } catch {
            throw ('MathType macro MTCommand_TeXToggle is unavailable. Ensure Word has the MathType add-in loaded (Alt+\\ works) and try again. ' + $_.Exception.Message)
          }
          $after = $doc.InlineShapes.Count
          if ($after -eq $before) {
            # Word.Run is normally synchronous; keep a short bounded poll for
            # slower MathType/Word states without a fixed 250 ms delay on every
            # successful conversion.
            $waitUntil = (Get-Date).AddMilliseconds(500)
            while ($after -eq $before -and (Get-Date) -lt $waitUntil) {
              Start-Sleep -Milliseconds 25
              $after = $doc.InlineShapes.Count
            }
          }
          if ($after -gt $before) {
            $converted++
            '  ok shapes ' + $before + ' -> ' + $after
            if (($converted % $SaveEvery) -eq 0) {
              try { $doc.Save(); $toggleDirty = $false } catch { }
              '  checkpoint save at converted=' + $converted
            }
            if ($converted -ge $toggleBudget) { $stopSession = $true }
            continue
          } else {
            $skipped++
            $blacklist["$i|$matched"] = $true
            '  no change (shapes ' + $before + ' -> ' + $after + '); blacklisted'
            if ($after -lt $before) { '  WARNING: the toggle converted an existing equation back to TeX text.' }
            continue
          }
        }
        if ($moveOn) { $scanIndex-- }
      }
    }

  if ($willConvertOmml) {
    $doc.Save()
    Invoke-OmmlToMathtype $word $doc $preExistingOmml
  }
  if ($willConvertOmml -or $toggleDirty) {
    $doc.Save()
  }
    $finalShapes = $doc.InlineShapes.Count
    $finalOmml = $doc.OMaths.Count
    $sessionWork = $converted + $ommlConvertedCount
    $needNextBatch = $false
    $hasRemainingCandidates = $false
    if (-not $SingleBatch -and $sessionWork -ge $MaxFormulas -and $batch -lt $MaxBatches) {
      # A full batch needs a cheap peek before paying for another Word
      # instance. Range.Text scanning is fast and avoids an empty last batch.
      $hasRemainingCandidates = $false
      for ($pi = $doc.Paragraphs.Count; $pi -ge 1; $pi--) {
        $ptext = [string]$doc.Paragraphs.Item($pi).Range.Text
        if ([regex]::IsMatch($ptext, $pattern)) { $hasRemainingCandidates = $true; break }
      }
      $needNextBatch = $hasRemainingCandidates
    }
    $doc.Close()

    'batch ' + $batch + ': converted=' + $converted + ' split=' + $split + ' cjkSkipped=' + $cjkSkipped + ' unicodeSkipped=' + $nonAsciiSkipped + ' normalized=' + $normalized + ' skipped=' + $skipped + ' ommlNew=' + $preOmml + ' ommlConverted=' + $ommlConvertedCount + ' ommlFailures=' + $preFailures + ' inlineShapes ' + $origShapes + ' -> ' + $finalShapes
    if ($finalOmml -gt 0) {
      'WARNING: ' + $finalOmml + ' OMML equation(s) remain as Word native equations. Use -ConvertExistingOmml if they are from an interrupted run.'
    }
    if ($iterations -ge $MaxIterations) { 'WARNING: reached MaxIterations; some candidates may remain.' }
  } finally {
    try { $word.Quit() } catch { }
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null } catch { }
  }

  # Word sometimes lingers for a few seconds after Quit().  Wait for it to
  # actually exit only before starting another batch. The last batch can
  # return immediately and let Word finish exiting in the background.
  if ($needNextBatch -and $sessionWordPid -gt 0) {
    $exitDeadline = (Get-Date).AddSeconds($WordExitTimeoutSeconds)
    while ($true) {
      $proc = Get-Process -Id $sessionWordPid -ErrorAction SilentlyContinue
      if (-not $proc) { break }
      if ((Get-Date) -ge $exitDeadline) { break }
      Start-Sleep -Milliseconds 300
    }
    $proc = Get-Process -Id $sessionWordPid -ErrorAction SilentlyContinue
    if ($proc) {
      if ($preWordPids -notcontains $sessionWordPid) {
        try {
          Stop-Process -Id $sessionWordPid -Force -ErrorAction Stop
          'WARNING: Word process ' + $sessionWordPid + ' did not exit within ' + $WordExitTimeoutSeconds + ' seconds; terminated before the next batch.'
        } catch {
          'WARNING: failed to terminate Word process ' + $sessionWordPid + ': ' + $_.Exception.Message
        }
      } else {
        'WARNING: Word process ' + $sessionWordPid + ' was already running before this batch; not terminating it.'
      }
    }
  }

  $grandConverted += $converted
  $grandSplit += $split
  $grandCjkSkipped += $cjkSkipped
  $grandUnicodeSkipped += $nonAsciiSkipped
  $grandNormalized += $normalized
  $grandSkipped += $skipped
  $grandOmmlNew += $preOmml
  $grandOmmlConverted += $ommlConvertedCount
  $grandOmmlFailures += $preFailures
  $lastFinalShapes = $finalShapes

  if (-not $SingleBatch -and $sessionWork -ge $MaxFormulas -and $batch -ge $MaxBatches) { $stoppedByBatchLimit = $true }
  if ($SingleBatch) { break }
  if (-not $needNextBatch) { break }
}

'finished: batches=' + $finalBatch + ' totalConverted=' + $grandConverted + ' totalSplit=' + $grandSplit + ' totalCjkSkipped=' + $grandCjkSkipped + ' totalUnicodeSkipped=' + $grandUnicodeSkipped + ' totalNormalized=' + $grandNormalized + ' totalSkipped=' + $grandSkipped + ' totalOmmlNew=' + $grandOmmlNew + ' totalOmmlConverted=' + $grandOmmlConverted + ' totalOmmlFailures=' + $grandOmmlFailures + ' finalInlineShapes=' + $lastFinalShapes
if ($SingleBatch) { 'SingleBatch set; stopped after one batch.' }
if ($stoppedByBatchLimit) { 'WARNING: reached MaxBatches; some candidates may remain; rerun with a higher -MaxBatches.' }
if ($grandOmmlFailures -gt 0) {
  $detailText = (@($grandFailureDetails | Select-Object -First 10)) -join '; '
  throw ('OMML preprocessing failed for ' + $grandOmmlFailures + ' candidate(s). Those candidates were left in the document (or handled by the fallback path); fix their LaTeX and rerun. Details: ' + $detailText)
}

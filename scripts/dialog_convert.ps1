param(
  [Parameter(Mandatory = $true)][int]$WordPid,
  [int]$TimeoutSeconds = 600,
  [string]$LogPath = ''
)
$ErrorActionPreference = 'Stop'

Add-Type @'
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;

public class MTDialog {
  public delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr lParam);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder sb, int max);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder sb, int max);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint flags, uint dx, uint dy, uint data, UIntPtr extra);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr l);

  public struct RECT { public int Left, Top, Right, Bottom; }

  public class WinInfo {
    public long Handle;
    public string Class;
    public string Title;
    public bool Visible;
    public int Left, Top, Right, Bottom;
    public int Width { get { return Right - Left; } }
    public int Height { get { return Bottom - Top; } }
  }

  public static List<WinInfo> EnumTop(uint pid) {
    var list = new List<WinInfo>();
    EnumWindows((h, l) => {
      uint p; GetWindowThreadProcessId(h, out p);
      if (p != pid) return true;
      var t = new StringBuilder(512); GetWindowText(h, t, 512);
      var c = new StringBuilder(128); GetClassName(h, c, 128);
      RECT r; GetWindowRect(h, out r);
      var wi = new WinInfo();
      wi.Handle = h.ToInt64();
      wi.Class = c.ToString();
      wi.Title = t.ToString();
      wi.Visible = IsWindowVisible(h);
      wi.Left = r.Left; wi.Top = r.Top; wi.Right = r.Right; wi.Bottom = r.Bottom;
      list.Add(wi);
      return true;
    }, IntPtr.Zero);
    return list;
  }

  public static string ChildText(long handle) {
    IntPtr h = new IntPtr(handle);
    var texts = new List<string>();
    EnumChildWindows(h, (ch, l) => {
      var t = new StringBuilder(2048); GetWindowText(ch, t, 2048);
      if (t.Length > 0) texts.Add(t.ToString());
      return true;
    }, IntPtr.Zero);
    return string.Join(" / ", texts.ToArray());
  }

  public static void Enter(long handle) {
    IntPtr h = new IntPtr(handle);
    PostMessage(h, 0x0100, new IntPtr(0x0D), IntPtr.Zero);
    Thread.Sleep(80);
    PostMessage(h, 0x0101, new IntPtr(0x0D), IntPtr.Zero);
  }

  public static void MoveTop(long handle, int x, int y) {
    // HWND_TOPMOST = -1; SWP_NOSIZE = 0x0001, SWP_SHOWWINDOW = 0x0040
    SetWindowPos(new IntPtr(handle), new IntPtr(-1), x, y, 0, 0, 0x0001 | 0x0040);
  }

  public static void ClickRel(long handle, double fx, double fy) {
    RECT r; GetWindowRect(new IntPtr(handle), out r);
    int w = r.Right - r.Left, h = r.Bottom - r.Top;
    int x = r.Left + (int)Math.Round(w * fx);
    int y = r.Top + (int)Math.Round(h * fy);
    SetCursorPos(x, y);
    Thread.Sleep(200);
    mouse_event(0x0002, 0, 0, 0, UIntPtr.Zero);
    Thread.Sleep(80);
    mouse_event(0x0004, 0, 0, 0, UIntPtr.Zero);
  }
}
'@

# Build the localized dialog titles without putting non-ASCII source in this file
# (PowerShell 5.1 can misread UTF-8 files with a BOM-less codepage).
$titleCn = ([string]([char]0x8F6C)) + ([string]([char]0x6362)) + ([string]([char]0x516C)) + ([string]([char]0x5F0F))
$titleCnPrefix = ([string]([char]0x8F6C)) + ([string]([char]0x6362))
$titleCnError = $titleCnPrefix + ([string]([char]0x9519)) + ([string]([char]0x8BEF))
$titleEn = 'Convert Equations'
$pidU = [uint32]$WordPid
$titleList = @($titleCn, $titleEn)

$deadline = (Get-Date).AddSeconds($TimeoutSeconds)
$formSeen = $false
$clicked = $false
$lastClick = [datetime]::MinValue
$lastForm = [datetime]::MinValue
$clickCount = 0
$messages = New-Object System.Collections.ArrayList
$quietSince = Get-Date
$finished = $false
$sawMessage = $false

while ((Get-Date) -lt $deadline) {
  $wins = [MTDialog]::EnumTop($pidU)
  $visible = @($wins | Where-Object { $_.Visible })

  # Message boxes (stats, conversion errors, settings errors).  Before the
  # form is clicked, match known titles; after clicking, any #32770 of this
  # Word process is part of the conversion and should be dismissed.
  $boxes = @($visible | Where-Object {
    $_.Class -eq '#32770' -and (
      $clicked -or
      $titleList -contains $_.Title -or
      $_.Title -eq $titleCnError -or
      $_.Title -like '*Convert*' -or
      $_.Title -like '*MathType*' -or
      $_.Title -like ('*' + $titleCnPrefix + '*')
    )
  })
  foreach ($b in $boxes) {
    $txt = [MTDialog]::ChildText([long]$b.Handle)
    if ($txt) { [void]$messages.Add($txt) }
    [MTDialog]::Enter([long]$b.Handle)
    $sawMessage = $true
    $quietSince = Get-Date
    Start-Sleep -Milliseconds 300
  }

  $forms = @($visible | Where-Object {
    $_.Class -eq 'ThunderDFrame' -and
    ($titleList -contains $_.Title -or ($_.Width -ge 500 -and $_.Height -ge 150))
  })
  if ($forms.Count -gt 0) {
    $formSeen = $true
    $lastForm = Get-Date
    $f = $forms[0]
    if (-not $clicked -or ((Get-Date) - $lastClick).TotalSeconds -gt 20) {
      # The form is a fixed VBA UserForm. Put it at a known place, make it
      # topmost, then click its Convert button (about 92% width, 20% height).
      [MTDialog]::MoveTop([long]$f.Handle, 150, 80)
      Start-Sleep -Milliseconds 500
      [MTDialog]::ClickRel([long]$f.Handle, 0.92, 0.20)
      $clicked = $true
      $lastClick = Get-Date
      $clickCount++
      Start-Sleep -Milliseconds 700
    }
    # If the form is still there after 75 seconds, try Cancel and leave.
    if ($clickCount -ge 2 -and ((Get-Date) - $lastClick).TotalSeconds -gt 30) {
      [MTDialog]::ClickRel([long]$f.Handle, 0.92, 0.33)
      Start-Sleep -Milliseconds 500
      break
    }
  } elseif ($clicked -and $boxes.Count -eq 0) {
    # The form vanished; the conversion may still be running (large documents
    # can take minutes). Wait for its statistics/error box until the overall
    # timeout; the main process stops this helper after Word.Run returns.
    if ($sawMessage -and ((Get-Date) - $quietSince).TotalSeconds -ge 2) {
      $finished = $true
      break
    }
  }
  Start-Sleep -Milliseconds 250
}

if (-not $finished) {
  # Last resort: close the MathType form with its Cancel button so that
  # Word.Application.Run returns instead of leaving the caller blocked.
  $wins = [MTDialog]::EnumTop($pidU)
  $left = @($wins | Where-Object {
    $_.Visible -and $_.Class -eq 'ThunderDFrame' -and $_.Width -ge 500 -and $_.Height -ge 150
  })
  if ($left.Count -gt 0) {
    [MTDialog]::ClickRel([long]$left[0].Handle, 0.92, 0.33)
    Start-Sleep -Milliseconds 500
  }
}

$data = [ordered]@{
  word_pid = $WordPid
  form_seen = $formSeen
  clicked = $clicked
  click_count = $clickCount
  finished = $finished
  timed_out = [bool]($finished -eq $false)
  saw_message = $sawMessage
  messages = @($messages)
}
$json = $data | ConvertTo-Json -Depth 5
if ($LogPath) {
  try { $json | Set-Content -LiteralPath $LogPath -Encoding UTF8 -ErrorAction Stop } catch {}
}
$json

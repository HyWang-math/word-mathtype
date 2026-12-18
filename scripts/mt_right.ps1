# Desktop Word + MathType 7. Input is a disposable copy only. No global keyboard events.
param([Parameter(Mandatory=$true)][string]$CopyPath,[Parameter(Mandatory=$true)][string]$Plan)
$ErrorActionPreference = 'Stop'
$path = (Resolve-Path -LiteralPath $CopyPath).Path
$spec = Get-Content -LiteralPath $Plan -Raw -Encoding UTF8 | ConvertFrom-Json
if ([IO.Path]::GetExtension($path) -ne '.docx' -or (Get-FileHash -Algorithm SHA256 -LiteralPath $path).Hash -ne $spec.sha) {throw 'wrong copy'}
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class MtRightOwner {
 [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hwnd,out uint pid);
 public static uint Get(int hwnd) {uint p;GetWindowThreadProcessId(new IntPtr(hwnd),out p);return p;}
}
'@
$prior = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$word = New-Object -ComObject Word.Application
$doc=$null
$owned=$false
function Assert-MtJob {
    if ($word.Documents.Count -ne 1 -or $word.ActiveDocument.FullName -ne $path -or
        [MtRightOwner]::Get($word.ActiveWindow.Hwnd) -ne $ownerPid) { throw 'Word instance or active document changed' }
}
try {
    if ($word.Documents.Count -ne 0) {throw 'Word did not create an isolated instance'}
    $word.AutomationSecurity=3
    $doc=$word.Documents.Open($path,$false,$false,$false)
    $ownerPid=[MtRightOwner]::Get($doc.ActiveWindow.Hwnd)
    if ($ownerPid -le 0 -or $prior -contains $ownerPid) {throw 'Unconfirmed Word instance'}
    $owned=$true
    if ($doc.ReadOnly -or $doc.TrackRevisions -or $doc.ProtectionType -ne -1) {throw 'Read-only, protected or tracked document'}
    $word.Visible=$true
    $doc.Activate()
    Assert-MtJob
    $ole=@()
    foreach($item in $doc.InlineShapes){
        if ($item.Type -eq 1 -and $item.OLEFormat.ProgID -eq 'Equation.DSMT4') { $ole += $item }
    }
    if ($ole.Count -ne [int]$spec.count) { throw 'Word and XML have different object counts' }
    foreach ($job in $spec.jobs) {
        Assert-MtJob
        $eq=$ole[[int]$job.index]
        $range=$eq.Range
        if ($range.Information(12) -or $range.StoryType -ne 1) {throw 'Not a body display equation'}
        $paragraph=$range.Paragraphs.Item(1)
        $pr=$paragraph.Range
        $only=([string]$pr.Text).Trim([char[]]@(1,9,13,32,160,12288))
        if ($pr.InlineShapes.Count -ne 1 -or $only.Length -ne 0) {throw 'Target is not an unnumbered single display'}
        if ($paragraph.Style.NameLocal -ne 'MTDisplayEquation') {throw 'Display style changed'}
        # Re-applying a paragraph style can erase the OLE object's vertical offset.
        $baseline=$range.Font.Position
        $section=$pr.Sections.Item(1).PageSetup
        if ($section.TextColumns.Count -ne 1) {throw 'Multicolumn target needs manual numbering'}
        $width=$section.PageWidth-$section.LeftMargin-$section.RightMargin
        if ($section.GutterPos -ne 1) {$width-=$section.Gutter}
        if ($width -lt 100) { throw 'Invalid printable width' }
        $fmt=$paragraph.Format
        $fmt.Alignment=0
        $fmt.FirstLineIndent=0
        $fmt.LeftIndent=0
        $fmt.RightIndent=0
        $fmt.TabStops.ClearAll()
        [void]$fmt.TabStops.Add([single]($width/2),1,0)
        [void]$fmt.TabStops.Add([single]$width,2,0)
        $before=[string]$paragraph.Range.Text
        $idx=$before.IndexOf([char]1)
        if ($idx -lt 0) {throw 'Missing inline object'}
        if (-not $before.Substring(0,$idx).Contains([char]9)) {
            $r=$doc.Range($paragraph.Range.Start,$paragraph.Range.Start)
            $r.InsertAfter([string][char]9)
        }
        $pr=$eq.Range.Paragraphs.Item(1).Range
        $r=$doc.Range($pr.End-1,$pr.End-1)
        if (-not $before.Substring($idx+1).Contains([char]9)) {
            $r.InsertAfter([string][char]9)
        }
        $r.Collapse(0)
        $r.Select()
        Assert-MtJob
        $word.Run('MathTypeCommands.UILib.MTCommand_InsertEqnNum') | Out-Null
        Assert-MtJob
        if ($eq.Range.Font.Position -ne $baseline) { $eq.Range.Font.Position=$baseline }
        $codes=@($eq.Range.Paragraphs.Item(1).Range.Fields | ForEach-Object {$_.Code.Text})
        if (-not ($codes -match 'MTPlaceRef')) {throw 'MathType number missing after insertion'}
    }
    Assert-MtJob
    $doc.Range(0,0).Select()
    $word.Run('MathTypeCommands.UILib.MTCommand_UpdateEqns') | Out-Null
    Assert-MtJob
    $doc.Save()
    if (-not $doc.Saved) {throw 'Word did not confirm save'}
    Write-Output 'MTRIGHT_OK'
} finally {
    if ($null -ne $doc -and $doc.FullName -eq $path) {$doc.Close(0)}
    if ($owned -and $word.Documents.Count -eq 0) {$word.Quit(0)}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}

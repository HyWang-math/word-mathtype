# Interactive: start a new right-numbered equation. Only the user's explicitly
# requested empty body paragraph in a new DOCX copy. Word owns the open copy.
param(
    [Parameter(Mandatory=$true)][string]$InputDoc,
    [Parameter(Mandatory=$true)][string]$OutputDoc,
    [Parameter(Mandatory=$true)][ValidateRange(1,2147483647)][int]$Paragraph
)
$ErrorActionPreference='Stop'
$original=(Resolve-Path -LiteralPath $InputDoc).Path
$dest=$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDoc)
if ([IO.Path]::GetExtension($original) -ne '.docx' -or [IO.Path]::GetExtension($dest) -ne '.docx') {throw 'Use plain .docx only'}
[IO.File]::Copy($original,$dest,$false)
$app=New-Object -ComObject Word.Application
if ($app.Documents.Count -ne 0) {throw 'Expected an isolated Word instance'}
$doc=$null
$delegated=$false
try {
    $app.AutomationSecurity=3
    $doc=$app.Documents.Open($dest,$false,$false,$false)
    if ($doc.ReadOnly -or $doc.TrackRevisions -or $doc.ProtectionType -ne -1) {throw 'Protected or tracked document'}
    $r=$doc.Paragraphs.Item($Paragraph).Range
    if ($r.StoryType -ne 1 -or $r.Information(12) -or $r.Fields.Count -or $r.Bookmarks.Count -or
        $r.Comments.Count -or $r.Revisions.Count -or $r.InlineShapes.Count -or $r.OMaths.Count -or
        $r.ContentControls.Count -or ([string]$r.Text -ne [string][char]13)) {
        throw 'Choose a completely empty body paragraph'
    }
    $app.Visible=$true
    $doc.Activate()
    $r.Collapse(1)
    $r.Select()
    if ($app.ActiveDocument.FullName -ne $dest -or $app.Documents.Count -ne 1) {throw 'Active document changed'}
    $delegated=$true
    $app.Run('MathTypeCommands.UILib.MTCommand_InsertRightNumberedDispEqn')|Out-Null
    Write-Output 'Interactive command returned. Review the equation and save the copy in Word.'
} finally {
    if (-not $delegated) {
        if ($null -ne $doc -and $doc.FullName -eq $dest) { $doc.Close(0) }
        if ($app.Documents.Count -eq 0) { $app.Quit(0) }
    }
}

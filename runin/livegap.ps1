# livegap.ps1 : does a gap change show in an already laid-out document? Hidden Word with the registered add-in
# (ftnlay.dll loaded by it, gap off). Then, like the pane: send a new gap to the DLL (FtnLayRemote via call.py =
# what FootnoteLayoutFix.Apply does) and switch the section's footnote LayoutColumns away and back
# (= FootnoteLayoutViewModel.RefreshActiveDocument). Reads footnote x over COM before/after, with no text edit.
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$dll = 'C:\Users\Public\Documents\KleiKodeshProject\KleiKodeshVsto\bin\Debug\ftnlay.dll'
Write-Host "starting hidden Word..."
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  Start-Sleep 3
  $d = $w.Documents.Add()
  for ($i = 1; $i -le 12; $i++) {
    $d.Content.InsertParagraphAfter(); $d.Paragraphs.Last.Range.InsertAfter("Line $i."); $e = $d.Content.End - 1
    $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i short."
  }
  $d.Sections(1).Range.FootnoteOptions.LayoutColumns = 2; $d.Repaginate()
  function Xs { (@(foreach ($k in 1..12) { $d.Footnotes.Item($k).Range.Information(5) }) | Sort-Object -Unique) -join ' / ' }
  Write-Host "Word gap          x: $(Xs)"
  foreach ($g in 0, 1440) {
    python -I (Join-Path $PSScriptRoot 'call.py') $wpid $dll FtnLayRemote ($g + 1) | Out-Null
    Write-Host "gap=$g, no redraw  x: $(Xs)"
    $fo = $d.Sections(1).Range.FootnoteOptions; $c = $fo.LayoutColumns; $fo.LayoutColumns = 1; $fo.LayoutColumns = $c; $d.Repaginate()
    Write-Host "gap=$g, redrawn   x: $(Xs)"
  }
} finally { Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "stopped Word $wpid" }

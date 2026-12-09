# gaptest.ps1 : hidden Word, 2 and 3 footnote columns; inject ftnlay.dll, set gaps, read footnote x positions over COM.
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s = $PSScriptRoot; $dll = "$s\ftnlay.dll"
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  $d = $w.Documents.Add()
  for ($i = 1; $i -le 12; $i++) {
    $d.Content.InsertParagraphAfter(); $d.Paragraphs.Last.Range.InsertAfter("Line $i."); $e = $d.Content.End - 1
    $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note $i short."
  }
  function Show($t) {
    $d.Sections(1).PageSetup.LeftMargin = $d.Sections(1).PageSetup.LeftMargin   # touch
    $d.Content.InsertAfter(" "); $d.Repaginate()
    $xs = @(); foreach ($k in 1..12) { $xs += $d.Footnotes.Item($k).Range.Information(5) }
    Write-Host ("{0,-22} x: {1}" -f $t, (($xs | Sort-Object -Unique) -join ' / '))
  }
  foreach ($c in 2, 3) {
    $d.Sections(1).Range.FootnoteOptions.LayoutColumns = $c
    python -I "$s\call.py" $wpid $dll FtnLayRemote 0 | Out-Null
    Show "cols=$c Word gap"
    foreach ($g in 0, 1440, 288) {
      python -I "$s\call.py" $wpid $dll FtnLayRemote ($g + 1) | Write-Host
      Show "cols=$c gap=$g twips"
    }
  }
} finally { Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "stopped Word $wpid" }

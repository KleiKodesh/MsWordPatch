# hidepm.ps1 : does hiding a footnote's final paragraph mark make Word run the next footnote on the same line?
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  $d = $w.Documents.Add()
  for ($i = 1; $i -le 6; $i++) {
    $d.Content.InsertParagraphAfter(); $d.Paragraphs.Last.Range.InsertAfter("Line $i."); $e = $d.Content.End - 1
    $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note $i."
  }
  $d.Repaginate()
  function Show($t) { Write-Host "-- $t"; foreach ($k in 1..6) { $r = $d.Footnotes.Item($k).Range; Write-Host ("note {0} x={1} y={2}" -f $k, $r.Information(5), $r.Information(6)) } }
  Show "normal"
  $fs = $d.StoryRanges.Item(2)   # wdFootnotesStory
  Write-Host "footnote story chars:" $fs.Characters.Count
  foreach ($k in 1..5) { $r = $d.Footnotes.Item($k).Range; $pm = $d.StoryRanges.Item(2).Duplicate; $pm.SetRange($r.End, $r.End + 1); Write-Host ("note {0} char after = {1}" -f $k, [int][char]$pm.Text); $pm.Font.Hidden = $true }
  $w.ActiveWindow.View.ShowHiddenText = $false; $w.ActiveWindow.View.ShowAll = $false
  $d.Repaginate()
  Show "paragraph marks hidden"
} finally { Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "stopped Word $wpid" }

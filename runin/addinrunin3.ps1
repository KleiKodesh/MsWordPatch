# addinrunin3.ps1 : run-in by the trial-aware DLL (all final marks hidden once, no add-in page logic, no variable).
# pane's switch (document variable + every footnote mark but the last hidden); then the add-in's timer keeps the page
# starts. Each check exports a PDF and verifies: every "NoteK" appears once, on its reference's page; notes of one
# page form one paragraph (except where a footnote has 2 paragraphs).
param([int]$Notes = 30, [int]$Words = 40)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$out = Join-Path $PSScriptRoot 'pdfout'; New-Item -ItemType Directory -Force $out | Out-Null
$script:n = 0
function Wait-Ticks { Start-Sleep -Milliseconds 3500 }
function Check($d, $label) {
  $script:n++
  $pdf = Join-Path $out "dll-$($script:n).pdf"; Remove-Item $pdf -ErrorAction SilentlyContinue
  $d.SaveAs2([string]$pdf, 17)
  $lines = @(python "$PSScriptRoot\..\hook\pdftext.py" $pdf)
  $txt = @{}; foreach ($l in $lines) { if ($l -match '^p(\d+): (.*)$') { $txt[[int]$matches[1]] += ' ' + $matches[2] } }
  $nf = $d.Footnotes.Count; $bad = @(); $paras = @{}
  for ($k = 1; $k -le $nf; $k++) {
    $rp = $d.Footnotes.Item($k).Reference.Information(3); $lab = ($d.Footnotes.Item($k).Range.Text -split ' ')[0]
    $where = @($txt.Keys | Where-Object { ([regex]::Matches($txt[$_], "$lab(?!\w)")).Count -gt 0 })
    $cnt = ($txt.Values | ForEach-Object { ([regex]::Matches($_, "$lab(?!\w)")).Count } | Measure-Object -Sum).Sum
    if ($cnt -ne 1) { $bad += "$lab x$cnt" }
    elseif ($where[0] -ne $rp) {
      # a footnote may continue onto the next page; it must start on its reference's page
      $bad += "$lab on p$($where[0]) ref p$rp"
    }
  }
  $starts = @($lines | Where-Object { $_ -match '^p\d+: \d+ ?Note\d' }).Count   # lines that begin with a footnote number
  Write-Host ("  {0,-34} notes {1}, pages {2}, paragraph starts {3}, problems: {4}" -f $label, $nf, $d.ComputeStatistics(2), $starts, $(if ($bad) { $bad -join ', ' } else { 'none' }))
}
Write-Host "starting hidden Word..."
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  Start-Sleep 3
  $d = $w.Documents.Add()
  $d.Content.Text = "Start."
  for ($i = 1; $i -le $Notes; $i++) {
    $d.Content.InsertParagraphAfter(); $d.Paragraphs.Last.Range.InsertAfter("Line $i."); $e = $d.Content.End - 1
    $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i " + ((1..$Words | ForEach-Object { "w$_" }) -join ' ') + "."
  }
  $w.ActiveWindow.View.ShowAll = $false; $w.ActiveWindow.View.ShowHiddenText = $false
  # the pane's switch: variable + marks (one undo step)
  $w.UndoRecord.StartCustomRecord('Run-in footnotes')
  # no variable: the add-in leaves the marks alone; the DLL decides
  $nf = $d.Footnotes.Count; for ($k = 1; $k -le $nf; $k++) { $e = $d.Footnotes.Item($k).Range.End; $m = $d.StoryRanges.Item(2); $m.SetRange($e, $e + 1); $m.Font.Hidden = 1 }
  $w.UndoRecord.EndCustomRecord()
  Wait-Ticks; Check $d 'switched on'
  if ($env:RUNIN_QUICK) { return }
  # live edit: 6 lines inserted at the top move references to later pages (no save)
  $r = $d.Paragraphs.Item(1).Range; for ($i = 1; $i -le 6; $i++) { $r.InsertParagraphBefore() }
  Wait-Ticks; Check $d 'after 6 lines inserted at top'
  # Undo of the user's own typing
  $p2 = $d.Paragraphs.Item(8).Range; $p2.InsertBefore('Typed. '); Wait-Ticks
  $d.Undo(1) | Out-Null; Write-Host "  undo removes typing: $(-not $d.Paragraphs.Item(8).Range.Text.StartsWith('Typed'))"
  # delete the 6 lines again
  for ($i = 1; $i -le 6; $i++) { $d.Paragraphs.Item(1).Range.Delete() | Out-Null }
  Wait-Ticks; Check $d 'after deleting them'
  # new footnote in the middle
  $pm = $d.Paragraphs.Item(6).Range; $e = $pm.End - 1; $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "NoteNew inserted."
  Wait-Ticks; Check $d 'new footnote inserted'
  # a footnote with 2 paragraphs
  $f3 = $d.Footnotes.Item(3).Range; $f3.InsertAfter(' second-para-start'); $x = $d.Footnotes.Item(3).Range; $x.SetRange($x.End - 18, $x.End - 18); $x.InsertParagraphAfter()
  Wait-Ticks; Check $d 'footnote 3 has 2 paragraphs'
  # a long footnote that must continue onto the next page
  $d.Footnotes.Item(9).Range.InsertAfter(' ' + ((1..700 | ForEach-Object { "long$_" }) -join ' '))
  Wait-Ticks; Check $d 'footnote 9 very long'
  $w.ActiveWindow.View.ShowAll = $true; Wait-Ticks; Check $d 'with ShowAll on'
} finally { Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "stopped Word $wpid" }

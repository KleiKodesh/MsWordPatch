# addinbutton.ps1 : the pane's "Update run-in" button, end-to-end through the registered add-in (hidden Word).
# Turns run-in on as the pane does, edits so references move to other pages, then calls the button's command
# (COMAddIns('KleiKodesh').Object.UpdateRunIn). Checks the same-page rule on the marks before/after, and that
# each joined note ends with a gap (its last character widened), and the update is one Undo step that leaves the user's typing alone.
param([int]$Notes = 30, [int]$Words = 40, [string]$Out = $env:TEMP)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
function Marks($d) {
  $n = $d.Footnotes.Count; $res = @()
  for ($i = 1; $i -le $n; $i++) {
    $e = $d.Footnotes.Item($i).Range.End; $m = $d.StoryRanges.Item(2); $m.SetRange($e, $e + 1)
    $c = $d.StoryRanges.Item(2); $c.SetRange($e - 1, $e)
    $res += [pscustomobject]@{ page = $d.Footnotes.Item($i).Reference.Information(3); hidden = [int]($m.Font.Hidden -ne 0); sep = [int]($c.Font.Spacing -gt 0) }
  }
  $res
}
function Check($d, $label) {
  # wrong join = joined across a page (note printed on the wrong page): a failure.
  # left apart = same page but not joined (Update's safety stop when joining keeps moving pages): looks normal.
  $ms = Marks $d; $sepbad = 0; $bad = 0; $apart = 0; $hid = 0
  for ($i = 0; $i -lt $ms.Count; $i++) {
    $want = [int]($i -lt $ms.Count - 1 -and $ms[$i].page -eq $ms[$i + 1].page)
    if ($ms[$i].hidden -gt $want) { $bad++ } elseif ($ms[$i].hidden -lt $want) { $apart++ }; $hid += $ms[$i].hidden
    if ($ms[$i].sep -ne $ms[$i].hidden) { $sepbad++ }
  }
  # PDF: every footnote printed once, starting on its reference's page
  $script:pn++; $pdf = Join-Path $Out "runin-button-$($script:pn).pdf"; $d.SaveAs2([string]$pdf, 17)
  $txt = @{}; foreach ($l in @(python "$PSScriptRoot\..\hook\pdftext.py" $pdf)) { if ($l -match '^p(\d+): (.*)$') { $txt[[int]$matches[1]] += ' ' + $matches[2] } }
  $pdfbad = @()
  for ($k = 1; $k -le $ms.Count; $k++) {
    $lab = ($d.Footnotes.Item($k).Range.Text -split ' ')[0]
    $where = @($txt.Keys | Where-Object { ([regex]::Matches($txt[$_], "$lab(?!\w)")).Count -gt 0 } | Sort-Object)
    $cnt = ($txt.Values | ForEach-Object { ([regex]::Matches($_, "$lab(?!\w)")).Count } | Measure-Object -Sum).Sum
    if ($cnt -ne 1) { $pdfbad += "$lab x$cnt" } elseif ($where[0] -ne $ms[$k - 1].page) { $pdfbad += "$lab p$($where[0]) ref p$($ms[$k - 1].page)" }
  }
  Write-Host ("      separator errors {0}, PDF problems: {1}" -f $sepbad, $(if ($pdfbad) { $pdfbad -join ', ' } else { 'none' }))
  $bad += $sepbad + $pdfbad.Count
  Write-Host ("  {0,-40} notes {1}, pages {2}, hidden marks {3}, wrong joins {4}, left apart {5}" -f $label, $ms.Count, $d.ComputeStatistics(2), $hid, $bad, $apart)
  $bad
}
function Press($w) { $w.COMAddIns.Item('KleiKodesh').Object.UpdateRunIn(); Start-Sleep -Milliseconds 2500 }
Write-Host "starting hidden Word..."
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$fail = 0; $script:pn = 0
try {
  Start-Sleep 3
  Write-Host "  add-in connected: $($w.COMAddIns.Item('KleiKodesh').Connect)"
  $d = $w.Documents.Add()
  $d.Content.Text = "Start."
  for ($i = 1; $i -le $Notes; $i++) {
    $d.Content.InsertParagraphAfter(); $d.Paragraphs.Last.Range.InsertAfter("Line $i."); $e = $d.Content.End - 1
    $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i " + ((1..$Words | ForEach-Object { "w$_" }) -join ' ') + "."
  }
  $w.ActiveWindow.View.ShowAll = $false; $w.ActiveWindow.View.ShowHiddenText = $false
  # switch on as the pane does: the document variable, then the button lays the marks out
  $d.Variables.Add('KleiKodeshRunInFootnotes', '1') | Out-Null
  Press $w; $fail += Check $d 'switched on + button'
  # editing moves references to later pages: stale until the button
  $r = $d.Paragraphs.Item(1).Range; for ($i = 1; $i -le 6; $i++) { $r.InsertParagraphBefore() }
  Write-Host '  (next line is stale on purpose: edited, button not pressed yet)'
  $null = Check $d 'after 6 lines inserted (stale expected)'
  Press $w; $fail += Check $d 'button pressed'
  # Undo: one step removes the update, the next removes the typing
  $p = $d.Paragraphs.Item(8).Range; $p.InsertBefore('Typed. ')
  for ($i = 1; $i -le 4; $i++) { $d.Paragraphs.Item(1).Range.Delete() | Out-Null }
  Press $w; $fail += Check $d 'deleted 4 lines + button'
  $d.Undo(1) | Out-Null
  $typed = $d.Paragraphs.Item(4).Range.Text.StartsWith('Typed')
  Write-Host "  one undo: update undone, edit kept: $typed  (paragraphs now $($d.Paragraphs.Count))"
  if (-not $typed) { $fail++ }
  Press $w
  # multi-paragraph footnote + one that runs onto the next page
  $x = $d.Footnotes.Item(3).Range; $x.InsertAfter(' second-para'); $x = $d.Footnotes.Item(3).Range; $x.SetRange($x.End - 11, $x.End - 11); $x.InsertParagraphAfter()
  $d.Footnotes.Item(9).Range.InsertAfter(' ' + ((1..700 | ForEach-Object { "long$_" }) -join ' '))
  Press $w; $fail += Check $d '2-paragraph note + long note + button'
  Write-Host "RESULT: $(if ($fail) { "FAIL ($fail)" } else { 'PASS' })"
} finally { Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "stopped Word $wpid" }

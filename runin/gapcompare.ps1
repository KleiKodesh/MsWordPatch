# gapcompare.ps1 : what gap separates joined notes - the old VBA endnote macro (its steps replayed over COM, no UI)
# vs the add-in's run-in. Hidden Word, Hebrew notes on one page. For each boundary prints the characters between
# note K's last letter and note K+1's number, and the measured distance (pt) from the last letter's position to the
# number's position, beside the width of one normal space in the same font. PDFs for a visual check.
param([int]$Notes = 6, [string]$Out = $env:TEMP)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$heb = 'שלום עולם ומלואו דבר תורה'
function NewDoc($w) {
  $d = $w.Documents.Add(); $d.Content.Text = 'התחלה.'
  $d.Content.ParagraphFormat.ReadingOrder = 0   # RTL
  for ($i = 1; $i -le $Notes; $i++) {
    $d.Content.InsertParagraphAfter(); $d.Paragraphs.Last.Range.InsertAfter("שורה $i."); $e = $d.Content.End - 1
    $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "הערה$i $heb סוף."
  }
  $d.Content.Font.Name = 'David'; $d.StoryRanges.Item(2).Font.Name = 'David'
  $w.ActiveWindow.View.Type = 3; $w.ActiveWindow.View.ShowAll = $false; $w.ActiveWindow.View.ShowHiddenText = $false
  $d
}
function X($r) { [double]$r.Information(5) }   # horizontal position on the page (pt)
function Report($d, $notes, $label) {
  Write-Host "== $label"
  $story = $notes.Item(1).Range.StoryType
  for ($k = 1; $k -lt $notes.Count; $k++) {
    $a = $notes.Item($k).Range; $b = $notes.Item($k + 1).Reference
    # last visible letter of note k: step back over spaces / hidden
    $p = $a.End; $lastR = $null
    while ($p -gt $a.Start) { $r = $d.StoryRanges.Item($story); $r.SetRange($p - 1, $p); if ($r.Text -match '\S' -and $r.Font.Hidden -eq 0) { $lastR = $r; break }; $p-- }
    # characters from the last letter to the next note's own number in the notes story
    $nb = $notes.Item($k + 1).Range.Start
    $g = $d.StoryRanges.Item($story); $g.SetRange($lastR.End, $nb)
    $codes = ($g.Text.ToCharArray() | ForEach-Object { 'U+{0:X4}' -f [int]$_ }) -join ' '
    $num = $d.StoryRanges.Item($story); $num.SetRange($nb - 1, $nb)
    $sp = $lastR.Font.Spacing
    Write-Host ("  {0}->{1}: between = [{2}] last-letter spacing {3}pt; x(last) {4:N1} x(next number) {5:N1} same line: {6}" -f $k, ($k + 1), $codes, $sp, (X $lastR), (X $num), ((X $lastR) -ne 0))
  }
}
function SpaceWidth($d) {
  # width of one normal space in David 10 (footnote size): position difference of a word after "א א" vs "אא"
  $r = $d.Content; $r.InsertParagraphAfter(); $p = $d.Paragraphs.Last.Range; $p.Text = 'אאאא בבבב'; $p.Font.Size = 10
  $s = $d.Range($p.Start + 4, $p.Start + 5); $b1 = $d.Range($p.Start + 5, $p.Start + 6); $a4 = $d.Range($p.Start + 3, $p.Start + 4)
  Write-Host ("  space width (David 10): {0:N2}pt  (x of space {1:N1}, next letter {2:N1}, prev letter {3:N1})" -f [math]::Abs((X $b1) - (X $s)), (X $s), (X $b1), (X $a4))
  $p.Delete() | Out-Null
}
Write-Host "starting hidden Word..."
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  Start-Sleep 3
  # ---- A: old macro steps (part 2 + 3 of הערות_ברצף), one page so no page sections needed
  $d = NewDoc $w
  $d.Footnotes.Convert()
  $eo = $d.Content.EndnoteOptions; $eo.Location = 0; $eo.NumberingRule = 1; $eo.StartingNumber = 1   # end of section
  $sel = $w.Selection; $n = $d.Endnotes.Count
  for ($x = 1; $x -le $n; $x++) {
    $d.Endnotes.Item($x).Range.Select()
    $f = $sel.Find; $f.ClearFormatting(); $f.Replacement.ClearFormatting()
    $null = $f.Execute('^p', $false, $false, $false, $false, $false, $true, 1, $false, ' ', 2)   # wdFindContinue, replace all
    if ($x -lt $n) { $sel.InsertStyleSeparator() }
  }
  $f = $sel.Find; $f.ClearFormatting(); $f.Replacement.ClearFormatting()
  $null = $f.Execute('( )( )@', $false, $false, $true, $false, $false, $true, 1, $false, '\1', 2)          # remove double spaces
  $w.ActiveWindow.View.Type = 3
  Report $d $d.Endnotes 'old macro (endnotes + style separator)'
  SpaceWidth $d
  $pdfA = Join-Path $Out 'gap-oldmacro.pdf'; $d.SaveAs2([string]$pdfA, 17); Write-Host "  pdf $pdfA"
  $d.Close(0)
  # ---- B: add-in run-in
  $d = NewDoc $w
  $d.Variables.Add('KleiKodeshRunInFootnotes', '1') | Out-Null
  $w.COMAddIns.Item('KleiKodesh').Object.UpdateRunIn(); Start-Sleep 3
  Report $d $d.Footnotes 'add-in run-in (hidden mark + widened last letter)'
  $pdfB = Join-Path $Out 'gap-addin.pdf'; $d.SaveAs2([string]$pdfB, 17); Write-Host "  pdf $pdfB"
  $d.Close(0)
} finally { Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "stopped Word $wpid" }

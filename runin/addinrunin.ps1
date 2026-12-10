# addinrunin.ps1 : run-in footnotes end-to-end through the registered KleiKodesh add-in (no injection).
# Hidden Word (the add-in loads ftnlay.dll and starts RunInFootnotes), a 2-page doc with 8 footnotes, the document
# variable set as the pane does; the add-in's timer then hides the marks. Checks: marks follow the same-page rule,
# PDF text, a saved .docx has no hidden marks, and after the save the marks come back with the doc still "saved".
param([int]$Notes = 8, [int]$Words = 2)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$out = Join-Path $PSScriptRoot 'pdfout'; New-Item -ItemType Directory -Force $out | Out-Null
function Marks($d) {
  $n = $d.Footnotes.Count; $res = @()
  for ($i = 1; $i -le $n; $i++) {
    $e = $d.Footnotes.Item($i).Range.End; $m = $d.StoryRanges.Item(2); $m.SetRange($e, $e + 1)
    $res += [pscustomobject]@{ n = $i; page = $d.Footnotes.Item($i).Reference.Information(3); hidden = $m.Font.Hidden }
  }
  $res
}
function Check($d, $label) {
  $ms = Marks $d; $bad = 0
  for ($i = 0; $i -lt $ms.Count; $i++) {
    $want = [int]($i -lt $ms.Count - 1 -and $ms[$i].page -eq $ms[$i + 1].page)
    if ([int]($ms[$i].hidden -ne 0) -ne $want) { $bad++ }
  }
  Write-Host ("   {0}: " -f $label) (($ms | ForEach-Object { "n$($_.n)/p$($_.page)/h$([int]($_.hidden -ne 0))" }) -join ' ') " rule errors: $bad"
}
Write-Host "starting hidden Word..."
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  Start-Sleep 3
  $m = (Get-Process -Id $wpid).Modules | Where-Object { $_.ModuleName -eq 'ftnlay.dll' }
  Write-Host "   ftnlay.dll loaded: $([bool]$m)  $($m.FileName)"
  $d = $w.Documents.Add()
  $d.Content.Text = "Start."
  for ($i = 1; $i -le $Notes; $i++) {
    if ($i -eq 5 -and $Notes -eq 8) { $d.Content.InsertParagraphAfter(); $r = $d.Paragraphs.Last.Range; $r.InsertBreak(7) }
    $d.Content.InsertParagraphAfter(); $d.Paragraphs.Last.Range.InsertAfter("Line $i."); $e = $d.Content.End - 1
    $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i " + ((1..$Words | ForEach-Object { "word$_" }) -join ' ') + "."
  }
  $w.ActiveWindow.View.ShowAll = $false; $w.ActiveWindow.View.ShowHiddenText = $false
  $d.Repaginate()
  Check $d 'before'
  $d.Variables.Add('KleiKodeshRunInFootnotes', '1') | Out-Null
  Write-Host "   variable set; waiting for the add-in's timer..."; Start-Sleep 4
  Check $d 'run-in'
  if ($env:RUNIN_TOUCH) { $r = $d.Footnotes.Item(1).Range; $r.InsertAfter('y'); $d.Repaginate(); Write-Host '   touched note 1' }
  $pdf = Join-Path $out 'addin-runin.pdf'; Remove-Item $pdf -ErrorAction SilentlyContinue
  $d.SaveAs2([string]$pdf, 17)
  foreach ($k in 1..[Math]::Min(8, $Notes)) { $r = $d.Footnotes.Item($k).Range; Write-Host "   note $k y=$($r.Information(6)) x=$($r.Information(5))" }
  python "$PSScriptRoot\..\hook\pdftext.py" $pdf | ForEach-Object { Write-Host "   $_" }
  $docx = Join-Path $out 'addin-runin.docx'; Remove-Item $docx -ErrorAction SilentlyContinue
  $d.SaveAs2([string]$docx, 16); Start-Sleep 4
  $d.Content.InsertAfter(' '); $d.Save()   # a plain save (as Ctrl+S): the add-in takes the marks off first
  $fs = [IO.File]::Open($docx, 'Open', 'Read', 'ReadWrite'); $z = New-Object IO.Compression.ZipArchive($fs); $x = (New-Object IO.StreamReader($z.GetEntry('word/footnotes.xml').Open())).ReadToEnd(); $z.Dispose(); $fs.Dispose()
  Write-Host "   saved docx: vanish in footnotes.xml = $(([regex]::Matches($x, '<w:vanish')).Count)"
  Check $d 'right after save'
  Start-Sleep 4
  Check $d 'after save + tick'; Write-Host "   doc.Saved = $($d.Saved)"
  $w.ActiveWindow.View.ShowAll = $true; Start-Sleep 4; Check $d 'ShowAll on'
  $w.ActiveWindow.View.ShowAll = $false; Start-Sleep 4; Check $d 'ShowAll off'
  $d.Close(0)
} finally { Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "stopped Word $wpid" }

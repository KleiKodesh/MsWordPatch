# pokeca.ps1 : poke test (throwaway hidden Word + cdb). At wwlib!GetCaFromCmnmseg's return, footnote segment ranges
# (doc kind 0x800) starting at 0 get cpLim widened to the end of footnote 2, so footnote 1's segment walks on into
# footnote 2's text. Then saves a PDF and prints its text, to see where footnote 2's text is drawn.
param([switch]$NoPoke, [switch]$Join, [switch]$Para, [string]$Mark = '', [int]$Drop = -1, [int]$Empty = -1)  # Drop: story cp of a footnote to leave out of FserrGetFootnotes  # Mark: sep = style separator at end of note 1, hide = note 1's mark hidden
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*C:\Users\Public\Documents\MsWordPatch\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\pokeca.log"; Remove-Item $log -ErrorAction SilentlyContinue
$tag = if ($NoPoke) { 'nopoke' } elseif ($Para) { 'para' } elseif ($Join) { 'join' } else { 'poke' }
if ($Drop -ge 0) { $tag += '-drop' }
if ($Empty -ge 0) { $tag += "-empty" }
if ($Mark) { $tag += "-$Mark" }
$pdf = "$s\pdfout\pokeca-$tag.pdf"; Remove-Item $pdf -ErrorAction SilentlyContinue
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$p = $null
try {
  $d = $w.Documents.Add()
  $d.Content.Text = "Main text."
  for ($i = 1; $i -le 3; $i++) { $e = $d.Content.End - 1; $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i text." }
  if ($Mark -eq 'sep') {
    $c = $d.Footnotes.Item(1).Range.End
    $w.ActiveWindow.View.SeekView = 1; $d.StoryRanges.Item(2).Characters.Item(1).Select()
    $w.Selection.SetRange($c, $c); $w.Selection.InsertStyleSeparator()
    Write-Host "style separator at end of note 1 (cp $c); note 1 paragraphs:" $d.Footnotes.Item(1).Range.Paragraphs.Count
  } elseif ($Mark -eq 'hide') {
    $e1 = $d.Footnotes.Item(1).Range.End; $mr = $d.StoryRanges.Item(2); $mr.SetRange($e1, $e1 + 1); $mr.Font.Hidden = 1
    Write-Host "note 1 mark hidden (cp $e1) char code" ([int][char]$mr.Text)
  }
  $w.ActiveWindow.View.ShowAll = $false; $w.ActiveWindow.View.ShowHiddenText = $false
  $d.Repaginate()
  $lim = $d.Footnotes.Item(2).Range.End + 2   # segment lim of footnote 2 after the 'y' edit below (lim = text end + 1)
  Write-Host "footnote 1 segment lim will be set to $lim"
  $bp = if ($NoPoke) { 'bp wwlib!GetCaFromCmnmseg+0xf1 ".printf \"CA first=%d lim=%d kind=%x\\n\", dwo(@rdi), dwo(@rdi+4), dwo(poi(@rdi+8)+90); gc"' }
        else { "bp wwlib!GetCaFromCmnmseg+0xf1 "".if ((dwo(poi(@rdi+8)+90) == 0x800) & (dwo(@rdi) == 0)) { ed @rdi+4 0n$lim; .printf \""POKED lim\\n\"" }; .printf \""CA first=%d lim=%d kind=%x\\n\"", dwo(@rdi), dwo(@rdi+4), dwo(poi(@rdi+8)+90); gc""" }
  $mark = $d.Footnotes.Item(1).Range.End + 1   # footnote 1's paragraph mark after the 'y' edit (segment lim - 1)
  $jb = if ($Join) { "bp wwlib!FVanishRun+0x144 "".if (@r14d == 0n$mark) { r al=1; .printf \""VPOKE\\n\"" }; gc""" } else { '' }
  Write-Host "join poke at cp $mark : $Join"
  $pb = if ($Para) { "bp wwlib!FserrGetCpLimPara+0x49 "".if ((dwo(poi(@rsi+10)+90) == 0x800) & (dwo(@rbx) == 0n$($mark + 1))) { ed @rbx 0n$lim; .printf \""PPOKE\\n\"" }; .printf \""PL lim=%d\\n\"", dwo(@rbx); gc""" } else { '' }
  $db = if ($Drop -ge 0) { "bp wwlib!FserrGetFootnotes+0x26a "".printf \""GF story=%d ref=%d\\n\"", dwo(@rbp+1e8), @r15d; .if (dwo(@rbp+1e8) == 0n$Drop) { r rip=wwlib!FserrGetFootnotes+0x2fe; .printf \""DROPPED\\n\"" }; gc""" } else { '' }
  if ($Empty -ge 0) { $bp = "bp wwlib!GetCaFromCmnmseg+0xf1 "".if ((dwo(poi(@rdi+8)+90) == 0x800) & (dwo(@rdi) == 0n$Empty)) { ed @rdi dwo(@rdi+4); .printf \""EMPTIED\\n\"" }; .printf \""CA first=%d lim=%d kind=%x\\n\"", dwo(@rdi), dwo(@rdi+4), dwo(poi(@rdi+8)+90); gc""" }
  @("sxd av", $bp, $jb, $pb, $db, '.printf "BREAKPOINTS SET\n"', 'g') | Set-Content "$s\pokeca.txt" -Encoding ascii
  $p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\pokeca.txt`"" -WindowStyle Hidden -PassThru
  Write-Host "Word $wpid, cdb $($p.Id); waiting..."
  for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
  Start-Sleep 1
  Write-Host "relayout (edit footnote 1)..."
  $d.Footnotes.Item(1).Range.InsertAfter('y'); $d.Repaginate()
  foreach ($k in 1..3) { $r = $d.Footnotes.Item($k).Range; Write-Host "note $k '$($r.Text)' y=$($r.Information(6)) x=$($r.Information(5))" }
  Write-Host "saving PDF..."; $d.SaveAs2([string]$pdf, 17)
  python "$s\..\hook\pdftext.py" $pdf | ForEach-Object { Write-Host "  $_" }
} finally {
  if ($p) { Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue }
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "stopped Word $wpid"
}
Get-Content $log | Where-Object { $_ -match '^(CA|POKED|VPOKE|PPOKE|PL|GF|DROPPED|EMPTIED)' } | Group-Object | ForEach-Object { "{0,4} {1}" -f $_.Count, $_.Name }

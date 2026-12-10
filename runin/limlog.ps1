# limlog.ps1 : log wwlib!FCpLimSeg (does a segment end at this cp?) entry cp + doc kind, and its answer, while Word lays out footnotes.
param([int]$notes = 3)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*C:\Users\Public\Documents\MsWordPatch\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\limlog.log"; Remove-Item $log -ErrorAction SilentlyContinue
@"
bp wwlib!FserrGetFirstPara ".printf \"F segdoc=%p segcp=%d\\n\", poi(@rdx+10), dwo(@rdx+8); gc"
bp wwlib!FVanishRun ".printf \"V cp=%d b=%d\\n\", @edx, @r8 & 0xff; gc"
bp wwlib!FUnvanishEOP ".printf \"U cp=%d a2=%d\\n\", @ecx, @edx; gc"
.printf "BREAKPOINTS SET\n"
g
"@ | Set-Content "$s\limlog.txt" -Encoding ascii
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$p = $null
try {
  $d = $w.Documents.Add()
  $d.Content.Text = "Main text."
  for ($i = 1; $i -le $notes; $i++) { $e = $d.Content.End - 1; $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i." }
  $r1 = $d.Footnotes.Item(1).Range; $r1.InsertAfter(' BBB'); $c = $d.Footnotes.Item(1).Range.Start + 6
  $w.ActiveWindow.View.SeekView = 1   # wdSeekMainDocument
  $d.StoryRanges.Item(2).Characters.Item(1).Select()
  $w.Selection.SetRange($c, $c); $w.Selection.InsertStyleSeparator()
  Write-Host "style separator inserted in note 1 at footnote-story cp $c; paragraphs in note 1:" $d.Footnotes.Item(1).Range.Paragraphs.Count
  $d.Repaginate()
  $fs = $d.StoryRanges.Item(2); Write-Host "footnote story: start" $fs.Start "end" $fs.End
  foreach ($k in 1..$notes) { $r = $d.Footnotes.Item($k).Range; Write-Host "note $k cp" $r.Start "-" $r.End " y=" $r.Information(6) }
  $p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\limlog.txt`"" -WindowStyle Hidden -PassThru
  Write-Host "Word $wpid, cdb $($p.Id); waiting..."
  for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
  Write-Host "relayout..."
  $d.Content.InsertAfter(' more'); $d.Footnotes.Item(1).Range.InsertAfter('x'); $d.Repaginate(); $d.Content.InsertAfter(' x'); $d.Repaginate(); Start-Sleep 4
} finally {
  if ($p) { Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue }
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "stopped Word $wpid"
}
Get-Content $log | Where-Object { $_ -match '^(F|V|U)( |$)' } | Select-Object -First 300

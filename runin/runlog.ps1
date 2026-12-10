# runlog.ps1 : log wwlib!FCpLimSeg (does a segment end at this cp?) entry cp + doc kind, and its answer, while Word lays out footnotes.
param([int]$notes = 3)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*C:\Users\Public\Documents\MsWordPatch\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\runlog.log"; Remove-Item $log -ErrorAction SilentlyContinue
@"
sxn av
sxn bpe
bp wwlib!LSPlus::Staging::LserrFetchHiddenRun+0xdd ".if (dwo(@rbp+90)&0x800) {.printf \"RUN cp=%d chp=%x\\n\", @r12d, dwo(@rdi)}; gc"
.printf "BREAKPOINTS SET\n"
g
"@ | Set-Content "$s\runlog.txt" -Encoding ascii
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$p = $null
try {
  $d = $w.Documents.Add()
  $d.Content.Text = "Main text."
  for ($i = 1; $i -le $notes; $i++) { $e = $d.Content.End - 1; $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i text."; if ($i -eq 2) { $f.Range.InsertParagraphAfter(); $f.Range.InsertAfter("Second para.") } }
  $d.Repaginate()
  $fs = $d.StoryRanges.Item(2); Write-Host "footnote story: start" $fs.Start "end" $fs.End
  foreach ($k in 1..$notes) { $r = $d.Footnotes.Item($k).Range; Write-Host "note $k cp" $r.Start "-" $r.End " y=" $r.Information(6) }
  $p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\runlog.txt`"" -WindowStyle Hidden -PassThru
  Write-Host "Word $wpid, cdb $($p.Id); waiting..."
  for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
  Write-Host "relayout..."
  $d.Content.InsertAfter(' more'); $d.Footnotes.Item(1).Range.InsertAfter('x'); $d.Repaginate(); $d.Content.InsertAfter(' x'); $d.Repaginate(); Start-Sleep 4
} finally {
  if ($p) { Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue }
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "stopped Word $wpid"
}
Get-Content $log | Where-Object { $_ -match '^RUN ' } | Select-Object -First 300

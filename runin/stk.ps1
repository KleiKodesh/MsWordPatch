# seqlog.ps1 : order of FserrGetFootnotes (which footnotes a body range references) vs GetCaFromCmnmseg (footnote segment ranges)
# during one relayout, to see whether the page formatter's current footnote set is known before a footnote segment is laid out.
param([int]$paras = 24)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*C:\Users\Public\Documents\MsWordPatch\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\stk.log"; Remove-Item $log -ErrorAction SilentlyContinue
@"
sxn av
sxn bpe
sxn sse
sxd eh
sxd ch
r `$t1=0
bp wwlib!GetCaFromCmnmseg+0xf1 ".if ((dwo(poi(@rdi+8)+90)==0x800) and (@`$t1<4)) {.printf \"CA %d-%d\\n\", dwo(@rdi), dwo(@rdi+4); kn 14; r `$t1=@`$t1+1}; gc"
.printf "BREAKPOINTS SET\n"
g
"@ | Set-Content "$s\stk.txt" -Encoding ascii
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$p = $null
try {
  $d = $w.Documents.Add()
  $body = ("Body text that fills the line. " * 6)
  $d.Content.Text = (1..$paras | ForEach-Object { "P$_ $body" }) -join "`r"
  for ($i = 1; $i -le $paras; $i++) { $pr = $d.Paragraphs.Item($i).Range; $e = $pr.End - 1; $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i " + ("words " * (3 + ($i % 4) * 6)) }
  $d.Repaginate()
  $fs = $d.StoryRanges.Item(2); Write-Host "footnote story: end" $fs.End
  foreach ($k in 1..$paras) { $f = $d.Footnotes.Item($k); Write-Host "note $k ref=$($f.Reference.Start) page=$($f.Reference.Information(3)) txt=$($f.Range.Start)-$($f.Range.End)" }
  $p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\stk.txt`"" -WindowStyle Hidden -PassThru
  Write-Host "Word $wpid, cdb $($p.Id); waiting for breakpoints..."
  for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
  Write-Host "relayout..."
  $d.Paragraphs.Item(1).Range.InsertBefore('X '); $d.Repaginate(); Start-Sleep 3
  Write-Host "pages:" $d.ComputeStatistics(2)
} finally {
  if ($p) { Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue }
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "stopped Word $wpid"
}
Get-Content $log | Set-Content "$s\stk.out"
Write-Host "lines:" (Get-Content "$s\stk.out").Count

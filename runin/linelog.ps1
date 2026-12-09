# linelog.ps1 : log wwlib!FserrFormatLine* arguments while Word lays out a page with footnotes.
param([string]$fn = 'FserrFormatLine', [int]$notes = 3)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*C:\Users\Public\Documents\MsWordPatch\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\linelog.log"; Remove-Item $log -ErrorAction SilentlyContinue
@"
bp wwlib!$fn ".printf \"L nm8=%d nmC=%d nm10=%p nm0=%p \", dwo(@r8+8), dwo(@r8+c), poi(@r8+10), poi(@r8); .printf \"a5=%d a6=%d a8=%x a9=%d a10=%d a11=%d a12=%d a13=%d a14=%d\\n\", dwo(@rsp+28), dwo(@rsp+30), dwo(@rsp+40), dwo(@rsp+48), dwo(@rsp+50), dwo(@rsp+58), dwo(@rsp+60), dwo(@rsp+68), dwo(@rsp+70); gc"
.printf "BREAKPOINTS SET\n"
g
"@ | Set-Content "$s\linelog.txt" -Encoding ascii
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$p = $null
try {
  $d = $w.Documents.Add()
  $d.Content.Text = "Main text."
  for ($i = 1; $i -le $notes; $i++) { $e = $d.Content.End - 1; $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i." }
  $d.Repaginate()
  $fs = $d.StoryRanges.Item(2); Write-Host "footnote story: start" $fs.Start "end" $fs.End
  foreach ($k in 1..$notes) { $r = $d.Footnotes.Item($k).Range; Write-Host "note $k cp" $r.Start "-" $r.End " y=" $r.Information(6) }
  $p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\linelog.txt`"" -WindowStyle Hidden -PassThru
  Write-Host "Word $wpid, cdb $($p.Id); waiting..."
  for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
  Write-Host "relayout..."
  $d.Content.InsertAfter(' more'); $d.Footnotes.Item(1).Range.InsertAfter('x'); $d.Repaginate(); $d.Content.InsertAfter(' x'); $d.Repaginate(); Start-Sleep 2
} finally {
  if ($p) { Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue }
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "stopped Word $wpid"
}
Get-Content $log | Where-Object { $_ -match '^L ' }

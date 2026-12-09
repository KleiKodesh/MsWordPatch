# colinfo.ps1 : log what wwlib!FserrGetFootnoteColumnInfo returns (column count + per-column pairs) in a hidden Word
param([int]$cols = 2)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s   = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*C:\Users\Public\Documents\MsWordPatch\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\colinfo.log"; Remove-Item $log -ErrorAction SilentlyContinue
@'
bp wwlib!FserrGetFootnoteColumnInfo "r $t0 = poi(@rsp+30); r $t1 = poi(@rsp+38); .printf \"ENTER flags=%x max=%d\\n\", @r8d, @r9d; gc"
bp wwlib!FserrGetFootnoteColumnInfo+10a ".printf \"RET n=%d c0=%d,%d c1=%d,%d c2=%d,%d\\n\", dwo(@$t1), dwo(@$t0), dwo(@$t0+4), dwo(@$t0+8), dwo(@$t0+c), dwo(@$t0+10), dwo(@$t0+14); gc"
.printf "BREAKPOINTS SET\n"
g
'@ | Set-Content "$s\colinfo.txt" -Encoding ascii
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$p = $null
try {
  $d = $w.Documents.Add()
  Write-Host "building doc with 12 footnotes..."
  for ($i = 1; $i -le 12; $i++) {
    $r = $d.Content; $r.InsertParagraphAfter(); $r = $d.Paragraphs.Last.Range
    $r.InsertAfter("Line $i text."); $e = $d.Content.End - 1
    $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note $i short."
  }
  $d.Sections(1).Range.FootnoteOptions.LayoutColumns = $cols
  Write-Host "LayoutColumns =" $d.Sections(1).Range.FootnoteOptions.LayoutColumns
  $p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\colinfo.txt`"" -WindowStyle Hidden -PassThru
  Write-Host "Word $wpid, cdb $($p.Id); waiting for breakpoints..."
  for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
  Write-Host "relayout..."
  $d.Sections(1).PageSetup.LeftMargin = $d.Sections(1).PageSetup.LeftMargin + 1
  $d.Repaginate(); Start-Sleep 2
  foreach ($k in 1,7,12) { $fr = $d.Footnotes.Item($k).Range; Write-Host "note $k x=" $fr.Information(5) " y=" $fr.Information(6) " page=" $fr.Information(3) }
  Write-Host "PageWidth-margins (twips):" (20 * ($d.Sections(1).PageSetup.PageWidth - $d.Sections(1).PageSetup.LeftMargin - $d.Sections(1).PageSetup.RightMargin))
} finally {
  if ($p) { Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue }
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
  Write-Host "stopped Word $wpid"
}
Get-Content $log | Where-Object { $_ -match '^(ENTER|RET)' } | Group-Object | ForEach-Object { "{0,4}x {1}" -f $_.Count, $_.Name }

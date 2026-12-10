# fmtline.ps1 : log FserrFormatLine stack args per line (cp + args 6..14) for P1 plain, P2 left 72 first -36
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s   = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*$s\..\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\fmtline.log"; Remove-Item $log -ErrorAction SilentlyContinue
@"
bp wwlib!FserrFormatLine ".printf \"FL a5=%d a6=%d a8=%x a9=%d a10=%d a11=%d a12=%d a13=%d\\n\", dwo(@rsp+28), dwo(@rsp+30), dwo(@rsp+40), dwo(@rsp+48), dwo(@rsp+50), dwo(@rsp+58), dwo(@rsp+60), dwo(@rsp+68); gc"
bp wwlib!FserrFormatLineCore ".printf \"FC r9=%d a5=%d a7=%x a8=%d a9=%d a10=%d a11=%d a12=%d\\n\", @r9d, dwo(@rsp+28), dwo(@rsp+38), dwo(@rsp+40), dwo(@rsp+48), dwo(@rsp+50), dwo(@rsp+58), dwo(@rsp+60); gc"
bp wwlib!FserrFormatLineWord ".printf \"FW r8=%d r9=%d a7=%d a8=%x a9=%d a10=%d a11=%d a12=%d a13=%d a14=%d\\n\", @r8d, @r9d, dwo(@rsp+38), dwo(@rsp+40), dwo(@rsp+48), dwo(@rsp+50), dwo(@rsp+58), dwo(@rsp+60), dwo(@rsp+68), dwo(@rsp+70); gc"
.printf "BREAKPOINTS SET\n"
g
"@ | Set-Content "$s\fmtline.txt" -Encoding ascii
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$d = $w.Documents.Add()
$txt = ('word ' * 30).Trim()
$d.Content.Text = "$txt`r$txt"
$p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\fmtline.txt`"" -WindowStyle Hidden -PassThru
Write-Host "Word $wpid, cdb $($p.Id); waiting for breakpoints..."
for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
try {
  Write-Host "set P2 hanging, relayout..."
  $d.Paragraphs(2).LeftIndent = 72; $d.Paragraphs(2).FirstLineIndent = -36
  $d.Repaginate(); [void]$d.ComputeStatistics(2); Start-Sleep 1
} finally {
  Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}
Select-String -Path $log -Pattern '^F[LCW] ' | ForEach-Object Line | Select-Object -First 80


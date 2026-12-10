# fetchpap.ps1 : log WWLIB!LserrFetchPap args + the lspap it fills, for paragraphs with known indents
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s   = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*$s\..\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\fetchpap.log"; Remove-Item $log -ErrorAction SilentlyContinue
@"
bp wwlib!LserrFetchPapLegacy "r `$t0 = poi(@rsp+28); r `$t1 = @r8; gc"
bp wwlib!LserrFetchPapLegacy+0x14a ".printf \"FPL cp=%d eax=%x\\n\", @`$t1, @eax; dd `$t0 L18; gc"
.printf "BREAKPOINTS SET\n"
g
"@ | Set-Content "$s\fetchpap.txt" -Encoding ascii
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$d = $w.Documents.Add()
$txt = ('word ' * 30).Trim()
$d.Content.Text = "$txt`r$txt`r$txt"
$p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\fetchpap.txt`"" -WindowStyle Hidden -PassThru
Write-Host "Word $wpid, cdb $($p.Id); waiting for breakpoints..."
for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
try {
  Write-Host "setting indents (P1 none, P2 left 72 first -36, P3 first +36)..."
  $d.Paragraphs(2).LeftIndent = 72; $d.Paragraphs(2).FirstLineIndent = -36
  $d.Paragraphs(3).FirstLineIndent = 36
  $d.Repaginate(); [void]$d.ComputeStatistics(2); Start-Sleep 1
  Write-Host "lines per para:" ($d.Paragraphs | ForEach-Object { $_.Range.ComputeStatistics(1) })
} finally {
  Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}
Write-Host "done; log lines:" (Get-Content $log).Count

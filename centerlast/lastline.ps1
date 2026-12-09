# lastline.ps1 : log args of WWLIB!LserrFGetLastLineJustification per paragraph alignment
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s   = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log = "$s\lastline.log"; Remove-Item $log -ErrorAction SilentlyContinue
@"
bp wwlib!LserrFGetLastLineJustification ".printf \"LLJ kjust=%d a4=%d align=%d endres=%d\\n\", @r8d, @r9d, dwo(@rsp+28), dwo(@rsp+30); gc"
.printf "BREAKPOINTS SET\n"
g
"@ | Set-Content "$s\lastline.txt" -Encoding ascii
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$d = $w.Documents.Add()
$txt = ('word ' * 40).Trim()
$d.Content.Text = "$txt`r$txt`r$txt`r$txt"
$p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\lastline.txt`"" -WindowStyle Hidden -PassThru
Write-Host "Word $wpid, cdb $($p.Id); waiting for breakpoint..."
for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
try {
  Write-Host "alignment $env:ALIGN..."; $d.Content.ParagraphFormat.Alignment = [int]$env:ALIGN; $d.Repaginate(); [void]$d.ComputeStatistics(2); Start-Sleep 1
} finally {
  Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}
Get-Content $log | Where-Object { $_ -match '^LLJ|^#####' } | Group-Object | ForEach-Object { "{0,4}x {1}" -f $_.Count, $_.Name }


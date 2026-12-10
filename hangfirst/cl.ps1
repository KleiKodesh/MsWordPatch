# fmtline.ps1 : log FserrFormatLine stack args per line (cp + args 6..14) for P1 plain, P2 left 72 first -36
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s   = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*$s\..\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\fmtline.log"; Remove-Item $log -ErrorAction SilentlyContinue
@"
bp wwlib!LSPlus::CreateLspap ".printf \"CL r8=%d\\n\", @r8d; gc"
bp wwlib!FserrFormatLine ".printf \"FL cp=%d\\n\", dwo(@rsp+30); gc"
bp wwlib!LserrFetchPapLegacy ".printf \"FPL cp=%d\\n\", @r8d; gc"
bp wwlib!LserrFetchPap ".printf \"FP cp=%d\\n\", @r8d; gc"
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
Select-String -Path $log -Pattern '^(CL|FL|FPL|FP) ' | ForEach-Object Line | Select-Object -First 80



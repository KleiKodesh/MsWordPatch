# callers.ps1 : which WWLIB code calls MsoCchFormatLongNfc for footnotes / fields / page numbers (nfc 45)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s   = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*C:\Users\Admin\AppData\Local\Temp\claude\s\312966681778\scratchpad\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\callers.log"; Remove-Item $log -ErrorAction SilentlyContinue
@'
bp wwlib!CchLongToRgxchNfc ".if (@r8d==0n45) {.printf \"CALL n=%d\\n\", ecx; .printf \"RET \"; ln poi(@rsp)}; gc"
.printf "BREAKPOINTS SET\n"
g
'@ | Set-Content "$s\callers.txt" -Encoding ascii
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$d = $w.Documents.Add()
$p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\callers.txt`"" -WindowStyle Hidden -PassThru
Write-Host "Word $wpid, cdb $($p.Id); waiting for breakpoint..."
for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
try {
  function Mark($t) { Add-Content -Path $log -Value "`n##### $t" }
  Mark "field"; Write-Host "field..."; [void]$d.Fields.Add($d.Range(0,0), -1, '= 7 \* hebrew1', $false); Start-Sleep 1
  Mark "footnote"; Write-Host "footnote..."
  $d.Sections(1).Range.FootnoteOptions.NumberStyle = 45
  [void]$d.Footnotes.Add($d.Range($d.Content.End-1,$d.Content.End-1)); $d.Repaginate(); Start-Sleep 1
  Mark "page"; Write-Host "page number..."
  $d.Sections(1).Headers(1).PageNumbers.NumberStyle = 45
  [void]$d.Sections(1).Headers(1).PageNumbers.Add(); $d.Repaginate(); Start-Sleep 1
} finally {
  Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}
Get-Content $log | Where-Object { $_ -match '^RET|^#####' } | Group-Object | ForEach-Object { "{0,4}x {1}" -f $_.Count, $_.Name }

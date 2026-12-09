[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s   = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*$s\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\blocks.log"; Remove-Item $log -ErrorAction SilentlyContinue

# every basic-block label of MsoCchFormatLongNfc + its two helpers (from the static disassembly)
$labels = Select-String -Path "$s\mso_dis.txt" -Pattern '^MSO!MsoCchFormatLongNfc\+(0x[0-9a-f]+):' | ForEach-Object { $_.Matches[0].Groups[1].Value } | Sort-Object -Unique
Write-Host "block breakpoints: $($labels.Count)"
$bp = @()
# gate: $t0=1 only inside a hebrew1 (nfc 45) call for 392/393
$bp += 'bp MSO!MsoCchFormatLongNfc ".if ((@ecx==0n392 or @ecx==0n393) and @r8d==0n45) {r $t0=1; .printf \"##### ENTER n=%d nfc=%d cch=%d\\n\", ecx, r8d, r9d} .else {r $t0=0}; gc"'
foreach ($l in $labels) { $bp += "bp MSO!MsoCchFormatLongNfc+$l "".if (@`$t0==1) {.printf \""B +$l\\n\""}; gc""" }
$bp += 'bp MSO!CMsoNumeralManager::HrGetNumeralByTag ".if (@$t0==1) {.printf \"  call HrGetNumeralByTag\\n\"}; gc"'
$bp += 'bp MSO!CMsoNumeral::HrConvertNumber ".if (@$t0==1) {.printf \"  call HrConvertNumber edx=%d r8d=%d\\n\", edx, r8d}; gc"'
$bp += 'bp MSO!MsoNfcFirstLast ".if (@$t0==1) {.printf \"  call MsoNfcFirstLast ecx=%d\\n\", ecx}; gc"'
$bp += '.printf "BREAKPOINTS SET\n"'
$bp += 'g'
$bp | Set-Content "$s\blocks.txt" -Encoding ascii

Write-Host "starting hidden Word..."
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
$d = $w.Documents.Add()
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\blocks.txt`"" -WindowStyle Hidden -PassThru
Write-Host "Word PID $wpid, cdb PID $($p.Id); waiting for breakpoints..."
for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
Write-Host "cdb ready after $($i/2)s"
try {
  foreach ($t in '= 392 \* hebrew1','= 393 \* hebrew1') {
    $r = $d.Range($d.Content.End - 1, $d.Content.End - 1)
    $f = $d.Fields.Add($r, -1, $t, $false)
    Write-Host "$t  =>  $($f.Result.Text)"
    $d.Content.InsertParagraphAfter()
  }
} finally {
  Write-Host "stopping cdb $($p.Id) and Word $wpid"
  Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}
Write-Host "----- block log -----"
Get-Content $log | Where-Object { $_ -match '^(#####|B \+|  call)' }

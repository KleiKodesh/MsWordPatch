# vjread2.ps1 <docx> : open first, then hardware read bp on main thread TLS+0x8ED7 with short stacks, during export only
param($f)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s=$PSScriptRoot; $cdb="$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym="srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log="$s\vjread2.log"; Remove-Item $log -ErrorAction SilentlyContinue
@'
~0s
.reload
r $t1 = dwo(wwlib!dwTlsGT)
r $t0 = poi(@$teb+0x1480+@$t1*8)
.printf "tls block %p, vjc %x\n", @$t0, by(@$t0+0x8ed7)
ba r1 @$t0+0x8ed7 ".printf \"READ vjc=%x\\n\", by(@$t0+0x8ed7); kc 7; gc"
.printf "BREAKPOINTS SET\n"
g
'@ | Set-Content "$s\vjread2.txt" -Encoding ascii
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
try{
 $d=$w.Documents.Open($f,$false,$true); "Word $wpid opened, pages " + $d.ComputeStatistics(2)
 "hooks: " + ((Get-Process -Id $wpid).Modules | ? { $_.ModuleName -match "ftnlay|hebnum" } | % ModuleName)
 $p=Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\vjread2.txt`"" -WindowStyle Hidden -PassThru
 for($i=0;$i -lt 240;$i++){ Start-Sleep -Milliseconds 500; if((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)){break} }
 "set; exporting"; $d.ExportAsFixedFormat("$s\vjread2.pdf",17); "exported"
} finally { if($p){Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue}; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }
"reads: " + @(Select-String -Path $log -Pattern '^READ').Count

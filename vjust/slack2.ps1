# slack2.ps1 <docx> <tag> : per column in E (justify apply): slack inputs, the no-stretch flag, break point count and how many are usable
param($f,$tag)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s=$PSScriptRoot; $cdb="$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym="srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log="$s\slack2_$tag.log"; Remove-Item $log -ErrorAction SilentlyContinue
@'
bp mspts70+0x4871b ".printf \"SL col=%d band=%d width=%d contentBottom=%d colBottom=%d limit=%d slack=%d n=%d lastflag=%d\\n\", @r13d, @r12d, dwo(poi(@rdi+18)+@r13*4), dwo(@rbp-49), dwo(poi(@rdi+20)+@r13*4), dwo(@rdi+2c), @r14d, dwo(@rdi+10), dwo(@rdi+28); gc"
bp mspts70+0x487bf ".printf \"GP breakpoints=%d usable=%d\\n\", dwo(@rbp-19), dwo(@rbp+57); gc"
.printf "BREAKPOINTS SET\n"
g
'@ | Set-Content "$s\slack2.txt" -Encoding ascii
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
$p=$null
try{
 "Word $wpid started"
 $p=Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\slack2.txt`"" -WindowStyle Hidden -PassThru
 for($i=0;$i -lt 240;$i++){ Start-Sleep -Milliseconds 500; if((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)){break} }
 "set; opening"; $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat("$s\slack2_$tag.pdf",17); "exported"
} finally { if($p){Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue}; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }
Get-Content $log | ? { $_ -match '^(SL|GP)' }

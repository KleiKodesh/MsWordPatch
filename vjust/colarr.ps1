# colarr.ps1 <docx> <tag> : at the end of PTLS7's justify-info builder (mspts70+0x49f8d) dump section rect, base, and per-column arrays
param($f,$tag)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s=$PSScriptRoot; $cdb="$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym="srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log="$s\colarr_$tag.log"; Remove-Item $log -ErrorAction SilentlyContinue
@'
bp mspts70+0x49f8d ".printf \"JI n=%d sect u=%d v=%d du=%d dv=%d  base u=%d v=%d du=%d dv=%d\\n\", esi, dwo(@r15), dwo(@r15+4), dwo(@r15+8), dwo(@r15+c), dwo(@r13), dwo(@r13+4), dwo(@r13+8), dwo(@r13+c); .if (esi >= 2) { .printf \"   bound %d %d  bottom %d %d\\n\", dwo(poi(@rsp+40)), dwo(poi(@rsp+40)+4), dwo(poi(@rsp+48)), dwo(poi(@rsp+48)+4) } .else { .printf \"   bound %d bottom %d\\n\", dwo(poi(@rsp+40)), dwo(poi(@rsp+48)) }; gc"
.printf "BREAKPOINTS SET\n"
g
'@ | Set-Content "$s\colarr.txt" -Encoding ascii
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
$p=$null
try{
 "Word $wpid started"
 $p=Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\colarr.txt`"" -WindowStyle Hidden -PassThru
 for($i=0;$i -lt 240;$i++){ Start-Sleep -Milliseconds 500; if((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)){break} }
 "set; opening"; $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat("$s\colarr_$tag.pdf",17); "exported"
} finally { if($p){Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue}; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }
Get-Content $log | ? { $_ -match '^JI|^   b' } | Select-Object -Unique

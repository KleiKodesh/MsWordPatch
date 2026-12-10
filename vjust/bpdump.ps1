# bpdump.ps1 <docx> <tag> : log per column in E: colBottom, limit, slack, every break point position and its usable flag (0 = usable)
param($f,$tag)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s=$PSScriptRoot; $cdb="$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym="srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log="$s\bpdump_$tag.log"; Remove-Item $log -ErrorAction SilentlyContinue
$c = @'
bp mspts70+0x4871b ".printf \"SL col=%d colBottom=%d limit=%d slack=%d\\n\", @r13d, dwo(poi(@rdi+20)+@r13*4), dwo(@rdi+2c), @r14d; gc"
bp mspts70+0x487bf "r $t0=0; .while (@$t0 < dwo(@rbp-19)) { .printf \"BP %d pos=%d skip=%d\\n\", @$t0, dwo(poi(@rbp-11)+@$t0*4), dwo(poi(@rbp-41)+@$t0*4); r $t0=@$t0+1 }; gc"
'@
"$c`n.printf `"BREAKPOINTS SET\n`"`ng" | Set-Content "$s\bpdump.txt" -Encoding ascii
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
$p=$null
try{
 "Word $wpid started"
 $p=Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\bpdump.txt`"" -WindowStyle Hidden -PassThru
 for($i=0;$i -lt 240;$i++){ Start-Sleep -Milliseconds 500; if((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)){break} }
 "set; opening"; $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat("$s\bpdump_$tag.pdf",17); "exported"
} finally { if($p){Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue}; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

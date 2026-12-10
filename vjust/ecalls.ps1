# ecalls.ps1 <docx> <tag> : every call of E: info ptr, n, bottoms ptr and first two bottoms (finds repeated calls on the same info)
param($f,$tag)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s=$PSScriptRoot; $cdb="$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym="srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log="$s\ecalls_$tag.log"; Remove-Item $log -ErrorAction SilentlyContinue
$c = @'
bp mspts70+0x4861c ".printf \"EC info=%p n=%d bot=%p b0=%d b1=%d limit=%d\\n\", @r8, dwo(@r8+10), poi(@r8+20), dwo(poi(@r8+20)), dwo(poi(@r8+20)+4), dwo(@r8+2c); gc"
'@
"$c`n.printf `"BREAKPOINTS SET\n`"`ng" | Set-Content "$s\ecalls.txt" -Encoding ascii
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
$p=$null
try{
 "Word $wpid started"
 $p=Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\ecalls.txt`"" -WindowStyle Hidden -PassThru
 for($i=0;$i -lt 240;$i++){ Start-Sleep -Milliseconds 500; if((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)){break} }
 "set; opening"; $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat("$s\ecalls_$tag.pdf",17); "exported"
} finally { if($p){Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue}; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

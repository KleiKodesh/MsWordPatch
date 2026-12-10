# dirlog.ps1 <docx> <tag> : E entry fswdir (edx, stored in the FSSH shift object) vs FsGetShiftOffset query fswdir (r8d) and who asks
param($f,$tag)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s=$PSScriptRoot; $cdb="$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym="srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log="$s\dirlog_$tag.log"; Remove-Item $log -ErrorAction SilentlyContinue
$c = @'
bp mspts70+0x4861c ".printf \"EC dir=%d n=%d limit=%d\\n\", @edx, dwo(@r8+10), dwo(@r8+2c); gc"
bp mspts70+0x30920 ".printf \"GS stored=%d query=%d from %y\\n\", dwo(@rdx+4), @r8d, poi(@rsp); gc"
'@
"$c`n.printf `"BREAKPOINTS SET\n`"`ng" | Set-Content "$s\dirlog.txt" -Encoding ascii
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
$p=$null
try{
 "Word $wpid started"
 $p=Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\dirlog.txt`"" -WindowStyle Hidden -PassThru
 for($i=0;$i -lt 240;$i++){ Start-Sleep -Milliseconds 500; if((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)){break} }
 "set; opening"; $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat("$s\dirlog_$tag.pdf",17); "exported"
} finally { if($p){Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue}; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

# kdump.ps1 <docx> <tag> : log every K call (band rect u,v,du,dv in pt*4096 and its shift) and every E entry
param($f,$tag)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s=$PSScriptRoot; $cdb="$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym="srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log="$s\kdump_$tag.log"; Remove-Item $log -ErrorAction SilentlyContinue
$c = @'
bp mspts70+0x4861c ".printf \"EC n=%d limit=%d sect u=%d v=%d du=%d dv=%d\\n\", dwo(@r8+10), dwo(@r8+2c), dwo(@r8), dwo(@r8+4), dwo(@r8+8), dwo(@r8+c); gc"
bp mspts70+0xbd174 ".printf \"K u=%d v=%d du=%d dv=%d shift=%d ret=%y\\n\", dwo(@r9), dwo(@r9+4), dwo(@r9+8), dwo(@r9+c), @r8d, poi(@rsp); gc"
'@
"$c`n.printf `"BREAKPOINTS SET\n`"`ng" | Set-Content "$s\kdump.txt" -Encoding ascii
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
$p=$null
try{
 "Word $wpid started"
 $p=Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\kdump.txt`"" -WindowStyle Hidden -PassThru
 for($i=0;$i -lt 240;$i++){ Start-Sleep -Milliseconds 500; if((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)){break} }
 "set; opening"; $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat("$s\kdump_$tag.pdf",17); "exported"
} finally { if($p){Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue}; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

# fmtargs.ps1 <docx> <tag> : wwlib!FserrFormatLine scalar inputs (stack args 5..14) for the first lines
param($f,$tag)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s=$PSScriptRoot; $cdb="$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym="srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log="$s\fmtargs_$tag.log"; Remove-Item $log -ErrorAction SilentlyContinue
$c = @'
r $t9=0
bp wwlib!FserrFormatLine ".if (@$t9 < 0n80) { r $t9=@$t9+1; .printf \"FL cp=%d a6=%d a8=%x a9=%d a10=%d a11=%d a12=%d a13=%d a14=%d i15=%d i16=%d i17=%d i18=%d\\n\", dwo(@rsp+28), dwo(@rsp+30), dwo(@rsp+40), dwo(@rsp+48), dwo(@rsp+50), dwo(@rsp+58), dwo(@rsp+60), dwo(@rsp+68), dwo(@rsp+70), dwo(@rsp+78), dwo(@rsp+80), dwo(@rsp+88), dwo(@rsp+90) }; gc"
'@
"$c`n.printf `"BREAKPOINTS SET\n`"`ng" | Set-Content "$s\fmtargs.txt" -Encoding ascii
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
. "$PSScriptRoot\..\tools\ownword.ps1"; $wpid=Get-OwnWordPid $w
$p=$null
try{
 "Word $wpid started"
 $p=Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\fmtargs.txt`"" -WindowStyle Hidden -PassThru
 for($i=0;$i -lt 240;$i++){ Start-Sleep -Milliseconds 500; if((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)){break} }
 "set; opening"; $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat("$s\fmtargs_$tag.pdf",17); "exported"
} finally { if($p){Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue}; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

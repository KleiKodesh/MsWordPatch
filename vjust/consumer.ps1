# consumer.ps1 <docx> <tag> : arm hw read bps on the per-column bottoms (and widths) arrays of one page; log reader rip + regs
param($f,$tag)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s=$PSScriptRoot; $cdb="$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym="srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log="$s\consumer_$tag.log"; Remove-Item $log -ErrorAction SilentlyContinue
@'
r $t9 = 0
bp mspts70+0x49f8d ".if (@$t9 == 0 & dwo(@r13+c) == 0n2560198 & esi == 2) { r $t9 = 1; r $t3 = poi(@rsp+48); r $t4 = poi(@rsp+40); .printf \"ARM bottoms %p widths %p\\n\", @$t3, @$t4; ba r4 @$t3 \".printf \\\"RD bottom0 \\\"; u @rip-8 L3; r rax,rcx,rdx,r8,r9,r10,r11; kc 3; gc\"; ba r4 @$t3+4 \".printf \\\"RD bottom1 \\\"; u @rip-8 L3; r rax,rcx,rdx,r8,r9,r10,r11; kc 3; gc\"; ba r4 @$t4 \".printf \\\"RD width0 \\\"; u @rip-8 L3; kc 3; gc\" }; gc"
.printf "BREAKPOINTS SET\n"
g
'@ | Set-Content "$s\consumer.txt" -Encoding ascii
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
$p=$null
try{
 "Word $wpid started"
 $p=Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\consumer.txt`"" -WindowStyle Hidden -PassThru
 for($i=0;$i -lt 240;$i++){ Start-Sleep -Milliseconds 500; if((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)){break} }
 "set; opening"; $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat("$s\consumer_$tag.pdf",17); "exported"
} finally { if($p){Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue}; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

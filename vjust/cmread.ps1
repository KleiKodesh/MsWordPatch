# cmread.ps1 <docx> : first FillCmSepFromSep store of the vjc field (+0x3C) arms a hw read bp on it; logs readers (module+offset) and stacks
param($f)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s=$PSScriptRoot; $cdb="$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym="srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log="$s\cmread.log"; Remove-Item $log -ErrorAction SilentlyContinue
@'
.reload
r $t5 = 0
bp wwlib!FillCmSepFromSep+0x161 ".if (@$t5 == 0 & dwo(@rbx+0x3c) == 3) { r $t5 = @rbx+0x3c; .printf \"ARM cmsep vjc at %p\\n\", @$t5; ba r4 @$t5 \".printf \\\"READ \\\"; ln @rip; kc 4; gc\" }; gc"
.printf "BREAKPOINTS SET\n"
g
'@ | Set-Content "$s\cmread.txt" -Encoding ascii
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
$p=$null
try{
 "Word $wpid started"
 $p=Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\cmread.txt`"" -WindowStyle Hidden -PassThru
 for($i=0;$i -lt 240;$i++){ Start-Sleep -Milliseconds 500; if((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)){break} }
 "set; opening"; $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat("$s\cmread.pdf",17); "exported"
} finally { if($p){Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue}; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

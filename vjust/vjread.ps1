# vjread.ps1 <docx> : hardware read breakpoint on the main thread's cached section vjc byte (TLS+0x8ED7) during open+export
param($f)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s=$PSScriptRoot; $cdb="$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym="srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log="$s\vjread.log"; Remove-Item $log -ErrorAction SilentlyContinue
@'
~0s
.reload
r $t1 = dwo(wwlib!dwTlsGT)
.printf "tls index %x\n", @$t1
r $t0 = poi(@$teb+0x1480+@$t1*8)
.printf "tls block %p, vjc byte now %x\n", @$t0, by(@$t0+0x8ed7)
ba r1 @$t0+0x8ed7 ".printf \"READ vjc=%x at \", by(@$t0+0x8ed7); ln @rip; .printf \"   from %y\\n\", poi(@rsp); gc"
.printf "BREAKPOINTS SET\n"
g
'@ | Set-Content "$s\vjread.txt" -Encoding ascii
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
try{
 "Word $wpid started"
 $p=Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\vjread.txt`"" -WindowStyle Hidden -PassThru
 for($i=0;$i -lt 240;$i++){ Start-Sleep -Milliseconds 500; if((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)){break} }
 "set; opening"; $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat("$s\vjread.pdf",17); "exported"
} finally { if($p){Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue}; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }
Select-String -Path $log -Pattern 'tls (index|block)' | % Line
Get-Content $log | ? { $_ -match '^READ' } | % { $_ -replace '\(\S+\)\s+','' -replace '\s+\|.*','' } | Group-Object | sort Count -desc | select -First 20 | % { "{0,5}x {1}" -f $_.Count,$_.Name }

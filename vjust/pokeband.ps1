# pokeband.ps1 <docx> <tag> : TEST ONLY - at every K call in mspts70 E (per-column shift bands) mirror the band's u inside the section; export
param($f,$tag)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s=$PSScriptRoot; $cdb="$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym="srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log="$s\pokeband_$tag.log"; Remove-Item $log -ErrorAction SilentlyContinue
$sites='0x4883f','0x488a0','0x488e0','0x4891c','0x48990'
$c = ($sites | % { "bp mspts70+$_ `".printf \`"K u=%d du=%d -> \`", dwo(@r9), dwo(@r9+8); ed @r9 (2*dwo(@rdi)+dwo(@rdi+8)-dwo(@r9)-dwo(@r9+8)); .printf \`"%d\\n\`", dwo(@r9); gc`"" }) -join "`n"
"$c`n.printf `"BREAKPOINTS SET\n`"`ng" | Set-Content "$s\pokeband.txt" -Encoding ascii
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
$p=$null
try{
 "Word $wpid started"
 $p=Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\pokeband.txt`"" -WindowStyle Hidden -PassThru
 for($i=0;$i -lt 240;$i++){ Start-Sleep -Milliseconds 500; if((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)){break} }
 "set; opening"; $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat("$s\pokeband_$tag.pdf",17); "exported"
} finally { if($p){Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue}; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

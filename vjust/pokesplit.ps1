# pokesplit.ps1 <docx> <tag> : TEST ONLY - move the first justify break point of each column to half its position (inside paragraph 1). Shows whether shifts apply per line.
param($f,$tag)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s=$PSScriptRoot; $cdb="$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym="srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log="$s\pokesplit_$tag.log"; Remove-Item $log -ErrorAction SilentlyContinue
$c = "bp mspts70+0x487bf `".printf \`"S n=%d p0=%d\\n\`", dwo(@rbp-19), dwo(poi(@rbp-11)); .if (dwo(@rbp-19) > 0) { ed poi(@rbp-11) (dwo(poi(@rbp-11))/2) }; gc`""
"$c`n.printf `"BREAKPOINTS SET\n`"`ng" | Set-Content "$s\pokesplit.txt" -Encoding ascii
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
$p=$null
try{
 "Word $wpid started"
 $p=Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\pokesplit.txt`"" -WindowStyle Hidden -PassThru
 for($i=0;$i -lt 240;$i++){ Start-Sleep -Milliseconds 500; if((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)){break} }
 "set; opening"; $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat("$s\pokesplit_$tag.pdf",17); "exported"
} finally { if($p){Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue}; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

# hookoff.ps1 <docx> <pdf> : hidden Word; force ftnlay.dll hooks off (gap Word's, run-in off) before opening; export
param($f,$o)
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
try{
$t=$w.Documents.Add(); $null=@($w.COMAddIns | % ProgId); for($i=0;$i -lt 60;$i++){ $m=(Get-Process -Id $wpid).Modules | ? ModuleName -eq "ftnlay.dll"; if($m){break}; Start-Sleep -Milliseconds 500 }; $t.Close(0); "Word $wpid, ftnlay: $($m.FileName)"
 if($m){ python -I "$PSScriptRoot\..\runin\call.py" $wpid $m.FileName FtnLayRemote 0 }
 $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat($o,17); "exported; hooks loaded now: " + ((Get-Process -Id $wpid).Modules | ? { $_.ModuleName -match "ftnlay|hebnum" } | % ModuleName); $d.Close(0)
} finally { $w.Quit(); Start-Sleep 1; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

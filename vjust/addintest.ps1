# addintest.ps1 <docx> <pdf> : hidden Word with the registered KleiKodesh add-in; checks vjfix.dll was loaded by the add-in, exports
param($f,$o,[int]$on=1)
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
try{
 "Word $wpid"
 foreach($a in $w.COMAddIns){ if($a.ProgId -match 'Klei'){ "COM add-in $($a.ProgId) connected=$($a.Connect)" } }
 $m=$null; for($i=0;$i -lt 40;$i++){ $m=(Get-Process -Id $wpid).Modules | ? ModuleName -eq 'vjfix.dll'; if($m){break}; Start-Sleep -Milliseconds 500 }
 "vjfix.dll loaded: $([bool]$m) $($m.FileName)"
 if($m){ python -I "$PSScriptRoot\..\runin\call.py" $wpid $m.FileName VjFixRemote $on }
 $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat($o,17); "exported"
 if($m){ python -I "$PSScriptRoot\..\runin\call.py" $wpid $m.FileName VjFixRemote $on }
 $d.Close(0)
} finally { $w.Quit(); Start-Sleep 1; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

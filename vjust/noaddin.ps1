# noaddin.ps1 <docx> <pdf> : export with every COM add-in disconnected first; lists native hook DLLs loaded
param($f,$o)
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
try{
 "Word $wpid"
 foreach($a in $w.COMAddIns){ "addin {0} connect={1}" -f $a.ProgId,$a.Connect; if($a.Connect){ try{$a.Connect=$false; "  -> disconnected"}catch{"  -> could not disconnect: $_"} } }
 "native hooks loaded: " + ((Get-Process -Id $wpid).Modules | ? { $_.ModuleName -match 'ftnlay|hebnum|hang|center' } | % ModuleName)
 $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat($o,17); "exported"; $d.Close(0)
} finally { $w.Quit(); Start-Sleep 1; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

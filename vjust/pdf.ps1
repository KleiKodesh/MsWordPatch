param($f,$o)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
"word pid " + (Get-Process WINWORD | Sort StartTime | select -Last 1).Id
try{ $d=$w.Documents.Open($f,$false,$true); "opened, pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat($o,17); "pdf"; $d.Close(0) } finally { $w.Quit() }

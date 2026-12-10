param($f)
$w=New-Object -ComObject Word.Application; $w.Visible=$false
"word pid: " + (Get-Process WINWORD | Sort StartTime | select -Last 1).Id
$d=$w.Documents.Open($f,$false,$true)
"pages: " + $d.ComputeStatistics(2)
"cols: " + $d.Sections(1).PageSetup.TextColumns.Count
"valign: " + $d.Sections(1).PageSetup.VerticalAlignment
$d.Close(0); $w.Quit()

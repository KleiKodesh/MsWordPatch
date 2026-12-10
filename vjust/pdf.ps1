param($f,$o)
$w=New-Object -ComObject Word.Application; $w.Visible=$false
try{ $d=$w.Documents.Open($f,$false,$true); $d.ExportAsFixedFormat($o,17); $d.Close(0) } finally { $w.Quit() }

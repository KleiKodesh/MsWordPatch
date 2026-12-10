param($f,$pg=4)
$w=New-Object -ComObject Word.Application; $w.Visible=$false
"word pid " + (Get-Process WINWORD | Sort StartTime | select -Last 1).Id
try{
$d=$w.Documents.Open($f,$false,$true)
$en=$d.GoTo(1,1,$pg+1).Start
$r=$d.GoTo(1,1,$pg); $prev=-1
for($i=0;$i -lt 80;$i++){
 $l=$r.GoTo(3,2,1); if($l.Start -le $prev -or $l.Start -ge $en){break}
 $x=$d.Range($l.Start,$l.Start)
 "{0,7:N1} x={1,6:N1}" -f $x.Information(6),$x.Information(5)
 $prev=$l.Start; $r=$l }
foreach($fn in $d.Footnotes){ if($fn.Reference.Information(3) -eq $pg){
 "fn {0} top {1:N1}" -f $fn.Index,$fn.Range.Information(6)}}
} finally { $d.Close(0); $w.Quit() }

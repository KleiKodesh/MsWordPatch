param($f,$pg=4)
$w=New-Object -ComObject Word.Application; $w.Visible=$false
$d=$w.Documents.Open($f,$false,$true)
"cols: " + $d.Sections(1).PageSetup.TextColumns.Count + "  pages: " + $d.ComputeStatistics(2)
$ps=$d.Sections(1).PageSetup; "pageH " + $ps.PageHeight + " bottomMargin " + $ps.BottomMargin
foreach($p in $d.Paragraphs){ $r=$p.Range
 if($r.Information(3) -ne $pg){continue}
 $e=$d.Range($r.End-1,$r.End-1)
 "{0,7:N1} {1,7:N1} x={2,6:N1}  {3}" -f $r.Information(6),$e.Information(6),$r.Information(5),($r.Text.Substring(0,[Math]::Min(25,$r.Text.Length)))
}
"--footnotes on page"
foreach($fn in $d.Footnotes){ $r=$fn.Range; if($r.Information(3) -ne $pg){continue}
 $e=$d.StoryRanges(2); "fn {0,7:N1} x={1,6:N1}" -f $r.Information(6),$r.Information(5)}
$d.Close(0); $w.Quit()

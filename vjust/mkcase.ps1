# mkcase.ps1 <outDocx> <rtl 0|1> <fn1Lines> <fn2Lines> : 2 columns, vertical Justified, a few paras per column
# (column break between), column 1 gets one footnote of fn1Lines lines, column 2 one of fn2Lines lines.
param($o,[int]$rtl,[int]$a,[int]$b)
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
try{
 $d=$w.Documents.Add(); $ps=$d.PageSetup; $ps.TextColumns.SetCount(2); $ps.VerticalAlignment=3
 $s=$d.Sections(1); if($rtl){ $ps.SectionDirection=0 } else { $ps.SectionDirection=1 }
 $r=$d.Content; $r.ParagraphFormat.ReadingOrder=[int](-not $rtl); $r.ParagraphFormat.SpaceAfter=0
 $t=("word " * 30).Trim()
 function P($txt){ $e=$d.Content; $e.InsertParagraphAfter(); $d.Paragraphs($d.Paragraphs.Count).Range.Text=$txt }
 $d.Paragraphs(1).Range.Text=$t; P $t; P $t
 $x=$d.Content; $x.Collapse(0); $x.Move(1,-1)|out-null; $x.InsertBreak(8)   # column break
 P $t; P $t; P $t
 $fn=$d.Footnotes.Add($d.Paragraphs(1).Range.Characters(3)); $fn.Range.Text=(("note1 " * 12).Trim() + "`r") * $a -replace "`r$",""
 $last=$d.Paragraphs($d.Paragraphs.Count).Range
 $fn=$d.Footnotes.Add($d.Range($last.Start+2,$last.Start+2)); $fn.Range.Text=(("note2 " * 12).Trim() + "`r") * $b -replace "`r$",""
 "pages " + $d.ComputeStatistics(2) + " word $wpid"
 $d.SaveAs2($o,16); $d.ExportAsFixedFormat(($o -replace '\.docx$','.pdf'),17); $d.Close(0)
} finally { $w.Quit(); Start-Sleep 1; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

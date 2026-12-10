# mkeng.ps1 <in> <outDocx> <outPdf> - English/LTR copy made inside hidden Word, then PDF
param($f,$o,$pdf)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
"word pid " + (Get-Process WINWORD | Sort StartTime | select -Last 1).Id
try{
 $d=$w.Documents.Open($f,$false,$false); "opened"
 $heb=-join (0x05D0..0x05EA | % {[char]$_} | ? {"$_" -ne [char]0x05EB}); $lat="abgdhozhtikklmmnnsappccqrst"
 foreach($s in $d.StoryRanges){
  for($i=0;$i -lt $heb.Length;$i++){ $r=$s.Duplicate; $r.Find.Execute([string]$heb[$i],$true,$false,$false,$false,$false,$true,0,$false,[string]$lat[$i],2)|out-null }
  $s.ParagraphFormat.ReadingOrder=1; $s.ParagraphFormat.Alignment=3
  $s.Font.SizeBi=$s.Font.Size }
 "replaced"
 foreach($sec in $d.Sections){ $sec.PageSetup.SectionDirection=1 }
 $d.SaveAs2($o,16); "saved"; $d.ExportAsFixedFormat($pdf,17); "pdf"; $d.Close(0)
} finally { $w.Quit() }

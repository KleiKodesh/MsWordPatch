# gaprule.ps1 : hidden Word, bug.docx copy set to Top; prints paragraph 3's first line top for pairs of (space after above, space before) - shows Word uses the larger, not the sum
. "c:\Users\Public\Documents\KleiKodeshProject\KleiKodeshVsto\MsWordPatch\tools\ownword.ps1"
$sp="C:\Users\Admin\AppData\Local\Temp\claude\s\423048256150\scratchpad"
Copy-Item "c:\Users\Public\Documents\KleiKodeshProject\KleiKodeshVsto\MsWordPatch\vjust\bug.docx" "$sp\gr.docx" -Force
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0; $wpid=Get-OwnWordPid $w
try{
 $d=$w.Documents.Open("$sp\gr.docx"); $w.ActiveWindow.View.Type=3
 $d.Sections(1).PageSetup.VerticalAlignment=0; "top set"
 $p=$d.Paragraphs(3); $q=$d.Paragraphs(2)
 function T(){ $null=$d.ComputeStatistics(2); for($i=0;$i -lt 20;$i++){ try { return [math]::Round($p.Range.Characters(1).Information(6),2) } catch { Start-Sleep -Milliseconds 300 } } }
 "prev SA=$($q.SpaceAfter) cur SB=$($p.SpaceBefore) text='$($q.Range.Text.Length) chars'"
 foreach($c in @(@(8,0),@(8,3),@(8,8),@(8,11),@(0,0),@(0,3),@(3,3),@(5,2))){
   $q.SpaceAfter=$c[0]; $p.SpaceBefore=$c[1]; "SA=$($c[0]) SB=$($c[1]) -> top $(T)" }
 $d.Close(0)
}finally{$w.Quit(); Start-Sleep 1; Stop-Process -Id $wpid -ErrorAction SilentlyContinue}

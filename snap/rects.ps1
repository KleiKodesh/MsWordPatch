# rects.ps1 <docx> [page=1] : hidden Word; Pages(n).Rectangles with type, position and each line's top/height (layout measurement for the snap)
param($f,[int]$pg=1)
[Console]::OutputEncoding=[Text.Encoding]::UTF8
. "$PSScriptRoot\..\tools\ownword.ps1"
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0; $wpid=Get-OwnWordPid $w
try{
 "Word $wpid"
 $d=$w.Documents.Open($f,$false,$true); $win=$d.ActiveWindow; $win.View.Type=3
 $sw=[Diagnostics.Stopwatch]::StartNew()
 $p=$win.Panes(1).Pages($pg); "page $pg rects $($p.Rectangles.Count)"
 foreach($r in $p.Rectangles){
  $ls=$r.Lines; "rect type=$($r.RectangleType) left=$($r.Left) top=$($r.Top) w=$($r.Width) h=$($r.Height) lines=$($ls.Count) story=$($r.Range.StoryType)"
  $n=$ls.Count; foreach($i in 1,2,($n-1),$n){ if($i -ge 1 -and $i -le $n){ $l=$ls.Item($i); "   line $i top=$($l.Top) h=$($l.Height) left=$($l.Left) cp=$($l.Range.Start)" } }
 }
 "ms $($sw.ElapsedMilliseconds)"
 $d.Close(0)
} finally { $w.Quit(); Start-Sleep 1; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

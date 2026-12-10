# test2.ps1 : hangfirst.dll window test. P1 RTL Hebrew, P2 LTR English, both justified with hanging indent 40pt.
# -window k (0 = DLL not loaded). Renders page 1 to test2_<k>.png and prints hook counters.
param([int]$window = 1)
$s = $PSScriptRoot
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  Write-Host "Word $wpid, window $window"
  if ($window) { python "$s\..\runin\call.py" $wpid "$s\hangfirst.dll" HangFirstConfigure $window; if ($env:HF_PROBE) { python "$s\..\runin\call.py" $wpid "$s\hangfirst.dll" HangFirstProbe $env:HF_PROBE } }
  $d = $w.Documents.Add()
  $heb = ((([string][char]0x05E9 + [char]0x05DC + [char]0x05D5 + [char]0x05DD + ' ') * 60)).Trim()
  $eng = ('word ' * 60).Trim()
  $d.Content.Text = "$heb`r$eng`r$eng"
  $d.Paragraphs(1).ReadingOrder = 0; $d.Paragraphs(2).ReadingOrder = 1
  $d.Paragraphs(3).ReadingOrder = 1
  $lefts = 40.1, 40.2, 40   # k=1 marker, k=2 marker, plain hanging
  for ($i = 1; $i -le 3; $i++) { $p = $d.Paragraphs($i); $p.Alignment = 3; $p.FirstLineIndent = -40; $p.LeftIndent = [single]$lefts[$i-1]; $p.SpaceAfter = 6 }
  $d.Repaginate()
  Write-Host "render..."
  $w.ActiveWindow.View.Type = 3
  $bits = [byte[]]$w.ActiveWindow.Panes(1).Pages(1).EnhMetaFileBits
  Add-Type -AssemblyName System.Drawing
  $ms = New-Object IO.MemoryStream(,$bits); $mf = New-Object Drawing.Imaging.Metafile($ms)
  $bmp = New-Object Drawing.Bitmap 1700, 900; $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::White)
  $g.DrawImage($mf, (New-Object Drawing.Rectangle 0, 0, 1700, 2200))
  if ($window) { python "$s\..\runin\call.py" $wpid "$s\hangfirst.dll" HangFirstCount 0; python "$s\..\runin\call.py" $wpid "$s\hangfirst.dll" HangFirstCount 1 }
  $out = "$s\test2_$window$env:HF_PROBE.png"; $bmp.Save($out); Write-Host "saved $out"
} finally {
  try { $w.Quit([ref]0) } catch {}
  Start-Sleep 1; Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}





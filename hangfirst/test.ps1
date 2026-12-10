# test.ps1 : hidden Word + hangfirst.dll (mode = which dur arg: 10, 12, 1012; 0 = no DLL). Renders page 1 to test_<mode>.png.
# P1 = RTL Hebrew justified, P2 = LTR English justified.
param([int]$mode = 10)
$s = $PSScriptRoot
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  Write-Host "Word $wpid, mode $mode"
  if ($mode) {
    python "$s\..\runin\call.py" $wpid "$s\hangfirst.dll" HangFirstConfigure 720
    if ($env:HF_ALL) { python "$s\..\runin\call.py" $wpid "$s\hangfirst.dll" HangFirstAll 1 }
  }
  $d = $w.Documents.Add()
  $heb = ((([string][char]0x05E9 + [char]0x05DC + [char]0x05D5 + [char]0x05DD + ' ') * 30)).Trim()
  $eng = ('word ' * 60).Trim()
  $d.Content.Text = "$heb`r$eng"
  $d.Paragraphs(1).ReadingOrder = 0; $d.Paragraphs(1).Alignment = 3
  $d.Paragraphs(2).ReadingOrder = 1; $d.Paragraphs(2).Alignment = 3
  $d.Content.ParagraphFormat.SpaceAfter = 6
  $d.Repaginate()
  Write-Host "render..."
  $w.ActiveWindow.View.Type = 3
  $bits = [byte[]]$w.ActiveWindow.Panes(1).Pages(1).EnhMetaFileBits
  Add-Type -AssemblyName System.Drawing
  $ms = New-Object IO.MemoryStream(,$bits); $mf = New-Object Drawing.Imaging.Metafile($ms)
  $bmp = New-Object Drawing.Bitmap 850, 300; $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::White)
  $g.DrawImage($mf, (New-Object Drawing.Rectangle 0, 0, 850, 1100))
  if ($mode) { python "$s\..\runin\call.py" $wpid "$s\hangfirst.dll" HangFirstCount 0; python "$s\..\runin\call.py" $wpid "$s\hangfirst.dll" HangFirstCount 1 }
  $out = "$s\test_$mode.png"; $bmp.Save($out); Write-Host "saved $out"
} finally {
  try { $w.Quit([ref]0) } catch {}
  Start-Sleep 1; Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}




# test.ps1 : Distribute paragraph's last line vs. the same words centered. Arg: inject (1/0)
param([int]$inject = 1)
$s = $PSScriptRoot
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  Write-Host "Word $wpid, inject=$inject"
  if ($inject) { python "$s\..\hook\inject.py" $wpid "$s\centerlast.dll" }
  $d = $w.Documents.Add()
  $tail = 'alpha beta gamma'
  $d.Content.Text = (('word ' * 23) + $tail) + "`r" + $tail
  $d.Paragraphs(1).Format.Alignment = 4   # distribute
  $d.Paragraphs(2).Format.Alignment = 1   # center (reference)
  $d.Repaginate()
  $w.ActiveWindow.View.Type = 3
  $bits = [byte[]]$w.ActiveWindow.Panes(1).Pages(1).EnhMetaFileBits
  Add-Type -AssemblyName System.Drawing
  $ms = New-Object IO.MemoryStream(,$bits); $mf = New-Object Drawing.Imaging.Metafile($ms)
  $bmp = New-Object Drawing.Bitmap 850, 300; $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::White)
  $g.DrawImage($mf, (New-Object Drawing.Rectangle 0, 0, 850, 1100))
  $out = "$s\shot$inject.png"; $bmp.Save($out); "saved $out"} finally { $w.Quit([ref]0); Start-Sleep 1; Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue }


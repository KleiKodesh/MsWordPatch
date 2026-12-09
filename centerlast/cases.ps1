# cases.ps1 : Hebrew RTL, table cell, 2 columns, one-line paragraph - all Distribute. Arg: inject (1/0). Saves cases<inject>.png
param([int]$inject = 1)
$s = $PSScriptRoot
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  Write-Host "Word $wpid, inject=$inject"
  if ($inject) { python "$s\..\hook\inject.py" $wpid "$s\centerlast.dll" }
  $d = $w.Documents.Add()
  $heb = -join ([char[]](0x05D1,0x05E8,0x05D0,0x05E9,0x05D9,0x05EA,0x20))
  $end = -join ([char[]](0x05E1,0x05D5,0x05E3,0x20,0x05D3,0x05D1,0x05E8))
  $r = $d.Content
  $r.Text = "1. " + ($heb * 22) + $end + "`r" + "2. short one-line paragraph`r" + "3. cell`r" + "4. " + ('word ' * 30) + "end end`r"
  $p1 = $d.Paragraphs(1); $p1.Range.ParagraphFormat.ReadingOrder = 0   # RTL
  $p1.Range.LanguageID = 1037; $p1.Range.Font.BoldBi = 0
  foreach ($i in 1..4) { $d.Paragraphs($i).Format.Alignment = 4 }
  $t = $d.Tables.Add($d.Paragraphs(3).Range, 1, 2)
  $t.Cell(1,1).Range.Text = ('cell text ' * 8) + 'tail'; $t.Cell(1,1).Range.ParagraphFormat.Alignment = 4
  $t.Borders.Enable = 1
  $sec = $d.Range($d.Paragraphs($d.Paragraphs.Count).Range.Start, $d.Content.End)
  $sec.InsertBreak(3) | Out-Null   # continuous section break before para 4
  $d.PageSetup.TextColumns.SetCount(2)   # whole document in 2 columns
  $d.Repaginate(); $w.ActiveWindow.View.Type = 3
  Add-Type -AssemblyName System.Drawing
  $bits = [byte[]]$w.ActiveWindow.Panes(1).Pages(1).EnhMetaFileBits
  $mf = New-Object Drawing.Imaging.Metafile((New-Object IO.MemoryStream(,$bits)))
  $bmp = New-Object Drawing.Bitmap 850, 500; $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::White)
  $g.DrawImage($mf, (New-Object Drawing.Rectangle 0, 0, 850, 1100)); $bmp.Save("$s\cases$inject.png"); Write-Host "saved $s\cases$inject.png"
} finally { Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue }


# addintest.ps1 : hidden Word with the registered KleiKodesh add-in, HangingWindowMode=$mode for the run (user's value
# restored after). Checks the add-in loaded hangwin.dll, then does what FirstWordHanging.ApplyClean does over COM
# (W = start of paragraph -> after the first space; first = -W, left = W + 0.1pt * k) and renders page 1.
# P1 Hebrew RTL k=1, P2 English LTR k=2, P3 plain hanging (must stay a normal hanging indent).
param([int]$mode = 1, [double]$wscale = 1, [switch]$edit)
$s = $PSScriptRoot
$key = 'HKCU:\Software\VB and VBA Program Settings\KleiKodesh\DocDesign'
$old = (Get-ItemProperty $key -Name HangingWindowMode -ErrorAction SilentlyContinue).HangingWindowMode
if (-not (Test-Path $key)) { New-Item $key -Force | Out-Null }
Set-ItemProperty $key HangingWindowMode "$mode"
Write-Host "HangingWindowMode=$mode (user's was '$old')"
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word with the add-in..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  Start-Sleep 3
  $m = (Get-Process -Id $wpid).Modules | Where-Object { $_.ModuleName -match 'hangwin' } | ForEach-Object FileName
  Write-Host "Word ${wpid}: hangwin.dll loaded = $([bool]$m) $m"
  $d = $w.Documents.Add()
  $heb = ((([string][char]0x05D1 + [char]0x05E8 + [char]0x05D0 + [char]0x05E9 + [char]0x05D9 + [char]0x05EA + ' ') +
           (([string][char]0x05E9 + [char]0x05DC + [char]0x05D5 + [char]0x05DD + ' ') * 60))).Trim()
  $eng = 'Beginning ' + ('word ' * 60).Trim()
  $d.Content.Text = "$heb`r$eng`r$eng"
  $d.Paragraphs(1).ReadingOrder = 0; $d.Paragraphs(2).ReadingOrder = 1; $d.Paragraphs(3).ReadingOrder = 1
  foreach ($p in $d.Paragraphs) { $p.Alignment = 3; $p.SpaceAfter = 6 }
  $d.Repaginate(); $w.ActiveWindow.View.Type = 3
  $ks = 1, 2
  for ($i = 1; $i -le 2; $i++) {
    $p = $d.Paragraphs($i)
    $a = $p.Range; $a.Collapse(1)
    $b = $p.Range; $b.Collapse(1); [void]$b.MoveUntil(' '); [void]$b.Move()
    $x0 = [single]$a.Information(5); $x1 = [single]$b.Information(5)
    $wpt = [math]::Round([math]::Abs($x1 - $x0) * 20) / 20
    Write-Host ("P{0}: x0={1} x1={2} W={3}pt k={4}" -f $i, $x0, $x1, $wpt, $ks[$i-1])
    $wpt = [math]::Round($wpt * $wscale * 20) / 20; $p.FirstLineIndent = -$wpt; $p.LeftIndent = [single]($wpt + 0.1 * $ks[$i-1])
  }
  $d.Paragraphs(3).FirstLineIndent = -40; $d.Paragraphs(3).LeftIndent = 40
  $d.Repaginate()
  foreach ($q in 0..4) { python "$s\..\runin\call.py" $wpid "C:\Users\Public\Documents\KleiKodeshProject\KleiKodeshVsto\bin\Debug\hangwin.dll" HangWinCount $q }
  $pdf = "$s\addin$mode.pdf"; $d.ExportAsFixedFormat($pdf, 17); Write-Host "exported $pdf"
  & "C:\Program Files\gs\gs10.06.0\bin\gswin64c.exe" -q -dNOPAUSE -dBATCH -sDEVICE=png16m -r100 -dFirstPage=1 -dLastPage=1 "-sOutputFile=$s\addin${mode}_pdf.png" $pdf
  Write-Host "rendered $s\addin${mode}_pdf.png"
  if ($edit) {
    $r = $d.Paragraphs(2).Range; $r.Collapse(1); $r.InsertBefore('Extra')
    $d.Repaginate()
    Write-Host ("after edit: P1 left={0} first={1}  P2 left={2} first={3}" -f $d.Paragraphs(1).LeftIndent, $d.Paragraphs(1).FirstLineIndent, $d.Paragraphs(2).LeftIndent, $d.Paragraphs(2).FirstLineIndent)
    $pdf2 = "$s\addin${mode}_edit.pdf"; $d.ExportAsFixedFormat($pdf2, 17)
    & "C:\Program Files\gs\gs10.06.0\bin\gswin64c.exe" -q -dNOPAUSE -dBATCH -sDEVICE=png16m -r100 -dFirstPage=1 -dLastPage=1 "-sOutputFile=$s\addin${mode}_edit.png" $pdf2
    Write-Host "rendered $s\addin${mode}_edit.png"
  }
  Add-Type -AssemblyName System.Drawing
  $bits = [byte[]]$w.ActiveWindow.Panes(1).Pages(1).EnhMetaFileBits
  $mf = New-Object Drawing.Imaging.Metafile((New-Object IO.MemoryStream(,$bits)))
  $bmp = New-Object Drawing.Bitmap 1700, 900; $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::White)
  $g.DrawImage($mf, (New-Object Drawing.Rectangle 0, 0, 1700, 2200)); $bmp.Save("$s\addin$mode.png"); Write-Host "saved $s\addin$mode.png"
} finally {
  try { $w.Quit([ref]0) } catch {}
  Start-Sleep 1; Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
  if ($null -eq $old) { Remove-ItemProperty $key -Name HangingWindowMode -ErrorAction SilentlyContinue } else { Set-ItemProperty $key HangingWindowMode $old }
  Write-Host "setting restored"
}


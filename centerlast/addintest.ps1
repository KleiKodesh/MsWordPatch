# addintest.ps1 : hidden Word with the registered KleiKodesh add-in in clean mode; checks centerlast.dll is loaded
# by the add-in and that a Distribute paragraph's last line renders centered (page image -> addin.png).
# Sets CenterLastLineMode=1 for the run and restores the user's value afterwards.
param([int]$mode = 1)
$s = $PSScriptRoot
$key = 'HKCU:\Software\VB and VBA Program Settings\KleiKodesh\DocDesign'
$old = (Get-ItemProperty $key -Name CenterLastLineMode -ErrorAction SilentlyContinue).CenterLastLineMode
if (-not (Test-Path $key)) { New-Item $key -Force | Out-Null }
Set-ItemProperty $key CenterLastLineMode "$mode"
Write-Host "CenterLastLineMode=$mode (user's was '$old')"
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  Start-Sleep 3
  $m = (Get-Process -Id $wpid).Modules | Where-Object { $_.ModuleName -match 'centerlast' } | ForEach-Object FileName
  Write-Host "Word ${wpid}: centerlast.dll loaded = $([bool]$m) $m"
  $d = $w.Documents.Add(); $tail = 'alpha beta gamma'
  $d.Content.Text = (('word ' * 23) + $tail) + "`r" + $tail
  $d.Paragraphs(1).Format.Alignment = 4; $d.Paragraphs(2).Format.Alignment = 1
  $d.Repaginate(); $w.ActiveWindow.View.Type = 3
  Add-Type -AssemblyName System.Drawing
  $bits = [byte[]]$w.ActiveWindow.Panes(1).Pages(1).EnhMetaFileBits
  $mf = New-Object Drawing.Imaging.Metafile((New-Object IO.MemoryStream(,$bits)))
  $bmp = New-Object Drawing.Bitmap 850, 300; $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::White)
  $g.DrawImage($mf, (New-Object Drawing.Rectangle 0, 0, 850, 1100)); $bmp.Save("$s\addin$mode.png"); Write-Host "saved $s\addin$mode.png"
} finally {
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
  if ($null -eq $old) { Remove-ItemProperty $key -Name CenterLastLineMode -ErrorAction SilentlyContinue } else { Set-ItemProperty $key CenterLastLineMode $old }
  Write-Host "setting restored"
}

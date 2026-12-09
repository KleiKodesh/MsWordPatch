# fnfresh.ps1 : are footnote marks drawn with the saved style when Word starts fresh? (screenshot)
# Temporarily sets the saved style to gershayim (footnotes included), restores the previous values afterwards.
param([string]$Shots = (Join-Path $PSScriptRoot 'shots'))
. (Join-Path $PSScriptRoot 'shotwin.ps1')
$key = 'HKCU:\Software\VB and VBA Program Settings\KleiKodesh\DocDesign'
$saved = @{}; foreach ($n in 'HebNumMarks','HebNumFootnoteMarksNone') { $saved[$n] = (Get-ItemProperty $key -Name $n -ErrorAction SilentlyContinue).$n }
New-Item -Force -Path $key -ErrorAction SilentlyContinue | Out-Null
Set-ItemProperty $key HebNumMarks '1'; Set-ItemProperty $key HebNumFootnoteMarksNone '0'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$w.Visible = $true; $w.WindowState = 1
try {
  $d = $w.Documents.Add(); $d.Content.ParagraphFormat.ReadingOrder = 0
  $d.Sections(1).Range.FootnoteOptions.NumberStyle = 45
  $d.Sections(1).Range.FootnoteOptions.StartingNumber = 392
  foreach ($i in 1..3) { $e = $d.Range($d.Content.End-1, $d.Content.End-1); $e.InsertAfter(" note$i"); $e.Collapse(0); [void]$d.Footnotes.Add($e) }
  $w.ActiveWindow.View.SeekView = 0; Start-Sleep 2
  Save-WindowShot (Get-Process -Id $wpid).MainWindowHandle (Join-Path $Shots 'footnote-fresh-gershayim.png')
} finally {
  try { $d.Close(0); $w.Quit() } catch { Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue }
  foreach ($n in $saved.Keys) { if ($null -eq $saved[$n]) { Remove-ItemProperty $key -Name $n -ErrorAction SilentlyContinue } else { Set-ItemProperty $key $n $saved[$n] } }
  Write-Host "settings restored; Word $wpid closed"
}

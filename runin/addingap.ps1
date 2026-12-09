# addingap.ps1 : end-to-end through the registered KleiKodesh add-in (no injection). For each setting, writes the
# add-in's registry values, starts a hidden Word (the add-in loads ftnlay.dll and applies them), builds a doc with
# 12 footnotes in 2 columns, reads the footnote x positions over COM, saves as PDF and reads the x positions there.
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$key = 'HKCU:\Software\VB and VBA Program Settings\KleiKodesh\DocDesign'
$old = Get-ItemProperty $key -ErrorAction SilentlyContinue
$out = Join-Path $PSScriptRoot 'pdfout'; New-Item -ItemType Directory -Force $out | Out-Null
function Run($label, $on, $twips) {
  New-Item $key -Force | Out-Null
  Set-ItemProperty $key FtnGapEnabled "$on"; Set-ItemProperty $key FtnGapTwips "$twips"
  Write-Host "== $label : starting hidden Word..."
  $before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
  $w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
  $wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
  try {
    Start-Sleep 3
    $m = (Get-Process -Id $wpid).Modules | Where-Object { $_.ModuleName -eq 'ftnlay.dll' }
    Write-Host "   ftnlay.dll loaded: $([bool]$m)  $($m.FileName)"
    $d = $w.Documents.Add()
    for ($i = 1; $i -le 12; $i++) {
      $d.Content.InsertParagraphAfter(); $d.Paragraphs.Last.Range.InsertAfter("Line $i."); $e = $d.Content.End - 1
      $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i short."
    }
    $d.Sections(1).Range.FootnoteOptions.LayoutColumns = 2
    $d.Repaginate()
    $xs = @(); foreach ($k in 1..12) { $xs += $d.Footnotes.Item($k).Range.Information(5) }
    Write-Host ("   COM x: {0}" -f (($xs | Sort-Object -Unique) -join ' / '))
    $pdf = Join-Path $out "$label-export.pdf"; Remove-Item $pdf -ErrorAction SilentlyContinue
    Write-Host "   exporting PDF..."; $d.SaveAs2([string]$pdf, 17)
    python (Join-Path $PSScriptRoot 'pdfx.py') $pdf | ForEach-Object { Write-Host "   export $_" }
    $d.Close(0)
  } finally { Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "   stopped Word $wpid" }
}
try {
  Run 'off' 0 720
  Run 'gap0' 1 0
  Run 'gap1440' 1 1440
} finally {
  foreach ($n in 'FtnGapEnabled','FtnGapTwips') {
    if ($old -and $old.PSObject.Properties[$n]) { Set-ItemProperty $key $n $old.$n } else { Remove-ItemProperty $key $n -ErrorAction SilentlyContinue }
  }
  Write-Host "registry restored"
}

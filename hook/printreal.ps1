# DEAD END (FINDINGS 12): hangs in hidden Word and can leave the default printer switched. Don't run unattended.
# printreal.ps1 : real print path. Hidden Word (add-in loads hebnum.dll) prints a page with Hebrew numbers past 392
# through the "Microsoft Print to PDF" driver to a file, then dumps the PDF text.
# Word's ActivePrinter also sets the Windows default printer, so the old default is restored in finally.
# A watchdog stops only this Word (by PID) after 120 s.
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$pdf = Join-Path $PSScriptRoot 'printout\print-real.pdf'
New-Item -ItemType Directory -Force (Split-Path $pdf) | Out-Null; Remove-Item $pdf -ErrorAction SilentlyContinue
$oldDefault = (Get-CimInstance Win32_Printer | Where-Object Default).Name
Write-Host "default printer now: $oldDefault"
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$dog = Start-Process powershell -WindowStyle Hidden -PassThru -ArgumentList "-NoProfile -Command Start-Sleep 120; Stop-Process -Id $wpid -Force"
Write-Host "Word $wpid, watchdog $($dog.Id)"
try {
  $d = $w.Documents.Add()
  $pn = $d.Sections(1).Footers(1).PageNumbers; $pn.NumberStyle = 45; $pn.RestartNumberingAtSection = $true; $pn.StartingNumber = 500
  [void]$d.Sections(1).Footers(1).Range.Fields.Add($d.Sections(1).Footers(1).Range, 33, "\* hebrew1", $false)
  $d.Content.Text = "FLD "
  foreach ($n in 393,5787) { [void]$d.Fields.Add($d.Range($d.Content.End-1,$d.Content.End-1), -1, "= $n \* hebrew1", $false); $d.Content.InsertAfter(" | ") }
  $d.Content.InsertParagraphAfter(); $start = $d.Content.End-1; $d.Content.InsertAfter("item a`ritem b")
  $lt = $d.ListTemplates.Add($false); $lv = $lt.ListLevels(1); $lv.NumberStyle = 45; $lv.NumberFormat = "%1."; $lv.StartAt = 5787
  $d.Range($start, $d.Content.End-1).ListFormat.ApplyListTemplate($lt, $false)
  $d.Footnotes.NumberStyle = 45; $d.Footnotes.StartingNumber = 500
  [void]$d.Footnotes.Add($d.Range($d.Content.End-1,$d.Content.End-1), [Type]::Missing, "note")
  [void]$d.Fields.Update()
  Write-Host "switching Word to Microsoft Print to PDF..."
  $w.ActivePrinter = "Microsoft Print to PDF"
  Write-Host "printing to $pdf ..."
  $d.PrintOut($false, $false, 0, $pdf, '', '', 0, 1, '', 0, $true)
  for ($i = 0; $i -lt 60 -and -not ((Test-Path $pdf) -and (Get-Item $pdf).Length -gt 0); $i++) { Start-Sleep -Milliseconds 500 }
  Start-Sleep 2
  if (Test-Path $pdf) { python (Join-Path $PSScriptRoot 'pdftext.py') $pdf } else { Write-Host "NO PDF" }
  $d.Close(0)
} finally {
  $cur = (Get-CimInstance Win32_Printer | Where-Object Default).Name
  if ($cur -ne $oldDefault) {
    Get-CimInstance Win32_Printer | Where-Object Name -eq $oldDefault | Invoke-CimMethod -MethodName SetDefaultPrinter | Out-Null
    Write-Host "default printer restored: $((Get-CimInstance Win32_Printer | Where-Object Default).Name)"
  } else { Write-Host "default printer unchanged: $cur" }
  Stop-Process -Id $dog.Id -Force -ErrorAction SilentlyContinue
  Write-Host "stopping Word $wpid"
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}


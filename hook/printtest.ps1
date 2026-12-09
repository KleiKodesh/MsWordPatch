# printtest.ps1 : is the hook real output, not only screen? Hidden Word + injected hebnum.dll; a doc with numbers
# past 392 in fields, list numbering, footnote marks and PAGE in the footer. Reads them over COM, then exports to PDF
# (ExportAsFixedFormat) and prints through "Microsoft Print to PDF" (real print path), and dumps both PDFs' text.
# -NoHook runs the same without the DLL (baseline: Word's own output).
param([switch]$NoHook, [switch]$Print, [switch]$Show)  # -Show: build doc in a visible Word and leave it open for a manual print  # -Print: hangs in hidden Word (2026-12-10), see FINDINGS
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$dll = Join-Path $PSScriptRoot 'hebnum.dll'
$out = Join-Path $PSScriptRoot 'printout'; New-Item -ItemType Directory -Force $out | Out-Null
$tag = if ($NoHook) { 'nohook' } else { 'hook' }
$exp = Join-Path $out "export-$tag.pdf"; $prn = Join-Path $out "print-$tag.pdf"
Remove-Item $exp,$prn -ErrorAction SilentlyContinue
Write-Host "starting hidden Word..."
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  if ($Show) { $NoHook = $true; $w.Visible = $true }  # the registered add-in loads hebnum.dll
  if (-not $NoHook) { Write-Host "injecting into Word $wpid..."; python -I (Join-Path $PSScriptRoot 'inject.py') $wpid $dll }
  $d = $w.Documents.Add()
  $s = $d.Sections(1)
  Write-Host "page numbers: hebrew1 from 500 in footer"
  $pn = $s.Footers(1).PageNumbers; $pn.NumberStyle = 45; $pn.RestartNumberingAtSection = $true; $pn.StartingNumber = 500
  $fr = $s.Footers(1).Range; $fr.Text = "PG "
  [void]$fr.Fields.Add($s.Footers(1).Range.Characters.Last, 33, "\* hebrew1", $false)
  Write-Host "fields 393 500 5787"
  $r = $d.Content; $r.Text = "FLD "
  foreach ($n in 393,500,5787) {
    [void]$d.Fields.Add($d.Range($d.Content.End-1,$d.Content.End-1), -1, "= $n \* hebrew1", $false)
    $d.Content.InsertAfter(" | ")
  }
  Write-Host "list numbering hebrew1 from 390 (12 items, to 401; StartAt above 392 is refused)"
  $d.Content.InsertParagraphAfter()
  $lt = $d.ListTemplates.Add($false); $lv = $lt.ListLevels(1); $lv.NumberStyle = 45; $lv.StartAt = 390; $lv.NumberFormat = "%1."
  $start = $d.Content.End-1
  $d.Content.InsertAfter(((1..12 | % { "item $_" }) -join "`r"))
  $lr = $d.Range($start, $d.Content.End-1)
  $lr.ListFormat.ApplyListTemplate($lt, $false)
  Write-Host "footnotes hebrew1 from 500 (2 notes)"
  $d.Content.InsertParagraphAfter()
  $fo = $d.Footnotes; $fo.NumberStyle = 45; $fo.StartingNumber = 500
  foreach ($t in 'note one','note two') { [void]$d.Footnotes.Add($d.Range($d.Content.End-1,$d.Content.End-1), [Type]::Missing, $t) }
  [void]$d.Fields.Update(); $d.Repaginate()
  Write-Host "--- COM ---"
  Write-Host ("fields : " + (@($d.Fields | Where-Object { $_.Type -eq 34 } | ForEach-Object { $_.Result.Text }) -join ', '))
  Write-Host ("list   : " + (@($d.ListParagraphs | ForEach-Object { $_.Range.ListFormat.ListString }) -join ', '))
  Write-Host ("page   : " + $s.Footers(1).Range.Fields(1).Result.Text)
  if ($Show) { $w.Activate(); Write-Host "Word $wpid left open: print it with Ctrl+P"; $keep = $true; return }
  Write-Host "fnotes : $(@($d.Footnotes | % { $_.Reference.Text }) -join ', ')"; Write-Host "saving as PDF..."
  $d.SaveAs2([string]$exp, 17)
  if ($Print) {
  Write-Host "printing to Microsoft Print to PDF (not set as system default)..."
  $wb = $w.WordBasic
  [void]$wb.GetType().InvokeMember('FilePrintSetup', [Reflection.BindingFlags]::InvokeMethod, $null, $wb,
    @('Microsoft Print to PDF', 1), $null, $null, @('Printer','DoNotSetAsSysDefault'))
  $d.PrintOut($false, $false, 0, $prn, '', '', 0, 1, '', 0, $true)
  for ($i = 0; $i -lt 60 -and -not ((Test-Path $prn) -and (Get-Item $prn).Length -gt 0); $i++) { Start-Sleep -Milliseconds 500 }
  Start-Sleep 2 }
  foreach ($f in $exp,$prn) {
    Write-Host "--- $(Split-Path $f -Leaf) ---"
    if (Test-Path $f) { python (Join-Path $PSScriptRoot 'pdftext.py') $f } else { Write-Host "MISSING" }
  }
  $d.Close(0)
} finally {
  if (-not $keep) {
    Write-Host "stopping Word $wpid"
    Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue }
}







# starttest.ps1 : hidden Word (registered add-in loads hebnum.dll); can a hebrew1/hebrew2 list, footnotes and page
# numbers start above 392? Prints which hebnum.dll is loaded, then each StartAt/StartingNumber and the result.
[Console]::OutputEncoding = [Text.Encoding]::UTF8
Write-Host "starting hidden Word..."
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  Start-Sleep 2
  (Get-Process -Id $wpid).Modules | Where-Object ModuleName -eq 'hebnum.dll' | ForEach-Object { Write-Host "loaded: $($_.FileName) $((Get-Item $_.FileName).LastWriteTime)" }
  $d = $w.Documents.Add()
  foreach ($style in 45, 47) {
    foreach ($start in 392, 393, 400, 500, 999, 1000, 5787, 32767, 32768) {
      $d.Content.Delete() | Out-Null
      $lt = $d.ListTemplates.Add($false); $lv = $lt.ListLevels(1); $lv.NumberStyle = $style; $lv.NumberFormat = "%1."
      try { $lv.StartAt = $start; $ok = "set" } catch { $ok = "REFUSED ($($_.Exception.Message))" }
      $d.Content.Text = "a`rb"
      $d.Content.ListFormat.ApplyListTemplate($lt, $false)
      $ls = @($d.ListParagraphs | ForEach-Object { $_.Range.ListFormat.ListString }) -join ' '
      Write-Host ("list nfc {0} StartAt {1,5}: {2}; StartAt now {3}; numbers: {4}" -f $style, $start, $ok, $lv.StartAt, $ls)
    }
  }
  foreach ($start in 393, 5787) {
    try { $d.Footnotes.NumberStyle = 45; $d.Footnotes.StartingNumber = $start; $r = "set" } catch { $r = "REFUSED" }
    Write-Host "footnote StartingNumber ${start}: $r (now $($d.Footnotes.StartingNumber))"
    try { $pn = $d.Sections(1).Footers(1).PageNumbers; $pn.NumberStyle = 45; $pn.RestartNumberingAtSection = $true; $pn.StartingNumber = $start; $r = "set" } catch { $r = "REFUSED" }
    Write-Host "page StartingNumber ${start}: $r (now $($pn.StartingNumber))"
  }
  $d.Close(0)
} finally {
  Write-Host "stopping Word $wpid"
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}


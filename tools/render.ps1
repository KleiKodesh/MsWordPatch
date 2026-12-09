[Console]::OutputEncoding = [Text.Encoding]::UTF8
$dir = Join-Path $PSScriptRoot 'out'
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
try {
  foreach ($n in 'seq','footnotes','pages') {
    Write-Host "=== $n.docx: opening"
    $d = $w.Documents.Open((Join-Path $dir "$n.docx"), $false, $true)
    $d.Repaginate()
    $i = 0
    foreach ($p in $d.Paragraphs) {
      $i++
      foreach ($f in $p.Range.Fields) { [void]$f.Update() }
      $line = $p.Range.Text.Trim()
      if ($n -eq 'footnotes' -and $p.Range.Footnotes.Count -gt 0) {
        $line += "  mark=" + $p.Range.Footnotes.Item(1).Reference.Text
      }
      if ($n -eq 'pages') { $line += "  (page " + $p.Range.Information(3) + ")" }
      if ($line) { Write-Host $line }
    }
    $d.Close(0)
    Write-Host "=== $n done"
  }
} finally { $w.Quit(); Write-Host "Word closed" }

[Console]::OutputEncoding = [Text.Encoding]::UTF8
$dir = Join-Path $PSScriptRoot 'out'
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
try {
  Write-Host "=== footnotes.docx: adding NOTEREF per footnote"
  $d = $w.Documents.Open((Join-Path $dir "footnotes.docx"), $false, $false)
  $n = $d.Footnotes.Count
  for ($i = 1; $i -le $n; $i++) {
    $fn = $d.Footnotes.Item($i)
    [void]$d.Bookmarks.Add("fn$i", $fn.Reference)
    $p = $fn.Reference.Paragraphs.Item(1).Range
    $r = $d.Range($p.End - 1, $p.End - 1)
    $r.InsertAfter(" REF["); $r.Collapse(0)
    $f = $d.Fields.Add($r, -1, "NOTEREF fn$i", $false)
    $f.Result.InsertAfter("]")
  }
  [void]$d.Fields.Update()
  for ($i = 1; $i -le $n; $i++) {
    $fn = $d.Footnotes.Item($i)
    Write-Host ("footnote {0} (value {1}): {2}" -f $i, (384 + $i), $fn.Reference.Paragraphs.Item(1).Range.Text.Trim())
  }
  $d.Close(0)

  Write-Host "=== pages.docx: full repaginate, then update all fields"
  $d = $w.Documents.Open((Join-Path $dir "pages.docx"), $false, $true)
  $d.Repaginate()
  [void]$d.ComputeStatistics(2)
  [void]$d.Fields.Update()
  foreach ($f in $d.Fields) {
    $pg = $f.Result.Information(3)
    Write-Host ("page {0} (value {1}): {2} -> {3}" -f $pg, (384 + $pg), $f.Code.Text.Trim(), $f.Result.Text)
  }
  $d.Close(0)
} finally { $w.Quit(); Write-Host "Word closed" }

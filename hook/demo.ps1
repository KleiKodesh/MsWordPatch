# demo.ps1 : opens a VISIBLE Word, shows the bug, then loads hebnum.dll into that Word and updates the fields.
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$dll = Join-Path $PSScriptRoot 'hebnum.dll'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$w.Visible = $true
$d = $w.Documents.Add()
$d.Content.ParagraphFormat.ReadingOrder = 0   # RTL
$d.Content.Font.Size = 16
$d.Sections(1).Footnotes.NumberingRule = 0
$d.Sections(1).Range.FootnoteOptions.NumberStyle = 45   # hebrew1
$d.Sections(1).Range.FootnoteOptions.StartingNumber = 388
foreach ($n in @(388..402) + @(500,999,1393)) {
  $r = $d.Range($d.Content.End-1, $d.Content.End-1)
  $r.InsertAfter("$n  =  "); $r.Collapse(0)
  [void]$d.Fields.Add($r, -1, "= $n \* hebrew1", $false)
  $e = $d.Range($d.Content.End-1, $d.Content.End-1)
  if ($n -le 402) { $e.InsertAfter("   note"); $e.Collapse(0); [void]$d.Footnotes.Add($e) }
  $d.Content.InsertParagraphAfter()
}
Write-Host "Word PID $wpid is open and shows the bug (errors from 393, empty footnote marks)."
Write-Host "Loading the fix in 8 seconds..."
Start-Sleep 8
python -I (Join-Path $PSScriptRoot 'inject.py') $wpid $dll
[void]$d.Fields.Update()
$d.Repaginate()
$w.ScreenRefresh()
Write-Host "Fix loaded and fields updated. Word stays open; close it without saving when done."

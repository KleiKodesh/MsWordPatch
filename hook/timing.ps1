# timing.ps1 : fair speed test. Two fresh hidden Words (without / with hook), same doc, median of 5 Fields.Update.
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$dll = Join-Path $PSScriptRoot 'hebnum.dll'
foreach ($mode in 'hooked','plain','hooked','plain') {
  $before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
  $w = New-Object -ComObject Word.Application
  $w.Visible = $false; $w.DisplayAlerts = 0
  $wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
  try {
    if ($mode -eq 'hooked') { python -I (Join-Path $PSScriptRoot 'inject.py') $wpid $dll }
    $d = $w.Documents.Add(); $d.UndoClear()
    foreach ($n in 1..392) { [void]$d.Fields.Add($d.Range($d.Content.End-1,$d.Content.End-1), -1, "= $n \* hebrew1", $false) }
    $t = @(); foreach ($i in 1..9) { $d.UndoClear(); $sw = [Diagnostics.Stopwatch]::StartNew(); [void]$d.Fields.Update(); $t += $sw.ElapsedMilliseconds }
    $med = ($t | Sort-Object)[4]
    Write-Host ("{0,-6} Word {1}: runs {2} ms -> median {3} ms" -f $mode, $wpid, ($t -join ', '), $med)
  } finally { Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue }
}

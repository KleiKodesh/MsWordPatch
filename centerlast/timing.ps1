# timing.ps1 : Repaginate time of 3000 Distribute paragraphs, fresh hidden Word per run, alternating hook off/on
param([int]$runs = 5)
$s = $PSScriptRoot; $res = @{0=@();1=@()}
$order = @(); for ($i = 0; $i -lt $runs; $i++) { if ($i % 2) { $order += 1,0 } else { $order += 0,1 } }
foreach ($inj in $order) {
  $before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
  $w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
  $wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
  try {
    if ($inj) { python "$s\..\hook\inject.py" $wpid "$s\centerlast.dll" | Out-Null }
    $d = $w.Documents.Add()
    $d.Content.Text = ((('word ' * 40) + "end`r") * 3000)
    $d.Content.ParagraphFormat.Alignment = 4
    $sw = [Diagnostics.Stopwatch]::StartNew(); $d.Repaginate(); $sw.Stop()
    $res[$inj] += $sw.ElapsedMilliseconds; Write-Host ("hook={0} pages={1} ms={2}" -f $inj, $d.ComputeStatistics(2), $sw.ElapsedMilliseconds)
  } finally { Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue }
}
foreach ($k in 0,1) { $v = $res[$k] | Sort-Object; Write-Host ("hook={0} median ms={1}" -f $k, $v[[int]($v.Count/2)]) }

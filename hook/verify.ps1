# verify.ps1 : hidden Word; baseline 1..392 without hook, inject hebnum.dll, compare 1..392, show 393+, time both.
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$dll = Join-Path $PSScriptRoot 'hebnum.dll'
$N = 392
function Get-Results($d, $fmt, $nums) {
  $d.Content.Delete() | Out-Null
  foreach ($n in $nums) {
    [void]$d.Fields.Add($d.Range($d.Content.End-1,$d.Content.End-1), -1, "= $n \* $fmt", $false)
    $d.Content.InsertAfter("|")
  }
  $sw = [Diagnostics.Stopwatch]::StartNew(); [void]$d.Fields.Update(); $ms = $sw.ElapsedMilliseconds
  $out = @(); foreach ($f in $d.Fields) { $out += $f.Result.Text }
  return @{ r = $out; ms = $ms }
}
Write-Host "starting hidden Word..."
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  $d = $w.Documents.Add()
  $base = @{}
  foreach ($fmt in 'hebrew1','hebrew2') {
    $base[$fmt] = Get-Results $d $fmt (1..$N)
    Write-Host "baseline $fmt 1..$N : update $($base[$fmt].ms) ms"
  }
  Write-Host "injecting into Word $wpid..."
  python -I (Join-Path $PSScriptRoot 'inject.py') $wpid $dll
  foreach ($fmt in 'hebrew1','hebrew2') {
    $h = Get-Results $d $fmt (1..$N)
    $diff = 0
    for ($i = 0; $i -lt $N; $i++) { if ($h.r[$i] -ne $base[$fmt].r[$i]) { $diff++; if ($diff -le 15) { Write-Host ("  DIFF {0} {1}: word='{2}' hook='{3}'" -f $fmt, ($i+1), $base[$fmt].r[$i], $h.r[$i]) } } }
    Write-Host "hooked   $fmt 1..$N : update $($h.ms) ms, differences vs Word: $diff"
  }
  $big = 393,394,399,400,401,415,416,499,500,515,516,600,700,800,900,999,1000,1001,1015,1393,5000,5787
  foreach ($fmt in 'hebrew1','hebrew2') {
    $h = Get-Results $d $fmt $big
    for ($i = 0; $i -lt $big.Count; $i++) { Write-Host ("  {0} {1,5} => {2}" -f $fmt, $big[$i], $h.r[$i]) }
  }
  $h = Get-Results $d 'roman' 393,1000; Write-Host "  roman (untouched) => $($h.r -join ', ')"
} finally {
  Write-Host "stopping Word $wpid"
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}

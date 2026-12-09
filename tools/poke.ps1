[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s   = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*$s\symcache*https://msdl.microsoft.com/download/symbols"
# raise max (+0xC) and +4 to 999999 for every Numbers_Hebrew* numeral, then print to verify
@'
.reload /f MSO.DLL
r $t0=poi(MSO!CMsoNumeralManager::m_pnmDefaultInstance)
r $t1=poi(@$t0+50)
r $t2=poi(@$t0+58)
.while (@$t1 < @$t2) { r $t3=poi(@$t1); .if (@$t3 != 0) { ed @$t3+4 0n999999; ed @$t3+c 0n999999; .printf "PATCHED %mu first=%d min=%d max=%d\n", poi(@$t3+68), dwo(@$t3+4), dwo(@$t3+8), dwo(@$t3+c) }; r $t1=@$t1+8 }
qd
'@ | Set-Content "$s\poke.txt" -Encoding ascii
$nums = 392,393,394,399,400,401,415,416,499,500,515,516,600,700,800,900,999,1000,1001,1015,1393,5000,5787
$fmt  = 'hebrew1','hebrew2'
Write-Host "starting hidden Word..."
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  $d = $w.Documents.Add()
  foreach ($x in $fmt) { [void]$d.Fields.Add($d.Range($d.Content.End-1,$d.Content.End-1), -1, "= 1 \* $x", $false) }
  Write-Host "Word PID ${wpid}: poking max in memory..."
  & $cdb -pv -p $wpid -y $sym -cf "$s\poke.txt" 2>&1 | Where-Object { $_ -match '^PATCHED|rror' } | ForEach-Object { Write-Host $_ }
  foreach ($x in $fmt) {
    foreach ($n in $nums) {
      $f = $d.Fields.Add($d.Range($d.Content.End-1,$d.Content.End-1), -1, "= $n \* $x", $false)
      Write-Host ("{0} {1,5} => {2}" -f $x, $n, $f.Result.Text)
    }
  }
} finally {
  Write-Host "stopping Word $wpid"
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}

[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s   = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*$s\symcache*https://msdl.microsoft.com/download/symbols"
$cmd = '.reload /f MSO.DLL; r $t0=poi(MSO!CMsoNumeralManager::m_pnmDefaultInstance); .printf "manager %p\n", @$t0; r $t1=poi(@$t0+50); r $t2=poi(@$t0+58); .while (@$t1 < @$t2) { r $t3=poi(@$t1); .if (@$t3 != 0) { .printf "NUMERAL %p tag=%mu taglen=%d first=%d min=%d max=%d f60=%d\n", @$t3, poi(@$t3+68), dwo(@$t3+70), dwo(@$t3+4), dwo(@$t3+8), dwo(@$t3+c), dwo(@$t3+60) }; r $t1=@$t1+8 }; qd'
Set-Content "$s\num.txt" $cmd -Encoding ascii
Write-Host "starting hidden Word..."
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  $d = $w.Documents.Add()
  foreach ($t in '= 392 \* hebrew1','= 393 \* hebrew1','= 5 \* hebrew2') {
    $f = $d.Fields.Add($d.Range($d.Content.End - 1, $d.Content.End - 1), -1, $t, $false)
    Write-Host "$t => $($f.Result.Text)"
  }
  Write-Host "Word PID ${wpid}: reading numerals (non-invasive attach)..."
  & $cdb -pv -p $wpid -y $sym -cf "$s\num.txt" 2>&1 | Where-Object { $_ -match '^(manager|NUMERAL)|rror' } | ForEach-Object { Write-Host $_ }
} finally {
  Write-Host "stopping Word $wpid"
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}


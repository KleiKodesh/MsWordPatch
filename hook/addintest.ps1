# addintest.ps1 : hidden Word with the registered KleiKodesh add-in; checks hebnum.dll was loaded by the add-in itself.
[Console]::OutputEncoding = [Text.Encoding]::UTF8
Get-ItemProperty 'HKCU:\Software\Microsoft\Office\Word\Addins\*' -ErrorAction SilentlyContinue | Where-Object { $_.Manifest } | ForEach-Object { Write-Host "add-in: $($_.PSChildName) load=$($_.LoadBehavior) manifest=$($_.Manifest)" }
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application
$w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  foreach ($a in $w.COMAddIns) { if ($a.Description -match 'Klei|כלי' -or $a.ProgId -match 'Klei') { Write-Host "COM add-in $($a.ProgId) connected=$($a.Connect)" } }
  Start-Sleep 3
  $m = (Get-Process -Id $wpid).Modules | Where-Object { $_.ModuleName -match 'hebnum|KleiKodesh|DocDesign' } | ForEach-Object { "$($_.ModuleName)  $($_.FileName)" }
  Write-Host "modules in Word ${wpid}:"; $m | ForEach-Object { Write-Host "  $_" }
  $d = $w.Documents.Add()
  foreach ($n in 392, 393, 500, 5787) {
    $f = $d.Fields.Add($d.Range($d.Content.End-1,$d.Content.End-1), -1, "= $n \* hebrew1", $false)
    Write-Host ("{0,5} => {1}" -f $n, $f.Result.Text)
  }
} finally { Write-Host "stopping Word $wpid"; Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue }

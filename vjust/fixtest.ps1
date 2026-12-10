# fixtest.ps1 <docx> <pdf> [on=1] : hidden Word; warm up layout (loads mspts70), inject vjfix.dll, set on/off, open doc, export
param($f,$o,[int]$on=1)
$s=$PSScriptRoot
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
try{
 "Word $wpid"
 $t=$w.Documents.Add(); $t.Content.Text=("x " * 400); $null=$t.ComputeStatistics(2); $t.Close(0)
 "mspts70 loaded: " + [bool]((Get-Process -Id $wpid).Modules | ? ModuleName -eq 'mspts70.dll')
 python -I "$s\..\runin\call.py" $wpid "$s\vjfix.dll" VjFixRemote $on
 $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat($o,17); "exported"
 python -I "$s\..\runin\call.py" $wpid "$s\vjfix.dll" VjFixRemote -1
 $d.Close(0)
} finally { $w.Quit(); Start-Sleep 1; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

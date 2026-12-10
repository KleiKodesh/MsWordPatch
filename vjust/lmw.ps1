param($f,$cmds)
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
try{ $d=$w.Documents.Open($f,$false,$true); "Word $wpid opened, pages " + $d.ComputeStatistics(2)
 & "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe" -pv -p $wpid -y "srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols" -cf $cmds | Select-String -Pattern '^[0-9a-f]{8}`|^\s+\S+\s+\S+\s+MSPTLS|JustifySubpage' | % Line
} finally { Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

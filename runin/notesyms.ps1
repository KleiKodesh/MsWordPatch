# Lists Word's footnote/endnote layout callbacks by public symbols (no Word running). Prints live.
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*C:\Users\Public\Documents\MsWordPatch\symcache*https://msdl.microsoft.com/download/symbols"
$w = "C:\Program Files\Microsoft Office\root\Office16\WWLIB.DLL"
Write-Host "querying $w"
& $cdb -z $w -y $sym -c ".reload /f; x wwlib!*Endnote*Segment*; x wwlib!*Fserr*Endnote*; x wwlib!*Fserr*Footnote*; q" | Select-String "WWLIB!"

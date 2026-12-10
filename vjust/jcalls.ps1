# jcalls.ps1 <docx> <tag> : which PTLS vertical-justify functions run while Word exports the doc (logging breakpoints)
param($f,$tag)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s=$PSScriptRoot; $cdb="$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym="srv*C:\Users\Admin\AppData\Local\Temp\claude\s\097807677793\scratchpad\sym*https://msdl.microsoft.com/download/symbols"
$log="$s\jcalls_$tag.log"; Remove-Item $log -ErrorAction SilentlyContinue
$fns2='wwlib!FserrGetJustificationProperties','wwlib!FserrGetSectionColumnInfo','wwlib!FserrFormatLine'
$fns='FsJustifySubpage','FsFlushJustificationInfo','FsJustifySubpageCore','FsGetObstacleRectanglesForJustificationCore','FsAdjustSubpageVertical','FsAdjustPageVertical','FsGetJustificationInfo','FsShiftTrackVertical','FsShiftSubtrackVertical','FsShiftPageBodyVertical','FsShiftWordSectionVertical','FsShiftCompositeColumnVerticalCore'
$c = (($fns|%{"msptls!Ptls6::$_"})+$fns2 | % { "bp $_ `".printf \`"CALL $_ <- %y\\n\`", poi(@rsp); gc`"" }) -join "`n"
"$c`nbl`n.printf `"BREAKPOINTS SET\n`"`ng" | Set-Content "$s\jcalls.txt" -Encoding ascii
$before=@(Get-Process WINWORD -ErrorAction SilentlyContinue | % Id)
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$wpid=(Get-Process WINWORD | ? { $before -notcontains $_.Id } | select -First 1).Id
try{
 "Word $wpid started"
 $p=Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\jcalls.txt`"" -WindowStyle Hidden -PassThru
 "cdb $($p.Id); waiting for breakpoints..."
 for($i=0;$i -lt 240;$i++){ Start-Sleep -Milliseconds 500; if((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)){break} }
 "set; opening"; $d=$w.Documents.Open($f,$false,$true); "pages " + $d.ComputeStatistics(2); "exporting"
 $d.ExportAsFixedFormat("$s\jcalls_$tag.pdf",17); "exported"
} finally { if($p){Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue}; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }
$k=$null; Get-Content $log | % { if($_ -match '^CALL (\S+)'){$k=$Matches[1]} elseif($k -and $_ -match '^\((.*?)\)\s+(\S+)'){ "$k <- $($Matches[2])"; $k=$null } } | Group-Object | % { "{0,5}x {1}" -f $_.Count,$_.Name }

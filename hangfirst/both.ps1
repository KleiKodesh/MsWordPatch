# both.ps1 : (1) log FserrFormatLineVariants / FserrFormatLine per line in the page path;
#            (2) at the MSLS70 read of lspap+0x20 (first-line indent), dump registers and code around it.
# P1: 60 words, first-line indent 36pt, then render page 1.
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s   = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*$s\..\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\both.log"; Remove-Item $log -ErrorAction SilentlyContinue
@"
r `$t9 = 0
r `$t8 = 0
bp wwlib!FserrFormatLineVariants ".printf \"FLV cp=%d brk=%p a6=%x a7=%d a8=%d a9=%d a10=%d a11=%d a12=%d a13=%d a14=%d restr=%p a16=%d\\n\", @r9d, poi(@rsp+28), dwo(@rsp+30), dwo(@rsp+38), dwo(@rsp+40), dwo(@rsp+48), dwo(@rsp+50), dwo(@rsp+58), dwo(@rsp+60), dwo(@rsp+68), dwo(@rsp+70), poi(@rsp+78), dwo(@rsp+80); .if (poi(@rsp+78) != 0) { dd poi(@rsp+78) L8 }; gc"
bp wwlib!FserrFormatLine ".printf \"FL cp=%d brk=%p\\n\", dwo(@rsp+30), poi(@rsp+38); gc"
bp wwlib!LserrFetchPap "r `$t0 = poi(@rsp+38); gc"
bp wwlib!LserrFetchPap+0xcb ".if ((@`$t9 == 0) & (dwo(@`$t0+20) != 0)) { r `$t9 = 1; .printf \"ARM pap=%p\\n\", @`$t0; ba r4 @`$t0+20 \"r `$t8 = @`$t8 + 1; .if (@`$t8 < 2) { .printf \\\"READ\\\\n\\\"; r; ub @rip L8; u @rip L4; k 3 }; gc\" }; gc"
.printf "BREAKPOINTS SET\n"
g
"@ | Set-Content "$s\both.txt" -Encoding ascii
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$d = $w.Documents.Add()
$d.Content.Text = (('word ' * 60).Trim())
$p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\both.txt`"" -WindowStyle Hidden -PassThru
Write-Host "Word $wpid, cdb $($p.Id); waiting for breakpoints..."
for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
try {
  Write-Host "first-line indent + render..."
  $d.Paragraphs(1).FirstLineIndent = 36
  $d.Repaginate()
  $w.ActiveWindow.View.Type = 3
  [void]$w.ActiveWindow.Panes(1).Pages(1).EnhMetaFileBits
  Start-Sleep 2
} finally {
  Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}
Write-Host "done"

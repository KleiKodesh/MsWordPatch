# firstread.ps1 : who reads the first-line indent (lspap+0x20) in the page path?
# On return from LserrFetchPap (page path, once per paragraph) arm ONE read data breakpoint on lspap+0x20 and log
# every reader (rip + short stack). P1 has first-line indent 36pt.
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s   = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*$s\..\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\firstread.log"; Remove-Item $log -ErrorAction SilentlyContinue
@"
r `$t9 = 0
bp wwlib!LserrFetchPap "r `$t0 = poi(@rsp+38); gc"
bp wwlib!LserrFetchPap+0xcb ".if ((@`$t9 == 0) & (dwo(@`$t0+20) != 0)) { r `$t9 = 1; .printf \"ARM pap=%p first=%x\\n\", @`$t0, dwo(@`$t0+20); ba r4 @`$t0+20 \".printf \\\"READ\\\\n\\\"; ln @rip; k 6; gc\" }; gc"
.printf "BREAKPOINTS SET\n"
g
"@ | Set-Content "$s\firstread.txt" -Encoding ascii
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$d = $w.Documents.Add()
$d.Content.Text = (('word ' * 60).Trim())
$p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\firstread.txt`"" -WindowStyle Hidden -PassThru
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
Write-Host "reads:" @(Select-String -Path $log -Pattern '^READ').Count

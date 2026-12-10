# poke.ps1 : prove the idea - on return from LserrFetchPapLegacy, add 0.5" to the left indent (lspap+0x24)
# for lines 2.. of paragraph 1 only (0 < cp < start of paragraph 2). Renders page 1 to pokeall$on.png.
param([int]$on = 1)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s   = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*$s\..\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\poke.log"; Remove-Item $log -ErrorAction SilentlyContinue
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$d = $w.Documents.Add()
$txt = ('word ' * 30).Trim()
$d.Content.Text = "$txt`r$txt"
$p2 = $d.Paragraphs(2).Range.Start
@"
bp wwlib!LserrFetchPapLegacy "r `$t0 = poi(@rsp+28); r `$t1 = @r8; gc"
bp wwlib!LserrFetchPapLegacy+0x14a ".if ((@`$t1 >= 0) & (@`$t1 < 0n$p2) & $on) { ed `$t0+24 dwo(`$t0+24)+0x46; .printf \"POKE cp=%d\\n\", @`$t1 }; gc"
bp wwlib!LserrFetchPap "r `$t2 = poi(@rsp+38); r `$t3 = @r8; gc"
bp wwlib!LserrFetchPap+0xcb ".if ((@`$t3 >= 0) & (@`$t3 < 0n$p2) & $on) { ed `$t2+24 dwo(`$t2+24)+0x24000; .printf \"POKE2 cp=%d\\n\", @`$t3 }; gc"
.printf "BREAKPOINTS SET\n"
g
"@ | Set-Content "$s\poke.txt" -Encoding ascii
$p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\poke.txt`"" -WindowStyle Hidden -PassThru
Write-Host "Word $wpid, cdb $($p.Id); waiting for breakpoints..."
for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
try {
  Write-Host "relayout + render..."
  $d.Paragraphs(1).LeftIndent = 36; $d.Paragraphs(1).LeftIndent = 0   # force relayout
  $d.Repaginate()
  $w.ActiveWindow.View.Type = 3
  $bits = [byte[]]$w.ActiveWindow.Panes(1).Pages(1).EnhMetaFileBits
  Add-Type -AssemblyName System.Drawing
  $ms = New-Object IO.MemoryStream(,$bits); $mf = New-Object Drawing.Imaging.Metafile($ms)
  $bmp = New-Object Drawing.Bitmap 850, 300; $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::White)
  $g.DrawImage($mf, (New-Object Drawing.Rectangle 0, 0, 850, 1100))
  $out = "$s\pokeall$on.png"; $bmp.Save($out); Write-Host "saved $out"
} finally {
  Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}
Write-Host "pokes:" @(Select-String -Path $log -Pattern '^POKE').Count

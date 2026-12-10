# poke2.ps1 : FserrFormatLine poke - shrink arg 10 (dur) by 0.5" for every non-first line (break record in != 0).
# P1 = RTL Hebrew justified, P2 = LTR English justified. Renders page 1 to poke2_$on.png.
param([int]$on = 1, [string]$arg = '50')
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s   = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*$s\..\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\poke2.log"; Remove-Item $log -ErrorAction SilentlyContinue
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$d = $w.Documents.Add()
$heb = ((([string][char]0x05E9 + [char]0x05DC + [char]0x05D5 + [char]0x05DD + ' ') * 30)).Trim()
$eng = ('word ' * 30).Trim()
$d.Content.Text = "$heb`r$eng"
$d.Paragraphs(1).ReadingOrder = 0; $d.Paragraphs(1).Alignment = 3   # RTL, justify
$d.Paragraphs(2).ReadingOrder = 1; $d.Paragraphs(2).Alignment = 3   # LTR, justify
@"
bp wwlib!FserrFormatLine ".if ((dwo(@rsp+30) > 0) & $on) { ed @rsp+$arg dwo(@rsp+$arg)-0x24000; .printf \"POKE cp=%d\\n\", dwo(@rsp+30) }; gc"
.printf "BREAKPOINTS SET\n"
g
"@ | Set-Content "$s\poke2.txt" -Encoding ascii
$p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\poke2.txt`"" -WindowStyle Hidden -PassThru
Write-Host "Word $wpid, cdb $($p.Id); waiting for breakpoints..."
for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
try {
  Write-Host "relayout + render..."
  $d.Content.ParagraphFormat.LeftIndent = 36; $d.Content.ParagraphFormat.LeftIndent = 0; $d.Repaginate()
  $w.ActiveWindow.View.Type = 3
  $bits = [byte[]]$w.ActiveWindow.Panes(1).Pages(1).EnhMetaFileBits
  Add-Type -AssemblyName System.Drawing
  $ms = New-Object IO.MemoryStream(,$bits); $mf = New-Object Drawing.Imaging.Metafile($ms)
  $bmp = New-Object Drawing.Bitmap 850, 300; $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::White)
  $g.DrawImage($mf, (New-Object Drawing.Rectangle 0, 0, 850, 1100))
  $out = "$s\poke2_$on.png"; $bmp.Save($out); Write-Host "saved $out"
} finally {
  Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
}
Write-Host "pokes:" @(Select-String -Path $log -Pattern '^POKE').Count



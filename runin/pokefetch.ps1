# pokefetch.ps1 : in-memory hidden mark test. cdb sets fVanish (CHP bit 16) on footnote N's final-mark run inside
# LSPlus::Staging::LserrFetchHiddenRun (+0xdd, after SyncWordChpFromRunProp: rdi = CHP, r12d = cp, rbp = DOD).
# No document change. Then PDF export; prints the PDF text so the join can be checked.
param([int[]]$hide = @(1), [switch]$NoPoke, [switch]$Real, [switch]$NoCa, [string]$tag = 'run')
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s = $PSScriptRoot
$cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"
$sym = "srv*C:\Users\Public\Documents\MsWordPatch\symcache*https://msdl.microsoft.com/download/symbols"
$log = "$s\pokefetch.log"; Remove-Item $log -ErrorAction SilentlyContinue
$pdf = "$s\pdfout\pokefetch-$tag.pdf"; Remove-Item $pdf -ErrorAction SilentlyContinue
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$p = $null
try {
  $d = $w.Documents.Add()
  $d.Content.Text = "Main text."
  for ($i = 1; $i -le 3; $i++) { $e = $d.Content.End - 1; $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i text."; if ($i -eq 2) { $f.Range.InsertParagraphAfter(); $f.Range.InsertAfter("Second para.") } }
  $d.Repaginate()
  $cps = foreach ($k in $hide) { $d.Footnotes.Item($k).Range.End }
  Write-Host "hide final marks at footnote-story cp:" ($cps -join ',')
  if ($Real) { foreach ($k in $hide) { $m = $d.Footnotes.Item($k).Range; $m.SetRange($m.End, $m.End + 1); $m.Font.Hidden = 1 } }
  $cond = ($cps | ForEach-Object { "(@r12d==0n$_)" }) -join ' or '; if ($Real) { $cond = "0" }
  @"
sxn av
sxn bpe
bp wwlib!FFetchCp "r `$t2=@r8; r `$t3=@rcx; r `$t4=@edx; gc"
bp wwlib!FFetchCp+0x21 ".if ((dwo(@`$t3+90)&0x800)!=0) {.printf \"F cp=%d fco8=%d ccp=%d chp=%x\\n\", @`$t4, dwo(@`$t2+8), dwo(@`$t2+c), dwo(@`$t2+18); .if ($(if ($NoPoke) {'0'} else {'1'})) {.if (dwo(@`$t2+8)==0n$($cps[0])) {ed @`$t2+18 (dwo(@`$t2+18)|0x10000); .printf \"HIDE\\n\"} .elsif ((dwo(@`$t2+8)<0n$($cps[0])) and ((dwo(@`$t2+8)+dwo(@`$t2+c))>0n$($cps[0]))) {ed @`$t2+c (0n$($cps[0])-dwo(@`$t2+8)); .printf \"CUT\\n\"}}}; gc"
bp wwlib!GetCaFromCmnmseg+0xf1 ".if (((dwo(poi(@rdi+8)+90)&0x800)!=0) and ($(if ($NoPoke -or $NoCa) {'0'} else {'1'}))) {.if (dwo(@rdi)==0) {ed @rdi+4 0n41; .printf \"CA0\\n\"} .elsif (dwo(@rdi)==0n14) {ed @rdi 0n41; .printf \"CA14\\n\"}}; gc"
.printf "BREAKPOINTS SET\n"
g
"@ | Set-Content "$s\pokefetch.txt" -Encoding ascii
  if (-not $NoPoke) {
    $p = Start-Process $cdb -ArgumentList "-p $wpid -y `"$sym`" -logo `"$log`" -cf `"$s\pokefetch.txt`"" -WindowStyle Hidden -PassThru
    Write-Host "Word $wpid, cdb $($p.Id); waiting..."
    for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $log) -and (Select-String -Path $log -Pattern 'BREAKPOINTS SET' -Quiet)) { break } }
  }
  $d.Footnotes.Item(3).Range.InsertAfter("y"); $d.Content.InsertAfter(" "); $d.Repaginate()
  foreach ($k in 1..3) { Write-Host "note $k y=" $d.Footnotes.Item($k).Range.Information(6) }
  Write-Host "saving PDF..."; $d.SaveAs2([string]$pdf, 17)
} finally {
  if ($p) { Stop-Process -Id $p.Id -Force -Confirm:$false -ErrorAction SilentlyContinue }
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "stopped Word $wpid"
}
if (Test-Path $log) { Write-Host "pokes:" (Select-String -Path $log -Pattern '^(HIDE|CUT)').Count }
python "$s\..\hook\pdftext.py" $pdf | ForEach-Object { Write-Host "  $_" }

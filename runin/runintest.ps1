# runintest.ps1 : run-in footnotes through ftnlay.dll (no debugger). Hidden Word, 4 footnotes, the final marks of the
# notes listed in -Hide made hidden; ftnlay.dll injected (copy in runin\test, with ftnlay.log = hook log) and set with
# FtnLayRemote(-Arg). Then PDF + its text. -Arg: bit 16 = run-in on; bits 20-24 = vanish bit + 1; bits 25-30 = dword.
param([int]$Arg = 0x10000, [int[]]$Hide = @(1), [string]$Tag = 'test', [int]$Notes = 4, [switch]$Dbg, [switch]$ShowAll, [switch]$Lines, [switch]$Early)
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$s = $PSScriptRoot
$t = "$s\test"; New-Item -ItemType Directory -Force $t | Out-Null
$n = 0; while ($true) { $dll = "$t\ftnlay$n.dll"; try { Copy-Item "$s\ftnlay.dll" $dll -Force -ErrorAction Stop; break } catch { $n++ } }
$log = [IO.Path]::ChangeExtension($dll, '.log'); Set-Content $log '' -NoNewline
$pdf = "$s\pdfout\runin-$Tag.pdf"; Remove-Item $pdf -ErrorAction SilentlyContinue
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
$wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
try {
  if ($Early) { $r = python -I "$s\call.py" $wpid $dll FtnLayRemote $Arg; Write-Host "  early FtnLayRemote -> $r" }
  $d = $w.Documents.Add()
  $d.Content.Text = "Main text."
  for ($i = 1; $i -le $Notes; $i++) { if ($Lines) { $d.Content.InsertParagraphAfter(); $d.Paragraphs.Last.Range.InsertAfter("Line $i.") }; $e = $d.Content.End - 1; $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i text." }
  foreach ($k in $Hide) { $e1 = $d.Footnotes.Item($k).Range.End; $mr = $d.StoryRanges.Item(2); $mr.SetRange($e1, $e1 + 1); $mr.Font.Hidden = 1; Write-Host "note $k mark hidden" }
  $w.ActiveWindow.View.ShowAll = [bool]$ShowAll; $w.ActiveWindow.View.ShowHiddenText = [bool]$ShowAll
  $d.Repaginate()
  Write-Host "Word ${wpid}: loading $dll, arg 0x$('{0:x}' -f $Arg)"
  $r = python -I "$s\call.py" $wpid $dll FtnLayRemote $Arg; Write-Host "  FtnLayRemote -> $r"
  $cp = $null
  if ($Dbg) {
    $cdb = "$env:LOCALAPPDATA\Microsoft\WindowsApps\cdbX64.exe"; $clog = "$s\runintest-dbg.log"; Remove-Item $clog -ErrorAction SilentlyContinue
    @('sxe -c "kn 40; gc" av', 'sxe -c ".printf \"EH\\n\"; kn 25; gc" eh', '.printf "DBG READY\n"', 'g') | Set-Content "$s\runintest-dbg.txt" -Encoding ascii
    $cp = Start-Process $cdb -ArgumentList "-p $wpid -y `"srv*C:\Users\Public\Documents\MsWordPatch\symcache*https://msdl.microsoft.com/download/symbols`" -logo `"$clog`" -cf `"$s\runintest-dbg.txt`"" -WindowStyle Hidden -PassThru
    for ($i = 0; $i -lt 240; $i++) { Start-Sleep -Milliseconds 500; if ((Test-Path $clog) -and (Select-String -Path $clog -Pattern 'DBG READY' -Quiet)) { break } }
  }
  $d.Footnotes.Item(1).Range.InsertAfter('y'); $d.Repaginate()
  foreach ($k in 1..$Notes) { $r = $d.Footnotes.Item($k).Range; Write-Host "note $k y=$($r.Information(6)) x=$($r.Information(5)) page=$($r.Information(3))" }
  Write-Host "saving PDF..."; $d.SaveAs2([string]$pdf, 17)
  python "$s\..\hook\pdftext.py" $pdf | ForEach-Object { Write-Host "  $_" }
} finally {
  if ($cp) { Stop-Process -Id $cp.Id -Force -Confirm:$false -ErrorAction SilentlyContinue }
  Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue; Write-Host "stopped Word $wpid"
}
Write-Host "hook log:"; Get-Content $log | Group-Object | ForEach-Object { "{0,4} {1}" -f $_.Count, $_.Name }

# stress.ps1 : hidden Word with the registered add-in (HangingWindowMode=1 for the run, user's value restored).
# Opens $docs documents at once with the same structure (paragraph cps collide across documents), $paras paragraphs each:
# Hebrew / English, random first words, window k=1/2, some plain hanging. The stored W is deliberately wrong
# (x0.6 .. x1.4) unless -exactW: only the native W gives the right lines.
# Each round: export every document to PDF and check it with checkpdf.py (line 1 at the margin, lines 2..k at line 1's
# second word, lines k+1.. at the margin). Between rounds, edit first words (insert / delete letters) everywhere.
param([int]$docs = 3, [int]$paras = 30, [int]$rounds = 2, [int]$seed = 1, [switch]$exactW, [switch]$dump)
$ErrorActionPreference = 'Stop'
$s = $PSScriptRoot; $rnd = New-Object Random $seed
$key = 'HKCU:\Software\VB and VBA Program Settings\KleiKodesh\DocDesign'
$old = (Get-ItemProperty $key -Name HangingWindowMode -ErrorAction SilentlyContinue).HangingWindowMode
Set-ItemProperty $key HangingWindowMode '1'
$heb = @(0x05D1,0x05E8,0x05D0,0x05E9,0x05D9,0x05EA,0x05E9,0x05DC,0x05D5,0x05DD,0x05D0,0x05DE,0x05E8,0x05DB,0x05EA,0x05D1)
function New-Word([bool]$h, [int]$len) { $w = ''; for ($i = 0; $i -lt $len; $i++) { $w += if ($h) { [char]$heb[$rnd.Next($heb.Count)] } else { [char](97 + $rnd.Next(26)) } }; $w }
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
Write-Host "starting hidden Word with the add-in..."
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
# PID from Word's own window handle (never "the first new WINWORD": other sessions start Words at the same moment)
Add-Type -Namespace W32 -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$tmp = $w.Documents.Add(); $wpid = 0; [void][W32.U]::GetWindowThreadProcessId([IntPtr]$w.ActiveWindow.Hwnd, [ref]$wpid); $wpid = [int]$wpid; $tmp.Close([ref]0)
$fail = 0; $sw = [Diagnostics.Stopwatch]::StartNew()
try {
  Start-Sleep 3
  $m = (Get-Process -Id $wpid).Modules | Where-Object { $_.ModuleName -match 'hangwin' }
  Write-Host "Word ${wpid}: hangwin.dll loaded = $([bool]$m)"
  $plan = @()   # same structure for every document: language, k (0 = plain hanging)
  for ($i = 1; $i -le $paras; $i++) { $plan += ,@(($rnd.Next(2) -eq 0), @(0,1,1,2,2)[$rnd.Next(5)]) }
  $planArg = ($plan | ForEach-Object { $(if ($_[0]) { 'h' } else { 'e' }) + $_[1] }) -join ','
  $ds = @()
  for ($n = 1; $n -le $docs; $n++) {
    $d = $w.Documents.Add(); $ds += $d
    $text = foreach ($pl in $plan) {
      $h = $pl[0]; $t = New-Word $h (2 + $rnd.Next(9))
      for ($j = 0; $j -lt 30 + $rnd.Next(30); $j++) { $t += ' ' + (New-Word $h (2 + $rnd.Next(6))) }
      $t
    }
    $d.Content.Text = ($text -join "`r")
    $d.Content.ParagraphFormat.KeepTogether = -1; $d.Content.ParagraphFormat.SpaceAfter = 8; $d.Content.ParagraphFormat.Alignment = 3
    for ($i = 1; $i -le $paras; $i++) { $d.Paragraphs($i).ReadingOrder = [int](-not $plan[$i-1][0]) }
    $d.Repaginate()
    for ($i = 1; $i -le $paras; $i++) {
      $p = $d.Paragraphs($i); $k = $plan[$i-1][1]
      if ($k -eq 0) { $p.FirstLineIndent = -30; $p.LeftIndent = 30; continue }
      # what FirstWordHanging.ApplyClean does: W = start of paragraph -> after the first space
      $a = $p.Range; $a.Collapse(1); $b = $p.Range; $b.Collapse(1); [void]$b.MoveUntil(' '); [void]$b.Move()
      $wpt = [math]::Abs([single]$b.Information(5) - [single]$a.Information(5))
      if (-not $exactW) { $wpt *= 0.6 + 0.8 * $rnd.NextDouble() }
      $wpt = [math]::Round($wpt * 20) / 20
      $p.FirstLineIndent = -$wpt; $p.LeftIndent = [single]($wpt + 0.1 * $k)
    }
    Write-Host ("doc $n built ({0:n0}s)" -f $sw.Elapsed.TotalSeconds)
  }
  for ($r = 0; $r -le $rounds; $r++) {
    if ($r -gt 0) {
      foreach ($d in $ds) {
        for ($i = 1; $i -le $paras; $i++) {
          $p = $d.Paragraphs($i); $a = $p.Range; $a.Collapse(1)
          if ($rnd.Next(2) -eq 0) { $a.InsertBefore((New-Word $plan[$i-1][0] (1 + $rnd.Next(4)))) }
          elseif ($p.Range.Words(1).Text.Trim().Length -gt 2) { [void]$p.Range.Characters(1).Delete() }
        }
      }
    }
    $dn = 0
    foreach ($d in $ds) {
      $dn++; $pdf = "$s\stress_$dn.pdf"; $d.ExportAsFixedFormat($pdf, 17)
      $specs = for ($i = 1; $i -le $paras; $i++) {   # expected W per paragraph, from Word (line 1 positions)
        $p = $d.Paragraphs($i); $a = $p.Range; $a.Collapse(1); $b = $p.Range; $b.Collapse(1); [void]$b.MoveUntil(' '); [void]$b.Move()
        "{0}{1}:{2}" -f $(if ($plan[$i-1][0]) { 'h' } else { 'e' }), $plan[$i-1][1], [math]::Abs([single]$b.Information(5) - [single]$a.Information(5))
      }
      $out = @(python "$s\checkpdf.py" $pdf ($specs -join ','))
      if ($LASTEXITCODE -ne 0) { $fail++; $out | ForEach-Object { $cpi = if ($_ -match '^FAIL para (\d+)') { " cp " + $d.Paragraphs([int]$Matches[1]).Range.Start } else { '' }; Write-Host "  round $r doc ${dn}: $_$cpi" } }
      else { Write-Host "  round $r doc ${dn}: $($out[-1])" }
    }
    Write-Host ("round $r done ({0:n0}s), failing documents so far: $fail" -f $sw.Elapsed.TotalSeconds)
    if (-not (Get-Process -Id $wpid -ErrorAction SilentlyContinue)) { Write-Host "WORD DIED"; $fail++; break }
  }
} catch { Write-Host "ERROR: $_"; $fail++ }
finally {
  if ($dump) { python "$s\..\runin\call.py" $wpid 'C:\Users\Public\Documents\KleiKodeshProject\KleiKodeshVsto\bin\Debug\hangwin.dll' HangWinDump 0 }
  try { foreach ($d in @($w.Documents)) { $d.Close([ref]0) }; $w.Quit([ref]0) } catch {}
  Start-Sleep 1; Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue
  if ($null -eq $old) { Remove-ItemProperty $key -Name HangingWindowMode -ErrorAction SilentlyContinue } else { Set-ItemProperty $key HangingWindowMode $old }
  Write-Host ("done: $fail failing document checks ({0:n0}s); setting restored" -f $sw.Elapsed.TotalSeconds)
}

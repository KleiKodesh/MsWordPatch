# test-word32.ps1 : the 32-bit patches in a real 32-bit Word. Every case has its own hidden Word: first Word alone, then
# with the patch, so a check that would pass without the patch is seen. Exit 1 when a case fails.
param([string]$Dll = 'dll', [string]$Out = 'out', [string[]]$Case = @('hebnum', 'centerlast', 'gap', 'runin'))
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$root = Split-Path $PSScriptRoot; $Dll = (Resolve-Path $Dll).Path
New-Item -ItemType Directory -Force $Out | Out-Null; $Out = (Resolve-Path $Out).Path
. "$root\tools\ownword.ps1"
Add-Type -AssemblyName System.Drawing
$script:bad = 0
function Check($name, $ok, $detail) { if (-not $ok) { $script:bad++ }; Write-Host ("{0} {1}: {2}" -f $(if ($ok) { 'PASS' } else { 'FAIL' }), $name, $detail) }
function Inject($wpid, $file) { python "$root\hook\inject.py" $wpid "$Dll\$file" | Write-Host }
function Remote($wpid, $file, $export, $arg) { $r = python "$root\runin\call.py" $wpid "$Dll\$file" $export $arg; $r | Write-Host; [int64](($r | Select-Object -Last 1) -replace '.*returned ', '') }
function HexOf($s) { ($s.ToCharArray() | ForEach-Object { '{0:x4}' -f [int]$_ }) -join ' ' }

function Test-Hebnum($w, $wpid) {
  function Get-Results($d, $fmt, $nums) {
    [void]$d.Content.Delete()
    foreach ($n in $nums) { [void]$d.Fields.Add($d.Range($d.Content.End - 1, $d.Content.End - 1), -1, "= $n \* $fmt", $false); $d.Content.InsertAfter('|') }
    [void]$d.Fields.Update(); @($d.Fields | ForEach-Object { $_.Result.Text })
  }
  # the 392 fields of a format are made once (slow) and only updated again with the patch
  $w.ScreenUpdating = $false; $d = $w.Documents.Add(); $base = @{}; $docs = @{}
  foreach ($f in 'hebrew1', 'hebrew2') { $docs[$f] = $w.Documents.Add(); $base[$f] = Get-Results $docs[$f] $f (1..392) }
  $big0 = Get-Results $d 'hebrew1' (400, 5787)
  Inject $wpid 'hebnum.dll'
  foreach ($f in 'hebrew1', 'hebrew2') {
    [void]$docs[$f].Fields.Update(); $h = @($docs[$f].Fields | ForEach-Object { $_.Result.Text }); $diff = @(0..391 | Where-Object { $h[$_] -cne $base[$f][$_] })
    Check "hebnum $f 1..392 as Word" ($diff.Count -eq 0) "$($diff.Count) differ$(if ($diff) { ', first ' + ($diff[0] + 1) + ': ' + (HexOf $base[$f][$diff[0]]) + ' / ' + (HexOf $h[$diff[0]]) })"
  }
  $big = Get-Results $d 'hebrew1' (400, 5787)
  $want = @(([string][char]0x05EA), (-join [char[]](0x05D4, 0x05F3, 0x05EA, 0x05E9, 0x05E4, 0x05D6)))
  Check 'hebnum 400 and 5787' (($big -join '|') -ceq ($want -join '|')) "Word: $(HexOf ($big0 -join '|')) / patch: $(HexOf ($big -join '|'))"
  $r = Get-Results $d 'roman' (393, 1000); Check 'hebnum leaves roman alone' (($r -join ' ') -eq 'cccxciii m') ($r -join ' ')
}

# x extents of the ink of every text line on page 1
function Get-Lines($w, $png) {
  $w.ActiveWindow.View.Type = 3
  $mf = New-Object Drawing.Imaging.Metafile((New-Object IO.MemoryStream(, [byte[]]$w.ActiveWindow.Panes.Item(1).Pages.Item(1).EnhMetaFileBits)))
  $bmp = New-Object Drawing.Bitmap 850, 300; $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::White)
  $g.DrawImage($mf, (New-Object Drawing.Rectangle 0, 0, 850, 1100)); $bmp.Save($png)
  $rows = foreach ($y in 60..299) {
    $l = -1; $r = -1
    foreach ($x in 60..790) { if ($bmp.GetPixel($x, $y).GetBrightness() -lt 0.6) { if ($l -lt 0) { $l = $x }; $r = $x } }
    , @($l, $r)
  }
  $lines = @(); $cur = $null
  foreach ($p in $rows) { if ($p[0] -ge 0) { if ($cur) { $cur = @([Math]::Min($cur[0], $p[0]), [Math]::Max($cur[1], $p[1])) } else { $cur = $p } } elseif ($cur) { $lines += , $cur; $cur = $null } }
  , $lines
}
function Test-Centerlast($w, $wpid) {
  $see = @{}
  foreach ($on in 0, 1) {
    if ($on) { Inject $wpid 'centerlast.dll' }
    $d = $w.Documents.Add(); $tail = 'alpha beta gamma'
    $d.Content.Text = (('word ' * 23) + $tail) + "`r" + $tail
    $d.Paragraphs.Item(1).Format.Alignment = 4; $d.Paragraphs.Item(2).Format.Alignment = 1; $d.Repaginate()
    $l = Get-Lines $w "$Out\centerlast$on.png"; Write-Host "  patch=$on lines: $(($l | ForEach-Object { $_ -join '-' }) -join ', ')"
    if ($l.Count -lt 3) { Check "centerlast lines (patch=$on)" $false "$($l.Count) lines"; return }
    $a = $l[$l.Count - 2]; $b = $l[$l.Count - 1]; $full = $l[0][1] - $l[0][0]
    # centered = the same middle as the centered paragraph below, and not stretched (it may hold more words than that one)
    $see[$on] = ([Math]::Abs(($a[0] + $a[1]) - ($b[0] + $b[1])) -le 4 -and ($a[1] - $a[0]) -lt $full - 40)
    if ($on) { Check 'centerlast full lines stay stretched' (($l[0][1] - $l[0][0]) -gt 550) ($l[0] -join '-') }
    $d.Close(0)
  }
  Check 'centerlast Word alone stretches the last line' (-not $see[0]) ''
  Check 'centerlast last line stands as a centered one' $see[1] ''
}
function Test-Gap($w, $wpid) {
  $d = $w.Documents.Add()
  for ($i = 1; $i -le 12; $i++) { $d.Content.InsertParagraphAfter(); $d.Paragraphs.Last.Range.InsertAfter("Line $i."); $e = $d.Content.End - 1; $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note $i short." }
  function Xs { $d.Sections.Item(1).PageSetup.LeftMargin = $d.Sections.Item(1).PageSetup.LeftMargin; $d.Content.InsertAfter(' '); $d.Repaginate()
    # one x for each column: Word itself gives some notes of a column an x 3 pt further on, with and without the patch
    $all = @(1..12 | ForEach-Object { [double]$d.Footnotes.Item($_).Range.Information(5) } | Sort-Object -Unique); $cols = @()
    foreach ($v in $all) { if (-not $cols -or $v - $cols[-1] -gt 6) { $cols += $v } }; , $cols }
  foreach ($c in 2, 3) {
    $d.Sections.Item(1).Range.FootnoteOptions.LayoutColumns = $c
    $hooks = Remote $wpid 'ftnlay.dll' FtnLayRemote 0; if ($c -eq 2) { Check 'ftnlay hooks installed (3 = gap and run-in)' ($hooks -eq 3) $hooks }
    $x0 = Xs; Write-Host "  cols=$c Word gap: $($x0 -join ' / ')"
    foreach ($g in 0, 1440, 288) {
      [void](Remote $wpid 'ftnlay.dll' FtnLayRemote ($g + 1)); $x = Xs
      # the gap grows by (g-720) twips and the columns share the loss: column k moves k*(g-720)/c twips
      $want = @(0..($c - 1) | ForEach-Object { $x0[$_] + $_ * ($g - 720) / 20 / $c })
      $ok = $x.Count -eq $c -and $x0.Count -eq $c -and -not (0..($c - 1) | Where-Object { [Math]::Abs($x[$_] - $want[$_]) -gt 1.5 })
      Check "gap cols=$c $g twips" $ok "$($x -join ' / ') (expected $($want -join ' / '))"
    }
  }
}
# a Word whose code the patches do not know: they load, change nothing and say so
function Test-Inert($w, $wpid) {
  $r = Remote $wpid 'ftnlay.dll' FtnLayRemote 0x10001; Check 'ftnlay stays off' ($r -eq 0) $r
  $see = @(); $d = $w.Documents.Add(); $d.Content.Text = (('word ' * 23) + 'alpha beta gamma') + "`rend"; $d.Paragraphs.Item(1).Format.Alignment = 4; $d.Repaginate()
  $l = Get-Lines $w "$Out\inert0.png"; $see += ($l | ForEach-Object { $_ -join '-' }) -join ', '; Inject $wpid 'centerlast.dll'
  $d.Content.InsertAfter('.'); $d.Paragraphs.Item(1).Format.Alignment = 0; $d.Paragraphs.Item(1).Format.Alignment = 4; $d.Undo(3) | Out-Null; $d.Repaginate()
  $l = Get-Lines $w "$Out\inert1.png"; $see += ($l | ForEach-Object { $_ -join '-' }) -join ', '
  Check 'centerlast stays off' ($see[0] -match '\d+-\d+, \d+-\d+' -and $see[0] -eq $see[1]) ($see -join ' / ')
}
function Test-Runin($w, $wpid) {
  $d = $w.Documents.Add(); $d.Content.Text = 'Main text.'
  foreach ($i in 1..4) { $e = $d.Content.End - 1; $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i text." }
  $e1 = $d.Footnotes.Item(1).Range.End; $m = $d.StoryRanges.Item(2); $m.SetRange($e1, $e1 + 1); $m.Font.Hidden = 1
  $w.ActiveWindow.View.ShowAll = $false; $w.ActiveWindow.View.ShowHiddenText = $false
  function Ys($tag) {
    $d.Footnotes.Item(1).Range.InsertAfter('y'); $d.Repaginate(); $pdf = "$Out\runin-$tag.pdf"; $d.SaveAs2([string]$pdf, 17)
    python "$root\ci\notelines.py" $pdf | ForEach-Object { Write-Host "  $tag $_"; $_ }
  }
  $a = @(Ys 'word'); $r = Remote $wpid 'ftnlay.dll' FtnLayRemote 0x10000; Check 'run-in hook' (($r -band 2) -ne 0) $r
  $b = @(Ys 'patch')
  $count = { param($l, $n) @($l | Where-Object { $_ -match "Note$n" }).Count }
  Check 'run-in Word alone does not join them once' (-not (@($a | Where-Object { $_ -match 'Note1.*Note2' }).Count -eq 1 -and (& $count $a 2) -eq 1)) ''
  Check 'run-in notes 1 and 2 on one line' (@($b | Where-Object { $_ -match 'Note1.*Note2' }).Count -eq 1) ''
  Check 'run-in every note once' (-not (1..4 | Where-Object { (& $count $b $_) -ne 1 })) ''
}

foreach ($c in $Case) {
  Write-Host "=== $c"; $w = $null; $wpid = 0
  try {
    $w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
    $wpid = Get-OwnWordPid $w; $m = (Get-Process -Id $wpid).MainModule.FileName; Write-Host "Word $($w.Build) pid $wpid $m"
    $t = [Diagnostics.Stopwatch]::StartNew(); & "Test-$c" $w $wpid
    Check "$c Word still alive" ($null -ne (Get-Process -Id $wpid -ErrorAction SilentlyContinue)) "$([int]$t.Elapsed.TotalSeconds) s"
  } catch { Check $c $false "$_ $($_.ScriptStackTrace)" }
  finally { if ($wpid) { Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue } }
}
Get-WinEvent -FilterHashtable @{ LogName = 'Application'; ProviderName = 'Application Error' } -MaxEvents 5 -ErrorAction SilentlyContinue | Where-Object { $_.Message -match 'WINWORD' } | ForEach-Object { Check 'crash in the event log' $false $_.Message }
Write-Host "$script:bad failed"; exit [int]($script:bad -gt 0)

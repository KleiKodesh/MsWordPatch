# test-word.ps1 : the patches in a real Word, 32-bit or 64-bit (-Bits; python and the DLLs must be of the same kind). Every case has its own hidden Word: first Word alone, then
# with the patch, so a check that would pass without the patch is seen. Exit 1 when a case fails.
# -AddIn: nothing is injected; the installed Klei Kodesh add-in is switched on in the running Word and loads its own patches,
# with the settings its pane would have saved. The case 'startup' is an ordinary start of Word with the add-in on.
param([string]$Dll = 'dll', [string]$Out = 'out', [string[]]$Case = @('hebnum', 'centerlast', 'gap', 'runin', 'fntable', 'hangwin', 'vjust'), [int]$Hooks = 3, [switch]$AddIn, [ValidateSet('32', '64')][string]$Bits = '32')
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$root = Split-Path $PSScriptRoot; if (-not $AddIn) { $Dll = (Resolve-Path $Dll).Path }
New-Item -ItemType Directory -Force $Out | Out-Null; $Out = (Resolve-Path $Out).Path
. "$root\tools\ownword.ps1"
Add-Type -AssemblyName System.Drawing
# A Word that is seen (Word 2013 has to be, Get-Lines) turns calls away while it is busy: ask again for up to 30 s
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
[ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IOleMessageFilter {
  [PreserveSig] int HandleInComingCall(int type, IntPtr task, int ticks, IntPtr info);
  [PreserveSig] int RetryRejectedCall(IntPtr task, int ticks, int reject);
  [PreserveSig] int MessagePending(IntPtr task, int ticks, int type);
}
public class BusyFilter : IOleMessageFilter {
  [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter f, out IOleMessageFilter old);
  delegate bool Each(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(Each f, IntPtr l);
  [DllImport("user32.dll")] static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, int m, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int how);
  public static int Pid;   // the Word of the running case
  // A dialog Word shows (unlicensed: activation) holds every call up: close it, and say which
  static void CloseDialogs() {
    EnumWindows(delegate(IntPtr h, IntPtr l) {
      int pid; GetWindowThreadProcessId(h, out pid); if (pid != Pid || Pid == 0 || !IsWindowVisible(h)) return true;
      StringBuilder c = new StringBuilder(200), t = new StringBuilder(200); GetClassName(h, c, 200); GetWindowText(h, t, 200);
      bool dialog = c.ToString() == "NUIDialog" || c.ToString() == "#32770";
      Console.WriteLine("  Word is busy; its window [" + c + "] '" + t + "'" + (dialog ? ": closed" : ""));
      if (dialog) PostMessage(h, 0x10, IntPtr.Zero, IntPtr.Zero);
      return true; }, IntPtr.Zero);
  }
  static int last;
  static BusyFilter keep;
  public static int On() { IOleMessageFilter old; keep = new BusyFilter(); return CoRegisterMessageFilter(keep, out old); }
  public int HandleInComingCall(int type, IntPtr task, int ticks, IntPtr info) { return 0; }
  public int RetryRejectedCall(IntPtr task, int ticks, int reject) {
    if (ticks > 1500 && Math.Abs(Environment.TickCount - last) > 3000) { last = Environment.TickCount; CloseDialogs(); }
    return ticks < 30000 ? 200 : -1; }
  public int MessagePending(IntPtr task, int ticks, int type) { return 2; }
}
'@
$hr = [BusyFilter]::On(); if ($hr) { Write-Host "no message filter: $hr, $([Threading.Thread]::CurrentThread.GetApartmentState())" }
$script:bad = 0
function Check($name, $ok, $detail) { if (-not $ok) { $script:bad++ }; Write-Host ("{0} {1}: {2}" -f $(if ($ok) { 'PASS' } else { 'FAIL' }), $name, $detail) }
function Inject($wpid, $file) { python "$root\hook\inject.py" $wpid "$Dll\$file" | Write-Host }
function Remote($wpid, $file, $export, $arg) { $r = python "$root\runin\call.py" $wpid "$Dll\$file" $export $arg; $r | Write-Host; [int64](($r | Select-Object -Last 1) -replace '.*returned ', '') }

# ---- the patches through the installed add-in ----
$addinKey = 'HKCU:\Software\Microsoft\Office\Word\Addins\KleiKodesh'
$settings = 'HKCU:\Software\VB and VBA Program Settings\KleiKodesh\DocDesign'
function Set-Pane($h) { if (-not (Test-Path $settings)) { New-Item $settings -Force | Out-Null }; foreach ($k in $h.Keys) { Set-ItemProperty $settings $k "$($h[$k])" } }
function Get-AddIn($w) { foreach ($a in $w.COMAddIns) { if ($a.ProgId -eq 'KleiKodesh') { return $a } }; throw 'Word does not list the add-in' }
# Off and on again: the add-in reads its settings when it starts.
function Connect-AddIn($w, $wpid, $file) {
  $a = Get-AddIn $w
  if ($a.Connect) { $a.Connect = $false }
  $a.Connect = $true
  Check "add-in is on in Word" ([bool](Get-AddIn $w).Connect) ''
  Check-Module $wpid $file
}
function Check-Module($wpid, $file) {
  # asked from a process of Word's own kind: a 64-bit one may not see the DLLs of a 32-bit Word
  $m = @(& "$env:WINDIR\$(if ($Bits -eq '32') { 'SysWOW64' } else { 'System32' })\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -Command "(Get-Process -Id $wpid).Modules | Where-Object ModuleName -eq '$file' | ForEach-Object FileName")
  Check "$file loaded once, by the add-in, the $Bits-bit one" ($m.Count -eq 1 -and ($m[0] -match '\\x86\\[^\\]+$') -eq ($Bits -eq '32')) ($m -join '; ')
}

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
  if ($AddIn) { Set-Pane @{ HebNumEnabled = 1 }; Connect-AddIn $w $wpid 'hebnum.dll' } else { Inject $wpid 'hebnum.dll' }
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
  # Word 2013 has no page picture until its window is drawn
  $bits = $null
  for ($try = 0; -not $bits -and $try -le 20; $try++) {
    $v = $w.ActiveWindow
    if ($try) {
      if ($try -eq 1 -or $try % 5 -eq 0) { Write-Host "  try $($try): $why; pages '$($v.Panes.Item(1).Pages.Count)' of $($v.Panes.Count) panes, visible $($w.Visible), state $($v.WindowState), $($v.Width) x $($v.Height), view $($v.View.Type), screen updating $($w.ScreenUpdating)" }
      if ($try -eq 1) { [void][BusyFilter]::ShowWindow([IntPtr]$v.Hwnd, 4) }   # seen, without Word's own start as a seen program
      if ($try -eq 5) { $w.ScreenUpdating = $true; $w.Visible = $true; $v.Visible = $true }
      if ($try -eq 7) { $v.WindowState = 0; $v.Width = 700; $v.Height = 500 }
      if ($try -eq 11) { $v.WindowState = 1 }
      if ($try -eq 15) { $v.View.Type = 1; $v.View.Type = 3 }
      try { $v.Activate(); $w.ScreenRefresh() } catch { Write-Host "  $_" }; Start-Sleep -Milliseconds 300
    }
    try { $bits = [byte[]]$w.ActiveWindow.Panes.Item(1).Pages.Item(1).EnhMetaFileBits } catch { $why = "$_" }
  }
  if (-not $bits) { throw "no page picture: $why" }
  if ($try -gt 1) { Write-Host "  page picture at try $($try - 1)" }
  $mf = New-Object Drawing.Imaging.Metafile((New-Object IO.MemoryStream(, $bits)))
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
    if ($on) { if ($AddIn) { Set-Pane @{ CenterLastLineMode = 1 }; Connect-AddIn $w $wpid 'centerlast.dll' } else { Inject $wpid 'centerlast.dll' } }
    foreach ($mode in 15, 14) {   # a document of Word 2013 and later, and one in the compatibility mode of Word 2010
      $d = $w.Documents.Add(); $d.SetCompatibilityMode($mode); $tail = 'alpha beta gamma'
      $d.Content.Text = (('word ' * 23) + $tail) + "`r" + $tail
      $d.Paragraphs.Item(1).Format.Alignment = 4; $d.Paragraphs.Item(2).Format.Alignment = 1; $d.Repaginate()
      $l = Get-Lines $w "$Out\centerlast$on-$mode.png"; Write-Host "  patch=$on mode $($d.CompatibilityMode) lines: $(($l | ForEach-Object { $_ -join '-' }) -join ', ')"
      if ($l.Count -lt 3) { Check "centerlast lines (patch=$on, mode $mode)" $false "$($l.Count) lines"; $d.Close(0); continue }
      $a = $l[$l.Count - 2]; $b = $l[$l.Count - 1]; $full = $l[0][1] - $l[0][0]
      # centered = the same middle as the centered paragraph below, and not stretched (it may hold more words than that one)
      $see["$on $mode"] = ([Math]::Abs(($a[0] + $a[1]) - ($b[0] + $b[1])) -le 4 -and ($a[1] - $a[0]) -lt $full - 40)
      if ($on) { Check "centerlast mode $mode full lines stay stretched" ($full -gt 550) ($l[0] -join '-') }
      $d.Close(0)
    }
  }
  foreach ($mode in 15, 14) {
    Check "centerlast mode $mode Word alone stretches the last line" ($see["0 $mode"] -eq $false) ''
    Check "centerlast mode $mode last line stands as a centered one" ($see["1 $mode"] -eq $true) ''
  }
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
    if ($AddIn) { if ($c -eq 3) { Set-Pane @{ FtnGapEnabled = 0 }; Connect-AddIn $w $wpid 'ftnlay.dll' } }
    else { $got = Remote $wpid 'ftnlay.dll' FtnLayRemote 0; if ($c -eq 2) { Check "ftnlay hooks installed (1 = gap, 2 = run-in), expected $Hooks" ($got -eq $Hooks) $got } }
    $x0 = Xs; Write-Host "  cols=$c Word gap: $($x0 -join ' / ')"
    foreach ($g in 0, 1440, 288) {
      if ($AddIn) { Set-Pane @{ FtnGapEnabled = 1; FtnGapTwips = $g }; Connect-AddIn $w $wpid 'ftnlay.dll' } else { [void](Remote $wpid 'ftnlay.dll' FtnLayRemote ($g + 1)) }
      $x = Xs
      # the gap grows by (g-720) twips and the columns share the loss: column k moves k*(g-720)/c twips
      $want = @(0..($c - 1) | ForEach-Object { $x0[$_] + $_ * ($g - 720) / 20 / $c })
      $ok = $x.Count -eq $c -and $x0.Count -eq $c -and -not (0..($c - 1) | Where-Object { [Math]::Abs($x[$_] - $want[$_]) -gt 1.5 })
      Check "gap cols=$c $g twips" $ok "$($x -join ' / ') (expected $($want -join ' / '))"
    }
  }
}
function Test-Runin($w, $wpid) {
  $d = $w.Documents.Add(); $d.Content.Text = 'Main text.'
  foreach ($i in 1..4) { $e = $d.Content.End - 1; $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i text." }
  function Mark($i) { $e1 = $d.Footnotes.Item($i).Range.End; $m = $d.StoryRanges.Item(2); $m.SetRange($e1, $e1 + 1); $m }
  if (-not $AddIn) { (Mark 1).Font.Hidden = 1 }
  $w.ActiveWindow.View.ShowAll = $false; $w.ActiveWindow.View.ShowHiddenText = $false
  function Ys($tag) {
    $d.Footnotes.Item(1).Range.InsertAfter('y'); $d.Repaginate(); $pdf = "$Out\runin-$tag.pdf"; $d.SaveAs2([string]$pdf, 17)
    python "$root\ci\notelines.py" $pdf | ForEach-Object { Write-Host "  $tag $_"; $_ }
  }
  $a = @(Ys 'word')
  if ($AddIn) {   # the document says run-in; the add-in hides the marks itself when the document is saved
    Connect-AddIn $w $wpid 'ftnlay.dll'; [void]$d.Variables.Add('KleiKodeshRunInFootnotes', '1')
  } else { $r = Remote $wpid 'ftnlay.dll' FtnLayRemote 0x10000; Check 'run-in hook' (($r -band 2) -ne 0) $r }
  $b = @(Ys 'patch')
  if ($AddIn) { $hid = @(1..3 | ForEach-Object { (Mark $_).Font.Hidden }); Check 'run-in the add-in joined notes 1-3 to the next' (-not ($hid | Where-Object { $_ -ne -1 })) ($hid -join ' ') }
  $count = { param($l, $n) @($l | Where-Object { $_ -match "Note$n" }).Count }
  Check 'run-in Word alone does not join them once' (-not (@($a | Where-Object { $_ -match 'Note1.*Note2' }).Count -eq 1 -and (& $count $a 2) -eq 1)) ''
  Check 'run-in notes 1 and 2 on one line' (@($b | Where-Object { $_ -match 'Note1.*Note2' }).Count -eq 1) ''
  Check 'run-in every note once' (-not (1..4 | Where-Object { (& $count $b $_) -ne 1 })) ''
}

# A table inside a footnote: its cells end where Word says, not where the note ends. The page must be as Word alone draws it.
function Test-Fntable($w, $wpid) {
  $d = $w.Documents.Add(); $d.Content.Text = 'Main text.'
  foreach ($i in 1..3) { $e = $d.Content.End - 1; $f = $d.Footnotes.Add($d.Range($e, $e)); $f.Range.Text = "Note$i text." }
  $r = $d.Footnotes.Item(2).Range; $r.InsertParagraphAfter(); $r = $d.Footnotes.Item(2).Range; $r.Collapse(0)
  $t = $d.Tables.Add($r, 2, 2); $n = 0
  foreach ($y in 1, 2) { foreach ($x in 1, 2) { $n++; $t.Cell($y, $x).Range.Text = "Cell$n one`rCell$n two" } }
  Check 'fntable the table is in the footnote' ($d.StoryRanges.Item(2).Tables.Count -eq 1) ''
  function Lines2($tag) { $d.Footnotes.Item(1).Range.InsertAfter('y'); $d.Repaginate(); $pdf = "$Out\fntable-$tag.pdf"; $d.SaveAs2([string]$pdf, 17)
    python "$root\ci\notelines.py" $pdf | ForEach-Object { Write-Host "  $tag $_"; $_ -replace 'text\.y+', 'text.' } }
  $a = @(Lines2 'word')
  if ($AddIn) { Connect-AddIn $w $wpid 'ftnlay.dll' } else { $r = Remote $wpid 'ftnlay.dll' FtnLayRemote 0x10000; Check 'fntable run-in hook' (($r -band 2) -ne 0) $r }
  $b = @(Lines2 'patch')
  Check 'fntable every cell is drawn' (-not (1..4 | Where-Object { ($a -join ' ') -notmatch "Cell$_ two" })) ''
  Check 'fntable as Word alone' (($a -join '|') -eq ($b -join '|')) "$($a.Count) / $($b.Count) lines"
}

# Window: line 1 full, the next k lines start under the end of the first word, the rest full again. Stored as a hanging indent
# (first -W, left W + 0.1 pt for each window line); Word alone indents every line after the first.
function Test-Hangwin($w, $wpid) {
  $heb = { param([int[]]$c) -join [char[]]$c }
  $first = & $heb 0x05D1, 0x05E8, 0x05D0, 0x05E9, 0x05D9, 0x05EA; $word = & $heb 0x05DE, 0x05D9, 0x05DC, 0x05D4
  $paras = @(
    @{ name = 'English, 1 line'; k = 1; rtl = $false; text = 'Beginning ' + ('word ' * 75).Trim() }
    @{ name = 'English, 2 lines'; k = 2; rtl = $false; text = 'Beginning ' + ('word ' * 75).Trim() }
    @{ name = 'Hebrew, 1 line'; k = 1; rtl = $true; text = "$first " + ("$word " * 75).Trim() }
    @{ name = 'English, 1 line, mode 14'; k = 1; rtl = $false; mode = 14; text = 'Beginning ' + ('word ' * 75).Trim() }
    @{ name = 'plain hanging indent'; k = 0; rtl = $false; text = 'Beginning ' + ('word ' * 75).Trim() })
  function Width($p) {   # start of the paragraph -> after its first space, pt
    $a = $p.Range; $a.Collapse(1); $b = $p.Range; $b.Collapse(1); [void]$b.MoveUntil(' '); [void]$b.Move()
    [Math]::Abs([double]$b.Information(5) - [double]$a.Information(5)) }
  # how far each line's start stands in from line 1's, px at 100 dpi
  function Starts($p, $png) { $l = Get-Lines $w $png; $l0 = $l[0]; @($l | ForEach-Object { if ($p.rtl) { $l0[1] - $_[1] } else { $_[0] - $l0[0] } }) }
  # where line 1's second word is drawn, px from the line's start: Word's Information(5) is a space off there in Hebrew
  function Word2($p, $png) {
    $b = New-Object Drawing.Bitmap $png; $dark = { param($x, $y) $b.GetPixel($x, $y).GetBrightness() -lt 0.6 }
    $y0 = 60; while (-not (60..790 | Where-Object { & $dark $_ $y0 } | Select-Object -First 1)) { $y0++ }
    $y1 = $y0; while (60..790 | Where-Object { & $dark $_ $y1 } | Select-Object -First 1) { $y1++ }
    $xs = @($(if ($p.rtl) { 790..60 } else { 60..790 }) | Where-Object { $x = $_; ($y0..($y1 - 1)) | Where-Object { & $dark $x $_ } | Select-Object -First 1 }); $b.Dispose()
    foreach ($i in 1..($xs.Count - 1)) { if ([Math]::Abs($xs[$i] - $xs[$i - 1]) -ge 3) { return [Math]::Abs($xs[$i] - $xs[0]) } } }
  function Is($s, $px, $k) { $s.Count -ge 4 -and -not (1..($s.Count - 1) | Where-Object { [Math]::Abs($s[$_] - $(if ($_ -le $k) { $px } else { 0 })) -gt 4 }) }
  $on = 0
  foreach ($q in $paras) {
    $d = $w.Documents.Add(); if ($q.mode) { $d.SetCompatibilityMode($q.mode) }; $d.Content.Text = $q.text; $p = $d.Paragraphs.Item(1); $w.ActiveWindow.View.Type = 3
    $p.Format.ReadingOrder = $(if ($q.rtl) { 0 } else { 1 }); $p.Format.Alignment = 3
    # as typed Hebrew: runs marked right-to-left (text put in through the object model is not, on an English machine)
    if ($q.rtl) { $p.Range.Select(); $w.Selection.RtlRun() }
    $d.Repaginate(); $wpt = [Math]::Round((Width $p) * 20) / 20; $p.Format.FirstLineIndent = -$wpt; $p.Format.LeftIndent = [single]($wpt + 0.1 * $q.k); $d.Repaginate()
    $q.d = $d; $q.p = $p; $q.w = $wpt; $s = Starts $q "$Out\hangwin-$on-0.png"; $on++
    Check "hangwin $($q.name): Word alone indents every line" (Is $s ($wpt / 0.72) 99) "W $wpt pt = $([int]($wpt / 0.72)) px; $($s -join ' ')"
  }
  if ($AddIn) { Set-Pane @{ HangingWindowMode = 1 }; Connect-AddIn $w $wpid 'hangwin.dll' }
  else { $r = Remote $wpid 'hangwin.dll' HangWinRemote 1; Check 'hangwin hooks installed' ($r -eq 1) $r }
  $on = 0
  foreach ($q in $paras) {
    # Laid out whole, as when a document is opened: after an edit further on, Word 2019 and 2021 LTSC keep line 1, where the first word is measured
    $q.d.Activate(); $q.p.Range.InsertAfter(' x'); foreach ($i in 1, 0) { $q.p.Format.RightIndent = $i; $q.d.Repaginate() }; $s = Starts $q "$Out\hangwin-$on-1.png"
    $x = if ($q.rtl) { Word2 $q "$Out\hangwin-$on-1.png" } else { $q.w / 0.72 }
    Check "hangwin $($q.name): with the patch" (Is $s $x $(if ($q.k) { $q.k } else { 99 })) "second word at $([int]$x) px; $($s -join ' ')"
    if ($q.k) {   # a longer first word: the window follows, though the stored indent stays
      $q.p.Range.InsertBefore($(if ($q.rtl) { $word } else { 'Extra' })); if ($q.rtl) { $q.p.Range.Select(); $w.Selection.RtlRun() }; $q.d.Repaginate(); $s = Starts $q "$Out\hangwin-$on-2.png"; $x2 = if ($q.rtl) { Word2 $q "$Out\hangwin-$on-2.png" } else { (Width $q.p) / 0.72 }
      Check "hangwin $($q.name): follows a changed first word" ((Is $s $x2 $q.k) -and $x2 -gt $x + 14 -and [Math]::Abs($q.p.FirstLineIndent + $q.w) -lt 0.06) "second word at $([int]$x2) px; $($s -join ' '); stored $($q.p.FirstLineIndent)"
    }
    $on++
  }
  if (-not $AddIn) {
    foreach ($i in 1..4) { Write-Host "  count $($i): $(Remote $wpid 'hangwin.dll' HangWinRemote (100 + $i))" }
    $n = Remote $wpid 'hangwin.dll' HangWinRemote 105; foreach ($q in $paras) { $q.d.Close(0) }; $m = Remote $wpid 'hangwin.dll' HangWinRemote 105
    Check 'hangwin closed documents are forgotten' ($n -ge 3 -and $m -eq 0) "$n -> $m"
  }
}

# Vertical "Justified", Hebrew, two columns, footnotes (vjust\bug.docx): Word alone runs a full column into its footnotes.
function Test-Vjust($w, $wpid) {
  function Gaps($tag) {
    # as the first tests of this patch did it (vjust\fixtest.ps1): read-only, pages counted, exported
    $f = "$Out\vjust-$tag.docx"; Copy-Item "$root\vjust\bug.docx" $f; $d = $w.Documents.Open($f, $false, $true); Write-Host "  $tag opened"
    Write-Host "  $tag pages $($d.ComputeStatistics(2))"; $d.ExportAsFixedFormat("$Out\vjust-$tag.pdf", 17); Write-Host "  $tag exported"; $d.Close(0)
    $l = @(python "$root\ci\vjgaps.py" "$Out\vjust-$tag.pdf"); $l | ForEach-Object { Write-Host "  $tag $_" }; [int]($l[-1] -replace '\D') }
  $a = Gaps 'word'; Check 'vjust Word alone runs into the footnotes' ($a -gt 0) "$a columns"
  if ($AddIn) { Set-Pane @{ VjMode = 1 }; Connect-AddIn $w $wpid 'vjfix.dll' }
  else { Inject $wpid 'vjfix.dll'; $r = Remote $wpid 'vjfix.dll' VjFixRemote 1; Check 'vjust hooks installed' ($r -band 1) $r }
  $b = Gaps 'patch'; Check 'vjust no column runs into the footnotes' ($b -eq 0) "$b columns"
  if (-not $AddIn) {
    $r = Remote $wpid 'vjfix.dll' VjFixRemote 0; Check 'vjust bands mirrored' (($r -shr 16) -gt 0) ($r -shr 16)
    $c = Gaps 'off'; Check 'vjust switched off: as Word alone' ($c -eq $a) "$c columns"
  }
}

# An ordinary start with everything on: Word itself loads the add-in, the add-in its patches.
function Test-Startup($w, $wpid) {
  $a = Get-AddIn $w; Check 'startup add-in is on by itself' ([bool]$a.Connect) ''
  foreach ($f in 'hebnum.dll', 'centerlast.dll', 'ftnlay.dll', 'hangwin.dll', 'vjfix.dll') { Check-Module $wpid $f }
  $d = $w.Documents.Add(); $f = $d.Fields.Add($d.Range(0, 0), -1, '= 400 \* hebrew1', $false)
  Check 'startup 400 in Hebrew' ($f.Result.Text -ceq [string][char]0x05EA) (HexOf $f.Result.Text)
}

foreach ($c in $Case) {
  Write-Host "=== $c"; $w = $null; $wpid = 0
  try {
    if ($AddIn) {
      Remove-Item $settings -Recurse -ErrorAction SilentlyContinue
      if ($c -eq 'startup') { Set-Pane @{ CenterLastLineMode = 1; FtnGapEnabled = 1; FtnGapTwips = 288; HangingWindowMode = 1 } }
      Set-ItemProperty $addinKey LoadBehavior $(if ($c -eq 'startup') { 3 } else { 0 }) -Type DWord
    }
    $w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
    $wpid = Get-OwnWordPid $w; [BusyFilter]::Pid = $wpid; $m = (Get-Process -Id $wpid).MainModule.FileName; Write-Host "Word $($w.Build) pid $wpid $m"
    if ((Get-WordBits $wpid) -ne $Bits) { throw "this Word is not $Bits-bit" }
    # what is on the screen after 1, 2, 3 minutes, to see what a Word that hangs waits for
    $eye = Start-Job -ArgumentList "$Out\screen-$c" { param($o) Add-Type -AssemblyName System.Drawing, System.Windows.Forms
      foreach ($i in 1..3) { Start-Sleep 60; $r = [Windows.Forms.Screen]::PrimaryScreen.Bounds; $b = New-Object Drawing.Bitmap $r.Width, $r.Height
        [Drawing.Graphics]::FromImage($b).CopyFromScreen(0, 0, 0, 0, $r.Size); $b.Save("$o-$i.png") } }
    $t = [Diagnostics.Stopwatch]::StartNew(); & "Test-$c" $w $wpid
    Check "$c Word still alive" ($null -ne (Get-Process -Id $wpid -ErrorAction SilentlyContinue)) "$([int]$t.Elapsed.TotalSeconds) s"
  } catch { Check $c $false "$_ $($_.ScriptStackTrace)" }
  finally { if ($eye) { Stop-Job $eye; Remove-Job $eye -Force; $eye = $null }; if ($wpid) { Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue } }
}
Get-WinEvent -FilterHashtable @{ LogName = 'Application'; ProviderName = 'Application Error' } -MaxEvents 5 -ErrorAction SilentlyContinue | Where-Object { $_.Message -match 'WINWORD' } | ForEach-Object { Check 'crash in the event log' $false $_.Message }
Write-Host "$script:bad failed"; exit [int]($script:bad -gt 0)

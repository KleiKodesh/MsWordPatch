# samelettertest.ps1 : window position vs line 1's second word, with every word starting with "x" (no glyph-shape noise).
# Hidden Word + add-in (mode 1); $paras English paragraphs, first word length 2..12, window k=1 marker; export PDF;
# prints the distribution of (window line ink start - line 1 second word ink start) in px at 150 dpi.
param([int]$paras = 120, [string]$mode = "1", [switch]$ltr)
$ErrorActionPreference = 'Stop'
$s = $PSScriptRoot; $rnd = New-Object Random 4
$key = 'HKCU:\Software\VB and VBA Program Settings\KleiKodesh\DocDesign'
$old = (Get-ItemProperty $key -Name HangingWindowMode -ErrorAction SilentlyContinue).HangingWindowMode
Add-Type -Namespace W32 -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
$out = "$s\sameletter.pdf"
if ($args) { $out = $args[0] }
$id = $null
try {
  Set-ItemProperty $key HangingWindowMode $mode
  $w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
  $d = $w.Documents.Add(); $p0 = 0; [void][W32.U]::GetWindowThreadProcessId([IntPtr]$w.ActiveWindow.Hwnd, [ref]$p0); $id = [int]$p0
  Write-Host "hidden Word $id"
  function New-W([int]$n) { $b = New-Object Text.StringBuilder 'x'; for ($c = 0; $c -lt $n; $c++) { [void]$b.Append([char](97 + $rnd.Next(26))) }; $b.ToString() }
  $text = for ($i = 0; $i -lt $paras; $i++) {
    $t = New-Object Text.StringBuilder (New-W (1 + $i % 11))
    for ($j = 0; $j -lt 30; $j++) { [void]$t.Append(' ').Append((New-W (1 + $rnd.Next(5)))) }
    $t.ToString()
  }
  Write-Host "text ready"
  $d.Content.Text = $text -join "`r"; $d.Content.ParagraphFormat.Alignment = 3; $d.Content.ParagraphFormat.SpaceAfter = 8; if ($ltr) { $d.Content.ParagraphFormat.ReadingOrder = 1 }
  $d.Content.ParagraphFormat.FirstLineIndent = -30; $d.Content.ParagraphFormat.LeftIndent = [single]30.1; Write-Host "formatted"
  $d.ExportAsFixedFormat($out, 17); Write-Host "exported $out"
  python "$s\..\runin\call.py" $id 'C:\Users\Public\Documents\KleiKodeshProject\KleiKodeshVsto\bin\Debug\hangwin.dll' HangWinDump 0
} finally {
  if ($id) { try { $d.Close([ref]0); $w.Quit([ref]0) } catch {}; Start-Sleep 1; Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
  if ($null -eq $old) { Remove-ItemProperty $key -Name HangingWindowMode -ErrorAction SilentlyContinue } else { Set-ItemProperty $key HangingWindowMode $old }
}
python -c @"
import sys, collections; sys.path.insert(0, r'$s'); import checkpdf as c
d = collections.Counter()
for pg, (w, h, px) in enumerate(c.pages(r'$out'), 1):
    ls = c.lines_of(w, h, px)
    for a, b in zip(ls, ls[1:]):
        if b['y0'] - a['y0'] < 40 and a['left'] < 195 and b['left'] > 195:
            e = [x for x in c.gap_ends(a, False, 4) if abs(x - b['left']) <= 15]
            if e: d[b['left'] - min(e, key=lambda x: abs(x - b['left']))] += 1
print('window minus second word (px @150dpi):', sorted(d.items()))
"@

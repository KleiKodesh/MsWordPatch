# timing.ps1 : layout cost of hangwin.dll. Builds one document ($paras window paragraphs, Hebrew/English) as .docx, then
# for each run starts a fresh hidden Word with the add-in in mode 1 (DLL) or 0 (no DLL), alternating, opens the file and
# times full layout (Repaginate) and PDF export. Prints medians. User's HangingWindowMode restored.
param([int]$paras = 300, [int]$runs = 5)
$ErrorActionPreference = 'Stop'
$s = $PSScriptRoot; $rnd = New-Object Random 3
$key = 'HKCU:\Software\VB and VBA Program Settings\KleiKodesh\DocDesign'
$old = (Get-ItemProperty $key -Name HangingWindowMode -ErrorAction SilentlyContinue).HangingWindowMode
$heb = @(0x05D1,0x05E8,0x05D0,0x05E9,0x05D9,0x05EA,0x05DC,0x05D5,0x05DD,0x05DE,0x05DB)
function New-Word([bool]$h, [int]$len) { $w = ''; for ($i = 0; $i -lt $len; $i++) { $w += if ($h) { [char]$heb[$rnd.Next($heb.Count)] } else { [char](97 + $rnd.Next(26)) } }; $w }
Add-Type -Namespace W32 -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
function Get-WordPid($w) { $t = $w.Documents.Add(); $p = 0; [void][W32.U]::GetWindowThreadProcessId([IntPtr]$w.ActiveWindow.Hwnd, [ref]$p); $t.Close([ref]0); [int]$p }
function Start-Word { $w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0; @($w, (Get-WordPid $w)) }
function Stop-Word($w, $id) { try { foreach ($d in @($w.Documents)) { $d.Close([ref]0) }; $w.Quit([ref]0) } catch {}; Start-Sleep 1; Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
$doc = "$s\timing_doc.docx"
try {
  Set-ItemProperty $key HangingWindowMode '0'
  $w, $id = Start-Word
  $d = $w.Documents.Add()
  $text = for ($i = 0; $i -lt $paras; $i++) { $h = $i % 2 -eq 0; $t = New-Word $h (3 + $rnd.Next(6)); for ($j = 0; $j -lt 40; $j++) { $t += ' ' + (New-Word $h (2 + $rnd.Next(6))) }; $t }
  $d.Content.Text = $text -join "`r"; $d.Content.ParagraphFormat.Alignment = 3
  for ($i = 1; $i -le $paras; $i++) { $p = $d.Paragraphs($i); $p.ReadingOrder = [int]($i % 2 -eq 0); $k = 1 + $i % 2; $p.FirstLineIndent = -40; $p.LeftIndent = [single](40 + 0.1 * $k) }
  $d.SaveAs2($doc, 16); Stop-Word $w $id
  Write-Host "built $doc ($paras window paragraphs)"
  $res = @{ 0 = @(); 1 = @() }
  for ($r = 0; $r -lt $runs; $r++) {
    foreach ($mode in @(1, 0)[($r % 2)..(($r % 2) + 1)] + @(1, 0)[0..(($r % 2) - 1)] | Select -First 2) {
      Set-ItemProperty $key HangingWindowMode "$mode"
      $w, $id = Start-Word; Start-Sleep 2
      $d = $w.Documents.Open($doc, $false, $true)
      $sw = [Diagnostics.Stopwatch]::StartNew(); $d.Repaginate(); $t1 = $sw.Elapsed.TotalMilliseconds
      $d.ExportAsFixedFormat("$s\timing_$mode.pdf", 17); $t2 = $sw.Elapsed.TotalMilliseconds - $t1
      $loaded = [bool]((Get-Process -Id $id).Modules | ? { $_.ModuleName -match 'hangwin' })
      Stop-Word $w $id
      $res[$mode] += ,@($t1, $t2)
      Write-Host ("run {0} mode {1} (dll {2}): layout {3:n0} ms, pdf {4:n0} ms" -f $r, $mode, $loaded, $t1, $t2)
    }
  }
  foreach ($mode in 1, 0) {
    $l = ($res[$mode] | % { $_[0] } | Sort-Object); $p = ($res[$mode] | % { $_[1] } | Sort-Object)
    Write-Host ("mode {0}: median layout {1:n0} ms, median pdf {2:n0} ms" -f $mode, $l[[int]($l.Count / 2)], $p[[int]($p.Count / 2)])
  }
} finally {
  if ($null -eq $old) { Remove-ItemProperty $key -Name HangingWindowMode -ErrorAction SilentlyContinue } else { Set-ItemProperty $key HangingWindowMode $old }
  Write-Host "setting restored"
}

# closetest.ps1 : the window table frees a document's entries when the document closes (hook on DOD::~DOD).
# Hidden Word with the add-in (mode 1): build 2 documents of $paras window paragraphs, lay out both, then close them one
# by one, printing HangWinCount 5 (entries) and 6 (slots) after each step. User's HangingWindowMode restored.
param([int]$paras = 300)
$ErrorActionPreference = 'Stop'
$s = $PSScriptRoot; $dll = 'C:\Users\Public\Documents\KleiKodeshProject\KleiKodeshVsto\bin\Debug\hangwin.dll'
$key = 'HKCU:\Software\VB and VBA Program Settings\KleiKodesh\DocDesign'
$old = (Get-ItemProperty $key -Name HangingWindowMode -ErrorAction SilentlyContinue).HangingWindowMode
function Show-Count($what) {
  $e = python "$s\..\runin\call.py" $id $dll HangWinCount 5; $c = python "$s\..\runin\call.py" $id $dll HangWinCount 6
  Write-Host ("{0,-28} entries {1}, slots {2}" -f $what, ($e -join ''), ($c -join ''))
}
Add-Type -Namespace W32 -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint pid);'
function Get-WordPid($w) { $t = $w.Documents.Add(); $p = 0; [void][W32.U]::GetWindowThreadProcessId([IntPtr]$w.ActiveWindow.Hwnd, [ref]$p); $t.Close([ref]0); [int]$p }
$id = $null
try {
  Set-ItemProperty $key HangingWindowMode '1'
  $w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
  $id = Get-WordPid $w
  Write-Host "hidden Word $id"
  $docs = foreach ($n in 1, 2) {
    $d = $w.Documents.Add()
    $text = for ($i = 0; $i -lt $paras; $i++) { "word$n$i " + ('lorem ipsum dolor sit amet consectetur ' * 4) }
    $d.Content.Text = $text -join "`r"; $d.Content.ParagraphFormat.Alignment = 3
    foreach ($p in $d.Paragraphs) { $p.FirstLineIndent = -40; $p.LeftIndent = [single]40.1 }
    $d.Repaginate(); Write-Host "doc $n laid out"; $d
  }
  Show-Count 'both open'
  $docs[0].Close([ref]0); Start-Sleep 2; Show-Count 'doc 1 closed'
  $docs[1].Close([ref]0); Start-Sleep 2; Show-Count 'doc 2 closed'
} finally {
  if ($id) { try { $w.Quit([ref]0) } catch {}; Start-Sleep 1; Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
  if ($null -eq $old) { Remove-ItemProperty $key -Name HangingWindowMode -ErrorAction SilentlyContinue } else { Set-ItemProperty $key HangingWindowMode $old }
  Write-Host "done; setting restored"
}

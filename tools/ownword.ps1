# ownword.ps1 - dot-source, then: $wpid = Get-OwnWordPid $w   ($w = the Word.Application this script created)
# Gets the PID from the instance's own window handle, never by "newest WINWORD" (that grabbed another session's Word).
if (-not ('OwnWord.Native' -as [type])) {
  Add-Type -Namespace OwnWord -Name Native -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);
[DllImport("kernel32.dll")] public static extern bool IsWow64Process(System.IntPtr process, out bool wow);'
}
function Get-OwnWordPid($w) {
  $d = $w.Documents.Add()
  try { [uint32]$p = 0; [void][OwnWord.Native]::GetWindowThreadProcessId([IntPtr][int64]$d.ActiveWindow.Hwnd, [ref]$p); return [int]$p }
  finally { $d.Close(0) }
}
# 32 or 64, asked from Windows: a 32-bit Office 2013 is not under Program Files (x86)
function Get-WordBits($wpid) { $wow = $false; if (-not [OwnWord.Native]::IsWow64Process((Get-Process -Id $wpid).Handle, [ref]$wow)) { throw 'IsWow64Process failed' }; if ($wow) { '32' } else { '64' } }

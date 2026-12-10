# ownword.ps1 - dot-source, then: $wpid = Get-OwnWordPid $w   ($w = the Word.Application this script created)
# Gets the PID from the instance's own window handle, never by "newest WINWORD" (that grabbed another session's Word).
if (-not ('OwnWord.Native' -as [type])) {
  Add-Type -Namespace OwnWord -Name Native -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);'
}
function Get-OwnWordPid($w) {
  $d = $w.Documents.Add()
  try { [uint32]$p = 0; [void][OwnWord.Native]::GetWindowThreadProcessId([IntPtr][int64]$d.ActiveWindow.Hwnd, [ref]$p); return [int]$p }
  finally { $d.Close(0) }
}

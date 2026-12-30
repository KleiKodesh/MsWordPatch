# test-loader.ps1 : the add-in's own loader (Helpers\NativeDll.cs) in 32-bit .NET Framework, laid out as installed: the 64-bit
# DLLs beside the assembly and the 32-bit ones, of the same names, in x86. Run with the 32-bit Windows PowerShell.
param([string]$Src, [string]$Dll32)
$ErrorActionPreference = 'Stop'
if ([IntPtr]::Size -ne 4) { throw 'not a 32-bit process' }
$t = Join-Path (Get-Location).Path 'loader'; New-Item -ItemType Directory -Force "$t\x86" | Out-Null
Copy-Item "$Src\HebrewNumbering\native\hebnum.dll", "$Src\CenterLastLinePatch\native\centerlast.dll", "$Src\FootnoteLayout\native\ftnlay.dll", "$Src\HangingWindowPatch\native\hangwin.dll", "$Src\VerticalJustifyPatch\native\vjfix.dll" $t
Copy-Item "$Dll32\*.dll" "$t\x86"
$probe = @'
public static class LoaderProbe {
  [System.Runtime.InteropServices.UnmanagedFunctionPointer(System.Runtime.InteropServices.CallingConvention.Winapi)] delegate int A(int a);
  [System.Runtime.InteropServices.UnmanagedFunctionPointer(System.Runtime.InteropServices.CallingConvention.Winapi)] delegate int B(int a, int b);
  [System.Runtime.InteropServices.UnmanagedFunctionPointer(System.Runtime.InteropServices.CallingConvention.Winapi)] delegate int C(int a, int b, int c, int d, int e, int f);
  public static string Run() {
    var h = DocDesignTaskPane.Helpers.NativeDll.Load<C>("hebnum.dll", "HebnumConfigure");
    var c = DocDesignTaskPane.Helpers.NativeDll.Load<A>("centerlast.dll", "CenterLastConfigure");
    var f = DocDesignTaskPane.Helpers.NativeDll.Load<B>("ftnlay.dll", "FtnLayConfigure");
    var w = DocDesignTaskPane.Helpers.NativeDll.Load<A>("hangwin.dll", "HangWinConfigure");
    var v = DocDesignTaskPane.Helpers.NativeDll.Load<A>("vjfix.dll", "VjFixConfigure");
    var s = DocDesignTaskPane.Helpers.NativeDll.Load<A>("vjfix.dll", "VjFixSuppress");
    if (h == null || c == null || f == null || w == null || v == null || s == null) return "not loaded: " + (h == null) + (c == null) + (f == null) + (w == null) + (v == null) + (s == null);
    return h(1, 0, 0, 0, 0, 0) + " " + c(1) + " " + f(288, 1) + " " + w(1) + " " + (v(1) & 1) + " " + (s(0) & 1);
  }
}
'@
Add-Type -TypeDefinition ((Get-Content "$Src\Helpers\NativeDll.cs" -Raw) + $probe) -OutputAssembly "$t\probe.dll" -OutputType Library
[void][Reflection.Assembly]::LoadFrom("$t\probe.dll")
$r = [LoaderProbe]::Run()      # no Word here: every DLL loads, hooks nothing and answers 0
$m = @((Get-Process -Id $PID).Modules | Where-Object { $_.FileName -like "$t\*" } | ForEach-Object FileName)
"answers: $r"; $m
if ($r -ne '0 0 0 0 0 0' -or @($m | Where-Object { $_ -like "$t\x86\*" }).Count -ne 5) { throw 'the loader did not load the five 32-bit DLLs' }
"PASS loader"

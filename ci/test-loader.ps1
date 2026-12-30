# test-loader.ps1 : the add-in's own loader (Helpers\NativeDll.cs) in 32-bit .NET Framework, laid out as installed: WordPatches32.dll
# and WordPatches64.dll beside the assembly. Run with the 32-bit Windows PowerShell.
param([string]$Src)
$ErrorActionPreference = 'Stop'
if ([IntPtr]::Size -ne 4) { throw 'not a 32-bit process' }
$t = Join-Path (Get-Location).Path 'loader'; New-Item -ItemType Directory -Force $t | Out-Null
Copy-Item "$Src\Native\WordPatches*.dll" $t
$probe = @'
public static class LoaderProbe {
  [System.Runtime.InteropServices.UnmanagedFunctionPointer(System.Runtime.InteropServices.CallingConvention.Winapi)] delegate int A(int a);
  [System.Runtime.InteropServices.UnmanagedFunctionPointer(System.Runtime.InteropServices.CallingConvention.Winapi)] delegate int B(int a, int b);
  [System.Runtime.InteropServices.UnmanagedFunctionPointer(System.Runtime.InteropServices.CallingConvention.Winapi)] delegate int C(int a, int b, int c, int d, int e, int f);
  public static string Run() {
    var h = DocDesignTaskPane.Helpers.NativeDll.Load<C>("HebnumConfigure");
    var c = DocDesignTaskPane.Helpers.NativeDll.Load<A>("CenterLastConfigure");
    var f = DocDesignTaskPane.Helpers.NativeDll.Load<B>("FtnLayConfigure");
    var w = DocDesignTaskPane.Helpers.NativeDll.Load<A>("HangWinConfigure");
    var v = DocDesignTaskPane.Helpers.NativeDll.Load<A>("VjFixConfigure");
    var s = DocDesignTaskPane.Helpers.NativeDll.Load<A>("VjFixSuppress");
    if (h == null || c == null || f == null || w == null || v == null || s == null) return "not loaded: " + (h == null) + (c == null) + (f == null) + (w == null) + (v == null) + (s == null);
    return h(1, 0, 0, 0, 0, 0) + " " + c(1) + " " + f(288, 1) + " " + w(1) + " " + (v(1) & 1) + " " + (s(0) & 1);
  }
}
'@
Add-Type -TypeDefinition ((Get-Content "$Src\Helpers\NativeDll.cs" -Raw) + $probe) -OutputAssembly "$t\probe.dll" -OutputType Library
[void][Reflection.Assembly]::LoadFrom("$t\probe.dll")
$r = [LoaderProbe]::Run()      # no Word here: the DLL loads, hooks nothing and every patch answers 0
$m = @((Get-Process -Id $PID).Modules | Where-Object { $_.FileName -like "$t\*" } | ForEach-Object FileName)
"answers: $r"; $m
if ($r -ne '0 0 0 0 0 0' -or @($m | Where-Object { $_ -like "$t\WordPatches*" }).Count -ne 1 -or $m -notcontains "$t\WordPatches32.dll") { throw 'the loader did not load the 32-bit DLL, and it alone' }
"PASS loader"

# Klei Kodesh as published (its own setup, silent: registers and trusts the Word add-in) and, if given, the stock-pane add-in of the title bar test.
param([Parameter(Mandatory)][string]$Setup, [string]$StockDll)
$ErrorActionPreference = 'Stop'
$vsto = 'HKLM:\SOFTWARE\Microsoft\VSTO Runtime Setup\v4R', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4R', 'HKLM:\SOFTWARE\Microsoft\VSTO Runtime Setup\v4' | Where-Object { Test-Path $_ } | ForEach-Object { "$_ $((Get-ItemProperty $_).Version)" }
"VSTO runtime with this Office: $(if ($vsto) { $vsto -join '; ' } else { 'none' })"
if (-not $vsto) { choco install vstor2010 -y --no-progress | Select-Object -Last 3 }
$p = Start-Process $Setup -ArgumentList '--silent', '--lang', 'en' -PassThru -Wait
"setup exit code $($p.ExitCode)"
$home1 = Join-Path $env:LOCALAPPDATA 'KleiKodesh'
if ($p.ExitCode -ne 0 -or -not (Test-Path "$home1\KleiKodesh.vsto")) { Get-Content "$home1\setup.log" -ErrorAction SilentlyContinue; throw 'the add-in was not installed' }
Get-ItemProperty 'HKCU:\Software\Microsoft\Office\Word\Addins\KleiKodesh' | Select-Object LoadBehavior, Manifest | Format-List
if (-not $StockDll) { exit 0 }
$dll = (Resolve-Path $StockDll).Path
foreach ($f in 'Framework', 'Framework64') { & "$env:WINDIR\Microsoft.NET\$f\v4.0.30319\RegAsm.exe" $dll /codebase /nologo 2>&1 | Where-Object { $_ -match 'success|error' }; if ($LASTEXITCODE) { throw "RegAsm $f" } }
$k = 'HKCU:\Software\Microsoft\Office\Word\Addins\TitleBarTest.StockPane'
New-Item $k -Force | Out-Null
Set-ItemProperty $k FriendlyName 'Stock pane'; Set-ItemProperty $k Description 'Stock pane'; Set-ItemProperty $k LoadBehavior 3 -Type DWord
exit 0

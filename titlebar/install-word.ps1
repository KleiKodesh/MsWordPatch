# Word alone, from Microsoft's Office Deployment Tool, on a clean runner. Not activated. As ci\install-word.ps1, with more
# languages and a fixed old build (-Version, for Word 2016 as it first came).
param([string]$Channel = 'Current', [string]$Product = 'O365ProPlusRetail', [ValidateSet('32', '64')][string]$Edition = '64', [string[]]$Language = @('en-us', 'he-il'), [string]$Version = '')
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force odt | Out-Null
Invoke-WebRequest https://officecdn.microsoft.com/pr/wsus/setup.exe -OutFile odt\setup.exe
$no = 'Access', 'Excel', 'Groove', 'Lync', 'OneDrive', 'OneNote', 'Outlook', 'OutlookForWindows', 'PowerPoint', 'Publisher', 'Teams', 'Bing' | ForEach-Object { "<ExcludeApp ID=`"$_`" />" }
$langs = $Language | ForEach-Object { "<Language ID=`"$_`" />" }
$v = if ($Version) { " Version=`"$Version`"" }
@"
<Configuration>
  <Add OfficeClientEdition="$Edition" Channel="$Channel"$v><Product ID="$Product">$($langs -join '')$($no -join '')</Product></Add>
  <Display Level="None" AcceptEULA="TRUE" />
  <Property Name="AUTOACTIVATE" Value="0" />
  <Updates Enabled="FALSE" />
</Configuration>
"@ | Tee-Object odt\config.xml
$t = [Diagnostics.Stopwatch]::StartNew()
$p = Start-Process odt\setup.exe -ArgumentList '/configure', 'odt\config.xml' -Wait -PassThru
if ($p.ExitCode -ne 0) {
  Get-ChildItem $env:TEMP -Filter "$env:COMPUTERNAME-*.log" | Sort-Object LastWriteTime | Select-Object -Last 1 | Get-Content | Select-String 'error|fail' | Select-Object -Last 15 | ForEach-Object { "$_".Substring(0, [Math]::Min(400, "$_".Length)) }
  throw "Office Deployment Tool: exit code $($p.ExitCode)"
}
# no first-run or sign-in window in front of Word
$set = @(
  @('HKCU:\Software\Microsoft\Office\16.0\Common\General', 'ShownFirstRunOptin', 1), @('HKCU:\Software\Policies\Microsoft\Office\16.0\Common\General', 'ShownFirstRunOptin', 1)
  , @('HKCU:\Software\Microsoft\Office\16.0\Registration', 'AcceptAllEulas', 1)
  @('HKCU:\Software\Policies\Microsoft\Office\16.0\Common\Privacy', 'DisconnectedState', 2), @('HKCU:\Software\Microsoft\Office\16.0\Word\Options', 'DisableBootToOfficeStart', 1)
  @('HKCU:\Software\Microsoft\Office\16.0\FirstRun', 'BootedRTM', 1), @('HKCU:\Software\Microsoft\Office\16.0\FirstRun', 'DisableMovie', 1))
foreach ($s in $set) { if (-not (Test-Path $s[0])) { New-Item $s[0] -Force | Out-Null }; Set-ItemProperty $s[0] $s[1] $s[2] -Type DWord }
$c = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
"Installed $($c.ProductReleaseIds) $($c.VersionToReport) $($c.Platform) in $([int]$t.Elapsed.TotalSeconds) s"
if ($env:GITHUB_OUTPUT) { "build=$($c.VersionToReport)" >> $env:GITHUB_OUTPUT }
if (($Edition -eq '64') -ne ($c.Platform -eq 'x64')) { throw "asked for $Edition-bit, got $($c.Platform)" }

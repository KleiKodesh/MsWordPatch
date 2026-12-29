# install-word.ps1 : Word alone, from Microsoft's Office Deployment Tool, on a clean runner. Not activated.
param([string]$Channel = 'Current', [string]$Product = 'O365ProPlusRetail', [ValidateSet('32', '64')][string]$Edition = '32')
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force odt | Out-Null
Invoke-WebRequest https://officecdn.microsoft.com/pr/wsus/setup.exe -OutFile odt\setup.exe
$no = 'Access', 'Excel', 'Groove', 'Lync', 'OneDrive', 'OneNote', 'Outlook', 'OutlookForWindows', 'PowerPoint', 'Publisher', 'Teams', 'Bing' | ForEach-Object { "<ExcludeApp ID=`"$_`" />" }
@"
<Configuration>
  <Add OfficeClientEdition="$Edition" Channel="$Channel"><Product ID="$Product"><Language ID="en-us" />$($no -join '')</Product></Add>
  <Display Level="None" AcceptEULA="TRUE" />
  <Property Name="AUTOACTIVATE" Value="0" />
  <Updates Enabled="FALSE" />
</Configuration>
"@ | Set-Content odt\config.xml
$t = [Diagnostics.Stopwatch]::StartNew()
$p = Start-Process odt\setup.exe -ArgumentList '/configure', 'odt\config.xml' -Wait -PassThru
if ($p.ExitCode -ne 0) { throw "Office Deployment Tool: exit code $($p.ExitCode)" }
# no first-run or sign-in window in front of an automated Word
foreach ($k in 'HKCU:\Software\Microsoft\Office\16.0\Common\General', 'HKCU:\Software\Policies\Microsoft\Office\16.0\Common\General', 'HKCU:\Software\Microsoft\Office\16.0\Registration') { New-Item $k -Force | Out-Null }
Set-ItemProperty 'HKCU:\Software\Microsoft\Office\16.0\Common\General' ShownFirstRunOptin 1 -Type DWord
Set-ItemProperty 'HKCU:\Software\Policies\Microsoft\Office\16.0\Common\General' ShownFirstRunOptin 1 -Type DWord
Set-ItemProperty 'HKCU:\Software\Microsoft\Office\16.0\Registration' AcceptAllEulas 1 -Type DWord
$c = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
"Installed $($c.ProductReleaseIds) $($c.VersionToReport) $($c.Platform) in $([int]$t.Elapsed.TotalSeconds) s"

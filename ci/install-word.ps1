# install-word.ps1 : Word alone, from Microsoft's Office Deployment Tool, on a clean runner. Not activated.
# -Channel 2013: Office 2013 has a tool of its own (Microsoft Download Center 36778) and no channels.
param([string]$Channel = 'Current', [string]$Product = 'O365ProPlusRetail', [ValidateSet('32', '64')][string]$Edition = '32')
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force odt | Out-Null
$old = $Channel -eq '2013'; $ver = if ($old) { '15.0' } else { '16.0' }
if ($old) {
  Invoke-WebRequest https://download.microsoft.com/download/6/2/3/6230f7a2-d8a9-478b-ac5c-57091b632fcf/officedeploymenttool_x86_5031-1000.exe -OutFile odt2013.exe
  $s = Get-AuthenticodeSignature odt2013.exe; if ($s.Status -ne 'Valid' -or $s.SignerCertificate.Subject -notmatch 'O=Microsoft Corporation') { throw 'the 2013 tool is not signed by Microsoft' }
  Start-Process .\odt2013.exe -ArgumentList "/extract:$PWD\odt", '/quiet' -Wait
} else { Invoke-WebRequest https://officecdn.microsoft.com/pr/wsus/setup.exe -OutFile odt\setup.exe }
$no = if ($old) { 'Access', 'Excel', 'Groove', 'InfoPath', 'Lync', 'OneNote', 'Outlook', 'PowerPoint', 'Publisher' } else { 'Access', 'Excel', 'Groove', 'Lync', 'OneDrive', 'OneNote', 'Outlook', 'OutlookForWindows', 'PowerPoint', 'Publisher', 'Teams', 'Bing' }
$no = $no | ForEach-Object { "<ExcludeApp ID=`"$_`" />" }
@"
<Configuration>
  <Add OfficeClientEdition="$Edition"$(if (-not $old) { " Channel=`"$Channel`"" })><Product ID="$Product"><Language ID="en-us" />$($no -join '')</Product></Add>
  <Display Level="None" AcceptEULA="TRUE" />
  <Property Name="AUTOACTIVATE" Value="0" />
  <Updates Enabled="FALSE" />
</Configuration>
"@ | Set-Content odt\config.xml
$t = [Diagnostics.Stopwatch]::StartNew()
$p = Start-Process odt\setup.exe -ArgumentList '/configure', 'odt\config.xml' -Wait -PassThru
if ($p.ExitCode -ne 0) { throw "Office Deployment Tool: exit code $($p.ExitCode)" }
# no first-run or sign-in window in front of an automated Word
foreach ($k in "HKCU:\Software\Microsoft\Office\$ver\Common\General", "HKCU:\Software\Policies\Microsoft\Office\$ver\Common\General", "HKCU:\Software\Microsoft\Office\$ver\Registration") { New-Item $k -Force | Out-Null }
Set-ItemProperty "HKCU:\Software\Microsoft\Office\$ver\Common\General" ShownFirstRunOptin 1 -Type DWord
Set-ItemProperty "HKCU:\Software\Policies\Microsoft\Office\$ver\Common\General" ShownFirstRunOptin 1 -Type DWord
Set-ItemProperty "HKCU:\Software\Microsoft\Office\$ver\Registration" AcceptAllEulas 1 -Type DWord
$c = Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Office\$(if ($old) { '15.0\' })ClickToRun\Configuration"
"Installed $($c.ProductReleaseIds) $($c.VersionToReport) $($c.Platform) in $([int]$t.Elapsed.TotalSeconds) s"

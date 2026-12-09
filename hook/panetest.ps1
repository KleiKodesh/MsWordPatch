# panetest.ps1 : end-to-end test of the "Hebrew numbering" section in the Torani Design pane.
# Starts its own VISIBLE Word (KleiKodesh add-in registered), opens the pane via the add-in's COM object,
# drives the section with UI Automation, and reads the document's Hebrew numbers after every change.
param([string]$Shots = (Join-Path $PSScriptRoot 'shots'))
[Console]::OutputEncoding = [Text.Encoding]::UTF8
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Windows.Forms, System.Drawing
New-Item -ItemType Directory -Force $Shots | Out-Null
. (Join-Path $PSScriptRoot 'shotwin.ps1')
function ConvertTo-Text([int[]]$c) { -join ($c | ForEach-Object { [char]$_ }) }
$secName = ConvertTo-Text 0x05DE,0x05E1,0x05E4,0x05D5,0x05E8,0x20,0x05E2,0x05D1,0x05E8,0x05D9   # "מספור עברי"
$AE = [System.Windows.Automation.AutomationElement]; $TS = [System.Windows.Automation.TreeScope]
function Find($root, $name, $type) {
  $c1 = New-Object System.Windows.Automation.PropertyCondition($AE::NameProperty, $name)
  if ($type) { $c2 = New-Object System.Windows.Automation.PropertyCondition($AE::ControlTypeProperty, $type); $c1 = New-Object System.Windows.Automation.AndCondition($c1, $c2) }
  $root.FindFirst($TS::Descendants, $c1)
}
function All($root, $type) { $root.FindAll($TS::Descendants, (New-Object System.Windows.Automation.PropertyCondition($AE::ControlTypeProperty, $type))) }
function Shot($name) { Save-WindowShot (Get-Process -Id $script:wpid).MainWindowHandle (Join-Path $Shots "$name.png") }
function Read-Numbers {
  foreach ($f in $script:d.Fields) { [void]$f.Update() }
  $script:d.Repaginate()
  $vals = @(); foreach ($f in $script:d.Fields) { $vals += $f.Result.Text }
  $tmp = Join-Path $env:TEMP "panetest_$PID.txt"; $script:d.Range().ExportFragment($tmp, 7); $txt = [IO.File]::ReadAllText($tmp, [Text.Encoding]::Unicode); Remove-Item $tmp; $marks = @(); foreach ($fn in $script:d.Footnotes) { $marks += $fn.Range.Text }; $marks = @(([regex]::Matches($txt, "note\d(\S*)") | ForEach-Object { $_.Groups[1].Value }))
  "fields: " + ($vals -join ' | ') + "   footnote marks: " + ($marks -join ' | ')
}

$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$w = New-Object -ComObject Word.Application
$script:wpid = $wpid = (Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | Select-Object -First 1).Id
$w.Visible = $true; $w.WindowState = 1
Write-Host "test Word PID $wpid"
try {
  $script:d = $w.Documents.Add()
  $d.Content.ParagraphFormat.ReadingOrder = 0
  foreach ($n in 392, 393, 270, 1000, 5787) {
    $r = $d.Range($d.Content.End-1, $d.Content.End-1); $r.InsertAfter("$n = "); $r.Collapse(0)
    [void]$d.Fields.Add($r, -1, "= $n \* hebrew1", $false); $d.Content.InsertParagraphAfter()
  }
  $d.Sections(1).Range.FootnoteOptions.NumberStyle = 45
  $d.Sections(1).Range.FootnoteOptions.StartingNumber = 392
  foreach ($i in 1..3) { $e = $d.Range($d.Content.End-1, $d.Content.End-1); $e.InsertAfter(" note$i"); $e.Collapse(0); [void]$d.Footnotes.Add($e) }
  Write-Host "start (saved settings):"; Write-Host "  $(Read-Numbers)"

  Write-Host "opening the Torani Design pane..."
  $w.COMAddIns.Item('KleiKodesh').Object.DocDesign()
  $script:win = $AE::FromHandle([IntPtr]$w.ActiveWindow.Hwnd)
  $sec = $null; for ($i = 0; $i -lt 40 -and -not $sec; $i++) { Start-Sleep -Milliseconds 500; $script:win = $AE::FromHandle((Get-Process -Id $wpid).MainWindowHandle); $sec = Find $AE::RootElement $secName $null }
  if (-not $sec) { throw "section '$secName' not found in UI Automation tree" }
  Write-Host "section found: $($sec.Current.ControlType.ProgrammaticName)"
  $sec.GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern).Expand(); Start-Sleep 1
  Shot 'pane-expanded'
  $checks = All $sec ([System.Windows.Automation.ControlType]::CheckBox)
  $combos = All $sec ([System.Windows.Automation.ControlType]::ComboBox)
  Write-Host "controls: $($checks.Count) checkboxes, $($combos.Count) combos"
  $comboNames = 'marks', 'thousands', 'taboo', 'alphabetic'
  for ($c = 0; $c -lt $combos.Count; $c++) {
    $cb = $combos[$c]; $ec = $cb.GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern)
    $ec.Expand(); Start-Sleep -Milliseconds 400
    $items = All $cb ([System.Windows.Automation.ControlType]::ListItem)
    for ($k = $items.Count - 1; $k -ge 0; $k--) {
      $ec.Expand(); Start-Sleep -Milliseconds 300
      $items = All $cb ([System.Windows.Automation.ControlType]::ListItem)
      $items[$k].GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select(); $ec.Collapse(); Start-Sleep -Milliseconds 700
      Write-Host "$($comboNames[$c]) = [$k] $($items[$k].Current.Name)"; Write-Host "  $(Read-Numbers)"
    }
  }
  Write-Host "marks = gershayim:"; $ec = $combos[0].GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern); $ec.Expand(); Start-Sleep -Milliseconds 300; (All $combos[0] ([System.Windows.Automation.ControlType]::ListItem))[1].GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select(); $ec.Collapse(); Start-Sleep -Milliseconds 700; Write-Host "  $(Read-Numbers)"; Shot 'footnote-marks-gershayim'; Write-Host "footnote marks none:"
  $ec = $combos[0].GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern); $ec.Expand(); Start-Sleep -Milliseconds 300
  (All $combos[0] ([System.Windows.Automation.ControlType]::ListItem))[1].GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select(); $ec.Collapse()
  $checks[1].GetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern).Toggle(); Start-Sleep -Milliseconds 700
  Write-Host "  $(Read-Numbers)"; Shot 'footnote-marks-none'
  $checks[1].GetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern).Toggle(); Start-Sleep -Milliseconds 500
  Write-Host "switch OFF:"
  $checks[0].GetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern).Toggle(); Start-Sleep -Milliseconds 700
  Write-Host "  $(Read-Numbers)"; Shot 'pane-off'
  Write-Host "switch ON:"
  $checks[0].GetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern).Toggle(); Start-Sleep -Milliseconds 700
  Write-Host "  $(Read-Numbers)"
  Write-Host "reset to defaults through the pane:"
  for ($c = 0; $c -lt $combos.Count; $c++) {
    $ec = $combos[$c].GetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern); $ec.Expand(); Start-Sleep -Milliseconds 300
    (All $combos[$c] ([System.Windows.Automation.ControlType]::ListItem))[0].GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select(); $ec.Collapse(); Start-Sleep -Milliseconds 400
  }
  Write-Host "  $(Read-Numbers)"; Shot 'pane-defaults'
} finally {
  Write-Host "closing test Word $wpid"
  try { $d.Close(0); $w.Quit() } catch { Stop-Process -Id $wpid -Force -Confirm:$false -ErrorAction SilentlyContinue }
}

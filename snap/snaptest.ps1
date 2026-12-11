# snaptest.ps1 <docx> <outPdf> : hidden Word with the registered add-in; copy of the doc; clean-mode AlignColumns (snap) via the
# add-in's macro object; waits for it; prints elapsed time; exports PDF. Never touches the original file.
param($f,$o)
[Console]::OutputEncoding=[Text.Encoding]::UTF8
. "$PSScriptRoot\..\tools\ownword.ps1"
$k='HKCU:\Software\VB and VBA Program Settings\KleiKodesh\DocDesign'; Set-ItemProperty $k VjMode 1
$copy=Join-Path ([IO.Path]::GetDirectoryName($o)) ("snapcopy_" + [IO.Path]::GetFileName($f)); Copy-Item $f $copy -Force
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0; $wpid=Get-OwnWordPid $w
try{
 "Word $wpid"
 $d=$w.Documents.Open($copy); "pages " + $d.ComputeStatistics(2)
 $obj=$null; foreach($a in $w.COMAddIns){ if($a.ProgId -match 'Klei'){ $obj=$a.Object } }
 if(-not $obj){ "no add-in object"; return }
 $sw=[Diagnostics.Stopwatch]::StartNew()
 $obj.AlignColumns(); "posted"
 # The macro runs on Word's UI thread via BeginInvoke; once it has started, this COM call waits until it ends.
 Start-Sleep -Milliseconds 1000; $null=$d.Paragraphs.Count; "returned"
 $null=$d.ComputeStatistics(2); "done in $($sw.ElapsedMilliseconds) ms; pages " + $d.ComputeStatistics(2)
 $d.ExportAsFixedFormat($o,17); "exported"; $d.SaveAs2([IO.Path]::ChangeExtension($o,".docx")); "saved"
 $d.Close(0)
} finally { $w.Quit(); Start-Sleep 1; Stop-Process -Id $wpid -Force -ErrorAction SilentlyContinue }

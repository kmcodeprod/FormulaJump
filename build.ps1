# Builds FormulaJump.xlam from src\ in a separate, hidden Excel instance.
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$out = Join-Path $root 'FormulaJump.xlam'
# VBA misreads files without Windows line endings, so import from corrected copies.
$tmp = Join-Path ([IO.Path]::GetTempPath()) "FormulaJump-build-$PID"
[void](New-Item -ItemType Directory $tmp)
foreach ($f in Get-ChildItem (Join-Path $root 'src')) {
  $text = [IO.File]::ReadAllText($f.FullName) -replace "`r?`n", "`r`n"
  [IO.File]::WriteAllText((Join-Path $tmp $f.Name), $text, [Text.Encoding]::ASCII)
}
$xl = New-Object -ComObject Excel.Application
try {
  $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Add()
  $vb = $wb.VBProject
  $vb.Name = 'FormulaJump'
  [void]$vb.VBComponents.Import((Join-Path $tmp 'modFormulaJump.bas'))
  [void]$vb.VBComponents.Import((Join-Path $tmp 'clsAppEvents.cls'))
  if ($vb.VBComponents.Item('clsAppEvents').Type -ne 2) { throw 'clsAppEvents was not imported as a class.' }
  $vb.VBComponents.Item($wb.CodeName).CodeModule.AddFromString((Get-Content (Join-Path $tmp 'ThisWorkbook.txt') -Raw))
  $wb.Title = 'FormulaJump'
  $wb.Comments = 'Double-click a formula cell to choose which linked cell to go to.'
  if (Test-Path $out) { Remove-Item $out }
  $wb.RemovePersonalInformation = $true
  $wb.SaveAs($out, 55)
  $wb.Close($false)
  # Excel also stores the folder the file was saved in: remove it.
  Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
  $zip = [IO.Compression.ZipFile]::Open($out, 'Update')
  try {
    $r = New-Object IO.StreamReader($zip.GetEntry('xl/workbook.xml').Open()); $xml = $r.ReadToEnd(); $r.Close()
    $xml = [regex]::Replace($xml, '(?s)<mc:AlternateContent[^>]*>(?:(?!</mc:AlternateContent>).)*absPath.*?</mc:AlternateContent>', '')
    $zip.GetEntry('xl/workbook.xml').Delete()
    $w = New-Object IO.StreamWriter($zip.CreateEntry('xl/workbook.xml').Open()); $w.Write($xml); $w.Close()
  } finally { $zip.Dispose() }
  "Built $out ($((Get-Item $out).Length) bytes)"
} finally {
  $xl.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  Remove-Item $tmp -Recurse
}

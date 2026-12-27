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
# Excel writes its temp folder into the add-in, which would reveal the Windows user name.
# So start Excel with a neutral temp folder, then connect to that exact process.
Add-Type @"
using System; using System.Text; using System.Runtime.InteropServices;
public static class Hook { delegate bool EP(IntPtr h, IntPtr l);
[DllImport("user32.dll")] static extern bool EnumWindows(EP e, IntPtr l);
[DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr h, EP e, IntPtr l);
[DllImport("user32.dll")] static extern int GetWindowThreadProcessId(IntPtr h, out int p);
[DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
[DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h, uint id, ref Guid g, [MarshalAs(UnmanagedType.IDispatch)] out object o);
public static object Window(int pid){ IntPtr f=IntPtr.Zero; EnumWindows((h,l)=>{int p; GetWindowThreadProcessId(h,out p); if(p==pid) EnumChildWindows(h,(c,m)=>{var s=new StringBuilder(50); GetClassName(c,s,50); if(s.ToString()=="EXCEL7"){f=c;return false;} return true;},IntPtr.Zero); return f==IntPtr.Zero;},IntPtr.Zero);
 if(f==IntPtr.Zero) return null; object o; var g=new Guid("00020400-0000-0000-C000-000000000046"); return AccessibleObjectFromWindow(f,0xFFFFFFF0,ref g,out o)==0?o:null; } }
"@
$neutral = Join-Path $env:PUBLIC 'FormulaJumpBuild'
[void](New-Item -ItemType Directory $neutral -Force)
[IO.File]::WriteAllText("$neutral\seed.csv", 'x')
$exe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe').'(default)'
$old = $env:TEMP, $env:TMP
$env:TEMP = $neutral; $env:TMP = $neutral
$proc = Start-Process $exe -ArgumentList '/x', '/automation', "$neutral\seed.csv" -WindowStyle Minimized -PassThru
$env:TEMP, $env:TMP = $old
$win = $null
for ($i = 0; $i -lt 60 -and -not $win; $i++) { Start-Sleep -Milliseconds 300; $win = [Hook]::Window($proc.Id) }
if (-not $win) { Stop-Process -Id $proc.Id; throw 'Excel did not start.' }
$xl = $win.Application
try {
  $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Add()
  $vb = $wb.VBProject
  $vb.Name = 'FormulaJump'
  [void]$vb.VBComponents.Import((Join-Path $tmp 'modFormulaJump.bas'))
  [void]$vb.VBComponents.Import((Join-Path $tmp 'modOverlay.bas'))
  [void]$vb.VBComponents.Import((Join-Path $tmp 'modExplain.bas'))
  [void]$vb.VBComponents.Import((Join-Path $tmp 'modPanel.bas'))
  [void]$vb.VBComponents.Import((Join-Path $tmp 'modBarText.bas'))
  [void]$vb.VBComponents.Import((Join-Path $tmp 'modSum.bas'))
  foreach ($name in 'frmPicker', 'frmReturn') {
    $form = $vb.VBComponents.Add(3)
    $form.Name = $name
    $form.Properties.Item('BackColor').Value = 0xFFFFFF
    $form.Properties.Item('BorderStyle').Value = 1
    $form.Properties.Item('BorderColor').Value = 0x969696
    if ($form.CodeModule.CountOfLines) { $form.CodeModule.DeleteLines(1, $form.CodeModule.CountOfLines) }
    $form.CodeModule.AddFromString([IO.File]::ReadAllText((Join-Path $tmp "$name.txt")))
  }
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
    # The FormulaJump tab
    $w = New-Object IO.StreamWriter($zip.CreateEntry('customUI/customUI14.xml').Open()); $w.Write([IO.File]::ReadAllText((Join-Path $tmp 'ribbon.xml'))); $w.Close()
    $r = New-Object IO.StreamReader($zip.GetEntry('_rels/.rels').Open()); $rels = $r.ReadToEnd(); $r.Close(); $zip.GetEntry('_rels/.rels').Delete()
    $w = New-Object IO.StreamWriter($zip.CreateEntry('_rels/.rels').Open()); $w.Write($rels.Replace('</Relationships>', '<Relationship Id="rIdTab" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/></Relationships>')); $w.Close()
    $w = New-Object IO.StreamWriter($zip.CreateEntry('xl/workbook.xml').Open()); $w.Write($xml); $w.Close()
  } finally { $zip.Dispose() }
  $zip = [IO.Compression.ZipFile]::OpenRead($out)
  try {
    foreach ($e in $zip.Entries) {
      $m = New-Object IO.MemoryStream; $s = $e.Open(); $s.CopyTo($m); $s.Close()
      $text = [Text.Encoding]::GetEncoding(28591).GetString($m.ToArray()).Replace("`0", '')
      if ($text.IndexOf($env:USERNAME, [StringComparison]::OrdinalIgnoreCase) -ge 0 -or $text -match 'Users\\(?!.?P.?u.?b.?l.?i.?c)') { $leak = $e.FullName }
    }
  } finally { $zip.Dispose() }
  if ($leak) { Remove-Item $out; throw "The add-in would reveal the Windows user name in $leak, so it was deleted." }
  "Built $out ($((Get-Item $out).Length) bytes)"
} finally {
  $xl.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  if (-not $proc.WaitForExit(8000)) { Stop-Process -Id $proc.Id }
  Remove-Item $tmp -Recurse
  for ($i = 0; $i -lt 10 -and (Test-Path $neutral); $i++) { Remove-Item $neutral -Recurse -Force -ErrorAction SilentlyContinue; Start-Sleep -Milliseconds 300 }
}

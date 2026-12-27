$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$tmp = Join-Path $PSScriptRoot 'files'
if (Test-Path $tmp) { Remove-Item "$tmp\*.xlsx" } else { [void](New-Item -ItemType Directory $tmp) }
Add-Type -Name W -Namespace U -MemberDefinition '[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int p);'
$xl = New-Object -ComObject Excel.Application
$id = 0; [void][U.W]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$id)
Set-Content (Join-Path $PSScriptRoot 'pid.txt') $id
$script:fail = 0
function Check($name, $got, $want) {
  if ($got -eq $want) { "PASS  $name  ->  $got" } else { $script:fail++; "FAIL  $name`n      got:  $got`n      want: $want" }
}
try {
  $xl.DisplayAlerts = $false
  # source workbook
  $s = $xl.Workbooks.Add(); $s.Worksheets.Item(1).Name = 'Rates 2026'
  $s.Worksheets.Item(1).Range('B13').Value2 = 0.07; $s.Worksheets.Item(1).Range('C5').Value2 = 9
  [void]$s.Names.Add('SrcName', "='Rates 2026'!`$C`$5")
  $s.SaveAs("$tmp\Source Book.xlsx", 51)
  # model workbook
  $m = $xl.Workbooks.Add(); $a = $m.Worksheets.Item(1); $a.Name = 'Model'
  $g = $m.Worksheets.Add([Type]::Missing, $a); $g.Name = 'Mortgage'
  $o = $m.Worksheets.Add([Type]::Missing, $g); $o.Name = "Kev's Tab"
  $h = $m.Worksheets.Add([Type]::Missing, $o); $h.Name = 'A&B'
  $a.Range('G30').Value2 = 1250.5; $g.Range('B13').Value2 = 0.0525; $g.Range('B13').NumberFormat = '0.00%'
  $o.Range('A1').Value2 = 5; $h.Range('A1').Value2 = 6
  [void]$m.Names.Add('TaxRate', '=Mortgage!$B$13')
  $g.Range('E1').Value2='Loan'; $g.Range('F1').Value2='Amt'; $g.Range('E2').Value2='x'; $g.Range('F2').Value2=10; $g.Range('E3').Value2='y'; $g.Range('F3').Value2=20
  $lo = $g.ListObjects.Add(1, $g.Range('E1:G3'), $null, 1); $lo.Name = 'Loans'; $g.Range('G1').Value2='Calc'
  $a.Range('H30').Formula = '=ROUND(G30*Mortgage!$B$13,2)-2.04'
  $a.Range('H31').Formula = '=G30*2'
  $a.Range('H32').Formula = "='Kev''s Tab'!A1+'A&B'!A1+G30+`$G`$30"
  $a.Range('H33').Formula = '=IF(G30>1,"see Z99, ''Q''!A1",SUM(Mortgage!B10:B14))+TaxRate+1E+5'
  $a.Range('H34').Formula = '=SUM(Loans[Amt])+SUM(''Mortgage:A&B''!A1)+SUM(A:A)+SUM(5:5)'
  $a.Range('H35').Formula2 = '=LET(x,G30,y,Mortgage!B13,x*y)+SUM({1,2;3,4})+IF(TRUE,1,FALSE)'
  $a.Range('H36').Formula = "=G30+'[Source Book.xlsx]Rates 2026'!`$B`$13+'Source Book.xlsx'!SrcName"
  $a.Range('H37').Formula = '=1+2'
  $a.Range('J1').Formula2 = '=SEQUENCE(3)'; $a.Range('H38').Formula2 = '=SUM(J1#)+G30'
  $a.Range('H39').Formula = '=VLOOKUP("x",Loans[#All],2,FALSE)+LOG10(G30)'
  $a.Range('H40').Formula = "='[Source Book.xlsx]Rates 2026'!B13*1"
  $g.Range('G2').Formula = '=[@Amt]*Model!G30'
  $m.SaveAs("$tmp\Model.xlsx", 51)
  $add = $xl.Workbooks.Open("$root\FormulaJump.xlam")
  function L($r) { $xl.Run("'FormulaJump.xlam'!FJ_Test_List", $r) }
  function G($r,$i) { $m.Activate(); $r.Worksheet.Activate(); $xl.Run("'FormulaJump.xlam'!FJ_Test_Go", $r, $i) }
  $v = $a.Range('G30').Text
  Check 'your formula' (L $a.Range('H30')) "G30   =   $v | Mortgage!B13   =   5.25%"
  Check 'go to 1' (G $a.Range('H30') 1) '[Model.xlsx]Model!G30'
  Check 'go to 2' (G $a.Range('H30') 2) '[Model.xlsx]Mortgage!B13'
  [void]$xl.Run("'FormulaJump.xlam'!FJ_Back"); Check 'back' ($xl.Run("'FormulaJump.xlam'!FJ_Test_Where")) '[Model.xlsx]Model!H30'
  Check 'one link' (L $a.Range('H31')) "G30   =   $v"
  Check 'odd sheet names, duplicate' (L $a.Range('H32')) "Kev's Tab!A1   =   5 | A&B!A1   =   6 | G30   =   $v"
  Check 'text ignored, range, name' (L $a.Range('H33')) "G30   =   $v | Mortgage!B10:B14   (5 cells) | TaxRate  >  Mortgage!B13   =   5.25%"
  Check 'table, 3D, whole col/row' (L $a.Range('H34')) 'Loans[Amt]  >  Mortgage!F2:F3   (2 cells) | Mortgage:A&B!A1   (goes to Mortgage) | A:A   (1,048,576 cells) | 5:5   (16,384 cells)'
  Check 'LET and arrays' (L $a.Range('H35')) "G30   =   $v | Mortgage!B13   =   5.25%"
  Check 'open workbook + its name' (L $a.Range('H36')) "G30   =   $v | [Source Book.xlsx]Rates 2026!B13   =   0.07 | 'Source Book.xlsx'!SrcName  >  [Source Book.xlsx]Rates 2026!C5   =   9"
  Check 'no links' ([string](L $a.Range('H37'))) ''
  Check 'spill range' (L $a.Range('H38')) "J1#  >  J1:J3   (3 cells) | G30   =   $v"
  Check 'lookup, LOG10' (L $a.Range('H39')) "Loans[#All]  >  Mortgage!E1:G3   (9 cells) | G30   =   $v"
  "table formula: $($g.Range('G2').Formula2)"
  Check 'this-row table ref' (L $g.Range('G2')) "Loans[@Amt]  >  F2   =   10 | Model!G30   =   $v"
  Check 'go to open workbook' (G $a.Range('H36') 2) '[Source Book.xlsx]Rates 2026!B13'
  $s.Close($false)
  "formula with source closed: $($a.Range('H36').Formula)"
  Check 'closed list' (L $a.Range('H36')) "G30   =   $v | [Source Book.xlsx]Rates 2026!B13   (closed, opens read-only) | Source Book.xlsx!SrcName   (closed, opens read-only)"
  Check 'go to closed cell' (G $a.Range('H36') 2) '[Source Book.xlsx]Rates 2026!B13'
  Check 'opened read-only' $xl.Workbooks.Item('Source Book.xlsx').ReadOnly $true
  [void]$xl.Run("'FormulaJump.xlam'!FJ_Back"); Check 'back across files' ($xl.Run("'FormulaJump.xlam'!FJ_Test_Where")) '[Model.xlsx]Model!H36'
  $xl.Workbooks.Item('Source Book.xlsx').Close($false)
  Check 'go to closed name' (G $a.Range('H36') 3) '[Source Book.xlsx]Rates 2026!C5'
  "Failures: $script:fail"
} catch { "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)" }
finally {
  foreach ($w in @($xl.Workbooks)) { $w.Saved = $true }
  $xl.Quit()
}

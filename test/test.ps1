. "$PSScriptRoot\common.ps1"
$tmp="$files\basic"; if(Test-Path $tmp){ Remove-Item "$tmp\*.xlsx" } else { [void](New-Item -ItemType Directory $tmp) }
New-TestExcel 55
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
  $add = $xl.Workbooks.Open("$root\FormulaJump.xlam"); [void]$xl.Run("'FormulaJump.xlam'!FJ_Test_Defaults")   # standard choices, whatever the user chose on the tab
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
  Check 'lookup, LOG10' (L $a.Range('H39')) "Loans[#All]  >  Mortgage!E1:G3   (9 cells) | VLOOKUP output  >  Mortgage!F2   =   10 | G30   =   $v"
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
  # exact lookup cells, and which parts of the formula get highlighted
  $k=$m.Worksheets.Add(); $k.Name='LK'; $r=0
  $k.Range('A1:C5').Formula2=[string]''; foreach($x in @('A1','k'),@('B1','v'),@('C1','w'),@('A2','a'),@('A3','b'),@('A4','c'),@('A5','d'),@('B2','1'),@('B3','2'),@('B4','3'),@('B5','4'),@('C2','10'),@('C3','20'),@('C4','30'),@('C5','40'),@('E1','b'),@('E2','2.5'),@('E3','2')){ $k.Range($x[0]).Formula2=$x[1] }
  [void]$m.Names.Add('Tbl','=LK!$A$1:$C$5'); [void]$m.Names.Add('Dyn','=OFFSET(LK!$A$1,1,1,COUNTA(LK!$A$2:$A$5),1)')
  function First($f){ $k.Range('H1').Formula2=$f; $i=@(([string](L $k.Range('H1'))) -split ' \| '); $o=@($i | Where-Object { $_ -match ' output  >' }); if($o.Count){ if($i[-1] -ne $o[-1]){ 'output is not last' } else { $o[0] -replace '   .*$','' } } else { $i[0] -replace '   .*$','' } }
  Check 'VLOOKUP exact' (First '=VLOOKUP(E1,A1:C5,3,FALSE)') 'VLOOKUP output  >  C3'
  Check 'VLOOKUP approximate' (First '=VLOOKUP(E2,B2:C5,2)') 'VLOOKUP output  >  C3'
  Check 'VLOOKUP blank last argument' (First '=VLOOKUP("c",Tbl,2,)') 'VLOOKUP output  >  B4'
  Check 'VLOOKUP column from MATCH' (First '=VLOOKUP("a",A1:C5,MATCH("w",A1:C1,0),0)') 'VLOOKUP output  >  C2'
  Check 'VLOOKUP wildcard' (First '=VLOOKUP("d*",A1:C5,2,0)') 'VLOOKUP output  >  B5'
  Check 'VLOOKUP inside a sum' (First '=1+ROUND(VLOOKUP(E1,A1:C5,2,0)*2,1)') 'VLOOKUP output  >  B3'
  Check 'VLOOKUP not found' (First '=VLOOKUP("zz",A1:C5,2,0)') 'A1:C5'
  Check 'HLOOKUP' (First '=HLOOKUP("w",A1:C5,E3+1,FALSE)') 'HLOOKUP output  >  C3'
  Check 'LOOKUP' (First '=LOOKUP(E2,B2:B5,C2:C5)') 'LOOKUP output  >  C3'
  Check 'XLOOKUP from the end' (First '=XLOOKUP(3,B2:B5,A2:A5,"none",0,-1)') 'XLOOKUP output  >  A4'
  Check 'INDEX two ways' (First '=INDEX(A1:C5,MATCH("b",A1:A5,0),MATCH("w",A1:C1,0))') 'INDEX output  >  C3'
  Check 'INDEX with XMATCH' (First '=INDEX(C2:C5,XMATCH("d",A2:A5))') 'INDEX output  >  C5'
  Check 'INDEX with ROW()' (First '=INDEX(C2:C5,ROW()+1)') 'INDEX output  >  C3'
  Check 'OFFSET block' (First '=SUM(OFFSET(A1,1,2,E3,1))') 'OFFSET output  >  C2:C3'
  Check 'INDIRECT' (First '=INDIRECT("C"&E3)') 'INDIRECT output  >  C2'
  Check 'INDIRECT with arithmetic' (First '=INDIRECT("LK!C"&(E3+1))') 'INDIRECT output  >  C3'
  Check 'OFFSET with arithmetic' (First '=SUM(OFFSET(A1,E3-1,E3,E3+1,1))') 'OFFSET output  >  C2:C4'
  Check 'INDEX with arithmetic' (First '=INDEX(C2:C5,E3+1)') 'INDEX output  >  C4'
  Check 'INDEX two ways with arithmetic' (First '=INDEX(A1:C5,E3+1,E3-1)') 'INDEX output  >  A3'
  Check 'XLOOKUP with arithmetic' (First '=XLOOKUP(E3+1,B2:B5,A2:A5)') 'XLOOKUP output  >  A4'
  Check 'VLOOKUP with arithmetic' (First '=VLOOKUP(E3+1,B2:C5,E3*1,0)') 'VLOOKUP output  >  C4'
  Check 'dynamic name' (First '=SUM(Dyn)') 'Dyn  >  B2:B5'
  Check 'custom function never run' (First '=INDEX(A1:C5,MyFunc(1),1)') 'A1:C5'
  $g.Range('G2').Formula2='=VLOOKUP([@Loan],Loans,2,FALSE)'; Check 'lookup by table row' ((([string](L $g.Range('G3'))) -split ' \| ')[-1] -replace '   .*$','') 'VLOOKUP output  >  F3'
  $k.Range('H1').Formula2='=A2*2+$A$2+A2'; Check 'same link twice in one place is one line' (FJ 'FJ_Test_Parts' $k.Range('H1')) 'A2 + $A$2 + A2'
  $k.Range('H1').Formula2='=ROUND(A2*Mortgage!$B$13,2)-A2+VLOOKUP(E1,A1:C5,3,0)'
  Check 'highlighted parts' (FJ 'FJ_Test_Parts' $k.Range('H1')) 'A2 | Mortgage!$B$13 | A2 | E1 | A1:C5 | VLOOKUP(E1,A1:C5,3,0)'
  # several lookups in one formula, and a list too long to show whole
  function Outs($f){ $k.Range('H1').Formula2=$f; (@(([string](L $k.Range('H1'))) -split ' \| ' | Where-Object { $_ -match ' output  >' }) -replace '   .*$','') -join '; ' }
  Check 'lookup inside SUMIF' (Outs '=SUMIF(A2:A5,XLOOKUP(3,B2:B5,A2:A5),C2:C5)') 'XLOOKUP output  >  A4'
  Check 'lookup inside a lookup' (Outs '=XLOOKUP(VLOOKUP(E1,A1:C5,2,0),B2:B5,C2:C5)') 'VLOOKUP output  >  B3; XLOOKUP output  >  C3'
  Check 'range between two lookups' (Outs '=SUM(XLOOKUP("a",A2:A5,C2:C5):XLOOKUP("c",A2:A5,C2:C5))') 'XLOOKUP output  >  C2; XLOOKUP output  >  C4'
  Check 'lookup with two conditions' (Outs '=XLOOKUP(1,(A2:A5="c")*(B2:B5=3),C2:C5)') 'XLOOKUP output  >  C4'
  Check 'whole row from a lookup' (Outs '=SUM(XLOOKUP(E1,A2:A5,B2:C5))') 'XLOOKUP output  >  B3:C3'
  $k.Range('H1').Formula2='='+((1..40 | ForEach-Object { "J$_" }) -join '+')+'+VLOOKUP(E1,A1:C5,3,0)'; $i=@(([string](L $k.Range('H1'))) -split ' \| ')
  Check 'long list: nothing lost' "$($i.Count) $($i[42] -replace '   .*$','') $($i[39] -replace '   .*$','') $(@($i | Select-Object -Unique).Count)" '43 VLOOKUP output  >  C3 J40 43'
  Check 'same file, OneDrive address' (FJ 'FJ_Test_SamePath' 'https://d.docs.live.net/123/Documents/My%20Apps/a.xlsx' 'C:\Users\x\OneDrive\Documents\My Apps\a.xlsx') $true
  Check 'different files' (FJ 'FJ_Test_SamePath' 'C:\one\a.xlsx' 'C:\two\a.xlsx') $false
  Check 'no message boxes' ((Read-Guard $guard) -join '; ') ''
} catch { $script:fail++; "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard }
finally { Close-TestExcel }
Summary 'reading formulas'
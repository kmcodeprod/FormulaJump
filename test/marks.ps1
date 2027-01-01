# The symbols in the list (formula, typed, error), and Ctrl+Shift+J without the keyboard. Nothing is shown on the screen.
. "$PSScriptRoot\common.ps1"
New-TestExcel 55
try {
  $b=$xl.Workbooks.Add(); $a=$b.Worksheets.Item(1); $a.Name='M'; $s=$b.Worksheets.Add([Type]::Missing,$a); $s.Name='Rates'; $t=$b.Worksheets.Add([Type]::Missing,$s); $t.Name='T'; $gone=$b.Worksheets.Add([Type]::Missing,$t); $gone.Name='Gone'
  $a.Range('A1').Formula2='120'; $a.Range('A2').Formula2='=A1*2'; $a.Range('A3').Formula2='=NA()'; $a.Range('A4').Formula2='#N/A'; $a.Range('A5').Formula2='East'; $a.Range('A7').Formula2='=SEQUENCE(3)'; $a.Range('A11').Formula2='=""'; $s.Range('C7').Formula2='=1/0'; $s.Range('A1').Formula2='5'; $t.Range('A1').Formula2='5'
  $k=@(@('Type','Year','Amount'),@('Tax','2023','10'),@('Tax','2024','20'),@('Fee','2023','30')); for($i=0;$i -lt 4;$i++){ for($j=0;$j -lt 3;$j++){ $t.Cells.Item($i+3,$j+1).Formula2=$k[$i][$j] } }
  $lo=$t.ListObjects.Add(1,$t.Range('A3:C6'),$null,1); $lo.Name='Costs'; $a.Range('B1').Formula2='2023'; $a.Range('B2').Formula2='Fee'
  $pc=$b.PivotCaches().Create(1,$t.Range('A3:C6')); $pt=$pc.CreatePivotTable($t.Range('F3'),'Pv'); $pt.PivotFields('Type').Orientation=1; [void]$pt.AddDataField($pt.PivotFields('Amount'))
  $f=@('=SUM(A1,A2,Rates!C7,D4:D9)','=A3&A4&A5&A6','=A7+A8+A9+A11','=IF(A1>0,A2,A3)','=SUM(Gone!A1,A1)','=SUM(M:Rates!A1,A1)','=T!G4+T!C4','=ROUNDDOWN(SUMIFS(Costs[Amount],Costs[Type],B2,Costs[Year],B1),0)','=INDEX(A1:A5,2)+A1')
  for($i=0;$i -lt $f.Count;$i++){ $a.Range("H$($i+1)").Formula2=$f[$i] }; $gone.Delete()
  $m=$b.VBProject.VBComponents.Add(1); $m.CodeModule.AddFromString("Public Sub Pic(ByVal a As String, ByVal f As String)`r`nSavePicture Application.Run(""'FormulaJump.xlam'!FJ_Test_Picture"", ThisWorkbook.Worksheets(1).Range(a), 1, 0), f`r`nEnd Sub")
  Open-AddIn; $b.Activate(); $a.Activate()
  function Marks($n){ [string](FJ 'FJ_Test_Marks' $a.Range("H$n")) }
  Check 'typed, formula, error; a range has none' (Marks 1) 'A1 typed | A2 formula | Rates!C7 error | D4:D9 none'
  Check 'typed error, typed text, empty' (Marks 2) 'A3 error | A4 error | A5 typed | A6 none'
  Check 'cells filled by a formula elsewhere are not typed' (Marks 3) 'A7 formula | A8 formula | A9 formula | A11 formula'
  Check 'branches of an IF' (Marks 4) 'A1 typed | A2 formula | A3 error'
  Check 'broken link' (Marks 5) '#REF!A1 error | A1 typed'
  Check 'same cell on several sheets has none' (Marks 6) 'M:Rates!A1 none | A1 typed'
  Check 'PivotTable value is not typed, table value is' (Marks 7) 'T!G4 none | T!C4 typed'
  Check 'SUMIFS: ranges none, conditions marked' (Marks 8) 'Costs[Amount]  >  T!C4:C6 none | Costs[Type]  >  T!A4:A6 none | B2 typed | Costs[Year]  >  T!B4:B6 none | B1 typed | T!C6 typed'
  Check 'SUMIFS keeps its argument names' (([string](FJ 'FJ_Test_Lines' $a.Range('H8'))) -replace ' = [^|}]*','') 'ROUNDDOWN { SUMIFS (gives ROUNDDOWN its number) { sum_range: Costs[Amount]  >  T!C4:C6| criteria_range1: Costs[Type]  >  T!A4:A6| criteria1: B2| criteria_range2: Costs[Year]  >  T!B4:B6| criteria2: B1| Rows added: T!C6} | num_digits: 0}'
  Check 'output cell of an INDEX' (Marks 9) 'A1:A5 none | A2 formula | A1 typed'
  foreach($n in 1,8,4){ [void]$xl.Run("'$($b.Name)'!Pic","H$n","$files\mark$n.bmp") }
  # the shortcut
  $a.Range('H20').Formula2='=Rates!A1'; [void]$a.Range('H20').Select(); [void](FJ 'FJ_Open'); Check 'shortcut: one link goes straight there' (FJ 'FJ_Test_Where') "[$($b.Name)]Rates!A1"
  [void](FJ 'FJ_Return'); Check 'and back' (FJ 'FJ_Test_Where') "[$($b.Name)]M!H20"
  [void]$a.Range('A1').Select(); [void](FJ 'FJ_Open'); Check 'shortcut: no formula, stays' (FJ 'FJ_Test_Where') "[$($b.Name)]M!A1"
  $c=$b.Charts.Add(); [void](FJ 'FJ_Open'); Check 'shortcut: chart sheet, nothing' $b.ActiveSheet.Name $c.Name
  Check 'no message boxes' ((Read-Guard $guard) -join '; ') ''
} catch { $script:fail++; "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard } finally { Close-TestExcel }
Summary 'symbols and shortcut'

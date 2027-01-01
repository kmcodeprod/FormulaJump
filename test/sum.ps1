# The result of each function, the signs between the boxes and the sum under the list. Nothing is shown on the screen.
. "$PSScriptRoot\common.ps1"
New-TestExcel 58
try {
  $e=$xl.Workbooks.Add(); $e.Worksheets.Item(1).Name='S'; $e.Worksheets.Item(1).Range('A1').Formula2='7'; $e.Worksheets.Item(1).Range('B1').Formula2='8'; $e.SaveAs("$files\sum source.xlsx",51)
  $b=$xl.Workbooks.Add(); $a=$b.Worksheets.Item(1); $a.Name='M'; $d=$b.Worksheets.Add([Type]::Missing,$a); $d.Name='D'
  $rows=@(@('East','Desk',100,4),@('West','Chair',200,2),@('East','Chair',300,3),@('East','Desk',400,6)); for($i=0;$i -lt 4;$i++){ for($j=0;$j -lt 4;$j++){ $d.Cells.Item($i+2,$j+1).Formula2=[string]$rows[$i][$j] } }
  $d.Range('C2:C5').NumberFormat='$#,##0'; $d.Range('F2').Formula2='1234567'; $d.Range('F2').NumberFormat='#,##0,'; $d.Range('F3').Formula2='0'; $d.Range('F3').NumberFormat='$#,##0;($#,##0);-'
  foreach($x in @('A1','East'),@('A2','25'),@('A3','=NA()'),@('A4','-10'),@('A5','0.0525'),@('A6','Desk'),@('A8','46000'),@('A9','=0.1+0.2')){ $a.Range($x[0]).Formula2=$x[1] }; $d.Range('G2').Formula2='-100'; $d.Range('G3').Formula2='0'; $d.Range('G4').Formula2='121'; $a.Range('A5').NumberFormat='0%'; $a.Range('A8').NumberFormat='yyyy-mm-dd'
  [void]$b.Names.Add('Fee','=0.5'); [void]$b.Names.Add('TaxCell','=M!$A$5'); $a.Activate(); [void]$a.Range('H1').Select(); [void]$b.Names.Add('LeftOne','=M!G1')
  $m=$b.VBProject.VBComponents.Add(1); $m.CodeModule.AddFromString("Public Runs As Long`r`nPublic Function MyFunc(ByVal x As Double) As Double`r`nRuns = Runs + 1: MyFunc = x * 2`r`nEnd Function`r`nPublic Function HowOften() As Long`r`nHowOften = Runs`r`nEnd Function")
  Open-AddIn; $b.Activate(); $a.Activate(); $h=$a.Range('H1')
  function S($f){ $h.NumberFormat='General'; $h.Formula2=$f; $h.NumberFormat='General'; ([string](FJ 'FJ_Test_Sum' $h)).Trim() }
  # signs, results and the sum
  Check 'three boxes' (S '=SUMIFS(D!C2:C5,D!B2:B5,A6,D!A2:A5,A1)-SUMIFS(D!D2:D5,D!B2:B5,A6,D!A2:A5,A1)*VLOOKUP(A6,D!B2:D5,3,FALSE)') 'SUMIFS $500 [-] SUMIFS 10 [x] VLOOKUP 4 || $500 - 10 x 4 = 460'
  Check 'brackets' (S '=(SUM(D!C2:C5)-SUM(D!D2:D5))*A2/2') '[(] SUM $1,000 [-] SUM 15 [) x] [: 2] || ($1,000 - 15) x 25 : 2 = 12,312.5'
  Check 'typed numbers between two boxes' (S '=SUM(D!D2:D5)*2+MAX(D!D2:D5)-2.04') 'SUM 15 [x 2 +] MAX 6 [- 2.04] || 15 x 2 + 6 - 2.04 = 33.96'
  Check 'bracket that ends between two boxes' (S '=(SUM(D!D2:D5)-A2)*2+MAX(D!D2:D5)') '[(] SUM 15 [-] [x 2 +] MAX 6 || (15 - 25) x 2 + 6 = -14'
  Check 'function without links between two boxes' (S '=SUM(D!D2:D5)+ROUND(2.4,0)-MAX(D!D2:D5)') 'SUM 15 [+ ROUND(2.4,0) -] MAX 6 || 15 + 2 - 6 = 11'
  Check 'negative numbers' (S '=-SUM(D!D2:D5)-A4*-A2') '[-] SUM 15 [-] [x -] || -15 - (-10) x -25 = -265'
  Check 'power and percent' (S '=SUM(D!D2:D5)^2*10%+A2') 'SUM 15 [^ 2 x 10% +] || 15^2 x 10% + 25 = 47.5'
  Check 'only cells: a sign between them, and a sum' (S '=A2*A5') '[x] || 25 x 5.25% = 1.31'
  Check 'same cell twice' (S '=A2*A2+A4') '[x A2 +] || 25 x 25 + (-10) = 615'
  Check 'line breaks and spaces' (S "=SUM(D!D2:D5)`n  -  MAX(D!D2:D5)") 'SUM 15 [-] MAX 6 || 15 - 6 = 9'
  Check 'named cell and named number' (S '=A2*TaxCell*Fee') '[x] [x Fee] || 25 x 5.25% x 0.5 = 0.6563'
  Check 'one function: what the cell shows, no sum' (S '=SUM(D!C2:C5)') 'SUM 1000 ||'
  # inside other functions
  Check 'signs inside a box, none between arguments' (S '=ROUND(SUM(D!C2:C5)/MAX(D!D2:D5),SUM(D!D2:D3)-5)') "ROUND $($h.Text) SUM `$1,000 [:] MAX 6 SUM 6 [- 5] ||"
  Check 'branch that was not used has no result' (S '=IF(A2>30,SUM(D!C2:C5),MAX(D!D2:D5))') 'IF 6 SUM ? MAX 6 ||'
  Check 'function that gives a list' (S '=SUM(UNIQUE(D!D2:D5))+A2') 'SUM 15 UNIQUE ? [+] || 15 + 25 = 40'
  Check 'LET' (S '=LET(x,A2,SUM(D!D2:D5)*SUM(x,1))') 'LET 390 SUM 15 [x SUM(x,1)] ||'
  # how numbers look
  Check 'hidden decimals are shown' (S '=AVERAGE(D!C2:C5)/3+AVERAGE(D!C2:C4,D!C5,D!C5)') 'AVERAGE $250 [: 3 +] AVERAGE $280 || $250 : 3 + $280 = 363.33'
  Check 'thousands format is not used' (S '=MAX(D!F2:F2)-A2') 'MAX 1,234,567 [-] || 1,234,567 - 25 = 1,234,542'
  Check 'a dash for zero is written as 0' (S '=SUM(D!F3)+A2') 'SUM 0 [+] || 0 + 25 = 25'
  Check 'a date' ((S '=MAX(A8,A2)-A2') -replace ' =.*') 'MAX 46,000 [-] || 46,000 - 25'
  Check 'empty cell counts as 0' (S '=A20+SUM(D!D2:D5)') '[+] SUM 15 || 0 + 15 = 15'
  Check 'numbers that are not exact' (S '=A9-SUM(A9)+A2') '[-] SUM 0.3 [+] || 0.3 - 0.3 + 25 = 25'
  Check 'a rate' (S '=IRR(D!G2:G4)-A5') 'IRR 10.00% [-] || 10.00% - 5.25% = 0.0475'
  Check 'IF looks like the cell it used' (S '=IF(A2>30,A2,D!C2)+A2') 'IF $100 [+] || $100 + 25 = 125'
  # text and comparisons: signs and results, no sum
  Check 'text' (S '=LEFT(A6,2)&"-"&RIGHT(A1,2)') 'LEFT De [& "-" &] RIGHT st ||'
  Check 'comparison' (S '=SUM(D!D2:D5)>=MAX(D!D2:D5)') 'SUM 15 [>=] MAX 6 ||'
  # errors
  Check 'error: which function gives it' (S '=SUM(D!D2:D5)+VLOOKUP("Sofa",D!B2:D5,3,FALSE)+MAX(D!D2:D5)') 'SUM 15 [+] VLOOKUP #N/A! [+] MAX 6 || 15 + #N/A + 6 = #N/A'
  Check 'error that is caught' (S '=IFERROR(VLOOKUP("Sofa",D!B2:D5,3,FALSE),A2)') 'IFERROR 25 VLOOKUP #N/A! ||'
  Check 'error only because it is worked out by itself: nothing' ((S '=ABS(SUM(INDIRECT("D!D"&(A2-23)))+A2)') -replace 'SUM \S+','SUM ~') 'ABS 29 SUM ~ INDIRECT 4 [+] ||'
  # never a wrong or unsafe answer
  Check 'custom function is not run' (S '=SUM(D!D2:D5)+MyFunc(A2)') 'SUM 15 [+] MYFUNC ? ||'
  $h.Formula2='=MAX(A2,MyFunc(3),A2+MyFunc(4))'; $runs=$xl.Run("'$($b.Name)'!HowOften")
  Check 'nor in a typed argument, or next to a cell' ([string](FJ 'FJ_Test_Lines' $h)) 'MAX { number1: A2 = 25 | number2: MyFunc(3) =  | number3: A2 = 25 }'
  Check 'and what is typed is still shown' (([string](FJ 'FJ_Test_Sum' $h)).Trim()) 'MAX 33 [+ MyFunc(4)] ||'
  Check 'and really was not' $xl.Run("'$($b.Name)'!HowOften") $runs
  $runs=$xl.Run("'$($b.Name)'!HowOften"); [void](FJ 'FJ_Test_Sum' $h); Check 'and really was not' $xl.Run("'$($b.Name)'!HowOften") $runs
  $a.Range('G5').Formula2='77'; $a.Range('G9').Formula2='3'; $a.Range('H9').Formula2='=ROUND(SUM(LeftOne),0)+A2'; [void]$a.Range('H5').Select()
  Check 'name that means another cell in each place' (([string](FJ 'FJ_Test_Sum' $a.Range('H9'))).Trim()) 'ROUND ? SUM ? [+] ||'
  Check 'several cells filled' (S '=SEQUENCE(3,1,A2)') 'SEQUENCE ? ||'; [void]$h.ClearContents()
  Check 'file open' (S "=A2*SUM('[sum source.xlsx]S'!A1:B1)-A4") '[x] SUM 15 [-] || 25 x 15 - (-10) = 385'
  $e.Close($false); Check 'file closed: signs only' (([string](FJ 'FJ_Test_Sum' $h)).Trim()) '[x] SUM ? [-] ||'
  $long='=A2'+((1..60|%{"+SUM(D!D2:D5)"}) -join ''); Check 'too long for a sum, results stay' ((S $long) -match '^\[\+\] SUM 15 (\[\+\] SUM 15 ){59}\|\|$') $true
  $d.Range('H1').Formula2='Column1'; $d.Range('I1').Formula2='Column2'; $lo=$d.ListObjects.Add(1,$d.Range('H1:I3'),$null,1); $lo.Name='SmallTbl'; $d.Range('H2').Formula2='5'; $d.Range('H3').Formula2='6'; $d.Range('I3').Formula2='=[@Column1]*2+SUM([Column1])'
  Check 'table row' (([string](FJ 'FJ_Test_Sum' $d.Range('I3'))).Trim()) '[x 2 +] SUM 11 || 6 x 2 + 11 = 23'
  [void](S '=SUM(D!D2:D5)+A2'); $xl.Calculation=-4135; $d.Range('D2').Formula2='40'
  Check 'not calculated yet: no results' (([string](FJ 'FJ_Test_Sum' $h)).Trim()) 'SUM ? [+] ||'
  $h.Formula2='=MAX(A2*2,1+2,7)'; $a.Range('A2').Formula2='26'
  Check 'nor for what is typed, but a typed number is still shown' ([string](FJ 'FJ_Test_Lines' $h)) 'MAX { number1: A2 = 26 | number2: 1 + 2 =  | number3: 7 = 7 }'
  $xl.Calculation=-4105
  Check 'no message boxes' ((Read-Guard $guard) -join '; ') ''
} catch { $script:fail++; "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard } finally { Close-TestExcel }
Summary 'signs, results and sums'
if($fail){ exit 1 }

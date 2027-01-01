# Creates the FormulaJump test workbook, then compares what the add-in lists with the expected links.
param([Parameter(Mandatory)][string]$OutDir)
. "$PSScriptRoot\common.ps1"
$OutDir=(Resolve-Path $OutDir).Path
$main="$OutDir\FormulaJump Test.xlsx"; $srcf="$OutDir\FormulaJump Test Source.xlsx"
New-TestExcel 100
$navy=0x5B3A1F; $grey=0xF2F2F2; $blue=0xFF0000; $m=[Type]::Missing
function Put($ws,$addr,$rows){ $r=$ws.Range($addr); for($i=0;$i -lt $rows.Count;$i++){ for($j=0;$j -lt $rows[$i].Count;$j++){ $v=$rows[$i][$j]; if($null -ne $v){ $r.Offset($i,$j).Formula2=$v } } } }
function Head($r){ $r.Font.Bold=$true; $r.Font.Color=0xFFFFFF; $r.Interior.Color=$navy; $r.VerticalAlignment=-4108 }
function Title($ws,$t,$s){ $ws.Range('A1').Value2=$t; $ws.Range('A1').Font.Size=14; $ws.Range('A1').Font.Bold=$true; $ws.Range('A2').Value2=$s; $ws.Range('A2').Font.Color=0x595959 }
try {
  $xl.DisplayAlerts=$false; $xl.SheetsInNewWorkbook=1
  # ----- source workbook -----
  $s=$xl.Workbooks.Add(); $q=$s.Worksheets.Item(1); $q.Name='FX Rates'; $q.Cells.Font.Name='Arial'; $q.Cells.Font.Size=10
  Title $q 'Source workbook for FormulaJump tests' 'Made-up numbers. Keep this file in the same folder as FormulaJump Test.xlsx.'
  Put $q 'A4' @(@('Currency','Rate to CAD'),@('USD','1.37'),@('EUR','1.49'),@('GBP','1.74')); Head $q.Range('A4:B4'); $q.Range('B5:B7').NumberFormat='0.00'; $q.Range('B5:B7').Font.Color=$blue
  $q.Columns.Item(1).ColumnWidth=16; $q.Columns.Item(2).ColumnWidth=16
  $s.SaveAs($srcf,51)
  # ----- main workbook -----
  $b=$xl.Workbooks.Add(); $T=$b.Worksheets.Item(1); $T.Name='Tests'
  $ws=@{Tests=$T}; $prev=$T
  foreach($n in 'Spill tests','Sales','Rates','Mortgage','Cash Flow','Jan','Feb','Mar'){ $w=$b.Worksheets.Add($m,$prev); $w.Name=$n; $ws[$n]=$w; $prev=$w }
  foreach($w in $ws.Values){ $w.Cells.Font.Name='Arial'; $w.Cells.Font.Size=10 }
  $r=$ws['Rates']; Title $r 'Rates' 'Made-up lookup tables. Blue numbers are typed in.'
  Put $r 'A4' @(@('Product','Cost','Price'),@('Desk','180','320'),@('Chair','60','110'),@('Lamp','15','35'),@('Shelf','40','85'))
  Put $r 'E4' @(@('Q1','Q2','Q3','Q4'),@('0.02','0.03','0.025','0.04')); $r.Range('A11').Value2='Tax rate'; $r.Range('B11').Formula2='0.13'
  Head $r.Range('A4:C4'); Head $r.Range('E4:H4'); $r.Range('B5:C8').Font.Color=$blue; $r.Range('E5:H5').Font.Color=$blue; $r.Range('B11').Font.Color=$blue
  $r.Range('B5:C8').NumberFormat='$#,##0'; $r.Range('E5:H5').NumberFormat='0.0%'; $r.Range('B11').NumberFormat='0.0%'; $r.Columns.Item(1).ColumnWidth=14
  [void]$b.Names.Add('TaxRate','=Rates!$B$11')
  $a=$ws['Sales']; Title $a 'Sales' 'Made-up sales, stored as an Excel table called SalesTbl. Price and Revenue are formulas.'
  $rows=@(,@('Date','Region','Product','Rep','Units','Price','Revenue'))
  $reg='East','West','North','East','West','North','East','West','North','East','West','East'; $pr='Desk','Chair','Lamp','Chair','Desk','Shelf','Lamp','Shelf','Desk','Shelf','Lamp','Desk'; $rep='Ana','Ben','Cy','Ana','Ben','Cy','Dee','Ben','Cy','Dee','Ben','Ana'; $u=4,12,30,9,3,14,25,8,5,11,40,6
  for($i=0;$i -lt 12;$i++){ $n=$i+5; $rows+=,@("$((Get-Date -Year 2026 -Month ($i+1) -Day 15).Date.ToOADate())",$reg[$i],$pr[$i],$rep[$i],"$($u[$i])","=INDEX(Rates!`$C`$5:`$C`$8,MATCH(C$n,Rates!`$A`$5:`$A`$8,0))","=E$n*F$n") }
  Put $a 'A4' $rows; $lo=$a.ListObjects.Add(1,$a.Range('A4:G16'),$null,1); $lo.Name='SalesTbl'; $lo.TableStyle='TableStyleLight1'; Head $a.Range('A4:G4')
  $a.Range('A5:A16').NumberFormat='yyyy-mm-dd'; $a.Range('F5:G16').NumberFormat='$#,##0'; $a.Range('E5:E16').Font.Color=$blue; $a.Range('A:G').ColumnWidth=13
  $g=$ws['Mortgage']; Title $g 'Mortgage' 'Made-up loan. Blue numbers are typed in.'
  Put $g 'A5' @(@('Principal','400000'),@('Years','25'),@('Payments per year','12')); Put $g 'A11' @(@('Base rate','0.04'),@('Spread','0.0125'),@('Annual rate','=B11+B12'))
  $g.Range('B5').NumberFormat='$#,##0'; $g.Range('B11:B13').NumberFormat='0.00%'; $g.Range('B5:B7').Font.Color=$blue; $g.Range('B11:B12').Font.Color=$blue; $g.Range('A:A').ColumnWidth=20; $g.Range('B:B').ColumnWidth=14
  $c=$ws['Cash Flow']; Title $c 'Cash Flow' 'Made-up project cash flows.'
  Put $c 'A4' @(@('Date','Amount'),@('46023','-1000'),@('46388','200'),@('46753','300'),@('47119','350'),@('47484','400'),@('47849','450')); Head $c.Range('A4:B4')
  $c.Range('A5:A10').NumberFormat='yyyy-mm-dd'; $c.Range('B5:B10').NumberFormat='$#,##0;($#,##0);-'; $c.Range('B5:B10').Font.Color=$blue; $c.Range('A:B').ColumnWidth=14
  $k=0; foreach($n in 'Jan','Feb','Mar'){ $k++; $w=$ws[$n]; $w.Range('A1').Value2="$n 2026"; $w.Range('A1').Font.Bold=$true; $w.Range('A2').Value2='Expenses'; $w.Range('B2').Formula2="$(1000*$k+250)"; $w.Range('B2').NumberFormat='$#,##0'; $w.Range('B2').Font.Color=$blue }
  # ----- tests: group | formula | expected links | format | note -----
  $x="'[FormulaJump Test Source.xlsx]FX Rates'!"; $xe='[FormulaJump Test Source.xlsx]FX Rates!'
  $wide='Output: the cell the function picked.'
  $L=@(
   @('Your formula','=ROUND(D7*Mortgage!$B$13,2)-2.04','D7; Mortgage!B13','#,##0.00','The kind of formula this add-in was built for.'),
   @('Basics','=D7*2','D7','#,##0.00','One link: no list, goes straight there.'),
   @('Basics','=SUM(Sales!E5:E16)','Sales!E5:E16','#,##0','One link: selects the range.'),
   @('Basics','=SUM(Sales!G5:G16,Rates!C5:C8,D7)','Sales!G5:G16; Rates!C5:C8; D7','$#,##0',''),
   @('Basics','=AVERAGE(Sales!G5:G16)-D7','Sales!G5:G16; D7','$#,##0;($#,##0);-',''),
   @('Basics','=MAX(Sales!G5:G16)-MIN(Sales!G5:G16)','Sales!G5:G16','$#,##0','Both links lead to the same place, so it goes straight there.'),
   @('Basics','=MIN(Sales!E5:E16,D6)','Sales!E5:E16; D6','#,##0',''),
   @('Basics','=COUNT(Sales!E5:E16)+COUNTA(Sales!B5:B16)','Sales!E5:E16; Sales!B5:B16','#,##0',''),
   @('Basics','=SUBTOTAL(109,Sales!G5:G16)*(1+Rates!B11)','Sales!G5:G16; Rates!B11','$#,##0',''),
   @('Basics','=SUMPRODUCT(Sales!E5:E16,Sales!F5:F16)','Sales!E5:E16; Sales!F5:F16','$#,##0',''),
   @('Conditional','=IF(D7>1000,Rates!C5,Rates!C6)','D7; Rates!C5; Rates!C6','$#,##0','The outcome that was not used is grey.'),
   @('Conditional','=IFS(D5="East",Rates!E5,D5="West",Rates!F5,TRUE,Rates!G5)','D5; Rates!E5; Rates!F5; Rates!G5','0.0%',''),
   @('Conditional','=SUMIF(Sales!B5:B16,D5,Sales!G5:G16)','Sales!B5:B16; D5; Sales!G5:G16','$#,##0',''),
   @('Conditional','=SUMIFS(Sales!G5:G16,Sales!B5:B16,D5,Sales!C5:C16,D4)','Sales!G5:G16; Sales!B5:B16; D5; Sales!C5:C16; D4','$#,##0','Five links.'),
   @('Conditional','=COUNTIFS(Sales!B5:B16,D5,Sales!E5:E16,">5")','Sales!B5:B16; D5; Sales!E5:E16','#,##0','The text ">5" is ignored.'),
   @('Conditional','=AVERAGEIF(Sales!C5:C16,D4,Sales!E5:E16)','Sales!C5:C16; D4; Sales!E5:E16','#,##0.0',''),
   @('Conditional','=MAXIFS(Sales!G5:G16,Sales!B5:B16,D5)','Sales!G5:G16; Sales!B5:B16; D5','$#,##0',''),
   @('Conditional','=MINIFS(Sales!G5:G16,Sales!B5:B16,D5)','Sales!G5:G16; Sales!B5:B16; D5','$#,##0',''),
   @('Lookups','=VLOOKUP(D4,Rates!A5:C8,3,FALSE)','D4; Rates!A5:C8; VLOOKUP output  >  Rates!C5','$#,##0',$wide),
   @('Lookups','=HLOOKUP("Q3",Rates!E4:H5,2,FALSE)*D7','Rates!E4:H5; D7; HLOOKUP output  >  Rates!G5','#,##0.00',$wide),
   @('Lookups','=XLOOKUP(D4,Rates!A5:A8,Rates!C5:C8,"Not found")','D4; Rates!A5:A8; Rates!C5:C8; XLOOKUP output  >  Rates!C5','$#,##0',$wide),
   @('Lookups','=INDEX(Rates!C5:C8,MATCH(D4,Rates!A5:A8,0))','Rates!C5:C8; D4; Rates!A5:A8; INDEX output  >  Rates!C5','$#,##0',$wide),
   @('Lookups','=INDEX(Rates!A4:C8,MATCH("Lamp",Rates!A4:A8,0),MATCH("Cost",Rates!A4:C4,0))','Rates!A4:C8; Rates!A4:A8; Rates!A4:C4; INDEX output  >  Rates!B7','$#,##0','Two-way lookup: row and column.'),
   @('Lookups','=LOOKUP(D7,''Cash Flow''!B5:B10,''Cash Flow''!A5:A10)','D7; Cash Flow!B5:B10; Cash Flow!A5:A10; LOOKUP output  >  Cash Flow!A10','yyyy-mm-dd',$wide),
   @('Lookups','=IFERROR(VLOOKUP("Sofa",Rates!A5:C8,3,FALSE),D7)','Rates!A5:C8; D7','#,##0.00','The VLOOKUP fails on purpose, so it shows the amount in D7.'),
   @('Lookups','=CHOOSE(2,Rates!C5,Rates!C6,Rates!C7)','Rates!C5; Rates!C6; Rates!C7','$#,##0',''),
   @('Lookups','=OFFSET(Sales!E4,D6,0)','Sales!E4; D6; OFFSET output  >  Sales!E7','#,##0','Output: the cell OFFSET lands on.'),
   @('Lookups','=SUM(OFFSET(Sales!G4,1,0,D6,1))','Sales!G4; D6; OFFSET output  >  Sales!G5:G7','$#,##0','Output: the block OFFSET returns.'),
   @('Lookups','=INDIRECT("Sales!E"&(D6+4))','D6; INDIRECT output  >  Sales!E7','#,##0','Output: the cell the text points to.'),
   @('Finance','=PMT(Mortgage!B13/Mortgage!B7,Mortgage!B6*Mortgage!B7,-Mortgage!B5)','Mortgage!B13; Mortgage!B7; Mortgage!B6; Mortgage!B5','$#,##0.00',''),
   @('Finance',"=NPV(Mortgage!B13,'Cash Flow'!B6:B10)+'Cash Flow'!B5",'Mortgage!B13; Cash Flow!B6:B10; Cash Flow!B5','$#,##0;($#,##0);-','Sheet name with a space.'),
   @('Finance',"=IRR('Cash Flow'!B5:B10)-Mortgage!B13",'Cash Flow!B5:B10; Mortgage!B13','0.0%',''),
   @('Finance',"=XNPV(Mortgage!B13,'Cash Flow'!B5:B10,'Cash Flow'!A5:A10)",'Mortgage!B13; Cash Flow!B5:B10; Cash Flow!A5:A10','$#,##0;($#,##0);-',''),
   @('Text and dates','=TEXTJOIN(", ",TRUE,Rates!A5:A8)&" / "&D5','Rates!A5:A8; D5','@',''),
   @('Text and dates','=LEFT(D4,2)&"-"&TEXT(Sales!A5,"mmm yyyy")','D4; Sales!A5','@',''),
   @('Text and dates','=EOMONTH(Sales!A5,D6)','Sales!A5; D6','yyyy-mm-dd',''),
   @('Special links','=D7*TaxRate','D7; TaxRate  >  Rates!B11','#,##0.00','TaxRate is a named cell.'),
   @('Special links','=SUM(SalesTbl[Revenue])*TaxRate','SalesTbl[Revenue]  >  Sales!G5:G16; TaxRate  >  Rates!B11','$#,##0','Table column and named cell.'),
   @('Special links','=SUM(Jan:Mar!B2)+D7','Jan:Mar!B2   (goes to Jan); D7','$#,##0','Same cell on three sheets.'),
   @('Special links','=LET(amt,D7,rate,Mortgage!B13,amt*(1+rate))','D7; Mortgage!B13','#,##0.00','The names amt and rate are ignored.'),
   @('Special links',"=D7*${x}B5","D7; ${xe}B5",'#,##0.00','Link to another workbook. Try it with that file closed: it opens at the right cell.'),
   @('Special links',"=VLOOKUP(""EUR"",${x}A5:B7,2,FALSE)*D7","${xe}A5:B7; D7; VLOOKUP output  >  ${xe}B6",'#,##0.00','Lookup in another workbook. The exact cell is listed only while that file is open.'),
   @('No links','=ROUND(PI(),2)+10','','0.00','Nothing to jump to. Does whatever Excel normally does.'),
   @('Combined','=SUMIF(Sales!C5:C16,XLOOKUP(110,Rates!C5:C8,Rates!A5:A8),Sales!G5:G16)','Sales!C5:C16; Rates!C5:C8; Rates!A5:A8; Sales!G5:G16; XLOOKUP output  >  Rates!A6','$#,##0','XLOOKUP inside SUMIF: it finds which product costs $110 (Chair), then SUMIF adds up its sales.'),
   @('Combined','=SUMIF(Sales!C5:C16,D4,Sales!E5:E16)*XLOOKUP(D4,Rates!A5:A8,Rates!C5:C8)','Sales!C5:C16; D4; Sales!E5:E16; Rates!A5:A8; Rates!C5:C8; XLOOKUP output  >  Rates!C5','$#,##0','SUMIF times XLOOKUP: units sold times the price.'),
   @('Combined','=SUMIFS(Sales!G5:G16,Sales!C5:C16,D4,Sales!B5:B16,D5)-SUMIFS(Sales!E5:E16,Sales!C5:C16,D4,Sales!B5:B16,D5)*VLOOKUP(D4,Rates!A5:C8,2,FALSE)','Sales!G5:G16; Sales!C5:C16; D4; Sales!B5:B16; D5; Sales!E5:E16; Rates!A5:C8; VLOOKUP output  >  Rates!B5','$#,##0','Profit: sales minus units times cost.'),
   @('Combined','=XLOOKUP(D4,Rates!A5:A8,Rates!C5:C8)-XLOOKUP(D4,Rates!A5:A8,Rates!B5:B8)','D4; Rates!A5:A8; Rates!C5:C8; Rates!B5:B8; XLOOKUP output  >  Rates!C5; XLOOKUP output  >  Rates!B5','$#,##0','Each XLOOKUP has its own box and output.'),
   @('Combined','=XLOOKUP(XLOOKUP(MAX(Sales!G5:G16),Sales!G5:G16,Sales!C5:C16),Rates!A5:A8,Rates!C5:C8)','Sales!G5:G16; Sales!C5:C16; Rates!A5:A8; Rates!C5:C8; XLOOKUP output  >  Rates!C5; XLOOKUP output  >  Sales!C16','$#,##0','A lookup inside a lookup: the product with the biggest sale, then its price.'),
   @('Combined','=XLOOKUP(1,(Sales!B5:B16=D5)*(Sales!C5:C16="Lamp"),Sales!E5:E16)','Sales!B5:B16; D5; Sales!C5:C16; Sales!E5:E16; XLOOKUP output  >  Sales!E11','#,##0','Lookup with two conditions: East and Lamp.'),
   @('Combined','=IFERROR(VLOOKUP("Sofa",Rates!A5:C8,3,FALSE),INDEX(Rates!C5:C8,MATCH(D4,Rates!A5:A8,0)))','Rates!A5:C8; Rates!C5:C8; D4; Rates!A5:A8; INDEX output  >  Rates!C5','$#,##0','The VLOOKUP finds nothing on purpose, so only INDEX has an output.'),
   @('Combined','=SUM(XLOOKUP("Q1",Rates!E4:H4,Rates!E5:H5):XLOOKUP("Q3",Rates!E4:H4,Rates!E5:H5))','Rates!E4:H4; Rates!E5:H5; XLOOKUP output  >  Rates!E5; XLOOKUP output  >  Rates!G5','0.0%','Adds everything from Q1 to Q3. The outputs are the first and last cell.'),
   @('Combined','=SUM(XLOOKUP(D4,Rates!A5:A8,Rates!B5:C8))','D4; Rates!A5:A8; Rates!B5:C8; XLOOKUP output  >  Rates!B5:C5','$#,##0','One lookup that returns two cells.'),
   @('Combined','=LET(units,SUMIFS(Sales!E5:E16,Sales!C5:C16,D4),price,XLOOKUP(D4,Rates!A5:A8,Rates!C5:C8),units*price*(1-TaxRate))','Sales!E5:E16; Sales!C5:C16; D4; Rates!A5:A8; Rates!C5:C8; TaxRate  >  Rates!B11; XLOOKUP output  >  Rates!C5','$#,##0','LET with SUMIFS, XLOOKUP and a named cell.'),
   @('Combined','=LET(item,D4,XLOOKUP(item,Rates!A5:A8,Rates!C5:C8))','D4; Rates!A5:A8; Rates!C5:C8','$#,##0','Known limit: no output when XLOOKUP uses a name made by LET.'),
   @('Combined','=TEXTJOIN(", ",TRUE,UNIQUE(FILTER(Sales!D5:D16,Sales!C5:C16=XLOOKUP(110,Rates!C5:C8,Rates!A5:A8))))','Sales!D5:D16; Sales!C5:C16; Rates!C5:C8; Rates!A5:A8; XLOOKUP output  >  Rates!A6','@','Who sold the product that costs $110.'),
   @('Combined','=SUMPRODUCT((Sales!C5:C16=INDEX(Rates!A5:A8,D6))*Sales!G5:G16)','Sales!C5:C16; Rates!A5:A8; D6; Sales!G5:G16; INDEX output  >  Rates!A7','$#,##0','SUMPRODUCT with INDEX.'),
   @('Used parts','=IF(D5="East",SUMIF(Sales!C5:C16,XLOOKUP(110,Rates!C5:C8,Rates!A5:A8),Sales!G5:G16),Rates!C6)','D5; Sales!C5:C16; Rates!C5:C8; Rates!A5:A8; Sales!G5:G16; XLOOKUP output  >  Rates!A6; Rates!C6','$#,##0','The example from the design. Change the region in D5 to West: the other branch is then used.'),
   @('Used parts','=IF(D7>2000,VLOOKUP(D4,Rates!A5:C8,3,FALSE),SUMIF(Sales!B5:B16,D5,Sales!G5:G16))','D7; D4; Rates!A5:C8; Sales!B5:B16; D5; Sales!G5:G16','$#,##0','The VLOOKUP is grey, because the test is FALSE.'),
   @('Used parts','=IF(D7>2000,Rates!C5,IF(D6=3,Rates!C6,Rates!C7))','D7; Rates!C5; D6; Rates!C6; Rates!C7','$#,##0','An IF inside an IF.'),
   @('Used parts','=SWITCH(D5,"West",Jan!B2,"East",Feb!B2,Mar!B2)','D5; Jan!B2; Feb!B2; Mar!B2','$#,##0','Only the result that was used is not grey.'),
   @('Used parts','=SUMIF(Sales!B:B,"North",Sales!G:G)','Sales!B:B; Sales!G:G','$#,##0','Whole columns: Rows added still shows only the matching rows.'),
   @('Used parts','=COUNTIFS(Sales!B5:B16,"South",Sales!E5:E16,">5")','Sales!B5:B16; Sales!E5:E16','#,##0','Nothing matches, and the list says so.'),
   @('Combined',"=SUMIF(Sales!B5:B16,D5,Sales!G5:G16)*XLOOKUP(""USD"",${x}A5:A7,${x}B5:B7)","Sales!B5:B16; D5; Sales!G5:G16; ${xe}A5:A7; ${xe}B5:B7; XLOOKUP output  >  ${xe}B5",'#,##0','SUMIF with a lookup in another workbook. The output line shows only while that file is open.')
  )
  Title $T 'FormulaJump test workbook' 'Double-click each cell in the yellow column. Check that the list matches "What you should see". Move through it to see each link light up, go to one, then click Return.'
  Put $T 'C4' @(@('Product to look up','Desk'),@('Region','East'),@('Number of rows','3'),@('Amount','1250.5')); $T.Range('D4:D7').Font.Color=$blue; $T.Range('D7').NumberFormat='#,##0.00'; $T.Range('C4:C7').HorizontalAlignment=-4152
  $T.Range('A3').Value2='The list also shows each value or number of cells. Choose Pass or Fail in column F. All numbers here are made up.'; $T.Range('A3').Font.Color=0x595959
  $T.Range('E4').Value2='< Inputs used by the formulas'; $T.Range('E4').Font.Color=0x595959
  Put $T 'A9' @(,@('#','Group','Formula','Double-click here','What you should see','Your result','Notes')); Head $T.Range('A9:G9')
  $n=10; foreach($i in $L){ $T.Cells.Item($n,1).Formula2="$($n-9)"; $T.Cells.Item($n,2).Value2=$i[0]; $T.Cells.Item($n,4).NumberFormat=$(if($i[3] -eq '@'){'General'}else{$i[3]}); $T.Cells.Item($n,4).Formula2=$i[1]; $T.Cells.Item($n,3).Formula2="=FORMULATEXT(D$n)"
    $T.Cells.Item($n,7).Value2=$i[4]; $n++ }
  $last=$n-1; $body=$T.Range("A10:G$last"); $body.WrapText=$true; $body.VerticalAlignment=-4160; $body.Borders.Item(12).Color=0xD9D9D9; $body.Borders.Item(9).Color=0xD9D9D9
  $T.Range("D10:D$last").Interior.Color=0xCCF2FF; $T.Range("D10:D$last").HorizontalAlignment=-4152; $T.Range("C10:C$last").Font.Name='Consolas'; $T.Range("E10:E$last").IndentLevel=1; $T.Range("A9:A$last").HorizontalAlignment=-4108
  $w=5,15,52,20,44,12,46; for($i=0;$i -lt 7;$i++){ $T.Columns.Item($i+1).ColumnWidth=$w[$i] }; [void]$T.Range("A10:A$last").EntireRow.AutoFit(); for($i=10;$i -le $last;$i++){ $T.Rows.Item($i).RowHeight=[Math]::Min(409,$T.Rows.Item($i).RowHeight+8) }   # or the last line is cut off when zoomed out
  $dv=$T.Range("F10:F$last"); [void]$dv.Validation.Add(3,1,1,'Pass,Fail'); $dv.HorizontalAlignment=-4108
  $fc=$dv.FormatConditions.Add(1,3,'="Pass"'); $fc.Interior.Color=0xCEEFC6; $fc=$dv.FormatConditions.Add(1,3,'="Fail"'); $fc.Interior.Color=0xCEC7FF
  $T.Range('F4').Value2='Passed'; $T.Range('G4').Formula2="=COUNTIF(F10:F$last,""Pass"")&"" of ""&COUNTA(D10:D$last)"; $T.Range('F5').Value2='Failed'; $T.Range('G5').Formula2="=COUNTIF(F10:F$last,""Fail"")"; $T.Range('F4:F5').Font.Bold=$true; $T.Range('G5').HorizontalAlignment=-4131
  # spill tests
  $p=$ws['Spill tests']; Title $p 'Spill tests' 'These formulas fill several cells. Double-click the yellow cell at the top of each list.'
  $S=@(
   @('A','FILTER',"=FILTER(Sales!C5:C16,Sales!B5:B16=Tests!D5)",'Sales!C5:C16; Sales!B5:B16; Tests!D5'),
   @('B','SORT + UNIQUE','=SORT(UNIQUE(Sales!D5:D16))','Sales!D5:D16'),
   @('C','SORTBY','=SORTBY(Sales!C5:C16,Sales!G5:G16,-1)','Sales!C5:C16; Sales!G5:G16'),
   @('D','SEQUENCE','=SEQUENCE(Tests!D6)*Rates!B5','Tests!D6; Rates!B5'),
   @('E','Uses a spill range','=COUNTA(A7#)+Tests!D7','A7#  >  A7:A11; Tests!D7'),
   @('F','FILTER, two rules','=FILTER(Sales!G5:G16,(Sales!B5:B16=Tests!D5)*(Sales!E5:E16>5),"None")','Sales!G5:G16; Sales!B5:B16; Tests!D5; Sales!E5:E16'))
  foreach($i in $S){ $k=$i[0]; $p.Range("${k}4").Value2=$i[1]; $p.Range("${k}7").Formula2=$i[2]; $p.Range("${k}5").Formula2="=FORMULATEXT(${k}7)"; $p.Range("${k}6").Value2="Should list:`n"+$i[3].Replace('; ',"`n"); $p.Range("${k}7").Interior.Color=0xCCF2FF }
  Head $p.Range('A4:F4'); $p.Range('A:F').ColumnWidth=28; $p.Range('A5:F6').WrapText=$true; $p.Range('A5:F6').VerticalAlignment=-4160; $p.Range('A5:F5').Font.Name='Consolas'; $p.Range('A5:F6').Font.Color=0x595959; $p.Range('A7:F30').HorizontalAlignment=-4131; [void]$p.Range('A5:A6').EntireRow.AutoFit()
  # what the list shows, taken from the add-in once its links are checked against the expected ones
  Open-AddIn; $b.Activate(); $T.Activate(); $xl.CalculateFull()
  function Outline($cell){ $s=[string](FJ 'FJ_Test_Lines' $cell); if(-not $s){ return '(no list)' }
    $at=@(([string](FJ 'FJ_Test_Marks' $cell)) -split ' \| ' | ForEach-Object { $_ -replace ' \w+$','' } | Select-Object -Unique); if($at.Count -eq 1){ return "(no list, goes straight to $($at[0]))" }
    $o=New-Object Collections.ArrayList; $d=0
    foreach($p in [regex]::Split($s,'(?<= )(?=\{ )|(?<=\{ )| \| | (?=\})|(?<=\}) ')){ $q=$p.Trim(); if($q -eq '{'){ $d++ } elseif($q -eq '}'){ $d-- } elseif($q){ $grey=$q[0] -eq '-'; $q=$q.TrimStart('-')
      if($q -match '^(.*) = (.*)$'){ $q=$Matches[1]; $v=$Matches[2]; if($v -eq 'not used'){ $q+=', not used' } elseif($v -match ' of '){ $q+=" ($v)" } } elseif($q -match '^(\S+) \(gives .*\)$'){ $q=$Matches[1] }
      $q=($q -replace ' =$','').Replace(' x ',' '+[char]215+' ').Replace(' : ',' '+[char]247+' ')
      [void]$o.Add(('    '*$d)+$q) } }
    $x=(([string](FJ 'FJ_Test_Sum' $cell)) -split '\|\|')[-1].Trim(); if($x){ [void]$o.Add('Sum: '+$x.Replace(' x ',' '+[char]215+' ').Replace(' : ',' '+[char]247+' ')) }
    $o -join "`n" }
  for($i=10;$i -le $last;$i++){ $T.Cells.Item($i,5).Value2=Outline $T.Range("D$i") }
  [void]$T.Range("A10:A$last").EntireRow.AutoFit(); for($i=10;$i -le $last;$i++){ $T.Rows.Item($i).RowHeight=[Math]::Min(409,$T.Rows.Item($i).RowHeight+8) }
  $xl.Workbooks.Item('FormulaJump.xlam').Close($false)
  # view and print
  foreach($w in $b.Worksheets){ $w.Activate(); $xl.ActiveWindow.DisplayGridlines=$false }
  $T.Activate(); $xl.ActiveWindow.FreezePanes=$false; $xl.ActiveWindow.ScrollRow=1; $T.Range('A10').Select()|Out-Null; $xl.ActiveWindow.FreezePanes=$true; $T.Range('D10').Select()|Out-Null
  $T.PageSetup.Orientation=2; $T.PageSetup.Zoom=$false; $T.PageSetup.FitToPagesWide=1; $T.PageSetup.FitToPagesTall=$false
  $xl.CalculateFull(); $xl.DisplayAlerts=$false; if(Test-Path $main){ Remove-Item $main }; $b.SaveAs($main,51)      # running the add-in turns the question about replacing files on again
  # ----- run the add-in over every formula -----
  Open-AddIn; $b.Activate()
  $script:bad=0; $ok=0
  function Clean($s){ (([string]$s) -split ' \| ' | ForEach-Object { ($_ -replace '   =   .*$','') -replace '   \([\d,]+ cells\)$','' } | Where-Object { $_ -notmatch ' used  >  ' } | Sort-Object -Unique) -join '; ' }
  function Try1($cell,$want,$f){ $got=Clean ($xl.Run("'FormulaJump.xlam'!FJ_Test_List",$cell)); $txt=$cell.Text
    if($txt -match '^#'){ "ERROR VALUE $($cell.Address($false,$false)) $txt  $f"; $script:bad++ }
    $want=($want -split '; ' | Sort-Object -Unique) -join '; '
    if($got -ceq $want){ $script:good++ } else { $script:bad++; "FAIL $f`n   got  $got`n   want $want" } }
  $script:good=0; $n=10
  foreach($i in $L){ Try1 $T.Range("D$n") $i[2] $i[1]; $n++ }
  foreach($i in $S){ Try1 $p.Range("$($i[0])7") $i[3] $i[2] }
  "matched $script:good of $($L.Count+$S.Count), problems $script:bad"
  # jump to every link of every formula, with the source closed
  $xl.Workbooks.Item('FormulaJump Test Source.xlsx').Close($false)
  $jumps=0; $jbad=0
  $all=@(); for($q1=10;$q1 -le $last;$q1++){ $all+=,@($T,"D$q1") }; foreach($i in $S){ $all+=,@($p,"$($i[0])7") }
  foreach($e in $all){ $cell=$e[0].Range($e[1]); $b.Activate(); $e[0].Activate()
    $items=@(([string]$xl.Run("'FormulaJump.xlam'!FJ_Test_List",$cell)) -split ' \| ' | Where-Object {$_})
    for($i=1;$i -le $items.Count;$i++){ $b.Activate(); $e[0].Activate(); $at=$xl.Run("'FormulaJump.xlam'!FJ_Test_Go",$cell,$i); $jumps++
      $w=(($items[$i-1] -replace '   .*$','') -split '  >  ')[-1]; $w=$w -replace '^Jan:Mar!','Jan!'; if($items[$i-1] -match ' used  >  '){ $w=$w -replace ', \.\.\.$','' -replace ', ',','; if($at -like "*$w*"){ $at=$w } }
      if(-not $at.EndsWith($w.Substring([Math]::Max(0,$w.LastIndexOf(']')+1)))){ $jbad++; "JUMP $($e[1]) item $i landed $at, wanted $w" }
      $xl.Run("'FormulaJump.xlam'!FJ_Back")|Out-Null; $back=$xl.Run("'FormulaJump.xlam'!FJ_Test_Where"); if(-not $back.EndsWith("$($e[0].Name)!$($e[1])")){ $jbad++; "BACK landed $back" }
      foreach($o in @($xl.Workbooks)){ if($o.Name -like '*Source*'){ $o.Close($false) } } } }
  "jumps tried $jumps, problems $jbad"
  # pictures for a visual check
  $b.Activate(); $T.Activate(); $T.ExportAsFixedFormat(0,"$files\tests.pdf"); $p.PageSetup.Orientation=2; $p.PageSetup.Zoom=$false; $p.PageSetup.FitToPagesWide=1; $p.PageSetup.FitToPagesTall=1; $p.ExportAsFixedFormat(0,"$files\spill.pdf")
} catch { "ERROR: $($_.Exception.Message) line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard }
finally { Close-TestExcel }

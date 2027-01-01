# Argument names, the branch an IF used and the cells a SUMIF used.
. "$PSScriptRoot\common.ps1"
New-TestExcel 90
try {
  $b=$xl.Workbooks.Add(); $a=$b.Worksheets.Item(1); $a.Name='M'; $d=$b.Worksheets.Add([Type]::Missing,$a); $d.Name='D'
  $rows=@(@('East','Desk',10,1),@('West','Chair',20,2),@('East','Chair',30,3),@('North','Desk',40,4),@('east','Lamp',50,5),@('East','Desk',60,6),@('West','Desk',70,7),@('','Chair',80,8))
  for($i=0;$i -lt $rows.Count;$i++){ for($j=0;$j -lt 4;$j++){ if("$($rows[$i][$j])" -ne ''){ $d.Range("$('ABCD'[$j])$($i+2)").Formula2=[string]$rows[$i][$j] } } }
  $a.Range('A1').Formula2='East'; $a.Range('A2').Formula2='25'; $a.Range('A3').Formula2='=NA()'; $a.Range('A4').Formula2='2'
  [void]$b.Names.Add('Region','=D!$A$2:$A$9')
  Open-AddIn; $b.Activate(); $a.Activate(); $h=$a.Range('H1')
  function T($f){ $h.Formula2=$f; [string](FJ 'EX_Test' $h) }
  # argument names
  Check 'XLOOKUP names' (T '=XLOOKUP(A1,D!A2:A9,D!C2:C9)') 'XLOOKUP.lookup_value=A1 | XLOOKUP.lookup_array=D!A2:A9 | XLOOKUP.return_array=D!C2:C9'
  Check 'outside a function, repeated arguments' (T '=A1+SUM(A2,(A3,A4),B1)') '.=A1 | SUM.number1=A2 | SUM.number2=A3 | SUM.number2=A4 | SUM.number3=B1'
  Check 'text and brackets with commas' (T '=TEXTJOIN(",(",TRUE,A1,"a""),",A2)&INDEX({1,2;3,4},A4,1)') 'TEXTJOIN.text1=A1 | TEXTJOIN.text3=A2 | INDEX.row_num=A4'
  Check 'LET' (T '=LET(x,A1,y,A2,x&y&A4)') 'LET.name_value1=A1 | LET.name_value2=A2 | LET.calculation=A4'
  Check 'function without names' (T '=ERF(A2)+A4') 'ERF.=A2 | .=A4'
  # branches
  Check 'IF true' (T '=IF(A1="East",B1,B2)') 'IF.logical_test=A1 | IF.value_if_true=B1 | -IF.value_if_false=B2 | IF: test is TRUE'
  Check 'IF false, inner function skipped' (T '=IF(A2>30,SUMIF(D!A2:A9,A1,D!C2:C9),B2)') 'IF.logical_test=A2 | -SUMIF.range=D!A2:A9 | -SUMIF.criteria=A1 | -SUMIF.sum_range=D!C2:C9 | IF.value_if_false=B2 | IF: test is FALSE'
  Check 'IF in IF' (T '=IF(A2>30,B1,IF(AND(A2>20,A4=2),B2,B3))') 'IF.logical_test=A2 | -IF.value_if_true=B1 | AND.logical1=A2 | AND.logical2=A4 | IF.value_if_true=B2 | -IF.value_if_false=B3 | IF: test is FALSE | IF: test is TRUE'
  Check 'IF error' (T '=IF(A3>1,B1,B2)') 'IF.logical_test=A3 | -IF.value_if_true=B1 | -IF.value_if_false=B2 | IF: test gives an error'
  Check 'IF empty cell' (T '=IF(B9,B1,B2)') 'IF.logical_test=B9 | -IF.value_if_true=B1 | IF.value_if_false=B2 | IF: test is FALSE'
  Check 'IF list: no guess' (T '=SUM(IF(D!A2:A9="East",D!C2:C9,B2))') 'IF.logical_test=D!A2:A9 | IF.value_if_true=D!C2:C9 | IF.value_if_false=B2'
  Check 'IF with a LET name: no guess' (T '=LET(x,A2,IF(x>1,B1,B2))') 'LET.name_value1=A2 | IF.value_if_true=B1 | IF.value_if_false=B2'
  Check 'IF with ROW()' (T '=IF(ROW()=1,B1,B2)') 'IF.value_if_true=B1 | -IF.value_if_false=B2 | IF: test is TRUE'
  Check 'IF with a custom function: never run' (T '=IF(MyFunc(1),B1,B2)') 'IF.value_if_true=B1 | IF.value_if_false=B2'
  Check 'IFS' (T '=IFS(A2>30,B1,A2>20,B2,A2>10,B3)') 'IFS.logical_test1=A2 | -IFS.value_if_true1=B1 | IFS.logical_test2=A2 | IFS.value_if_true2=B2 | -IFS.logical_test3=A2 | -IFS.value_if_true3=B3 | IFS: test 2 is TRUE'
  Check 'CHOOSE' (T '=CHOOSE(A4,B1,B2,B3)') 'CHOOSE.index_num=A4 | -CHOOSE.value1=B1 | CHOOSE.value2=B2 | -CHOOSE.value3=B3 | CHOOSE: used value2'
  Check 'SWITCH' (T '=SWITCH(A1,"west",B1,"EAST",B2,B3)') 'SWITCH.expression=A1 | -SWITCH.result1=B1 | SWITCH.result2=B2 | -SWITCH.default=B3 | SWITCH: used result2'
  Check 'SWITCH default' (T '=SWITCH(A2,1,B1,2,B2,B3)') 'SWITCH.expression=A2 | -SWITCH.result1=B1 | -SWITCH.result2=B2 | SWITCH.default=B3 | SWITCH: used the default'
  Check 'IFERROR without error' (T '=IFERROR(A2/A4,B1)') 'IFERROR.value=A2 | IFERROR.value=A4 | -IFERROR.value_if_error=B1 | IFERROR: no error'
  Check 'IFERROR with error' (T '=IFERROR(A3,B1)') 'IFERROR.value=A3 | IFERROR.value_if_error=B1 | IFERROR: value gives an error'
  Check 'IFNA ignores other errors' (T '=IFNA(1/B9,B1)') 'IFNA.value=B9 | -IFNA.value_if_na=B1 | IFNA: no error'
  # cells a SUMIF used
  function Used($f){ (T $f) -replace '^.*\| (?=\S+ used )','' }
  Check 'SUMIF' (Used '=SUMIF(D!A2:A9,A1,D!C2:C9)') 'SUMIF used C2,C4,C6:C7 (4 of 8)'
  Check 'SUMIF whole columns' (Used '=SUMIF(D!A:A,"West",D!C:C)') 'SUMIF used C3,C8 (2 of 9)'
  Check 'SUMIF without sum_range' (Used '=SUMIF(D!C2:C9,">50")') 'SUMIF used C7:C9 (3 of 8)'
  Check 'SUMIF short sum_range' (Used '=SUMIF(D!A2:A9,"West",D!C2)') 'SUMIF used C3,C8 (2 of 8)'
  Check 'SUMIF wildcard, not equal' (Used '=SUMIF(D!A2:A9,"<>*st",D!C2:C9)') 'SUMIF used C5,C9 (2 of 8)'
  Check 'SUMIF nothing found' (Used '=SUMIF(D!A2:A9,"South",D!C2:C9)') 'SUMIF used nothing (0 of 8)'
  Check 'SUMIF named range' (Used '=SUMIF(Region,A1,D!C2:C9)') 'SUMIF used C2,C4,C6:C7 (4 of 8)'
  Check 'SUMIFS' (Used '=SUMIFS(D!C2:C9,D!A2:A9,A1,D!B2:B9,"Desk",D!C2:C9,">"&A2)') 'SUMIFS used C7 (1 of 8)'
  Check 'COUNTIFS' (Used '=COUNTIFS(D!A2:A9,A1,D!B2:B9,"Chair")') 'COUNTIFS used A4 (1 of 8)'
  Check 'AVERAGEIFS' (Used '=AVERAGEIFS(D!C2:C9,D!B2:B9,"Desk")') 'AVERAGEIFS used C2,C5,C7:C8 (4 of 8)'
  Check 'block of rows and columns' (Used '=SUMIF(D!C2:D9,">=60")') 'SUMIF used C7:C9 (3 of 16)'
  Check 'criterion from XLOOKUP' (Used '=SUMIF(D!A2:A9,XLOOKUP(20,D!C2:C9,D!A2:A9),D!C2:C9)') 'SUMIF used C3,C8 (2 of 8)'
  Check 'sizes that do not match' (T '=SUMIFS(D!C2:C9,D!A2:A8,A1)') 'SUMIFS.sum_range=D!C2:C9 | SUMIFS.criteria_range1=D!A2:A8 | SUMIFS.criteria1=A1'
  # the list as it is shown: a box for each function
  function Lines($f){ $h.Formula2=$f; [string](FJ 'FJ_Test_Lines' $h) }
  Check 'boxes' (Lines '=ROUND(A2*2,1)+A4') 'ROUND { number: A2 x 2 = 50 | num_digits: 1 = 1 } | A4 = 2'
  Check 'box in a box, output, rows added' (Lines '=SUMIF(D!A2:A9,XLOOKUP(20,D!C2:C9,D!A2:A9),D!C2:C9)') 'SUMIF { range: D!A2:A9 = 8 cells | XLOOKUP (gives SUMIF its criteria) { lookup_value: 20 = 20 | lookup_array: D!C2:C9 = 8 cells | return_array: D!A2:A9 = 8 cells | Output: D!A3 = West } | sum_range: D!C2:C9 = 8 cells | Rows added: D!C3, C8 = 2 of 8 }'
  Check 'branch that was not used' (Lines '=IF(A2>30,VLOOKUP(A1,D!A2:C9,3,0),A4)') 'IF (test is FALSE) { logical_test: A2 > 30 = FALSE | -VLOOKUP (not used) { -lookup_value: A1 = East | -table_array: D!A2:C9 = 24 cells | -col_index_num: 3 = 3 | -range_lookup: 0 = 0 } | value_if_false: A4 = 2 }'
  Check 'no match, a typed argument has a row, functions without links have no box' (Lines '=SUMIF(D!A2:A9,"South",D!C2:C9)+TODAY()') 'SUMIF (no cells match) { range: D!A2:A9 = 8 cells | criteria: "South" = South | sum_range: D!C2:C9 = 8 cells }'
  Check 'function with a typed argument and an output' (Lines '=INDIRECT("A2")') 'INDIRECT { ref_text: "A2" = A2 | Output: A2 = 25 }'
  Check 'names we do not know' (Lines '=ERF(A2)') 'ERF { argument 1: A2 = 25 }'
  # every part of the formula has a row: typed arguments, and a cell with what is typed next to it
  foreach($x in @('C1','46387'),@('C2','46204'),@('C3','46568'),@('C4','365')){ $a.Range($x[0]).Formula2=$x[1] }; $a.Range('C1:C3').NumberFormat='yyyy-mm-dd'
  Check 'typed arguments, and a cell with a typed part' (Lines '=IF($C4="","",C4-MAX(0,MIN(C3,$C$1+1)-MIN(C2,$C$1+1)))') 'IF (test is FALSE) { logical_test: C4 = "" = FALSE | -value_if_true: "" = not used | value_if_false: C4 = 365 | MAX (gives IF its value_if_false) { number1: 0 = 0 | MIN (gives MAX its number2) { number1: C3 = 2027-06-30 | number2: C1 + 1 = 2027-01-01 } | MIN (gives MAX its number2) { number1: C2 = 2026-07-01 | number2: C1 + 1 = 2027-01-01 } } }'
  Check 'the whole argument lights up' (FJ 'FJ_Test_Parts' $h) '$C4="" | C4 | C3 | $C$1+1 | C2 | $C$1+1'
  Check 'the links are the same as before' ((FJ 'FJ_Test_List' $h) -replace ' +',' ') 'C4 = 365 | C4 = 365 | C3 = 2027-06-30 | C1 = 2026-12-31 | C2 = 2026-07-01 | C1 = 2026-12-31'
  Check 'typed parts that Excel works out' (Lines '=MAX(A2,1+2,ABS(-7),25%,TRUE)') 'MAX { number1: A2 = 25 | number2: 1 + 2 = 3 | number3: ABS(-7) = 7 | number4: 25% = 25% | number5: TRUE = TRUE }'
  Check 'a date that is typed as a function' ((Lines '=MAX(A2,DATE(2026,12,31))') -replace 'number2: DATE\(2026,12,31\) = .*2026.* }','number2: a date }') 'MAX { number1: A2 = 25 | number2: a date }'
  Check 'two cells in one argument keep their own rows' (Lines '=ROUND(A2*A4,0)') 'ROUND { number: A2 = 25 | number: A4 = 2 | num_digits: 0 = 0 }'
  Check 'same cell twice in one argument' (Lines '=ROUND(A2*$A$2+1,0)') 'ROUND { number: A2 x A2 + 1 = 626 | num_digits: 0 = 0 }'
  Check 'an empty argument has no row' (Lines '=IF(A2>30,,A4)') 'IF (test is FALSE) { logical_test: A2 > 30 = FALSE | value_if_false: A4 = 2 }'
  Check 'an error that is caught' (Lines '=IFERROR(1/A20,"none")') 'IFERROR (value gives an error) { value: 1 : A20 = #DIV/0! | value_if_error: "none" = none }'
  Check 'an error that is not caught is left to the cell' (Lines '=MAX(A2,1/0)') 'MAX { number1: A2 = 25 | number2: 1 : 0 = #DIV/0! }'
  Check 'brackets stay with their cell' (Lines '=(A2+A4)*2') '(A2 = 25 | A4) = 2'
  Check 'a range is not worked out with what is typed' (Lines '=SUM(D!C2:C9*2,1)') 'SUM { number1: D!C2:C9 = 8 cells | number2: 1 = 1 }'
  Check 'a list has no result' (Lines '=SUM(A2,{1,2,3})') 'SUM { number1: A2 = 25 | number2: {1,2,3} =  }'
  Check 'a name made by LET is not worked out' (Lines '=LET(x,5,MAX(A2,x+1))') 'LET { name1: x =  | name_value1: 5 = 5 | MAX (gives LET its calculation) { number1: A2 = 25 | number2: x + 1 =  } }'
  $h.Formula2='=SUMIF(D!A2:A9,A1,D!C2:C9)'; Check 'jump to the rows added' (FJ 'FJ_Test_Go' $h 4) "[$($b.Name)]D!C2,C4,C6:C7"
  [void](FJ 'FJ_Back'); Check 'and back' (FJ 'FJ_Test_Where') "[$($b.Name)]M!H1"
  # against Excel's own answer
  $bad=0; $n=0; $cuts=0; $d.Range('H1:H400').Formula2='=CHOOSE(MOD(INT(ROW()*ROW()/7),5)+1,"a","b","c","A*","")'; $d.Range('I1:I400').Formula2='=IF(AND(ROW()>200,ROW()<320),5,MOD(ROW()*ROW()*31,40))'; $d.Range('J1:J400').Formula2='=MOD(ROW()*7919,1000)'; $d.Range('H390:J395').ClearContents() | Out-Null
  foreach($f in '=SUMIFS(D!J1:J400,D!H1:H400,"b",D!I1:I400,"<9")','=SUMIF(D!I1:I400,5,D!J1:J400)','=SUMIF(D!I1:I400,">36",D!J1:J400)','=SUMIF(D!H1:H400,"~A~*",D!I1:I400)','=SUMIFS(D!J1:J400,D!H1:H400,"",D!I1:I400,"<=3")','=SUMIF(D!I:I,39,D!J:J)','=SUMIF(D!I1:J400,"<4")','=SUMIFS(D!J1:J400,D!I1:I400,B9)','=SUMIF(D!I1:I400,B9,D!J1:J400)','=SUMIF(D!J1:J400,"<"&A2)'){
    $h.Formula2=$f; $got=FJ 'EX_Test_Sum' $h; $n++; if("$got" -eq 'cut'){ $cuts++; "      cut: $f" } elseif("$got" -ne "$($h.Value2)"){ $bad++; "      $f found $got, Excel says $($h.Value2)" } }
  Check "same total as Excel ($n formulas)" $bad 0
  Check 'nothing written' ((Read-Guard $guard) -join '; ') ''
  # speed on 200,000 rows
  $xl.Calculation=-4135; $d.Range('M1:M200000').Formula2='=MOD(ROW()*7919,1000)'; $d.Range('N1:N200000').Formula2='=ROW()'; $xl.Calculate()
  foreach($q in @('5 of 1,000 kinds','=SUMIF(D!M1:M200000,5,D!N1:N200000)'),@('whole columns','=SUMIF(D!M:M,5,D!N:N)'),@('one row','=SUMIF(D!N1:N200000,150001,D!M1:M200000)'),@('three conditions','=SUMIFS(D!N1:N200000,D!M1:M200000,5,D!N1:N200000,">100000",D!N1:N200000,"<150000")'),@('10 SUMIFs',('='+((1..10|%{"SUMIF(D!M1:M200000,$_,D!N1:N200000)"}) -join '+')))){
    $h.Formula2=$q[1]; $best=1e9; $o=''; foreach($i in 1..3){ $w=[Diagnostics.Stopwatch]::StartNew(); $o=[string](FJ 'EX_Test' $h); $best=[Math]::Min($best,$w.Elapsed.TotalMilliseconds) }
    "      {0,-20} {1,6:n0} ms   {2}" -f $q[0],$best,(($o -split ' used ')[-1] -replace '^.*(\(.*\))$','$1'); Check "$($q[0]) quick enough" ($best -lt 350) $true }
} catch { $script:fail++; "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard }
finally { Close-TestExcel }
Summary 'explaining formulas'
if($fail){ exit 1 }

# Links that go wrong: deleted sheets, hidden cells, closed files, files with the same name. And the text in the formula bar.
. "$PSScriptRoot\common.ps1"
$tmp="$files\links"; if(Test-Path $tmp){ Remove-Item "$tmp\*.xlsx" } else { [void](New-Item -ItemType Directory $tmp) }
New-TestExcel 58
try {
  $s=$xl.Workbooks.Add(); $s.SaveAs("$tmp\Blank.xlsx",51); $s.Close($false)
  $s=$xl.Workbooks.Add(); $w=$s.Worksheets.Item(1); $w.Name='S'
  $w.Range('A1').Formula2='Loan'; $w.Range('B1').Formula2='Amt'; $w.Range('A2').Formula2='x'; $w.Range('B2').Formula2='10'; $w.Range('A3').Formula2='y'; $w.Range('B3').Formula2='20'
  $lo=$w.ListObjects.Add(1,$w.Range('A1:B3'),$null,1); $lo.Name='SrcT'; [void]$s.Names.Add('Grow','=OFFSET(S!$B$1,1,0,COUNT(S!$B:$B),1)'); $s.SaveAs("$tmp\Src.xlsx",51)
  $m=$xl.Workbooks.Add(); $a=$m.Worksheets.Item(1); $a.Name='M'; $d=$m.Worksheets.Add([Type]::Missing,$a); $d.Name='Gone'; [void]$m.Names.Add('Lost','=Gone!$A$1')
  1..8 | ForEach-Object { $a.Range("A$_").Formula2="$_" }
  $a.Range('E1').Formula2='T'; $a.Range('F1').Formula2='U'; $a.Range('E2').Formula2='1'; $a.Range('F2').Formula2='2'; $lo=$a.ListObjects.Add(1,$a.Range('E1:F2'),$null,1); $lo.Name='Tb'
  $f=@('=SUM(Gone!A1:A5)+A2','=Gone!A1*2','=Lost+A2','=SUM(Tb[U])+A2','=IF(Gone!A1>1,A1,A2)','=SUM(Src.xlsx!SrcT[Amt])+A1','=SUM(Src.xlsx!Grow)+A1','=A1+A3','=SUM(Gone!A1:INDEX(A1:A8,3))','=SUM(A1:A2)+A5+A6')
  for($i=0;$i -lt $f.Count;$i++){ $a.Range("H$($i+1)").Formula2=$f[$i] }
  $d.Delete(); $a.Range('F1:F2').Delete(-4159) | Out-Null
  $m.SaveAs("$tmp\Model.xlsx",51); Open-AddIn; $m.Activate(); $a.Activate()
  function Cell-H($n){ foreach($c in 'H','G'){ if($a.Range("$c$n").HasFormula){ return $a.Range("$c$n") } } }      # deleting a column moves the formulas
  function Lines($r){ [string](FJ 'FJ_Test_Lines' $r) }
  function Said { Start-Sleep -Milliseconds 250; $t=(Read-Guard $guard) -join ' '; if(Test-Path $guard.Log){ Clear-Content $guard.Log }; $t }

  # what was deleted
  Check 'deleted sheet: no cell of this sheet' (Lines (Cell-H 1)) 'SUM { number1: #REF!A1:A5 = broken link } | A2 = 2'
  Check 'only a broken link' (Lines (Cell-H 2)) '#REF!A1 = broken link'
  Check 'name of a deleted cell' (Lines (Cell-H 3)) 'Lost = broken link | A2 = 2'
  Check 'deleted table column' (Lines (Cell-H 4)) 'SUM { number1: #REF! = broken link } | A2 = 2'
  Check 'broken test in an IF' (Lines (Cell-H 5)) 'IF (test gives an error) { logical_test: #REF!A1 = broken link | -value_if_true: A1 = not used | -value_if_false: A2 = not used }'
  Check 'broken start of a range' ((Lines (Cell-H 9)) -replace ' \| INDEX.*$','') 'SUM { number1: #REF!A1 = broken link'
  Check 'the broken part is highlighted' (FJ 'FJ_Test_Parts' (Cell-H 1)) '#REF!A1:A5 | A2'
  $at="[Model.xlsx]M!$((Cell-H 1).Address($false,$false))"; Check 'choosing it goes nowhere' (FJ 'FJ_Test_Go' (Cell-H 1) 1) $at; Check 'and says why' ((Said) -match 'broken link.*deleted') $true

  # hidden cells
  $a.Rows.Item(3).Hidden=$true; Check 'hidden row: still goes there' (FJ 'FJ_Test_Go' (Cell-H 8) 2) '[Model.xlsx]M!A3'; Check 'and says it is hidden' ((Said) -match 'A3.*hidden or filtered') $true
  Check 'a cell that shows: no message' "$(FJ 'FJ_Test_Go' (Cell-H 8) 1) $(Said)" '[Model.xlsx]M!A1 '
  $a.Rows.Item(1).Hidden=$true; Check 'range with one hidden row: no message' "$(FJ 'FJ_Test_Go' (Cell-H 10) 1) $(Said)" '[Model.xlsx]M!A1:A2 '
  $a.Rows.Item('1:3').Hidden=$false; $a.Columns.Item(1).Hidden=$true; [void](FJ 'FJ_Test_Go' (Cell-H 8) 1); Check 'hidden column' ((Said) -match 'hidden or filtered') $true; $a.Columns.Item(1).Hidden=$false

  # closed files
  $s.Close($false); $r6=(Cell-H 6); $r7=(Cell-H 7)
  Check 'table in a closed file' (FJ 'FJ_Test_Go' $r6 1) '[Src.xlsx]S!B2:B3'; $o=$xl.Workbooks.Item('Src.xlsx'); Check 'opens normally, unchanged' "$($o.ReadOnly) $($o.Saved)" 'False True'
  [void](FJ 'FJ_Back'); Check 'and Return works' (FJ 'FJ_Test_Where') "[Model.xlsx]M!$($r6.Address($false,$false))"; $o.Close($false)
  Check 'name that works out its cells, closed file' (FJ 'FJ_Test_Go' $r7 1) '[Src.xlsx]S!B2:B3'; [void](FJ 'FJ_Back')
  $xl.Workbooks.Item('Src.xlsx').Close($false); Copy-Item "$tmp\Blank.xlsx" "$tmp\Src.xlsx"; $m.Activate()      # now a file without that table
  Check 'table that is gone: back where you were' (FJ 'FJ_Test_Go' $r6 1) "[Model.xlsx]M!$($r6.Address($false,$false))"; Check 'with a clear message' ((Said) -match 'no table or name with cells called') $true

  # files with the same name
  $sync='C:\Users\x\OneDrive|https://d.docs.live.net/123;C:\Users\x\Firm\TeamA - Documents|https://firm.example.com/sites/TeamA/Shared Documents/;C:\Users\x\Firm\TeamB - Reports|https://firm.example.com/sites/TeamB/Shared%20Documents'
  [void](FJ 'FJ_Test_Synced' $sync); function Same($p,$q){ FJ 'FJ_Test_SamePath' $p $q }
  Check 'personal OneDrive' (Same 'https://d.docs.live.net/123/Documents/My%20Apps/a.xlsx' 'C:\Users\x\OneDrive\Documents\My Apps\a.xlsx') 'same'
  Check 'the other way round' (Same 'C:\Users\x\OneDrive\Documents\My Apps\a.xlsx' 'https://d.docs.live.net/123/Documents/My Apps/a.xlsx') 'same'
  Check 'synced library' (Same 'https://firm.example.com/sites/TeamA/Shared Documents/Reports/a.xlsx' 'C:\Users\x\Firm\TeamA - Documents\Reports\a.xlsx') 'same'
  Check 'one synced folder of a library' (Same 'https://firm.example.com/sites/TeamB/Shared Documents/Reports/a.xlsx' 'C:\Users\x\Firm\TeamB - Reports\a.xlsx') 'same'
  Check 'two teams, same folder and file name: ask' (Same 'https://firm.example.com/sites/TeamB/Shared Documents/Reports/a.xlsx' 'C:\Users\x\Firm\TeamA - Documents\Reports\a.xlsx') 'unsure'
  Check 'deeper folder with the same name: ask' (Same 'https://firm.example.com/sites/TeamA/Shared Documents/Old/Reports/a.xlsx' 'C:\Users\x\Firm\TeamA - Documents\Reports\a.xlsx') 'unsure'
  Check 'other folder name' (Same 'https://d.docs.live.net/123/Documents/One/a.xlsx' 'C:\Work\Two\a.xlsx') 'different'
  Check 'two folders on this PC' (Same 'C:\one\a.xlsx' 'C:\two\a.xlsx') 'different'
  Check 'same path' (Same 'C:\One\a.xlsx' 'c:\one\A.xlsx') 'same'
  [void](FJ 'FJ_Test_Synced' ''); Check 'the real list can be read' (Same 'https://example.com/x/a.xlsx' 'C:\Work\y\a.xlsx') 'different'

  # the formula bar: French Excel, R1C1, array formulas
  function Bar($f,$shown,$piece,$dec=',',$boxed=$false){ $xl.Run("'FormulaJump.xlam'!BT_Test",$f,$shown,$boxed,$dec,$piece) }
  $en='=IF(ROUND(A1*1.5,2)>0.25,SUM(''My; Sheet''!B2:B9,{1,2;3,4}),"a,b")+IFERROR(C7,#N/A)'; $fr='=SI(ARRONDI(A1*1,5;2)>0,25;SOMME(''My; Sheet''!B2:B9;{1.2;3.4});"a,b")+SIERREUR(C7;#N/A)'
  Check 'French: first cell' (Bar $en $fr 'A1') 'A1'; Check 'French: other sheet' (Bar $en $fr "'My; Sheet'!B2:B9") "'My; Sheet'!B2:B9"; Check 'French: last cell' (Bar $en $fr 'C7') 'C7'
  Check 'French: a whole function' (Bar $en $fr 'ROUND(A1*1.5,2)') 'ARRONDI(A1*1,5;2)'
  Check 'French: table row' (Bar '=[@Amt]+Tb[[#This Row],[x]]' '=[@Amt]+Tb[[#Cette ligne];[x]]' 'Tb[[#This Row],[x]]') 'Tb[[#Cette ligne];[x]]'
  Check 'R1C1' (Bar '=ROUND(A1,2)+SUM($B:$B)+Model!C3' '=ROUND(R[-3]C[-7],2)+SUM(C2)+Model!R[-1]C[-5]' 'Model!C3' '.') 'Model!R[-1]C[-5]'
  Check 'R1C1: range to a function' (Bar '=SUM(A1:INDEX(A1:A8,3))' '=SUM(R[-4]C[-7]:INDEX(R[-4]C[-7]:R[3]C[-7],3))' 'A1' '.') 'R[-4]C[-7]'
  Check 'array formula' (Bar '=SUM(A1*B1)' '=SUM(A1*B1)' 'B1' '.' $true) 'B1'
  Check 'texts that do not match are left alone' (Bar '=A1+B1' '=A1' 'B1') "can't follow"
  $n=0; $bad=0; $xl.ReferenceStyle=-4150
  foreach($r in 1..10){ $c=Cell-H $r; if($c){ $n++; [void](FJ 'FJ_Test_List' $c); if((FJ 'BT_Text') -ne $c.Formula2R1C1Local){ $bad++ } } }; $xl.ReferenceStyle=1
  Check "R1C1: the bar's own text is followed ($n formulas)" $bad 0
  $a.Range('K1').FormulaArray='=SUM(A1:A3*A2:A4)'; [void](FJ 'FJ_Test_List' $a.Range('K1')); Check 'Ctrl+Shift+Enter formula' (FJ 'BT_Text') '{=SUM(A1:A3*A2:A4)}'
  $a.Range('L1').Formula2='=A1:A3*2'; [void](FJ 'FJ_Test_List' $a.Range('L1')); Check 'a formula that spills has no brackets' (FJ 'BT_Text') '=A1:A3*2'
  Check 'no other message boxes' (Said) ''
} catch { $script:fail++; "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard }
finally { try{ $xl.ReferenceStyle=1 }catch{}; Close-TestExcel }
Summary 'links that go wrong'
if($fail){ exit 1 }

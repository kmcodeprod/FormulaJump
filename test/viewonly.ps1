# RULE 1: FormulaJump must never change a workbook. Do not weaken this test.
. "$PSScriptRoot\common.ps1"
Add-Type -AssemblyName System.IO.Compression.FileSystem

# 1. The code may not contain anything that writes to a workbook.
$banned='\.(Value2?|Formula2?|FormulaR1C1|FormulaArray|FormulaLocal|NumberFormat|ColorIndex|Pattern|Hidden|ColumnWidth|RowHeight|Visible|RefersTo|Comment|Calculation|EnableEvents|Saved)\s*=(?!=)',
  '\.(Save|SaveAs|SaveCopyAs|ClearContents|ClearFormats|Clear|ClearComments|Delete|Insert|Paste|PasteSpecial|AutoFit|AutoFill|FillDown|FillRight|Merge|UnMerge|AddComment|AddShape|AddTextbox|Protect|Unprotect|Calculate|CalculateFull|Replace|Sort|Undo|UpdateLink|BreakLink|ChangeLink|FormatConditions|Shapes|SendKeys)\b','\bSendKeys\b','\.Interior\b','\bExecuteMso\b','\.Names\.Add','\.Worksheets\.Add','\.Sheets\.Add','\.Workbooks\.Add'
function Writes($file,$line){
  $code=($line -replace '"[^"]*"','""') -replace "'.*$",''
  if($file -like 'frm*' -and $code -match '^\s*(With\s+)?(probe|\.)'){ return $false }      # the add-in's own windows
  if($code -match '^\s*(If|ElseIf)\b[^=]*=[^=]*Then\s*$'){ return $false }                  # a comparison
  foreach($b in $banned){ if($code -match $b){ return $true } }; $false }
foreach($bad in 'rng.Value = 5','cell.Formula2 = "=A1"','rng.Interior.Color = vbYellow','ws.Visible = xlSheetVisible','wb.Save','rng.ClearContents','ActiveSheet.Shapes.AddShape 1,1,1,1,1','rng.FormatConditions.Add 1','Application.SendKeys "{F2}"','If x Then rng.Value2 = 1','wb.Names.Add "a", 1'){ Check "scanner catches: $bad" (Writes 'mod.bas' $bad) $true }
foreach($f in Get-ChildItem "$root\src"){ $n=0; foreach($line in Get-Content $f.FullName){ $n++; if(Writes $f.Name $line){ $script:fail++; "FAIL  $($f.Name):$n could write to a workbook: $($line.Trim())" } } }
$script:pass++
Check 'only one place opens a workbook: the link the user chose' @(Select-String -Path "$root\src\*" -Pattern 'Workbooks\.Open\w*\(').Count 1

# 2. Use every feature on a real workbook, then compare every part of the file before and after.
function HashOf($p){ $s=New-Object IO.FileStream($p,'Open','Read','ReadWrite'); try { [BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($s)) } finally { $s.Dispose() } }
function Parts($path){ $h=@{}; $z=[IO.Compression.ZipFile]::OpenRead($path); try { foreach($e in $z.Entries){ $r=New-Object IO.StreamReader($e.Open()); $x=$r.ReadToEnd(); $r.Close()
    if($e.FullName -like 'xl/worksheets/*.xml'){ $x=$x -replace '(?s)<sheetViews>.*?</sheetViews>','' -replace ' tabSelected="1"','' }        # which cell is selected
    if($e.FullName -eq 'xl/workbook.xml'){ $x=$x -replace '(?s)<bookViews>.*?</bookViews>','' -replace '(?s)<mc:AlternateContent.*?</mc:AlternateContent>','' -replace 'documentId="[^"]*"','' }
    if($e.FullName -notlike 'docProps/*'){ $h[$e.FullName]=$x } } } finally { $z.Dispose() }; $h }
$dir="$files\viewonly"; if(-not (Test-Path $dir)){ [void](New-Item -ItemType Directory $dir) }; Get-ChildItem $dir -File | Remove-Item
New-TestExcel 58
try {
  $s=$xl.Workbooks.Add(); $s.Worksheets.Item(1).Name='Src'; $s.Worksheets.Item(1).Range('A1').Formula2='7'; $s.SaveAs("$dir\src.xlsx",51)
  $b=$xl.Workbooks.Add(); $a=$b.Worksheets.Item(1); $a.Name='Main'; $d=$b.Worksheets.Add([Type]::Missing,$a); $d.Name='Data'; $h=$b.Worksheets.Add([Type]::Missing,$d); $h.Name='Secret'
  foreach($x in @('A1','k'),@('B1','v'),@('A2','a'),@('A3','b'),@('B2','10'),@('B3','20')){ $d.Range($x[0]).Formula2=$x[1] }
  $h.Range('A1').Formula2='99'; $a.Range('G30').Formula2='1250.5'; $a.Range('G30').Interior.Color=0x00FF00; $a.Range('G30').NumberFormat='0.000'
  $a.Range('A1').Formula2='=ROUND(G30*Data!$B$2,2)-2.04'; $a.Range('A2').Formula2='=VLOOKUP("b",Data!A1:B3,2,FALSE)+G30'; $a.Range('A3').Formula2='=SUM(OFFSET(Data!A1,1,1,2,1))+INDIRECT("Data!B3")'
  $a.Range('A4').Formula2='=FILTER(Data!B2:B3,Data!B2:B3>5)'; $a.Range('A9').Formula2='=IF(G30>1,SUMIF(Data!A1:A3,"b",Data!B1:B3),COUNTIFS(Data!A:A,"a"))'; $a.Range('A7').Formula2='=G30+Secret!A1'; $a.Range('A8').Formula2='=G30+[src.xlsx]Src!A1'
  $a.Range('B11').Formula2='4'; $a.Range('A11').Formula2='=G30+B11'; $g=$b.Worksheets.Add([Type]::Missing,$h); $g.Name='Gone'; $a.Range('A12').Formula2='=SUM(Gone!A1:A5)+G30'; $g.Delete(); $a.Rows.Item(11).Hidden=$true
  $a.Range('A6').Formula2='=Data!B2'; $h.Visible=0; $s.Close($false); $b.SaveAs("$dir\main.xlsx",51); $srcHash=(HashOf "$dir\src.xlsx"); $mainHash=(HashOf "$dir\main.xlsx")
  Open-AddIn; $b.Activate(); $xl.CalculateFull(); $b.Save(); $mainHash=(HashOf "$dir\main.xlsx")
  $b.SaveCopyAs("$dir\before.xlsx"); $modeBefore="$($xl.Calculation) $($xl.EnableEvents) $($xl.AutomationSecurity) $($xl.EditDirectlyInCell)"
  $jumps=0
  foreach($c in 'A1','A2','A3','A4','A9'){ $n=@(([string](FJ 'FJ_Test_List' $a.Range($c))) -split ' \| ').Count
    for($i=1;$i -le $n;$i++){ $b.Activate(); $a.Activate(); [void](FJ 'FJ_Test_List' $a.Range($c)); [void](FJ 'FJ_Preview' $i); [void](FJ 'FJ_Test_Go' $a.Range($c) $i); [void](FJ 'FJ_Back'); $jumps++ } }
  Check 'Excel sees no unsaved change after jumps' $b.Saved $true
  # hidden sheet: must stay hidden
  [void](FJ 'FJ_Test_Go' $a.Range('A7') 2); Check 'hidden sheet stays hidden' $h.Visible 0
  Check 'user is told about the hidden sheet' (((Read-Guard $guard) -join ' ') -match 'never changes your workbook') $true
  Check 'still no unsaved change' $b.Saved $true
  # hidden row: must stay hidden. broken link: nothing happens
  Check 'hidden row reached' (FJ 'FJ_Test_Go' $a.Range('A11') 2) '[main.xlsx]Main!B11'; Check 'hidden row stays hidden' $a.Rows.Item(11).Hidden $true
  Check 'broken link goes nowhere' (FJ 'FJ_Test_Go' $a.Range('A12') 1) '[main.xlsx]Main!A12'; Check 'no unsaved change after those' $b.Saved $true
  # the shortcut: straight to the only link, nothing on a cell without a formula
  $b.Activate(); $a.Activate(); [void]$a.Range('A6').Select(); [void](FJ 'FJ_Open'); Check 'shortcut goes to the only link' (FJ 'FJ_Test_Where') '[main.xlsx]Data!B2'; [void](FJ 'FJ_Open'); Check 'shortcut leaves a typed cell alone' "$(FJ 'FJ_Test_Where') $($d.Range('B2').Formula2)" '[main.xlsx]Data!B2 10'; Check 'no unsaved change after the shortcut' $b.Saved $true
  # closed source: opens as if by hand, nothing written to it
  $at=FJ 'FJ_Test_Go' $a.Range('A8') 2; Check 'closed source reached' $at '[src.xlsx]Src!A1'
  $o=$xl.Workbooks.Item('src.xlsx'); Check 'source can be edited by the user' $o.ReadOnly $false; Check 'source has no change' $o.Saved $true
  [void](FJ 'FJ_Back'); $o.Close($false)
  Check 'Excel settings as before' "$($xl.Calculation) $($xl.EnableEvents) $($xl.AutomationSecurity) $($xl.EditDirectlyInCell)" $modeBefore
  $b.SaveCopyAs("$dir\after.xlsx")
  Check 'source file on disk identical' (HashOf "$dir\src.xlsx") $srcHash
  Check 'main file on disk identical' (HashOf "$dir\main.xlsx") $mainHash
  $p1=Parts "$dir\before.xlsx"; $p2=Parts "$dir\after.xlsx"
  Check 'same parts in the file' (($p2.Keys|Sort-Object) -join ',') (($p1.Keys|Sort-Object) -join ',')
  foreach($k in $p1.Keys){ Check "unchanged: $k" ($p1[$k] -ceq $p2[$k]) $true }
  "jumps and previews made: $jumps, file parts compared: $($p1.Count)"
} catch { $script:fail++; "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard }
finally { Close-TestExcel }
Summary 'view-only'

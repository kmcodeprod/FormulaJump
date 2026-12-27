# Pictures of the list for a few formulas, to look at. Nothing is shown on the screen.
. "$PSScriptRoot\common.ps1"
New-TestExcel 55
try {
  $b=$xl.Workbooks.Add(); $a=$b.Worksheets.Item(1); $a.Name='Model'; $s=$b.Worksheets.Add([Type]::Missing,$a); $s.Name='Sales'; $r=$b.Worksheets.Add([Type]::Missing,$s); $r.Name='Rates'
  $m=$b.VBProject.VBComponents.Add(1); $m.CodeModule.AddFromString("Public Sub Pic(ByVal a As String, ByVal i As Long, ByVal tall As Long, ByVal f As String)`r`nSavePicture Application.Run(""'FormulaJump.xlam'!FJ_Test_Picture"", ThisWorkbook.Worksheets(1).Range(a), i, tall), f`r`nEnd Sub")
  $items='Desk','Chair','Lamp','Shelf'; $reg='East','West','North'
  for($i=5;$i -le 16;$i++){ $s.Range("B$i").Formula2=$reg[$i%3]; $s.Range("C$i").Formula2=$items[$i%4]; $s.Range("G$i").Formula2="$($i*110)" }
  for($i=5;$i -le 8;$i++){ $r.Range("A$i").Formula2=$items[$i-5]; $r.Range("C$i").Formula2="$(40+70*($i-5))"; $r.Range("C$i").NumberFormat='$#,##0' }
  $a.Range('D5').Formula2='East'; $a.Range('D4').Formula2='Chair'; $a.Range('D6').Formula2='12'
  $f=@('=XLOOKUP(D4,Rates!A5:A8,Rates!C5:C8)','=IF(D5="East",SUMIF(Sales!C5:C16,XLOOKUP(110,Rates!C5:C8,Rates!A5:A8),Sales!G5:G16),Rates!C6)',
    '=IF(D5="West",SUMIFS(Sales!G5:G16,Sales!B5:B16,D5,Sales!C5:C16,D4)*2,XLOOKUP(D4,Rates!A5:A8,Rates!C5:C8)*D6)+D6','=D4&D5','=ROUND(D6*Sales!$G$13,2)-2.04',('='+((5..16|%{"ROUND(Sales!G$_*D6,2)"}) -join '+')))
  for($i=0;$i -lt $f.Count;$i++){ $a.Range("H$($i+1)").Formula2=$f[$i] }
  Open-AddIn; $b.Activate(); $a.Activate()
  for($i=0;$i -lt $f.Count;$i++){ $c=$a.Range("H$($i+1)"); "$($f[$i])`n   $(FJ 'FJ_Test_Lines' $c)"
    $tall=if($i -eq 5){300}else{0}; $sel=@(2,3,4,1,2,9)[$i]; [void]$xl.Run("'$($b.Name)'!Pic","H$($i+1)",$sel,$tall,"$files\pic$i.bmp") }
  # one sheet with all of them
  $im=0..5|%{ [Drawing.Image]::FromFile("$files\pic$_.bmp") }; $w=($im[0..2]|%{$_.Width}|Measure -Max).Maximum; $w2=($im[3..5]|%{$_.Width}|Measure -Max).Maximum
  $h=[Math]::Max(($im[0..2]|%{$_.Height}|Measure -Sum).Sum,($im[3..5]|%{$_.Height}|Measure -Sum).Sum)+80; $o=New-Object Drawing.Bitmap ([int]($w+$w2+60)),([int]$h); $g=[Drawing.Graphics]::FromImage($o); $g.Clear('White')
  $y=20; foreach($k in 0..2){ $g.DrawImageUnscaled($im[$k],20,$y); $y+=$im[$k].Height+20 }; $y=20; foreach($k in 3..5){ $g.DrawImageUnscaled($im[$k],$w+40,$y); $y+=$im[$k].Height+20 }
  $o.Save("$files\pictures.png"); $g.Dispose(); $o.Dispose(); $im|%{$_.Dispose()}
  Read-Guard $guard
} catch { "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard } finally { Close-TestExcel }

# Real double-clicks, the list, the highlights, the Return button and Undo, with screenshots.
param([switch]$EditInCell)   # test with "Allow editing directly in cells" turned on
. "$PSScriptRoot\common.ps1"
[void][N]::SetProcessDpiAwarenessContext([IntPtr](-4))
if(-not (Wait-ForPause)){ 'NOT RUN: someone is using this PC. Try again when it is free.'; exit 2 }
$started=Get-Date; New-TestExcel 58; $was=$null
try {
  $was=$xl.EditDirectlyInCell; if($EditInCell){ $xl.EditDirectlyInCell=$true }
  $b=$xl.Workbooks.Add(); $a=$b.Worksheets.Item(1); $a.Name='Model'; $g=$b.Worksheets.Add([Type]::Missing,$a); $g.Name='Mortgage'
  $g.Range('A13').Formula2='Annual rate'; $g.Range('B13').Formula2='0.0525'; $g.Range('B13').NumberFormat='0.00%'
  $a.Range('B4').Formula2='Amount'; $a.Range('C4').Formula2='1250.5'; $a.Range('B6').Formula2='Interest'; $a.Range('C6').Formula2='=ROUND(C4*Mortgage!$B$13,2)-2.04'
  $a.Range('B7').Formula2='Long'; $a.Range('C7').Formula2='=IF(C4>1000,ROUND(C4*Mortgage!$B$13,2),0)+IF(C4>2000,ROUND(C4*Mortgage!$B$13,2),0)+SUMIFS(E4:E9,F4:F9,"East",E4:E9,">5")+IFERROR(VLOOKUP("b",E4:G9,3,FALSE),0)+IF(C4>1000,ROUND(C4*Mortgage!$B$13,2),0)+MAX(E4:E9)-MIN(E4:E9)'
  for($i=4;$i -le 9;$i++){ $a.Range("E$i").Formula2="$i"; $a.Range("F$i").Formula2='East'; $a.Range("G$i").Formula2="$($i*10)" }; $a.Range('E5').Formula2='b'
  Open-AddIn; $xl.Visible=$true; $xl.WindowState=-4143; $xl.Left=60; $xl.Top=60; $xl.Width=760; $xl.Height=430
  $b.Activate(); $a.Activate(); [void][N]::SetForegroundWindow([IntPtr]$xl.Hwnd); Start-Sleep -Milliseconds 600
  $top=[IntPtr]$xl.Hwnd
  . "$PSScriptRoot\ui-common.ps1"; Add-Type -AssemblyName System.Windows.Forms; function Screen-Bottom { [Windows.Forms.Screen]::FromHandle($top).WorkingArea.Bottom }
  [void](FJ 'OV_Test_Keep')
  $want=Px $a.Range('C4'); $under=Px $a.Range('C6'); $land=$null

  # something to undo: type 5 in B9
  [void]$a.Range('B9').Select(); $grid=[N]::Child($top,'EXCEL7'); [void][N]::PostMessage($grid,0x102,[IntPtr]0x35,[IntPtr]1); Start-Sleep -Milliseconds 300; [N]::Key($grid,13); Start-Sleep -Milliseconds 500
  $canUndo=$xl.CommandBars.GetEnabledMso('Undo'); Check 'typed a value to undo' "$($a.Range('B9').Value2) $canUndo" '5 True'

  Dbl 'C6'; Check 'list appears' (Wait { (Picker).Count -eq 1 }) $true
  Snap "$files\ui1.png"
  $r=[N]::Rect((Picker)[0]); Check 'list is under the cell' ([Math]::Abs($r.L-$under[0]) -le 3 -and [Math]::Abs($r.T-$under[3]) -le 4) $true
  $m=Marks; Check 'formula view and cell highlight shown' $m.Count 3
  $ok=$false; foreach($x in $m){ $q=[N]::Rect($x); if([Math]::Abs($q.L-$want[0]) -le 3 -and [Math]::Abs($q.T-$want[1]) -le 3 -and [Math]::Abs($q.Rt-$want[2]) -le 4 -and [Math]::Abs($q.B-$want[3]) -le 4){ $ok=$true } }
  Check 'highlight sits on C4' $ok $true
  Key 27; Finish-Snap; Check 'Windows rounds the corners' (FJ 'PN_Test_Corners') 1; Dbl 'C6'; Check 'list opens a second time' (Wait { (Picker).Count -eq 1 }) $true
  [N]::Move([N]::Child((Picker)[0],'F3 Server'),$r.L+60,[int]($r.T+89*[N]::GetDpiForWindow($top)/96)); Start-Sleep -Milliseconds 400   # line 2 is under the sign between the two cells
  Check 'mouse over line 2: only the formula view' (Marks).Count 1
  Snap "$files\ui2.png"
  Key 13; Finish-Snap
  Check 'went to Mortgage B13' (FJ 'FJ_Test_Where') "[$($b.Name)]Mortgage!B13"
  Check 'highlights gone' (Marks).Count 0
  Check 'Return button appears' (Wait { (Ret).Count -eq 1 }) $true
  [N]::Screen($top,"$files\ui3.png",620)
  $q=Px $g.Range('B13'); $r=[N]::Rect((Ret)[0]); Check 'Return is under the cell' ([Math]::Abs($r.L-$q[0]) -le 3 -and [Math]::Abs($r.T-$q[3]) -le 6) $true
  [N]::Click([N]::Child((Ret)[0],'F3 Server'),$r.L+40,[int](($r.T+$r.B)/2)); Check 'the list opens again' (Wait { (Picker).Count -eq 1 }) $true; Key 27
  Check 'Return goes back' (FJ 'FJ_Test_Where') "[$($b.Name)]Model!C6"; Check 'Return button gone' (Ret).Count 0
  Check 'Undo still works' $xl.CommandBars.GetEnabledMso('Undo') $true; $xl.Undo(); Check 'undo removed the typed value' "$($a.Range('B9').Value2)" ''

  Dbl 'C7'; Check 'list for the long formula' (Wait { (Picker).Count -eq 1 }) $true; $q=[N]::Rect((Picker)[0]); Check 'a long list stays on the screen' ($q.T -ge 0 -and $q.B -le (Screen-Bottom)) $true; Key 35; Key 36; Key 40; Key 40; Key 40; Snap "$files\ui4.png"
  $bar=[N]::Rect([N]::Child($top,'EXCEL<')); $in=@(Marks | Where-Object { $q=[N]::Rect($_); $q.T -ge $bar.T -and $q.B -le $bar.B -and $q.L -ge $bar.L -and $q.Rt -le $bar.Rt }).Count
  Check 'formula highlight stays inside the formula bar' $in 1
  Key 27; Finish-Snap; Check 'Esc closes and stays' "$((Picker).Count) $((Marks).Count) $(FJ 'FJ_Test_Where')" "0 0 [$($b.Name)]Model!C7"
  Dbl 'C6'; [void](Wait { (Picker).Count -eq 1 }); Key 49; Check 'number key jumps' (FJ 'FJ_Test_Where') "[$($b.Name)]Model!C4"
  [void](Wait { (Ret).Count -eq 1 }); [void]$a.Range('E8').Select(); Start-Sleep -Milliseconds 200; Check 'Return hides when you move on' (Ret).Count 0
  # zoomed, with frozen panes, and a multi-cell range
  [void]$a.Range('B4').Select(); $xl.ActiveWindow.FreezePanes=$true; $xl.ActiveWindow.Zoom=130; $xl.ScreenUpdating=$true; Start-Sleep -Milliseconds 2500
  [N]::Screen($top,"$files\ui6.png",620); Dbl 'C7'; [void](Wait { (Picker).Count -eq 1 }); 1..6 | ForEach-Object { Key 40 }; Start-Sleep -Milliseconds 800; Snap "$files\ui5.png"
  $marks=@(Marks | ForEach-Object { $q=[N]::Rect($_); ,@($q.L,$q.T,$q.Rt,$q.B) }); Key 27
  $want=Px $a.Range('E4:E9'); $ok=@($marks | Where-Object { [Math]::Abs($_[0]-$want[0]) -le 3 -and [Math]::Abs($_[1]-$want[1]) -le 3 -and [Math]::Abs($_[2]-$want[2]) -le 4 -and [Math]::Abs($_[3]-$want[3]) -le 4 }).Count
  Check 'highlight fits E4:E9 at 130% with frozen panes' $ok 2
  $xl.ActiveWindow.Zoom=100; $xl.ActiveWindow.FreezePanes=$false
  Check 'no message boxes' ((Read-Guard $guard) -join '; ') ''
} catch { $script:fail++; "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard }
finally { $quiet=[N]::IdleSeconds(); $ran=((Get-Date)-$started).TotalSeconds   # the test's own clicks don't count as input
  if($quiet -lt $ran){ "NOTE  the mouse or keyboard was really used {0:n0} s before the end of this {1:n0} s test, which can close the list" -f $quiet,$ran }
  if($null -ne $was){ try { $xl.EditDirectlyInCell=$was } catch {} }; Close-TestExcel }
Summary "on screen (edit in cell: $EditInCell)"

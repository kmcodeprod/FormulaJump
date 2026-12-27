# On-screen test of moving between links: Return, the list opening again, Back, frozen rows, and the FormulaJump tab's choices.
param([double]$ScreenLeft=60)   # where Excel opens, in points; a negative number is a screen on the left
. "$PSScriptRoot\common.ps1"
[void][N]::SetProcessDpiAwarenessContext([IntPtr](-4))
if(-not (Wait-ForPause)){ 'NOT RUN: someone is using this PC. Try again when it is free.'; exit 2 }
$key='HKCU:\Software\VB and VBA Program Settings\FormulaJump\Options'; function Choices { if(Test-Path $key){ $k=Get-Item $key; ($k.Property | Sort-Object | ForEach-Object { "$_=$($k.GetValue($_))" }) -join ',' } else { 'none' } }
$choices=Choices; $started=Get-Date; New-TestExcel 58
try {
  $b=$xl.Workbooks.Add(); $a=$b.Worksheets.Item(1); $a.Name='Tests'; $s=$b.Worksheets.Add([Type]::Missing,$a); $s.Name='Sales'
  $a.Range('D4').Formula2='5'; $a.Range('D5').Formula2='East'; $a.Range('D6').Formula2='=D4+D7'; $a.Range('D7').Formula2='3'; $a.Range('A9').Formula2='Header'
  $a.Range('D24').Formula2='=SUMIFS(Sales!E5:E16,Sales!B5:B16,D5)+D4'; $a.Range('D27').Formula2='=D4*D6'; $a.Range('D29').Formula2='=D7'; $a.Range('D22').Formula2='=SUMIF(Sales!H5:H16,"yes",Sales!E5:E16)'
  for($i=5;$i -le 16;$i++){ $s.Range("B$i").Formula2='East'; $s.Range("E$i").Formula2="$i"; $s.Range("H$i").Formula2=$(if($i -in 6,9,13){'yes'}else{'no'}) }
  Open-AddIn; $xl.Visible=$true; $xl.WindowState=-4143; $xl.Left=$ScreenLeft; $xl.Top=60; $xl.Width=760; $xl.Height=560
  $b.Activate(); $a.Activate(); [void]$a.Range('A10').Select(); $xl.ActiveWindow.FreezePanes=$true; $xl.ActiveWindow.ScrollRow=20
  [void][N]::SetForegroundWindow([IntPtr]$xl.Hwnd); Start-Sleep -Milliseconds 700; $top=[IntPtr]$xl.Hwnd
  . "$PSScriptRoot\ui-common.ps1"
  $at="[$($b.Name)]Tests!"; function High($rows,$boxes,$signs,$sums){ (33+22*$rows+34*$boxes+23*$signs+34*$sums)*[N]::GetDpiForWindow($top)/96 }; function Near($a,$b){ [Math]::Abs($a-$b) -le 2 }
  function Open-List($cell){ Dbl $cell; $ok=Wait { (Picker).Count -eq 1 }; Check "list opens for $cell" $ok $true; if(-not $ok){ throw 'no list' } }

  Open-List 'D24'; $h4=Height (Picker)[0]; Check 'five lines in one box' (Near $h4 (High 5 1 1 1)) $true; Check 'list is under D24' (Under (Picker)[0] $a.Range('D24')) $true
  Key 51; Check 'line 3 goes to D5' (FJ 'FJ_Test_Where') "${at}D5"
  Check 'Return shows' (Wait { (Ret).Count -eq 1 }) $true; Check 'Return is under D5 in the frozen rows' (Under (Ret)[0] $a.Range('D5')) $true; [N]::Screen($top,"$files\r1.png",620)
  Click-Return; Check 'the list opens again' (Wait { (Picker).Count -eq 1 }) $true; Check 'same list, no Back line' (Height (Picker)[0]) $h4; Check 'under D24 again' (Under (Picker)[0] $a.Range('D24')) $true; [N]::Screen($top,"$files\r2.png",620)
  Key 13; Check 'the last choice was still marked' (FJ 'FJ_Test_Where') "${at}D5"
  [void](Wait { (Ret).Count -eq 1 }); Click-Return; [void](Wait { (Picker).Count -eq 1 }); Key 53; Check 'another link from the reopened list' (FJ 'FJ_Test_Where') "${at}D4"
  [void](Wait { (Ret).Count -eq 1 }); Click-Return; [void](Wait { (Picker).Count -eq 1 }); Key 27; Check 'Esc stays on D24' "$(FJ 'FJ_Test_Where') $((Ret).Count)" "${at}D24 0"

  Open-List 'D24'; Key 52; Check 'line 4 goes to the rows added' (FJ 'FJ_Test_Where') "[$($b.Name)]Sales!E5:E16"; [void](Wait { (Ret).Count -eq 1 }); Click-Return; Check 'and back to the list' (Wait { (Picker).Count -eq 1 }) $true; Key 27
  Open-List 'D22'; Key 51; Check 'three separate rows' (FJ 'FJ_Test_Where') "[$($b.Name)]Sales!E6,E9,E13"; [void](Wait { (Ret).Count -eq 1 }); Check 'Return is under the last row used' (Under (Ret)[0] $s.Range('E13')) $true; [N]::Screen($top,"$files\r4.png",620); Click-Return; [void](Wait { (Picker).Count -eq 1 }); Key 27
  # An unrelated cell after a jump that wasn't returned from: no Back, and Return leads to the new cell
  Open-List 'D24'; Key 49; Check 'went to Sales' (FJ 'FJ_Test_Where') "[$($b.Name)]Sales!E5:E16"; $a.Activate()
  Open-List 'D27'; Check 'unrelated cell has no Back line' (Near (Height (Picker)[0]) (High 2 0 0 1)) $true
  Key 50; Check 'went to D6' (FJ 'FJ_Test_Where') "${at}D6"
  # A chain: D27 > D6 > D7, and back step by step
  Open-List 'D6'; Check 'Back line after a real jump' (Near (Height (Picker)[0]) (High 3 0 0 1)) $true; [N]::Screen($top,"$files\r3.png",620)
  Key 50; Check 'went to D7' (FJ 'FJ_Test_Where') "${at}D7"; [void](Wait { (Ret).Count -eq 1 }); Click-Return
  Check 'back on D6 with its list' (Wait { (Picker).Count -eq 1 }) $true; Key 66; Check 'Back opens the list of D27' (Wait { (Picker).Count -eq 1 }) $true; Key 27; Check 'back on D27' (FJ 'FJ_Test_Where') "${at}D27"
  # One link only: straight there and straight back
  Dbl 'D29'; Check 'one link goes straight there' (Wait { (Ret).Count -eq 1 }) $true; Click-Return; Start-Sleep -Milliseconds 900; Check 'and back, with no list' "$(FJ 'FJ_Test_Where') $((Picker).Count)" "${at}D29 0"

  # Ctrl+Shift+J, really pressed
  function Press-It { [void][N]::SetForegroundWindow($top); Start-Sleep -Milliseconds 400; if(-not [N]::Shortcut($top,0x4A)){ throw 'Excel is not in front, so the shortcut was not pressed' } }
  [void]$a.Range('D24').Select(); Press-It; Check 'Ctrl+Shift+J opens the list' (Wait { (Picker).Count -eq 1 }) $true; Check 'under the selected cell' (Under (Picker)[0] $a.Range('D24')) $true; Key 53; Check 'and a link can be chosen' (FJ 'FJ_Test_Where') "${at}D4"; [void](Wait { (Ret).Count -eq 1 })
  $a.Activate(); [void]$a.Range('D27').Select(); $xl.ActiveWindow.ScrollRow=200; Press-It; Check 'a cell out of view comes into view' (Wait { (Picker).Count -eq 1 }) $true; Check 'list under it' (Under (Picker)[0] $a.Range('D27')) $true; Key 27; $xl.ActiveWindow.ScrollRow=20

  # The choices on the FormulaJump tab
  [void](FJ 'FJ_Choose' 'Reopen' $false); Open-List 'D24'; Key 53; [void](Wait { (Ret).Count -eq 1 }); Click-Return; Start-Sleep -Milliseconds 900; Check 'no list after Return when unticked' "$(FJ 'FJ_Test_Where') $((Picker).Count)" "${at}D24 0"
  [void](FJ 'FJ_Choose' 'Highlight' $false); Open-List 'D24'; Key 40; Key 40; Check 'no highlights when unticked' (Marks).Count 0; Key 27
  [void](FJ 'FJ_Choose' 'On' $false); Dbl 'D24'; Start-Sleep -Milliseconds 900; Check 'off: no list' (Picker).Count 0; Press-It; Start-Sleep -Milliseconds 900; Check 'off: no shortcut' (Picker).Count 0
  [void](FJ 'FJ_Choose' 'On' $true); $a.Activate(); Open-List 'D24'; Key 27
  Check 'your own choices are untouched' (Choices) $choices
  Check 'no message boxes' ((Read-Guard $guard) -join '; ') ''
} catch { $script:fail++; "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard }
finally { $quiet=[N]::IdleSeconds(); $ran=((Get-Date)-$started).TotalSeconds; if($quiet -lt $ran){ "NOTE  the mouse or keyboard was really used {0:n0} s before the end of this {1:n0} s test, which can close the list" -f $quiet,$ran }; Close-TestExcel }
Summary 'moving between links'

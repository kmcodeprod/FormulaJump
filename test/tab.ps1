# Clicks the buttons on the FormulaJump tab through Windows accessibility. Works off-screen, but each click takes
# the keyboard, so typing in another window could land in the test. It waits for a pause first and says if someone used the PC.
. "$PSScriptRoot\common.ps1"
[void][N]::SetProcessDpiAwarenessContext([IntPtr](-4))
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
if(-not (Wait-ForPause)){ 'NOT RUN: someone is using this PC. Try again when it is free.'; exit 2 }
$started=Get-Date; New-TestExcel 58
try {
  $b=$xl.Workbooks.Add(); $a=$b.Worksheets.Item(1); $a.Range('A1').Formula2='=B1+C1'
  Open-AddIn; $xl.WindowState=-4143; $xl.Visible=$true; $xl.Width=760; $xl.Height=400; $xl.Top=60; $xl.Left=-2500; $b.Activate(); Start-Sleep -Milliseconds 600
  for($i=0;$i -lt 40 -and -not (FJ 'FJ_Test_ShowTab');$i++){ Start-Sleep -Milliseconds 250 }; Start-Sleep -Milliseconds 900
  $win=[Windows.Automation.AutomationElement]::FromHandle([IntPtr]$xl.Hwnd)
  function Find($name){ $c=New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::NameProperty,$name); for($i=0;$i -lt 40;$i++){ $e=$win.FindFirst('Descendants',$c); if($e){return $e}; Start-Sleep -Milliseconds 200 }; throw "not on the tab: $name" }
  function Click-It($name){ $e=Find $name; $p=$null; if($e.TryGetCurrentPattern([Windows.Automation.TogglePattern]::Pattern,[ref]$p)){ $p.Toggle() } elseif($e.TryGetCurrentPattern([Windows.Automation.InvokePattern]::Pattern,[ref]$p)){ $p.Invoke() } else { throw "can't click: $name" }; Start-Sleep -Milliseconds 700 }
  Check 'starts on' (FJ 'FJ_Test_Choices') 'On=True Highlight=True Reopen=True listening=True'
  [N]::Screen([IntPtr]$xl.Hwnd,"$files\tab-on.png",330)
  Click-It 'FormulaJump is on'; Check 'click turns it off, and it stops listening' (FJ 'FJ_Test_Choices') 'On=False Highlight=True Reopen=True listening=False'
  [N]::Screen([IntPtr]$xl.Hwnd,"$files\tab-off.png",330)
  Click-It 'FormulaJump is off'; Check 'click turns it on again' (FJ 'FJ_Test_Choices') 'On=True Highlight=True Reopen=True listening=True'
  Click-It 'Highlight each link'; Click-It 'Show the list again after Return'; Check 'both options can be unticked' (FJ 'FJ_Test_Choices') 'On=True Highlight=False Reopen=False listening=True'
  # Windows accessibility does not report a ribbon label, so the version line itself is checked by eye in tab-on.png.
  Check 'the About group is there, with a version like 1.2.3' "$((Find 'About').Current.Name) $((FJ 'FJ_Test_Version') -match '^\d+\.\d+\.\d+$')" 'About True'
  Click-It 'Check for updates'; Check 'the button asks for the download page (a test opens no browser)' (FJ 'FJ_Test_Opened') 'https://github.com/kmcodeprod/FormulaJump/releases/latest'
  [N]::Screen([IntPtr]$xl.Hwnd,"$files\tab-about.png",330)
  Check 'workbook not changed by any of it' "$($a.Range('A1').Formula2) $($a.UsedRange.Address($false,$false))" '=B1+C1 A1'
  Check 'no message boxes' ((Read-Guard $guard) -join '; ') ''
} catch { $script:fail++; "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard } finally { $quiet=[N]::IdleSeconds(); $ran=((Get-Date)-$started).TotalSeconds; if($quiet -lt $ran){ "NOTE  the mouse or keyboard was really used {0:n0} s before the end of this {1:n0} s test, which can disturb it" -f $quiet,$ran }; Close-TestExcel }
Summary 'FormulaJump tab'

# Helpers for the on-screen tests. They use $xl, $a (the first sheet) and $top (the Excel window).
  # Screen position of a range, measured in the part of a frozen window that shows it
  function Px($r){ $w=$xl.ActiveWindow; $p=$w.ActivePane; for($k=1;$k -le $w.Panes.Count;$k++){ $v=$w.Panes.Item($k).VisibleRange; if($r.Row -ge $v.Row -and $r.Row -lt $v.Row+$v.Rows.Count -and $r.Column -ge $v.Column -and $r.Column -lt $v.Column+$v.Columns.Count){ $p=$w.Panes.Item($k); break } }; @([int]$p.PointsToScreenPixelsX($r.Left),[int]$p.PointsToScreenPixelsY($r.Top),[int]$p.PointsToScreenPixelsX($r.Left+$r.Width),[int]$p.PointsToScreenPixelsY($r.Top+$r.Height)) }
  function Under($hwnd,$r){ $q=Px $r; $w=[N]::Rect($hwnd); [Math]::Abs($w.L-$q[0]) -le 3 -and $w.T-$q[3] -ge -2 -and $w.T-$q[3] -le 6 }
  function Click-Return { $r=[N]::Rect((Ret)[0]); [N]::Click([N]::Child((Ret)[0],'F3 Server'),$r.L+40,[int](($r.T+$r.B)/2)) }
  function Height($h){ $r=[N]::Rect($h); $r.B-$r.T }
  # While the list is open Excel can't run anything else, so its formula bar highlight is added to the picture afterwards.
  function Snap($file){ [N]::Screen($top,$file,620); $script:snap=$null; $bar=[N]::Rect([N]::Child($top,'EXCEL<')); foreach($o in Marks){ $q=[N]::Rect($o); if($q.T -lt $bar.B-3){ $w=[N]::Rect($top); $script:snap=@($file,($q.B-$q.T),($q.L-$w.L),($q.T-$w.T)) } } }
  function Finish-Snap { if($snap){ $d=FJ 'OV_Test_Drawing'; if($d){ [N]::Paste($snap[0],[object[]]$d,$snap[1],$snap[2],$snap[3]) } } }
  function Wins($cls,$title){ @([N]::Tops($id) | Where-Object { [N]::Cls($_) -eq $cls -and [N]::Txt($_) -like $title }) }
  function Picker { @(Wins 'ThunderDFrame' '*picker*') }
  function Ret { @(Wins 'ThunderDFrame' '*return*') }
  function Marks { @(Wins 'Static' 'FormulaJumpOverlay') }
  function Wait($what,$ms=3000){ $e=(Get-Date).AddMilliseconds($ms); while((Get-Date) -lt $e){ if(& $what){ Start-Sleep -Milliseconds 250; return $true }; Start-Sleep -Milliseconds 60 }; $false }
  function Dbl($addr){ $q=Px $a.Range($addr); $script:h=[N]::Child($top,'EXCEL7'); [N]::Dbl($h,[int](($q[0]+$q[2])/2),[int](($q[1]+$q[3])/2)) }
  function Key($k){ $w=@(Picker); if(-not $w.Count){ $p=0; [void][N]::GetWindowThreadProcessId([N]::GetForegroundWindow(),[ref]$p); throw "The list closed early. In front: $((Get-Process -Id $p).ProcessName)$(if($p -eq $id){' (the test Excel)'})" }; [N]::Key([N]::Child($w[0],'F3 Server'),$k); Start-Sleep -Milliseconds 350 }

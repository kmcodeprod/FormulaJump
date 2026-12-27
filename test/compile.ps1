# Compiles the whole add-in and reports the first error, if any.
. "$PSScriptRoot\common.ps1"
New-TestExcel 40
try {
  $w=$xl.Workbooks.Open($xlam); $vbe=$xl.VBE; $vbe.ActiveVBProject=$w.VBProject
  $w.VBProject.VBComponents.Item('modFormulaJump').CodeModule.CodePane.Show()
  $c=$vbe.CommandBars.FindControl(1,578); $c.Execute(); Start-Sleep -Milliseconds 600
  $d=Read-Guard $guard
  if($d.Count){ $p=$vbe.ActiveCodePane; $a=0;$b=0;$e=0;$f=0; $p.GetSelection([ref]$a,[ref]$b,[ref]$e,[ref]$f); "COMPILE ERROR: $($d -join '; ')"; "$($p.CodeModule.Parent.Name) line $a`: $($p.CodeModule.Lines($a,1))" }
  elseif($c.Enabled){ 'COMPILE: unclear, still not compiled' } else { 'COMPILE: ok' }
} catch { "ERROR $($_.Exception.Message)"; Read-Guard $guard } finally { Close-TestExcel }

# RULE 3: Excel must not get slower because of FormulaJump. Do not raise a limit to make a change pass.
# Run it by itself: other work on the PC would distort the timings.
param([double]$ScreenLeft=60)   # where Excel opens, in points; a negative number is a screen on the left
. "$PSScriptRoot\common.ps1"
[void][N]::SetProcessDpiAwarenessContext([IntPtr](-4))
Add-Type @"
using System; using System.Runtime.InteropServices;
public static class G { [DllImport("user32.dll")] public static extern int GetGuiResources(IntPtr p,int k); }
"@
function Limit($name, $got, $max, $unit) { $ok = $got -le $max; if ($ok) { $script:pass++ } else { $script:fail++ }; '{0}  {1,-52} {2,9:n2} {3}  (limit {4})' -f $(if ($ok) { 'ok  ' } else { 'FAIL' }), $name, $got, $unit, $max }
$code = @'
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (c As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (c As Currency) As Long
Private Function Ms() As Double
    Dim c As Currency, f As Currency
    QueryPerformanceCounter c: QueryPerformanceFrequency f
    Ms = c / f * 1000
End Function
Public Sub Fill()
    Dim v() As Variant, i As Long
    ReDim v(1 To 200000, 1 To 2)
    For i = 1 To 200000: v(i, 1) = i: v(i, 2) = i * 2: Next i
    With ThisWorkbook.Worksheets(1)
        .Range("E1:F200000").Value2 = v
        .Range("H1:H50000").Formula = "=E1*2+F1"
        .Range("I1:I500").Formula = "=VLOOKUP(E1+150000,$E$1:$F$200000,2,FALSE)"
    End With
End Sub
Public Function Work(ByVal kind As String, ByVal n As Long) As Double
    Dim i As Long, t As Double, ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(1)
    t = Ms()
    Select Case kind
        Case "write": For i = 1 To n: ws.Cells(i Mod 500 + 1, 12).Value2 = i: Next i
        Case "select": For i = 1 To n: ws.Cells(i Mod 20 + 1, 13).Select: Next i
        Case "sheets": For i = 1 To n: ThisWorkbook.Worksheets(i Mod 2 + 1).Activate: Next i: ws.Activate
        Case "calc": For i = 1 To n: Application.CalculateFull: Next i
    End Select
    Work = Ms() - t
End Function
Public Function ListTime(ByVal addr As String) As Double
    Dim t As Double, c As Range, s As String
    Set c = ThisWorkbook.Worksheets(1).Range(addr)
    t = Ms(): s = Application.Run("'FormulaJump.xlam'!FJ_Test_List", c): ListTime = Ms() - t
End Function
Public Function DrawTime(ByVal addr As String, ByVal n As Long) As Double
    Dim t As Double, c As Range, i As Long, p As Object
    Set c = ThisWorkbook.Worksheets(1).Range(addr)
    t = Ms()
    For i = 1 To n: Set p = Application.Run("'FormulaJump.xlam'!FJ_Test_Picture", c, 2, 700): Next i
    DrawTime = (Ms() - t) / n
End Function
Public Function PreviewTime(ByVal n As Long) As Double
    Dim t As Double, i As Long
    t = Ms()
    For i = 1 To n: Application.Run "'FormulaJump.xlam'!FJ_Preview", i Mod 3 + 1: Next i
    PreviewTime = (Ms() - t) / n
End Function
Public Function OpenTime(ByVal path As String) As Double
    Dim t As Double
    t = Ms(): Workbooks.Open path: OpenTime = Ms() - t
End Function
'@
New-TestExcel 85
try {
  $b = $xl.Workbooks.Add(); $a = $b.Worksheets.Item(1); $a.Name = 'Big'; [void]$b.Worksheets.Add([Type]::Missing, $a); $a.Activate()
  $m = $b.VBProject.VBComponents.Add(1); $m.Name = 'Bench'; $m.CodeModule.AddFromString($code)
  function V($name) { $r = $args; if ($r.Count -eq 2) { $xl.Run("'$($b.Name)'!$name", $r[0], $r[1]) } elseif ($r.Count -eq 1) { $xl.Run("'$($b.Name)'!$name", $r[0]) } else { $xl.Run("'$($b.Name)'!$name") } }
  V 'Fill'
  $long = '=0'; for ($i = 1; $long.Length -lt 7900; $i++) { $long += "+ROUND(E$i*F$i,2)" }
  $a.Range('A1').Formula2 = '=ROUND(E1*F2,2)-2.04'
  $a.Range('A2').Formula2 = $long
  $a.Range('A3').Formula2 = '=VLOOKUP(199999,E:F,2,FALSE)+XLOOKUP(199998,E:E,F:F)+INDEX(F:F,MATCH(199997,E:E,0))'
  $many = '=0'; for ($i = 1; $i -le 60; $i++) { $many += "+VLOOKUP($(199000+$i),E:F,2,FALSE)" }; $a.Range('A4').Formula2 = $many
  $a.Range('A6').Formula2 = '=SUMIFS(F:F,E:E,">100",E:E,"<150000")+SUMIF(E1:E200000,150001,F1:F200000)'
  $a.Range('A7').Formula2 = '=IF(SUMPRODUCT((E1:E200000>5)*F1:F200000)>10,SUMIF(H1:H50000,">9000",E1:E50000),VLOOKUP(5,E:F,2,FALSE))'
  $heavy = '=0'; for ($i = 1; $i -le 40; $i++) { $heavy += "+INDEX(F1:F200000,SUMPRODUCT((E1:E200000=$(100000+$i))*(F1:F200000>$i)*ROW(E1:E200000)))" }; $a.Range('A5').Formula2 = $heavy
  $calm = 0; for ($i = 0; $i -lt 60 -and $calm -lt 5; $i++) { Start-Sleep -Milliseconds 200; try { if ($xl.Ready -eq $true) { $calm++ } else { $calm = 0 } } catch { $calm = 0 } }   # Excel turns requests away while it works on that one
  $xl.Visible = $true; $xl.WindowState = -4143; $xl.Left = $ScreenLeft; $xl.Width = 760; $xl.Height = 430; [void][N]::SetForegroundWindow([IntPtr]$xl.Hwnd); Start-Sleep -Milliseconds 500

  Limit 'opening the add-in' (V 'OpenTime' $xlam) 500 'ms'
  [void](FJ 'FJ_Test_Defaults')
  $b.Activate()
  $proc = Get-Process -Id $id

  # Ordinary work with FormulaJump on and off, alternating. The fastest round of each is the least disturbed.
  $jobs = [ordered]@{ write = 20000; select = 1500; sheets = 200; calc = 1 }
  $on = @{}; $off = @{}
  foreach ($k in $jobs.Keys) { $on[$k] = 1e9; $off[$k] = 1e9; [void](V 'Work' $k ([Math]::Max(1, $jobs[$k] / 10))) }
  foreach ($round in 1..5) { foreach ($k in $jobs.Keys) {
    if ($round -ge 4 -and $k -eq 'calc') { continue }
    [void](FJ 'FJ_Stop'); $off[$k] = [Math]::Min($off[$k], (V 'Work' $k $jobs[$k]))
    [void](FJ 'FJ_Start'); $on[$k] = [Math]::Min($on[$k], (V 'Work' $k $jobs[$k])) } }
  foreach ($k in $jobs.Keys) { "      {0,-7} without {1,8:n1} ms   with {2,8:n1} ms" -f $k, $off[$k], $on[$k] }
  Limit 'extra time per cell changed by a macro' (($on.write - $off.write) / $jobs.write * 1000) 1 'us'
  Limit 'extra time per cell selected' (($on.select - $off.select) / $jobs.select * 1000) 25 'us'
  Limit 'extra time per sheet switch' (($on.sheets - $off.sheets) / $jobs.sheets * 1000) 250 'us'
  Limit 'recalculation slower by' (($on.calc / $off.calc - 1) * 100) 8 '%'

  foreach ($c in @('A1', 'short formula', 60), @('A2', '7,900-character formula, 380+ links', 1000), @('A3', 'lookups in 200,000 rows', 150), @('A4', '60 lookups in 200,000 rows', 600), @('A5', '40 very slow lookups', 900), @('A6', 'rows of two SUMIFs in 200,000 rows', 150), @('A7', 'IF with a slow test, and a SUMIF', 150)) {
    $best = 1e9; foreach ($i in 1..3) { $best = [Math]::Min($best, (V 'ListTime' $c[0])) }; Limit "building the list: $($c[1])" $best $c[2] 'ms' }

  Limit 'drawing the longest list' ((V 'DrawTime' 'A2' 3) - (V 'ListTime' 'A2')) 60 'ms'
  [void](V 'ListTime' 'A3'); [void](V 'PreviewTime' 5); Limit 'moving one line in the list, lookups' (V 'PreviewTime' 30) 25 'ms'
  [void](V 'ListTime' 'A2'); Limit 'moving one line in the list, longest formula' (V 'PreviewTime' 10) 80 'ms'
  $g0 = [G]::GetGuiResources($proc.Handle, 0); $u0 = [G]::GetGuiResources($proc.Handle, 1); $proc.Refresh(); $m0 = $proc.PrivateMemorySize64
  [void](V 'ListTime' 'A3'); [void](V 'PreviewTime' 400); [void](V 'DrawTime' 'A3' 100); [void](V 'ListTime' 'A3'); $proc.Refresh()
  Limit 'graphics items left behind after 400 moves' ([G]::GetGuiResources($proc.Handle, 0) - $g0) 5 ''
  Limit 'windows left behind after 400 moves' ([G]::GetGuiResources($proc.Handle, 1) - $u0) 5 ''
  Limit 'memory growth after 400 moves' (($proc.PrivateMemorySize64 - $m0) / 1MB) 5 'MB'
  [void](FJ 'OV_Close')

  function Cpu($sec) { $proc.Refresh(); $t = $proc.TotalProcessorTime; Start-Sleep -Seconds $sec; $proc.Refresh(); ($proc.TotalProcessorTime - $t).TotalSeconds / $sec * 100 }
  Start-Sleep 1; [void](FJ 'FJ_Stop'); $quiet = Cpu 3; [void](FJ 'FJ_Start'); $idle = Cpu 3
  Limit 'extra processor use while idle (one core)' ($idle - $quiet) 1.5 '%'
  $xl.Goto($a.Range('A1'), $true); Start-Sleep -Milliseconds 300
  $p = $xl.ActiveWindow.ActivePane; $c = $a.Range('A1'); $grid = [N]::Child([IntPtr]$xl.Hwnd, 'EXCEL7')
  $x = [int]($p.PointsToScreenPixelsX($c.Left) + 15); $y = [int]($p.PointsToScreenPixelsY($c.Top) + 8)
  $w = @()
  if (Wait-ForPause 3 12) {
    [void][N]::SetForegroundWindow([IntPtr]$xl.Hwnd); Start-Sleep -Milliseconds 300; [N]::Dbl($grid, $x, $y); Start-Sleep -Milliseconds 1200
    $w = @([N]::Tops($id) | Where-Object { [N]::Txt($_) -like '*picker*' })
  } else { 'NOTE  someone is using this PC, so the list could not be opened for its check' }
  Check 'list open for the processor check' $w.Count 1
  if ($w) { Limit 'processor use while the list is open (one core)' (Cpu 3) 6 '%'; [N]::Key([N]::Child($w[0], 'F3 Server'), 27); Start-Sleep -Milliseconds 400 }
  Check 'no message boxes' ((Read-Guard $guard) -join '; ') ''
} catch { $script:fail++; "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard }
finally { Close-TestExcel }
Summary 'speed'
if ($fail) { exit 1 }

# Excel's formula bar must look exactly as Excel draws it, apart from orange on the chosen link. Works off-screen.
. "$PSScriptRoot\common.ps1"
[void][N]::SetProcessDpiAwarenessContext([IntPtr](-4))
Add-Type -ReferencedAssemblies System.Drawing @"
using System.Drawing; public static class Diff { public static string Where=""; // counts pixels that changed, and those that changed to something other than the orange tint
 public static int[] Count(string a,string b,int L,int T,int R,int B){ int n=0,odd=0; using(var x=new Bitmap(a)) using(var y=new Bitmap(b)) for(int i=L;i<R;i++) for(int j=T;j<B;j++){ var p=x.GetPixel(i,j); var q=y.GetPixel(i,j); if(p.ToArgb()==q.ToArgb()) continue; n++; if(q.R!=(p.R&252)||q.G!=(p.G&221)||q.B!=(p.B&189)) { odd++; if(odd<9) Where+=" "+i+","+j+":"+p.Name+">"+q.Name; } } return new[]{n,odd}; } }
"@
New-TestExcel 58; $h0=$xl.FormulaBarHeight
try {
  $b=$xl.Workbooks.Add(); $a=$b.Worksheets.Item(1); $m=$b.Worksheets.Add([Type]::Missing,$a); $m.Name='Cash Flow'; $b.Styles.Item('Normal').Font.Name='Arial'; $b.Styles.Item('Normal').Font.Size=10
  $a.Range('C4').Formula2='=ROUND(D4*$B$13,2)-2.04'
  $a.Range('C5').Formula2='=IF(D4>1000,ROUND(D4*$B$13,2),0)+SUMIFS(E4:E9,F4:F9,"East",E4:E9,">5")+IFERROR(VLOOKUP("b",E4:G9,3,FALSE),0)+IF(D4>1000,ROUND(D4*$B$13,2),0)+MAX(E4:E9)-MIN(E4:E9)+AVERAGEIF(E4:E9,D4,F4:F9)'
  $a.Range('C6').Formula2="=IF('Cash Flow'!B5<>0, 'Cash Flow'!B5 / 'Cash Flow'!C6, 0) & `" total amount for the year `" & TEXT('Cash Flow'!D7^2, `"0.00`") & IF(AND(D4>=1,D5<=2), `"in range`", `"out of range`") & 'Cash Flow'!Z99"
  Open-AddIn; [void](FJ 'OV_Test_Keep'); $xl.WindowState=-4143; $xl.Visible=$true; $xl.Width=760; $xl.Height=430; $xl.Top=60; $xl.Left=-2500; $b.Activate(); $a.Activate(); Start-Sleep -Milliseconds 500
  $top=[IntPtr]$xl.Hwnd
  $fonts=@()
  foreach($h in 1,2,3){ $xl.FormulaBarHeight=$h; foreach($c in 'C4','C5','C6'){
    [void]$a.Range($c).Select(); Start-Sleep -Milliseconds 300; [void](FJ 'FJ_Test_List' $a.Range($c)); [void](FJ 'FJ_Preview' 1); Start-Sleep -Milliseconds 100
    $name="$c at bar height $h"; $s=(FJ 'OV_Test_Bar') -split ', '; Check "text found: $name" $s[0] 'match'; $fonts+=$s[1]
    $bar=[N]::Rect([N]::Child($top,'EXCEL<')); $o=@([N]::Tops($id) | Where-Object { [N]::Txt($_) -eq 'FormulaJumpOverlay' -and [N]::Rect($_).T -lt $bar.B-3 })
    $q=[N]::Rect($o[0]); Check "stays inside the bar: $name" "$($o.Count) $($q.T -ge $bar.T -and $q.B -le $bar.B -and $q.L -ge $bar.L -and $q.Rt -le $bar.Rt)" '1 True'
    [N]::Screen($top,"$files\bar-a.png",250); Shot "$files\bar-b.png" 250
    $z=[N]::Rect($top); $d=[Diff]::Count("$files\bar-a.png","$files\bar-b.png",$q.L-$z.L,$q.T-$z.T,$q.Rt-$z.L,$q.B-$z.T)   # the area FormulaJump draws on
     Check "only orange was added: $name" "$($d[0] -gt 100) $($d[1])" 'True 0'
    [void](FJ 'OV_Close') } }
  $xl.FormulaBarHeight=1; $a.Range('C7').FormulaArray='=SUM(D4:D6*E4:E6)'
  foreach($v in @('R1C1','C4',-4150),@('array formula','C7',1)){ $xl.ReferenceStyle=$v[2]; [void]$a.Range($v[1]).Select(); Start-Sleep -Milliseconds 300; [void](FJ 'FJ_Test_List' $a.Range($v[1])); [void](FJ 'FJ_Preview' 1); Start-Sleep -Milliseconds 100
    Check "text found: $($v[0])" ((FJ 'OV_Test_Bar') -split ', ')[0] 'match'; [void](FJ 'OV_Close') }; $xl.ReferenceStyle=1
  Check 'one font for every formula' @($fonts | Select-Object -Unique).Count 1
  "stray pixels:$([Diff]::Where)"
  Check 'no message boxes' ((Read-Guard $guard) -join '; ') ''
} catch { $script:fail++; "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard }
finally { try{ $xl.ReferenceStyle=1; $xl.FormulaBarHeight=$h0 }catch{}; Close-TestExcel }
Summary 'formula bar'

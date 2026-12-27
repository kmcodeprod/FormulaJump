$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies System.Drawing @"
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices; using System.Drawing;
public static class N {
 public delegate bool EP(IntPtr h, IntPtr l);
 [StructLayout(LayoutKind.Sequential)] public struct P { public int X,Y; }
 [StructLayout(LayoutKind.Sequential)] public struct R { public int L,T,Rt,B; }
 [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
 [DllImport("user32.dll")] public static extern bool EnumWindows(EP e, IntPtr l);
 [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr h, EP e, IntPtr l);
 [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int p);
 [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
 [DllImport("user32.dll",CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
 [DllImport("user32.dll")] public static extern bool ScreenToClient(IntPtr h, ref P p);
 [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, int m, IntPtr w, IntPtr l);
 [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out R r);
 [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr dc, int f);
 public static string Cls(IntPtr h){ var s=new StringBuilder(200); GetClassName(h,s,200); return s.ToString(); }
 public static List<IntPtr> Tops(int pid){ var o=new List<IntPtr>(); EnumWindows((h,l)=>{int p; GetWindowThreadProcessId(h,out p); if(p==pid&&IsWindowVisible(h))o.Add(h); return true;},IntPtr.Zero); return o; }
 public static IntPtr Grid(IntPtr top){ IntPtr g=IntPtr.Zero; EnumChildWindows(top,(h,l)=>{ if(Cls(h)=="EXCEL7"&&IsWindowVisible(h)){g=h;return false;} return true;},IntPtr.Zero); return g; }
 public static void Shot(IntPtr h,string f){ R r; GetWindowRect(h,out r); using(var b=new Bitmap(Math.Max(1,r.Rt-r.L),Math.Max(1,r.B-r.T))){ using(var g=Graphics.FromImage(b)){ var dc=g.GetHdc(); PrintWindow(h,dc,2); g.ReleaseHdc(dc);} b.Save(f);} }
 public static void Dbl(IntPtr h,int x,int y){ P p; p.X=x;p.Y=y; ScreenToClient(h,ref p); IntPtr l=(IntPtr)((p.Y<<16)|(p.X&0xffff)); PostMessage(h,0x201,(IntPtr)1,l);PostMessage(h,0x202,IntPtr.Zero,l);PostMessage(h,0x203,(IntPtr)1,l);PostMessage(h,0x202,IntPtr.Zero,l); }
}
"@
[void][N]::SetProcessDPIAware()
$root = Split-Path $PSScriptRoot
$xl = New-Object -ComObject Excel.Application
$id=0; [void][N]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd,[ref]$id)
try {
  $xl.DisplayAlerts=$false; $xl.Visible=$true
  "EditDirectlyInCell = $($xl.EditDirectlyInCell)"
  $m=$xl.Workbooks.Open("$PSScriptRoot\uifiles\Model.xlsx",0)
  [void]$xl.Workbooks.Open("$root\FormulaJump.xlam")
  $a=$m.Worksheets.Item('Model'); $m.Activate(); $a.Activate()
  $xl.WindowState=-4143; $xl.Width=700; $xl.Height=450
  function Dbl($addr) {
    $c=$a.Range($addr); $xl.Goto($a.Range('A25'),$true) | Out-Null
    Start-Sleep -Milliseconds 700
    $w=$xl.ActiveWindow; $pane=$w.ActivePane
    $x=[int]$pane.PointsToScreenPixelsX($c.Left+$c.Width/2); $y=[int]$pane.PointsToScreenPixelsY($c.Top+$c.Height/2)
    $before=[N]::Tops($id)
    [N]::Dbl([N]::Grid([IntPtr]$w.Hwnd),$x,$y)
    Start-Sleep -Milliseconds 1500
    @([N]::Tops($id) | Where-Object { $before -notcontains $_ })
  }
  "--- one link (H31)"
  $n=Dbl 'H31'; "new windows: $($n.Count)"; "now at: $($xl.Run("'FormulaJump.xlam'!FJ_Test_Where"))"
  "--- your formula (H30)"
  $n=Dbl 'H30'
  $i=0; foreach($h in $n){ $i++; "window: $([N]::Cls($h))"; [N]::Shot($h,"$PSScriptRoot\menu$i.png") }
  if($n.Count){ $t=$n[0]; [void][N]::PostMessage($t,0x100,[IntPtr]0x32,[IntPtr]0x00030001); [void][N]::PostMessage($t,0x101,[IntPtr]0x32,[IntPtr]0x40030001) }
  Start-Sleep -Milliseconds 1200
  "after pressing 2: $($xl.Run("'FormulaJump.xlam'!FJ_Test_Where"))"
} catch { "ERROR: $($_.Exception.Message) line $($_.InvocationInfo.ScriptLineNumber)" }
finally { try { foreach($w in @($xl.Workbooks)){$w.Saved=$true}; $xl.Quit() } catch { "quit: $($_.Exception.Message)" }
  Start-Sleep 2; $pr=Get-Process -Id $id -ErrorAction SilentlyContinue; if($pr -and $pr.ProcessName -eq 'EXCEL'){ "closing my test Excel ($id)"; Stop-Process -Id $id } }

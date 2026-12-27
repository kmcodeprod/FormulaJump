# Shared by the tests. Every test uses its own Excel instance and closes only that one.
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
$xlam="$root\FormulaJump.xlam"
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies System.Drawing @"
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices; using System.Drawing;
public static class N {
 public delegate bool EP(IntPtr h, IntPtr l);
 [StructLayout(LayoutKind.Sequential)] public struct P { public int X,Y; }
 [StructLayout(LayoutKind.Sequential)] public struct R { public int L,T,Rt,B; }
 [DllImport("user32.dll")] public static extern bool SetProcessDpiAwarenessContext(IntPtr c);
 [DllImport("user32.dll")] public static extern bool EnumWindows(EP e, IntPtr l);
 [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr h, EP e, IntPtr l);
 [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int p);
 [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
 [DllImport("user32.dll",CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
 [DllImport("user32.dll",CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
 [DllImport("user32.dll")] public static extern bool ScreenToClient(IntPtr h, ref P p);
 [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, int m, IntPtr w, IntPtr l);
 [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out R r);
 [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
 [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
 [DllImport("user32.dll")] public static extern int GetDpiForWindow(IntPtr h);
 [StructLayout(LayoutKind.Sequential)] public struct LI { public int cb; public int t; }
 [DllImport("user32.dll")] static extern bool GetLastInputInfo(ref LI l);
 public static double IdleSeconds(){ var l=new LI(); l.cb=8; GetLastInputInfo(ref l); return unchecked(Environment.TickCount-l.t)/1000.0; }
 public static string Cls(IntPtr h){ var s=new StringBuilder(200); GetClassName(h,s,200); return s.ToString(); }
 public static string Txt(IntPtr h){ var s=new StringBuilder(1000); GetWindowText(h,s,1000); return s.ToString(); }
 public static List<IntPtr> Tops(int pid){ var o=new List<IntPtr>(); EnumWindows((h,l)=>{int p; GetWindowThreadProcessId(h,out p); if(p==pid&&IsWindowVisible(h))o.Add(h); return true;},IntPtr.Zero); return o; }
 public static IntPtr Child(IntPtr top,string c){ IntPtr g=IntPtr.Zero; EnumChildWindows(top,(h,l)=>{ if(Cls(h).StartsWith(c)&&IsWindowVisible(h)){g=h;return false;} return true;},IntPtr.Zero); return g; }
 public static string Kids(IntPtr top){ var s=new StringBuilder(); EnumChildWindows(top,(h,l)=>{ var t=Txt(h); if(t.Length>0) s.Append(t+" / "); return true;},IntPtr.Zero); return s.ToString(); }
 public static IntPtr At(IntPtr h,int x,int y){ P p; p.X=x;p.Y=y; ScreenToClient(h,ref p); return (IntPtr)((p.Y<<16)|(p.X&0xffff)); }
 public static void Dbl(IntPtr h,int x,int y){ var l=At(h,x,y); PostMessage(h,0x201,(IntPtr)1,l);PostMessage(h,0x202,IntPtr.Zero,l);PostMessage(h,0x203,(IntPtr)1,l);PostMessage(h,0x202,IntPtr.Zero,l); }
 public static void Move(IntPtr h,int x,int y){ PostMessage(h,0x200,IntPtr.Zero,At(h,x,y)); }
 public static void Click(IntPtr h,int x,int y){ var l=At(h,x,y); PostMessage(h,0x200,IntPtr.Zero,l); PostMessage(h,0x201,(IntPtr)1,l); PostMessage(h,0x202,IntPtr.Zero,l); }
 public static void Key(IntPtr h,int k){ PostMessage(h,0x100,(IntPtr)k,(IntPtr)1); PostMessage(h,0x101,(IntPtr)k,(IntPtr)unchecked((int)0xC0000001)); }
 [DllImport("user32.dll")] static extern void keybd_event(byte k, byte s, int f, IntPtr e);
 // Really presses Ctrl+Shift+key, but only while this window is in front, so it can't reach another program.
 public static bool Shortcut(IntPtr h,byte k){ if(GetForegroundWindow()!=h) return false; foreach(byte b in new byte[]{0x11,0x10,k}) keybd_event(b,0,0,IntPtr.Zero); foreach(byte b in new byte[]{k,0x10,0x11}) keybd_event(b,0,2,IntPtr.Zero); return true; }
 public static R Rect(IntPtr h){ R r; GetWindowRect(h,out r); return r; }
 [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr h, IntPtr dc, int flags);
 public static Bitmap Own(IntPtr h){ R r=Rect(h); var b=new Bitmap(Math.Max(1,r.Rt-r.L),Math.Max(1,r.B-r.T)); using(var g=Graphics.FromImage(b)){ var dc=g.GetHdc(); PrintWindow(h,dc,2); g.ReleaseHdc(dc); } return b; }
 public static void Paste(string f,object[] a,int h,int x,int y){ Bitmap b; using(var s=Image.FromFile(f)) b=new Bitmap(s); for(int k=0;k<a.Length;k++){ int i=x+k/h,j=y+k%h; if(i>=0&&j>=0&&i<b.Width&&j<b.Height) b.SetPixel(i,j,Color.FromArgb((int)(0xFF000000|(uint)(Convert.ToInt32(a[k])&0xFFFFFF)))); } b.Save(f); b.Dispose(); }
 // Pictures only the windows of the test Excel, even behind others. It never copies the screen, which could show private things.
 public static void Screen(IntPtr h,string f,int maxH){ int pid; GetWindowThreadProcessId(h,out pid); R r=Rect(h); int H=Math.Min(maxH,r.B-r.T); IntPtr bar=Child(h,"EXCEL<"); int under=bar==IntPtr.Zero?0:Rect(bar).B-3;
  using(var b=new Bitmap(r.Rt-r.L,H)){ using(var g=Graphics.FromImage(b)){ using(var m=Own(h)) g.DrawImageUnscaled(m,0,0); var w=Tops(pid); w.Reverse();
   foreach(var x in w){ if(x==h||!Txt(x).StartsWith("FormulaJump")) continue; R q=Rect(x);
    if(Cls(x)=="Static"&&q.T>under){ using(var y=new SolidBrush(Color.FromArgb(48,230,126,0))) g.FillRectangle(y,q.L-r.L,q.T-r.T,q.Rt-q.L,q.B-q.T); using(var p=new Pen(Color.FromArgb(230,126,0),2)) g.DrawRectangle(p,q.L-r.L+1,q.T-r.T+1,q.Rt-q.L-2,q.B-q.T-2); }
    else if(Cls(x)!="Static") using(var o=Own(x)) g.DrawImageUnscaled(o,q.L-r.L,q.T-r.T); } } b.Save(f);} }
}
"@
# Outside the project, because OneDrive locks files while it syncs them.
$files=Join-Path ([IO.Path]::GetTempPath()) "FormulaJump-tests"; if(-not (Test-Path $files)){ [void](New-Item -ItemType Directory $files) }

# A second process that reads and closes any message box, so a test can never hang.
function Start-Guard($id,$seconds){
  $log="$files\dialogs-$id.txt"; if(Test-Path $log){Remove-Item $log}
  $g=Start-Process powershell -WindowStyle Hidden -PassThru -ArgumentList '-NoProfile','-ExecutionPolicy','Bypass','-File',"`"$PSScriptRoot\guard.ps1`"",$id,$seconds,"`"$log`""
  @{Process=$g;Log=$log}
}
function Read-Guard($g){ if(Test-Path $g.Log){ @(Get-Content $g.Log) } else { @() } }
function New-TestExcel($seconds=55){
  $script:xl=New-Object -ComObject Excel.Application
  $script:id=0; [void][N]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd,[ref]$script:id)
  $script:guard=Start-Guard $script:id $seconds
  $xl.DisplayAlerts=$false
}
# A picture of the test Excel with everything FormulaJump draws on it.
function Shot($file,$maxH=620){ $h=[IntPtr]$xl.Hwnd; [N]::Screen($h,$file,$maxH); $bar=[N]::Child($h,'EXCEL<'); if($bar -eq [IntPtr]::Zero){return}
  foreach($o in [N]::Tops($id)){ if([N]::Txt($o) -eq 'FormulaJumpOverlay' -and [N]::Rect($o).T -lt [N]::Rect($bar).B-3){ $d=FJ 'OV_Test_Drawing'; if($d){ [N]::Paste($file,[object[]]$d,[N]::Rect($o).B-[N]::Rect($o).T,[N]::Rect($o).L-[N]::Rect($h).L,[N]::Rect($o).T-[N]::Rect($h).T) } } } }

# Tests use the standard choices and never change the ones the user made on the FormulaJump tab.
function Open-AddIn { [void]$xl.Workbooks.Open($xlam); [void]$xl.Run("'FormulaJump.xlam'!FJ_Test_Defaults") }
function Close-TestExcel {
  try { foreach($o in @($xl.Workbooks)){ $o.Saved=$true }; $xl.Quit() } catch {}
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
  for($i=0;$i -lt 20;$i++){ $p=Get-Process -Id $id -ErrorAction SilentlyContinue; if(-not $p -or $p.ProcessName -ne 'EXCEL'){break}; Start-Sleep -Milliseconds 200 }
  if($p -and $p.ProcessName -eq 'EXCEL'){ Stop-Process -Id $id }
  if(-not $guard.Process.HasExited){ Stop-Process -Id $guard.Process.Id }
  if(Test-Path $guard.Log){ Remove-Item $guard.Log }
}
function FJ($name){ $a=$args; if($a.Count -eq 0){ $xl.Run("'FormulaJump.xlam'!$name") } elseif($a.Count -eq 1){ $xl.Run("'FormulaJump.xlam'!$name",$a[0]) } else { $xl.Run("'FormulaJump.xlam'!$name",$a[0],$a[1]) } }
# On-screen tests take the keyboard focus, so wait until the person at the PC pauses.
function Wait-ForPause($seconds=4,$max=20){ $end=(Get-Date).AddSeconds($max); while((Get-Date) -lt $end){ if([N]::IdleSeconds() -ge $seconds){ return $true }; Start-Sleep -Milliseconds 300 }; $false }
$script:fail=0; $script:pass=0
function Check($name,$got,$want){ if("$got" -ceq "$want"){ $script:pass++ } else { $script:fail++; "FAIL  $name`n      got:  $got`n      want: $want" } }
function Summary($n){ "$n`: $script:pass passed, $script:fail failed" }

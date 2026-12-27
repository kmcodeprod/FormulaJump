# Closes message boxes in the test Excel, logs their text, and ends that Excel if the test runs too long.
param([int]$Id,[int]$Seconds,[string]$Log)
Add-Type @"
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public static class G { public delegate bool EP(IntPtr h, IntPtr l);
[DllImport("user32.dll")] public static extern bool EnumWindows(EP e, IntPtr l);
[DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr h, EP e, IntPtr l);
[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int p);
[DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
[DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h,int m,IntPtr w,IntPtr l);
[DllImport("user32.dll",CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
[DllImport("user32.dll",CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
static string C(IntPtr h){ var s=new StringBuilder(99); GetClassName(h,s,99); return s.ToString(); }
static string T(IntPtr h){ var s=new StringBuilder(2000); GetWindowText(h,s,2000); return s.ToString(); }
public static List<string> Sweep(int id){ var o=new List<string>(); EnumWindows((h,l)=>{int p; GetWindowThreadProcessId(h,out p); if(p==id&&IsWindowVisible(h)&&C(h)=="#32770"){ var t=T(h)+": "; EnumChildWindows(h,(c,m)=>{ if(C(c)=="Static"&&T(c).Length>0) t+=T(c)+" "; return true;},IntPtr.Zero); o.Add(t.Replace("\r"," ").Replace("\n"," ")); bool ended=false; EnumChildWindows(h,(c,m)=>{ if(C(c)=="Button"&&T(c).Replace("&","")=="End"){ PostMessage(c,0xF5,IntPtr.Zero,IntPtr.Zero); ended=true; return false; } return true;},IntPtr.Zero); if(ended) return true; PostMessage(h,0x111,(IntPtr)2,IntPtr.Zero); PostMessage(h,0x111,(IntPtr)1,IntPtr.Zero); } return true;},IntPtr.Zero); return o; } }
"@
$end=(Get-Date).AddSeconds($Seconds)
while((Get-Date) -lt $end){
  $p=Get-Process -Id $Id -ErrorAction SilentlyContinue; if(-not $p -or $p.ProcessName -ne 'EXCEL'){exit}
  foreach($d in [G]::Sweep($Id)){ Add-Content $Log $d }
  Start-Sleep -Milliseconds 100
}
Add-Content $Log 'TIMEOUT'; Stop-Process -Id $Id

# Makes the two animations on the project page from the add-in itself, in an off-screen Excel with made-up numbers.
# Look at every frame before publishing: pictures can't be checked by the privacy test. The title bar and tabs are cut off.
param([string]$OutDir=(Join-Path (Split-Path $PSScriptRoot) 'docs'))
. "$PSScriptRoot\common.ps1"
[void][N]::SetProcessDpiAwarenessContext([IntPtr](-4))
Add-Type -ReferencedAssemblies System.Drawing @"
using System; using System.IO; using System.Drawing; using System.Collections.Generic; using System.Drawing.Imaging; using System.Runtime.InteropServices;
public class Gif {
 List<int[]> frames=new List<int[]>(); List<int> waits=new List<int>(); int w,h;
 public void Add(Bitmap b,int ms){ w=b.Width; h=b.Height; var d=b.LockBits(new Rectangle(0,0,w,h),ImageLockMode.ReadOnly,PixelFormat.Format32bppRgb); var a=new int[w*h]; Marshal.Copy(d.Scan0,a,0,a.Length); b.UnlockBits(d); for(int i=0;i<a.Length;i++) a[i]&=0xFFFFFF; frames.Add(a); waits.Add(ms/10); }
 public void Save(string path){
  var n=new Dictionary<int,int>(); foreach(var f in frames) foreach(var c in f){ int k; n.TryGetValue(c,out k); n[c]=k+1; }
  var keys=new List<int>(n.Keys); keys.Sort((x,y)=>n[y].CompareTo(n[x]));
  var pal=new List<int>(); int near=0; // common colours first, leaving out ones that look the same
  for(near=0;near<3&&pal.Count<256;near++){ int min=new[]{300,60,0}[near]; foreach(var c in keys){ if(pal.Count==256) break; bool ok=true; foreach(var p in pal) if(D(c,p)<=min){ ok=false; break; } if(ok) pal.Add(c); if(pal.Count==200&&near==0) break; } }
  while(pal.Count<256) pal.Add(0);
  var map=new Dictionary<int,byte>(); foreach(var c in keys){ int best=0,bd=int.MaxValue; for(int i=0;i<256;i++){ int d=D(c,pal[i]); if(d<bd){bd=d;best=i;} } map[c]=(byte)best; }
  using(var o=new BinaryWriter(File.Create(path))){
   o.Write(new[]{(byte)'G',(byte)'I',(byte)'F',(byte)'8',(byte)'9',(byte)'a'}); o.Write((short)w); o.Write((short)h); o.Write((byte)0xF7); o.Write((short)0);
   foreach(var c in pal){ o.Write((byte)(c>>16)); o.Write((byte)(c>>8)); o.Write((byte)c); }
   o.Write(new byte[]{0x21,0xFF,11}); o.Write(System.Text.Encoding.ASCII.GetBytes("NETSCAPE2.0")); o.Write(new byte[]{3,1,0,0,0});
   int[] prev=null; for(int f=0;f<frames.Count;f++){ var a=frames[f]; int l=0,t=0,r=w-1,b=h-1;
    if(prev!=null){ l=w;t=h;r=0;b=0; for(int y=0;y<h;y++) for(int x=0;x<w;x++) if(a[y*w+x]!=prev[y*w+x]){ if(x<l)l=x; if(x>r)r=x; if(y<t)t=y; if(y>b)b=y; } if(l>r){ l=t=r=b=0; } }
    o.Write(new byte[]{0x21,0xF9,4,4}); o.Write((short)waits[f]); o.Write((short)0); o.Write((byte)0x2C); o.Write((short)l); o.Write((short)t); o.Write((short)(r-l+1)); o.Write((short)(b-t+1)); o.Write((byte)0);
    var px=new List<byte>(); for(int y=t;y<=b;y++) for(int x=l;x<=r;x++) px.Add(map[a[y*w+x]]); Lzw(o,px); prev=a; }
   o.Write((byte)0x3B); } }
 static int D(int a,int b){ int r=((a>>16)&255)-((b>>16)&255),g=((a>>8)&255)-((b>>8)&255),l=(a&255)-(b&255); return r*r+2*g*g+l*l; }
 static void Lzw(BinaryWriter o,List<byte> px){ o.Write((byte)8); var outp=new List<byte>(); int acc=0,bits=0,size=9,next=258; var dic=new Dictionary<int,int>();
  Action<int> put=c=>{ acc|=c<<bits; bits+=size; while(bits>=8){ outp.Add((byte)acc); acc>>=8; bits-=8; } };
  put(256); int cur=px[0]; for(int i=1;i<px.Count;i++){ int key=(cur<<8)|px[i],v; if(dic.TryGetValue(key,out v)){ cur=v; continue; } put(cur); dic[key]=next++; if(next-1==(1<<size)&&size<12) size++; if(next==4096){ put(256); dic.Clear(); size=9; next=258; } cur=px[i]; }
  put(cur); if(next==(1<<size)&&size<12) size++; put(257); if(bits>0) outp.Add((byte)acc); for(int i=0;i<outp.Count;i+=255){ int n=Math.Min(255,outp.Count-i); o.Write((byte)n); o.Write(outp.GetRange(i,n).ToArray()); } o.Write((byte)0); }
}
"@
Add-Type 'using System; using System.Runtime.InteropServices; public static class Mv { [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int w, int c, int flags); }'
$tmp="$files\anim"; if(-not (Test-Path $tmp)){ [void](New-Item -ItemType Directory $tmp) }; Get-ChildItem $tmp -File | Remove-Item
New-TestExcel 100
try {
  $xl.SheetsInNewWorkbook=1; $b=$xl.Workbooks.Add(); $q=$b.Worksheets.Item(1); $q.Name='Quote'; $s=$b.Worksheets.Add([Type]::Missing,$q); $s.Name='Sales'; $r=$b.Worksheets.Add([Type]::Missing,$s); $r.Name='Rates'
  $m=$b.VBProject.VBComponents.Add(1); $m.CodeModule.AddFromString("Public Sub Pic(ByVal a As String, ByVal i As Long, ByVal f As String)`r`nSavePicture Application.Run(""'FormulaJump.xlam'!FJ_Test_Picture"", ThisWorkbook.Worksheets(1).Range(a), i, 0), f`r`nEnd Sub")
  function Put($w,$at,$rows){ for($i=0;$i -lt $rows.Count;$i++){ for($j=0;$j -lt $rows[$i].Count;$j++){ $w.Range($at).Offset($i,$j).Formula2=[string]$rows[$i][$j] } } }
  function Head($x){ $x.Font.Bold=$true; $x.Interior.Color=0x5B3A1F; $x.Font.Color=0xFFFFFF }
  Put $q 'B2' @(@('Region','East'),@('Product','Chair'),@('Price','=XLOOKUP(C3,Rates!A5:A8,Rates!C5:C8)'),@('Sales value','=IF(C2="East",SUMIFS(Sales!D5:D16,Sales!B5:B16,C2,Sales!C5:C16,C3)*XLOOKUP(C3,Rates!A5:A8,Rates!C5:C8),Rates!C6)'))
  $q.Range('C4:C5').NumberFormat='$#,##0'; $q.Range('C2:C5').HorizontalAlignment=-4152; $q.Range('B4:C5').Font.Bold=$true; $q.Range('A:A').ColumnWidth=3; $q.Range('B:C').ColumnWidth=14
  $s.Range('A2').Formula2='Sales'; $r.Range('A2').Formula2='Rates'; foreach($w in $s,$r){ $w.Range('A2').Font.Bold=$true; $w.Range('A:D').ColumnWidth=13 }
  Put $r 'A4' @(@('Product','Cost','Price'),@('Desk',180,320),@('Chair',60,110),@('Lamp',15,35),@('Shelf',40,85)); Head $r.Range('A4:C4'); $r.Range('B5:C8').NumberFormat='$#,##0'
  $reg='East','West','North'; $pr='Desk','Chair','Lamp','Chair','Desk','Shelf','Chair','Lamp','Desk','Chair','Shelf','Lamp'; $u=4,12,30,9,3,14,25,8,5,11,40,6
  $rows=@(,@('Month','Region','Product','Units')); for($i=0;$i -lt 12;$i++){ $rows+=,@("'2026-$('{0:00}' -f ($i+1))",$reg[$i%3],$pr[$i],$u[$i]) }; Put $s 'A4' $rows; Head $s.Range('A4:D4')
  Open-AddIn; [void](FJ 'OV_Test_Keep'); $xl.Left=-2500; $xl.Visible=$true; $xl.WindowState=-4143; $xl.Left=-2500; $xl.Width=600; $xl.Height=700
  $dpi=[N]::GetDpiForWindow([IntPtr]$xl.Hwnd)/96; $top=[IntPtr]$xl.Hwnd
  function Px($c){ $p=$xl.ActiveWindow.ActivePane; $w=[N]::Rect($top); @(($p.PointsToScreenPixelsX($c.Left)-$w.L),($p.PointsToScreenPixelsY($c.Top)-$w.T),($p.PointsToScreenPixelsX($c.Left+$c.Width)-$w.L),($p.PointsToScreenPixelsY($c.Top+$c.Height)-$w.T)) }
  $script:cut=$null; $wide=[int](780*$dpi)
  function Grab($name){ $f="$tmp\$name.png"; Shot $f 2000; if(-not $cut){ $script:cut=[N]::Rect([N]::Child($top,'EXCEL<')).T-[N]::Rect($top).T-5 }; $f }
  function Frame($gif,$file,$list,$pos,$mouse,$ring,$say,$ms,$tall){
    $src=[Drawing.Image]::FromFile($file); $o=New-Object Drawing.Bitmap $wide,([int]$tall+36); $g=[Drawing.Graphics]::FromImage($o); $g.SmoothingMode='AntiAlias'; $g.TextRenderingHint='ClearTypeGridFit'; $g.Clear([Drawing.Color]::White)
    $g.DrawImage($src,(New-Object Drawing.Rectangle 0,0,$wide,$tall),(New-Object Drawing.Rectangle 9,$cut,$wide,$tall),'Pixel'); $src.Dispose()
    if($list){ $l=[Drawing.Image]::FromFile($list); $x=$pos[0]-9; $y=$pos[3]-$cut+1; $path=New-Object Drawing.Drawing2D.GraphicsPath; $d=16; $path.AddArc($x,$y,$d,$d,180,90); $path.AddArc($x+$l.Width-$d-1,$y,$d,$d,270,90); $path.AddArc($x+$l.Width-$d-1,$y+$l.Height-$d-1,$d,$d,0,90); $path.AddArc($x,$y+$l.Height-$d-1,$d,$d,90,90); $path.CloseFigure()
      $br=New-Object Drawing.TextureBrush $l; $br.TranslateTransform($x,$y); $g.FillPath($br,$path); $g.DrawPath((New-Object Drawing.Pen ([Drawing.Color]::FromArgb(190,194,200))),$path); $br.Dispose(); $l.Dispose() }
    if($mouse){ $x=$mouse[0]-9; $y=$mouse[1]-$cut; if($ring){ $g.FillEllipse((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(90,230,126,0))),$x-14,$y-14,28,28) }
      $p=@(0,0,0,17,4,13,7,20,10,19,7,12,12,12); $pts=for($i=0;$i -lt 14;$i+=2){ New-Object Drawing.PointF ($x+$p[$i]),($y+$p[$i+1]) }; $g.FillPolygon([Drawing.Brushes]::White,[Drawing.PointF[]]$pts); $g.DrawPolygon([Drawing.Pens]::Black,[Drawing.PointF[]]$pts) }
    $g.FillRectangle((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(36,36,36))),0,$tall,$wide,36); $g.DrawString($say,(New-Object Drawing.Font 'Segoe UI',15,([Drawing.FontStyle]::Regular),([Drawing.GraphicsUnit]::Pixel)),[Drawing.Brushes]::White,12,$tall+7)
    $gif.Add($o,$ms); $script:fr++; $o.Save("$tmp\$($script:nm)-{0:00}.png" -f $script:fr); $g.Dispose(); $o.Dispose() }
  # $steps: line in the list, text, time. $go: the line to jump to.
  function Story($nm,$cell,$steps,$go,$goText,$end,$tall){
    $script:nm=$nm; $script:fr=0; $gif=New-Object Gif; $c=$q.Range($cell); $b.Activate(); $q.Activate(); [void](FJ 'FJ_HideReturn'); [void]$q.Range('E2').Select(); $xl.FormulaBarHeight=$(if($c.Formula2.Length -gt 90){3}else{1}); Start-Sleep -Milliseconds 700
    $start=Grab "$nm-start"; $pos=Px $c; $at=@([int]($pos[0]+45),[int](($pos[1]+$pos[3])/2)); [void]$c.Select(); Start-Sleep -Milliseconds 400; $on=Grab "$nm-on"
    Frame $gif $start $null $pos @(($at[0]+120),($at[1]+90)) $false 'Which cells does this number come from?' 1100 $tall
    Frame $gif $on $null $pos $at $false 'Double-click the formula' 600 $tall; Frame $gif $on $null $pos $at $true 'Double-click the formula' 350 $tall; Frame $gif $on $null $pos $at $false 'Double-click the formula' 120 $tall; Frame $gif $on $null $pos $at $true 'Double-click the formula' 300 $tall
    foreach($i in $steps){ [void](FJ 'FJ_Test_List' $c); [void](FJ 'OV_Prepare' $c.Formula2); [void](FJ 'FJ_Preview' $i[0]); Start-Sleep -Milliseconds 120; $f=Grab "$nm-s$($i[0])"; [void]$xl.Run("'$($b.Name)'!Pic",$cell,$i[0],"$tmp\$nm-l$($i[0]).bmp"); Frame $gif $f "$tmp\$nm-l$($i[0]).bmp" $pos $null $false $i[1] $i[2] $tall }
    $last="$tmp\$nm-s$go.png"; [void](FJ 'OV_Close'); [void](FJ 'FJ_Test_Go' $c $go); Start-Sleep -Milliseconds 700; $w=[N]::Rect($top); $k=[N]::Tops($id) | Where-Object { [N]::Txt($_) -like '*return*' } | Select-Object -First 1
    $u=Px $xl.Selection.Areas.Item(1); [void][Mv]::SetWindowPos($k,[IntPtr]::Zero,($w.L+$u[0]),($w.T+$u[3]+2),0,0,0x15); Start-Sleep -Milliseconds 200   # an off-screen window would leave it at the edge of the screen
    $f=Grab "$nm-there"; $e=[N]::Rect($k); $at=@([int](($e.L+$e.Rt)/2-$w.L),[int](($e.T+$e.B)/2-$w.T))
    Frame $gif $f $null $pos $null $false $goText 1700 $tall
    Frame $gif $f $null $pos @(($at[0]+110),($at[1]+80)) $false 'Click Return to go back' 500 $tall; Frame $gif $f $null $pos @(($at[0]+50),($at[1]+36)) $false 'Click Return to go back' 200 $tall; Frame $gif $f $null $pos $at $false 'Click Return to go back' 700 $tall; Frame $gif $f $null $pos $at $true 'Click Return to go back' 350 $tall
    [void](FJ 'FJ_Back'); Frame $gif $last "$tmp\$nm-l$go.bmp" $pos $null $false $end 2300 $tall
    $gif.Save("$OutDir\$nm.gif"); "$nm.gif $([int]((Get-Item "$OutDir\$nm.gif").Length/1kb)) KB, $($script:fr) frames" }
  Story 'simple' 'C4' @(@(1,'Each linked cell shows its name in the function',1500),@(2,'The part you are on lights up in the formula',1100),@(3,'The part you are on lights up in the formula',1100),@(4,'Output: the cell XLOOKUP picked',1700)) 4 'Press Enter to jump to it' 'Back where you were, with the list still open' ([int](330*$dpi))
  Story 'advanced' 'C5' @(@(1,'Each function has its own box, and the IF test is TRUE',1900),@(2,'SUMIFS: what it adds up',1200),@(4,'SUMIFS: its criteria',1200),@(7,'Rows added: only the rows that match',2000),@(11,'Output: the cell XLOOKUP picked',1600),@(12,'Grey: the branch that was not used',1700),@(7,'Rows added: only the rows that match',900)) 7 'Press Enter to see those rows' 'Back where you were, with the list still open' ([int](655*$dpi))
  Read-Guard $guard
} catch { "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard } finally { Close-TestExcel }

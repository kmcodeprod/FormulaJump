# Makes the two animations on the project page from the add-in itself, in an off-screen Excel with made-up numbers.
# Look at the frames before publishing: pictures can't be checked by the privacy test. The title bar and tabs are cut off.
param([string]$OutDir=(Join-Path (Split-Path $PSScriptRoot) 'docs'))
. "$PSScriptRoot\common.ps1"
[void][N]::SetProcessDpiAwarenessContext([IntPtr](-4))
Add-Type -ReferencedAssemblies System.Drawing @"
using System; using System.IO; using System.Drawing; using System.Drawing.Drawing2D; using System.Collections.Generic; using System.Drawing.Imaging; using System.Runtime.InteropServices;
public static class Mv { [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int w, int c, int flags); }
// Each frame stores only the pixels that changed, with its own colours, so nothing is lost and the mouse can move smoothly.
public class Film {
 BinaryWriter o; int w,h; int[] prev; Bitmap scene; public double X,Y; public int Frames; public double Seconds; public int MostColours; string keep; double lastKeep=-9;
 public Film(string path,int width,int height,string keepAs){ w=width; h=height; keep=keepAs; o=new BinaryWriter(File.Create(path)); o.Write(System.Text.Encoding.ASCII.GetBytes("GIF89a")); o.Write((short)w); o.Write((short)h); o.Write((byte)0x70); o.Write((short)0);
  o.Write(new byte[]{0x21,0xFF,11}); o.Write(System.Text.Encoding.ASCII.GetBytes("NETSCAPE2.0")); o.Write(new byte[]{3,1,0,0,0}); }
 public void Scene(Bitmap b){ scene=b; }
 static double Ease(double t){ return t<0.5?4*t*t*t:1-Math.Pow(-2*t+2,3)/2; }
 public void Hold(int ms){ Shot(ms,-1); }
 // Glides to a point. The scenes change on the way as the mouse enters each line.
 public void Glide(double x,double y,int ms,Bitmap next,double from,double to){ double x0=X,y0=Y; int n=Math.Max(2,ms/40); for(int i=1;i<=n;i++){ double e=Ease((double)i/n); X=x0+(x-x0)*e; Y=y0+(y-y0)*e; if(next!=null&&Y>=from&&Y<=to) scene=next; Shot(40,-1); } if(next!=null) scene=next; }
 public void Click(){ for(int i=0;i<=5;i++) Shot(40,i); }
 void Shot(int ms,int ring){
  using(var b=new Bitmap(w,h,PixelFormat.Format32bppRgb)){ using(var g=Graphics.FromImage(b)){ g.DrawImageUnscaled(scene,0,0); g.SmoothingMode=SmoothingMode.AntiAlias; g.PixelOffsetMode=PixelOffsetMode.HighQuality; float x=(float)X,y=(float)Y;
    if(ring>=0){ float r=5+ring*3; using(var f=new SolidBrush(Color.FromArgb(120-ring*20,230,126,0))) g.FillEllipse(f,x-r,y-r,2*r,2*r); }
    float[] p={0,0,0,17,4,13,7,20,10,19,7,12,12,12}; var q=new PointF[7]; for(int i=0;i<7;i++) q[i]=new PointF(x+p[2*i]*1.15f,y+p[2*i+1]*1.15f); g.FillPolygon(Brushes.White,q); using(var pen=new Pen(Color.Black,1.2f)) g.DrawPolygon(pen,q); }
   if(keep!=null&&(ms>300||Seconds-lastKeep>1.5)){ b.Save(keep+"-"+Frames.ToString("000")+".png"); lastKeep=Seconds; }
   Write(b,ms); } }
 void Write(Bitmap b,int ms){ var d=b.LockBits(new Rectangle(0,0,w,h),ImageLockMode.ReadOnly,PixelFormat.Format32bppRgb); var a=new int[w*h]; Marshal.Copy(d.Scan0,a,0,a.Length); b.UnlockBits(d); for(int i=0;i<a.Length;i++) a[i]&=0xFFFFFF;
  int l=w,t=h,r=-1,m=-1; for(int y=0;y<h;y++) for(int x=0;x<w;x++) if(prev==null||a[y*w+x]!=prev[y*w+x]){ if(x<l)l=x; if(x>r)r=x; if(y<t)t=y; if(y>m)m=y; } if(r<0){ l=t=r=m=0; }
  var n=new Dictionary<int,int>(); for(int y=t;y<=m;y++) for(int x=l;x<=r;x++){ int c=a[y*w+x]; if(prev!=null&&c==prev[y*w+x]) continue; int k; n.TryGetValue(c,out k); n[c]=k+1; }
  MostColours=Math.Max(MostColours,n.Count); var keys=new List<int>(n.Keys); keys.Sort((x,y)=>n[y].CompareTo(n[x])); var pal=new List<int>(); // entry 0 is see-through
  if(keys.Count<=255) pal.AddRange(keys); else { foreach(var c in keys){ if(pal.Count==255) break; bool ok=true; if(pal.Count>60) foreach(var p in pal) if(D(c,p)<=90){ ok=false; break; } if(ok) pal.Add(c); } }
  var map=new Dictionary<int,byte>(); foreach(var c in keys){ int best=0,bd=int.MaxValue; for(int i=0;i<pal.Count;i++){ int e=D(c,pal[i]); if(e<bd){ bd=e; best=i; if(e==0) break; } } map[c]=(byte)(best+1); }
  int bits=2; while((1<<bits)<pal.Count+1) bits++;
  o.Write(new byte[]{0x21,0xF9,4,5}); o.Write((short)(ms/10)); o.Write((byte)0); o.Write((byte)0); o.Write((byte)0x2C); o.Write((short)l); o.Write((short)t); o.Write((short)(r-l+1)); o.Write((short)(m-t+1)); o.Write((byte)(0x80|(bits-1)));
  for(int i=0;i<(1<<bits);i++){ int c=i>0&&i<=pal.Count?pal[i-1]:0; o.Write((byte)(c>>16)); o.Write((byte)(c>>8)); o.Write((byte)c); }
  var px=new List<byte>(); for(int y=t;y<=m;y++) for(int x=l;x<=r;x++){ int c=a[y*w+x]; px.Add(prev!=null&&c==prev[y*w+x]?(byte)0:map[c]); } Lzw(px,bits); prev=a; Frames++; Seconds+=ms/1000.0; }
 static int D(int a,int b){ int r=((a>>16)&255)-((b>>16)&255),g=((a>>8)&255)-((b>>8)&255),l=(a&255)-(b&255); return r*r+2*g*g+l*l; }
 void Lzw(List<byte> px,int min){ o.Write((byte)min); var z=new List<byte>(); int clear=1<<min,acc=0,have=0,size=min+1,next=clear+2; var dic=new Dictionary<int,int>();
  Action<int> put=c=>{ acc|=c<<have; have+=size; while(have>=8){ z.Add((byte)acc); acc>>=8; have-=8; } };
  put(clear); int cur=px[0]; for(int i=1;i<px.Count;i++){ int key=(cur<<8)|px[i],v; if(dic.TryGetValue(key,out v)){ cur=v; continue; } put(cur); dic[key]=next++; if(next-1==(1<<size)&&size<12) size++; if(next==4096){ put(clear); dic.Clear(); size=min+1; next=clear+2; } cur=px[i]; }
  put(cur); if(next==(1<<size)&&size<12) size++; put(clear+1); if(have>0) z.Add((byte)acc); for(int i=0;i<z.Count;i+=255){ int n=Math.Min(255,z.Count-i); o.Write((byte)n); o.Write(z.GetRange(i,n).ToArray()); } o.Write((byte)0); }
 public void Close(){ o.Write((byte)0x3B); o.Dispose(); }
 // Top and bottom of the highlighted line in a picture of the list.
 public static int[] Lit(Bitmap b){ int t=-1,m=-1,c=Color.FromArgb(252,221,189).ToArgb(); for(int y=0;y<b.Height;y++){ int k=0; for(int x=0;x<b.Width;x++) if(b.GetPixel(x,y).ToArgb()==c) k++; if(k>40){ if(t<0) t=y; m=y; } } return new[]{t,m}; }
}
"@
$tmp="$files\anim"; if(-not (Test-Path $tmp)){ [void](New-Item -ItemType Directory $tmp) }; Get-ChildItem $tmp -File | Remove-Item
New-TestExcel 100
try {
  $xl.SheetsInNewWorkbook=1; $b=$xl.Workbooks.Add(); $q=$b.Worksheets.Item(1); $q.Name='Quote'; $s=$b.Worksheets.Add([Type]::Missing,$q); $s.Name='Sales'; $r=$b.Worksheets.Add([Type]::Missing,$s); $r.Name='Products'
  $m=$b.VBProject.VBComponents.Add(1); $m.CodeModule.AddFromString("Public Sub Pic(ByVal a As String, ByVal i As Long, ByVal f As String)`r`nSavePicture Application.Run(""'FormulaJump.xlam'!FJ_Test_Picture"", ThisWorkbook.Worksheets(1).Range(a), i, 0), f`r`nEnd Sub")
  function Put($w,$at,$rows){ for($i=0;$i -lt $rows.Count;$i++){ for($j=0;$j -lt $rows[$i].Count;$j++){ $w.Range($at).Offset($i,$j).Formula2=[string]$rows[$i][$j] } } }
  function Head($x){ $x.Font.Bold=$true; $x.Interior.Color=0x5B3A1F; $x.Font.Color=0xFFFFFF }
  Put $q 'B2' @(@('Region','East'),@('Product code','P-02'),@('Price','=XLOOKUP(C3,Products!A5:A8,Products!C5:C8)'),@('Units sold','=IF(C2="All",SUM(Sales!D5:D16),SUMIFS(Sales!D5:D16,Sales!B5:B16,C2,Sales!C5:C16,XLOOKUP(C3,Products!A5:A8,Products!B5:B8)))'))
  $q.Range('C4').NumberFormat='$#,##0'; $q.Range('C2:C5').HorizontalAlignment=-4152; $q.Range('B4:C5').Font.Bold=$true; $q.Range('A:A').ColumnWidth=3; $q.Range('B:C').ColumnWidth=14
  $s.Range('A2').Formula2='Sales'; $r.Range('A2').Formula2='Products'; foreach($w in $s,$r){ $w.Range('A2').Font.Bold=$true; $w.Range('A:D').ColumnWidth=13 }
  Put $r 'A4' @(@('Code','Product','Price'),@('P-01','Desk',320),@('P-02','Chair',110),@('P-03','Lamp',35),@('P-04','Shelf',85)); Head $r.Range('A4:C4'); $r.Range('C5:C8').NumberFormat='$#,##0'
  $reg='East','West','North'; $pr='Desk','Chair','Lamp','Chair','Desk','Shelf','Chair','Lamp','Desk','Chair','Shelf','Lamp'; $u=4,12,30,9,3,14,25,8,5,11,40,6
  $rows=@(,@('Month','Region','Product','Units')); for($i=0;$i -lt 12;$i++){ $rows+=,@("'2026-$('{0:00}' -f ($i+1))",$reg[$i%3],$pr[$i],$u[$i]) }; Put $s 'A4' $rows; Head $s.Range('A4:D4')
  Open-AddIn; [void](FJ 'OV_Test_Keep'); $xl.WindowState=-4143; $xl.Left=-2500; $xl.Visible=$true; $xl.WindowState=-4143; $xl.Left=-2500; $xl.Width=600; $xl.Height=700
  $dpi=[N]::GetDpiForWindow([IntPtr]$xl.Hwnd)/96; $top=[IntPtr]$xl.Hwnd; $wide=[int](780*$dpi); $script:cut=$null
  # Left, top, right and bottom of a cell in the finished picture.
  function Px($c){ $p=$xl.ActiveWindow.ActivePane; $w=[N]::Rect($top); @(($p.PointsToScreenPixelsX($c.Left)-$w.L-9),($p.PointsToScreenPixelsY($c.Top)-$w.T-$cut),($p.PointsToScreenPixelsX($c.Left+$c.Width)-$w.L-9),($p.PointsToScreenPixelsY($c.Top+$c.Height)-$w.T-$cut)) }
  function Grab($name){ $f="$tmp\raw-$name.png"; Shot $f 2000; if(-not $cut){ $script:cut=[N]::Rect([N]::Child($top,'EXCEL<')).T-[N]::Rect($top).T-5 }; $f }
  $grey=[Drawing.Color]::FromArgb(190,194,200)
  function Scene($file,$list,$at,$say,$tall){
    $src=[Drawing.Image]::FromFile($file); $o=New-Object Drawing.Bitmap $wide,([int]$tall+38); $g=[Drawing.Graphics]::FromImage($o); $g.SmoothingMode='AntiAlias'; $g.TextRenderingHint='ClearTypeGridFit'; $g.Clear([Drawing.Color]::White)
    $g.DrawImage($src,(New-Object Drawing.Rectangle 0,0,$wide,$tall),(New-Object Drawing.Rectangle 9,$cut,$wide,$tall),'Pixel'); $src.Dispose()
    if($list){ $x=$at[0]; $y=$at[1]; $d=16; $e=$x+$list.Width-$d-1; $f=$y+$list.Height-$d-1; $path=New-Object Drawing.Drawing2D.GraphicsPath; $path.AddArc($x,$y,$d,$d,180,90); $path.AddArc($e,$y,$d,$d,270,90); $path.AddArc($e,$f,$d,$d,0,90); $path.AddArc($x,$f,$d,$d,90,90); $path.CloseFigure()
      $br=New-Object Drawing.TextureBrush $list; $br.TranslateTransform($x,$y); $g.FillPath($br,$path); $g.DrawPath((New-Object Drawing.Pen $grey),$path); $br.Dispose() }
    $g.FillRectangle((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(36,36,36))),0,$tall,$wide,38); $g.DrawString($say,(New-Object Drawing.Font 'Segoe UI',16,([Drawing.FontStyle]::Regular),([Drawing.GraphicsUnit]::Pixel)),[Drawing.Brushes]::White,12,$tall+7)
    $g.Dispose(); $o }
  # Goes to a line of the list and pictures the place with its Return button, then comes back.
  function Visit($nm,$c,$i,$text,$tall){
    $b.Activate(); $q.Activate(); [void]$c.Select(); [void](FJ 'FJ_Test_Go' $c $i); Start-Sleep -Milliseconds 600
    $k=[N]::Tops($id) | Where-Object { [N]::Txt($_) -like '*return*' } | Select-Object -First 1; $n=$xl.Selection.Areas.Count; $e=Px $xl.Selection.Areas.Item($n); $w=[N]::Rect($top)
    [void][Mv]::SetWindowPos($k,[IntPtr]::Zero,($w.L+9+$e[0]),($w.T+$cut+$e[3]+2),0,0,0x15); Start-Sleep -Milliseconds 200      # an off-screen window would leave it at the edge of the screen
    $f=Grab "$nm-there$i"; $z=[N]::Rect($k); $v=@{ There=(Scene $f $null $null $text $tall); Leave=(Scene $f $null $null 'Click Return to go back' $tall); X=($z.L+$z.Rt)/2-$w.L-9; Y=($z.T+$z.B)/2-$w.T-$cut }
    [void](FJ 'FJ_Back'); $v }
  function Play($film,$v,$back,$ms){ $film.Click(); $film.Scene($v.There); $film.Hold($ms); $film.Scene($v.Leave); $film.Glide($v.X,$v.Y,900,$null,0,0); $film.Hold(450); $film.Click(); $film.Scene($back) }
  # $also: another line that is clicked on the way, and what is said there.
  # $says: what is said about each line of the list, with the time to read it. The last line is the one gone to.
  function Story($nm,$cell,$first,$says,$goText,$also,$alsoText,$tall){
    $c=$q.Range($cell); $go=$says.Count; $b.Activate(); $q.Activate(); [void](FJ 'FJ_HideReturn'); [void]$q.Range('E2').Select(); $xl.FormulaBarHeight=$(if($c.Formula2.Length -gt 90){3}else{1}); Start-Sleep -Milliseconds 600
    $f0=Grab "$nm-start"; $pos=Px $c; $at=@($pos[0],($pos[3]+1)); [void]$c.Select(); Start-Sleep -Milliseconds 300; $f1=Grab "$nm-on"
    $start=Scene $f0 $null $null $first $tall; $on=Scene $f1 $null $null 'Double-click the formula' $tall; $steps=@()
    [void](FJ 'FJ_Test_List' $c); [void](FJ 'OV_Prepare' $c.Formula2)
    for($i=1;$i -le $go;$i++){ [void](FJ 'FJ_Preview' $i); Start-Sleep -Milliseconds 90; $f=Grab "$nm-$i" ; $l="$tmp\raw-$nm-$i.bmp"; [void]$xl.Run("'$($b.Name)'!Pic",$cell,$i,$l); $p=[Drawing.Image]::FromFile($l); $k=New-Object Drawing.Bitmap $p; $p.Dispose(); $y=[Film]::Lit($k)
      $steps+=@{ Scene=(Scene $f $k $at $says[$i-1][0] $tall); From=$at[1]+$y[0]; To=$at[1]+$y[1]; Wide=$k.Width; Ms=$says[$i-1][1] }; if($i -eq $go){ $back=Scene $f $k $at 'Back on the list. Click any line to go to its cells' $tall }; if($i -eq $also){ $again=Scene $f $k $at 'Back on the list, for the next line' $tall }
      [void](FJ 'FJ_Test_List' $c); [void](FJ 'OV_Prepare' $c.Formula2) }
    [void](FJ 'OV_Close'); $one=Visit $nm $c $also $alsoText $tall; $end=Visit $nm $c $go $goText $tall
    # the film
    $m=New-Object Film "$OutDir\$nm.gif",$wide,([int]$tall+38),"$tmp\$nm"; $m.X=$pos[2]+190; $m.Y=$pos[3]+150; $m.Scene($start); $m.Hold(1200)
    $m.Glide(($pos[0]+$pos[2])/2,($pos[1]+$pos[3])/2,900,$null,0,0); $m.Hold(200); $m.Scene($on); $m.Click(); $m.Click(); $m.Scene($steps[0].Scene); $m.Hold(500)
    $mx=$at[0]+$steps[0].Wide*0.73
    foreach($i in $steps){ $m.Glide($mx,($i.From+$i.To)/2-3,$(if($i -eq $steps[0]){600}else{440}),$i.Scene,$i.From,$i.To); $m.Hold($i.Ms); if($i -eq $steps[$also-1]){ Play $m $one $again 1700; $m.Hold(900) } }
    Play $m $end $back 2200; $m.Hold(2600); $m.Close()
    "$nm.gif $([int]((Get-Item "$OutDir\$nm.gif").Length/1kb)) KB, $($m.Frames) frames, $([int]$m.Seconds) seconds, most colours in a frame $($m.MostColours)" }
  Story 'simple' 'C4' 'Where does this price come from?' @(@('lookup_value: the code to find',1500),@('lookup_array is on another sheet. Click the line to go there',2000),@('return_array: where the answer is',1500),@('Output: the cell XLOOKUP picked. Click to go there',2000)) 'Here is the price' 2 'These are the codes XLOOKUP searches' ([int](330*$dpi))
  Story 'advanced' 'C5' 'Where does this number come from?' @(@('IF: the region is not "All", so the test is FALSE',2000),@('Grey: this SUM was not used',1800),@('SUMIFS: the units to add up',1500),@('SUMIFS: first, search the regions. Click to see them',2000),@('SUMIFS: for this region',1500),@('SUMIFS: then, search the products',1500),@('XLOOKUP is inside SUMIFS, so its box is inside too',2100),@('XLOOKUP: search for the code here',1500),@('XLOOKUP: and take the product name from here',1500),@('Output: the cell XLOOKUP picked, Chair',1800),@('Rows added: only the rows that match. Click to see them',2200)) 'These three rows were added up' 4 'These are the regions SUMIFS searches' ([int](655*$dpi))
  Read-Guard $guard
} catch { "ERROR: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"; Read-Guard $guard } finally { Close-TestExcel }

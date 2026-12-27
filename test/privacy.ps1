# RULE 2: nothing personal, and nothing about the computer, may reach GitHub. Do not weaken this test.
# The details to look for are read from this PC while it runs. They are never written in this file or printed.
#   privacy.ps1            checks the project files, the add-in and the whole version history
#   privacy.ps1 -Public    also downloads and checks what is on GitHub now, including releases
param([switch]$Public, [string]$Repo = 'kmcodeprod/FormulaJump')
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$script:pass = 0; $script:fail = 0
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
Add-Type @"
using System; using System.Collections.Generic; using System.IO; using System.Text;
// Reads every stream in an Office binary file and unpacks compressed VBA code, which a plain search can't see.
public static class Ole {
  static byte[] d; static int ss; static List<uint> fat;
  static uint U(int o){ return BitConverter.ToUInt32(d,o); }
  static byte[] Chain(uint s){ var m=new MemoryStream(); int n=0; while(s<0xFFFFFFFA && n++<fat.Count){ int o=(int)(s+1)*ss; if(o>=d.Length) break; m.Write(d,o,Math.Min(ss,d.Length-o)); s=fat[(int)s]; } return m.ToArray(); }
  public static List<KeyValuePair<string,byte[]>> Streams(byte[] data){
    d=data; ss=1<<BitConverter.ToUInt16(d,30); fat=new List<uint>(); var difat=new List<uint>();
    for(int i=0;i<109;i++) difat.Add(U(76+4*i));
    uint x=U(68); int guard=0; while(x<0xFFFFFFFA && guard++<1000){ int o=(int)(x+1)*ss; for(int i=0;i<ss/4-1;i++) difat.Add(U(o+4*i)); x=U(o+ss-4); }
    foreach(uint f in difat) if(f<0xFFFFFFFA){ int o=(int)(f+1)*ss; for(int i=0;i<ss/4;i++) fat.Add(U(o+4*i)); }
    byte[] dir=Chain(U(48)), mf=Chain(U(60)); uint cut=U(56); byte[] mini=null; var r=new List<KeyValuePair<string,byte[]>>();
    for(int p=0;p+128<=dir.Length;p+=128){ int t=dir[p+66]; int nl=BitConverter.ToUInt16(dir,p+64); if(t==0||nl<2) continue;
      string name=Encoding.Unicode.GetString(dir,p,nl-2); uint st=BitConverter.ToUInt32(dir,p+116); int size=(int)BitConverter.ToUInt32(dir,p+120);
      if(t==5){ mini=Chain(st); continue; } if(t!=2) continue; byte[] b;
      if(size>=cut) b=Chain(st); else { var m=new MemoryStream(); int g=0; while(st<0xFFFFFFFA && g++<100000 && (st+1)*64<=mini.Length){ m.Write(mini,(int)st*64,64); st=BitConverter.ToUInt32(mf,(int)st*4); } b=m.ToArray(); }
      if(b.Length>size) Array.Resize(ref b,size); r.Add(new KeyValuePair<string,byte[]>(name,b)); }
    return r; }
  public static string Unpack(byte[] b){ var all=new StringBuilder();
    for(int s=0;s+3<b.Length;s++){ if(b[s]!=1||((b[s+2]>>4)&7)!=3) continue; int end; var t=Try(b,s,out end); if(t!=null&&t.Length>20){ all.Append(t).Append('\n'); s=end-1; } } return all.ToString(); }
  static string Try(byte[] b,int s,out int end){ var o=new List<byte>(); int p=s+1; end=p;
    while(p+2<=b.Length){ int h=b[p]|b[p+1]<<8; if(((h>>12)&7)!=3) break; int stop=Math.Min(b.Length,p+(h&0xFFF)+3); bool comp=(h&0x8000)!=0; p+=2; int c0=o.Count;
      if(!comp){ while(p<stop) o.Add(b[p++]); }
      else while(p<stop){ int fl=b[p++]; for(int i=0;i<8&&p<stop;i++){ if((fl>>i&1)==0){ o.Add(b[p++]); continue; }
        if(p+1>=b.Length) return null; int tk=b[p]|b[p+1]<<8; p+=2; int diff=o.Count-c0, bits=4; while((1<<bits)<diff) bits++;
        int len=(tk&(0xFFFF>>bits))+3, off=(tk>>(16-bits))+1; if(off>diff) return null; for(int k=0;k<len;k++) o.Add(o[o.Count-off]); } }
      end=p; }
    return o.Count==0?null:Encoding.GetEncoding(28591).GetString(o.ToArray()); }
}
"@

# --- What to look for ---
$generic = 'user','users','owner','admin','administrator','windows','microsoft','desktop','laptop','default','public','excel','office','workgroup','name','computer','gmail','hotmail','outlook','live','icloud','yahoo'
$secret = @{}
function Secret($kind, $value) { $v = "$value".Trim(); if ($v.Length -ge 4 -and $generic -notcontains $v.ToLower()) { $script:secret[$v.ToLower()] = $kind } }
function Person($kind, $value) { Secret $kind $value; foreach ($w in ("$value" -split '[\s,._@-]+')) { Secret $kind $w } }
Person 'Windows user name' $env:USERNAME
Secret 'computer name' $env:COMPUTERNAME
Secret 'domain name' $env:USERDOMAIN
Person 'user folder' (Split-Path $env:USERPROFILE -Leaf)
Person 'registered owner' (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion').RegisteredOwner
Secret 'machine id' (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Cryptography' -ErrorAction SilentlyContinue).MachineGuid
Secret 'Windows account id' ([Security.Principal.WindowsIdentity]::GetCurrent().User.Value)
Person 'Office user name' (Get-ItemProperty 'HKCU:\Software\Microsoft\Office\Common\UserInfo' -ErrorAction SilentlyContinue).UserName
foreach ($k in Get-ChildItem 'HKCU:\Software\Microsoft\Office\16.0\Common\Identity\Identities' -ErrorAction SilentlyContinue) {
  $i = Get-ItemProperty $k.PSPath
  Person 'Office account name' $i.FriendlyName
  if ("$($i.EmailAddress)" -match '^(.+)@([^.]+)') { Secret 'email' $i.EmailAddress; Secret 'email name' $Matches[1]; Secret 'email domain' $Matches[2] }
}
foreach ($n in [Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()) {
  $mac = $n.GetPhysicalAddress().ToString()
  if ($mac.Length -eq 12 -and $mac -ne '000000000000') { Secret 'network card id' $mac; Secret 'network card id' (($mac -split '(..)' | Where-Object { $_ }) -join '-'); Secret 'network card id' (($mac -split '(..)' | Where-Object { $_ }) -join ':') }
}
# Extra words, one per line, such as an employer or client. Kept inside .git, which is never uploaded.
$own = "$root\.git\private-words.txt"
if (Test-Path $own) { foreach ($w in Get-Content $own) { Secret 'private word' $w } }
$gitName = "$(git -C $root config user.name)".ToLower()
if ($gitName) { $secret.Remove($gitName) }      # the public GitHub name

$patterns = [ordered]@{
  'a user folder path'  = '(?i)[a-z]:[\\/]+users[\\/]+(?!p.?u.?b.?l.?i.?c\b|me\b|x\b|<|\$|%|\.\.\.)[\w.~-]+'
  'an email address'    = '(?i)\b[a-z0-9._%+-]+@(?!users\.noreply\.github\.com\b|example\.(com|org)\b)[a-z0-9-]+(\.[a-z0-9-]+)*\.(com|ca|org|net|io|co|fr|uk|edu|gov|biz|info)\b'
  'a SharePoint address'= '(?i)\b(?!contoso|example|tenant)[a-z0-9-]+\.sharepoint\.com|d\.docs\.live\.net/[0-9a-f]{12,}'
  'a computer name'     = '\b(DESKTOP|LAPTOP)-[A-Z0-9]{7}\b'
  'a secret key'        = '\b(gh[pousr]_[A-Za-z0-9]{30,}|github_pat_\w{30,}|sk-[A-Za-z0-9_-]{30,}|AKIA[0-9A-Z]{16})\b|BEGIN [A-Z ]*PRIVATE KEY'
}
# A very short computer or user name would match by chance, so look for it only as a whole word or in a network path.
$short = @($env:COMPUTERNAME, $env:USERNAME, $env:USERDOMAIN | Where-Object { $_ -and $_.Length -lt 4 } | Sort-Object -Unique | ForEach-Object { [regex]::Escape($_) }) -join '|'
$allowedMail = 'noreply@anthropic.com', 'git@github.com'

function Look($where, [string]$text) {
  $found = @(); $flat = $text.Replace("`0", ''); $low = $flat.ToLower()
  foreach ($s in $secret.Keys) { if ($low.Contains($s)) { $found += $secret[$s] } }
  foreach ($p in $patterns.Keys) { foreach ($m in [regex]::Matches($flat, $patterns[$p])) { if ($allowedMail -notcontains $m.Value.ToLower()) { $found += $p } } }
  if ($short) {
    $binary = $text.IndexOf([char]0) -ge 0
    if ($flat -match "(?i)\\\\($short)\\" -or (-not $binary -and $flat -cmatch "(?<![\w])($short)(?![\w])")) { $found += 'computer name' }
  }
  if ($found) { $script:fail++; "FAIL  $where contains: $(($found | Sort-Object -Unique) -join ', ')" } else { $script:pass++ }
}
$latin = [Text.Encoding]::GetEncoding(28591)
function LookBytes($where, [byte[]]$b) {
  if ($b.Length -gt 8 -and $b[0] -eq 0x50 -and $b[1] -eq 0x4B) {                    # Office file or zip
    $z = New-Object IO.Compression.ZipArchive (New-Object IO.MemoryStream (,$b))
    foreach ($e in $z.Entries) { $m = New-Object IO.MemoryStream; $s = $e.Open(); $s.CopyTo($m); $s.Close(); LookBytes "$where > $($e.FullName)" $m.ToArray()
      if ($e.FullName -match 'printerSettings') { $script:fail++; "FAIL  $where contains printer details" } }
    return
  }
  if ($b.Length -gt 512 -and $b[0] -eq 0xD0 -and $b[1] -eq 0xCF) {                  # VBA project
    $code = ''
    foreach ($s in [Ole]::Streams($b)) { $u = [Ole]::Unpack($s.Value); $code += $u; Look "$where > $($s.Key)" ($s.Key + "`n" + $latin.GetString($s.Value)); Look "$where > $($s.Key) (code)" $u }
    if ($code -notmatch 'FJ_HandleDoubleClick') { $script:fail++; "FAIL  $where could not be unpacked, so it was not really checked" }
    return
  }
  if ($b.Length -gt 8 -and $b[0] -eq 0x89 -and $b[1] -eq 0x50) {                    # PNG: only picture data allowed, no notes
    $p = 8; $extra = @(); while ($p + 8 -le $b.Length) { $len = ($b[$p] * 16777216) + ($b[$p+1] * 65536) + ($b[$p+2] * 256) + $b[$p+3]; $t = $latin.GetString($b, $p + 4, 4); if ('IHDR','PLTE','IDAT','IEND','sRGB','gAMA','pHYs','cHRM','tRNS','sBIT' -cnotcontains $t) { $extra += $t }; $p += 12 + $len }
    if ($extra) { $script:fail++; "FAIL  $where has hidden picture notes: $($extra -join ', ')" } else { $script:pass++ }
    return
  }
  Look $where $latin.GetString($b)
}
# Another test may have the file open.
function ReadShared($p) { $s = New-Object IO.FileStream($p, 'Open', 'Read', 'ReadWrite'); try { $m = New-Object IO.MemoryStream; $s.CopyTo($m); ,$m.ToArray() } finally { $s.Dispose() } }
function GitBytes($repo, $hash) {
  $i = New-Object Diagnostics.ProcessStartInfo 'git', "-C `"$repo`" cat-file blob $hash"; $i.RedirectStandardOutput = $true; $i.UseShellExecute = $false; $i.CreateNoWindow = $true
  $p = [Diagnostics.Process]::Start($i); $m = New-Object IO.MemoryStream; $p.StandardOutput.BaseStream.CopyTo($m); $p.WaitForExit(); ,$m.ToArray()
}
function LookHistory($label, $repo) {                                               # every version of every file
  $n = 0
  foreach ($line in git -C $repo rev-list --objects --all) { $h, $name = $line -split ' ', 2; if ($name -and (git -C $repo cat-file -t $h) -eq 'blob') { LookBytes "$label $name ($($h.Substring(0,7)))" (GitBytes $repo $h); $n++ } }
  Look "$label file names" ((git -C $repo log --all --name-only --format=) -join "`n")
  Look "$label commit names and messages" ((git -C $repo log --all --format='%an %ae %cn %ce %B') -join "`n")
  foreach ($m in git -C $repo log --all --format='%ae%n%ce' | Sort-Object -Unique) { if ($m -notmatch '@users\.noreply\.github\.com$|^noreply@github\.com$') { $script:fail++; "FAIL  $label has a commit with a real email address" } }
  $zones = @(git -C $repo log --all --format='%ad%n%cd' --date=format:%z | Sort-Object -Unique | Where-Object { $_ -ne '+0000' })
  if ($zones) { "NOTE  $label commits show a time zone ($($zones -join ', '))" }
  if ($label -eq 'history:' -and (git -C $repo rev-parse --verify -q origin/main)) {
    if (git -C $repo log origin/main..HEAD --format='%ad%n%cd' --date=format:%z | Where-Object { $_ -ne '+0000' }) { $script:fail++; 'FAIL  a commit that is not on GitHub yet shows the local time zone: commit with TZ=UTC0' }
  }
  "$label versions of files checked: $n"
}

# --- The scanner has to catch planted details, or a pass means nothing ---
$before = $script:fail; $hits = 0
$plant = @("C:\Users\$env:USERNAME\file.xlsx", "made on $env:COMPUTERNAME today", ('someone' + '@company.com'), ('https://firm-my.' + 'sharepoint.com/x'), ('ghp_' + ('a' * 36)), (($env:USERNAME.ToCharArray()) -join "`0"))
$n = 0; foreach ($x in $plant) { $n++; if (Look 'planted' $x) { $hits++ } else { "NOTE  planted detail $n was missed" } }
$script:fail = $before
if ($hits -eq $plant.Count) { $script:pass++ } else { $script:fail++; "FAIL  the scanner missed $($plant.Count - $hits) planted details" }

# --- The project as it would be uploaded ---
foreach ($f in git -C $root ls-files --cached --others --exclude-standard) { $p = Join-Path $root $f; if (Test-Path -LiteralPath $p) { LookBytes $f (ReadShared $p) } }
if (Test-Path "$root\FormulaJump.xlam") { LookBytes 'FormulaJump.xlam' (ReadShared "$root\FormulaJump.xlam") }
LookHistory 'history:' $root

if ($Public) {
  $tmp = Join-Path $env:TEMP "fj-privacy-$PID"; [void](New-Item -ItemType Directory $tmp)
  try {
    cmd /c "git clone -q --mirror https://github.com/$Repo.git `"$tmp\repo`" 2>nul"
    if ($LASTEXITCODE) { throw 'Could not download the public repository.' }
    LookHistory 'GitHub:' "$tmp\repo"
    foreach ($r in (gh api "repos/$Repo/releases" | Out-String | ConvertFrom-Json)) { Look "GitHub release $($r.tag_name) text" "$($r.name) $($r.body)"
      foreach ($a in $r.assets) { (New-Object Net.WebClient).DownloadFile($a.browser_download_url, "$tmp\asset"); LookBytes "GitHub release $($r.tag_name) $($a.name)" ([IO.File]::ReadAllBytes("$tmp\asset")) } }
    $i = gh api "repos/$Repo" | Out-String | ConvertFrom-Json; Look 'GitHub description' "$($i.description) $($i.homepage) $($i.topics -join ' ')"
    $u = gh api "users/$($i.owner.login)" | Out-String | ConvertFrom-Json; Look 'GitHub profile' "$($u.name) $($u.company) $($u.blog) $($u.location) $($u.email) $($u.bio) $($u.twitter_username)"
    foreach ($q in "repos/$Repo/issues?state=all", "repos/$Repo/issues/comments", "repos/$Repo/pulls/comments") { Look "GitHub $q" (gh api $q | Out-String) }
  } finally { Remove-Item $tmp -Recurse -Force }
}
"privacy: $($secret.Count) private details searched for, $pass passed, $fail failed"
if ($fail) { exit 1 }

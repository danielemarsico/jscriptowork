# Runs a command in its own console, types answers when prompts appear, saves the screen.
param($Cmd, $AnswersFile, $Out)
Add-Type @"
using System; using System.Text; using System.Runtime.InteropServices;
public static class C {
 [DllImport("kernel32")] public static extern bool FreeConsole();
 [DllImport("kernel32",SetLastError=true)] public static extern bool AttachConsole(uint p);
 [DllImport("kernel32",CharSet=CharSet.Unicode,SetLastError=true)] static extern IntPtr CreateFileW(string n,uint a,uint s,IntPtr x,uint d,uint f,IntPtr t);
 [StructLayout(LayoutKind.Explicit,Size=20)] public struct R { [FieldOffset(0)] public ushort T; [FieldOffset(4)] public int Down; [FieldOffset(8)] public ushort Rep; [FieldOffset(10)] public ushort VK; [FieldOffset(12)] public ushort SC; [FieldOffset(14)] public ushort Ch; [FieldOffset(16)] public uint Ctl; }
 [DllImport("kernel32",SetLastError=true)] static extern bool WriteConsoleInputW(IntPtr h,R[] r,uint n,out uint w);
 [DllImport("kernel32",CharSet=CharSet.Unicode)] static extern bool ReadConsoleOutputCharacterW(IntPtr h,StringBuilder b,uint n,uint c,out uint r);
 [StructLayout(LayoutKind.Sequential)] struct I { public short W,H,CX,CY; public ushort A; public short L,T,Rt,B,MW,MH; }
 [DllImport("kernel32")] static extern bool GetConsoleScreenBufferInfo(IntPtr h,out I i);
 static IntPtr Open(string n){ return CreateFileW(n,0xC0000000,3,IntPtr.Zero,3,0,IntPtr.Zero); }
 public static void Type(string s){ var h=Open("CONIN$"); foreach(char c in s){ var r=new R[2]; for(int i=0;i<2;i++){ r[i].T=1; r[i].Down=1-i; r[i].Rep=1; r[i].VK=(ushort)(c=='\r'?13:0); r[i].Ch=c; } uint w; WriteConsoleInputW(h,r,2,out w);} }
 public static string Screen(){ var h=Open("CONOUT$"); I i; GetConsoleScreenBufferInfo(h,out i); var o=new StringBuilder(); for(int y=0;y<=i.CY;y++){ var b=new StringBuilder(i.W+1); uint r; ReadConsoleOutputCharacterW(h,b,(uint)i.W,(uint)(y<<16),out r); o.AppendLine(b.ToString(0,Math.Min((int)r,b.Length)).TrimEnd()); } return o.ToString(); }
}
"@
$steps = Get-Content $AnswersFile -Raw | ConvertFrom-Json
$p = Start-Process cmd.exe -ArgumentList "/k $Cmd & echo SCRIPT-ENDED" -PassThru
Start-Sleep 1; [void][C]::FreeConsole(); $ok=[C]::AttachConsole($p.Id); $s=''
foreach ($st in $steps) {
  for ($n=0; $n -lt 100; $n++) { $s=[C]::Screen(); if (([regex]::Matches($s,[regex]::Escape($st.wait))).Count -ge $st.count) { break }; Start-Sleep -Milliseconds 300 }
  if ($n -ge 100) { $s += "`nHARNESS: never saw '$($st.wait)' x$($st.count)"; break }
  Start-Sleep 2; [C]::Type($st.type + "`r")
}
for ($n=0; $n -lt 50; $n++) { $s2=[C]::Screen(); if ($s2 -match '(?m)^SCRIPT-ENDED') { break }; Start-Sleep -Milliseconds 300 }
"attached: $ok`n$s2`n" + $(if ($s -match 'HARNESS.*') { $Matches[0] }) | Set-Content $Out
taskkill /f /t /pid $p.Id | Out-Null

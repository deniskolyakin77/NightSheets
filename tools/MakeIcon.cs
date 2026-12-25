using System;
using System.IO;
using System.Drawing;
using System.Drawing.Imaging;
using System.Collections.Generic;
using System.Runtime.InteropServices;
class MakeIcon
{
    [DllImport("user32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
    static extern IntPtr LoadImage(IntPtr module,string file,uint type,int x,int y,uint flags);
    [DllImport("user32.dll")] static extern bool DestroyIcon(IntPtr h);
    static double Sq(double x) { return x * x; }
    static bool Round(double x,double y,double x0,double y0,double x1,double y1,double r) {
        return Sq(Math.Max(0,Math.Max(x0+r-x,x-x1+r))) + Sq(Math.Max(0,Math.Max(y0+r-y,y-y1+r))) <= r*r;
    }
    static int Mix(int a,int b,double t) {
        t=Math.Min(1,Math.Max(0,t));
        int c=0;
        for(int i=0;i<24;i+=8)
            c |= (int)Math.Round(((a>>i)&255)*(1-t) + ((b>>i)&255)*t) << i;
        return c;
    }
    static int Artwork(double x,double y,int size) {
        bool small=size<=24;
        if(!Round(x,y,0.2,0.2,63.8,63.8,14)) return -1;
        int c=Mix(0x244678,0x0b162e,(0.6*x+y)/91);
        if(!small&&!Round(x,y,1.3,1.3,62.7,62.7,13)) c=Mix(0x5479ad,0x182b52,(x+y)/88);
        if(Round(x,y,small?11.8:12.4,8.0,45.3,52,4.0)&&x-y<=25.8) {
            c=Mix(0xffffff,0xb7d8ff,(y+x*0.24-15)/47);
            if(x>33.8&&y<19.5&&!Round(x,y,33.8,4,50,19.5,2.7)) c=0xc4defe;
            if(x>=33.8&&y<19.5&&Round(x,y,33.8,3,50,19.5,2.7)) c=0x75a4e0;
            if(Round(x,y,18.3,small?23.6:24.6,32,27.7,1.3)||Round(x,y,18.3,small?31.5:31.2,26.8,34.3,1.3)) c=0x5274a6;
        }
        double d=Sq(x-43.4)+Sq(y-41.3);
        double cut=Sq(x-50.7)+Sq(y-34.4);
        if(d<=Sq(19.2)) c=Mix(0x142a50,0x0c1932,y/59);
        if(d<=Sq(16.6)&&cut>Sq(14.15)) c=Mix(0xbafff4,0x0dd4bd,(y+0.43*x-38)/39.3);
        if(!small&&Math.Sqrt(Math.Abs(x-48.5)/4.3)+Math.Sqrt(Math.Abs(y-32.5)/5.5)<1.07) c=0xfaffff;
        return c;
    }
    static byte[] Frame(int n) {
        int q=n<32?12:n<96?7:4;
        using(var b=new Bitmap(n,n,PixelFormat.Format32bppArgb))
        using(var stream=new MemoryStream()) {
            for(int y=0;y<n;y++) for(int x=0;x<n;x++) {
                int r=0,g=0,bl=0,a=0;
                for(int u=0;u<q;u++)for(int v=0;v<q;v++) {
                    int c=Artwork((x+(u+.5)/q)*64/n,(y+(v+.5)/q)*64/n,n);
                    if(c<0) continue;
                    a++;r+=c>>16;g+=(c>>8)&255;bl+=c&255;
                }
                if(a>0)b.SetPixel(x,y,Color.FromArgb((255*a+q*q/2)/(q*q),r/a,g/a,bl/a));
            }
            b.Save("Night-"+n+".png",ImageFormat.Png);
            if(n>=256) b.Save(stream,ImageFormat.Png);
            else using(var w=new BinaryWriter(stream)) {
                int rows=(n+31)/32*4;
                w.Write(40);w.Write(n);w.Write(n*2);w.Write((short)1);w.Write((short)32);
                w.Write(0);w.Write(4*n*n);w.Write(0);w.Write(0);w.Write(0);w.Write(0);
                for(int y=n-1;y>=0;y--)for(int x=0;x<n;x++)w.Write(b.GetPixel(x,y).ToArgb());
                for(int y=n-1;y>=0;y--) {
                    byte[] line=new byte[rows];
                    for(int x=0;x<n;x++) if(b.GetPixel(x,y).A==0)line[x/8]|=(byte)(128>>(x%8));
                    w.Write(line);
                }
            }
            return stream.ToArray();
        }
    }
    static void Main() {
        int[] sizes={16,20,24,32,40,48,64,96,128,256};
        var frames=new List<byte[]>();
        using(var f=new BinaryWriter(File.Create("Night.ico"))) {
            f.Write((short)0);f.Write((short)1);f.Write((short)sizes.Length);
            int offset=6+sizes.Length*16;
            foreach(int n in sizes) {
                byte[] data=Frame(n);frames.Add(data);
                f.Write((byte)n);f.Write((byte)n);f.Write((short)0);f.Write((short)1);f.Write((short)32);
                f.Write(data.Length);f.Write(offset);offset+=data.Length;
            }
            foreach(var frame in frames)f.Write(frame);
        }
        foreach(int n in sizes) {
            Console.WriteLine("Decoding frame "+n);
            IntPtr h=LoadImage(IntPtr.Zero,Path.GetFullPath("Night.ico"),1,n,n,0x10);
            if(h==IntPtr.Zero) throw new Exception("Win32 LoadImage failed "+n);
            try {
                using(var ico=Icon.FromHandle(h)) using(var bitmap=ico.ToBitmap()) {
                    if(ico.Width!=n||ico.Height!=n) throw new Exception("Invalid icon size "+n);
                    if(bitmap.GetPixel(n/4,n/4).R<160)throw new Exception("Missing paper at "+n);
                }
            } finally { DestroyIcon(h); }
            if(n!=256)using(var ico=new Icon("Night.ico",n,n)) using(var bitmap=ico.ToBitmap())
                if(ico.Width!=n||ico.Height!=n||bitmap.GetPixel(n/4,n/4).R<160) throw new Exception("Invalid .NET frame "+n);
        }
        Console.WriteLine("Verified "+sizes.Length+" frames.");
    }
}

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using NightSheets;

// Interactive Win32 integration test. Uses plain white, grey and black test windows.
// No Office automation, user documents, screenshots or saved pixel buffers.
internal static class FocusCheck {
    [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)]
    struct WC {
        public uint style;
        public IntPtr proc;
        public int extra1,extra2;
        public IntPtr instance,icon,cursor,background;
        public string menu,name;
    }
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode)] static extern IntPtr GetModuleHandle(string name);
    [DllImport("kernel32.dll",ExactSpelling=true)] static extern IntPtr GetProcAddress(IntPtr m,string name);
    [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern ushort RegisterClass(ref WC wc);
    [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr w);
    [DllImport("user32.dll")] static extern bool DestroyWindow(IntPtr w);
    [DllImport("user32.dll")] static extern bool EnableWindow(IntPtr w,bool on);
    [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr w);
    [DllImport("gdi32.dll")] static extern IntPtr GetStockObject(int index);
    [DllImport("gdi32.dll")] static extern IntPtr CreateSolidBrush(uint color);
    static readonly Stack<IntPtr> windows=new Stack<IntPtr>();
    static IntPtr app,pane;
    static int errors,steps;
    static IntPtr Open(string name,IntPtr owner,int x,int y,int width,int height,bool child=false,bool layered=false) {
        var wc=new WC { name=name, instance=GetModuleHandle(null),background=name=="_WwG"?CreateSolidBrush(0x6A6A6A):GetStockObject(name=="DarkCover"?4:0),
                        proc=GetProcAddress(GetModuleHandle("user32.dll"),"DefWindowProcW") };
        if(!name.StartsWith("#") && RegisterClass(ref wc)==0)throw new Exception("Class "+name);
        int ex=child?0:(name=="OpusApp"||name=="XLMAIN")?0x40000:0x80 | (layered?0x80000:0);
        int style=child?0x40000000:unchecked((int)0x82000000);
        IntPtr w=Api.CreateWindowEx(ex,name,"Проверка экрана",style,x,y,width,height,owner,IntPtr.Zero,wc.instance,IntPtr.Zero);
        if(w==IntPtr.Zero)throw new Exception("Create "+name);
        windows.Push(w);
        if(layered && !Api.SetLayeredWindowAttributes(w,0,255,2))throw new Exception("Layered window");
        return w;
    }
    static int Sample(Bitmap pixel,Graphics g,Point p) {
        IntPtr dc=Api.GetDC(IntPtr.Zero),hd=g.GetHdc();
        try {
            if(dc==IntPtr.Zero || !Api.BitBlt(hd,0,0,1,1,dc,p.X,p.Y,0x40CC0020))
                throw new Exception("Cannot read test point");
        } finally { g.ReleaseHdc(hd);Api.ReleaseDC(IntPtr.Zero,dc); }
        return pixel.GetPixel(0,0).R;
    }
    static Point Center(IntPtr w) {
        Rectangle box=Api.Client(w);
        Point p=new Point(box.X+box.Width/2,box.Y+box.Height/2);
        if(!Api.Client(pane).Contains(p))throw new Exception("Overlap fixture moved off paper");
        return p;
    }
    static void Check(string name,IntPtr focus,bool modal=false,params IntPtr[] white) {
        Api.ShowWindow(focus,5);
        bool activated=SetForegroundWindow(focus);
        if(modal)EnableWindow(app,false);
        Rectangle paper=Api.Client(pane);
        Point left=new Point(paper.Left+54,paper.Top+118);
        Point[] overlaps=Array.ConvertAll(white,Center);
        Point restored=new Point(paper.Left+244,paper.Top+132);
        int count=0,settled=0,flashes=0,covered=0,stale=0,maxShade=0,marginLight=0,maxMargin=0;
        bool margins=Api.ClassName(pane)=="_WwG";
        Point margin=new Point(paper.Left+12,paper.Top+125);
        // Watch exposed paper immediately, including while the new popup is painting.
        // Allow DWM to present the popup itself before checking its white interior.
        int startup=steps++==0?750:0;
        var clock=Stopwatch.StartNew();
        using(var b=new Bitmap(1,1))
        using(var g=Graphics.FromImage(b)) {
            while(clock.ElapsedMilliseconds<startup+525) {
                Application.DoEvents();Thread.Sleep(16);
                if(clock.ElapsedMilliseconds<startup || Api.GetForegroundWindow()!=focus)continue;
                if(modal && IsWindowEnabled(app))throw new Exception("Expected disabled owner");
                int shade=Sample(b,g,left);
                int edge=margins?Sample(b,g,margin):0;
                bool ready=clock.ElapsedMilliseconds>=startup+145;
                int dim=0;
                if(ready)for(int j=0;j<overlaps.Length;j++){
                    int c=Sample(b,g,overlaps[j]);
                    if(c>=210)continue;
                    dim++;
                    if(covered==0){
                        string z="";
                        for(IntPtr h=Api.GetWindow(app,3);h!=IntPtr.Zero && z.Length<190;h=Api.GetWindow(h,3)){
                            if(!Api.IsWindowVisible(h))continue;
                            int id;Api.GetWindowThreadProcessId(h,out id);
                            if(id!=Target.HostProcess){z+=" other";break;}
                            z+=" "+Api.ClassName(h);
                        }
                        Console.WriteLine("dim: "+Api.ClassName(white[j])+" c="+c+" above frame:"+z);
                    }
                }
                bool ghost=ready && white.Length==0 && Sample(b,g,restored)>100;
                if(Api.GetForegroundWindow()!=focus)continue;
                count++;
                if(shade>100)flashes++;
                maxShade=Math.Max(maxShade,shade);
                maxMargin=Math.Max(maxMargin,edge);
                if(edge>85)marginLight++;
                if(ready)settled++;
                covered+=dim;
                if(ghost)stale++;
            }
        }
        bool ok=settled>=4 && flashes==0 && covered==0 && stale==0 && marginLight==0;
        Console.WriteLine("{0} {1} samples={2} settled={3} paperLight={4} popupDark={5} stale={6} activated={7} visible={8} fg={9}",
            ok?"PASS":"FAIL",name+" max="+maxShade+(margins?" margin="+maxMargin:""),count,settled,flashes,covered,stale,activated,Api.IsWindowVisible(focus),
            Api.GetForegroundWindow()==focus?"test":Api.GetForegroundWindow()==IntPtr.Zero?"none":"other");
        if(!ok)errors++;
        if(modal)EnableWindow(app,true);
    }
    [STAThread] static int Main(string[] args) {
        bool excel=args.Length>0 && args[0]=="Excel";
        Api.SetThreadDpiAwarenessContext((IntPtr)(-4));
        var r=new Renderer(excel,IntPtr.Zero);
        try {
            const int x=85,y=110;
            app=Open(excel?"XLMAIN":"OpusApp",IntPtr.Zero,x,y,420,236);
            pane=Open(excel?"EXCEL7":"_WwG",app,0,0,420,236,true);
            if(!excel)Api.ShowWindow(Open("WhitePage",pane,36,14,348,209,true),5);
            IntPtr mini=Open("Net UI Tool Window Layered",app,x+172,y+12,163,45,false,true);
            IntPtr menu=Open("Net UI Tool Window",app,x+172,y+64,128,141);
            IntPtr sub=Open("MsoCommandBarPopup",menu,x+303,y+102,105,95);
            IntPtr modern=Open("NUIDialog",app,x+145,y+58,220,146);
            IntPtr legacy=Open("#32770",app,x+145,y+58,220,146);
            IntPtr other=Open("FocusCheckUnrelated",IntPtr.Zero,x+145,y+58,220,146);
            IntPtr cover=Open("DarkCover",IntPtr.Zero,x-15,y-15,460,270);
            Api.ShowWindow(pane,5);
            r.Enabled=true;r.Borders=true;r.Start();
            Api.ShowWindow(app,5);
            if(!SetForegroundWindow(app) || Api.GetForegroundWindow()!=app){
                Console.WriteLine("WAIT {0} hwnd={1} Activate the test window to begin.",excel?"Excel":"Word",app);
                var wait=Stopwatch.StartNew();
                while(Api.GetForegroundWindow()!=app && wait.ElapsedMilliseconds<65000){
                    Application.DoEvents();Thread.Sleep(30);
                }
                if(Api.GetForegroundWindow()!=app){Console.WriteLine("No foreground. Test skipped.");return 3;}
            }
            var init=Stopwatch.StartNew();
            while(!r.Showing && !r.Faulted && init.ElapsedMilliseconds<5000){
                Application.DoEvents();Thread.Sleep(16);
            }
            if(!r.Showing)throw new Exception("Renderer failed to start");
            Console.WriteLine("Renderer ready, wait={0} ms",init.ElapsedMilliseconds);
            Check(excel?"Excel":"Word",app);
            foreach(int palette in new int[]{1,2,0}) {
                r.Style=palette;
                Check("palette "+palette,app);
            }
            if(!excel) {
                // A pointer highlight on one scan line must not turn a whole
                // vertical strip of the grey workspace light after Cancel.
                var speck=Open("PointerHighlight",pane,5,34,10,12,true);
                Api.ShowWindow(speck,5);
                Check("pointer on gutter",app);
                Api.ShowWindow(speck,0);
                Check("pointer leaves gutter",app);
                // A window can overlap the document before focus moves to it.
                // Hide only the first eight pixels of the left margin.
                var strip=Open("FloatingStrip",app,x,y,8,236);
                Api.ShowWindow(strip,4);
                Check("active editor with partly hidden gutter",app,false,strip);
                Api.ShowWindow(strip,0);
                Check("gutter uncovered",app);
            }
            Check("mini toolbar",mini,false,mini);
            Check("selection menu",menu,false,mini,menu);
            Check("nested menu",sub,false,mini,menu,sub);
            Api.ShowWindow(sub,0);
            Check("return to menu",menu,false,mini,menu);
            Api.ShowWindow(menu,0);Api.ShowWindow(mini,0);
            Check("dismiss menu",app);
            foreach(IntPtr w in new[]{modern,legacy,other}) {
                Check(Api.ClassName(w),w,w!=other,w);
                Api.ShowWindow(w,0);
                Check("dismiss "+Api.ClassName(w),app);
            }
            for(int i=1;i<=3;i++){
                Check("black cover "+i,cover);
                Api.ShowWindow(cover,0);
                Check("uncover "+i,app);
            }
            if(r.Faulted || !r.Running)errors++;
            Console.WriteLine("{0} stages={1} failures={2}",excel?"Excel":"Word",steps,errors);
            return errors==0?0:1;
        } finally {
            r.Stop=true;
            for(int i=0;i<60 && r.Running;i++){Application.DoEvents();Thread.Sleep(15);}
            while(windows.Count>0)DestroyWindow(windows.Pop());
        }
    }
}

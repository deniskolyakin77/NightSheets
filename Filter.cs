using System;
using System.Collections.Generic;
using System.Drawing;
using System.Diagnostics;
using System.Text;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using System.Reflection;
[assembly: AssemblyTitle("Тёмные листы")]
[assembly: AssemblyDescription("Надстройка для Word и Excel 2016")]
[assembly: AssemblyVersion("2.0.5.0")]

namespace NightSheets {
internal static class Api {
    [StructLayout(LayoutKind.Sequential)] internal struct R {
        internal int l,t,r,b;
        internal R(Rectangle x){l=x.Left;t=x.Top;r=x.Right;b=x.Bottom;}
        internal Rectangle Rect {get{return Rectangle.FromLTRB(l,t,r,b);}}
    }
    [DllImport("user32.dll")] internal static extern IntPtr SetThreadDpiAwarenessContext(IntPtr mode);
    [DllImport("user32.dll")] internal static extern bool PostMessage(IntPtr handle,int message,IntPtr wp,IntPtr lp);
    [DllImport("user32.dll")] internal static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] internal static extern IntPtr WindowFromPoint(Point point);
    [DllImport("user32.dll")] internal static extern IntPtr GetAncestor(IntPtr w,uint flag);
    [DllImport("user32.dll")] internal static extern IntPtr GetWindow(IntPtr hwnd,uint command);
    [DllImport("user32.dll")] internal static extern bool IsWindowEnabled(IntPtr hwnd);
    [DllImport("user32.dll")] internal static extern bool IsIconic(IntPtr hwnd);
    [DllImport("user32.dll")] internal static extern bool IsWindowVisible(IntPtr hwnd);
    [DllImport("user32.dll")] internal static extern bool IsChild(IntPtr parent,IntPtr hwnd);
    [DllImport("user32.dll")] internal static extern uint GetWindowThreadProcessId(IntPtr hwnd,out int pid);
    [DllImport("user32.dll",CharSet=CharSet.Unicode)] internal static extern int GetClassName(IntPtr hwnd, StringBuilder name,int n);
    [DllImport("user32.dll")] internal static extern bool GetClientRect(IntPtr hwnd,out R bounds);
    [DllImport("user32.dll")] internal static extern bool GetWindowRect(IntPtr hwnd,out R bounds);
    [DllImport("user32.dll")] internal static extern int MapWindowPoints(IntPtr from,IntPtr to,ref R bounds,int n);
    [DllImport("user32.dll")] internal static extern bool EnumChildWindows(IntPtr parent,EnumChild cb,IntPtr arg);
    [DllImport("user32.dll")] internal static extern bool EnumWindows(EnumChild cb,IntPtr arg);
    [DllImport("user32.dll")] internal static extern int SetWindowRgn(IntPtr w,IntPtr region,bool repaint);
    [DllImport("gdi32.dll")] internal static extern bool DeleteObject(IntPtr h);
    [DllImport("dwmapi.dll")] internal static extern int DwmGetWindowAttribute(IntPtr w,int key,out int result,int size);
    internal delegate bool EnumChild(IntPtr hwnd,IntPtr arg);
    [DllImport("user32.dll")] internal static extern bool SetLayeredWindowAttributes(IntPtr hwnd,int key,byte alpha,int flags);
    [DllImport("user32.dll")] internal static extern bool ShowWindow(IntPtr hwnd,int command);
    [DllImport("user32.dll")] internal static extern IntPtr GetDC(IntPtr hwnd);
    [DllImport("user32.dll")] internal static extern int ReleaseDC(IntPtr hwnd,IntPtr dc);
    [DllImport("gdi32.dll")] internal static extern bool BitBlt(IntPtr dest,int x,int y,int width,int height,IntPtr src,int sx,int sy,uint flags);
    [DllImport("user32.dll")] internal static extern bool SetWindowPos(IntPtr hwnd,IntPtr after,int x,int y,int width,int height,int flags);
    [DllImport("user32.dll",CharSet=CharSet.Unicode,SetLastError=true)] internal static extern IntPtr CreateWindowEx(int ex,string cls,string name,int style,int x,int y,int w,int h,IntPtr parent,IntPtr menu,IntPtr app,IntPtr param);
    [DllImport("user32.dll")] internal static extern bool InvalidateRect(IntPtr hwnd,IntPtr rect,bool erase);
    [DllImport("user32.dll")] internal static extern bool RegisterHotKey(IntPtr hwnd,int id,uint modifiers,uint key);
    [DllImport("user32.dll")] internal static extern bool UnregisterHotKey(IntPtr hwnd,int id);
    [DllImport("Magnification.dll")] internal static extern bool MagInitialize();
    [DllImport("Magnification.dll")] internal static extern bool MagUninitialize();
    [DllImport("Magnification.dll")] internal static extern bool MagSetWindowTransform(IntPtr hwnd,[In] float[] transform);
    [DllImport("Magnification.dll")] internal static extern bool MagSetColorEffect(IntPtr hwnd,[In] float[] color);
    [DllImport("Magnification.dll")] internal static extern bool MagSetWindowSource(IntPtr hwnd,R bounds);
    [DllImport("Magnification.dll")] internal static extern bool MagSetWindowFilterList(IntPtr hwnd,int mode,int count,IntPtr[] handles);
    internal static string ClassName(IntPtr w) {
        StringBuilder text=new StringBuilder(100);
        GetClassName(w,text,text.Capacity);
        return text.ToString();
    }
    internal static Rectangle Client(IntPtr w) {
        R r;
        if(!GetClientRect(w,out r))return Rectangle.Empty;
        MapWindowPoints(w,IntPtr.Zero,ref r,2);
        return r.Rect;
    }
    // Keep each filter in its owner's normal window stack.
    // Insert it directly above its frame and below any dialogs, menus or
    // unrelated apps. Resizing must not bring a background window forward.
    internal static bool Place(IntPtr window,IntPtr frame,Rectangle r) {
        const int NOACTIVATE=0x10, NOOWNERZORDER=0x200, NOZORDER=4, SHOW=0x40;
        if(window==IntPtr.Zero || GetWindow(window,4)!=frame)return false;
        bool shown=IsWindowVisible(window);
        IntPtr previous=GetWindow(frame,3); // GW_HWNDPREV
        int flags=NOACTIVATE|NOOWNERZORDER|SHOW;
        if(shown || previous==window)flags|=NOZORDER;
        return SetWindowPos(window,previous,r.X,r.Y,r.Width,r.Height,flags);
    }
    // Office can raise all its owned windows together or activate an
    // existing menu. Keep the two click-through layers immediately above
    // the frame, leaving native popups above both layers.
    internal static void KeepBelowPopups(IntPtr frame,IntPtr lensHost,IntPtr margins) {
        const uint PREV=3;
        const int NOACTIVATE=0x10,NOOWNERZORDER=0x200,NOMOVE=2,NOSIZE=1;
        if(lensHost==IntPtr.Zero || !IsWindowVisible(lensHost))return;
        bool needMargins=margins!=IntPtr.Zero && IsWindowVisible(margins);
        bool needLens=true;
        IntPtr h=frame;
        for(int i=0;i<24 && (needLens||needMargins);i++){
            h=GetWindow(h,PREV);
            if(h==IntPtr.Zero)return;
            if(h==lensHost){needLens=false;continue;}
            if(h==margins){needMargins=false;continue;}
            if(!IsWindowVisible(h))continue;
            if(needLens && GetWindow(lensHost,4)==frame)
                SetWindowPos(lensHost,h,0,0,0,0,NOACTIVATE|NOOWNERZORDER|NOMOVE|NOSIZE);
            if(needMargins && GetWindow(margins,4)==frame)
                SetWindowPos(margins,h,0,0,0,0,NOACTIVATE|NOOWNERZORDER|NOMOVE|NOSIZE);
            return;
        }
    }
}

internal sealed class Target {
    internal static readonly int HostProcess=Process.GetCurrentProcess().Id;
    IntPtr root, pane;
    string wanted;
    int tick;
    internal bool IsExcel{get;private set;}
    internal IntPtr WordPane {get{return IsExcel?IntPtr.Zero:pane;}}
    // Office moves activation to a separate window for the mini toolbar,
    // context menus and ribbon galleries. Only follow known menu classes
    // through their real owners in this instance. Never infer ownership
    // from a previous document or a matching process name.
    internal static IntPtr Frame(IntPtr w) {
        const uint GW_OWNER=4;
        for(int depth=0;depth<12 && w!=IntPtr.Zero;depth++) {
            int pid;
            if(Api.GetWindowThreadProcessId(w,out pid)==0 || pid!=HostProcess)break;
            string cls=Api.ClassName(w);
            if(cls=="OpusApp"||cls=="XLMAIN") {
                if(Api.IsWindowVisible(w) && !Api.IsIconic(w) && Api.IsWindowEnabled(w))return w;
                break;
            }
            if(cls!="Net UI Tool Window" && cls!="Net UI Tool Window Layered" && cls!="NetUIHWND" && cls!="MsoCommandBarPopup"
                && cls!="MsoCommandBar" && cls!="#32768" && cls!="NUIPane")break;
            w=Api.GetWindow(w,GW_OWNER);
        }
        return IntPtr.Zero;
    }
    // The enabled state matters for the keyboard shortcut only. A disabled
    // Word/Excel frame still displays the document behind a modal prompt.
    internal static bool IsDocument(IntPtr frame,bool excel){
        int pid,cloaked;
        return frame!=IntPtr.Zero && Api.GetWindowThreadProcessId(frame,out pid)!=0 && pid==HostProcess &&
            Api.IsWindowVisible(frame) && !Api.IsIconic(frame) &&
            Api.ClassName(frame)==(excel?"XLMAIN":"OpusApp") &&
            (Api.DwmGetWindowAttribute(frame,14,out cloaked,4)!=0 || cloaked==0);
    }
    internal Rectangle VisiblePane(IntPtr frame,bool excel){
        return IsDocument(frame,excel)?PaneBounds(frame,!excel,excel):Rectangle.Empty;
    }
    internal Rectangle FindPane(IntPtr active,bool word,bool excel){
        return PaneBounds(Frame(active),word,excel);
    }
    Rectangle PaneBounds(IntPtr active,bool word,bool excel){
        if(active==IntPtr.Zero)return Rectangle.Empty;
        if(active!=root) {
            root=pane=IntPtr.Zero;
            string cls=Api.ClassName(active);
            if(cls!="OpusApp" && cls!="XLMAIN")return Rectangle.Empty;
            IsExcel=cls=="XLMAIN";
            root=active;
            wanted=IsExcel?"EXCEL7":"_WwG";
        }
        if(IsExcel?!excel:!word)return Rectangle.Empty;
        Rectangle clip=Rectangle.Intersect(Api.Client(active),SystemInformation.VirtualScreen);
        if(pane==IntPtr.Zero || !Api.IsWindowVisible(pane) || !Api.IsChild(root,pane) || ++tick>=25) {
            tick=0;
            pane=IntPtr.Zero;
            int area=0;
            Api.EnumChildWindows(root, delegate(IntPtr child,IntPtr unused) {
                if(Api.IsWindowVisible(child) && Api.ClassName(child)==wanted) {
                    Rectangle v=Rectangle.Intersect(clip,Api.Client(child));
                    if(v.Width*v.Height>area){area=v.Width*v.Height;pane=child;}
                }
                return true;
            },IntPtr.Zero);
        }
        if(pane==IntPtr.Zero)return Rectangle.Empty;
        Rectangle rect=Rectangle.Intersect(clip,Api.Client(pane));
        return rect.Width>=64 && rect.Height>=32 ? rect:Rectangle.Empty;
    }
}

// A narrow sample confined to the bounds of the Word editor allows
// the side margins to follow the paper width at different zoom levels and DPI.
internal sealed class Gutters:NativeWindow,IDisposable {
    Rectangle block, paper;
    readonly IntPtr frame;
    IntPtr ownerPane;
    internal IntPtr Window { get {return Handle;} }
    long next;
    readonly Stopwatch clock=Stopwatch.StartNew();
    internal Gutters(IntPtr owner){frame=owner;}
    void Hide(){
        if(Handle!=IntPtr.Zero && Api.IsWindowVisible(Handle))Api.ShowWindow(Handle,0);
    }
    void EnsureWindow(){
        if(Handle!=IntPtr.Zero)return;
        CreateHandle(new CreateParams{Parent=frame,Style=unchecked((int)0x80000000),
            ExStyle=0x080800A0, Width=1,Height=1,Caption="Поля страницы"});
        if(Handle==IntPtr.Zero || !Api.SetLayeredWindowAttributes(Handle,0,181,2))
            throw new InvalidOperationException("Не удалось создать затемнение полей.");
    }
    protected override void WndProc(ref Message m){
        if(m.Msg==0x84){m.Result=new IntPtr(-1);return;}
        if(m.Msg==0x21){m.Result=new IntPtr(3);return;}
        if(m.Msg==0x14){m.Result=new IntPtr(1);return;}
        if(m.Msg==0x0F){
            base.WndProc(ref m);
            if(Handle!=IntPtr.Zero)using(Graphics g=Graphics.FromHwnd(Handle))g.Clear(Color.Black);
            return;
        }
        base.WndProc(ref m);
    }
    static int Run(int[] row,int pos,int step,int length) {
        int n=0;
        while(n<length) {
            int rgb=row[pos]&0xFFFFFF;
            // The desktop compositor may return original or filtered pixels.
            if(rgb!=0x6A6A6A && rgb!=0x1F1F1F && rgb!=0x9B9B9B &&
               rgb!=0x7D7F82 && rgb!=0x7D7F81 && rgb!=0xA89C91)break;
            n++;pos+=step;
        }
        return n;
    }
    // Pointer highlights and short-lived tooltip edges can cut through a
    // sample. Trust matching edges on a majority of lines. If those lines
    // disagree, use the narrowest margin to leave all the paper visible.
    internal static int Edge(int[] lengths,int limit) {
        int narrowest=limit;
        for(int i=0;i<lengths.Length;i++) {
            int n=lengths[i];
            if(n>=limit)continue; // a scan entirely in a gap between pages
            narrowest=Math.Min(narrowest,n);
            int matches=1;
            for(int j=i+1;j<lengths.Length;j++)if(lengths[j]==n)matches++;
            if(matches>lengths.Length/2)return n;
        }
        return narrowest==limit?0:narrowest;
    }
    static Rectangle Measure(IntPtr w,Rectangle rect) {
        if(!Api.Client(w).Contains(rect))return rect;
        int width=rect.Width,height=rect.Height;
        int x=rect.X,y=rect.Y;
        int left=width,right=width,above=height,below=height;
        if(width<80||height<50)return rect;
        IntPtr dc=Api.GetDC(IntPtr.Zero);if(dc==IntPtr.Zero)return rect;
        // Discard the samples as soon as the uniform grey edges are measured.
        try {
            using(Bitmap scan=new Bitmap(width,5,System.Drawing.Imaging.PixelFormat.Format32bppRgb)){
                using(Graphics g=Graphics.FromImage(scan)){
                    IntPtr d=g.GetHdc();
                    try{for(int j=0;j<5;j++)if(!Api.BitBlt(d,0,j,width,1,dc,x,y+(j+1)*height/6,0xCC0020))return rect;}
                    finally{g.ReleaseHdc(d);}
                }
                var data=scan.LockBits(new Rectangle(0,0,width,5),System.Drawing.Imaging.ImageLockMode.ReadOnly,scan.PixelFormat);
                try {
                    int[] line=new int[width],starts=new int[5],ends=new int[5];
                    for(int j=0;j<5;j++){
                        Marshal.Copy(IntPtr.Add(data.Scan0,j*data.Stride),line,0,width);
                        starts[j]=Run(line,0,1,width);
                        ends[j]=Run(line,width-1,-1,width);
                    }
                    left=Edge(starts,width);
                    right=Edge(ends,width);
                }finally{scan.UnlockBits(data);}
            }
            if(width-left-right<64)return rect;
            using(Bitmap strip=new Bitmap(3,height,System.Drawing.Imaging.PixelFormat.Format32bppRgb)){
                using(Graphics g=Graphics.FromImage(strip)){
                    IntPtr d=g.GetHdc();
                    try{for(int j=0;j<3;j++)if(!Api.BitBlt(d,j,0,1,height,dc,x+left+(j+1)*(width-left-right)/4,y,0xCC0020))return rect;}
                    finally{g.ReleaseHdc(d);}
                }
                var data=strip.LockBits(new Rectangle(0,0,3,height),System.Drawing.Imaging.ImageLockMode.ReadOnly,strip.PixelFormat);
                try{
                    if(data.Stride!=12)return rect;
                    int[] line=new int[height*3],starts=new int[3],ends=new int[3];
                    Marshal.Copy(data.Scan0,line,0,line.Length);
                    for(int j=0;j<3;j++){
                        starts[j]=Run(line,j,3,height);
                        ends[j]=Run(line,3*(height-1)+j,-3,height);
                    }
                    above=Edge(starts,height);
                    below=Edge(ends,height);
                }finally{strip.UnlockBits(data);}
            }
        } finally{Api.ReleaseDC(IntPtr.Zero,dc);}
        if(height-above-below<32)above=below=0;
        return Rectangle.FromLTRB(rect.Left+left,rect.Top+above,rect.Right-right,rect.Bottom-below);
    }
    bool Ours(IntPtr host,int x,int y){
        IntPtr top=Api.GetAncestor(Api.WindowFromPoint(new Point(x,y)),2); // GA_ROOT
        return top!=IntPtr.Zero && (top==frame || top==host || top==Handle);
    }
    bool Exposed(IntPtr host,Rectangle bounds){
        int x=bounds.Left+2,right=bounds.Right-3;
        int y=bounds.Top+2,bottom=bounds.Bottom-3,mid=y+(bottom-y)/2;
        return Api.GetForegroundWindow()==frame && Api.IsWindowEnabled(frame) &&
            Ours(host,x,mid) && Ours(host,right,mid) &&
            Ours(host,x,y) && Ours(host,right,y) &&
            Ours(host,x,bottom) && Ours(host,right,bottom);
    }
    internal Rectangle Fit(IntPtr host,IntPtr w,Rectangle bounds,bool canMeasure){
        bool known=ownerPane==w&&!block.IsEmpty;
        bool same=known&&block==bounds;
        // Focus may move before the compositor has presented the new window
        // stack. Keep the last good measurement while that transition settles.
        if(same && !canMeasure && block!=paper)next=clock.ElapsedMilliseconds+160;
        if(same && (!canMeasure || clock.ElapsedMilliseconds<next)){
            if(block!=paper && !Api.IsWindowVisible(Handle))Api.Place(Handle,frame,block);
            return paper;
        }
        // A popup can appear between checking focus and reading the last strip.
        // Check the edges before sampling and again before committing a change.
        Rectangle measured=bounds;
        if(canMeasure && Exposed(host,bounds)){
            measured=Measure(w,bounds);
            next=clock.ElapsedMilliseconds+190;
            if(!Exposed(host,bounds) || !Api.Client(w).Contains(bounds)){
                if(same)return paper;
                measured=bounds;
            }
        }else if(known&&block.Size==bounds.Size){
            measured=paper;
            measured.Offset(bounds.X-block.X,bounds.Y-block.Y);
            next=0;
        }else next=0;
        ownerPane=w;
        if(same && paper==measured && (block==paper||Api.IsWindowVisible(Handle)))return paper;
        block=bounds;paper=measured;
        if(block==paper){Hide();return paper;}
        EnsureWindow();
        using(Region mask=new Region(new Rectangle(Point.Empty,block.Size)))
        using(Graphics g=Graphics.FromHwnd(Handle)){
            mask.Exclude(new Rectangle(paper.Left-block.Left,paper.Top-block.Top,paper.Width,paper.Height));
            IntPtr region=mask.GetHrgn(g);
            if(Api.SetWindowRgn(Handle,region,true)==0){Api.DeleteObject(region);Clear();return bounds;}
        }
        if(!Api.Place(Handle,frame,block)){Clear();return bounds;}
        Api.InvalidateRect(Handle,IntPtr.Zero,false);
        return paper;
    }
    internal void Clear(){
        Hide();block=Rectangle.Empty;paper=Rectangle.Empty;
    }
    public void Dispose(){
        if(Handle!=IntPtr.Zero)DestroyHandle();
    }
}
internal sealed class Filter:NativeWindow,IDisposable {
    IntPtr lens;
    readonly IntPtr frame;
    readonly Gutters gutters;
    internal bool DarkGutters=true;
    Rectangle last;
    readonly List<IntPtr> exclude=new List<IntPtr>(16);
    IntPtr[] applied;
    internal event Action Toggle;
    internal bool HasShortcut{get;private set;}
    internal Filter(IntPtr owner){
        frame=owner;
        gutters=new Gutters(frame);
        try {
        CreateParams p=new CreateParams();
        p.Caption="Тёмные листы";
        p.Parent=frame;
        p.Style=unchecked((int)0x82000000); // popup, clip child
        p.ExStyle=0x080800A0; // non-activating, layered, tool, click-through
        p.Width=p.Height=1;
        CreateHandle(p);
        if(!Api.SetLayeredWindowAttributes(Handle,0,255,2))throw new Exception("Не удалось создать прозрачное окно.");
        lens=Api.CreateWindowEx(0,"Magnifier","",0x50000000,0,0,1,1,Handle,IntPtr.Zero,IntPtr.Zero,IntPtr.Zero);
        applied=new IntPtr[]{Handle};
        if(lens==IntPtr.Zero || !Api.MagSetWindowTransform(lens,new float[]{1,0,0,0,1,0,0,0,1})
           || !Api.MagSetWindowFilterList(lens,0,applied.Length,applied))
            throw new Exception("Не удалось запустить оконный фильтр Windows.");
        Palette(0);
        } catch {Dispose();throw;}
    }
    internal void Shortcut(bool active){
        if(active && !HasShortcut) HasShortcut=Api.RegisterHotKey(Handle,1,0x4003,(uint)Keys.F10);
        if(!active && HasShortcut) {Api.UnregisterHotKey(Handle,1);HasShortcut=false;}
    }
    internal static float[] Colors(int style){
        float top=style==1?.82f:style==2?.92f:.935f;
        float bottom=style==1?.047f:style==2?.18f:.15f;
        float chroma=style==2?.44f:.56f;
        float sub=(top-bottom+chroma)/3f;
        float d=chroma-sub;
        float warm=style==2?.045f:style==1?-.009f:0f;
        return new float[] {d,-sub,-sub,0,0, -sub,d,-sub,0,0, -sub,-sub,d,0,0, 0,0,0,1,0, top+warm,top,top-warm,0,1};
    }
    internal void Palette(int style){
        // Change the matrix in place so the original white surface is never
        // deliberately exposed between two dark palettes.
        float[] colors=Colors(style);
        if(!Api.MagSetColorEffect(lens,colors)) throw new Exception("Графическая система не поддерживает цветовой фильтр.");
    }
    protected override void WndProc(ref Message m){
        if(m.Msg==0x312 && Toggle!=null) {Toggle();return;}
        if(m.Msg==0x84){m.Result=new IntPtr(-1);return;}
        if(m.Msg==0x21){m.Result=new IntPtr(3);return;}
        if(m.Msg==0x14){m.Result=new IntPtr(1);return;}
        base.WndProc(ref m);
    }
    // MagSetWindowSource takes desktop coordinates. Without exclusions a dark
    // window covering Office can leave a light afterimage as it is dismissed.
    // Only collect handles and rectangles, never other applications' contents.
    bool ExcludeOverlaps(Rectangle r){
        exclude.Clear();exclude.Add(Handle);
        if(gutters.Window!=IntPtr.Zero)exclude.Add(gutters.Window);
        bool reachedFrame=false;
        Api.EnumWindows(delegate(IntPtr h,IntPtr unused){
            if(h==frame){reachedFrame=true;return false;}
            if(h==Handle || h==gutters.Window || !Api.IsWindowVisible(h))return true;
            Api.R b;
            int cloaked;
            if(Api.GetWindowRect(h,out b) && b.Rect.IntersectsWith(r) &&
                (Api.DwmGetWindowAttribute(h,14,out cloaked,4)!=0 || cloaked==0))exclude.Add(h);
            return true;
        },IntPtr.Zero);
        if(!reachedFrame)return false;
        if(applied.Length==exclude.Count){
            int i=0;
            while(i<applied.Length && applied[i]==exclude[i])i++;
            if(i==applied.Length)return true;
        }
        var proposed=exclude.ToArray();
        if(!Api.MagSetWindowFilterList(lens,0,proposed.Length,proposed))return false;
        applied=proposed;
        return true;
    }
    internal bool Render(Rectangle r,IntPtr wordPane,bool canMeasure) {
        if(r.IsEmpty || Handle==IntPtr.Zero || Api.GetWindow(Handle,4)!=frame){Hide();return false;}
        if(wordPane!=IntPtr.Zero&&DarkGutters)r=gutters.Fit(Handle,wordPane,r,canMeasure);
        else gutters.Clear();
        bool moved=last!=r || !Api.IsWindowVisible(Handle);
        if(!ExcludeOverlaps(r)){
            if(moved)Hide();
            return !moved;
        }
        if(moved && !Api.SetWindowPos(lens,IntPtr.Zero,0,0,r.Width,r.Height,0x14)){Hide();return false;}
        if(!Api.MagSetWindowSource(lens,new Api.R(r))) {Hide();return false;}
        if(moved){
            if(!Api.Place(Handle,frame,r)){Hide();return false;}
            last=r;
        }
        Api.KeepBelowPopups(frame,Handle,gutters.Window);
        Api.InvalidateRect(lens,IntPtr.Zero,false);
        return true;
    }
    internal void Hide(){
        gutters.Clear();
        if(!last.IsEmpty) {Api.ShowWindow(Handle,0);last=Rectangle.Empty;}
    }
    public void Dispose(){
        Hide();
        if(HasShortcut) Api.UnregisterHotKey(Handle,1);
        if(Handle!=IntPtr.Zero)DestroyHandle();
        gutters.Dispose();
    }
}
}

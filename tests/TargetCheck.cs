using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Runtime.InteropServices;
using NightSheets;

// Local, transparent Win32 fixtures. No Office, hooks, focus changes or screen reads.
internal static class TargetCheck {
    [StructLayout(LayoutKind.Sequential, CharSet=CharSet.Unicode)]
    struct WC {
        public uint style;
        public IntPtr proc;
        public int classExtra, windowExtra;
        public IntPtr instance, icon, cursor, background, menu;
        public string name;
    }
    [DllImport("kernel32.dll",CharSet=CharSet.Unicode)] static extern IntPtr GetModuleHandle(string name);
    [DllImport("kernel32.dll",ExactSpelling=true)] static extern IntPtr GetProcAddress(IntPtr mod,string name);
    [DllImport("user32.dll",CharSet=CharSet.Unicode,SetLastError=true)] static extern ushort RegisterClass(ref WC wc);
    [DllImport("user32.dll")] static extern bool DestroyWindow(IntPtr w);
    [DllImport("user32.dll")] static extern bool EnableWindow(IntPtr w,bool on);
    static readonly HashSet<string> classes=new HashSet<string>();
    static readonly Stack<IntPtr> windows=new Stack<IntPtr>();
    static readonly Target target=new Target();
    static int checks, failures;
    static void Expect(string label,bool value) {
        checks++;
        if(!value){failures++;Console.WriteLine("FAIL "+label);}
    }
    static IntPtr Make(string name,IntPtr owner=default(IntPtr),bool child=false,int x=12) {
        var wc=new WC { name=name, instance=GetModuleHandle(null),
                        proc=GetProcAddress(GetModuleHandle("user32.dll"),"DefWindowProcW") };
        if(!name.StartsWith("#") && classes.Add(name) && RegisterClass(ref wc)==0)
            throw new Win32Exception(Marshal.GetLastWin32Error(),"Register "+name);
        // All top-level fixtures are transparent, non-activating tool windows.
        IntPtr w=Api.CreateWindowEx(child?0:0x080800A0,name,"",child?0x40000000:unchecked((int)0x80000000),
            x,12,child?160:240,child?80:150,owner,IntPtr.Zero,wc.instance,IntPtr.Zero);
        if(w==IntPtr.Zero)throw new Win32Exception(Marshal.GetLastWin32Error(),"Create "+name);
        windows.Push(w);
        if(!child && !Api.SetLayeredWindowAttributes(w,0,0,2))throw new Exception("Layering "+name);
        Api.ShowWindow(w,4);
        if(Api.ClassName(w)!=name || !Api.IsWindowVisible(w) || Api.IsIconic(w))
            throw new Exception("Invalid fixture "+name);
        return w;
    }
    static void Check(string label,IntPtr window,IntPtr expected=default(IntPtr),bool excel=false) {
        var wanted=expected==IntPtr.Zero?Rectangle.Empty:Api.Client(expected);
        var got=target.FindPane(window,!excel,excel);
        bool ok=got==wanted && (expected==IntPtr.Zero || (target.IsExcel==excel &&
                   target.WordPane==(excel?IntPtr.Zero:expected)));
        checks++;
        if(!ok){failures++;Console.WriteLine("FAIL "+label+" expected "+wanted+" got "+got);}
    }
    [STAThread] static int Main() {
        try {
            var word=Make("OpusApp");
            var page=Make("_WwG",word,true);
            var menu=Make("Net UI Tool Window",word);
            var nested=Make("#32768",menu);
            var excel=Make("XLMAIN");
            var cells=Make("EXCEL7",excel,true);
            var popup=Make("MsoCommandBarPopup",excel);
            Check("Word",word,page);
            Check("Word selection menu",menu,page);
            Check("Word submenu",nested,page);
            Check("Word command bar",Make("MsoCommandBarPopup",word),page);
            Check("return to Word",word,page);
            var other=Make("OpusApp",x:60);
            var otherPage=Make("_WwG",other,true);
            Check("different Word window",Make("Net UI Tool Window",other),otherPage);
            Check("original Word window",menu,page);
            Check("Excel menu across hosts",popup,cells,true);
            Check("Excel",excel,cells,true);
            Check("Excel menu",popup,cells,true);
            Check("Excel under Word only",popup);
            Check("Word under Excel only",menu,IntPtr.Zero,true);
            Check("no focus",IntPtr.Zero);
            Check("unowned menu",Make("Net UI Tool Window"));
            Check("unrelated",Make("UnrelatedWindow"));
            var dialog=Make("#32770",word);
            Check("Word dialog",dialog);
            Check("dialog submenu",Make("Net UI Tool Window",dialog));
            EnableWindow(word,false);
            Check("disabled Word",word);
            Check("disabled Word menu",menu);
            Expect("keep page while saving",target.VisiblePane(word,false)==Api.Client(page));
            Expect("never mistake Word for Excel",target.VisiblePane(word,true).IsEmpty);
            EnableWindow(excel,false);
            Expect("keep grid while saving",target.VisiblePane(excel,true)==Api.Client(cells));
            Check("no Excel shortcut in dialog",excel,IntPtr.Zero,true);
            EnableWindow(excel,true);
            EnableWindow(word,true);
            Check("after dialog",menu,page);
            Api.ShowWindow(word,0);
            Check("hidden Word",word);
            Check("hidden Word menu",menu);
            Expect("drop hidden page",target.VisiblePane(word,false).IsEmpty);
            Api.ShowWindow(other,7); // SW_SHOWMINNOACTIVE
            if(!Api.IsIconic(other))throw new Exception("Could not minimize test window");
            Check("minimized Word",other);
            Expect("drop minimized page",target.VisiblePane(other,false).IsEmpty);
            Expect("highlight on one row",Gutters.Edge(new[]{12,12,2,12,12},80)==12);
            Expect("highlight on two rows",Gutters.Edge(new[]{12,2,3,12,12},80)==12);
            Expect("highlight on one column",Gutters.Edge(new[]{14,0,14},200)==14);
            Expect("ambiguous edge",Gutters.Edge(new[]{13,14,12,18,24},80)==12);
            Expect("gap between pages",Gutters.Edge(new[]{80,80,80,12,12},80)==12);
            Expect("no visible paper edge",Gutters.Edge(new[]{80,80,80,80,80},80)==0);
            Expect("no gutter at high zoom",Gutters.Edge(new[]{0,0,12,0,12},80)==0);
            Console.WriteLine("{0}/{1} passed",checks-failures,checks);
            return failures==0?0:1;
        } finally {
            while(windows.Count>0)DestroyWindow(windows.Pop());
        }
    }
}

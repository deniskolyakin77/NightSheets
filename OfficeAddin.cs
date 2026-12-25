using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;
using Office=Microsoft.Office.Core;
using Extensibility;
using Timer=System.Windows.Forms.Timer;

[assembly: ComVisible(false)]
[assembly: System.Reflection.AssemblyProduct("Тёмные листы для Word и Excel")]
[assembly: System.Reflection.AssemblyFileVersion("2.0.5.0")]

namespace NightSheets {
    [ComVisible(true), Guid("CC752BA3-4605-4A55-9F12-D76993C80457")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonCommands {
        [DispId(101)] void OnLoad(Office.IRibbonUI ui);
        [DispId(102)] bool IsDark(Office.IRibbonControl control);
        [DispId(103)] void SetDark(Office.IRibbonControl control, bool pressed);
        [DispId(104)] int SelectedStyle(Office.IRibbonControl control);
        [DispId(105)] void ChooseStyle(Office.IRibbonControl control, string id, int index);
        [DispId(106)] bool HasBorders(Office.IRibbonControl control);
        [DispId(107)] void SetBorders(Office.IRibbonControl control, bool pressed);
        [DispId(108)] object GetNightImage(Office.IRibbonControl control);
        [DispId(109)] string State();
    }

    // Only the Office UI thread owns COM references, including the Ribbon object.
    // The rendering thread posts a shortcut or error notification, never a COM call.
    internal sealed class NotificationWindow:NativeWindow,IDisposable {
        internal const int Switch=0x8000+303, Failed=0x8000+304;
        readonly Action<int> notify;
        internal NotificationWindow(Action<int> callback){
            notify=callback;
            CreateHandle(new CreateParams{Parent=new IntPtr(-3),Caption="NightSheets.Office.Messages"});
        }
        protected override void WndProc(ref Message m){
            if(m.Msg==Switch || m.Msg==Failed){
                try { notify(m.Msg); } catch(Exception) { }
                return;
            }
            base.WndProc(ref m);
        }
        public void Dispose(){if(Handle!=IntPtr.Zero)DestroyHandle();}
    }

    internal sealed class Renderer {
        internal volatile bool Enabled, Borders, Stop, Running, Showing, Faulted;
        internal volatile int Style;
        readonly bool excel;
        readonly IntPtr host;
        sealed class DocumentView:IDisposable {
            internal readonly Target Target=new Target();
            internal Filter Filter;
            internal int Style;
            internal long Next;
            public void Dispose(){
                if(Filter!=null){Filter.Dispose();Filter=null;}
            }
        }
        readonly Dictionary<IntPtr,DocumentView> views=new Dictionary<IntPtr,DocumentView>();
        readonly List<IntPtr> closed=new List<IntPtr>();
        readonly Stopwatch clock=Stopwatch.StartNew();
        long nextScan;
        internal Renderer(bool isExcel,IntPtr notifications){
            excel=isExcel; host=notifications;
        }
        internal void Start(){
            Thread thread=new Thread(Run){Name="NightSheets.Office",IsBackground=true};
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
        }
        void Signal(int message){
            if(!Stop && host!=IntPtr.Zero)Api.PostMessage(host,message,IntPtr.Zero,IntPtr.Zero);
        }
        void Discover(IntPtr frame){
            if(!views.ContainsKey(frame) && Target.IsDocument(frame,excel))
                views.Add(frame,new DocumentView());
        }
        int Refresh(){
            long now=clock.ElapsedMilliseconds;
            IntPtr foreground=Api.GetForegroundWindow();
            IntPtr active=Target.Frame(foreground);
            if(active!=IntPtr.Zero)Discover(active);
            // Separate the global hotkey (active editor only) from the
            // document filters (one owned window per visible document).
            if(now>=nextScan){
                nextScan=now+400;
                Api.EnumWindows(delegate(IntPtr w,IntPtr ignored){
                    Discover(w);
                    return true;
                },IntPtr.Zero);
            }
            closed.Clear();
            bool showing=false,activeEditor=false;
            foreach(var pair in views){
                IntPtr frame=pair.Key;
                DocumentView view=pair.Value;
                bool focused=frame==active;
                if(!Target.IsDocument(frame,excel) ||
                   (view.Filter!=null && view.Filter.Handle==IntPtr.Zero)){
                    closed.Add(frame);continue;
                }
                if(!focused && view.Filter!=null)view.Filter.Shortcut(false);
                if(!focused && now<view.Next && view.Filter!=null && Enabled && view.Style==Style){
                    showing|=Api.IsWindowVisible(view.Filter.Handle);
                    continue;
                }
                Rectangle area=view.Target.VisiblePane(frame,excel);
                if(area.IsEmpty){
                    if(view.Filter!=null){view.Filter.Shortcut(false);view.Filter.Hide();}
                    continue;
                }
                if(view.Filter==null){
                    try{view.Filter=new Filter(frame);}
                    catch(Exception){
                        if(!Target.IsDocument(frame,excel)){closed.Add(frame);continue;}
                        throw;
                    }
                    view.Filter.Toggle+=delegate{
                        if(Target.Frame(Api.GetForegroundWindow())==frame)Signal(NotificationWindow.Switch);
                    };
                }
                activeEditor|=focused;
                view.Filter.Shortcut(focused);
                int pick=Style;
                if(pick!=view.Style){view.Filter.Palette(pick);view.Style=pick;}
                view.Filter.DarkGutters=Borders;
                bool measure=foreground==frame && Api.IsWindowEnabled(frame);
                showing|=view.Filter.Render(Enabled&&!Stop?area:Rectangle.Empty,view.Target.WordPane,measure);
                view.Next=now+120;
            }
            foreach(IntPtr frame in closed){views[frame].Dispose();views.Remove(frame);}
            Showing=showing;
            return activeEditor?(Enabled?25:60):75;
        }
        void Run(){
            IntPtr dpi=IntPtr.Zero;
            bool initialized=false;
            try {
                try{dpi=Api.SetThreadDpiAwarenessContext(new IntPtr(-4));}catch(EntryPointNotFoundException){}
                if(Stop)return;
                initialized=Api.MagInitialize();
                if(!initialized)throw new InvalidOperationException();
                using(var context=new ApplicationContext())
                using(var timer=new Timer()){
                    timer.Interval=24;
                    bool busy=false;
                    timer.Tick+=delegate{
                        if(busy)return;
                        busy=true;
                        try {
                            if(Stop){timer.Stop();context.ExitThread();return;}
                            int interval=Refresh();
                            if(timer.Interval!=interval)timer.Interval=interval;
                        } catch(Exception) {
                            Faulted=true;timer.Stop();context.ExitThread();
                        } finally {busy=false;}
                    };
                    if(Stop)return;
                    Running=true;
                    timer.Start();
                    Application.Run(context);
                }
            } catch(Exception) { Faulted=true; }
            finally {
                Running=false;Showing=false;
                foreach(var view in views.Values){
                    try{view.Dispose();}catch(Exception){}
                }
                views.Clear();
                if(initialized)Api.MagUninitialize();
                if(dpi!=IntPtr.Zero)Api.SetThreadDpiAwarenessContext(dpi);
                if(Faulted)Signal(NotificationWindow.Failed);
            }
        }
    }

    [ComVisible(true), Guid("26F710B5-C718-4BDF-BAD8-35269F69AF60"), ProgId("NightSheets.Office")]
    [ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(IRibbonCommands))]
    public sealed class OfficeAddin:IRibbonCommands,IDTExtensibility2,Office.IRibbonExtensibility {
        Office.IRibbonUI ribbon;
        NotificationWindow inbox;
        Renderer renderer;
        object picture;
        bool excel,connected;
        string key;
        bool dark=true,borders=true;
        int style;
        public OfficeAddin() {}
        public void OnConnection(object application,ext_ConnectMode mode,object addInInst,ref Array custom){
            if(connected)return;
            try {
                using(var proc=Process.GetCurrentProcess()){
                    excel=String.Equals(proc.ProcessName,"EXCEL",StringComparison.OrdinalIgnoreCase);
                    if(!excel&&!String.Equals(proc.ProcessName,"WINWORD",StringComparison.OrdinalIgnoreCase))return;
                }
                key=@"Software\NightSheets\Office\"+(excel?"Excel":"Word");
                try{
                    using(RegistryKey k=Registry.CurrentUser.OpenSubKey(key)){
                        if(k!=null){
                            dark=Convert.ToInt32(k.GetValue("Enabled",1))!=0;
                            style=Math.Max(0,Math.Min(2,Convert.ToInt32(k.GetValue("Style",0))));
                            borders=Convert.ToInt32(k.GetValue("Gutters",1))!=0;
                        }
                    }
                }catch(Exception){}
                inbox=new NotificationWindow(Notify);
                connected=true;
                try{((Office.COMAddIn)addInInst).Object=this;}catch(Exception){}
                StartRenderer();
            } catch(Exception){Shutdown();}
        }
        void StartRenderer(){
            if(!connected || (renderer!=null&&!renderer.Faulted))return;
            renderer=new Renderer(excel,inbox.Handle);
            Update(false);
            renderer.Start();
        }
        public string GetCustomUI(string ribbonID){
            return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnLoad'>
  <ribbon>
    <tabs>
      <tab idMso='TabHome'>
        <group id='nsQuickView' label='Тёмные листы' insertAfterMso='GroupClipboard'>
          <toggleButton id='nsQuickDark' size='large' label='Тёмный лист' getImage='GetNightImage'
              getPressed='IsDark' onAction='SetDark' screentip='Тёмный лист (Ctrl+Alt+F10)'
              supertip='Включает и выключает тёмный фон на экране. Выбрать оттенок можно на вкладке «Вид» в группе «Тёмные листы».'/>
        </group>
      </tab>
      <tab idMso='TabView'>
        <group id='nsNightView' label='Тёмные листы'>
          <toggleButton id='nsDarkPaper' size='large' label='Тёмный лист' getImage='GetNightImage'
              getPressed='IsDark' onAction='SetDark' screentip='Тёмный лист (Ctrl+Alt+F10)'
              supertip='Меняет изображение на экране. Цвета файлов и печати сохраняются. Отключите для проверки фотографий и диаграмм.'/>
          <dropDown id='nsPalette' label='Фон' getSelectedItemIndex='SelectedStyle' onAction='ChooseStyle' sizeString='Тёплый серый  '>
            <item id='nsGraphite' label='Графит'/>
            <item id='nsNight' label='Ночь'/>
            <item id='nsWarm' label='Тёплый серый'/>
          </dropDown>"+ (excel?"":@"
          <checkBox id='nsShadeEdges' label='Затемнять поля' getPressed='HasBorders' onAction='SetBorders'
              screentip='Область вокруг страницы' supertip='Для тёмно-серой темы Word. Снимите флажок, если границы бумаги определились неверно.'/>") + @"
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }
        public void OnLoad(Office.IRibbonUI ui){ribbon=ui;}
        public bool IsDark(Office.IRibbonControl control){return dark;}
        public int SelectedStyle(Office.IRibbonControl control){return style;}
        public bool HasBorders(Office.IRibbonControl control){return borders;}
        public object GetNightImage(Office.IRibbonControl control){
            try{return picture??(picture=RibbonPicture.Load());}catch(Exception){return null;}
        }
        public void SetDark(Office.IRibbonControl control,bool pressed){
            if(!connected)return;
            dark=pressed;
            if(dark && renderer!=null && renderer.Faulted)StartRenderer();
            Update(true);
        }
        public void ChooseStyle(Office.IRibbonControl control,string id,int index){
            if(index<0||index>2||!connected)return;
            style=index;SetDark(control,true);
        }
        public void SetBorders(Office.IRibbonControl control,bool pressed){
            if(!connected)return;
            borders=pressed;Update(true);
        }
        public string State(){
            var r=renderer;
            return (excel?"Excel":"Word")+";ribbon="+(ribbon!=null)+";active="+connected+
                ";running="+(r!=null&&r.Running)+";enabled="+dark+";style="+style+
                ";visible="+(r!=null&&r.Showing)+";error="+(r!=null&&r.Faulted)+
                ";version="+typeof(OfficeAddin).Assembly.GetName().Version;
        }
        void Notify(int message){
            if(!connected)return;
            if(message==NotificationWindow.Switch)SetDark(null,!dark);
            else if(message==NotificationWindow.Failed && renderer!=null && renderer.Faulted){
                dark=false;Update(false);
                MessageBox.Show("Не удалось включить экранный фильтр. Нажмите «Тёмный лист», чтобы повторить попытку.",
                    "Тёмные листы",MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        }
        void Update(bool persist){
            if(renderer!=null){
                renderer.Style=style; renderer.Borders=borders; renderer.Enabled=dark;
            }
            if(persist){
                try{
                    using(RegistryKey k=Registry.CurrentUser.CreateSubKey(key)){
                        k.SetValue("Enabled",dark?1:0,RegistryValueKind.DWord);
                        k.SetValue("Style",style,RegistryValueKind.DWord);
                        if(!excel)k.SetValue("Gutters",borders?1:0,RegistryValueKind.DWord);
                    }
                }catch(Exception){}
            }
            try{if(ribbon!=null)ribbon.Invalidate();}catch(COMException){}
        }
        void Shutdown(){
            connected=false;
            if(renderer!=null){renderer.Stop=true;renderer=null;}
            if(inbox!=null){inbox.Dispose();inbox=null;}
            ribbon=null;picture=null;
        }
        public void OnDisconnection(ext_DisconnectMode mode,ref Array custom){Shutdown();}
        public void OnAddInsUpdate(ref Array custom){}
        public void OnStartupComplete(ref Array custom){}
        public void OnBeginShutdown(ref Array custom){Shutdown();}
    }
}

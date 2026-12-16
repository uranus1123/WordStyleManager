using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office=Microsoft.Office.Core;
[assembly:ComVisible(false)]
[assembly:System.Reflection.AssemblyVersion("0.1.5.0")]
namespace StyleManager {
[ComImport,ComVisible(true),Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IExtension {
    [DispId(1)]void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object application,int mode,[MarshalAs(UnmanagedType.IDispatch)]object addin,IntPtr custom);
    [DispId(2)]void OnDisconnection(int mode,IntPtr custom);
    [DispId(3)]void OnAddInsUpdate(IntPtr custom);
    [DispId(4)]void OnStartupComplete(IntPtr custom);
    [DispId(5)]void OnBeginShutdown(IntPtr custom);
}
[ComVisible(true),Guid("29A05696-5DC7-461D-A510-00A51E7383F0"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IActions {
    [DispId(51)]void Run(Office.IRibbonControl control);
    [DispId(52)]string Status();
    [DispId(53)]void RibbonLoaded(Office.IRibbonUI ui);
}
[ComVisible(true),Guid("8ABDB697-F264-40C9-8CCF-E38CB4F79FB6"),ProgId("StyleManager.WordTools"),
 ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(IActions))]
public class WordTools:IExtension,Office.IRibbonExtensibility,IActions {
    public WordTools(){Trace("Created");} dynamic app;
    ManagerPanel panel;
    bool ribbon;
    static void Trace(string text){
        try{
            string file=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"WordStyleManager","startup.log");
            if(new FileInfo(file).Exists && new FileInfo(file).Length>262144)File.Delete(file);
            File.AppendAllText(file,DateTime.Now.ToString("s")+" "+System.Diagnostics.Process.GetCurrentProcess().Id+" "+text+Environment.NewLine);
        }catch(Exception){}
    }
    public void OnConnection(object application,int mode,object addin,IntPtr custom){app=application; Trace("Connected");}
    public void OnDisconnection(int mode,IntPtr custom){Trace("Disconnected");Close();app=null;}
    public void OnAddInsUpdate(IntPtr custom){}
    public void OnStartupComplete(IntPtr custom){}
    public void OnBeginShutdown(IntPtr custom){Close();}
    void Close(){if(panel!=null&&!panel.IsDisposed)panel.Close();}
    public string Status(){return ribbon?"Ribbon ready":"Connected";}
    public void RibbonLoaded(Office.IRibbonUI ui){ribbon=true;Trace("Ribbon loaded");}
    static string Button(string id,string label,string icon){
        return "<button id='sm"+id+"' label='"+label+"' size='large' imageMso='"+icon+"' onAction='Run'/>";
    }
    public string GetCustomUI(string id){
        Trace("Ribbon requested "+id);
        return "<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='RibbonLoaded'><ribbon><tabs><tab id='smTab' label='样式管家' insertAfterMso='TabHome'>"+
        "<group id='smTemplate' label='模板与样式'>"+Button("Choose","选择模板","FileOpen")+Button("Sync","同步样式","RefreshAll")+Button("Panel","样式面板","StylesPane")+"</group>"+
        "<group id='smDocumentGroup' label='文档整理'>"+Button("Check","检查清理","FindDialog")+Button("Repair","修复副本","FileSaveAs")+Button("Lock","锁定样式","Lock")+Button("Unlock","解锁样式","ProtectDocument")+"</group>"+
        "<group id='smFit' label='版面适配'>"+Button("Images","缩小超宽图片","PictureInsertFromFile")+Button("Tables","调整超宽表格","TableInsert")+"</group></tab></tabs></ribbon></customUI>";
    }
    public void Run(Office.IRibbonControl control){
        try{
            if(app.Documents.Count==0)throw new Exception("请先打开 Word 文档。");
            if(panel==null||panel.IsDisposed)panel=new ManagerPanel((object)app);
            panel.Attach((object)app.ActiveDocument);
            if(!panel.Visible)panel.Show(new Window((IntPtr)(int)app.ActiveWindow.Hwnd));
            panel.InvokeAction(control.Id.Substring(2));
        }catch(Exception e){MessageBox.Show(e.Message,"样式管家");}
    }
    class Window:IWin32Window {
        public IntPtr Handle{get;private set;}
        public Window(IntPtr h){Handle=h;}
    }
}
}




using System;
using System.Threading;
using System.Windows.Forms;
using System.Runtime.InteropServices;

[assembly:System.Reflection.AssemblyVersion("0.1.4.0")]
namespace StyleManager {
    static class Standalone {
        [STAThread] static int Main(string[] args) {
            bool check=Array.IndexOf(args,"/check")>=0;
            try {
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                dynamic app=null;
                for(int i=0;i<12;i++){
                    try{app=Marshal.GetActiveObject("Word.Application");break;}
                    catch(COMException e){if(e.ErrorCode!=unchecked((int)0x800401E3))throw;Thread.Sleep(250);}
                }
                if(app==null||app.Documents.Count==0)
                    throw new Exception("请先用桌面版 Word 打开目标文档，切换到资源管理器，再启动独立面板。");
                using(var panel=new ManagerPanel((object)app)){
                    Action bind=()=>{
                        if(app.Documents.Count==0)throw new Exception("请先打开文档。");
                        dynamic doc=app.ActiveDocument;
                        panel.Attach((object)doc);
                        panel.Text="独立面板 · "+doc.Name;
                    };
                    var refresh=new Button{Dock=DockStyle.Bottom,Text="连接当前 Word 文档",Height=36};
                    refresh.Click+=(s,e)=>{try{bind();}catch(Exception ex){MessageBox.Show(ex.Message);}};
                    panel.Controls.Add(refresh);
                    refresh.BringToFront();
                    refresh.Height=panel.Font.Height*2;
                    panel.Height+=refresh.Height;
                    bind();
                    if(check)panel.Shown+=(s,e)=>panel.BeginInvoke(new Action(panel.Close));
                    Application.Run(panel);
                }
                return 0;
            }catch(Exception e){
                if(!check)MessageBox.Show(e.Message+"\n"+String.Format("0x{0:X8}",e.HResult),"样式管家独立面板");
                return 1;
            }
        }
    }
}

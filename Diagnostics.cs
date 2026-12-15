using System;
using System.IO;
using System.Reflection;
using System.Text;
using System.Linq;
using System.Windows.Forms;
using Microsoft.Win32;
using System.Diagnostics;
using System.Runtime.InteropServices;

partial class Setup {
    static void Failure(StringBuilder report,string stage,Exception e){
        report.AppendLine(stage+" 失败");
        for(;e!=null;e=e.InnerException)
            report.AppendLine(String.Format("0x{0:X8} {1} {2}",e.HResult,e.GetType().Name,e.Message));
    }
    static int Diagnose(string dir,bool silent){
        Directory.CreateDirectory(dir);
        string output=Path.Combine(dir,"diagnostics.txt");
        string file=Path.Combine(dir,"StyleManager.dll");
        string log=Path.Combine(dir,"startup.log");
        var report=new StringBuilder();
        report.AppendLine("Word 样式管家 0.1.2 | "+DateTime.Now.ToString("s"));
        report.AppendLine("CLR "+Environment.Version+" / x64");
        bool activation=false,loaded=false;
        try{
            report.AppendLine("LoadBehavior = "+Registry.GetValue(@"HKEY_CURRENT_USER\"+addin,"LoadBehavior","缺失"));
            report.AppendLine("DLL = "+AssemblyName.GetAssemblyName(file).FullName);
            using(var k=user.OpenSubKey(cls+@"\InprocServer32")){
                string path=k==null?"":k.GetValue("CodeBase") as string??"";
                report.AppendLine("CodeBase 使用原始路径 = "+String.Equals(file,path,StringComparison.OrdinalIgnoreCase));
                report.AppendLine("CodeBase 文件可读取 = "+File.Exists(path));
                if(path.StartsWith("file:",StringComparison.OrdinalIgnoreCase)&&path.Contains("%"))
                    report.AppendLine("检测到旧版转义路径。请运行 0.1.2 安装或修复。");
            }
            var type=Type.GetTypeFromProgID(id,true);
            object instance=Activator.CreateInstance(type);
            report.AppendLine("COM 激活成功 "+instance.GetType().FullName);
            activation=instance.GetType().GUID.ToString("B").Equals(guid,StringComparison.OrdinalIgnoreCase);
        }catch(Exception e){
            Failure(report,"注册或 COM 激活",e);
            try{
                var assembly=Assembly.LoadFrom(file);
                assembly.GetType(id,true);
                foreach(var dep in assembly.GetReferencedAssemblies())Assembly.Load(dep);
                report.AppendLine("DLL 及直接依赖加载成功");
            }catch(Exception ex){Failure(report,"直接加载 DLL 或依赖",ex);}
        }
        try{
            using(var key=user.OpenSubKey(@"Software\Microsoft\Office\16.0\Word\Resiliency\DisabledItems")){
                if(key!=null)foreach(string n in key.GetValueNames()){
                    byte[] data=key.GetValue(n) as byte[];
                    if(data!=null && Encoding.Unicode.GetString(data).IndexOf("StyleManager",StringComparison.OrdinalIgnoreCase)>=0)
                        report.AppendLine("Word 禁用列表存在 StyleManager 相关记录，请检查禁用项目。");
                }
            }
        }catch(Exception e){Failure(report,"读取禁用列表",e);}
        dynamic app=null,doc=null;
        try{
            if(Process.GetProcessesByName("WINWORD").Length!=0)throw new Exception("请先退出 Word");
            long offset=File.Exists(log)?new FileInfo(log).Length:0;
            app=Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application",true));
            report.AppendLine("Word "+app.Version+" build "+app.Build);
            doc=app.Documents.Add();
            app.Visible=true;
            dynamic item=app.COMAddIns.Item(id);
            bool connected=item.Connect;
            report.AppendLine("Word Connect = "+connected);
            string trace="";
            for(int i=0;i<30;i++){
                if(!File.Exists(log)){System.Threading.Thread.Sleep(100);continue;}
                using(var input=File.Open(log,FileMode.Open,FileAccess.Read,FileShare.ReadWrite)){
                    if(input.Length>=offset)input.Position=offset;
                    using(var reader=new StreamReader(input))trace=reader.ReadToEnd();
                }
                if(trace.Contains("Ribbon requested"))break;
                System.Threading.Thread.Sleep(100);
            }
            report.AppendLine(trace);
            loaded=connected && trace.Contains(" Connected") && trace.Contains("Ribbon requested");
        }catch(Exception e){Failure(report,"Word 加载",e);}
        finally{
            try{if(doc!=null)doc.Close(0);}catch(Exception e){Failure(report,"关闭测试文档",e);}
            try{if(app!=null && app.Documents.Count==0)app.Quit(0);}catch(Exception e){Failure(report,"退出测试实例",e);}
        }
        bool ok=activation&&loaded;
        string result=ok?"已验证 COM 连接和 Word 功能区请求。":"未能验证正常加载。请查看报告中的错误码及启动记录。";
        report.AppendLine(result);
        File.WriteAllText(output,report.ToString().Replace(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),"%USERPROFILE%"),Encoding.UTF8);
        if(!silent){
            if(MessageBox.Show(result+"\n报告位置\n"+output+"\n\n打开报告？","Word 样式管家",MessageBoxButtons.YesNo)==DialogResult.Yes)
                Process.Start("notepad.exe","\""+output+"\"");
        }
        return ok?0:2;
    }
}

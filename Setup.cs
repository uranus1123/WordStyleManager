using System;
using System.IO;
using System.Windows.Forms;
using System.Reflection;
using Microsoft.Win32;
using System.Diagnostics;

[assembly:AssemblyVersion("0.1.2.0")]
partial class Setup {
    const string id="StyleManager.WordTools";
    const string guid="{8ABDB697-F264-40C9-8CCF-E38CB4F79FB6}";
    const string root=@"Software\Classes\";
    const string addin=@"Software\Microsoft\Office\Word\Addins\"+id;
    const string cls=root+@"CLSID\"+guid;
    static RegistryKey user=Registry.CurrentUser;

    [STAThread] static int Main(string[] args) {
        try {
            bool silent=Array.IndexOf(args,"/quiet")>=0;
            bool remove=Array.IndexOf(args,"/remove")>=0;
            bool diagnose=Array.IndexOf(args,"/diagnose")>=0;
            if(!silent && !diagnose) {
                var result=MessageBox.Show("是  ·  安装或修复\n否  ·  打开诊断与卸载选项\n取消  ·  退出\n\n请使用日常运行 Word 的账户，先关闭 Word。","Word 样式管家 0.1.2",MessageBoxButtons.YesNoCancel);
                if(result==DialogResult.Cancel)return 0;
                if(result==DialogResult.No){
                    result=MessageBox.Show("是  ·  诊断加载问题（会启动空白 Word 实例）\n否  ·  卸载\n取消  ·  退出","诊断与卸载",MessageBoxButtons.YesNoCancel);
                    if(result==DialogResult.Cancel)return 0;
                    diagnose=result==DialogResult.Yes;
                    remove=!diagnose;
                }
            }
            if(Process.GetProcessesByName("WINWORD").Length>0)throw new Exception("请保存并退出 Word，再重新运行安装程序。");
            string dir=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"WordStyleManager");
            string file=Path.Combine(dir,"StyleManager.dll");
            if(diagnose)return Diagnose(dir,silent);
            if(remove) {
                foreach(string key in new[]{addin,root+id,cls}) user.DeleteSubKeyTree(key,false);
                File.Delete(file);
            } else {
                Directory.CreateDirectory(dir);
                using(var data=Assembly.GetExecutingAssembly().GetManifestResourceStream("plugin"))
                using(var target=File.Create(file))data.CopyTo(target);
                using(var k=user.CreateSubKey(root+id+@"\CLSID"))k.SetValue("",guid);
                using(var k=user.CreateSubKey(cls+@"\ProgId"))k.SetValue("",id);
                using(var k=user.CreateSubKey(cls+@"\InprocServer32")){
                    k.SetValue("","mscoree.dll");
                    k.SetValue("ThreadingModel","Both");
                    k.SetValue("Assembly",AssemblyName.GetAssemblyName(file).FullName);
                    k.SetValue("Class","StyleManager.WordTools");
                    k.SetValue("RuntimeVersion","v4.0.30319");
                    // Percent-encoded Unicode paths fail CLR COM activation with 0x80070002.
                    k.SetValue("CodeBase",Path.GetFullPath(file),RegistryValueKind.String);
                }
                using(var k=user.CreateSubKey(addin)){
                    k.SetValue("FriendlyName","Word 样式管家");
                    k.SetValue("Description","外部模板、样式检查及图表适配");
                    k.SetValue("LoadBehavior",3);
                }
            }
            if(!silent && !remove && MessageBox.Show("安装完成。现在启动空白 Word 实例验证加载吗？\n测试会生成本地诊断报告，不上传任何数据。","Word 样式管家 0.1.2",MessageBoxButtons.YesNo)==DialogResult.Yes)return Diagnose(dir,false);
            if(!silent && remove)MessageBox.Show("已卸载，保留用户设置。");
            return 0;
        } catch(Exception e){
            if(Array.IndexOf(args,"/quiet")<0)MessageBox.Show(e.Message,"安装未完成");
            else Console.Error.WriteLine(e.Message);
            return 1;
        }
    }
}

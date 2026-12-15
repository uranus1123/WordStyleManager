using System;
using System.IO;
using System.Windows.Forms;
using System.Reflection;
using Microsoft.Win32;
using System.Diagnostics;

class Setup {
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
            if(!silent) {
                var result=MessageBox.Show("是  ·  安装或更新\n否  ·  卸载\n取消  ·  退出\n\n仅影响当前用户。请先关闭 Word。","Word 样式管家 0.1",MessageBoxButtons.YesNoCancel);
                if(result==DialogResult.Cancel)return 0;
                remove=result==DialogResult.No;
            }
            if(Process.GetProcessesByName("WINWORD").Length>0)throw new Exception("请保存并退出 Word，再重新运行安装程序。");
            string dir=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"WordStyleManager");
            string file=Path.Combine(dir,"StyleManager.dll");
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
                    k.SetValue("CodeBase",new Uri(file).AbsoluteUri);
                }
                using(var k=user.CreateSubKey(addin)){
                    k.SetValue("FriendlyName","Word 样式管家");
                    k.SetValue("Description","外部模板、样式检查及图表适配");
                    k.SetValue("LoadBehavior",3);
                }
            }
            if(!silent)MessageBox.Show(remove?"已卸载，保留用户设置。":"安装完成。启动 Word，打开「样式管家」选项卡。");
            return 0;
        } catch(Exception e){
            if(Array.IndexOf(args,"/quiet")<0)MessageBox.Show(e.Message,"安装未完成");
            else Console.Error.WriteLine(e.Message);
            return 1;
        }
    }
}

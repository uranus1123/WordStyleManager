using System;
using System.IO;
using System.IO.Compression;
using StyleManager;
class Smoke {
    [STAThread] static int Main(string[] args){
        string dir=Path.Combine(Path.GetTempPath(),"WordTest"+Guid.NewGuid());
        Directory.CreateDirectory(dir);
        dynamic app=null,d=null;
        try{
            string template=null;
            using(var archive=ZipFile.OpenRead(args[0])){
                int i=0;
                foreach(var entry in archive.Entries){
                    if(!entry.Name.EndsWith(".dotx")&&!entry.Name.EndsWith(".docx"))continue;
                    var path=Path.Combine(dir,(++i)+Path.GetExtension(entry.Name));
                    entry.ExtractToFile(path);
                    Console.WriteLine(i+" "+new Catalog(path).Names.Count);
                    if(template==null&&entry.Name.EndsWith(".dotx"))template=path;
                }
            }
            if(args.Length==1)return 0;
            app=Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
            app.Visible=false;app.DisplayAlerts=0;
            dynamic addin=app.COMAddIns.Item("StyleManager.WordTools");
            Console.WriteLine("Connect "+addin.Connect);
            if(!addin.Connect)addin.Connect=true;
            Console.WriteLine(addin.Object.Status());
            d=app.Documents.Add();
            d.Content.Text="test";
            d.Styles.Add("ExtraUnused",1);
            d.SaveAs2(Path.Combine(dir,"test.docx"),16);
            using(var panel=new ManagerPanel((object)app)){
                panel.Attach((object)d);
                panel.LoadTemplate(template);
                Console.WriteLine("Loaded");
                panel.Sync();
                Console.WriteLine("Synced "+d.Styles.Count);
                d.Save();
                Console.WriteLine("Unused "+String.Join(" ",panel.Unused()));
                panel.SetLock(true);
                Console.WriteLine("Locked "+d.EnforceStyle+" "+d.ProtectionType);
                panel.SetLock(false);
                Console.WriteLine("Unlocked "+d.EnforceStyle);
                dynamic t=d.Tables.Add(d.Range(0,0),2,2);
                t.AllowAutoFit=false;t.Columns.SetWidth(300f,0);
                Console.WriteLine(ManagerPanel.Fit(d,true,true));
                Console.WriteLine(t.Columns[1].Width);
            }
            return 0;
        }catch(Exception ex){Console.WriteLine(ex);return 1;}
        finally{if(d!=null)d.Close(0);if(app!=null)app.Quit(0);Directory.Delete(dir,true);}
    }
}

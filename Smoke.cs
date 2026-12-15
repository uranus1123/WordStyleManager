using System;
using System.IO;
using System.IO.Compression;
using StyleManager;
using System.Linq;
using System.Xml.Linq;
class Smoke {
    [STAThread] static int Main(string[] args){
        if(args.Length==1 && args[0]=="--ribbon"){
            var xml=XDocument.Parse(new WordTools().GetCustomUI("Microsoft.Word.Document"));
            var ids=xml.Descendants().Attributes("id").Select(a=>a.Value).ToArray();
            if(ids.Distinct(StringComparer.OrdinalIgnoreCase).Count()!=ids.Length||
               xml.Descendants().Count(x=>x.Name.LocalName=="button")!=9)return 1;
            Console.WriteLine("Ribbon: unique IDs, 9 actions");
            return 0;
        }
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
            var reference=new Catalog(template);
            string damaged=Path.Combine(dir,"damaged.docx"),fixedFile=Path.Combine(dir,"fixed.docx");
            using(var zip=ZipFile.Open(damaged,ZipArchiveMode.Create))
            using(var writer=new StreamWriter(zip.CreateEntry("word/styles.xml").Open())){
                var w=(System.Xml.Linq.XNamespace)"http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                string first=reference.Names[0];
                writer.Write(new System.Xml.Linq.XElement(w+"styles",new System.Xml.Linq.XElement(w+"style",
                    new System.Xml.Linq.XAttribute(w+"type",reference.Types[first]),
                    new System.Xml.Linq.XElement(w+"name",new System.Xml.Linq.XAttribute(w+"val",first+",,,,")),
                    new System.Xml.Linq.XElement(w+"aliases",new System.Xml.Linq.XAttribute(w+"val","Keep,,,Keep")))));
            }
            if(reference.Repair(damaged,fixedFile)!=1||!new Catalog(fixedFile).Allowed.Contains("Keep")||
               reference.Repair(fixedFile,Path.Combine(dir,"again.docx"))!=0)throw new Exception("Alias test failed");
            Console.WriteLine("Alias repair OK");
            if(args.Length==1)return 0;
            app=Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
            app.DisplayAlerts=0;
            d=app.Documents.Add();
            app.Visible=true;
            dynamic addin=app.COMAddIns.Item("StyleManager.WordTools");
            Console.WriteLine("Connect "+addin.Connect);
            
            if(!addin.Connect)addin.Connect=true;
            Console.WriteLine("HWND "+app.ActiveWindow.Hwnd);
            string log=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"WordStyleManager","startup.log");
            Console.WriteLine(File.Exists(log)?File.ReadAllText(log):"No trace");
            if(!File.ReadAllText(log).Contains("Ribbon loaded"))throw new Exception("Ribbon not loaded");
            app.Visible=false;
            d.Content.Text="test";
            d.Styles.Add("ExtraUnused",2);
            d.SaveAs2(Path.Combine(dir,"test.docx"),16);
            using(var panel=new ManagerPanel((object)app)){
                panel.Attach((object)d);
                panel.LoadTemplate(template);
                Console.WriteLine("Loaded");
                panel.Sync();
                app.Selection.Style=d.Styles[1].NameLocal;
                Console.WriteLine("Style applied");
                d.Styles.Add("TestNewUnused",1);
                Console.WriteLine("Synced "+d.Styles.Count);
                d.Save();
                var unused=panel.Unused();
                if(!unused.Contains("ExtraUnused"))throw new Exception("Unused style not detected");
                d.Styles["ExtraUnused"].Delete();
                Console.WriteLine("Cleanup OK");
                panel.SetLock(true);
                Console.WriteLine("Locked "+d.EnforceStyle+" "+d.ProtectionType);
                panel.SetLock(false);
                Console.WriteLine("Unlocked "+d.EnforceStyle);
                dynamic t=d.Tables.Add(d.Range(0,0),2,2);
                t.AllowAutoFit=false;t.Columns.SetWidth(300f,0);
                Console.WriteLine(ManagerPanel.Fit(d,true,true));
                Console.WriteLine(t.Columns[1].Width);
                string pic=Path.Combine(dir,"test.png");
                using(var bitmap=new System.Drawing.Bitmap(800,400))bitmap.Save(pic);
                dynamic img=d.InlineShapes.AddPicture(pic,false,true,d.Range(d.Content.End-1,d.Content.End-1));
                img.Width=600f;img.Height=300f;
                Console.WriteLine(ManagerPanel.Fit(d,true,false));
                Console.WriteLine("Picture "+img.Width+" x "+img.Height);
            }
            return 0;
        }catch(Exception ex){Console.WriteLine(ex);return 1;}
        finally{if(d!=null)d.Close(0);if(app!=null)app.Quit(0);Directory.Delete(dir,true);}
    }
}



using System;
using System.IO;
using System.IO.Compression;
using System.Xml.Linq;
using System.Linq;
using System.Drawing;
using System.Collections.Generic;
using System.Windows.Forms;

namespace StyleManager {
public class ManagerPanel:Form {
    dynamic app,doc;
    Catalog catalog;
    string path,hash;
    List<string> names=new List<string>();
    HashSet<string> allowed=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    Label title=new Label{Dock=DockStyle.Top,Height=52,Padding=new Padding(6)};
    TextBox search=new TextBox{Dock=DockStyle.Top};
    ListBox list=new ListBox{Dock=DockStyle.Fill,IntegralHeight=false};
    FlowLayoutPanel buttons=new FlowLayoutPanel{Dock=DockStyle.Bottom,Height=145,AutoScroll=true};
    const string variable="WSM_Template";
    public ManagerPanel(object application){
        app=application;
        Text="样式管家   ·   双击套用样式";
        Font=new Font("Microsoft YaHei UI",10);
        AutoScaleMode=AutoScaleMode.None;
        float scale=Math.Max(1f,Font.Height/19f);
        ClientSize=new Size((int)(350*scale),(int)(585*scale));
        MinimumSize=new Size(Width,(int)(420*scale));
        title.Height=(int)(56*scale);
        buttons.Height=(int)(166*scale);
        StartPosition=FormStartPosition.CenterScreen;
        FormBorderStyle=FormBorderStyle.SizableToolWindow;
        Padding=new Padding((int)(12*scale));
        Controls.AddRange(new Control[]{list,search,title,buttons});
        search.TextChanged+=(s,e)=>Filter();
        list.DoubleClick+=(s,e)=>InvokeAction("Apply");
        string[] ids={"Apply","Choose","Sync","Check","Repair","Lock","Unlock","Images","Tables","All"};
        string[] labels={"套用选中","选择模板","同步样式","检查清理","修复副本","锁定样式","解锁样式","图片适配","表格适配","图表适配"};
        for(int i=0;i<ids.Length;i++){
            string action=ids[i];
            Button b=new Button{Text=labels[i],Width=(int)(98*scale),Height=(int)(34*scale),Margin=new Padding((int)(3*scale))};
            b.Click+=(s,e)=>InvokeAction(action);
            buttons.Controls.Add(b);
        }
    }
    void Filter(){
        list.Items.Clear();
        foreach(string n in names)if(n.IndexOf(search.Text,StringComparison.OrdinalIgnoreCase)>=0)list.Items.Add(n);
    }
    public void Attach(object document){
        if(Object.ReferenceEquals((object)doc,document))return;
        doc=document; path=null; catalog=null; names.Clear();allowed.Clear(); Filter();
        title.Text="请选择外部模板";
        string saved=null;
        try{saved=doc.Variables[variable].Value;}catch(System.Runtime.InteropServices.COMException){}
        if(File.Exists(saved))LoadTemplate(saved);
    }
    static string Fingerprint(string p){
        using(var stream=File.Open(p,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))
        using(var sha=System.Security.Cryptography.SHA256.Create())return Convert.ToBase64String(sha.ComputeHash(stream));
    }
    public void LoadTemplate(string file){
        if(String.Equals(file,(string)doc.FullName,StringComparison.OrdinalIgnoreCase))throw new Exception("请选择当前文档以外的模板。");
        foreach(dynamic open in app.Documents)if(String.Equals(file,(string)open.FullName,StringComparison.OrdinalIgnoreCase))throw new Exception("请先关闭作为模板的文件。");
        Catalog c=new Catalog(file);
        var localized=new List<string>();
        int security=(int)app.AutomationSecurity;
        dynamic t=null;
        try{
            app.AutomationSecurity=3;
            t=app.Documents.Open(FileName:file,ReadOnly:true,AddToRecentFiles:false,Visible:false);
            foreach(dynamic s in t.Styles){
                string n=Catalog.MainName((string)s.NameLocal);
                if(!s.BuiltIn||s.InUse||c.Allowed.Contains(n))localized.Add(n);
            }
        }finally{try{if(t!=null)t.Close(0);}finally{app.AutomationSecurity=security;}}
        path=file;catalog=c;hash=Fingerprint(file);
        names=localized.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        allowed=new HashSet<string>(names,StringComparer.OrdinalIgnoreCase);
        title.Text=Path.GetFileName(file)+"\n模板定义 "+c.Names.Count+" 项   ·   输入关键词筛选";
        search.Clear();Filter();
    }
    void Choose(){
        using(var picker=new OpenFileDialog{Filter="Word 模板或参考文档|*.dotx;*.docx;*.dotm"})
            if(picker.ShowDialog(this)==DialogResult.OK)LoadTemplate(picker.FileName);
    }
    bool Confirm(string text){return MessageBox.Show(this,text,"样式管家",MessageBoxButtons.YesNo,MessageBoxIcon.Question)==DialogResult.Yes;}
    static string CopyName(dynamic d,string tag){
        return Path.Combine((string)d.Path,Path.GetFileNameWithoutExtension((string)d.Name)+"_"+tag+"_"+DateTime.Now.ToString("yyyyMMdd_HHmmssfff")+Path.GetExtension((string)d.Name));
    }
    public static string Backup(dynamic d){
        if(!d.Saved||!File.Exists((string)d.FullName)||!new[]{".docx",".docm"}.Contains(Path.GetExtension((string)d.Name).ToLowerInvariant()))
            throw new Exception("请先保存为本地 DOCX 或 DOCM 文件，再执行批量操作。");
        string backup=CopyName(d,"备份");
        File.Copy((string)d.FullName,backup,false);
        return backup;
    }
    public void Sync(){
        if(Path.GetExtension(path).Equals(".docx",StringComparison.OrdinalIgnoreCase)){
            string temp=Path.Combine(Path.GetTempPath(),Guid.NewGuid()+".dotx");
            dynamic t=null;
            try{
                t=app.Documents.Open(FileName:path,ReadOnly:true,Visible:false,AddToRecentFiles:false);
                t.SaveAs2(FileName:temp,FileFormat:14,AddToRecentFiles:false);
                t.Close(0);t=null;
                doc.CopyStylesFromTemplate(temp);
            }finally{if(t!=null)t.Close(0);if(File.Exists(temp))File.Delete(temp);}
        }else doc.CopyStylesFromTemplate(path);
        foreach(dynamic v in doc.Variables)if(v.Name==variable){v.Value=path;return;}
        doc.Variables.Add(variable,path);
    }
    public void SetLock(bool enable){
        const string marker="WSM_Locked";
        if((int)doc.ProtectionType!=-1)throw new Exception("文档已受保护，请先在 Word 中检查保护设置。");
        if(enable){
            if(doc.EnforceStyle)throw new Exception("已存在格式限制。");
            var previous=new List<string>();
            foreach(dynamic s in doc.Styles){
                string n=Catalog.MainName((string)s.NameLocal);
                if(s.Locked)previous.Add(Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(n)));
            }
            doc.Variables.Add(marker,"v1:"+String.Join(",",previous));
            foreach(dynamic s in doc.Styles)s.Locked=!allowed.Contains(Catalog.MainName((string)s.NameLocal));
            doc.EnforceStyle=true;
        }else{
            string state="";
            try{state=doc.Variables[marker].Value;}catch(System.Runtime.InteropServices.COMException){}
            if(!state.StartsWith("v1:"))throw new Exception("没有本插件保存的锁定记录。");
            var prior=new HashSet<string>(state.Substring(3).Split(','));
            doc.EnforceStyle=false;
            foreach(dynamic s in doc.Styles)s.Locked=prior.Contains(Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(Catalog.MainName((string)s.NameLocal))));
            doc.Variables[marker].Delete();
        }
    }
    public List<string> Unused(){
        var refs=new HashSet<string>();
        var ids=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
        XNamespace w="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        using(var input=File.Open((string)doc.FullName,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))
        using(var zip=new ZipArchive(input,ZipArchiveMode.Read)){
            foreach(var part in zip.Entries.Where(e=>e.FullName.StartsWith("word/")&&e.FullName.EndsWith(".xml"))){
                using(var stream=part.Open()){
                    var xml=XDocument.Load(stream);
                    foreach(var el in xml.Descendants()){
                        if(el.Name==w+"style"&&part.FullName=="word/styles.xml"&&el.Element(w+"name")!=null)
                            ids[(string)el.Element(w+"name").Attribute(w+"val")]=(string)el.Attribute(w+"styleId");
                        string value=(string)el.Attribute(w+"val");
                        if(value!=null && el.Name!=w+"name" && !(el.Name==w+"next" && value==(string)el.Parent.Attribute(w+"styleId")))refs.Add(value);
                    }
                }
            }
        }
        var result=new List<string>();
        foreach(dynamic s in doc.Styles){
            string name=Catalog.MainName((string)s.NameLocal);
            if(!s.BuiltIn&&!allowed.Contains(name)&&ids.ContainsKey(name)&&!refs.Contains(ids[name]))result.Add(name);
        }
        return result;
    }
    public static string Fit(dynamic d,bool pictures,bool tables){
        int adjusted=0,skipped=0;
        if(tables)foreach(dynamic t in d.Tables){
            try{
                if(t.NestingLevel>1||!t.Uniform||t.Rows.WrapAroundText!=0){skipped++;continue;}
                float limit=WidthOf(t.Range)-Math.Max(0f,(float)t.Rows.LeftIndent);
                var widths=new List<float>();
                foreach(dynamic col in t.Columns)widths.Add((float)col.Width);
                float total=widths.Sum();
                if(total<=limit+0.2f)continue;
                if(limit<20||widths.Any(x=>x<=0||x>5000)){skipped++;continue;}
                t.AllowAutoFit=false;
                for(int i=0;i<widths.Count;i++)t.Columns[i+1].SetWidth(widths[i]*(limit-1)/total,0);
                float actual=0;
                foreach(dynamic col in t.Columns)actual+=(float)col.Width;
                if(actual>limit+0.2f)skipped++;else adjusted++;
            }catch(Exception){skipped++;}
        }
        if(pictures)foreach(dynamic p in d.InlineShapes){
            try{
                if(p.Type!=3&&p.Type!=4)continue;
                dynamic r=p.Range;
                float limit=WidthOf(r);
                if(r.Information[12]){
                    dynamic c=r.Cells[1];
                    limit=Math.Min(limit,(float)c.Width-(float)c.LeftPadding-(float)c.RightPadding);
                }
                dynamic f=r.ParagraphFormat;
                limit-=Math.Max(0f,(float)f.LeftIndent)+Math.Max(0f,(float)f.RightIndent)+Math.Max(0f,(float)f.FirstLineIndent);
                if(limit<10){skipped++;continue;}
                if(p.Width>limit+0.2f){p.LockAspectRatio=-1;p.Width=limit;adjusted++;}
            }catch(Exception){skipped++;}
        }
        return "已调整 "+adjusted+" 项，跳过或需复核 "+skipped+" 项。";
    }
    static float WidthOf(dynamic range){
        dynamic ps=range.Sections[1].PageSetup;
        float width=(float)ps.PageWidth-(float)ps.LeftMargin-(float)ps.RightMargin;
        if(ps.GutterPos!=1)width-=(float)ps.Gutter;
        if(ps.TextColumns.Count>1)foreach(dynamic col in ps.TextColumns)width=Math.Min(width,(float)col.Width);
        return width;
    }
    public void InvokeAction(string action){
        string backup="";
        try{
            if(!Object.ReferenceEquals((object)doc,(object)app.ActiveDocument))throw new Exception("活动文档已切换，请从功能区重新打开面板。");
            if(action=="Panel"){Activate();return;}
            if(action=="Choose"){Choose();return;}
            bool fit=action=="Images"||action=="Tables"||action=="All";
            if(!fit&&action!="Unlock"){
                if(catalog==null)Choose();
                if(catalog==null)return;
                if(hash!=Fingerprint(path)){LoadTemplate(path);throw new Exception("模板已变化，已刷新列表，请重新操作。");}
            }
            if(action=="Apply"){
                if(list.SelectedItem==null)throw new Exception("请先选择样式。");
                dynamic s=doc.Styles[list.SelectedItem.ToString()];
                if(s.Type==3)app.Selection.Tables[1].Style=s.NameLocal;
                else app.Selection.Style=s.NameLocal;
                return;
            }
            if(action=="Repair"){
                if(!doc.Saved||!File.Exists((string)doc.FullName))throw new Exception("请先保存本地文件。");
                string copy=CopyName(doc,"修复");
                int count=catalog.Repair((string)doc.FullName,copy);
                MessageBox.Show("修复 "+count+" 项，副本位于\n"+copy);return;
            }
            if(doc.ReadOnly||doc.ProtectionType!=-1)throw new Exception("文档只读或已受保护。");
            if(action!="Unlock"&&doc.EnforceStyle)throw new Exception("请先解锁样式。");
            List<string> unused=null;
            if(action=="Check"){
                if(!doc.Saved)throw new Exception("请先保存文档再检查。");
                unused=Unused();
                if(unused.Count==0){MessageBox.Show("没有可安全删除的模板外自定义样式。");return;}
                if(!Confirm("删除以下 "+unused.Count+" 个未被引用的自定义样式？\n"+String.Join("、",unused)))return;
            }else if(!Confirm("将修改当前文档 "+doc.Name+"，并在同目录创建备份。继续吗？"))return;
            backup=Backup(doc);
            string msg="处理完成，请复核后保存。";
            if(action=="Sync")Sync();
            if(action=="Lock"||action=="Unlock")SetLock(action=="Lock");
            if(unused!=null)foreach(string name in unused)doc.Styles[name].Delete();
            if(fit)msg=Fit(doc,action!="Tables",action!="Images");
            MessageBox.Show(msg+"\n原件备份\n"+backup);
        }catch(Exception e){MessageBox.Show(e.Message+(backup==""?"":"\n如有部分修改，请从备份恢复\n"+backup),"样式管家");}
    }
}
}

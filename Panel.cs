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
            throw new Exception("请先保存为本地 DOCX 或 DOCM 文件，再同步样式。");
        string backup=CopyName(d,"备份");
        File.Copy((string)d.FullName,backup,false);
        return backup;
    }
    public string Sync(){
        string backup=Backup(doc);
        try{CopyTemplate();return backup;}
        catch(Exception e){throw new Exception(e.Message+"\n同步前备份\n"+backup,e);}
    }
    void CopyTemplate(){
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
    const string marker="WSM_Locked";
    string LockRecord(){
        foreach(dynamic v in doc.Variables)if(v.Name==marker)return (string)v.Value;
        return null;
    }
    static string EncodeStyle(string name){
        return Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(Catalog.MainName(name)));
    }
    void CheckWritable(){
        if(doc.ReadOnly)throw new Exception("文档为只读，请切换到可编辑的文档。");
        if((int)doc.ProtectionType!=-1)throw new Exception("Word 正在限制编辑，请到“审阅 → 限制编辑”检查保护状态。");
    }
    public void SetLock(bool enable,bool allowUntracked=false){
        CheckWritable();
        string state=LockRecord();
        if(enable){
            if(doc.EnforceStyle||state!=null)throw new Exception("已有格式限制或待恢复记录，请先解锁样式。");
            var previous=new List<string>();
            foreach(dynamic s in doc.Styles)
                if(s.Locked)previous.Add(EncodeStyle((string)s.NameLocal));
            doc.Variables.Add(marker,"v1:"+String.Join(",",previous));
            foreach(dynamic s in doc.Styles){
                bool locked=!allowed.Contains(Catalog.MainName((string)s.NameLocal));
                if((bool)s.Locked!=locked)s.Locked=locked;
            }
            doc.EnforceStyle=true;
            if(!doc.EnforceStyle)throw new Exception("Word 未启用格式限制，请执行解锁恢复原有设置。");
            return;
        }
        if(state==null){
            if(!doc.EnforceStyle)return;
            if(!allowUntracked)throw new Exception("找不到锁定记录，需要确认后才可关闭格式限制。");
        }else if(!state.StartsWith("v1:",StringComparison.Ordinal))
            throw new Exception("锁定记录无法识别，已保留。请检查 Word 的限制编辑设置。");
        if(doc.EnforceStyle)doc.EnforceStyle=false;
        if(doc.EnforceStyle)throw new Exception("Word 仍在强制执行格式限制，请检查“审阅 → 限制编辑”。");
        if(state!=null){
            var prior=new HashSet<string>(state.Substring(3).Split(','));
            var failed=new List<string>();
            foreach(dynamic s in doc.Styles){
                string name=s.NameLocal;
                bool locked=prior.Contains(EncodeStyle(name));
                try{
                    if((bool)s.Locked==locked)continue;
                    s.Locked=locked;
                    if((bool)s.Locked!=locked)failed.Add(name);
                }catch(System.Runtime.InteropServices.COMException){failed.Add(name);}
            }
            if(failed.Count>0)throw new Exception("未能恢复 "+failed.Count+" 个样式，已保留记录，可重试。\n"+String.Join("、",failed.Take(8)));
        }
        // Some Word versions re-enable enforcement when individual Locked flags change.
        if(doc.EnforceStyle)doc.EnforceStyle=false;
        CheckWritable();
        if(doc.EnforceStyle)throw new Exception("格式限制仍生效。请检查 Word 的限制编辑设置后重试。");
        if(state!=null)doc.Variables[marker].Delete();
    }
    public List<Finding> Scan(){
        if(!doc.Saved||!File.Exists((string)doc.FullName)||
           !new[]{".docx",".docm"}.Contains(Path.GetExtension((string)doc.Name).ToLowerInvariant()))
            throw new Exception("检查清理需要读取已保存的本地 DOCX 或 DOCM，请先保存。");
        var aliases=catalog.ScanAliases((string)doc.FullName);
        var findings=aliases.Select(a=>new Finding(a.Key,a.Value?"名称或别名异常":"异常名称无法唯一匹配模板",
            a.Value?CleanupAction.Repair:CleanupAction.Keep)).ToList();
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
                            {
                                string key=(string)el.Element(w+"name").Attribute(w+"val")??"";
                                ids[key]=ids.ContainsKey(key)||!new[]{"1","true","on"}.Contains((string)el.Attribute(w+"customStyle"))?null:(string)el.Attribute(w+"styleId");
                            }
                        string value=(string)el.Attribute(w+"val");
                        if(value!=null && el.Name!=w+"name" && !(el.Name==w+"next" && value==(string)el.Parent.Attribute(w+"styleId")))refs.Add(value);
                    }
                }
            }
        }
        foreach(dynamic s in doc.Styles){
            if(s.BuiltIn)continue;
            string name=Catalog.MainName((string)s.NameLocal);
            if(allowed.Contains(name)||catalog.Allowed.Contains(name)||aliases.ContainsKey(name))continue;
            bool safe=ids.ContainsKey(name)&&!String.IsNullOrEmpty(ids[name])&&!refs.Contains(ids[name]);
            findings.Add(new Finding(name,safe?"模板外，未检测到引用":"模板外，已引用或存在依赖",
                safe?CleanupAction.Delete:CleanupAction.Keep));
        }
        return findings;
    }
    public List<string> Unused(){
        return Scan().Where(f=>f.Action==CleanupAction.Delete).Select(f=>f.Name).ToList();
    }
    public string ProcessSelection(List<Finding> selection){
        CheckWritable();
        if(!Object.ReferenceEquals((object)doc,(object)app.ActiveDocument)||!doc.Saved||doc.EnforceStyle||hash!=Fingerprint(path))
            throw new Exception("文档、模板或锁定状态已变化，请重新检查。");
        var repairs=new HashSet<string>(selection.Where(f=>f.Action==CleanupAction.Repair).Select(f=>f.Name),StringComparer.OrdinalIgnoreCase);
        var delete=new HashSet<string>(selection.Where(f=>f.Action==CleanupAction.Delete).Select(f=>f.Name),StringComparer.OrdinalIgnoreCase);
        if(repairs.Count>0){
            string output=CopyName(doc,"修复");
            int n=catalog.Repair((string)doc.FullName,output,repairs,delete);
            return "已处理 "+n+" 项。请打开以下修复结果，当前文档未修改。\n"+output;
        }
        var failures=new List<string>();
        foreach(string name in delete){
            try{doc.Styles[name].Delete();}
            catch(Exception e){failures.Add(name+" · "+e.Message);}
        }
        return "已删除 "+(delete.Count-failures.Count)+" 项，失败 "+failures.Count+" 项。请复核后保存。"+
            (failures.Count==0?"":"\n"+String.Join("\n",failures.Take(10)));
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
            CheckWritable();
            if(action=="Unlock"){
                bool missing=LockRecord()==null;
                if(missing&&!doc.EnforceStyle){MessageBox.Show(this,"当前文档未启用格式限制。");return;}
                if(missing&&!Confirm("未找到样式管家的锁定记录。仅关闭当前文档的格式限制，保留各样式的原有属性。继续吗？"))return;
                SetLock(false,missing);
                MessageBox.Show(this,"已核验，Word 的格式限制已关闭。请保存文档。");return;
            }
            if(doc.EnforceStyle)throw new Exception("Word 格式限制仍生效。请先解锁样式，或检查“审阅 → 限制编辑”。");
            if(action=="Check"){
                var findings=Scan();
                if(findings.Count==0){MessageBox.Show(this,"未发现模板外自定义样式或异常名称。");return;}
                using(var dialog=new CleanupDialog(findings)){
                    if(dialog.ShowDialog(this)!=DialogResult.OK)return;
                    MessageBox.Show(this,ProcessSelection(dialog.Selection),"检查清理");
                }
                return;
            }
            if(action=="Sync"){
                if(!Confirm("将同步样式至 "+doc.Name+"，同步前在同目录创建备份。继续吗？"))return;
                string backup=Sync();
                MessageBox.Show(this,"同步完成，请复核后保存。\n同步前备份\n"+backup);return;
            }
            if(!Confirm("将修改当前文档 "+doc.Name+"，不会创建备份。继续吗？"))return;
            if(action=="Lock"){SetLock(true);MessageBox.Show(this,"已锁定样式，请保存文档。");}
            if(fit)MessageBox.Show(this,Fit(doc,action!="Tables",action!="Images"));
        }catch(Exception e){
            MessageBox.Show(this,e.Message,action=="Unlock"?"解锁未完成":"样式管家",MessageBoxButtons.OK,MessageBoxIcon.Warning);
        }
    }
}
}

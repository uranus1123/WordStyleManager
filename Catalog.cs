using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using System.Collections.Generic;

namespace StyleManager {
public class Catalog {
    static XNamespace w="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    public string FileName;
    public List<string> Names=new List<string>();
    public HashSet<string> Allowed=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string,string> Types=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string,XElement> definitions=new Dictionary<string,XElement>(StringComparer.OrdinalIgnoreCase);
    static string Val(XElement s,string key){return (string)s.Elements(w+key).Attributes(w+"val").FirstOrDefault()??"";}
    public static string MainName(string s){return s.Split(',')[0].Trim();}
    static XDocument Read(ZipArchive z){
        using(var input=z.GetEntry("word/styles.xml").Open())return XDocument.Load(input,LoadOptions.PreserveWhitespace);
    }
    public Catalog(string path){
        FileName=path;
        using(var f=File.Open(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))
        using(var zip=new ZipArchive(f,ZipArchiveMode.Read)){
            foreach(var s in Read(zip).Root.Elements(w+"style")){
                string name=Val(s,"name");
                if(name=="")continue;
                Names.Add(name);
                Allowed.Add(name);
                Types[name]=(string)s.Attribute(w+"type");
                definitions[name]=s;
                foreach(string alias in Val(s,"aliases").Split(','))if(alias.Trim()!="")Allowed.Add(alias.Trim());
            }
        }
        if(Names.Count==0)throw new InvalidDataException("没有可用的 Word 样式。");
    }
    // Only change unambiguous names or broken aliases. IDs and all references stay intact.
    public Dictionary<string,bool> ScanAliases(string source){
        var findings=new Dictionary<string,bool>(StringComparer.OrdinalIgnoreCase);
        using(var f=File.Open(source,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))
        using(var zip=new ZipArchive(f,ZipArchiveMode.Read))
            ProcessStyles(Read(zip),findings,null,null);
        return findings;
    }
    public int Repair(string source,string destination,ISet<string> repairs=null,ISet<string> deletions=null){
        File.Copy(source,destination,false);
        try{
            using(var zip=ZipFile.Open(destination,ZipArchiveMode.Update)){
                var doc=Read(zip);
                int count=ProcessStyles(doc,null,repairs,deletions);
                if(repairs!=null && count!=repairs.Count+(deletions==null?0:deletions.Count))
                    throw new InvalidDataException("样式已变化，请重新扫描。");
                if(count>0){
                    zip.GetEntry("word/styles.xml").Delete();
                    using(var output=zip.CreateEntry("word/styles.xml").Open())doc.Save(output,SaveOptions.DisableFormatting);
                }
                return count;
            }
        }catch{File.Delete(destination);throw;}
    }
    int ProcessStyles(XDocument doc,Dictionary<string,bool> scan,ISet<string> repairs,ISet<string> deletions){
        int changed=0;
            var styles=doc.Root.Elements(w+"style").ToArray();
            var counts=styles.GroupBy(t=>MainName(Val(t,"name")),StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g=>g.Key,g=>g.Count(),StringComparer.OrdinalIgnoreCase);
            foreach(var s in styles){
                string name=Val(s,"name"),key=MainName(name),alias=Val(s,"aliases");
                XElement standard;
                if(deletions!=null && deletions.Contains(name) && counts[key]==1 &&
                    new[]{"1","true","on"}.Contains((string)s.Attribute(w+"customStyle"))){
                    s.Remove();changed++;continue;
                }
                bool brokenName=name.Contains(",,") && name.Substring(name.IndexOf(',')).Trim(',', ' ')=="";
                var parts=alias.Split(',').Select(p=>p.Trim()).ToList();
                bool brokenAlias=alias.Length>0 && (parts.Contains("")||parts.Distinct(StringComparer.OrdinalIgnoreCase).Count()!=parts.Count);
                if(!brokenAlias&&!name.Contains(",,"))continue;
                bool safe=definitions.TryGetValue(key,out standard) && Types[key]==(string)s.Attribute(w+"type")
                    && counts[key]==1 && (!name.Contains(",,")||brokenName);
                if(scan!=null){scan[key]=safe;continue;}
                if(!safe||(repairs!=null&&!repairs.Contains(key)))continue;
                if(brokenName)s.Element(w+"name").SetAttributeValue(w+"val",Val(standard,"name"));
                if(brokenAlias){
                    var good=Val(standard,"aliases").Split(',').Concat(parts).Select(p=>p.Trim()).Where(p=>p!="").Distinct(StringComparer.OrdinalIgnoreCase);
                    string clean=String.Join(",",good);
                    if(clean=="")s.Element(w+"aliases").Remove();
                    else s.Element(w+"aliases").SetAttributeValue(w+"val",clean);
                }
                changed++;
            }
        return changed;
    }
}
}

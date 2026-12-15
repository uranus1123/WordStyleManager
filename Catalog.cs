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
    public int Repair(string source,string destination){
        File.Copy(source,destination,false);
        int changed=0;
        using(var zip=ZipFile.Open(destination,ZipArchiveMode.Update)){
            var doc=Read(zip);
            var styles=doc.Root.Elements(w+"style").ToArray();
            foreach(var s in styles){
                string name=Val(s,"name"),key=MainName(name),alias=Val(s,"aliases");
                XElement standard;
                if(!definitions.TryGetValue(key,out standard)|| Types[key]!=(string)s.Attribute(w+"type"))continue;
                if(styles.Count(t=>String.Equals(MainName(Val(t,"name")),key,StringComparison.OrdinalIgnoreCase))!=1)continue;
                bool brokenName=name.Contains(",,") && name.Substring(name.IndexOf(',')).Trim(',', ' ')=="";
                var parts=alias.Split(',').Select(p=>p.Trim()).ToList();
                bool brokenAlias=alias.Length>0 && (parts.Contains("")||parts.Distinct(StringComparer.OrdinalIgnoreCase).Count()!=parts.Count);
                if(!brokenAlias&&!brokenName)continue;
                if(brokenName)s.Element(w+"name").SetAttributeValue(w+"val",Val(standard,"name"));
                if(brokenAlias){
                    var good=Val(standard,"aliases").Split(',').Concat(parts).Select(p=>p.Trim()).Where(p=>p!="").Distinct(StringComparer.OrdinalIgnoreCase);
                    string clean=String.Join(",",good);
                    if(clean=="")s.Element(w+"aliases").Remove();
                    else s.Element(w+"aliases").SetAttributeValue(w+"val",clean);
                }
                changed++;
            }
            if(changed>0){
                zip.GetEntry("word/styles.xml").Delete();
                using(var output=zip.CreateEntry("word/styles.xml").Open())doc.Save(output,SaveOptions.DisableFormatting);
            }
        }
        return changed;
    }
}
}

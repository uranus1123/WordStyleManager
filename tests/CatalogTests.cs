using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using StyleManager;

class CatalogTests {
    static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    static XElement Style(string name, string aliases, string type = "paragraph") {
        return new XElement(W+"style", new XAttribute(W+"type", type),
            new XElement(W+"name", new XAttribute(W+"val", name)),
            new XElement(W+"aliases", new XAttribute(W+"val", aliases)));
    }

    static void Write(string file, params XElement[] styles) {
        using (var zip = ZipFile.Open(file, ZipArchiveMode.Create))
        using (var stream = zip.CreateEntry("word/styles.xml").Open())
            new XElement(W+"styles", styles).Save(stream);
    }

    static void Check(bool ok, string message) {
        if (!ok) throw new Exception(message);
        Console.WriteLine("PASS " + message);
    }

    static void Main() {
        string dir = Path.Combine(Path.GetTempPath(), "StyleTest-" + Guid.NewGuid());
        Directory.CreateDirectory(dir);
        try {
            string template = Path.Combine(dir, "template.dotx");
            string source = Path.Combine(dir, "source.docx");
            string output = Path.Combine(dir, "output.docx");
            Write(template, Style("示例", "Example"), Style("Same", ""), Style("Type", ""));
            Write(source, Style("示例,,,,", "Keep,,,Keep"), Style("Same", ""),
                Style("Same,,,", ""), Style("Type,,,", "", "character"));
            byte[] before = File.ReadAllBytes(source);
            var catalog = new Catalog(template);
            Check(catalog.Repair(source, output) == 1, "one repair");
            var result = new Catalog(output);
            Check(result.Names.Contains("示例") && result.Allowed.Contains("Keep") &&
                result.Allowed.Contains("Example"), "valid aliases preserved");
            Check(result.Names.Contains("Same,,,") && result.Names.Contains("Type,,,"),
                "ambiguous or incompatible styles skipped");
            Check(before.SequenceEqual(File.ReadAllBytes(source)), "source unchanged");
            Check(catalog.Repair(output, Path.Combine(dir, "again.docx")) == 0, "idempotence");
            var scan = catalog.ScanAliases(source);
            Check(scan["示例"] && !scan["Same"] && !scan["Type"], "review unsafe aliases without changing them");
            var extra=Style("Extra", "");
            extra.SetAttributeValue(W+"customStyle","1");
            var mixed=Path.Combine(dir,"mixed.docx");
            var cleaned=Path.Combine(dir,"cleaned.docx");
            Write(mixed, Style("示例,,,", ""), Style("Same,,,", ""),extra);
            var repair=new System.Collections.Generic.HashSet<string>{"示例"};
            var delete=new System.Collections.Generic.HashSet<string>{"Extra"};
            Check(catalog.Repair(mixed,cleaned,repair,delete)==2 &&
                new Catalog(cleaned).Names.SequenceEqual(new[]{"示例","Same,,,"}), "mixed selection respects unchecked items");
        } finally {
            Directory.Delete(dir, true);
        }
    }
}

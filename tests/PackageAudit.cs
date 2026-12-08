using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using WordPadClone.Formats;

internal static class P
{
    private static void Main()
    {
        string root = "test-assets";
        string[] files = Directory.GetFiles(root, "*.docx", SearchOption.AllDirectories);
        int validated = 0;
        int roundtrips = 0;
        string temp = Path.Combine("tmp-regression", "package-audit-roundtrip.docx");
        Directory.CreateDirectory("tmp-regression");
        foreach (string path in files)
        {
            Dictionary<string, byte[]> package = ZipArchiveLite.Read(path);
            if (!package.ContainsKey("word/document.xml"))
                throw new Exception("missing document.xml: " + path);
            foreach (KeyValuePair<string, byte[]> entry in package)
            {
                if (!entry.Key.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
                    && !entry.Key.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                using (MemoryStream stream = new MemoryStream(entry.Value))
                using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings
                {
                    DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null
                }))
                {
                    while (reader.Read()) { }
                }
            }
            DocumentModel model = DocxFormat.Read(path);
            if (File.Exists(temp)) File.Delete(temp);
            DocumentFormats.SaveDocx(temp, model);
            DocumentModel again = DocumentFormats.ReadModel(temp, DocumentFormat.Docx);
            if (again.Paragraphs.Count != model.Paragraphs.Count)
                throw new Exception("roundtrip paragraphs: " + path);
            validated++;
            roundtrips++;
        }
        Console.WriteLine("PACKAGE_AUDIT_FILES=" + validated);
        Console.WriteLine("PACKAGE_AUDIT_ROUNDTRIPS=" + roundtrips);
        Console.WriteLine("PACKAGE_AUDIT=PASS");
    }
}

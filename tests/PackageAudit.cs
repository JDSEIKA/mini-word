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
        string[] files = Directory.GetFiles(root, "*.*", SearchOption.AllDirectories);
        int validated = 0;
        int roundtrips = 0;
        string tempDir = "tmp-regression";
        Directory.CreateDirectory(tempDir);
        foreach (string path in files)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            DocumentFormat format;
            if (ext == ".docx") format = DocumentFormat.Docx;
            else if (ext == ".odt") format = DocumentFormat.Odt;
            else if (ext == ".doc") format = DocumentFormat.Doc;
            else continue;
            if (format != DocumentFormat.Doc)
            {
                Dictionary<string, byte[]> package = ZipArchiveLite.Read(path);
                string main = format == DocumentFormat.Docx ? "word/document.xml" : "content.xml";
                if (!package.ContainsKey(main))
                    throw new Exception("missing " + main + ": " + path);
                foreach (KeyValuePair<string, byte[]> entry in package)
                {
                    bool coreXml = entry.Key.Equals("content.xml", StringComparison.OrdinalIgnoreCase)
                        || entry.Key.Equals("styles.xml", StringComparison.OrdinalIgnoreCase)
                        || entry.Key.Equals("meta.xml", StringComparison.OrdinalIgnoreCase)
                        || entry.Key.Equals("settings.xml", StringComparison.OrdinalIgnoreCase)
                        || entry.Key.Equals("META-INF/manifest.xml", StringComparison.OrdinalIgnoreCase)
                        || (entry.Key.StartsWith("word/", StringComparison.OrdinalIgnoreCase)
                            && entry.Key.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                        || entry.Key.EndsWith(".rels", StringComparison.OrdinalIgnoreCase);
                    if (!coreXml) continue;
                    if (Encoding.UTF8.GetString(entry.Value).Trim().Length == 0) continue;
                    using (MemoryStream stream = new MemoryStream(entry.Value))
                    using (XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings
                    {
                        DtdProcessing = DtdProcessing.Prohibit,
                        XmlResolver = null
                    }))
                    {
                        try { while (reader.Read()) { } }
                        catch (XmlException ex)
                        {
                            throw new Exception("xml failed " + entry.Key + " in " + path, ex);
                        }
                    }
                }
            }
            DocumentModel model;
            try { model = DocumentFormats.ReadModel(path, format); }
            catch (Exception ex) { throw new Exception("read failed: " + path, ex); }
            string temp = Path.Combine(tempDir, "package-audit-roundtrip" + ext);
            if (File.Exists(temp)) File.Delete(temp);
            if (format == DocumentFormat.Docx) DocumentFormats.SaveDocx(temp, model);
            else if (format == DocumentFormat.Odt) DocumentFormats.SaveOdt(temp, model);
            else DocumentFormats.SaveDocx(Path.ChangeExtension(temp, ".docx"), model);
            string saved = format == DocumentFormat.Doc ? Path.ChangeExtension(temp, ".docx") : temp;
            DocumentModel again = DocumentFormats.ReadModel(saved,
                format == DocumentFormat.Doc ? DocumentFormat.Docx : format);
            if (again.Paragraphs.Count != model.Paragraphs.Count)
                throw new Exception("roundtrip paragraphs: " + path);
            validated++;
            roundtrips++;
        }
        Console.WriteLine("PACKAGE_AUDIT_FILES=" + validated);
        Console.WriteLine("PACKAGE_AUDIT_ROUNDTRIPS=" + roundtrips);
        Console.WriteLine("PACKAGE_AUDIT=PASS");
        return;
    }
}

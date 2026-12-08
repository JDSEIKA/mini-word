using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using WordPadClone.Formats;

internal static class P
{
    private static void Main()
    {
        Directory.CreateDirectory("tmp-regression");
        DocumentModel model = new DocumentModel();
        Paragraph p = new Paragraph();
        p.Inlines.Add(new TextInline("Ecuación: ", new RunFormat("Arial", 22)));
        model.Paragraphs.Add(p);
        string basePath = Path.Combine("tmp-regression", "object-base.docx");
        string equationPath = Path.Combine("tmp-regression", "equation.docx");
        string outputPath = Path.Combine("tmp-regression", "equation-out.docx");
        DocumentFormats.SaveDocx(basePath, model);

        Dictionary<string, byte[]> zip = ZipArchiveLite.Read(basePath);
        string document = Encoding.UTF8.GetString(zip["word/document.xml"]);
        document = document.Replace("<w:document ",
            "<w:document xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" ");
        document = document.Replace("</w:p>",
            "<m:oMath><m:r><m:t>x+1</m:t></m:r></m:oMath></w:p>");
        zip["word/document.xml"] = Encoding.UTF8.GetBytes(document);
        List<ZipEntryData> entries = new List<ZipEntryData>();
        foreach (KeyValuePair<string, byte[]> pair in zip)
            entries.Add(new ZipEntryData(pair.Key, pair.Value, true));
        ZipArchiveLite.Write(equationPath, entries);

        DocumentModel read = DocxFormat.Read(equationPath);
        bool placeholder = false;
        for (int i = 0; i < read.Paragraphs[0].Inlines.Count; i++)
            if (read.Paragraphs[0].Inlines[i] is PlaceholderInline) placeholder = true;
        if (!placeholder) throw new Exception("equation placeholder missing");

        DocumentFormats.SaveDocx(outputPath, read);
        Dictionary<string, byte[]> saved = ZipArchiveLite.Read(outputPath);
        string savedXml = Encoding.UTF8.GetString(saved["word/document.xml"]);
        if (savedXml.IndexOf("oMath", StringComparison.Ordinal) < 0)
            throw new Exception("oMath lost on save");
        Console.WriteLine("OBJECT_SMOKE=PASS");
    }
}

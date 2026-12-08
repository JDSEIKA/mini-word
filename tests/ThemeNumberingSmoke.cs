using System;
using System.Collections.Generic;
using System.IO;
using WordPadClone.Formats;

internal static class P
{
    private static void Main()
    {
        string path = "tmp-regression/theme-numbering.docx";
        Directory.CreateDirectory("tmp-regression");
        string document =
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\">" +
            "<w:body><w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr></w:pPr>" +
            "<w:r><w:rPr><w:rFonts w:asciiTheme=\"minorHAnsi\"/></w:rPr><w:t>Hola</w:t></w:r><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p><w:tbl><w:tblPr><w:tblW w:w=\"5000\" w:type=\"dxa\"/><w:tblCaption w:val=\"custom\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"5000\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Celda</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sdt><w:sdtContent><w:p><w:r><w:t>Control</w:t></w:r></w:p></w:sdtContent></w:sdt>" +
            "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgBorders><w:top w:val=\"single\"/></w:pgBorders></w:sectPr></w:body></w:document>";
        string theme =
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
            "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:themeElements>" +
            "<a:fontScheme><a:majorFont><a:latin typeface=\"Aptos Display\"/></a:majorFont>" +
            "<a:minorFont><a:latin typeface=\"Aptos\"/></a:minorFont></a:fontScheme>" +
            "</a:themeElements></a:theme>";
        string numbering =
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
            "<w:numbering xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"3\"/>" +
            "<w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/></w:lvl></w:abstractNum>" +
            "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>";
        string rels = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
            "</Relationships>";
        string contentTypes = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
            "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
            "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
            "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
            "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
            "</Types>";
        if (File.Exists(path)) File.Delete(path);
        ZipArchiveLite.Write(path, new ZipEntryData[]
        {
            new ZipEntryData("[Content_Types].xml", contentTypes, true),
            new ZipEntryData("_rels/.rels", rels, true),
            new ZipEntryData("word/document.xml", document, true),
            new ZipEntryData("word/theme/theme1.xml", theme, true),
            new ZipEntryData("word/numbering.xml", numbering, true)
        });
        DocumentModel model = DocumentFormats.ReadModel(path, DocumentFormat.Docx);
        TextInline run = model.Paragraphs[0].Inlines[0] as TextInline;
        if (run == null || run.Format == null || run.Format.FontFamily != "Aptos")
            throw new Exception("theme font not applied");
        if (model.Paragraphs[0].NumberStart != 3)
            throw new Exception("numbering start not applied");

        string saved = "tmp-regression/theme-numbering-saved.docx";
        if (File.Exists(saved)) File.Delete(saved);
        DocumentFormats.SaveDocx(saved, model);
        string savedXml = System.Text.Encoding.UTF8.GetString(
            ZipArchiveLite.Read(saved)["word/document.xml"]);
        if (savedXml.IndexOf("w:sdt", StringComparison.Ordinal) < 0)
            throw new Exception("block sdt lost");
        if (savedXml.IndexOf("m:oMath", StringComparison.Ordinal) < 0)
            throw new Exception("equation lost");
        if (savedXml.IndexOf("tblCaption", StringComparison.Ordinal) < 0)
            throw new Exception("table xml lost");
        if (savedXml.IndexOf("pgBorders", StringComparison.Ordinal) < 0)
            throw new Exception("section xml lost");

        DocumentModel again = DocumentFormats.ReadModel(saved, DocumentFormat.Docx);
        if (again.Paragraphs[0].NumberStart != 3)
            throw new Exception("numbering start lost on save");

        Paragraph table = null;
        for (int i = 0; i < again.Paragraphs.Count; i++)
            if (again.Paragraphs[i].TableRows != null) table = again.Paragraphs[i];
        if (table == null) throw new Exception("table not read");
        table.TableShading = System.Drawing.Color.Red;
        string changed = "tmp-regression/theme-numbering-changed.docx";
        if (File.Exists(changed)) File.Delete(changed);
        DocumentFormats.SaveDocx(changed, again);
        string changedXml = System.Text.Encoding.UTF8.GetString(
            ZipArchiveLite.Read(changed)["word/document.xml"]);
        if (changedXml.IndexOf("tblCaption", StringComparison.Ordinal) >= 0)
            throw new Exception("table raw XML reused after formatting change");

        Dictionary<string, byte[]> plainPackage = ZipArchiveLite.Read(saved);
        plainPackage.Remove("word/theme/theme1.xml");
        plainPackage["word/document.xml"] = System.Text.Encoding.UTF8.GetBytes(
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:r><w:t>Plain</w:t></w:r></w:p></w:body></w:document>");
        string plain = "tmp-regression/theme-reset.docx";
        if (File.Exists(plain)) File.Delete(plain);
        List<ZipEntryData> plainEntries = new List<ZipEntryData>();
        foreach (KeyValuePair<string, byte[]> entry in plainPackage)
            plainEntries.Add(new ZipEntryData(entry.Key, entry.Value, true));
        ZipArchiveLite.Write(plain, plainEntries);
        DocumentModel plainModel = DocumentFormats.ReadModel(plain, DocumentFormat.Docx);
        TextInline plainRun = plainModel.Paragraphs[0].Inlines[0] as TextInline;
        if (plainRun == null || plainRun.Format == null || plainRun.Format.FontFamily == "Aptos")
            throw new Exception("theme leaked between documents");

        Console.WriteLine("THEME_NUMBERING_SMOKE=PASS");
    }
}

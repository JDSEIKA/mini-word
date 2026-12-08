using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using WordPadClone.Formats;

internal static class P
{
    private static void Main()
    {
        string dir = "tmp-regression";
        Directory.CreateDirectory(dir);
        DocumentModel doc = new DocumentModel();
        Paragraph p = new Paragraph();
        p.Inlines.Add(new TextInline("Hola ", new RunFormat("Calibri", 22)));
        p.Inlines.Add(new TextInline("mundo", new RunFormat("Calibri", 22)));
        p.BookmarkMarks.Add(new BookmarkMark { Name = "Inicio", Id = 7, Offset = 0, Start = true });
        p.BookmarkMarks.Add(new BookmarkMark { Name = "Inicio", Id = 7, Offset = 5, Start = false });
        doc.Paragraphs.Add(p);
        Paragraph heading = new Paragraph();
        heading.StyleName = "Título 1";
        heading.OutlineLevel = 1;
        heading.Inlines.Add(new TextInline("Capítulo", new RunFormat("Calibri", 22)));
        doc.Paragraphs.Add(heading);
        List<Paragraph> toc = TableOfContents.Build(doc, 3, delegate(int i) { return 1; });
        doc.Paragraphs.InsertRange(1, toc);

        string path = Path.Combine(dir, "bookmark-field.docx");
        if (File.Exists(path)) File.Delete(path);
        DocumentFormats.SaveDocx(path, doc);
        DocumentModel read = DocumentFormats.ReadModel(path, DocumentFormat.Docx);
        bool found = false;
        for (int i = 0; i < read.Bookmarks.Count; i++)
            if (read.Bookmarks[i].Name == "Inicio" && read.Bookmarks[i].StartOffset == 0
                && read.Bookmarks[i].EndOffset == 5) found = true;
        if (!found) throw new Exception("bookmark roundtrip");
        Dictionary<string, byte[]> zip = ZipArchiveLite.Read(path);
        string xml = Encoding.UTF8.GetString(zip["word/document.xml"]);
        if (xml.IndexOf(" TOC ", StringComparison.Ordinal) < 0) throw new Exception("TOC field missing");
        Console.WriteLine("BOOKMARK_FIELD_SMOKE=PASS");
    }
}

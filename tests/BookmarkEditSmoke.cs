using System;
using System.IO;
using System.Windows.Forms;
using WordPadClone.Controls;
using WordPadClone.Formats;

internal static class P
{
    [STAThread]
    private static void Main()
    {
        Form form = new Form();
        form.Size = new System.Drawing.Size(800, 600);
        NativeDocumentEditor editor = new NativeDocumentEditor();
        editor.Dock = DockStyle.Fill;
        form.Controls.Add(editor);
        form.Show();
        try
        {
            DocumentModel doc = new DocumentModel();
            Paragraph p = new Paragraph();
            p.Inlines.Add(new TextInline("abc", new RunFormat("Arial", 22)));
            doc.Paragraphs.Add(p);
            editor.Document = doc;
            editor.SelectRange(0, 1, 0);
            if (!editor.InsertBookmark("Marca")) throw new Exception("bookmark insert");
            editor.SelectRange(0, 0, 0);
            editor.InsertText("X");
            DocumentBookmark b = editor.Document.Bookmarks[0];
            if (b.StartOffset != 2) throw new Exception("insert offset " + b.StartOffset);
            editor.SelectRange(0, 1, 1);
            editor.ReplaceSelection(string.Empty);
            b = editor.Document.Bookmarks[0];
            if (b.StartOffset != 1) throw new Exception("delete offset " + b.StartOffset);
            Console.WriteLine("BOOKMARK_EDIT_SMOKE=PASS");
        }
        finally
        {
            form.Dispose();
        }
    }
}

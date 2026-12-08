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
        DocumentModel model = new DocumentModel();
        Paragraph p = new Paragraph();
        p.Inlines.Add(new TextInline("protegido", new RunFormat("Arial", 22)));
        model.Paragraphs.Add(p);
        model.IsProtected = true;
        string path = Path.Combine("tmp-regression", "protected.docx");
        Directory.CreateDirectory("tmp-regression");
        if (File.Exists(path)) File.Delete(path);
        DocumentFormats.SaveDocx(path, model);
        DocumentModel read = DocumentFormats.ReadModel(path, DocumentFormat.Docx);
        if (!read.IsProtected) throw new Exception("protection lost");

        Form form = new Form();
        form.Size = new System.Drawing.Size(800, 600);
        NativeDocumentEditor editor = new NativeDocumentEditor();
        editor.Dock = DockStyle.Fill;
        form.Controls.Add(editor);
        form.Show();
        try
        {
            editor.Document = read;
            editor.ReadOnly = true;
            editor.SelectRange(0, 0, 0);
            editor.InsertText("X");
            string text = ((TextInline)editor.Document.Paragraphs[0].Inlines[0]).Text;
            if (text.IndexOf("X", StringComparison.Ordinal) >= 0) throw new Exception("read-only edit");
            Console.WriteLine("PROTECTION_SMOKE=PASS");
        }
        finally { form.Dispose(); }
    }
}

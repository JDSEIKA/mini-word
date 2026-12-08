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
            p.Inlines.Add(new TextInline("PDF export test", new RunFormat("Arial", 22)));
            doc.Paragraphs.Add(p);
            editor.Document = doc;
            Application.DoEvents();
            string path = Path.Combine("tmp-regression", "pdf-export.pdf");
            Directory.CreateDirectory("tmp-regression");
            if (File.Exists(path)) File.Delete(path);
            PdfExporter.Export(editor, path);
            if (!File.Exists(path)) throw new Exception("PDF not created");
            byte[] bytes = File.ReadAllBytes(path);
            if (bytes.Length < 500) throw new Exception("PDF too small");
            string header = System.Text.Encoding.ASCII.GetString(bytes, 0, Math.Min(5, bytes.Length));
            if (header != "%PDF-") throw new Exception("PDF header");
            string all = System.Text.Encoding.ASCII.GetString(bytes);
            if (all.IndexOf("/Type /Page", StringComparison.Ordinal) < 0)
                throw new Exception("PDF page missing");
            Console.WriteLine("PDF_EXPORT_SMOKE=PASS");
        }
        finally
        {
            form.Dispose();
        }
    }
}

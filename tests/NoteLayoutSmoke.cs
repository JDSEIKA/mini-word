using System;
using System.Collections;
using System.Reflection;
using System.Windows.Forms;
using WordPadClone;
using WordPadClone.Controls;
using WordPadClone.Formats;

internal static class P
{
    [STAThread]
    private static void Main()
    {
        NativeDocumentEditor editor = new NativeDocumentEditor();
        Form form = new Form();
        form.Size = new System.Drawing.Size(900, 700);
        editor.Dock = DockStyle.Fill;
        form.Controls.Add(editor);
        form.Show();
        try
        {
            DocumentModel doc = new DocumentModel();
            DocumentNote note = new DocumentNote();
            note.Id = 1;
            note.Text = "Nota de prueba";
            doc.Footnotes.Add(note);
            Paragraph p = new Paragraph();
            p.Inlines.Add(new TextInline("Texto", new RunFormat("Arial", 22)));
            p.Inlines.Add(new NoteInline(note, new RunFormat("Arial", 22)));
            doc.Paragraphs.Add(p);
            editor.Document = doc;
            Application.DoEvents();
            IList pages = (IList)typeof(NativeDocumentEditor).GetField("_pages",
                BindingFlags.NonPublic | BindingFlags.Instance).GetValue(editor);
            if (pages.Count == 0) throw new Exception("no pages");
            object page = pages[0];
            object height = page.GetType().GetField("NoteHeight").GetValue(page);
            if (Convert.ToSingle(height) <= 0f) throw new Exception("note space not reserved");
            Console.WriteLine("NOTE_LAYOUT_SMOKE=PASS");
        }
        finally
        {
            form.Dispose();
        }
    }
}

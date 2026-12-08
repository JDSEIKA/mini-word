using System;
using System.Collections.Generic;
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
            for (int i = 0; i < 2; i++)
            {
                Paragraph p = new Paragraph();
                TextInline seq = new TextInline("0", new RunFormat("Arial", 22));
                seq.Field = FieldKind.Seq;
                seq.FieldBookmark = "Fig";
                seq.FieldInstruction = " SEQ Fig ";
                p.Inlines.Add(seq);
                doc.Paragraphs.Add(p);
            }
            Paragraph conditional = new Paragraph();
            TextInline iff = new TextInline("", new RunFormat("Arial", 22));
            iff.Field = FieldKind.If;
            iff.FieldInstruction = " IF \"a\" = \"a\" \"yes\" \"no\" ";
            conditional.Inlines.Add(iff);
            doc.Paragraphs.Add(conditional);
            editor.Document = doc;
            Application.DoEvents();
            TextInline first = doc.Paragraphs[0].Inlines[0] as TextInline;
            TextInline second = doc.Paragraphs[1].Inlines[0] as TextInline;
            TextInline ifField = doc.Paragraphs[2].Inlines[0] as TextInline;
            if (first.Text != "1" || second.Text != "2") throw new Exception("SEQ " + first.Text + "/" + second.Text);
            if (ifField.Text != "yes") throw new Exception("IF " + ifField.Text);
            Console.WriteLine("FIELD_UPDATE_SMOKE=PASS");
        }
        finally
        {
            form.Dispose();
        }
    }
}
